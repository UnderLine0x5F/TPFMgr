# -*- coding: utf-8 -*-
"""表格合并离线识别审批窗口（四标签页、双侧5行微调、同组调序、标黄筛选与Ctrl+Z/Y撤销重做）。"""

from datetime import datetime
import os
from typing import Dict, List, Optional, Set, Tuple

from PyQt5.QtCore import Qt, QTimer, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QDragEnterEvent, QDropEvent, QKeySequence, QShowEvent
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QShortcut,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.Core.Constants import (
    EConflictPolicy,
    ETableReviewStatus,
    ETaskStatus,
    kMergeSnapshotSuffix,
)
from src.Core.Models import ExecutionLogRow, TaskProgressSnapshot
from src.Core.TableMergeModels import TableMergeProject, TableSheetSnapshot
from src.Services.SettingsService import AppSettings
from src.Services.TableMergeSnapshotService import TableMergeSnapshotService
from src.Services.WinAdminDropService import WinAdminDropService
from src.Ui.NoWheelWidgets import NoWheelSpinBox
from src.Ui.SolarizedTheme import (
    BuildSolarizedLightQss,
    kSolarizedBase01,
    kSolarizedBlue,
    kSolarizedOrange,
    kStatusWarnBg,
)
from src.Ui.TableMergeWorker import TableMergeExecuteWorkerThread


kHeaderHighlightBg: str = "#d7ecfa"
kFooterHighlightBg: str = "#fbe5d6"


class TableMergeReviewDialog(QDialog):
    """表格合并识别审批独立窗口，所有操作在内存即时完成并支持定时/手动原子保存至 .tpfmerge。"""

    MergeLogExported = pyqtSignal(str)  # 合并完成后通知主窗口刷新“打开日志”按钮指向
    SnapshotSwitched = pyqtSignal(str)  # 拖入新 .tpfmerge 切换审批时通知主窗口更新最近审批路径

    def __init__(
        self,
        InProject: TableMergeProject,
        InSettings: AppSettings,
        InOptParent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(InOptParent)
        self._Project: TableMergeProject = InProject
        self._Settings: AppSettings = InSettings
        self._bDirty: bool = False
        self._SelectedRecordId: Optional[str] = None
        self._bSuppressPreviewSpin: bool = False
        self._MergeWorker: Optional[TableMergeExecuteWorkerThread] = None
        self._bAdminDropInitialized: bool = False

        self._TabTables: Dict[ETableReviewStatus, QTableWidget] = {}
        self._TabRowRecordIds: Dict[ETableReviewStatus, List[str]] = {
            Status: [] for Status in ETableReviewStatus
        }

        self.setWindowTitle(f"表格合并识别审批 - {os.path.basename(InProject.SnapshotPath)}")
        self.resize(1140, 740)
        self.setMinimumSize(820, 560)
        self.setAcceptDrops(True)
        self.setStyleSheet(BuildSolarizedLightQss())

        self._AutoSaveTimer: QTimer = QTimer(self)
        self._AutoSaveTimer.timeout.connect(self._OnAutoSaveTimeout)

        self._BuildUi()
        self._SetupShortcuts()
        self._ApplyAutoSaveConfig()
        self._RefreshAllTabs()

    def _BuildUi(self) -> None:
        RootLayout: QVBoxLayout = QVBoxLayout(self)
        RootLayout.setContentsMargins(10, 10, 10, 10)
        RootLayout.setSpacing(8)

        # 1. 顶部操作栏：自动保存、颜色筛选、撤销/重做、手动保存
        TopBar: QFrame = QFrame(self)
        TopBar.setObjectName("TopToolbarCard")
        TopLayout: QHBoxLayout = QHBoxLayout(TopBar)
        TopLayout.setContentsMargins(10, 7, 10, 7)
        TopLayout.setSpacing(8)

        self._AutoSaveCheck: QCheckBox = QCheckBox("自动保存", TopBar)
        self._AutoSaveCheck.setChecked(self._Settings.bAutoSaveReviewSnapshot)
        self._AutoSaveCheck.stateChanged.connect(self._ApplyAutoSaveConfig)
        self._AutoSaveMinSpin: QSpinBox = NoWheelSpinBox(TopBar)
        self._AutoSaveMinSpin.setRange(1, 60)
        self._AutoSaveMinSpin.setValue(self._Settings.AutoSaveReviewIntervalMin)
        self._AutoSaveMinSpin.setSuffix(" 分钟")
        self._AutoSaveMinSpin.setFixedWidth(80)
        self._AutoSaveMinSpin.valueChanged.connect(self._ApplyAutoSaveConfig)

        TopLayout.addWidget(self._AutoSaveCheck)
        TopLayout.addWidget(self._AutoSaveMinSpin)

        FilterLabel: QLabel = QLabel("颜色筛选：", TopBar)
        FilterLabel.setObjectName("SectionLabel")
        self._ColorFilterCombo: QComboBox = QComboBox(TopBar)
        self._ColorFilterCombo.addItems(["全部", "仅标黄重点核对", "仅正常无预警"])
        self._ColorFilterCombo.currentIndexChanged.connect(self._RefreshAllTabs)
        TopLayout.addWidget(FilterLabel)
        TopLayout.addWidget(self._ColorFilterCombo)

        self._UndoBtn: QPushButton = QPushButton("撤销 (Ctrl+Z)", TopBar)
        self._UndoBtn.clicked.connect(self._OnUndoClicked)
        self._RedoBtn: QPushButton = QPushButton("重做 (Ctrl+Y)", TopBar)
        self._RedoBtn.clicked.connect(self._OnRedoClicked)
        self._SaveBtn: QPushButton = QPushButton("保存快照", TopBar)
        self._SaveBtn.setObjectName("AccentButton")
        self._SaveBtn.clicked.connect(self._OnManualSaveClicked)

        TopLayout.addWidget(self._UndoBtn)
        TopLayout.addWidget(self._RedoBtn)
        TopLayout.addWidget(self._SaveBtn)
        TopLayout.addStretch(1)

        self._StatusHintLabel: QLabel = QLabel("就绪", TopBar)
        self._StatusHintLabel.setObjectName("HintLabel")
        TopLayout.addWidget(self._StatusHintLabel)
        RootLayout.addWidget(TopBar)

        # 2. 中部垂直分割器（上：四标签页列表，下：双侧 5 行微调预览区）
        MainSplitter: QSplitter = QSplitter(Qt.Vertical, self)

        self._StatusTabs: QTabWidget = QTabWidget(MainSplitter)
        for StatusEnum in (
            ETableReviewStatus.Pending,
            ETableReviewStatus.Approved,
            ETableReviewStatus.Executed,
            ETableReviewStatus.Excluded,
        ):
            TabPage: QWidget = self._BuildStatusTabPage(StatusEnum)
            self._StatusTabs.addTab(TabPage, StatusEnum.value)
        MainSplitter.addWidget(self._StatusTabs)

        PreviewContainer: QWidget = self._BuildDualPreviewPanel()
        MainSplitter.addWidget(PreviewContainer)
        MainSplitter.setSizes([380, 290])

        RootLayout.addWidget(MainSplitter, stretch=1)

    def _BuildStatusTabPage(self, InStatus: ETableReviewStatus) -> QWidget:
        Page: QWidget = QWidget(self)
        Layout: QVBoxLayout = QVBoxLayout(Page)
        Layout.setContentsMargins(6, 6, 6, 6)
        Layout.setSpacing(6)

        # 各状态页专属动作条
        ActionBar: QHBoxLayout = QHBoxLayout()
        ActionBar.setSpacing(6)

        SelectAllBtn: QPushButton = QPushButton("全选/反选", Page)
        SelectAllBtn.clicked.connect(lambda _Checked=False, InS=InStatus: self._OnToggleSelectAll(InS))
        ActionBar.addWidget(SelectAllBtn)

        if InStatus == ETableReviewStatus.Pending:
            ApproveBtn: QPushButton = QPushButton("审批通过 →", Page)
            ApproveBtn.setObjectName("PrimaryButton")
            ApproveBtn.clicked.connect(self._OnApproveSelected)
            ExcludeBtn: QPushButton = QPushButton("剔除", Page)
            ExcludeBtn.clicked.connect(self._OnExcludeSelected)
            MoveUpBtn: QPushButton = QPushButton("同组上移 ↑", Page)
            MoveUpBtn.clicked.connect(lambda: self._OnMoveOrder(InStatus, -1))
            MoveDownBtn: QPushButton = QPushButton("同组下移 ↓", Page)
            MoveDownBtn.clicked.connect(lambda: self._OnMoveOrder(InStatus, 1))
            ResetOrderBtn: QPushButton = QPushButton("恢复原始顺序", Page)
            ResetOrderBtn.clicked.connect(self._OnResetOriginalOrder)
            for Btn in (ApproveBtn, ExcludeBtn, MoveUpBtn, MoveDownBtn, ResetOrderBtn):
                ActionBar.addWidget(Btn)

        elif InStatus == ETableReviewStatus.Approved:
            RevokeBtn: QPushButton = QPushButton("← 撤回待审批", Page)
            RevokeBtn.clicked.connect(lambda: self._OnChangeStatus(ETableReviewStatus.Approved, ETableReviewStatus.Pending))
            MoveUpBtn = QPushButton("同组上移 ↑", Page)
            MoveUpBtn.clicked.connect(lambda: self._OnMoveOrder(InStatus, -1))
            MoveDownBtn = QPushButton("同组下移 ↓", Page)
            MoveDownBtn.clicked.connect(lambda: self._OnMoveOrder(InStatus, 1))
            ResetOrderBtn = QPushButton("恢复原始顺序", Page)
            ResetOrderBtn.clicked.connect(self._OnResetOriginalOrder)
            ActionBar.addWidget(RevokeBtn)
            ActionBar.addWidget(MoveUpBtn)
            ActionBar.addWidget(MoveDownBtn)
            ActionBar.addWidget(ResetOrderBtn)

            ActionBar.addStretch(1)
            ActionBar.addWidget(QLabel("已有文件：", Page))
            self._MergeConflictCombo: QComboBox = QComboBox(Page)
            for Policy in EConflictPolicy:
                self._MergeConflictCombo.addItem(Policy.value, Policy)
            self._MergeConflictCombo.setCurrentText(self._Project.Config.ConflictPolicy)
            ActionBar.addWidget(self._MergeConflictCombo)

            self._MergeDryRunCheck: QCheckBox = QCheckBox("仅预览(DryRun)", Page)
            ActionBar.addWidget(self._MergeDryRunCheck)

            self._ExecuteMergeBtn: QPushButton = QPushButton("执行合并", Page)
            self._ExecuteMergeBtn.setObjectName("PrimaryButton")
            self._ExecuteMergeBtn.clicked.connect(self._OnExecuteMergeClicked)
            ActionBar.addWidget(self._ExecuteMergeBtn)

            self._StopMergeBtn: QPushButton = QPushButton("停止合并", Page)
            self._StopMergeBtn.setObjectName("DangerButton")
            self._StopMergeBtn.setEnabled(False)
            self._StopMergeBtn.clicked.connect(self._OnStopMergeClicked)
            ActionBar.addWidget(self._StopMergeBtn)

        elif InStatus == ETableReviewStatus.Executed:
            RevokeToApprovedBtn: QPushButton = QPushButton("← 撤回至已审批（可重新导出）", Page)
            RevokeToApprovedBtn.clicked.connect(
                lambda: self._OnChangeStatus(ETableReviewStatus.Executed, ETableReviewStatus.Approved)
            )
            ActionBar.addWidget(RevokeToApprovedBtn)

        elif InStatus == ETableReviewStatus.Excluded:
            RestoreBtn: QPushButton = QPushButton("← 撤回至待审批", Page)
            RestoreBtn.clicked.connect(
                lambda: self._OnChangeStatus(ETableReviewStatus.Excluded, ETableReviewStatus.Pending)
            )
            ActionBar.addWidget(RestoreBtn)

        if InStatus != ETableReviewStatus.Approved:
            ActionBar.addStretch(1)

        Layout.addLayout(ActionBar)

        # 任务表格
        Table: QTableWidget = QTableWidget(0, 8, Page)
        Table.setHorizontalHeaderLabels(
            ["选", "目标输出文件", "顺位", "源文件 / 工作表", "表头行", "表尾行", "数据行", "预警与命中规则"]
        )
        Table.setAlternatingRowColors(True)
        Table.setSelectionBehavior(QAbstractItemView.SelectRows)
        # ExtendedSelection 原生支持 Ctrl+A 全选、Ctrl 多选、Shift 连选及 Ctrl+Shift 追加连选
        Table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        Table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        Table.setWordWrap(False)
        Table.setTextElideMode(Qt.ElideRight)
        Table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        Table.verticalHeader().setVisible(False)
        Table.verticalHeader().setDefaultSectionSize(24)

        Header: QHeaderView = Table.horizontalHeader()
        for ColIdx in range(8):
            Header.setSectionResizeMode(ColIdx, QHeaderView.Interactive)
        DefaultWidths = (34, 200, 48, 260, 56, 56, 56, 360)
        for ColIdx, Width in enumerate(DefaultWidths):
            Table.setColumnWidth(ColIdx, Width)

        Table.itemSelectionChanged.connect(lambda InS=InStatus: self._OnTabSelectionChanged(InS))
        self._TabTables[InStatus] = Table
        Layout.addWidget(Table, stretch=1)
        return Page

    def _BuildDualPreviewPanel(self) -> QWidget:
        Container: QFrame = QFrame(self)
        Container.setObjectName("ProgressCard")
        Layout: QVBoxLayout = QVBoxLayout(Container)
        Layout.setContentsMargins(10, 8, 10, 8)
        Layout.setSpacing(6)

        self._PreviewInfoLabel: QLabel = QLabel("请在上方列表点击任意工作表查看表头与表尾 5 行识别预览", Container)
        self._PreviewInfoLabel.setObjectName("SectionLabel")
        Layout.addWidget(self._PreviewInfoLabel)

        self._PreviewWarnLabel: QLabel = QLabel("", Container)
        self._PreviewWarnLabel.setStyleSheet(f"color: {kSolarizedOrange}; background-color: transparent;")
        self._PreviewWarnLabel.setVisible(False)
        Layout.addWidget(self._PreviewWarnLabel)

        SplitLayout: QHBoxLayout = QHBoxLayout()
        SplitLayout.setSpacing(10)

        # 左侧：表头识别 5 行预览 + ↑/↓ 调整
        LeftBox: QVBoxLayout = QVBoxLayout()
        LeftBar: QHBoxLayout = QHBoxLayout()
        LeftBar.addWidget(QLabel("表头识别（> 标记表头行）：", Container))
        self._HeaderUpBtn: QPushButton = QPushButton("↑", Container)
        self._HeaderUpBtn.setObjectName("CompactToolButton")
        self._HeaderUpBtn.setFixedWidth(32)
        self._HeaderUpBtn.clicked.connect(lambda: self._AdjustActivePointer("header", -1))
        self._HeaderDownBtn: QPushButton = QPushButton("↓", Container)
        self._HeaderDownBtn.setObjectName("CompactToolButton")
        self._HeaderDownBtn.setFixedWidth(32)
        self._HeaderDownBtn.clicked.connect(lambda: self._AdjustActivePointer("header", 1))
        self._HeaderRowSpin: QSpinBox = NoWheelSpinBox(Container)
        self._HeaderRowSpin.setFixedWidth(72)
        self._HeaderRowSpin.setPrefix("L")
        self._HeaderRowSpin.valueChanged.connect(lambda InV: self._SetActivePointerDirect("header", InV))
        LeftBar.addWidget(self._HeaderUpBtn)
        LeftBar.addWidget(self._HeaderDownBtn)
        LeftBar.addWidget(self._HeaderRowSpin)
        LeftBar.addStretch(1)
        LeftBox.addLayout(LeftBar)

        self._HeaderPreviewTable: QTableWidget = self._CreatePreviewTable(Container)
        LeftBox.addWidget(self._HeaderPreviewTable, stretch=1)
        SplitLayout.addLayout(LeftBox, stretch=1)

        # 右侧：表尾识别 5 行预览 + ↑/↓ 调整
        RightBox: QVBoxLayout = QVBoxLayout()
        RightBar: QHBoxLayout = QHBoxLayout()
        RightBar.addWidget(QLabel("表尾杂项（> 标记剔除起始行）：", Container))
        self._FooterUpBtn: QPushButton = QPushButton("↑", Container)
        self._FooterUpBtn.setObjectName("CompactToolButton")
        self._FooterUpBtn.setFixedWidth(32)
        self._FooterUpBtn.clicked.connect(lambda: self._AdjustActivePointer("footer", -1))
        self._FooterDownBtn: QPushButton = QPushButton("↓", Container)
        self._FooterDownBtn.setObjectName("CompactToolButton")
        self._FooterDownBtn.setFixedWidth(32)
        self._FooterDownBtn.clicked.connect(lambda: self._AdjustActivePointer("footer", 1))
        self._FooterRowSpin: QSpinBox = NoWheelSpinBox(Container)
        self._FooterRowSpin.setFixedWidth(72)
        self._FooterRowSpin.setPrefix("L")
        self._FooterRowSpin.valueChanged.connect(lambda InV: self._SetActivePointerDirect("footer", InV))
        RightBar.addWidget(self._FooterUpBtn)
        RightBar.addWidget(self._FooterDownBtn)
        RightBar.addWidget(self._FooterRowSpin)
        RightBar.addStretch(1)
        RightBox.addLayout(RightBar)

        self._FooterPreviewTable: QTableWidget = self._CreatePreviewTable(Container)
        RightBox.addWidget(self._FooterPreviewTable, stretch=1)
        SplitLayout.addLayout(RightBox, stretch=1)

        Layout.addLayout(SplitLayout, stretch=1)
        return Container

    @staticmethod
    def _CreatePreviewTable(InParent: QWidget) -> QTableWidget:
        Table: QTableWidget = QTableWidget(5, 1, InParent)
        Table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        Table.setSelectionMode(QAbstractItemView.NoSelection)
        Table.setWordWrap(False)
        Table.setTextElideMode(Qt.ElideRight)
        Table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        Table.verticalHeader().setVisible(False)
        Table.verticalHeader().setDefaultSectionSize(22)
        Table.horizontalHeader().setVisible(False)
        return Table

    def _SetupShortcuts(self) -> None:
        QShortcut(QKeySequence.Undo, self, activated=self._OnUndoClicked)
        QShortcut(QKeySequence.Redo, self, activated=self._OnRedoClicked)
        QShortcut(QKeySequence.SelectAll, self, activated=self._OnSelectAllRowsShortcut)
        QShortcut(QKeySequence(Qt.Key_Space), self, activated=self._OnToggleCheckedForSelectedRows)

    def _GetCurrentTabStatus(self) -> ETableReviewStatus:
        TabOrder = (
            ETableReviewStatus.Pending,
            ETableReviewStatus.Approved,
            ETableReviewStatus.Executed,
            ETableReviewStatus.Excluded,
        )
        Idx: int = self._StatusTabs.currentIndex()
        if 0 <= Idx < len(TabOrder):
            return TabOrder[Idx]
        return ETableReviewStatus.Pending

    def _OnSelectAllRowsShortcut(self) -> None:
        Status: ETableReviewStatus = self._GetCurrentTabStatus()
        Table: QTableWidget = self._TabTables[Status]
        Table.selectAll()

    def _OnToggleCheckedForSelectedRows(self) -> None:
        """按空格键快速切换当前高亮选中行的勾选状态，配合 Ctrl/Shift 多选高效批量勾选。"""
        Status: ETableReviewStatus = self._GetCurrentTabStatus()
        Table: QTableWidget = self._TabTables[Status]
        SelectedRows = [Idx.row() for Idx in Table.selectionModel().selectedRows()]
        if not SelectedRows:
            return
        bAllChecked: bool = all(
            Table.item(R, 0) is not None and Table.item(R, 0).checkState() == Qt.Checked
            for R in SelectedRows
        )
        NewState = Qt.Unchecked if bAllChecked else Qt.Checked
        for R in SelectedRows:
            Item = Table.item(R, 0)
            if Item is not None:
                Item.setCheckState(NewState)

    def SwitchProject(self, InNewProject: TableMergeProject) -> bool:
        """
        Description:
            切换当前审批窗口加载的 .tpfmerge 项目。切换前会弹窗询问用户是否保存前一个审批进度
            （是=保存后切换、否=不保存直接切换、取消=中止切换）。
        Arguments:
            InNewProject - Supplies: TableMergeProject，准备切换加载的新识别快照项目。
        Return:
            bool，完成切换返回 True，用户取消返回 False。
        Environment:
            必须在主界面线程调用。
        """
        Reply = QMessageBox.question(
            self,
            "切换审批快照",
            f"即将切换至新的审批文件：\n{os.path.basename(InNewProject.SnapshotPath)}\n\n是否在切换前保存当前审批进度？",
            QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel,
            QMessageBox.Yes,
        )
        if Reply == QMessageBox.Cancel:
            return False
        if Reply == QMessageBox.Yes:
            self._SaveProjectNow("切换前已保存原审批快照")

        self._Project = InNewProject
        self._bDirty = False
        self._SelectedRecordId = None
        self.setWindowTitle(f"表格合并识别审批 - {os.path.basename(InNewProject.SnapshotPath)}")
        self._MergeConflictCombo.setCurrentText(InNewProject.Config.ConflictPolicy)
        self._RefreshAllTabs()
        self.SnapshotSwitched.emit(InNewProject.SnapshotPath)
        self._StatusHintLabel.setText(f"已切换审批快照：{os.path.basename(InNewProject.SnapshotPath)}")
        return True

    def showEvent(self, InEvent: QShowEvent) -> None:
        super().showEvent(InEvent)
        if not self._bAdminDropInitialized and WinAdminDropService.IsRunningAsAdmin():
            self._bAdminDropInitialized = True
            WinAdminDropService.EnableAdminFileDropForHwnd(int(self.winId()))

    def nativeEvent(self, InEventType: bytes, InMessage: object):  # type: ignore[override]
        DroppedPaths: List[str] = WinAdminDropService.TryExtractDroppedFilesFromNativeMessage(
            InEventType, InMessage
        )
        if DroppedPaths:
            self._HandleDroppedSnapshotPaths(DroppedPaths)
            return True, 0
        return super().nativeEvent(InEventType, InMessage)

    def _HandleDroppedSnapshotPaths(self, InPaths: List[str]) -> bool:
        if self._MergeWorker is not None and self._MergeWorker.isRunning():
            self._StatusHintLabel.setText("合并执行中，暂不允许切换审批快照。")
            return False
        SnapPaths = [P for P in InPaths if P.lower().endswith(kMergeSnapshotSuffix)]
        if not SnapPaths:
            return False
        try:
            NewProject: TableMergeProject = TableMergeSnapshotService.LoadSnapshot(SnapPaths[0])
            self.SwitchProject(NewProject)
        except Exception as Err:
            self._StatusHintLabel.setText(f"加载新快照失败：{Err}")
        return True

    def dragEnterEvent(self, InEvent: QDragEnterEvent) -> None:
        if self._MergeWorker is not None and self._MergeWorker.isRunning():
            InEvent.ignore()
            return
        if InEvent.mimeData().hasUrls():
            Urls = [U.toLocalFile() for U in InEvent.mimeData().urls() if U.isLocalFile()]
            if any(P.lower().endswith(kMergeSnapshotSuffix) for P in Urls):
                InEvent.acceptProposedAction()
                return
        InEvent.ignore()

    def dropEvent(self, InEvent: QDropEvent) -> None:
        Urls = [U.toLocalFile() for U in InEvent.mimeData().urls() if U.isLocalFile()]
        if self._HandleDroppedSnapshotPaths(Urls):
            InEvent.acceptProposedAction()
            return
        InEvent.ignore()

    def _ApplyAutoSaveConfig(self) -> None:
        if self._AutoSaveCheck.isChecked():
            IntervalMs: int = max(1, self._AutoSaveMinSpin.value()) * 60 * 1000
            self._AutoSaveTimer.start(IntervalMs)
        else:
            self._AutoSaveTimer.stop()

    def _OnAutoSaveTimeout(self) -> None:
        if self._bDirty:
            self._SaveProjectNow("已自动保存审批进度")

    def _OnManualSaveClicked(self) -> None:
        self._SaveProjectNow("已手动保存快照")

    def _SaveProjectNow(self, InReason: str) -> None:
        try:
            TableMergeSnapshotService.SaveSnapshot(self._Project)
            self._bDirty = False
            TimeStr: str = datetime.now().strftime("%H:%M:%S")
            self._StatusHintLabel.setText(f"[{TimeStr}] {InReason}")
        except Exception as Err:
            self._StatusHintLabel.setText(f"保存快照失败：{Err}")

    def _GetSheetById(self, InRecordId: Optional[str]) -> Optional[TableSheetSnapshot]:
        if not InRecordId:
            return None
        for Sheet in self._Project.Sheets:
            if Sheet.RecordId == InRecordId:
                return Sheet
        return None

    def _RefreshAllTabs(self) -> None:
        FilterMode: str = self._ColorFilterCombo.currentText()
        TabOrder = (
            ETableReviewStatus.Pending,
            ETableReviewStatus.Approved,
            ETableReviewStatus.Executed,
            ETableReviewStatus.Excluded,
        )

        # 按“目标输出路径首次出现顺位 + 组内 MergeOrder”排序，保证同目标文件归组相邻展示
        GroupFirstOrder: Dict[str, int] = {}
        for S in sorted(self._Project.Sheets, key=lambda InS: (InS.MergeOrder, InS.OriginalOrder)):
            Key: str = os.path.normcase(os.path.abspath(S.TargetOutputPath))
            if Key not in GroupFirstOrder:
                GroupFirstOrder[Key] = S.MergeOrder

        for TabIdx, StatusEnum in enumerate(TabOrder):
            AllInStatus: List[TableSheetSnapshot] = [
                S for S in self._Project.Sheets if S.Status == StatusEnum
            ]
            self._StatusTabs.setTabText(TabIdx, f"{StatusEnum.value} ({len(AllInStatus)})")

            Filtered: List[TableSheetSnapshot] = []
            for S in AllInStatus:
                if FilterMode == "仅标黄重点核对" and not S.bHasWarning:
                    continue
                if FilterMode == "仅正常无预警" and S.bHasWarning:
                    continue
                Filtered.append(S)

            Filtered.sort(
                key=lambda InS: (
                    GroupFirstOrder.get(os.path.normcase(os.path.abspath(InS.TargetOutputPath)), 999999),
                    InS.MergeOrder,
                    InS.OriginalOrder,
                )
            )

            Table: QTableWidget = self._TabTables[StatusEnum]
            Table.blockSignals(True)
            try:
                Table.setRowCount(len(Filtered))
                self._TabRowRecordIds[StatusEnum] = [S.RecordId for S in Filtered]

                for RowIdx, Sheet in enumerate(Filtered):
                    CheckItem: QTableWidgetItem = QTableWidgetItem()
                    CheckItem.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    CheckItem.setCheckState(Qt.Unchecked)
                    Table.setItem(RowIdx, 0, CheckItem)

                    DataRowsCount: int = max(0, Sheet.FooterRow - Sheet.HeaderRow - 1)
                    FooterText: str = "无剔除" if Sheet.FooterRow > Sheet.MaxRow else f"L{Sheet.FooterRow}"
                    WarnAndRule: str = (
                        f"[预警] {'；'.join(Sheet.WarningReasons)} | {Sheet.RuleHitsSummary}"
                        if Sheet.bHasWarning
                        else Sheet.RuleHitsSummary
                    )
                    TargetDisplay: str = os.path.basename(Sheet.TargetOutputPath) or Sheet.TargetOutputPath
                    SourceDisplay: str = f"{os.path.basename(Sheet.SourceFilePath)} [{Sheet.SourceSheetName}]"

                    CellsData: Tuple[str, ...] = (
                        TargetDisplay,
                        f"#{Sheet.MergeOrder}",
                        SourceDisplay,
                        f"L{Sheet.HeaderRow}",
                        FooterText,
                        str(DataRowsCount),
                        WarnAndRule,
                    )
                    WarnBg: Optional[QColor] = QColor(kStatusWarnBg) if Sheet.bHasWarning else None
                    if WarnBg is not None:
                        CheckItem.setBackground(QBrush(WarnBg))

                    for Offset, TextVal in enumerate(CellsData, start=1):
                        Item: QTableWidgetItem = QTableWidgetItem(TextVal)
                        if Offset in (2, 4, 5, 6):
                            Item.setTextAlignment(Qt.AlignCenter)
                        else:
                            Item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
                        if WarnBg is not None:
                            Item.setBackground(QBrush(WarnBg))
                        Item.setToolTip(
                            Sheet.TargetOutputPath if Offset == 1 else (Sheet.SourceFilePath if Offset == 3 else TextVal)
                        )
                        Table.setItem(RowIdx, Offset, Item)
            finally:
                Table.blockSignals(False)

        self._UndoBtn.setEnabled(len(self._Project.UndoStack) > 0)
        self._RedoBtn.setEnabled(len(self._Project.RedoStack) > 0)
        self._RefreshPreviewWidgets()

    def _OnTabSelectionChanged(self, InStatus: ETableReviewStatus) -> None:
        Table: QTableWidget = self._TabTables[InStatus]
        SelectedRows = Table.selectionModel().selectedRows()
        if not SelectedRows:
            return
        RowIdx: int = SelectedRows[0].row()
        RecordIds = self._TabRowRecordIds[InStatus]
        if 0 <= RowIdx < len(RecordIds):
            self._SelectedRecordId = RecordIds[RowIdx]
            self._RefreshPreviewWidgets()

    def _RefreshPreviewWidgets(self) -> None:
        Sheet: Optional[TableSheetSnapshot] = self._GetSheetById(self._SelectedRecordId)
        bHasSheet: bool = Sheet is not None
        for W in (
            self._HeaderUpBtn,
            self._HeaderDownBtn,
            self._HeaderRowSpin,
            self._FooterUpBtn,
            self._FooterDownBtn,
            self._FooterRowSpin,
        ):
            W.setEnabled(bHasSheet)

        if Sheet is None:
            self._PreviewInfoLabel.setText("请在上方列表点击任意工作表查看表头与表尾 5 行识别预览")
            self._PreviewWarnLabel.setVisible(False)
            self._HeaderPreviewTable.setRowCount(0)
            self._FooterPreviewTable.setRowCount(0)
            return

        self._PreviewInfoLabel.setText(
            f"当前预览：{os.path.basename(Sheet.SourceFilePath)} [{Sheet.SourceSheetName}]"
            f"  |  总行数：{Sheet.MaxRow}  |  输出至：{os.path.basename(Sheet.TargetOutputPath)}"
        )
        if Sheet.bHasWarning:
            self._PreviewWarnLabel.setText("标黄预警原因：" + "；".join(Sheet.WarningReasons))
            self._PreviewWarnLabel.setVisible(True)
        else:
            self._PreviewWarnLabel.setVisible(False)

        self._bSuppressPreviewSpin = True
        try:
            MaxHeader: int = max(1, min(Sheet.MaxRow, Sheet.FooterRow - 1))
            self._HeaderRowSpin.setRange(1, MaxHeader)
            self._HeaderRowSpin.setValue(Sheet.HeaderRow)

            MinFooter: int = min(Sheet.MaxRow + 1, Sheet.HeaderRow + 1)
            self._FooterRowSpin.setRange(MinFooter, Sheet.MaxRow + 1)
            self._FooterRowSpin.setValue(Sheet.FooterRow)
        finally:
            self._bSuppressPreviewSpin = False

        self._PopulateFiveRowPreview(
            self._HeaderPreviewTable,
            Sheet.GetPreviewRows(Sheet.HeaderRow, InOptRadius=2),
            kHeaderHighlightBg,
        )
        self._PopulateFiveRowPreview(
            self._FooterPreviewTable,
            Sheet.GetPreviewRows(Sheet.FooterRow, InOptRadius=2),
            kFooterHighlightBg,
        )

    @staticmethod
    def _PopulateFiveRowPreview(
        InTable: QTableWidget,
        InRows: List[Tuple[int, bool, List[str]]],
        InHighlightHex: str,
    ) -> None:
        MaxCols: int = max((len(Cells) for _, _, Cells in InRows), default=1)
        MaxCols = max(1, min(MaxCols, 30))
        InTable.setRowCount(len(InRows))
        InTable.setColumnCount(MaxCols + 1)
        InTable.setColumnWidth(0, 46)

        HighlightBrush: QBrush = QBrush(QColor(InHighlightHex))
        for RowIdx, (PhysicalRow, bIsCenter, Texts) in enumerate(InRows):
            Prefix: str = f"> L{PhysicalRow}" if bIsCenter else (f"  L{PhysicalRow}" if PhysicalRow >= 1 else "")
            MarkItem: QTableWidgetItem = QTableWidgetItem(Prefix)
            MarkItem.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            if bIsCenter:
                MarkItem.setBackground(HighlightBrush)
                MarkItem.setForeground(QBrush(QColor(kSolarizedBlue)))
            InTable.setItem(RowIdx, 0, MarkItem)

            for ColIdx in range(MaxCols):
                CellText: str = Texts[ColIdx] if ColIdx < len(Texts) else ""
                CellItem: QTableWidgetItem = QTableWidgetItem(CellText)
                CellItem.setToolTip(CellText)
                if bIsCenter:
                    CellItem.setBackground(HighlightBrush)
                    CellItem.setForeground(QBrush(QColor(kSolarizedBase01)))
                InTable.setItem(RowIdx, ColIdx + 1, CellItem)

    def _AdjustActivePointer(self, InKind: str, InDelta: int) -> None:
        Sheet: Optional[TableSheetSnapshot] = self._GetSheetById(self._SelectedRecordId)
        if Sheet is None:
            return
        NewVal: int = (Sheet.HeaderRow if InKind == "header" else Sheet.FooterRow) + InDelta
        self._SetActivePointerDirect(InKind, NewVal)

    def _SetActivePointerDirect(self, InKind: str, InNewRow: int) -> None:
        if self._bSuppressPreviewSpin:
            return
        Sheet: Optional[TableSheetSnapshot] = self._GetSheetById(self._SelectedRecordId)
        if Sheet is None:
            return

        if InKind == "header":
            Clamped: int = max(1, min(Sheet.FooterRow - 1, min(Sheet.MaxRow, InNewRow)))
            if Clamped == Sheet.HeaderRow:
                return
            self._Project.PushUndoSnapshot()
            Sheet.HeaderRow = Clamped
        else:
            Clamped = max(Sheet.HeaderRow + 1, min(Sheet.MaxRow + 1, InNewRow))
            if Clamped == Sheet.FooterRow:
                return
            self._Project.PushUndoSnapshot()
            Sheet.FooterRow = Clamped

        self._bDirty = True
        self._RefreshAllTabs()

    def _GetCheckedRecordIds(self, InStatus: ETableReviewStatus) -> List[str]:
        """获取待操作条目 ID：优先取复选框勾选项；若未勾选复选框则取 Ctrl/Shift/Ctrl+A 高亮选中行。"""
        Table: QTableWidget = self._TabTables[InStatus]
        RecordIds = self._TabRowRecordIds[InStatus]
        Checked: List[str] = []
        for RowIdx in range(Table.rowCount()):
            Item = Table.item(RowIdx, 0)
            if Item is not None and Item.checkState() == Qt.Checked and RowIdx < len(RecordIds):
                Checked.append(RecordIds[RowIdx])
        if Checked:
            return Checked

        SelectedRows = sorted({Idx.row() for Idx in Table.selectionModel().selectedRows()})
        return [RecordIds[R] for R in SelectedRows if 0 <= R < len(RecordIds)]

    def _OnToggleSelectAll(self, InStatus: ETableReviewStatus) -> None:
        Table: QTableWidget = self._TabTables[InStatus]
        if Table.rowCount() == 0:
            return
        bAllChecked: bool = all(
            Table.item(R, 0) is not None and Table.item(R, 0).checkState() == Qt.Checked
            for R in range(Table.rowCount())
        )
        TargetState = Qt.Unchecked if bAllChecked else Qt.Checked
        for RowIdx in range(Table.rowCount()):
            Item = Table.item(RowIdx, 0)
            if Item is not None:
                Item.setCheckState(TargetState)

    def _OnApproveSelected(self) -> None:
        self._OnChangeStatus(ETableReviewStatus.Pending, ETableReviewStatus.Approved)

    def _OnExcludeSelected(self) -> None:
        self._OnChangeStatus(ETableReviewStatus.Pending, ETableReviewStatus.Excluded)

    def _OnChangeStatus(self, InFromStatus: ETableReviewStatus, InToStatus: ETableReviewStatus) -> None:
        CheckedIds: List[str] = self._GetCheckedRecordIds(InFromStatus)
        if not CheckedIds:
            self._StatusHintLabel.setText("请先勾选需要操作的工作表。")
            return
        self._Project.PushUndoSnapshot()
        IdSet: Set[str] = set(CheckedIds)
        for Sheet in self._Project.Sheets:
            if Sheet.RecordId in IdSet:
                Sheet.Status = InToStatus
        self._bDirty = True
        self._RefreshAllTabs()
        self._StatusHintLabel.setText(f"已将 {len(CheckedIds)} 张表转入【{InToStatus.value}】")

    def _OnMoveOrder(self, InStatus: ETableReviewStatus, InDirection: int) -> None:
        """在同目标输出文件分组内上移或下移当前选中工作表的合并顺位。"""
        Sheet: Optional[TableSheetSnapshot] = self._GetSheetById(self._SelectedRecordId)
        if Sheet is None or Sheet.Status != InStatus:
            self._StatusHintLabel.setText("请先点击选中一条要调整顺位的工作表。")
            return

        GroupKey: str = os.path.normcase(os.path.abspath(Sheet.TargetOutputPath))
        SameGroupSheets: List[TableSheetSnapshot] = sorted(
            [
                S
                for S in self._Project.Sheets
                if os.path.normcase(os.path.abspath(S.TargetOutputPath)) == GroupKey
            ],
            key=lambda InS: (InS.MergeOrder, InS.OriginalOrder),
        )
        CurrentPos: int = next((I for I, S in enumerate(SameGroupSheets) if S.RecordId == Sheet.RecordId), -1)
        SwapPos: int = CurrentPos + InDirection
        if CurrentPos < 0 or not (0 <= SwapPos < len(SameGroupSheets)):
            return

        self._Project.PushUndoSnapshot()
        OtherSheet: TableSheetSnapshot = SameGroupSheets[SwapPos]
        Sheet.MergeOrder, OtherSheet.MergeOrder = OtherSheet.MergeOrder, Sheet.MergeOrder
        self._bDirty = True
        self._RefreshAllTabs()

    def _OnResetOriginalOrder(self) -> None:
        self._Project.PushUndoSnapshot()
        for Sheet in self._Project.Sheets:
            Sheet.MergeOrder = Sheet.OriginalOrder
        self._bDirty = True
        self._RefreshAllTabs()
        self._StatusHintLabel.setText("已恢复所有工作表的原始导入合并顺序。")

    def _OnUndoClicked(self) -> None:
        if self._Project.Undo():
            self._bDirty = True
            self._RefreshAllTabs()
            self._StatusHintLabel.setText("已撤销上一步操作 (Ctrl+Z)")

    def _OnRedoClicked(self) -> None:
        if self._Project.Redo():
            self._bDirty = True
            self._RefreshAllTabs()
            self._StatusHintLabel.setText("已重做操作 (Ctrl+Y)")

    def _SetMergeRunningState(self, InbRunning: bool) -> None:
        self._ExecuteMergeBtn.setEnabled(not InbRunning)
        self._StopMergeBtn.setEnabled(InbRunning)
        self._MergeConflictCombo.setEnabled(not InbRunning)
        self._MergeDryRunCheck.setEnabled(not InbRunning)

    def _OnExecuteMergeClicked(self) -> None:
        if self._MergeWorker is not None and self._MergeWorker.isRunning():
            return

        CheckedIds: List[str] = self._GetCheckedRecordIds(ETableReviewStatus.Approved)
        if not CheckedIds:
            QMessageBox.information(self, "提示", "请先在“已审批”标签页中勾选要执行合并的工作表。")
            return

        SelectedSet: Set[str] = set(CheckedIds)
        TargetKeys: Set[str] = {
            os.path.normcase(os.path.abspath(S.TargetOutputPath))
            for S in self._Project.Sheets
            if S.RecordId in SelectedSet
        }
        PendingInSameTarget: int = sum(
            1
            for S in self._Project.Sheets
            if S.Status == ETableReviewStatus.Pending
            and os.path.normcase(os.path.abspath(S.TargetOutputPath)) in TargetKeys
        )
        if PendingInSameTarget > 0:
            Reply = QMessageBox.question(
                self,
                "存在未审批工作表",
                f"所选输出目标中仍有 {PendingInSameTarget} 张工作表处于“待审批”状态。\n是否仅先合并当前勾选的 {len(CheckedIds)} 张已审批工作表？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if Reply != QMessageBox.Yes:
                return

        Policy: EConflictPolicy = self._MergeConflictCombo.currentData()
        bDryRun: bool = self._MergeDryRunCheck.isChecked()
        self._Project.Config.ConflictPolicy = Policy.value
        self._Project.PushUndoSnapshot()

        self._SetMergeRunningState(True)
        self._StatusHintLabel.setText(f"正在后台合并 {len(SelectedSet)} 张工作表...")

        Worker: TableMergeExecuteWorkerThread = TableMergeExecuteWorkerThread(
            InProject=self._Project,
            InSelectedRecordIds=SelectedSet,
            InConflictPolicy=Policy,
            InbDryRun=bDryRun,
            InLogsDir=self._Settings.LogsDir,
            InbShowLongPathPrefixInLog=self._Settings.bShowLongPathPrefixInLog,
            InOptExcelStyleConfig=self._Settings.BuildExcelStyleConfig(),
        )
        Worker.ProgressUpdated.connect(self._OnMergeWorkerProgress)
        Worker.MergeFinished.connect(self._OnMergeWorkerFinished)
        self._MergeWorker = Worker
        Worker.start()

    def _OnStopMergeClicked(self) -> None:
        if self._MergeWorker is not None and self._MergeWorker.isRunning():
            self._StopMergeBtn.setEnabled(False)
            self._StatusHintLabel.setText("正在请求停止表格合并...")
            self._MergeWorker.RequestStop()

    def _OnMergeWorkerProgress(self, InSnapshot: TaskProgressSnapshot) -> None:
        self._StatusHintLabel.setText(
            f"正在合并 [{InSnapshot.CurrentTaskIndex}/{InSnapshot.TotalTaskCount}] "
            f"({InSnapshot.OverallPercent}%)：{InSnapshot.CurrentItemLabel}"
        )

    def _OnMergeWorkerFinished(
        self,
        InResultRows: List[ExecutionLogRow],
        InExportedLogPath: str,
        InErrMsg: str,
        InbWasCancelled: bool,
    ) -> None:
        self._SetMergeRunningState(False)
        self._MergeWorker = None
        if InExportedLogPath:
            self.MergeLogExported.emit(InExportedLogPath)

        self._bDirty = False
        self._RefreshAllTabs()

        TimeStr: str = datetime.now().strftime("%H:%M:%S")
        if InErrMsg:
            self._StatusHintLabel.setText(f"[{TimeStr}] 合并结束，附加提示：{InErrMsg}")
        elif InbWasCancelled:
            self._StatusHintLabel.setText(f"[{TimeStr}] 表格合并已停止并同步保存快照")
        else:
            self._StatusHintLabel.setText(f"[{TimeStr}] 合并完成并已同步更新快照")

        TotalCnt: int = len(InResultRows)
        PureOk: int = sum(1 for R in InResultRows if R.Status in (ETaskStatus.Success.value, ETaskStatus.DryRun.value))
        RenamedOk: int = sum(1 for R in InResultRows if R.Status == ETaskStatus.SuccessRenamed.value)
        FailedCnt: int = sum(1 for R in InResultRows if R.Status in (ETaskStatus.Failed.value, ETaskStatus.Invalid.value))
        SkippedCnt: int = sum(1 for R in InResultRows if R.Status == ETaskStatus.Skipped.value)
        CancelledCnt: int = sum(1 for R in InResultRows if R.Status == ETaskStatus.Cancelled.value)

        SummaryLines: List[str] = [
            f"本次共处理：{TotalCnt} 张工作表",
            f"成功：{PureOk + RenamedOk} 张" + (f"（含“成功但重命名”：{RenamedOk} 张）" if RenamedOk else ""),
            f"失败：{FailedCnt} 张",
        ]
        if SkippedCnt:
            SummaryLines.append(f"跳过：{SkippedCnt} 张")
        if CancelledCnt:
            SummaryLines.append(f"已取消：{CancelledCnt} 张")
        if InExportedLogPath:
            SummaryLines.append(f"\n日志已保存至：\n{InExportedLogPath}")
        TitleText: str = "表格合并已停止" if InbWasCancelled else "表格合并执行完成"
        QMessageBox.information(self, TitleText, "\n".join(SummaryLines))

    def closeEvent(self, InEvent) -> None:
        self._AutoSaveTimer.stop()
        if self._MergeWorker is not None and self._MergeWorker.isRunning():
            self._MergeWorker.RequestStop()
            self._MergeWorker.wait(3000)
            self._MergeWorker = None
        if self._bDirty:
            self._SaveProjectNow("关闭前已自动保存快照")
        InEvent.accept()
