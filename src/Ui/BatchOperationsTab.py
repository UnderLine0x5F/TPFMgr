# -*- coding: utf-8 -*-
"""批量操作标签页组件：封装多级菜单、拖拽/快捷合并、单元格预览、任务表、双进度条与明细日志。"""

from datetime import datetime
import os
from typing import Dict, List, Optional, Tuple

from PyQt5.QtCore import Qt, QTimer, pyqtSignal
from PyQt5.QtGui import QBrush, QColor, QResizeEvent, QTextCursor
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QAbstractScrollArea,
    QAction,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.Core.Constants import (
    EConflictPolicy,
    EFunctionType,
    ELogLevel,
    ETaskStatus,
    kMergeSnapshotSuffix,
)
from src.Core.Models import LogRecordEntry, MenuNode, TaskItem, TaskProgressSnapshot
from src.Core.TableMergeModels import TableMergeConfig, TableMergeProject
from src.Services.ExcelService import ExcelService
from src.Services.SettingsService import AppSettings, SettingsService
from src.Services.SystemShellService import OpenPathWithSystemDefault
from src.Services.TableMergeSnapshotService import TableMergeSnapshotService
from src.Ui.SolarizedTheme import (
    kSolarizedBase00,
    kSolarizedBlue,
    kSolarizedGreen,
    kSolarizedOrange,
    kSolarizedRed,
    kStatusErrorBg,
    kStatusSuccessBg,
    kStatusWarnBg,
)
from src.Ui.TableMergeOptionsPanel import TableMergeOptionsPanel
from src.Ui.TableMergeReviewDialog import TableMergeReviewDialog
from src.Ui.TableMergeWorker import TableRecognizeWorkerThread
from src.Ui.TaskWorker import TaskWorkerThread


# 单元格预览框展开态高度约束（单位：视觉文本行）与边框/内边距补偿像素
kCellPreviewMinLines: int = 1
kCellPreviewMaxLines: int = 5
kCellPreviewChromeHeightPx: int = 12

# 多级功能菜单树定义：后续新增二级/三级菜单仅需在此扩展 Children 节点
kFunctionMenuTree: Tuple[MenuNode, ...] = (
    MenuNode(Title=EFunctionType.BatchCopy.value, FunctionType=EFunctionType.BatchCopy),
    MenuNode(Title=EFunctionType.BatchDelete.value, FunctionType=EFunctionType.BatchDelete),
    MenuNode(Title=EFunctionType.BatchExtract.value, FunctionType=EFunctionType.BatchExtract),
    MenuNode(Title=EFunctionType.BatchCompress.value, FunctionType=EFunctionType.BatchCompress),
    MenuNode(Title=EFunctionType.PdfMerge.value, FunctionType=EFunctionType.PdfMerge),
    MenuNode(Title=EFunctionType.TableMerge.value, FunctionType=EFunctionType.TableMerge),
)


class BatchOperationsTab(QWidget):
    """独立的“批量操作”标签页，封装任务列表管理、快捷合并、后台执行调度与日志展示。"""

    RunningStateChanged = pyqtSignal(bool)
    LogEmittedForFile = pyqtSignal(object, str)  # (ELogLevel, Message)

    def __init__(self, InSettings: AppSettings, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self._Settings: AppSettings = InSettings
        self._CurrentFunction: EFunctionType = EFunctionType.BatchCopy
        self._Tasks: List[TaskItem] = []
        self._TaskIdToRow: Dict[int, int] = {}
        self._NextTaskId: int = 1
        self._Worker: Optional[TaskWorkerThread] = None
        self._RecognizeWorker: Optional[TableRecognizeWorkerThread] = None
        self._ActiveReviewDialog: Optional[TableMergeReviewDialog] = None
        self._LastExportedLogPath: str = ""
        self._LastSnapshotPath: str = ""
        self._bQuickMergeMode: bool = False
        self._bCellPreviewExpanded: bool = False
        self._bSuppressColumnWidthSave: bool = False

        self._ColumnSaveTimer: QTimer = QTimer(self)
        self._ColumnSaveTimer.setSingleShot(True)
        self._ColumnSaveTimer.setInterval(400)
        self._ColumnSaveTimer.timeout.connect(self._PersistSettingsSilently)

        self._MergeRuleSaveTimer: QTimer = QTimer(self)
        self._MergeRuleSaveTimer.setSingleShot(True)
        self._MergeRuleSaveTimer.setInterval(400)
        self._MergeRuleSaveTimer.timeout.connect(self._PersistSettingsSilently)

        self._BuildUi()
        self.ApplySettings(InSettings)
        self._ApplyFunctionSelection(EFunctionType.BatchCopy, EFunctionType.BatchCopy.value)

    @property
    def bIsTaskRunning(self) -> bool:
        return (self._Worker is not None and self._Worker.isRunning()) or (
            self._RecognizeWorker is not None and self._RecognizeWorker.isRunning()
        )

    def _BuildUi(self) -> None:
        TabLayout: QVBoxLayout = QVBoxLayout(self)
        TabLayout.setContentsMargins(8, 8, 8, 8)
        TabLayout.setSpacing(6)

        # 1. 顶部工具栏卡片
        TopCard: QFrame = QFrame(self)
        TopCard.setObjectName("TopToolbarCard")
        TopLayout: QHBoxLayout = QHBoxLayout(TopCard)
        TopLayout.setContentsMargins(10, 7, 10, 7)
        TopLayout.setSpacing(8)

        FuncLabel: QLabel = QLabel("功能选择：", TopCard)
        FuncLabel.setObjectName("SectionLabel")
        TopLayout.addWidget(FuncLabel)

        self._FunctionMenuButton: QPushButton = QPushButton(TopCard)
        self._FunctionMenuButton.setObjectName("FunctionMenuButton")
        self._FunctionMenu: QMenu = QMenu(TopCard)
        self._PopulateMultiLevelMenu(self._FunctionMenu, kFunctionMenuTree, "")
        self._FunctionMenuButton.setMenu(self._FunctionMenu)
        TopLayout.addWidget(self._FunctionMenuButton)

        self._GenerateTemplateBtn: QPushButton = QPushButton("生成模板", TopCard)
        self._GenerateTemplateBtn.setObjectName("AccentButton")
        self._GenerateTemplateBtn.clicked.connect(self._OnGenerateTemplateClicked)
        TopLayout.addWidget(self._GenerateTemplateBtn)

        self._ConflictLabel: QLabel = QLabel("已有文件：", TopCard)
        self._ConflictLabel.setObjectName("SectionLabel")
        TopLayout.addWidget(self._ConflictLabel)

        self._ConflictCombo: QComboBox = QComboBox(TopCard)
        for Policy in EConflictPolicy:
            self._ConflictCombo.addItem(Policy.value, Policy)
        self._ConflictCombo.setCurrentText(EConflictPolicy.Rename.value)
        TopLayout.addWidget(self._ConflictCombo)

        self._UseArchiveNameCheck: QCheckBox = QCheckBox("是否以压缩包命名", TopCard)
        self._UseArchiveNameCheck.setChecked(True)
        self._UseArchiveNameCheck.stateChanged.connect(self._OnUseArchiveNameToggled)
        TopLayout.addWidget(self._UseArchiveNameCheck)

        self._DryRunCheck: QCheckBox = QCheckBox("仅预览(DryRun)", TopCard)
        self._DryRunCheck.setToolTip("勾选后仅校验并模拟执行，不实际复制、删除、解压或生成 PDF")
        TopLayout.addWidget(self._DryRunCheck)

        TopLayout.addStretch(1)

        self._ImportExcelBtn: QPushButton = QPushButton("导入 Excel", TopCard)
        self._ImportExcelBtn.clicked.connect(self._OnImportExcelClicked)
        TopLayout.addWidget(self._ImportExcelBtn)
        TabLayout.addWidget(TopCard)

        # 1.5 表格合并专属规则配置面板
        self._TableMergeOptionsPanel: TableMergeOptionsPanel = TableMergeOptionsPanel(self)
        self._TableMergeOptionsPanel.setVisible(False)
        self._TableMergeOptionsPanel.ConfigChanged.connect(self._OnTableMergeOptionsChanged)
        TabLayout.addWidget(self._TableMergeOptionsPanel)

        # 2. 拖拽提示与列表操作条
        self._DropBanner: QFrame = QFrame(self)
        self._DropBanner.setObjectName("DropHintBanner")
        BannerLayout: QHBoxLayout = QHBoxLayout(self._DropBanner)
        BannerLayout.setContentsMargins(12, 8, 12, 8)
        BannerLayout.setSpacing(8)

        self._DropHintLabel: QLabel = QLabel(
            "将 .xlsx 文件拖入此窗口即可解析填入下方列表（拖入后不会立即执行）",
            self._DropBanner,
        )
        self._DropHintLabel.setObjectName("HintLabel")
        BannerLayout.addWidget(self._DropHintLabel)

        # 快捷合并模式双输入框
        self._QuickMergeContainer: QWidget = QWidget(self._DropBanner)
        self._QuickMergeContainer.setStyleSheet("background-color: transparent;")
        QuickLayout: QHBoxLayout = QHBoxLayout(self._QuickMergeContainer)
        QuickLayout.setContentsMargins(0, 0, 0, 0)
        QuickLayout.setSpacing(6)

        QuickLayout.addWidget(QLabel("保存目录：", self._QuickMergeContainer))
        self._QuickSaveDirEdit: QLineEdit = QLineEdit(self._QuickMergeContainer)
        self._QuickSaveDirEdit.setPlaceholderText("合并输出目录")
        self._QuickSaveDirEdit.setMinimumWidth(160)
        self._QuickSaveDirEdit.returnPressed.connect(self._QuickSaveDirEdit.clearFocus)
        self._QuickSaveDirEdit.editingFinished.connect(self._OnQuickMergeTargetEdited)
        QuickLayout.addWidget(self._QuickSaveDirEdit, stretch=1)

        self._QuickBrowseDirBtn: QPushButton = QPushButton("...", self._QuickMergeContainer)
        self._QuickBrowseDirBtn.setObjectName("CompactToolButton")
        self._QuickBrowseDirBtn.setFixedWidth(28)
        self._QuickBrowseDirBtn.setToolTip("选择快捷合并保存目录")
        self._QuickBrowseDirBtn.clicked.connect(self._OnQuickBrowseSaveDirClicked)
        QuickLayout.addWidget(self._QuickBrowseDirBtn)

        QuickLayout.addWidget(QLabel("合并文件名：", self._QuickMergeContainer))
        self._QuickSaveNameEdit: QLineEdit = QLineEdit(self._QuickMergeContainer)
        self._QuickSaveNameEdit.setPlaceholderText("输入合并后文件名")
        self._QuickSaveNameEdit.setMinimumWidth(140)
        self._QuickSaveNameEdit.returnPressed.connect(self._QuickSaveNameEdit.clearFocus)
        self._QuickSaveNameEdit.editingFinished.connect(self._OnQuickMergeTargetEdited)
        QuickLayout.addWidget(self._QuickSaveNameEdit, stretch=1)

        self._QuickMergeContainer.setVisible(False)
        BannerLayout.addWidget(self._QuickMergeContainer, stretch=1)
        BannerLayout.addStretch(0)

        self._DeleteSelectedBtn: QPushButton = QPushButton("删除选中项", self._DropBanner)
        self._DeleteSelectedBtn.clicked.connect(self._OnDeleteSelectedClicked)
        BannerLayout.addWidget(self._DeleteSelectedBtn)

        self._ClearListBtn: QPushButton = QPushButton("清空列表", self._DropBanner)
        self._ClearListBtn.clicked.connect(self._OnClearListClicked)
        BannerLayout.addWidget(self._ClearListBtn)

        self._RunBtn: QPushButton = QPushButton("开始执行", self._DropBanner)
        self._RunBtn.setObjectName("PrimaryButton")
        self._RunBtn.clicked.connect(self._OnStartExecutionClicked)
        BannerLayout.addWidget(self._RunBtn)

        self._PauseBtn: QPushButton = QPushButton("暂停", self._DropBanner)
        self._PauseBtn.setEnabled(False)
        self._PauseBtn.clicked.connect(self._OnTogglePauseClicked)
        BannerLayout.addWidget(self._PauseBtn)

        self._StopBtn: QPushButton = QPushButton("立刻停止", self._DropBanner)
        self._StopBtn.setObjectName("DangerButton")
        self._StopBtn.setEnabled(False)
        self._StopBtn.clicked.connect(self._OnStopExecutionClicked)
        BannerLayout.addWidget(self._StopBtn)
        TabLayout.addWidget(self._DropBanner)

        # 3. 中部可拖拽分割区（上：单元格预览栏 + 任务列表，下：实时明细日志）
        Splitter: QSplitter = QSplitter(Qt.Vertical, self)
        TableContainer: QWidget = QWidget(Splitter)
        TableContainerLayout: QVBoxLayout = QVBoxLayout(TableContainer)
        TableContainerLayout.setContentsMargins(0, 0, 0, 0)
        TableContainerLayout.setSpacing(4)

        PreviewBar: QFrame = QFrame(TableContainer)
        PreviewBar.setObjectName("TopToolbarCard")
        PreviewBarLayout: QHBoxLayout = QHBoxLayout(PreviewBar)
        PreviewBarLayout.setContentsMargins(8, 3, 8, 3)
        PreviewBarLayout.setSpacing(6)

        self._CellPreviewColLabel: QLabel = QLabel("单元格预览：", PreviewBar)
        self._CellPreviewColLabel.setObjectName("SectionLabel")
        self._CellPreviewColLabel.setFixedWidth(92)
        PreviewBarLayout.addWidget(self._CellPreviewColLabel, alignment=Qt.AlignTop)

        self._CellPreviewEdit: QPlainTextEdit = QPlainTextEdit(PreviewBar)
        self._CellPreviewEdit.setPlaceholderText("点击下方任意单元格，此处可完整预览并自由使用 Home/End 查看（修改不影响表格）")
        self._CellPreviewEdit.setLineWrapMode(QPlainTextEdit.NoWrap)
        self._CellPreviewEdit.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._CellPreviewEdit.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._CellPreviewEdit.setFixedHeight(26)
        self._CellPreviewEdit.setStyleSheet(
            "QPlainTextEdit { background-color: #fdf6e3; color: #586e75; border: 1px solid #c9bfa8; border-radius: 3px; padding: 2px 6px; }"
        )
        self._CellPreviewEdit.textChanged.connect(self._ScheduleAdjustCellPreviewHeight)
        PreviewBarLayout.addWidget(self._CellPreviewEdit, stretch=1)

        self._CellPreviewToggleBtn: QPushButton = QPushButton("▼", PreviewBar)
        self._CellPreviewToggleBtn.setObjectName("CompactToolButton")
        self._CellPreviewToggleBtn.setFixedWidth(28)
        self._CellPreviewToggleBtn.setToolTip("展开/折叠单元格预览框（展开后 1~5 行自适应换行）")
        self._CellPreviewToggleBtn.clicked.connect(self._OnToggleCellPreviewExpanded)
        PreviewBarLayout.addWidget(self._CellPreviewToggleBtn, alignment=Qt.AlignTop)
        TableContainerLayout.addWidget(PreviewBar)

        self._TaskTable: QTableWidget = QTableWidget(0, 6, TableContainer)
        self._TaskTable.setHorizontalHeaderLabels(
            ["#", "来源文件(行)", "源路径", "目标路径", "状态", "明细说明"]
        )
        self._TaskTable.setAlternatingRowColors(True)
        self._TaskTable.setSelectionBehavior(QAbstractItemView.SelectRows)
        self._TaskTable.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self._TaskTable.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self._TaskTable.verticalHeader().setVisible(False)
        self._TaskTable.verticalHeader().setDefaultSectionSize(24)
        self._TaskTable.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self._TaskTable.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._TaskTable.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._TaskTable.setWordWrap(False)
        self._TaskTable.setTextElideMode(Qt.ElideRight)

        HeaderView: QHeaderView = self._TaskTable.horizontalHeader()
        HeaderView.setStretchLastSection(False)
        for ColIdx in range(self._TaskTable.columnCount()):
            HeaderView.setSectionResizeMode(ColIdx, QHeaderView.Interactive)
        HeaderView.sectionResized.connect(self._OnBatchTableColumnResized)
        self._TaskTable.currentCellChanged.connect(self._OnTaskTableCurrentCellChanged)
        self._TaskTable.cellClicked.connect(self._OnTaskTableCellClicked)
        TableContainerLayout.addWidget(self._TaskTable, stretch=1)
        Splitter.addWidget(TableContainer)

        # 下方日志面板
        LogContainer: QWidget = QWidget(Splitter)
        LogLayout: QVBoxLayout = QVBoxLayout(LogContainer)
        LogLayout.setContentsMargins(0, 4, 0, 0)
        LogLayout.setSpacing(6)

        LogHeaderLayout: QHBoxLayout = QHBoxLayout()
        LogTitle: QLabel = QLabel("运行明细日志", LogContainer)
        LogTitle.setObjectName("SectionLabel")
        LogHeaderLayout.addWidget(LogTitle)
        LogHeaderLayout.addStretch(1)

        self._OpenReviewDirBtn: QPushButton = QPushButton("打开审批目录", LogContainer)
        self._OpenReviewDirBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.MergeReviewDir, "识别结果目录"))
        LogHeaderLayout.addWidget(self._OpenReviewDirBtn)

        self._OpenReviewBtn: QPushButton = QPushButton("打开审批", LogContainer)
        self._OpenReviewBtn.setEnabled(False)
        self._OpenReviewBtn.setToolTip("打开最近识别或拖入的 .tpfmerge 审批快照")
        self._OpenReviewBtn.clicked.connect(self._OnOpenLastReviewClicked)
        LogHeaderLayout.addWidget(self._OpenReviewBtn)

        self._OpenTemplateDirBtn: QPushButton = QPushButton("打开模板目录", LogContainer)
        self._OpenTemplateDirBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.TemplateDir, "模板目录"))
        LogHeaderLayout.addWidget(self._OpenTemplateDirBtn)

        self._OpenLogsDirBtn: QPushButton = QPushButton("打开日志目录", LogContainer)
        self._OpenLogsDirBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.LogsDir, "日志目录"))
        LogHeaderLayout.addWidget(self._OpenLogsDirBtn)

        self._OpenLastLogBtn: QPushButton = QPushButton("打开日志", LogContainer)
        self._OpenLastLogBtn.setEnabled(False)
        self._OpenLastLogBtn.setToolTip("打开最近一次批量执行自动导出的 Excel 日志文件")
        self._OpenLastLogBtn.clicked.connect(self._OnOpenLastLogClicked)
        LogHeaderLayout.addWidget(self._OpenLastLogBtn)

        self._ClearLogBtn: QPushButton = QPushButton("清空日志", LogContainer)
        self._ClearLogBtn.clicked.connect(lambda: self._LogViewer.clear())
        LogHeaderLayout.addWidget(self._ClearLogBtn)
        LogLayout.addLayout(LogHeaderLayout)

        self._LogViewer: QPlainTextEdit = QPlainTextEdit(LogContainer)
        self._LogViewer.setObjectName("LogViewer")
        self._LogViewer.setReadOnly(True)
        self._LogViewer.setMaximumBlockCount(self._Settings.UiMaxLogLines)
        LogLayout.addWidget(self._LogViewer)

        Splitter.addWidget(LogContainer)
        Splitter.setSizes([410, 210])
        TabLayout.addWidget(Splitter, stretch=1)

        # 4. 底部双进度条卡片
        ProgressCard: QFrame = QFrame(self)
        ProgressCard.setObjectName("ProgressCard")
        ProgressLayout: QVBoxLayout = QVBoxLayout(ProgressCard)
        ProgressLayout.setContentsMargins(12, 8, 12, 8)
        ProgressLayout.setSpacing(6)

        FileProgRow: QHBoxLayout = QHBoxLayout()
        self._FileProgLabel: QLabel = QLabel("当前文件进度：空闲", ProgressCard)
        self._FileProgLabel.setFixedWidth(190)
        self._FileProgressBar: QProgressBar = QProgressBar(ProgressCard)
        self._FileProgressBar.setRange(0, 100)
        self._FileProgressBar.setValue(0)
        FileProgRow.addWidget(self._FileProgLabel)
        FileProgRow.addWidget(self._FileProgressBar, stretch=1)
        ProgressLayout.addLayout(FileProgRow)

        OverallProgRow: QHBoxLayout = QHBoxLayout()
        self._OverallProgLabel: QLabel = QLabel("整体执行进度：0 / 0", ProgressCard)
        self._OverallProgLabel.setFixedWidth(190)
        self._OverallProgressBar: QProgressBar = QProgressBar(ProgressCard)
        self._OverallProgressBar.setObjectName("OverallProgressBar")
        self._OverallProgressBar.setRange(0, 100)
        self._OverallProgressBar.setValue(0)
        OverallProgRow.addWidget(self._OverallProgLabel)
        OverallProgRow.addWidget(self._OverallProgressBar, stretch=1)
        ProgressLayout.addLayout(OverallProgRow)

        TabLayout.addWidget(ProgressCard)
        self._DisableChildWidgetDrops(self)

    @staticmethod
    def _DisableChildWidgetDrops(InRootWidget: QWidget) -> None:
        """递归关闭全部子孙控件及滚动视口的自身 acceptDrops，实现全窗口无死角拖入。"""
        InRootWidget.setAcceptDrops(False)
        for Child in InRootWidget.findChildren(QWidget):
            Child.setAcceptDrops(False)
            if isinstance(Child, QAbstractScrollArea):
                Viewport = Child.viewport()
                if Viewport is not None:
                    Viewport.setAcceptDrops(False)

    def ApplySettings(self, InSettings: AppSettings) -> None:
        """响应主窗口设置变更，同步日志行数上限、表格列宽与表格合并识别规则。"""
        self._Settings = InSettings
        self._LogViewer.setMaximumBlockCount(InSettings.UiMaxLogLines)
        self._ApplySavedBatchColumnWidths()
        self._TableMergeOptionsPanel.ApplyConfig(
            TableMergeConfig.FromDict(InSettings.TableMergeRuleConfig)
        )

    def SetDragActiveVisual(self, InbActive: bool) -> None:
        self._DropBanner.setProperty("dragActive", InbActive)
        self._DropBanner.style().unpolish(self._DropBanner)
        self._DropBanner.style().polish(self._DropBanner)

    def AppendUiLog(self, InLevel: ELogLevel, InMessage: str, InOptTimestamp: str = "") -> None:
        TimeStr: str = InOptTimestamp if InOptTimestamp else datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        LineText: str = f"[{TimeStr}] [{InLevel.value}] {InMessage}"
        self.LogEmittedForFile.emit(InLevel, InMessage)
        self._LogViewer.appendPlainText(LineText)

    def ShutdownWorkers(self) -> None:
        for ActiveWorker in (self._Worker, self._RecognizeWorker):
            if ActiveWorker is not None and ActiveWorker.isRunning():
                ActiveWorker.RequestStop()
                ActiveWorker.wait(3000)

    def _OpenDirSafely(self, InDirPath: str, InLabel: str) -> None:
        try:
            os.makedirs(InDirPath, exist_ok=True)
            OpenPathWithSystemDefault(InDirPath)
        except Exception as Err:
            self.AppendUiLog(ELogLevel.Error, f"打开{InLabel}失败：{Err}")

    def _ApplySavedBatchColumnWidths(self) -> None:
        self._bSuppressColumnWidthSave = True
        try:
            for ColIdx, WidthPx in enumerate(self._Settings.BatchTableColumnWidths):
                if ColIdx < self._TaskTable.columnCount() and WidthPx > 0:
                    self._TaskTable.setColumnWidth(ColIdx, WidthPx)
        finally:
            self._bSuppressColumnWidthSave = False

    def _OnBatchTableColumnResized(self, InLogicalIndex: int, _InOldSize: int, InNewSize: int) -> None:
        if self._bSuppressColumnWidthSave or InNewSize <= 0:
            return
        if 0 <= InLogicalIndex < len(self._Settings.BatchTableColumnWidths):
            self._Settings.BatchTableColumnWidths[InLogicalIndex] = InNewSize
            self._ColumnSaveTimer.start()

    def _OnTableMergeOptionsChanged(self) -> None:
        SelectedPolicy: EConflictPolicy = self._ConflictCombo.currentData() or EConflictPolicy.Rename
        CurrentCfg: TableMergeConfig = self._TableMergeOptionsPanel.BuildConfig(SelectedPolicy)
        self._Settings.TableMergeRuleConfig = CurrentCfg.ToDict()
        self._MergeRuleSaveTimer.start()

    def _PersistSettingsSilently(self) -> None:
        try:
            SettingsService.SaveSettings(self._Settings)
        except Exception as Err:
            self.AppendUiLog(ELogLevel.Warn, f"保存界面状态至配置文件失败：{Err}")

    def _PopulateMultiLevelMenu(self, InParentMenu: QMenu, InNodes: Tuple[MenuNode, ...], InPathPrefix: str) -> None:
        for Node in InNodes:
            DisplayPath: str = f"{InPathPrefix} / {Node.Title}" if InPathPrefix else Node.Title
            if Node.Children:
                SubMenu: QMenu = InParentMenu.addMenu(Node.Title)
                self._PopulateMultiLevelMenu(SubMenu, Node.Children, DisplayPath)
            elif Node.FunctionType is not None:
                Action: QAction = QAction(Node.Title, self)
                Action.triggered.connect(
                    lambda _Checked=False, InFunc=Node.FunctionType, InLabel=DisplayPath: self._ApplyFunctionSelection(
                        InFunc, InLabel
                    )
                )
                InParentMenu.addAction(Action)

    def _ApplyFunctionSelection(self, InFunctionType: EFunctionType, InDisplayPath: str) -> None:
        bFunctionChanged: bool = InFunctionType != self._CurrentFunction
        self._CurrentFunction = InFunctionType
        self._FunctionMenuButton.setText(f"{InDisplayPath}  ▼")

        # 批量复制、批量解压、PDF合并与表格合并均适用“已有文件”冲突策略
        bShowConflict: bool = InFunctionType in (
            EFunctionType.BatchCopy,
            EFunctionType.BatchExtract,
            EFunctionType.PdfMerge,
            EFunctionType.TableMerge,
        )
        self._ConflictLabel.setVisible(bShowConflict)
        self._ConflictCombo.setVisible(bShowConflict)

        self._UseArchiveNameCheck.setVisible(InFunctionType == EFunctionType.BatchExtract)

        bIsTableMerge: bool = InFunctionType == EFunctionType.TableMerge
        self._TableMergeOptionsPanel.setVisible(bIsTableMerge)
        self._RunBtn.setText("开始识别" if bIsTableMerge else "开始执行")
        self._DryRunCheck.setVisible(not bIsTableMerge)

        self._bSuppressColumnWidthSave = True
        try:
            if InFunctionType == EFunctionType.BatchDelete:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "删除目标路径", "目标路径(无)", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, True)
            elif InFunctionType == EFunctionType.BatchExtract:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "压缩包路径", "解压至目录", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.BatchCompress:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "源路径", "输出压缩包路径", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.PdfMerge:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "源 PDF 路径", "输出 PDF 路径", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.TableMerge:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "源表格路径", "合并输出路径", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, False)
            else:
                self._TaskTable.setHorizontalHeaderLabels(["#", "来源文件(行)", "源路径", "保存目标路径", "状态", "明细说明"])
                self._TaskTable.setColumnHidden(3, False)
            self._ApplySavedBatchColumnWidths()
        finally:
            self._bSuppressColumnWidthSave = False

        if bFunctionChanged and self._Tasks:
            self._ClearTaskList()
            self.AppendUiLog(ELogLevel.Warn, f"已切换功能为【{InFunctionType.value}】，为避免参数列错乱已自动清空原任务列表。")
        elif bFunctionChanged:
            self.AppendUiLog(ELogLevel.Info, f"当前功能切换为：【{InFunctionType.value}】")

    def _OnUseArchiveNameToggled(self) -> None:
        if self._CurrentFunction != EFunctionType.BatchExtract or not self._Tasks:
            return
        bUseFolder: bool = self._UseArchiveNameCheck.isChecked()
        for RowIdx, Item in enumerate(self._Tasks):
            if Item.Status not in (ETaskStatus.Pending, ETaskStatus.Invalid):
                continue
            Rebuilt: TaskItem = ExcelService.BuildTaskItemFromRawFields(
                InTaskId=Item.TaskId,
                InFunctionType=EFunctionType.BatchExtract,
                InSourceExcelPath=Item.SourceExcelPath,
                InExcelRowNumber=Item.ExcelRowNumber,
                InRawFields=Item.RawFields,
                InOptUseArchiveNameFolder=bUseFolder,
            )
            Item.ResolvedSourcePath = Rebuilt.ResolvedSourcePath
            Item.ResolvedTargetPath = Rebuilt.ResolvedTargetPath
            Item.Status = Rebuilt.Status
            Item.Message = Rebuilt.Message
            self._UpdateTableRow(RowIdx, Item)
        self.AppendUiLog(ELogLevel.Info, f"已更新解压目录规则：是否以压缩包命名 = {'是' if bUseFolder else '否'}")

    def _OnGenerateTemplateClicked(self) -> None:
        try:
            TemplatePath: str = ExcelService.GenerateTemplate(
                InFunctionType=self._CurrentFunction,
                InOptTemplateDir=self._Settings.TemplateDir,
                InOptStyleConfig=self._Settings.BuildExcelStyleConfig(),
            )
            self.AppendUiLog(ELogLevel.Info, f"已生成模板文件：{TemplatePath}")
            try:
                OpenPathWithSystemDefault(TemplatePath)
            except Exception as OpenErr:
                self.AppendUiLog(ELogLevel.Warn, f"模板已生成但自动打开失败（请手动打开 {TemplatePath}）：{OpenErr}")
        except Exception as Err:
            self.AppendUiLog(ELogLevel.Error, f"生成模板失败：{Err}")

    def _OnImportExcelClicked(self) -> None:
        FilePaths, _ = QFileDialog.getOpenFileNames(
            self,
            "选择参数 Excel 或识别快照文件",
            self._Settings.TemplateDir,
            f"Excel 参数表与识别快照 (*.xlsx *{kMergeSnapshotSuffix})",
        )
        if FilePaths:
            self.ImportFiles(FilePaths)

    def ImportFiles(self, InFilePaths: List[str]) -> None:
        """解析拖入或选择的 .xlsx / .tpfmerge 或快捷多文件合并队列。"""
        SnapshotPaths: List[str] = [P for P in InFilePaths if P.lower().endswith(kMergeSnapshotSuffix)]
        OtherPaths: List[str] = [P for P in InFilePaths if not P.lower().endswith(kMergeSnapshotSuffix)]

        for SnapPath in SnapshotPaths:
            self._OpenSnapshotReviewDialog(SnapPath)

        if not OtherPaths:
            return

        if self._CurrentFunction == EFunctionType.TableMerge:
            TableFiles: List[str] = [
                P for P in OtherPaths if os.path.isfile(P) and P.lower().endswith((".xlsx", ".xls", ".csv"))
            ]
            bEnterQuickTable: bool = (
                (self._bQuickMergeMode and len(TableFiles) >= 1)
                or (not self._bQuickMergeMode and len(TableFiles) >= 2)
            )
            if bEnterQuickTable:
                self._AppendQuickMergeFiles(TableFiles, ".xlsx")
                return

        if self._CurrentFunction == EFunctionType.PdfMerge:
            PdfFiles: List[str] = [P for P in OtherPaths if os.path.isfile(P) and P.lower().endswith(".pdf")]
            if len(PdfFiles) >= 1:
                self._AppendQuickMergeFiles(PdfFiles, ".pdf")
                return

        bUseArchiveFolder: bool = self._UseArchiveNameCheck.isChecked()
        TotalAdded: int = 0
        InvalidAdded: int = 0

        for FilePath in OtherPaths:
            try:
                ParsedItems: List[TaskItem] = ExcelService.ParseTasksFromExcel(
                    InExcelPath=FilePath,
                    InFunctionType=self._CurrentFunction,
                    InStartTaskId=self._NextTaskId,
                    InOptUseArchiveNameFolder=bUseArchiveFolder,
                )
            except Exception as Err:
                self.AppendUiLog(ELogLevel.Error, f"导入失败 [{os.path.basename(FilePath)}]：{Err}")
                continue

            if not ParsedItems:
                self.AppendUiLog(ELogLevel.Warn, f"文件无有效数据行：{os.path.basename(FilePath)}")
                continue

            for Item in ParsedItems:
                self._NextTaskId = max(self._NextTaskId, Item.TaskId + 1)
                RowIdx: int = self._TaskTable.rowCount()
                self._TaskTable.insertRow(RowIdx)
                self._Tasks.append(Item)
                self._TaskIdToRow[Item.TaskId] = RowIdx
                self._UpdateTableRow(RowIdx, Item)
                TotalAdded += 1
                if Item.Status == ETaskStatus.Invalid:
                    InvalidAdded += 1

            self.AppendUiLog(
                ELogLevel.Info,
                f"已导入 [{os.path.basename(FilePath)}]：新增 {len(ParsedItems)} 条任务（当前列表共 {len(self._Tasks)} 条）。",
            )

        if InvalidAdded > 0:
            self.AppendUiLog(
                ELogLevel.Warn,
                f"本次导入包含 {InvalidAdded} 条参数错误项（已在列表中标红），可删除或直接执行（执行时将自动记失败跳过，不会阻塞）。",
            )
        if TotalAdded > 0:
            self._OverallProgLabel.setText(f"整体执行进度：0 / {len(self._Tasks)}")

    def _UpdateTableRow(self, InRowIdx: int, InItem: TaskItem) -> None:
        SourceLabel: str = f"{os.path.basename(InItem.SourceExcelPath)} (L{InItem.ExcelRowNumber})"
        RowValues: Tuple[str, ...] = (
            str(InItem.TaskId),
            SourceLabel,
            InItem.ResolvedSourcePath or " | ".join(InItem.RawFields[:2]),
            InItem.ResolvedTargetPath,
            InItem.Status.value,
            InItem.Message,
        )

        RowBgColor: Optional[QColor] = None
        StatusFgColor: QColor = QColor(kSolarizedBase00)
        if InItem.Status == ETaskStatus.SuccessRenamed:
            RowBgColor = QColor("#e3f2fd")
            StatusFgColor = QColor(kSolarizedBlue)
        elif InItem.Status in (ETaskStatus.Success, ETaskStatus.DryRun):
            RowBgColor = QColor(kStatusSuccessBg)
            StatusFgColor = QColor(kSolarizedGreen)
        elif InItem.Status in (ETaskStatus.Failed, ETaskStatus.Invalid):
            RowBgColor = QColor(kStatusErrorBg)
            StatusFgColor = QColor(kSolarizedRed)
        elif InItem.Status in (ETaskStatus.Skipped, ETaskStatus.Cancelled):
            RowBgColor = QColor(kStatusWarnBg)
            StatusFgColor = QColor(kSolarizedOrange)

        for ColIdx, Text in enumerate(RowValues):
            CellItem: QTableWidgetItem = QTableWidgetItem(Text)
            CellItem.setTextAlignment(Qt.AlignCenter if ColIdx in (0, 4) else (Qt.AlignLeft | Qt.AlignVCenter))
            if RowBgColor is not None:
                CellItem.setBackground(QBrush(RowBgColor))
            if ColIdx == 4:
                CellItem.setForeground(QBrush(StatusFgColor))
            CellItem.setToolTip(Text)
            self._TaskTable.setItem(InRowIdx, ColIdx, CellItem)

    def _OnDeleteSelectedClicked(self) -> None:
        SelectedRows: List[int] = sorted({Index.row() for Index in self._TaskTable.selectedIndexes()}, reverse=True)
        if not SelectedRows:
            self.AppendUiLog(ELogLevel.Warn, "请先在列表中选中需要删除的任务行。")
            return
        for RowIdx in SelectedRows:
            self._TaskTable.removeRow(RowIdx)
            del self._Tasks[RowIdx]
        self._TaskIdToRow = {Item.TaskId: Idx for Idx, Item in enumerate(self._Tasks)}
        self._OverallProgLabel.setText(f"整体执行进度：0 / {len(self._Tasks)}")
        self.AppendUiLog(ELogLevel.Info, f"已从列表移除 {len(SelectedRows)} 项，剩余 {len(self._Tasks)} 项。")

    def _OnClearListClicked(self) -> None:
        if not self._Tasks:
            return
        self._ClearTaskList()
        self.AppendUiLog(ELogLevel.Info, "已清空任务列表。")

    def _AppendQuickMergeFiles(self, InSourceFiles: List[str], InDefaultExt: str) -> None:
        if not InSourceFiles:
            return
        if not self._bQuickMergeMode:
            FirstFile: str = os.path.normpath(InSourceFiles[0])
            self._QuickSaveDirEdit.setText(os.path.dirname(FirstFile))
            self._QuickSaveNameEdit.setText(f"{os.path.splitext(os.path.basename(FirstFile))[0]}_合并{InDefaultExt}")
            self._bQuickMergeMode = True
            self._DropHintLabel.setVisible(False)
            self._QuickMergeContainer.setVisible(True)

        TargetPath: str = self._ComputeQuickMergeOutputPath(InDefaultExt)
        for SrcPath in InSourceFiles:
            NormSrc: str = os.path.normpath(SrcPath)
            Item: TaskItem = TaskItem(
                TaskId=self._NextTaskId,
                FunctionType=self._CurrentFunction,
                SourceExcelPath="[快捷拖入]",
                ExcelRowNumber=self._NextTaskId,
                RawFields=(
                    os.path.dirname(NormSrc),
                    os.path.basename(NormSrc),
                    self._QuickSaveDirEdit.text().strip(),
                    self._QuickSaveNameEdit.text().strip(),
                ),
                ResolvedSourcePath=NormSrc,
                ResolvedTargetPath=TargetPath,
                Status=ETaskStatus.Pending,
                Message="快捷合并就绪",
            )
            self._NextTaskId += 1
            RowIdx: int = self._TaskTable.rowCount()
            self._TaskTable.insertRow(RowIdx)
            self._Tasks.append(Item)
            self._TaskIdToRow[Item.TaskId] = RowIdx
            self._UpdateTableRow(RowIdx, Item)

        self._OverallProgLabel.setText(f"整体执行进度：0 / {len(self._Tasks)}")
        self.AppendUiLog(
            ELogLevel.Info,
            f"[快捷合并] 已加入 {len(InSourceFiles)} 个文件（共 {len(self._Tasks)} 项），输出目标：{TargetPath}",
        )

    def _ComputeQuickMergeOutputPath(self, InDefaultExt: str) -> str:
        SaveDir: str = self._QuickSaveDirEdit.text().strip()
        SaveName: str = self._QuickSaveNameEdit.text().strip()
        if SaveName and not SaveName.lower().endswith(InDefaultExt):
            SaveName += InDefaultExt
            self._QuickSaveNameEdit.setText(SaveName)
        if not SaveDir or not SaveName:
            return ""
        return os.path.normpath(os.path.join(SaveDir, SaveName))

    def _OnQuickBrowseSaveDirClicked(self) -> None:
        StartDir: str = self._QuickSaveDirEdit.text().strip() or self._Settings.TemplateDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择快捷合并保存目录", StartDir)
        if SelectedDir:
            self._QuickSaveDirEdit.setText(os.path.normpath(SelectedDir))
            self._OnQuickMergeTargetEdited()

    def _OnQuickMergeTargetEdited(self) -> None:
        if not self._bQuickMergeMode or not self._Tasks:
            return
        DefaultExt: str = ".pdf" if self._CurrentFunction == EFunctionType.PdfMerge else ".xlsx"
        NewTarget: str = self._ComputeQuickMergeOutputPath(DefaultExt)
        if not NewTarget:
            return
        for RowIdx, Item in enumerate(self._Tasks):
            Item.ResolvedTargetPath = NewTarget
            self._UpdateTableRow(RowIdx, Item)

    def _ClearTaskList(self) -> None:
        self._Tasks.clear()
        self._TaskIdToRow.clear()
        self._TaskTable.setRowCount(0)
        self._FileProgressBar.setValue(0)
        self._OverallProgressBar.setValue(0)
        self._FileProgLabel.setText("当前文件进度：空闲")
        self._OverallProgLabel.setText("整体执行进度：0 / 0")
        self._bQuickMergeMode = False
        self._QuickMergeContainer.setVisible(False)
        self._DropHintLabel.setVisible(True)

    def _SetRunningControlsState(self, InbRunning: bool) -> None:
        for Ctrl in (
            self._FunctionMenuButton,
            self._GenerateTemplateBtn,
            self._ConflictCombo,
            self._UseArchiveNameCheck,
            self._DryRunCheck,
            self._ImportExcelBtn,
            self._DeleteSelectedBtn,
            self._ClearListBtn,
            self._QuickSaveDirEdit,
            self._QuickSaveNameEdit,
            self._QuickBrowseDirBtn,
            self._RunBtn,
        ):
            Ctrl.setEnabled(not InbRunning)
        self._PauseBtn.setEnabled(InbRunning)
        if not InbRunning:
            self._PauseBtn.setText("暂停")
        self._StopBtn.setEnabled(InbRunning)
        self.RunningStateChanged.emit(InbRunning)

    def _OnStartExecutionClicked(self) -> None:
        if not self._Tasks:
            self.AppendUiLog(ELogLevel.Warn, "任务列表为空，请先拖入或导入 .xlsx 参数文件。")
            return

        for RowIdx, Item in enumerate(self._Tasks):
            if Item.Status != ETaskStatus.Invalid:
                Item.Status = ETaskStatus.Pending
                Item.Message = "等待执行"
                self._UpdateTableRow(RowIdx, Item)

        self._FileProgressBar.setValue(0)
        self._OverallProgressBar.setValue(0)
        self._LastExportedLogPath = ""
        self._OpenLastLogBtn.setEnabled(False)
        self._SetRunningControlsState(True)

        SelectedPolicy: EConflictPolicy = self._ConflictCombo.currentData()

        if self._CurrentFunction == EFunctionType.TableMerge:
            MergeConfig = self._TableMergeOptionsPanel.BuildConfig(SelectedPolicy)
            self._RecognizeWorker = TableRecognizeWorkerThread(
                InTasks=self._Tasks,
                InConfig=MergeConfig,
                InReviewDir=self._Settings.MergeReviewDir,
            )
            self._RecognizeWorker.ProgressUpdated.connect(self._OnWorkerProgressUpdated)
            self._RecognizeWorker.LogEmitted.connect(self._OnWorkerLogEmitted)
            self._RecognizeWorker.ItemStatusUpdated.connect(self._OnWorkerItemStatusUpdated)
            self._RecognizeWorker.RecognitionFinished.connect(self._OnTableRecognitionFinished)
            self._RecognizeWorker.start()
            return

        self._Worker = TaskWorkerThread(
            InTasks=self._Tasks,
            InFunctionType=self._CurrentFunction,
            InConflictPolicy=SelectedPolicy,
            InbDryRun=self._DryRunCheck.isChecked(),
            InOptSettings=self._Settings,
        )
        self._Worker.ProgressUpdated.connect(self._OnWorkerProgressUpdated)
        self._Worker.LogEmitted.connect(self._OnWorkerLogEmitted)
        self._Worker.ItemStatusUpdated.connect(self._OnWorkerItemStatusUpdated)
        self._Worker.BatchFinished.connect(self._OnWorkerBatchFinished)
        self._Worker.start()

    def _OnTogglePauseClicked(self) -> None:
        ActiveWorker = self._RecognizeWorker if (self._RecognizeWorker and self._RecognizeWorker.isRunning()) else self._Worker
        if ActiveWorker is None or not ActiveWorker.isRunning():
            return
        if not ActiveWorker.bIsPaused:
            ActiveWorker.Pause()
            self._PauseBtn.setText("继续")
            self._FileProgLabel.setText("当前文件进度：已暂停")
            self.AppendUiLog(ELogLevel.Warn, "任务已暂停，点击“继续”可恢复执行，或点击“立刻停止”终止。")
        else:
            ActiveWorker.Resume()
            self._PauseBtn.setText("暂停")
            self.AppendUiLog(ELogLevel.Info, "已恢复执行批量任务。")

    def _OnStopExecutionClicked(self) -> None:
        ActiveWorker = self._RecognizeWorker if (self._RecognizeWorker and self._RecognizeWorker.isRunning()) else self._Worker
        if ActiveWorker is not None and ActiveWorker.isRunning():
            self._PauseBtn.setEnabled(False)
            self._StopBtn.setEnabled(False)
            self.AppendUiLog(ELogLevel.Warn, "正在请求立刻停止当前批量任务...")
            ActiveWorker.RequestStop()

    def _OnToggleCellPreviewExpanded(self) -> None:
        self._bCellPreviewExpanded = not self._bCellPreviewExpanded
        if self._bCellPreviewExpanded:
            self._CellPreviewEdit.setLineWrapMode(QPlainTextEdit.WidgetWidth)
            self._CellPreviewEdit.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
            self._CellPreviewToggleBtn.setText("▲")
        else:
            self._CellPreviewEdit.setLineWrapMode(QPlainTextEdit.NoWrap)
            self._CellPreviewEdit.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            self._CellPreviewToggleBtn.setText("▼")
        self._ScheduleAdjustCellPreviewHeight()

    def _ScheduleAdjustCellPreviewHeight(self) -> None:
        QTimer.singleShot(0, self._AdjustCellPreviewHeight)

    def _ComputeCellPreviewVisualLineCount(self) -> int:
        Doc = self._CellPreviewEdit.document()
        ViewportWidth: int = self._CellPreviewEdit.viewport().width()
        if ViewportWidth > 0:
            Doc.setTextWidth(float(ViewportWidth))
        TotalLines: int = 0
        Block = Doc.begin()
        while Block.isValid():
            Layout = Block.layout()
            TotalLines += max(1, Layout.lineCount() if Layout is not None else 0)
            Block = Block.next()
        return max(kCellPreviewMinLines, TotalLines)

    def _AdjustCellPreviewHeight(self) -> None:
        LineHeight: int = max(14, self._CellPreviewEdit.fontMetrics().lineSpacing())
        SingleLineHeight: int = max(26, LineHeight + kCellPreviewChromeHeightPx)
        if not self._bCellPreviewExpanded:
            self._CellPreviewEdit.setFixedHeight(SingleLineHeight)
            return
        VisualLines: int = self._ComputeCellPreviewVisualLineCount()
        ClampedLines: int = max(kCellPreviewMinLines, min(kCellPreviewMaxLines, VisualLines))
        self._CellPreviewEdit.setFixedHeight(max(SingleLineHeight, ClampedLines * LineHeight + kCellPreviewChromeHeightPx))

    def resizeEvent(self, InEvent: QResizeEvent) -> None:
        super().resizeEvent(InEvent)
        if self._bCellPreviewExpanded:
            self._ScheduleAdjustCellPreviewHeight()

    def _OnTaskTableCurrentCellChanged(self, InCurrentRow: int, InCurrentCol: int, _InPrevRow: int, _InPrevCol: int) -> None:
        self._UpdateCellPreview(InCurrentRow, InCurrentCol)

    def _OnTaskTableCellClicked(self, InRow: int, InCol: int) -> None:
        self._UpdateCellPreview(InRow, InCol)

    def _UpdateCellPreview(self, InRow: int, InCol: int) -> None:
        if InRow < 0 or InCol < 0:
            self._CellPreviewColLabel.setText("单元格预览：")
            self._CellPreviewEdit.setPlainText("")
            self._ScheduleAdjustCellPreviewHeight()
            return
        HeaderItem = self._TaskTable.horizontalHeaderItem(InCol)
        ColName: str = HeaderItem.text() if HeaderItem is not None else f"列{InCol + 1}"
        CellItem = self._TaskTable.item(InRow, InCol)
        self._CellPreviewColLabel.setText(f"[{ColName}]")
        self._CellPreviewEdit.setPlainText(CellItem.text() if CellItem is not None else "")
        self._CellPreviewEdit.moveCursor(QTextCursor.Start)
        self._CellPreviewEdit.horizontalScrollBar().setValue(0)
        self._CellPreviewEdit.verticalScrollBar().setValue(0)
        self._ScheduleAdjustCellPreviewHeight()

    def _OnOpenLastReviewClicked(self) -> None:
        if not self._LastSnapshotPath or not os.path.isfile(self._LastSnapshotPath):
            self._OpenReviewBtn.setEnabled(False)
            self.AppendUiLog(ELogLevel.Error, "当前无有效可打开的最近审批快照文件。")
            return
        self._OpenSnapshotReviewDialog(self._LastSnapshotPath)

    def _OnTableRecognitionFinished(self, InProject: Optional[TableMergeProject], InErrMsg: str, InbWasCancelled: bool) -> None:
        self._SetRunningControlsState(False)
        self._FileProgLabel.setText("当前文件进度：识别已停止" if InbWasCancelled else "当前文件进度：识别完成")
        if InProject is None:
            self.AppendUiLog(ELogLevel.Error, InErrMsg or "未能生成表格合并识别快照。")
            return
        self._LastSnapshotPath = InProject.SnapshotPath
        self._OpenReviewBtn.setEnabled(True)
        self._ShowTableReviewDialog(InProject)

    def _OpenSnapshotReviewDialog(self, InSnapshotPath: str) -> None:
        try:
            Project: TableMergeProject = TableMergeSnapshotService.LoadSnapshot(InSnapshotPath)
            self._LastSnapshotPath = InSnapshotPath
            self._OpenReviewBtn.setEnabled(True)
            self.AppendUiLog(ELogLevel.Info, f"已加载识别快照继续审批：{InSnapshotPath}")
            self._ShowTableReviewDialog(Project)
        except Exception as Err:
            self.AppendUiLog(ELogLevel.Error, f"加载 .tpfmerge 快照失败：{Err}")

    def _ShowTableReviewDialog(self, InProject: TableMergeProject) -> None:
        if self._ActiveReviewDialog is not None and self._ActiveReviewDialog.isVisible():
            self._ActiveReviewDialog.SwitchProject(InProject)
            self._ActiveReviewDialog.raise_()
            self._ActiveReviewDialog.activateWindow()
            return
        Dialog: TableMergeReviewDialog = TableMergeReviewDialog(InProject, self._Settings, self)
        Dialog.setModal(False)
        Dialog.MergeLogExported.connect(self._OnReviewDialogLogExported)
        Dialog.SnapshotSwitched.connect(self._OnReviewDialogSnapshotSwitched)
        Dialog.finished.connect(self._OnReviewDialogClosed)
        self._ActiveReviewDialog = Dialog
        Dialog.show()
        Dialog.raise_()
        Dialog.activateWindow()

    def _OnReviewDialogSnapshotSwitched(self, InNewSnapshotPath: str) -> None:
        self._LastSnapshotPath = InNewSnapshotPath
        self._OpenReviewBtn.setEnabled(bool(InNewSnapshotPath and os.path.isfile(InNewSnapshotPath)))
        self.AppendUiLog(ELogLevel.Info, f"审批窗口已切换至：{InNewSnapshotPath}")

    def _OnReviewDialogClosed(self) -> None:
        self._ActiveReviewDialog = None

    def _OnReviewDialogLogExported(self, InExportedLogPath: str) -> None:
        self._LastExportedLogPath = InExportedLogPath
        self._OpenLastLogBtn.setEnabled(bool(InExportedLogPath and os.path.isfile(InExportedLogPath)))
        if InExportedLogPath:
            self.AppendUiLog(ELogLevel.Info, f"表格合并日志已导出：{InExportedLogPath}")

    def _OnWorkerProgressUpdated(self, InSnapshot: TaskProgressSnapshot) -> None:
        ShortLabel: str = InSnapshot.CurrentItemLabel
        if len(ShortLabel) > 24:
            ShortLabel = ShortLabel[:21] + "..."
        self._FileProgLabel.setText(f"当前文件进度：{ShortLabel}")
        self._FileProgressBar.setValue(InSnapshot.CurrentItemPercent)
        self._OverallProgLabel.setText(f"整体执行进度：{InSnapshot.CurrentTaskIndex} / {InSnapshot.TotalTaskCount}")
        self._OverallProgressBar.setValue(InSnapshot.OverallPercent)

    def _OnWorkerLogEmitted(self, InEntry: LogRecordEntry) -> None:
        self.AppendUiLog(InEntry.Level, InEntry.Message, InEntry.TimestampText)

    def _OnWorkerItemStatusUpdated(self, InTaskId: int, InStatusText: str, InMessage: str, InTargetPath: str) -> None:
        RowIdx: Optional[int] = self._TaskIdToRow.get(InTaskId)
        if RowIdx is None or RowIdx >= len(self._Tasks):
            return
        Item: TaskItem = self._Tasks[RowIdx]
        Item.Status = ETaskStatus(InStatusText)
        Item.Message = InMessage
        Item.ResolvedTargetPath = InTargetPath
        self._UpdateTableRow(RowIdx, Item)

    def _OnWorkerBatchFinished(
        self,
        InExportedLogPath: str,
        InbWasCancelled: bool,
        InOptSummary: Optional[Dict[str, int]] = None,
    ) -> None:
        self._LastExportedLogPath = InExportedLogPath
        self._OpenLastLogBtn.setEnabled(bool(InExportedLogPath and os.path.isfile(InExportedLogPath)))
        self._SetRunningControlsState(False)
        self._FileProgLabel.setText("当前文件进度：已停止" if InbWasCancelled else "当前文件进度：已完成")

        if InOptSummary is not None:
            TotalCount: int = InOptSummary.get("Total", 0)
            AllSuccessCount: int = InOptSummary.get("Success", 0) + InOptSummary.get("SuccessRenamed", 0)
            RenamedSuccessCount: int = InOptSummary.get("SuccessRenamed", 0)
            FailedCount: int = InOptSummary.get("Failed", 0)
            SkippedCount: int = InOptSummary.get("Skipped", 0)
            CancelledCount: int = InOptSummary.get("Cancelled", 0)

            TitleText: str = "批量操作已停止" if InbWasCancelled else "批量操作执行完成"
            Lines: List[str] = [
                f"本次共执行：{TotalCount} 条",
                f"成功：{AllSuccessCount} 条"
                + (f"（其中“成功但重命名”：{RenamedSuccessCount} 条）" if RenamedSuccessCount > 0 else ""),
                f"失败：{FailedCount} 条",
            ]
            if SkippedCount > 0:
                Lines.append(f"跳过：{SkippedCount} 条")
            if CancelledCount > 0:
                Lines.append(f"已取消：{CancelledCount} 条")
            if InExportedLogPath:
                Lines.append(f"\n日志已保存至：\n{InExportedLogPath}")
            QMessageBox.information(self, TitleText, "\n".join(Lines))

    def _OnOpenLastLogClicked(self) -> None:
        if not self._LastExportedLogPath or not os.path.isfile(self._LastExportedLogPath):
            self._OpenLastLogBtn.setEnabled(False)
            self.AppendUiLog(ELogLevel.Error, "当前无有效可打开的最近运行日志文件。")
            return
        try:
            OpenPathWithSystemDefault(self._LastExportedLogPath)
        except Exception as Err:
            self.AppendUiLog(ELogLevel.Error, f"打开日志文件失败：{Err}")
