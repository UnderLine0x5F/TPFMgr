# -*- coding: utf-8 -*-
"""目录遍历标签页面板（Solarized Light 风格，按当前工程规范重构自 pathmgr）。"""

from datetime import datetime
import os
from typing import Any, Dict, List, Optional, Tuple

from PyQt5.QtCore import QEvent, Qt
from PyQt5.QtGui import QDragEnterEvent, QDropEvent
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.Core.ClipboardFormatter import ClipboardFormatter
from src.Core.FsScanner import FsItemNode, FsScanner
from src.Core.PathEnvironment import PathEnvironment
from src.Ui.DragDropPathEdit import DragDropPathEdit


kAutoResizeColumnMaxRows: int = 1500  # 超过该行数时跳过逐单元格列宽测算，防止大目录界面卡顿
kCompactTableRowHeightPx: int = 22  # 目录遍历表格紧凑行高（像素）


class DirTraversalTab(QWidget):
    """目录遍历功能面板：支持路径拖拽、按需浅/深扫描、多维统计、双向排序与多风格剪贴板复制。"""

    def __init__(self, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self._Scanner: FsScanner = FsScanner()
        self._CurrentRootNode: Optional[FsItemNode] = None
        self._CurrentFlattenedRows: List[Dict[str, Any]] = []
        self._CalculatedMaxDepth: int = 0
        self._bIsCurrentTreeDeepScanned: bool = False
        self._bIsUpdatingSortFromHeader: bool = False

        self.setAcceptDrops(True)
        self._BuildUi()
        self._ConnectEvents()

        # 初始自动浅扫描默认目录
        self.PerformScan(InOptForceRescan=False, InOptPathSwitched=True)

    def _BuildUi(self) -> None:
        MainLayout: QVBoxLayout = QVBoxLayout(self)
        MainLayout.setContentsMargins(8, 8, 8, 8)
        MainLayout.setSpacing(6)

        # 顶部控制卡片（路径行 + 过滤统计行 + 刷新行）
        TopCard: QFrame = QFrame(self)
        TopCard.setObjectName("TopToolbarCard")
        TopCardLayout: QVBoxLayout = QVBoxLayout(TopCard)
        TopCardLayout.setContentsMargins(10, 8, 10, 8)
        TopCardLayout.setSpacing(6)

        # 第一行：工作路径 + 浏览 + 刷新 + 即时刷新
        Row1Layout: QHBoxLayout = QHBoxLayout()
        Row1Layout.setSpacing(8)
        WorkPathLabel: QLabel = QLabel("工作路径：", TopCard)
        WorkPathLabel.setObjectName("SectionLabel")
        DefaultDir: str = PathEnvironment.GetAppBaseDir()
        self._WorkPathEdit: DragDropPathEdit = DragDropPathEdit(DefaultDir, TopCard)
        self._BrowseBtn: QPushButton = QPushButton("浏览...", TopCard)
        self._RefreshBtn: QPushButton = QPushButton("刷新", TopCard)
        self._AutoRefreshCheck: QCheckBox = QCheckBox("即时刷新", TopCard)
        self._AutoRefreshCheck.setChecked(True)

        Row1Layout.addWidget(WorkPathLabel)
        Row1Layout.addWidget(self._WorkPathEdit, stretch=1)
        Row1Layout.addWidget(self._BrowseBtn)
        Row1Layout.addWidget(self._RefreshBtn)
        Row1Layout.addWidget(self._AutoRefreshCheck)
        TopCardLayout.addLayout(Row1Layout)

        # 第二行：统计列与过滤选项（独立一行避免横向挤压遮挡边框）
        Row2Layout: QHBoxLayout = QHBoxLayout()
        Row2Layout.setSpacing(8)

        FileTypeLabel: QLabel = QLabel("文件类型：", TopCard)
        self._FileTypeCombo: QComboBox = QComboBox(TopCard)
        self._FileTypeCombo.addItems(["不统计", "文件+文件夹", "仅文件", "仅文件夹"])

        FileSizeLabel: QLabel = QLabel("文件大小：", TopCard)
        self._FileSizeCombo: QComboBox = QComboBox(TopCard)
        self._FileSizeCombo.addItems(["不统计", "KB", "MB", "GB"])

        FileCountLabel: QLabel = QLabel("文件数：", TopCard)
        self._FileCountCombo: QComboBox = QComboBox(TopCard)
        self._FileCountCombo.addItems(["不统计", "仅文件", "仅文件夹", "含文件夹"])

        FilePathLabel: QLabel = QLabel("文件路径：", TopCard)
        self._FilePathCombo: QComboBox = QComboBox(TopCard)
        self._FilePathCombo.addItems(["不统计", "绝对路径+文件名", "相对路径+文件名", "绝对路径", "相对路径"])

        Row2Layout.addWidget(FileTypeLabel)
        Row2Layout.addWidget(self._FileTypeCombo)
        Row2Layout.addWidget(FileSizeLabel)
        Row2Layout.addWidget(self._FileSizeCombo)
        Row2Layout.addWidget(FileCountLabel)
        Row2Layout.addWidget(self._FileCountCombo)
        Row2Layout.addWidget(FilePathLabel)
        Row2Layout.addWidget(self._FilePathCombo)
        Row2Layout.addStretch(1)
        TopCardLayout.addLayout(Row2Layout)

        # 第三行：深入层数控制 + 排序 + 非阻塞状态提示
        Row3Layout: QHBoxLayout = QHBoxLayout()
        Row3Layout.setSpacing(8)

        DepthLabel: QLabel = QLabel("深入层数：", TopCard)
        self._DepthEdit: QLineEdit = QLineEdit("0", TopCard)
        self._DepthEdit.setFixedWidth(54)
        self._DepthEdit.setAlignment(Qt.AlignCenter)

        self._DepthMinusBtn: QPushButton = QPushButton("<", TopCard)
        self._DepthMinusBtn.setObjectName("CompactToolButton")
        self._DepthMinusBtn.setFixedWidth(34)

        self._DepthPlusBtn: QPushButton = QPushButton(">", TopCard)
        self._DepthPlusBtn.setObjectName("CompactToolButton")
        self._DepthPlusBtn.setFixedWidth(34)

        self._DepthMaxBtn: QPushButton = QPushButton("MAX", TopCard)
        self._DepthMaxBtn.setObjectName("CompactToolButton")
        self._DepthMaxBtn.setFixedWidth(56)

        SortLabel: QLabel = QLabel("排序：", TopCard)
        self._SortCombo: QComboBox = QComboBox(TopCard)
        self._SortCombo.addItems(
            [
                "以文件名称正序",
                "以文件名称倒序",
                "以文件大小正序",
                "以文件大小倒序",
                "以文件数正序",
                "以文件数倒序",
            ]
        )

        self._StatusLabel: QLabel = QLabel("就绪（支持直接拖入文件夹或文件切换工作目录）", TopCard)
        self._StatusLabel.setObjectName("HintLabel")

        Row3Layout.addWidget(DepthLabel)
        Row3Layout.addWidget(self._DepthEdit)
        Row3Layout.addWidget(self._DepthMinusBtn)
        Row3Layout.addWidget(self._DepthPlusBtn)
        Row3Layout.addWidget(self._DepthMaxBtn)
        Row3Layout.addSpacing(8)
        Row3Layout.addWidget(SortLabel)
        Row3Layout.addWidget(self._SortCombo)
        Row3Layout.addSpacing(10)
        Row3Layout.addWidget(self._StatusLabel, stretch=1)
        TopCardLayout.addLayout(Row3Layout)

        MainLayout.addWidget(TopCard)

        # 中部表格展示区
        self._TableWidget: QTableWidget = QTableWidget(self)
        self._TableWidget.setColumnCount(4)
        self._TableWidget.setHorizontalHeaderLabels(["文件名", "文件大小", "文件数", "文件路径"])
        self._TableWidget.setAlternatingRowColors(True)

        Header: QHeaderView = self._TableWidget.horizontalHeader()
        Header.setSectionsMovable(True)
        Header.setStretchLastSection(False)
        self._TableWidget.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self._TableWidget.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._TableWidget.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self._TableWidget.setWordWrap(False)
        self._TableWidget.setTextElideMode(Qt.ElideRight)
        self._TableWidget.verticalHeader().setDefaultSectionSize(kCompactTableRowHeightPx)
        self._TableWidget.verticalHeader().setVisible(False)
        self._TableWidget.setSelectionBehavior(QTableWidget.SelectRows)
        self._TableWidget.setEditTriggers(QTableWidget.NoEditTriggers)
        self._TableWidget.setAcceptDrops(True)
        self._TableWidget.viewport().setAcceptDrops(True)
        self._TableWidget.installEventFilter(self)
        self._TableWidget.viewport().installEventFilter(self)

        MainLayout.addWidget(self._TableWidget, stretch=1)

        # 底部导出与复制控制卡片
        BottomCard: QFrame = QFrame(self)
        BottomCard.setObjectName("ProgressCard")
        BottomLayout: QHBoxLayout = QHBoxLayout(BottomCard)
        BottomLayout.setContentsMargins(12, 8, 12, 8)
        BottomLayout.setSpacing(8)

        FormatLabel: QLabel = QLabel("导出格式：", BottomCard)
        FormatLabel.setObjectName("SectionLabel")
        self._ExportFormatCombo: QComboBox = QComboBox(BottomCard)
        self._ExportFormatCombo.addItems(["EXCEL", "Markdown"])

        self._IncludeHeaderCheck: QCheckBox = QCheckBox("含表头", BottomCard)
        self._IncludeHeaderCheck.setChecked(True)

        self._CopyTabBtn: QPushButton = QPushButton("复制（TAB制表符）", BottomCard)
        self._CopyTabBtn.setObjectName("PrimaryButton")
        self._CopyTextTabBtn: QPushButton = QPushButton("复制（文本制表符）", BottomCard)
        self._CopySameLevelBtn: QPushButton = QPushButton("复制（同级）", BottomCard)
        self._CopyVisualBtn: QPushButton = QPushButton("复制（可视）", BottomCard)

        BottomLayout.addWidget(FormatLabel)
        BottomLayout.addWidget(self._ExportFormatCombo)
        BottomLayout.addWidget(self._IncludeHeaderCheck)
        BottomLayout.addWidget(self._CopyTabBtn)
        BottomLayout.addWidget(self._CopyTextTabBtn)
        BottomLayout.addWidget(self._CopySameLevelBtn)
        BottomLayout.addWidget(self._CopyVisualBtn)
        BottomLayout.addStretch(1)

        MainLayout.addWidget(BottomCard)

    def _ConnectEvents(self) -> None:
        self._WorkPathEdit.PathConfirmed.connect(self._OnWorkPathChanged)
        self._BrowseBtn.clicked.connect(self._OnBrowseClicked)

        self._FileTypeCombo.currentIndexChanged.connect(self._OnFilterOptionChanged)
        self._FileSizeCombo.currentIndexChanged.connect(self._OnFilterOptionChanged)
        self._FileCountCombo.currentIndexChanged.connect(self._OnFilterOptionChanged)
        self._FilePathCombo.currentIndexChanged.connect(self._OnFilterOptionChanged)
        self._SortCombo.currentIndexChanged.connect(self._OnSortComboChanged)

        self._DepthMinusBtn.clicked.connect(self._OnDepthMinusClicked)
        self._DepthPlusBtn.clicked.connect(self._OnDepthPlusClicked)
        self._DepthMaxBtn.clicked.connect(self._OnDepthMaxClicked)
        self._DepthEdit.returnPressed.connect(self._OnDepthInputConfirmed)

        self._RefreshBtn.clicked.connect(
            lambda: self.PerformScan(InOptForceRescan=True, InOptPathSwitched=False)
        )
        self._TableWidget.horizontalHeader().sectionClicked.connect(self._OnHeaderSectionClicked)

        self._CopyTabBtn.clicked.connect(lambda: self.ExecuteCopy("TAB制表符"))
        self._CopyTextTabBtn.clicked.connect(lambda: self.ExecuteCopy("文本制表符"))
        self._CopySameLevelBtn.clicked.connect(lambda: self.ExecuteCopy("同级"))
        self._CopyVisualBtn.clicked.connect(lambda: self.ExecuteCopy("可视"))

    def ApplyDroppedUrls(self, InMimeData: Any) -> bool:
        """
        Description:
            解析拖拽事件中的首个本地文件或目录 URL，若拖入的是文件则自动取其所在父目录，
            随后更新工作路径输入框并在开启即时刷新时触发重新扫描。
        Arguments:
            InMimeData - Supplies: QMimeData，Qt 拖拽事件携带的 MIME 数据对象。
        Return:
            bool，成功提取有效本地路径并处理返回 True，否则返回 False。
        Environment:
            必须在主界面线程调用。
        """
        if not InMimeData or not InMimeData.hasUrls():
            return False
        Urls = InMimeData.urls()
        if not Urls:
            return False
        LocalPath: str = Urls[0].toLocalFile()
        if not LocalPath:
            return False
        ResolvedDir: str = os.path.dirname(LocalPath) if os.path.isfile(LocalPath) else LocalPath
        NormDir: str = os.path.normpath(ResolvedDir)
        self._WorkPathEdit.setText(NormDir)
        self._OnWorkPathChanged(NormDir)
        return True

    def dragEnterEvent(self, InEvent: QDragEnterEvent) -> None:
        if InEvent.mimeData().hasUrls():
            InEvent.acceptProposedAction()
        else:
            super().dragEnterEvent(InEvent)

    def dropEvent(self, InEvent: QDropEvent) -> None:
        if self.ApplyDroppedUrls(InEvent.mimeData()):
            InEvent.acceptProposedAction()
            return
        super().dropEvent(InEvent)

    def eventFilter(self, InWatched: Any, InEvent: QEvent) -> bool:
        if InWatched in (self._TableWidget, self._TableWidget.viewport()):
            EventType = InEvent.type()
            if EventType in (QEvent.DragEnter, QEvent.DragMove):
                if InEvent.mimeData().hasUrls():
                    InEvent.acceptProposedAction()
                    return True
            elif EventType == QEvent.Drop:
                if self.ApplyDroppedUrls(InEvent.mimeData()):
                    InEvent.acceptProposedAction()
                    return True
        return super().eventFilter(InWatched, InEvent)

    def _OnWorkPathChanged(self, InNewPath: str) -> None:
        if self._AutoRefreshCheck.isChecked():
            self.PerformScan(InOptForceRescan=False, InOptPathSwitched=True)

    def _OnBrowseClicked(self) -> None:
        InitDir: str = self._WorkPathEdit.text().strip() or PathEnvironment.GetAppBaseDir()
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择遍历工作路径", InitDir)
        if SelectedDir:
            NormPath: str = os.path.normpath(SelectedDir)
            self._WorkPathEdit.setText(NormPath)
            if self._AutoRefreshCheck.isChecked():
                self.PerformScan(InOptForceRescan=False, InOptPathSwitched=True)

    def _OnFilterOptionChanged(self) -> None:
        bNeedFileSize: bool = self._FileSizeCombo.currentText() != "不统计"
        bNeedDeepMetrics: bool = bNeedFileSize or (self._FileCountCombo.currentText() != "不统计")
        bMissingSizeInCache: bool = bNeedFileSize and (not self._Scanner.bCachedHasFileSize)

        if self._CurrentRootNode is not None and (
            (bNeedDeepMetrics and not self._bIsCurrentTreeDeepScanned) or bMissingSizeInCache
        ):
            self.PerformScan(InOptForceRescan=False, InOptPathSwitched=False)
            return

        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _OnSortComboChanged(self) -> None:
        if self._bIsUpdatingSortFromHeader:
            return
        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _OnHeaderSectionClicked(self, InLogicalIndex: int) -> None:
        CurrentSort: str = self._SortCombo.currentText()
        NewSort: str = CurrentSort
        HeaderItem = self._TableWidget.horizontalHeaderItem(InLogicalIndex)
        HeaderName: str = HeaderItem.text() if HeaderItem else ""

        if HeaderName == "文件名":
            NewSort = "以文件名称倒序" if CurrentSort == "以文件名称正序" else "以文件名称正序"
        elif HeaderName == "文件大小":
            NewSort = "以文件大小倒序" if CurrentSort == "以文件大小正序" else "以文件大小正序"
        elif HeaderName == "文件数":
            NewSort = "以文件数倒序" if CurrentSort == "以文件数正序" else "以文件数正序"

        self._bIsUpdatingSortFromHeader = True
        self._SortCombo.setCurrentText(NewSort)
        self._bIsUpdatingSortFromHeader = False
        self.UpdateTableView()

    def _OnDepthMinusClicked(self) -> None:
        NewDepth: int = max(0, self._GetCurrentDepthValue() - 1)
        self._DepthEdit.setText(str(NewDepth))
        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _OnDepthPlusClicked(self) -> None:
        NewDepth: int = self._GetCurrentDepthValue() + 1
        self._DepthEdit.setText(str(NewDepth))
        if not self._bIsCurrentTreeDeepScanned or NewDepth > self._CalculatedMaxDepth:
            self.PerformScan(InOptForceRescan=False, InOptPathSwitched=False, InOptForceDeep=True)
            return
        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _OnDepthMaxClicked(self) -> None:
        if not self._bIsCurrentTreeDeepScanned:
            self.PerformScan(
                InOptForceRescan=False,
                InOptPathSwitched=False,
                InOptForceDeep=True,
                InOptSkipTableUpdate=True,
            )
        self._DepthEdit.setText(str(self._CalculatedMaxDepth))
        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _OnDepthInputConfirmed(self) -> None:
        DepthVal: int = self._GetCurrentDepthValue()
        self._DepthEdit.setText(str(DepthVal))
        if (not self._bIsCurrentTreeDeepScanned and DepthVal > 0) or DepthVal > self._CalculatedMaxDepth:
            self.PerformScan(
                InOptForceRescan=False,
                InOptPathSwitched=False,
                InOptForceDeep=(DepthVal > 0),
            )
            return
        if self._AutoRefreshCheck.isChecked():
            self.UpdateTableView()

    def _GetCurrentDepthValue(self) -> int:
        DepthText: str = self._DepthEdit.text().strip().upper()
        if DepthText == "MAX" or not DepthText:
            return self._CalculatedMaxDepth
        try:
            return max(0, int(DepthText))
        except ValueError:
            return self._CalculatedMaxDepth

    def PerformScan(
        self,
        InOptForceRescan: bool = False,
        InOptPathSwitched: bool = False,
        InOptForceDeep: bool = False,
        InOptSkipTableUpdate: bool = False,
    ) -> None:
        """
        Description:
            调度 FsScanner 执行目录扫描并维护当前内存树与最大深度缓存。切换新路径且未启用
            文件大小/文件数等深层统计时默认只做第 0 层浅扫描，防止误选大目录卡死界面。
        Arguments:
            InOptForceRescan - Optionally supplies: bool，是否跳过缓存强制重扫磁盘。
            InOptPathSwitched - Optionally supplies: bool，是否由切换工作路径触发（影响浅扫与深度重置）。
            InOptForceDeep - Optionally supplies: bool，是否强制执行深度扫描（如点击 '>' 或 'MAX'）。
            InOptSkipTableUpdate - Optionally supplies: bool，扫描完成后是否暂缓表格重绘。
        Return: None
        Environment:
            必须在主界面线程调用；非法路径时在表格与状态栏非阻塞提示，不弹窗。
        """
        # 判定本次扫描是否需要深入子目录及采集文件大小
        TargetDir: str = self._WorkPathEdit.text().strip()
        bNeedFileSize: bool = self._FileSizeCombo.currentText() != "不统计"
        bNeedDeepMetrics: bool = bNeedFileSize or (self._FileCountCombo.currentText() != "不统计")
        bDeepScan: bool = (
            InOptForceDeep
            or bNeedDeepMetrics
            or (not InOptPathSwitched and self._GetCurrentDepthValue() > 0)
        )

        bSuccess, RootNode, ErrMsg = self._Scanner.ScanDirectory(
            InTargetDir=TargetDir,
            InOptForceRescan=InOptForceRescan,
            InOptDeepScan=bDeepScan,
            InOptCollectFileSize=bNeedFileSize,
        )

        # 路径无效时清空缓存并在表格中展示错误提示
        if not bSuccess or RootNode is None:
            self._CurrentRootNode = None
            self._CurrentFlattenedRows = []
            self._bIsCurrentTreeDeepScanned = False
            self._TableWidget.clear()
            self._TableWidget.setRowCount(1)
            self._TableWidget.setColumnCount(1)
            self._TableWidget.setHorizontalHeaderLabels(["状态"])
            ErrItem: QTableWidgetItem = QTableWidgetItem(ErrMsg or "路径错误")
            ErrItem.setTextAlignment(Qt.AlignCenter)
            self._TableWidget.setItem(0, 0, ErrItem)
            self._StatusLabel.setText(f"扫描失败：{ErrMsg}")
            return

        # 更新根节点缓存与最大深度，并按需刷新展示表格
        self._CurrentRootNode = RootNode
        self._bIsCurrentTreeDeepScanned = bDeepScan
        self._CalculatedMaxDepth = FsScanner.CalculateMaxDepth(RootNode)

        if InOptPathSwitched:
            self._DepthEdit.setText("0" if not bNeedDeepMetrics else str(self._CalculatedMaxDepth))
        elif self._DepthEdit.text().strip().upper() == "MAX":
            self._DepthEdit.setText(str(self._CalculatedMaxDepth))

        if not InOptSkipTableUpdate:
            self.UpdateTableView()

    def UpdateTableView(self) -> None:
        """
        Description:
            根据当前勾选的可见列（文件类型/大小/数量/路径）、深度上限与排序规则重绘遍历表格。
            批量写入单元格期间暂停界面重绘与信号派发，超过 kAutoResizeColumnMaxRows 时跳过逐列测宽以防卡顿。
        Arguments: None
        Return: None
        Environment:
            必须在主界面线程调用；要求 self._CurrentRootNode 已通过 PerformScan 初始化。
        """
        if self._CurrentRootNode is None:
            return

        # 计算当前可见表头并生成平铺排序后的节点列表
        ActiveHeaders: List[str] = ["文件名"]
        FileTypeOption: str = self._FileTypeCombo.currentText()
        bShowFileType: bool = FileTypeOption != "不统计"
        FileSizeOption: str = self._FileSizeCombo.currentText()
        bShowSize: bool = FileSizeOption != "不统计"
        FileCountOption: str = self._FileCountCombo.currentText()
        FilePathOption: str = self._FilePathCombo.currentText()

        if bShowFileType:
            ActiveHeaders.append("文件类型")
        if bShowSize:
            ActiveHeaders.append("文件大小")
        if FileCountOption != "不统计":
            ActiveHeaders.append("文件数")
        if FilePathOption != "不统计":
            ActiveHeaders.append("文件路径")

        self._TableWidget.clear()
        self._TableWidget.setColumnCount(len(ActiveHeaders))
        self._TableWidget.setHorizontalHeaderLabels(ActiveHeaders)

        AllowedDepth: int = self._GetCurrentDepthValue()
        StatTypeFilter: str = FileTypeOption if FileTypeOption in ("仅文件", "仅文件夹") else "ALL"
        SortKey: str = self._SortCombo.currentText()

        FlattenedNodes: List[Tuple[FsItemNode, str, str]] = FsScanner.GenerateFlattenedList(
            InRootNode=self._CurrentRootNode,
            InMaxAllowedDepth=AllowedDepth,
            InOptStatType=StatTypeFilter,
            InOptSortKey=SortKey,
        )

        self._CurrentFlattenedRows = []
        RowCount: int = len(FlattenedNodes)

        self._TableWidget.setUpdatesEnabled(False)
        self._TableWidget.blockSignals(True)
        try:
            self._TableWidget.setRowCount(RowCount)
            for RowIdx, (Node, TextPrefix, TabPrefix) in enumerate(FlattenedNodes):
                VisualName: str = f"{TextPrefix}{Node.Name}"

                SizeFormatted: str = ""
                if bShowSize:
                    BytesVal: int = Node.FileSizeBytes
                    if FileSizeOption == "GB":
                        SizeFormatted = f"{BytesVal / (1024 ** 3):.2f}"
                    elif FileSizeOption == "MB":
                        SizeFormatted = f"{BytesVal / (1024 ** 2):.2f}"
                    else:
                        SizeFormatted = f"{BytesVal / 1024:.2f}"

                CountFormatted: str = ""
                if FileCountOption == "仅文件":
                    CountFormatted = str(Node.RecursiveFileCount) if Node.bIsDir else "-"
                elif FileCountOption == "仅文件夹":
                    CountFormatted = str(Node.RecursiveDirCount) if Node.bIsDir else "-"
                elif FileCountOption == "含文件夹":
                    CountFormatted = (
                        str(Node.RecursiveFileCount + Node.RecursiveDirCount) if Node.bIsDir else "-"
                    )

                PathFormatted: str = ""
                if FilePathOption == "绝对路径+文件名":
                    PathFormatted = Node.FullPath
                elif FilePathOption == "相对路径+文件名":
                    RelVal: str = Node.RelPath or "."
                    if not RelVal.startswith(".\\") and not RelVal.startswith("./"):
                        PathFormatted = f".\\{RelVal}" if RelVal != "." else ".\\"
                    else:
                        PathFormatted = RelVal
                elif FilePathOption == "绝对路径":
                    PathFormatted = os.path.dirname(Node.FullPath)
                elif FilePathOption == "相对路径":
                    DirOfRel: str = os.path.dirname(Node.RelPath)
                    if not DirOfRel or DirOfRel == ".":
                        PathFormatted = ".\\"
                    elif not DirOfRel.startswith(".\\") and not DirOfRel.startswith("./"):
                        PathFormatted = f".\\{DirOfRel}"
                    else:
                        PathFormatted = DirOfRel

                RowData: Dict[str, Any] = {
                    "RawName": Node.Name,
                    "TextPrefix": TextPrefix,
                    "TabPrefix": TabPrefix,
                    "VisualName": VisualName,
                    "Depth": Node.Depth,
                    "文件名": VisualName,
                    "文件类型": "文件夹" if Node.bIsDir else "文件",
                    "文件大小": SizeFormatted,
                    "文件数": CountFormatted,
                    "文件路径": PathFormatted,
                }
                self._CurrentFlattenedRows.append(RowData)

                for ColIdx, ColName in enumerate(ActiveHeaders):
                    CellItem: QTableWidgetItem = QTableWidgetItem(str(RowData.get(ColName, "")))
                    if ColName in ("文件大小", "文件数"):
                        CellItem.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    elif ColName == "文件类型":
                        CellItem.setTextAlignment(Qt.AlignCenter)
                    else:
                        CellItem.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
                    self._TableWidget.setItem(RowIdx, ColIdx, CellItem)

            if RowCount <= kAutoResizeColumnMaxRows:
                for ColIdx in range(len(ActiveHeaders)):
                    self._TableWidget.resizeColumnToContents(ColIdx)
            else:
                for ColIdx, ColName in enumerate(ActiveHeaders):
                    if ColName == "文件名":
                        self._TableWidget.setColumnWidth(ColIdx, 320)
                    elif ColName == "文件路径":
                        self._TableWidget.setColumnWidth(ColIdx, 420)
                    else:
                        self._TableWidget.setColumnWidth(ColIdx, 100)

            if ActiveHeaders and self._TableWidget.columnWidth(0) < 220:
                self._TableWidget.setColumnWidth(0, 220)
        finally:
            self._TableWidget.blockSignals(False)
            self._TableWidget.setUpdatesEnabled(True)

        ScanModeText: str = "深度扫描" if self._bIsCurrentTreeDeepScanned else "快速浅扫描"
        self._StatusLabel.setText(
            f"共展示 {RowCount} 项 | 当前深度：{AllowedDepth}（最大 {self._CalculatedMaxDepth}）| 模式：{ScanModeText}"
        )

    def ExecuteCopy(self, InCopyStyle: str) -> None:
        """
        Description:
            调用 ClipboardFormatter 将当前表格可见列按选定风格与导出格式（EXCEL/Markdown）
            格式化并写入系统剪贴板，结果通过状态栏非阻塞提示。
        Arguments:
            InCopyStyle - Supplies: str，复制风格（'TAB制表符'、'文本制表符'、'同级' 或 '可视'）。
        Return: None
        Environment:
            必须在主界面线程调用（依赖 QApplication.clipboard）。
        """
        if not self._CurrentFlattenedRows:
            self._StatusLabel.setText("当前表格无内容可复制。")
            return

        Headers: List[str] = []
        for ColIdx in range(self._TableWidget.columnCount()):
            HeaderItem = self._TableWidget.horizontalHeaderItem(ColIdx)
            if HeaderItem is not None:
                Headers.append(HeaderItem.text())

        ExportFormat: str = self._ExportFormatCombo.currentText()
        bIncludeHeader: bool = self._IncludeHeaderCheck.isChecked()

        FormattedText: str = ClipboardFormatter.FormatData(
            InHeaders=Headers,
            InRowsData=self._CurrentFlattenedRows,
            InExportFormat=ExportFormat,
            InCopyStyle=InCopyStyle,
            InbIncludeHeader=bIncludeHeader,
        )
        Clipboard = QApplication.clipboard()
        if Clipboard is not None:
            Clipboard.setText(FormattedText)

        TimeStr: str = datetime.now().strftime("%H:%M:%S")
        self._StatusLabel.setText(
            f"[{TimeStr}] 已复制 {len(self._CurrentFlattenedRows)} 行至剪贴板（{ExportFormat} / {InCopyStyle}）"
        )
