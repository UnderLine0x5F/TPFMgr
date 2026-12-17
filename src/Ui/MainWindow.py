# -*- coding: utf-8 -*-
"""TPFMgr 主窗口实现（Solarized Light 风格，含任务执行与参数设置双标签页）。"""

from datetime import datetime
import os
import subprocess
import sys
from typing import Dict, List, Optional, Tuple

from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import (
    QBrush,
    QColor,
    QDragEnterEvent,
    QDragLeaveEvent,
    QDragMoveEvent,
    QDropEvent,
    QGuiApplication,
    QResizeEvent,
    QTextCursor,
)
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QAbstractScrollArea,
    QAction,
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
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
    EFunctionType,
    ELogLevel,
    ETaskStatus,
    kAppName,
    kAppVersion,
    kMergeSnapshotSuffix,
)
from src.Core.Models import LogRecordEntry, MenuNode, TaskItem, TaskProgressSnapshot
from src.Core.TableMergeModels import TableMergeConfig, TableMergeProject
from src.Services.ExcelService import ExcelService
from src.Services.LoggerService import CreateAppLogger
from src.Services.SettingsService import (
    AppSettings,
    SettingsService,
    kMaxAutoSaveReviewMin,
    kMaxCopyChunkSizeKB,
    kMaxFileRetryDelaySec,
    kMaxFileRetryMaxCount,
    kMaxLogFileBackupCount,
    kMaxLogFileMaxMB,
    kMaxUiMaxLogLines,
    kMinAutoSaveReviewMin,
    kMinCopyChunkSizeKB,
    kMinFileRetryDelaySec,
    kMinFileRetryMaxCount,
    kMinLogFileBackupCount,
    kMinLogFileMaxMB,
    kMinUiMaxLogLines,
)
from src.Services.TableMergeSnapshotService import TableMergeSnapshotService
from src.Ui.DirTraversalTab import DirTraversalTab
from src.Ui.SolarizedTheme import (
    BuildSolarizedLightQss,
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


def _OpenPathWithSystemDefault(InPath: str) -> None:
    """跨平台调用系统默认关联程序打开文件或目录。"""
    if sys.platform.startswith("win"):
        os.startfile(InPath)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", InPath])
    else:
        subprocess.Popen(["xdg-open", InPath])


class MainWindow(QMainWindow):
    """TPFMgr 主界面窗口，支持拖入 .xlsx、多级菜单、PDF 合并与 setting.json 参数管理。"""

    def __init__(self) -> None:
        super().__init__()
        self._Settings, LoadWarning = SettingsService.LoadSettings()
        self._Logger = CreateAppLogger(
            InOptLogsDir=self._Settings.LogsDir,
            InOptMaxBytes=self._Settings.LogFileMaxBytes,
            InOptBackupCount=self._Settings.LogFileBackupCount,
        )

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
        self._ColumnSaveTimer.timeout.connect(self._PersistBatchColumnWidths)

        self._MergeRuleSaveTimer: QTimer = QTimer(self)
        self._MergeRuleSaveTimer.setSingleShot(True)
        self._MergeRuleSaveTimer.setInterval(400)
        self._MergeRuleSaveTimer.timeout.connect(self._PersistTableMergeRuleConfig)

        self.setWindowTitle(f"{kAppName} v{kAppVersion} - Excel 驱动批量文件管理工具")
        self.setMinimumSize(680, 480)
        self._ApplyAdaptiveWindowGeometry()
        self.setAcceptDrops(True)
        self.setStyleSheet(BuildSolarizedLightQss())

        self._BuildUi()
        self._SyncSettingsToWidgets()
        self._ApplyFunctionSelection(EFunctionType.BatchCopy, EFunctionType.BatchCopy.value)

        if LoadWarning:
            self._AppendUiLog(ELogLevel.Warn, LoadWarning)
        self._AppendUiLog(
            ELogLevel.Info,
            f"程序已就绪。模板目录：{self._Settings.TemplateDir} | 日志目录：{self._Settings.LogsDir}",
        )

    def _ApplyAdaptiveWindowGeometry(self) -> None:
        """
        Description:
            依据主屏幕可用工作区尺寸自适应计算初始窗口宽高并居中摆放，确保低分辨率屏幕不越界。
        Arguments: None
        Return: None
        Environment:
            必须在主界面线程、QApplication 初始化完成后调用。
        """
        Screen = QGuiApplication.primaryScreen()
        if Screen is None:
            self.resize(960, 640)
            return

        AvailRect = Screen.availableGeometry()
        TargetWidth: int = max(720, min(1040, int(AvailRect.width() * 0.72)))
        TargetHeight: int = max(520, min(680, int(AvailRect.height() * 0.76)))
        TargetWidth = min(TargetWidth, int(AvailRect.width() * 0.92))
        TargetHeight = min(TargetHeight, int(AvailRect.height() * 0.92))
        self.resize(TargetWidth, TargetHeight)

        PosX: int = AvailRect.x() + max(0, (AvailRect.width() - TargetWidth) // 2)
        PosY: int = AvailRect.y() + max(0, (AvailRect.height() - TargetHeight) // 2)
        self.move(PosX, PosY)

    def _BuildUi(self) -> None:
        CentralWidget: QWidget = QWidget(self)
        self.setCentralWidget(CentralWidget)
        RootLayout: QVBoxLayout = QVBoxLayout(CentralWidget)
        RootLayout.setContentsMargins(8, 8, 8, 8)
        RootLayout.setSpacing(6)

        self._TabWidget: QTabWidget = QTabWidget(self)
        self._DirTraversalTab: DirTraversalTab = DirTraversalTab(self)
        self._TaskTab: QWidget = self._BuildTaskExecutionTab()
        self._SettingsTab: QWidget = self._BuildSettingsTab()

        self._TabWidget.addTab(self._DirTraversalTab, "目录遍历")
        self._TabWidget.addTab(self._TaskTab, "批量操作")
        self._TabWidget.addTab(self._SettingsTab, "参数设置")
        RootLayout.addWidget(self._TabWidget)

    def _BuildTaskExecutionTab(self) -> QWidget:
        TabWidget: QWidget = QWidget(self)
        TabLayout: QVBoxLayout = QVBoxLayout(TabWidget)
        TabLayout.setContentsMargins(8, 8, 8, 8)
        TabLayout.setSpacing(6)

        # 1. 顶部工具栏卡片
        TopCard: QFrame = QFrame(TabWidget)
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

        # 1.5 表格合并专属规则配置面板（仅选中“表格合并”时展示）
        self._TableMergeOptionsPanel: TableMergeOptionsPanel = TableMergeOptionsPanel(TabWidget)
        self._TableMergeOptionsPanel.setVisible(False)
        self._TableMergeOptionsPanel.ConfigChanged.connect(self._OnTableMergeOptionsChanged)
        TabLayout.addWidget(self._TableMergeOptionsPanel)

        # 2. 拖拽提示与列表操作条
        self._DropBanner: QFrame = QFrame(TabWidget)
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

        # 快捷合并模式专属双输入框（仅表格合并/PDF合并直拖多文件时显示，回车等同失焦应用至列表）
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

        # 3. 中部可拖拽分割区（上：类Excel单元格预览栏 + 任务列表，下：实时明细日志）
        Splitter: QSplitter = QSplitter(Qt.Vertical, TabWidget)

        TableContainer: QWidget = QWidget(Splitter)
        TableContainerLayout: QVBoxLayout = QVBoxLayout(TableContainer)
        TableContainerLayout.setContentsMargins(0, 0, 0, 0)
        TableContainerLayout.setSpacing(4)

        # 类 Excel 单元格内容预览栏（可折叠单行 / 展开自动换行，编辑仅作临时查看不修改表格数据）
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
        self._CellPreviewToggleBtn.setToolTip("展开/折叠单元格预览框（展开后自动换行）")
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
        # 关闭自动折行并启用右侧截断：保证路径等长文本在单元格内单行尽可能多显示，仅省略末尾字符且不溢出
        self._TaskTable.setWordWrap(False)
        self._TaskTable.setTextElideMode(Qt.ElideRight)

        HeaderView: QHeaderView = self._TaskTable.horizontalHeader()
        HeaderView.setStretchLastSection(False)
        for ColIdx in range(self._TaskTable.columnCount()):
            HeaderView.setSectionResizeMode(ColIdx, QHeaderView.Interactive)
        self._ApplySavedBatchColumnWidths()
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
        self._OpenReviewDirBtn.clicked.connect(self._OnOpenMergeReviewDirClicked)
        LogHeaderLayout.addWidget(self._OpenReviewDirBtn)

        self._OpenReviewBtn: QPushButton = QPushButton("打开审批", LogContainer)
        self._OpenReviewBtn.setEnabled(False)
        self._OpenReviewBtn.setToolTip("打开最近识别或拖入的 .tpfmerge 审批快照")
        self._OpenReviewBtn.clicked.connect(self._OnOpenLastReviewClicked)
        LogHeaderLayout.addWidget(self._OpenReviewBtn)

        self._OpenTemplateDirBtn: QPushButton = QPushButton("打开模板目录", LogContainer)
        self._OpenTemplateDirBtn.clicked.connect(self._OnOpenTemplateDirClicked)
        LogHeaderLayout.addWidget(self._OpenTemplateDirBtn)

        self._OpenLogsDirBtn: QPushButton = QPushButton("打开日志目录", LogContainer)
        self._OpenLogsDirBtn.clicked.connect(self._OnOpenLogsDirClicked)
        LogHeaderLayout.addWidget(self._OpenLogsDirBtn)

        self._OpenLastLogBtn: QPushButton = QPushButton("打开日志", LogContainer)
        self._OpenLastLogBtn.setEnabled(False)
        self._OpenLastLogBtn.setToolTip("打开最近一次批量执行自动导出的 Excel 日志文件")
        self._OpenLastLogBtn.clicked.connect(self._OnOpenLastLogClicked)
        LogHeaderLayout.addWidget(self._OpenLastLogBtn)

        self._ClearLogBtn: QPushButton = QPushButton("清空日志", LogContainer)
        self._ClearLogBtn.clicked.connect(self._OnClearLogClicked)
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
        ProgressCard: QFrame = QFrame(TabWidget)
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
        # 关闭“批量操作”页内全部子控件（含预览框、表格、日志框、快捷输入框及滚动视口）的自身拖放，
        # 使整个“批量操作”窗口任意位置拖入文件时均统一冒泡至 MainWindow.dropEvent 解析导入
        self._DisableChildWidgetDrops(TabWidget)
        return TabWidget

    @staticmethod
    def _DisableChildWidgetDrops(InRootWidget: QWidget) -> None:
        """
        Description:
            递归关闭容器及其全部子孙控件（含 QAbstractScrollArea 的 viewport）的自身 acceptDrops，
            防止 QPlainTextEdit/QLineEdit/QTableWidget 截获文件拖放事件导致无法全窗口拖入或破坏输入框状态。
        Arguments:
            InRootWidget - Mutates: QWidget，需关闭内部子控件拖放拦截的顶层容器控件。
        Return: None
        Environment:
            必须在主界面线程、目标容器的子控件构建完成后调用。
        """
        InRootWidget.setAcceptDrops(False)
        for Child in InRootWidget.findChildren(QWidget):
            Child.setAcceptDrops(False)
            if isinstance(Child, QAbstractScrollArea):
                Viewport = Child.viewport()
                if Viewport is not None:
                    Viewport.setAcceptDrops(False)

    def _BuildSettingsTab(self) -> QWidget:
        TabWidget: QWidget = QWidget(self)
        OuterLayout: QVBoxLayout = QVBoxLayout(TabWidget)
        OuterLayout.setContentsMargins(16, 16, 16, 16)
        OuterLayout.setSpacing(14)

        # 卡片 1：目录路径设置
        DirCard: QFrame = QFrame(TabWidget)
        DirCard.setObjectName("SettingsCard")
        DirCardLayout: QVBoxLayout = QVBoxLayout(DirCard)
        DirCardLayout.setContentsMargins(16, 14, 16, 14)
        DirCardLayout.setSpacing(10)

        DirTitle: QLabel = QLabel("目录设置（保存至 setting.json，下次启动自动加载）", DirCard)
        DirTitle.setObjectName("SectionLabel")
        DirCardLayout.addWidget(DirTitle)

        TemplateRow: QHBoxLayout = QHBoxLayout()
        TemplateLbl: QLabel = QLabel("模板目录：", DirCard)
        TemplateLbl.setFixedWidth(160)
        self._TemplateDirEdit: QLineEdit = QLineEdit(DirCard)
        self._TemplateDirEdit.setPlaceholderText("请选择或输入模板保存目录")
        BrowseTemplateBtn: QPushButton = QPushButton("浏览...", DirCard)
        BrowseTemplateBtn.clicked.connect(self._OnBrowseTemplateDirClicked)
        OpenTplBtn: QPushButton = QPushButton("打开目录", DirCard)
        OpenTplBtn.clicked.connect(self._OnOpenTemplateDirClicked)
        TemplateRow.addWidget(TemplateLbl)
        TemplateRow.addWidget(self._TemplateDirEdit, stretch=1)
        TemplateRow.addWidget(BrowseTemplateBtn)
        TemplateRow.addWidget(OpenTplBtn)
        DirCardLayout.addLayout(TemplateRow)

        LogsRow: QHBoxLayout = QHBoxLayout()
        LogsLbl: QLabel = QLabel("日志目录：", DirCard)
        LogsLbl.setFixedWidth(160)
        self._LogsDirEdit: QLineEdit = QLineEdit(DirCard)
        self._LogsDirEdit.setPlaceholderText("请选择或输入运行日志保存目录")
        BrowseLogsBtn: QPushButton = QPushButton("浏览...", DirCard)
        BrowseLogsBtn.clicked.connect(self._OnBrowseLogsDirClicked)
        OpenLogBtn: QPushButton = QPushButton("打开目录", DirCard)
        OpenLogBtn.clicked.connect(self._OnOpenLogsDirClicked)
        LogsRow.addWidget(LogsLbl)
        LogsRow.addWidget(self._LogsDirEdit, stretch=1)
        LogsRow.addWidget(BrowseLogsBtn)
        LogsRow.addWidget(OpenLogBtn)
        DirCardLayout.addLayout(LogsRow)

        ReviewRow: QHBoxLayout = QHBoxLayout()
        ReviewLbl: QLabel = QLabel("识别结果目录：", DirCard)
        ReviewLbl.setFixedWidth(160)
        self._MergeReviewDirEdit: QLineEdit = QLineEdit(DirCard)
        self._MergeReviewDirEdit.setPlaceholderText("请选择或输入表格合并识别快照(.tpfmerge)保存目录")
        BrowseReviewBtn: QPushButton = QPushButton("浏览...", DirCard)
        BrowseReviewBtn.clicked.connect(self._OnBrowseMergeReviewDirClicked)
        OpenReviewBtn: QPushButton = QPushButton("打开目录", DirCard)
        OpenReviewBtn.clicked.connect(self._OnOpenMergeReviewDirClicked)
        ReviewRow.addWidget(ReviewLbl)
        ReviewRow.addWidget(self._MergeReviewDirEdit, stretch=1)
        ReviewRow.addWidget(BrowseReviewBtn)
        ReviewRow.addWidget(OpenReviewBtn)
        DirCardLayout.addLayout(ReviewRow)

        OuterLayout.addWidget(DirCard)

        # 卡片 2：运行与日志参数设置
        ParamCard: QFrame = QFrame(TabWidget)
        ParamCard.setObjectName("SettingsCard")
        ParamCardLayout: QVBoxLayout = QVBoxLayout(ParamCard)
        ParamCardLayout.setContentsMargins(16, 14, 16, 14)
        ParamCardLayout.setSpacing(10)

        ParamTitle: QLabel = QLabel("运行参数设置（点击保存后立即生效并持久化至 setting.json）", ParamCard)
        ParamTitle.setObjectName("SectionLabel")
        ParamCardLayout.addWidget(ParamTitle)

        FormLayout: QFormLayout = QFormLayout()
        FormLayout.setSpacing(10)
        FormLayout.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self._ChunkSizeSpin: QSpinBox = QSpinBox(ParamCard)
        self._ChunkSizeSpin.setRange(kMinCopyChunkSizeKB, kMaxCopyChunkSizeKB)
        self._ChunkSizeSpin.setSingleStep(128)
        self._ChunkSizeSpin.setSuffix(" KB")
        self._ChunkSizeSpin.setFixedWidth(180)
        FormLayout.addRow("单次任务分块缓冲区大小：", self._ChunkSizeSpin)

        self._RetryMaxSpin: QSpinBox = QSpinBox(ParamCard)
        self._RetryMaxSpin.setRange(kMinFileRetryMaxCount, kMaxFileRetryMaxCount)
        self._RetryMaxSpin.setSuffix(" 次")
        self._RetryMaxSpin.setFixedWidth(180)
        FormLayout.addRow("占用冲突最大重试次数：", self._RetryMaxSpin)

        self._RetryDelaySpin: QDoubleSpinBox = QDoubleSpinBox(ParamCard)
        self._RetryDelaySpin.setRange(kMinFileRetryDelaySec, kMaxFileRetryDelaySec)
        self._RetryDelaySpin.setSingleStep(0.05)
        self._RetryDelaySpin.setDecimals(2)
        self._RetryDelaySpin.setSuffix(" 秒")
        self._RetryDelaySpin.setFixedWidth(180)
        FormLayout.addRow("冲突重试等待时间：", self._RetryDelaySpin)

        self._LogMaxMbSpin: QSpinBox = QSpinBox(ParamCard)
        self._LogMaxMbSpin.setRange(kMinLogFileMaxMB, kMaxLogFileMaxMB)
        self._LogMaxMbSpin.setSuffix(" MB")
        self._LogMaxMbSpin.setFixedWidth(180)
        FormLayout.addRow("单日志文件上限：", self._LogMaxMbSpin)

        self._LogBackupSpin: QSpinBox = QSpinBox(ParamCard)
        self._LogBackupSpin.setRange(kMinLogFileBackupCount, kMaxLogFileBackupCount)
        self._LogBackupSpin.setSuffix(" 份")
        self._LogBackupSpin.setFixedWidth(180)
        FormLayout.addRow("日志保留份数：", self._LogBackupSpin)

        self._UiMaxLogLinesSpin: QSpinBox = QSpinBox(ParamCard)
        self._UiMaxLogLinesSpin.setRange(kMinUiMaxLogLines, kMaxUiMaxLogLines)
        self._UiMaxLogLinesSpin.setSingleStep(500)
        self._UiMaxLogLinesSpin.setSuffix(" 行")
        self._UiMaxLogLinesSpin.setFixedWidth(180)
        FormLayout.addRow("界面日志最大行数：", self._UiMaxLogLinesSpin)

        self._ShowLongPathPrefixCheck: QCheckBox = QCheckBox(r"日志中显示超长路径的 \\?\ 前缀", ParamCard)
        self._ShowLongPathPrefixCheck.setToolTip(
            r"默认关闭（日志路径可直接复制到资源管理器）；开启后，长度达到 260 字符的路径将在日志中显示 \\?\ 前缀"
        )
        FormLayout.addRow("超长路径日志前缀：", self._ShowLongPathPrefixCheck)

        AutoSaveRow: QHBoxLayout = QHBoxLayout()
        self._AutoSaveReviewCheck: QCheckBox = QCheckBox("开启审批自动保存，间隔", ParamCard)
        self._AutoSaveReviewSpin: QSpinBox = QSpinBox(ParamCard)
        self._AutoSaveReviewSpin.setRange(kMinAutoSaveReviewMin, kMaxAutoSaveReviewMin)
        self._AutoSaveReviewSpin.setSuffix(" 分钟")
        self._AutoSaveReviewSpin.setFixedWidth(96)
        AutoSaveRow.addWidget(self._AutoSaveReviewCheck)
        AutoSaveRow.addWidget(self._AutoSaveReviewSpin)
        AutoSaveRow.addStretch(1)
        FormLayout.addRow("表格合并快照自动保存：", AutoSaveRow)

        ParamCardLayout.addLayout(FormLayout)
        OuterLayout.addWidget(ParamCard)

        # 底部操作条：状态提示 + 保存 / 重置按钮
        ActionRow: QHBoxLayout = QHBoxLayout()
        self._SettingsStatusLabel: QLabel = QLabel(
            f"配置文件路径：{SettingsService.GetSettingsFilePath()}", TabWidget
        )
        self._SettingsStatusLabel.setObjectName("HintLabel")
        ActionRow.addWidget(self._SettingsStatusLabel)
        ActionRow.addStretch(1)

        self._ResetSettingsBtn: QPushButton = QPushButton("重置为默认", TabWidget)
        self._ResetSettingsBtn.clicked.connect(self._OnResetSettingsClicked)
        ActionRow.addWidget(self._ResetSettingsBtn)

        self._SaveSettingsBtn: QPushButton = QPushButton("保存设置", TabWidget)
        self._SaveSettingsBtn.setObjectName("PrimaryButton")
        self._SaveSettingsBtn.clicked.connect(self._OnSaveSettingsClicked)
        ActionRow.addWidget(self._SaveSettingsBtn)

        OuterLayout.addLayout(ActionRow)
        OuterLayout.addStretch(1)
        return TabWidget

    def _SyncSettingsToWidgets(self) -> None:
        self._TemplateDirEdit.setText(self._Settings.TemplateDir)
        self._LogsDirEdit.setText(self._Settings.LogsDir)
        self._MergeReviewDirEdit.setText(self._Settings.MergeReviewDir)
        self._ChunkSizeSpin.setValue(self._Settings.CopyChunkSizeKB)
        self._RetryMaxSpin.setValue(self._Settings.FileRetryMaxCount)
        self._RetryDelaySpin.setValue(self._Settings.FileRetryDelaySec)
        self._LogMaxMbSpin.setValue(self._Settings.LogFileMaxMB)
        self._LogBackupSpin.setValue(self._Settings.LogFileBackupCount)
        self._UiMaxLogLinesSpin.setValue(self._Settings.UiMaxLogLines)
        self._ShowLongPathPrefixCheck.setChecked(self._Settings.bShowLongPathPrefixInLog)
        self._AutoSaveReviewCheck.setChecked(self._Settings.bAutoSaveReviewSnapshot)
        self._AutoSaveReviewSpin.setValue(self._Settings.AutoSaveReviewIntervalMin)
        self._TableMergeOptionsPanel.ApplyConfig(
            TableMergeConfig.FromDict(self._Settings.TableMergeRuleConfig)
        )

    def _OnBrowseMergeReviewDirClicked(self) -> None:
        StartDir: str = self._MergeReviewDirEdit.text().strip() or self._Settings.MergeReviewDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择识别结果保存目录", StartDir)
        if SelectedDir:
            self._MergeReviewDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings(InOptReason="已更新识别结果目录并保存至 setting.json")

    def _OnOpenMergeReviewDirClicked(self) -> None:
        try:
            os.makedirs(self._Settings.MergeReviewDir, exist_ok=True)
            _OpenPathWithSystemDefault(self._Settings.MergeReviewDir)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"打开识别结果目录失败：{Err}")

    def _OnBrowseTemplateDirClicked(self) -> None:
        StartDir: str = self._TemplateDirEdit.text().strip() or self._Settings.TemplateDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择模板保存目录", StartDir)
        if SelectedDir:
            self._TemplateDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings(InOptReason="已更新模板目录并保存至 setting.json")

    def _OnBrowseLogsDirClicked(self) -> None:
        StartDir: str = self._LogsDirEdit.text().strip() or self._Settings.LogsDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择日志保存目录", StartDir)
        if SelectedDir:
            self._LogsDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings(InOptReason="已更新日志目录并保存至 setting.json")

    def _OnSaveSettingsClicked(self) -> None:
        self._SaveCurrentSettings(InOptReason="全部参数已保存至 setting.json 并立即生效")

    def _SaveCurrentSettings(self, InOptReason: str = "") -> None:
        """
        Description:
            收集“参数设置”标签页中的目录与运行参数（同时保留当前记忆的表格列宽），原子保存至
            setting.json，并立即热更新界面日志行数上限与标准库轮转 Logger。
        Arguments:
            InOptReason - Optionally supplies: str，保存成功后展示在状态栏与日志区的提示文案。
        Return: None
        Environment:
            必须在主界面线程、无后台任务执行时调用；目标目录需具备创建与写入权限。
        """
        # 组装新设置对象并执行目录创建与原子落盘
        Defaults: AppSettings = SettingsService.CreateDefaultSettings()
        TemplateDirText: str = self._TemplateDirEdit.text().strip()
        LogsDirText: str = self._LogsDirEdit.text().strip()
        ReviewDirText: str = self._MergeReviewDirEdit.text().strip()

        NewSettings: AppSettings = AppSettings(
            TemplateDir=os.path.normpath(TemplateDirText) if TemplateDirText else Defaults.TemplateDir,
            LogsDir=os.path.normpath(LogsDirText) if LogsDirText else Defaults.LogsDir,
            MergeReviewDir=os.path.normpath(ReviewDirText) if ReviewDirText else Defaults.MergeReviewDir,
            CopyChunkSizeKB=self._ChunkSizeSpin.value(),
            FileRetryMaxCount=self._RetryMaxSpin.value(),
            FileRetryDelaySec=round(self._RetryDelaySpin.value(), 2),
            LogFileMaxMB=self._LogMaxMbSpin.value(),
            LogFileBackupCount=self._LogBackupSpin.value(),
            UiMaxLogLines=self._UiMaxLogLinesSpin.value(),
            BatchTableColumnWidths=list(self._Settings.BatchTableColumnWidths),
            bShowLongPathPrefixInLog=self._ShowLongPathPrefixCheck.isChecked(),
            bAutoSaveReviewSnapshot=self._AutoSaveReviewCheck.isChecked(),
            AutoSaveReviewIntervalMin=self._AutoSaveReviewSpin.value(),
            TableMergeRuleConfig=dict(self._Settings.TableMergeRuleConfig),
        )

        try:
            os.makedirs(NewSettings.TemplateDir, exist_ok=True)
            os.makedirs(NewSettings.LogsDir, exist_ok=True)
            os.makedirs(NewSettings.MergeReviewDir, exist_ok=True)
            SavedPath: str = SettingsService.SaveSettings(NewSettings)
        except Exception as Err:
            ErrMsg: str = f"保存 setting.json 失败：{Err}"
            self._SettingsStatusLabel.setText(ErrMsg)
            self._AppendUiLog(ELogLevel.Error, ErrMsg)
            return

        self._Settings = NewSettings
        self._SyncSettingsToWidgets()
        self._LogViewer.setMaximumBlockCount(self._Settings.UiMaxLogLines)
        self._Logger = CreateAppLogger(
            InOptLogsDir=self._Settings.LogsDir,
            InOptMaxBytes=self._Settings.LogFileMaxBytes,
            InOptBackupCount=self._Settings.LogFileBackupCount,
        )
        Notice: str = InOptReason if InOptReason else f"设置已保存：{SavedPath}"
        self._SettingsStatusLabel.setText(f"{Notice} ({datetime.now().strftime('%H:%M:%S')})")
        self._AppendUiLog(ELogLevel.Info, Notice)

    def _OnResetSettingsClicked(self) -> None:
        self._Settings = SettingsService.CreateDefaultSettings()
        self._SyncSettingsToWidgets()
        self._ApplySavedBatchColumnWidths()
        self._SaveCurrentSettings(InOptReason="已将目录与全部运行参数重置为默认值并写入 setting.json")

    def _ApplySavedBatchColumnWidths(self) -> None:
        """从当前设置恢复批量操作表格各列宽度，避免路径列被挤压省略。"""
        self._bSuppressColumnWidthSave = True
        try:
            Widths: List[int] = self._Settings.BatchTableColumnWidths
            for ColIdx, WidthPx in enumerate(Widths):
                if ColIdx < self._TaskTable.columnCount() and WidthPx > 0:
                    self._TaskTable.setColumnWidth(ColIdx, WidthPx)
        finally:
            self._bSuppressColumnWidthSave = False

    def _OnBatchTableColumnResized(self, InLogicalIndex: int, InOldSize: int, InNewSize: int) -> None:
        """用户手动拖动调整列宽时更新内存并防抖持久化到 setting.json。"""
        if self._bSuppressColumnWidthSave or InNewSize <= 0:
            return
        if 0 <= InLogicalIndex < len(self._Settings.BatchTableColumnWidths):
            self._Settings.BatchTableColumnWidths[InLogicalIndex] = InNewSize
            self._ColumnSaveTimer.start()

    def _PersistBatchColumnWidths(self) -> None:
        try:
            SettingsService.SaveSettings(self._Settings)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Warn, f"保存表格列宽至 setting.json 失败：{Err}")

    def _OnTableMergeOptionsChanged(self) -> None:
        """表格合并识别规则变动时更新内存配置并防抖持久化至 setting.json。"""
        SelectedPolicy: EConflictPolicy = self._ConflictCombo.currentData() or EConflictPolicy.Rename
        CurrentCfg: TableMergeConfig = self._TableMergeOptionsPanel.BuildConfig(SelectedPolicy)
        self._Settings.TableMergeRuleConfig = CurrentCfg.ToDict()
        self._MergeRuleSaveTimer.start()

    def _PersistTableMergeRuleConfig(self) -> None:
        try:
            SettingsService.SaveSettings(self._Settings)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Warn, f"保存表格合并识别规则至 setting.json 失败：{Err}")

    def _PopulateMultiLevelMenu(
        self,
        InParentMenu: QMenu,
        InNodes: Tuple[MenuNode, ...],
        InPathPrefix: str,
    ) -> None:
        """递归构建支持无限级联子菜单的功能下拉树。"""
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
        """
        Description:
            切换当前批量操作功能，动态控制“已有文件”冲突菜单与“是否以压缩包命名”勾选项显隐，
            刷新表格列标题并保留已记忆列宽；若功能变更且原队列非空则清空旧队列防止列语义错乱。
        Arguments:
            InFunctionType - Supplies: EFunctionType，新选中的功能类型枚举。
            InDisplayPath - Supplies: str，显示在多级下拉按钮上的完整层级路径文案。
        Return: None
        Environment:
            必须在主界面线程、无后台任务执行时调用。
        """
        bFunctionChanged: bool = InFunctionType != self._CurrentFunction
        self._CurrentFunction = InFunctionType
        self._FunctionMenuButton.setText(f"{InDisplayPath}  ▼")

        # 批量复制、批量解压与表格合并适用“已有文件”冲突策略
        bShowConflict: bool = InFunctionType in (
            EFunctionType.BatchCopy,
            EFunctionType.BatchExtract,
            EFunctionType.TableMerge,
        )
        self._ConflictLabel.setVisible(bShowConflict)
        self._ConflictCombo.setVisible(bShowConflict)

        bIsExtract: bool = InFunctionType == EFunctionType.BatchExtract
        self._UseArchiveNameCheck.setVisible(bIsExtract)

        bIsTableMerge: bool = InFunctionType == EFunctionType.TableMerge
        self._TableMergeOptionsPanel.setVisible(bIsTableMerge)
        self._RunBtn.setText("开始识别" if bIsTableMerge else "开始执行")
        self._DryRunCheck.setVisible(not bIsTableMerge)

        self._bSuppressColumnWidthSave = True
        try:
            if InFunctionType == EFunctionType.BatchDelete:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "删除目标路径", "目标路径(无)", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, True)
            elif InFunctionType == EFunctionType.BatchExtract:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "压缩包路径", "解压至目录", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.BatchCompress:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "源路径", "输出压缩包路径", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.PdfMerge:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "源 PDF 路径", "输出 PDF 路径", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, False)
            elif InFunctionType == EFunctionType.TableMerge:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "源表格路径", "合并输出路径", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, False)
            else:
                self._TaskTable.setHorizontalHeaderLabels(
                    ["#", "来源文件(行)", "源路径", "保存目标路径", "状态", "明细说明"]
                )
                self._TaskTable.setColumnHidden(3, False)
            self._ApplySavedBatchColumnWidths()
        finally:
            self._bSuppressColumnWidthSave = False

        if bFunctionChanged and self._Tasks:
            self._ClearTaskList()
            self._AppendUiLog(
                ELogLevel.Warn,
                f"已切换功能为【{InFunctionType.value}】，为避免参数列错乱已自动清空原任务列表。",
            )
        elif bFunctionChanged:
            self._AppendUiLog(ELogLevel.Info, f"当前功能切换为：【{InFunctionType.value}】")

    def _OnUseArchiveNameToggled(self) -> None:
        """切换“是否以压缩包命名”勾选框时，实时刷新列表中待执行解压任务的目标目录。"""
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

        self._AppendUiLog(
            ELogLevel.Info,
            f"已更新解压目录规则：是否以压缩包命名 = {'是' if bUseFolder else '否'}",
        )

    def _OnGenerateTemplateClicked(self) -> None:
        """在用户配置的模板目录下生成对应功能的模板并自动打开。"""
        try:
            TemplatePath: str = ExcelService.GenerateTemplate(
                InFunctionType=self._CurrentFunction,
                InOptTemplateDir=self._Settings.TemplateDir,
            )
            self._AppendUiLog(ELogLevel.Info, f"已生成模板文件：{TemplatePath}")
            try:
                _OpenPathWithSystemDefault(TemplatePath)
            except Exception as OpenErr:
                self._AppendUiLog(
                    ELogLevel.Warn,
                    f"模板已生成但自动打开失败（请手动打开 {TemplatePath}）：{OpenErr}",
                )
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"生成模板失败：{Err}")

    def _OnImportExcelClicked(self) -> None:
        FilePaths, _ = QFileDialog.getOpenFileNames(
            self,
            "选择参数 Excel 或识别快照文件",
            self._Settings.TemplateDir,
            f"Excel 参数表与识别快照 (*.xlsx *{kMergeSnapshotSuffix})",
        )
        if FilePaths:
            self._ImportExcelFiles(FilePaths)

    def dragEnterEvent(self, InEvent: QDragEnterEvent) -> None:
        """PyQt5 原生拖入事件：接受包含本地文件的拖拽。"""
        bAnyRunning: bool = (self._Worker is not None and self._Worker.isRunning()) or (
            self._RecognizeWorker is not None and self._RecognizeWorker.isRunning()
        )
        if bAnyRunning:
            InEvent.ignore()
            return
        if InEvent.mimeData().hasUrls():
            InEvent.acceptProposedAction()
            self._SetDragActiveVisual(True)
        else:
            InEvent.ignore()

    def dragMoveEvent(self, InEvent: QDragMoveEvent) -> None:
        """保持拖拽经过整个窗口任意子控件上方时持续处于可放置状态。"""
        bAnyRunning: bool = (self._Worker is not None and self._Worker.isRunning()) or (
            self._RecognizeWorker is not None and self._RecognizeWorker.isRunning()
        )
        if bAnyRunning or not InEvent.mimeData().hasUrls():
            InEvent.ignore()
            return
        InEvent.acceptProposedAction()

    def dragLeaveEvent(self, InEvent: QDragLeaveEvent) -> None:
        self._SetDragActiveVisual(False)
        InEvent.accept()

    def dropEvent(self, InEvent: QDropEvent) -> None:
        """按当前所在标签页分流拖拽事件：目录遍历页切路径，其余页导入 .xlsx 任务。"""
        self._SetDragActiveVisual(False)

        if self._TabWidget.currentWidget() is self._DirTraversalTab:
            if self._DirTraversalTab.ApplyDroppedUrls(InEvent.mimeData()):
                InEvent.acceptProposedAction()
                return

        if self._Worker is not None and self._Worker.isRunning():
            self._AppendUiLog(ELogLevel.Warn, "任务执行中，暂不允许拖入新文件。")
            InEvent.ignore()
            return

        # 在批量操作或参数设置页拖入时切回批量操作标签页，确保用户立即看到导入结果
        self._TabWidget.setCurrentWidget(self._TaskTab)
        DroppedPaths: List[str] = [
            Url.toLocalFile() for Url in InEvent.mimeData().urls() if Url.isLocalFile()
        ]
        if DroppedPaths:
            self._ImportExcelFiles(DroppedPaths)
        InEvent.acceptProposedAction()

    def _SetDragActiveVisual(self, InbActive: bool) -> None:
        self._DropBanner.setProperty("dragActive", InbActive)
        self._DropBanner.style().unpolish(self._DropBanner)
        self._DropBanner.style().polish(self._DropBanner)

    def _ImportExcelFiles(self, InFilePaths: List[str]) -> None:
        """
        Description:
            批量解析用户拖入或选择的 .xlsx 文件并追加至任务队列与表格展示（不自动开始执行）；
            若拖入的是 .tpfmerge 离线识别快照，则直接加载并弹出识别审批窗口继续审批工作。
            解析错误或单行路径非法均以非阻塞日志与表格标红提示，不弹出模态报错窗。
        Arguments:
            InFilePaths - Supplies: List[str]，待导入的本地 .xlsx 或 .tpfmerge 文件路径列表。
        Return: None
        Environment:
            必须在主界面线程、无后台任务执行时调用。
        """
        # 优先拦截 .tpfmerge 离线识别快照并拉起审批窗口
        SnapshotPaths: List[str] = [P for P in InFilePaths if P.lower().endswith(kMergeSnapshotSuffix)]
        OtherPaths: List[str] = [P for P in InFilePaths if not P.lower().endswith(kMergeSnapshotSuffix)]

        for SnapPath in SnapshotPaths:
            self._OpenSnapshotReviewDialog(SnapPath)

        if not OtherPaths:
            return

        # 表格合并与 PDF 合并的快捷直拖模式判定
        if self._CurrentFunction == EFunctionType.TableMerge:
            TableFiles: List[str] = [
                P for P in OtherPaths
                if os.path.isfile(P) and P.lower().endswith((".xlsx", ".xls", ".csv"))
            ]
            bEnterQuickTable: bool = (
                (self._bQuickMergeMode and len(TableFiles) >= 1)
                or (not self._bQuickMergeMode and len(TableFiles) >= 2)
            )
            if bEnterQuickTable:
                self._AppendQuickMergeFiles(TableFiles, ".xlsx")
                return

        if self._CurrentFunction == EFunctionType.PdfMerge:
            PdfFiles: List[str] = [
                P for P in OtherPaths if os.path.isfile(P) and P.lower().endswith(".pdf")
            ]
            # PDF 合并拖入任意数量（>= 1 个）.pdf 均直接进入/追加快捷合并模式
            if len(PdfFiles) >= 1:
                self._AppendQuickMergeFiles(PdfFiles, ".pdf")
                return

        ExcelPaths: List[str] = OtherPaths
        bUseArchiveFolder: bool = self._UseArchiveNameCheck.isChecked()
        TotalAdded: int = 0
        InvalidAdded: int = 0

        for FilePath in ExcelPaths:
            try:
                ParsedItems: List[TaskItem] = ExcelService.ParseTasksFromExcel(
                    InExcelPath=FilePath,
                    InFunctionType=self._CurrentFunction,
                    InStartTaskId=self._NextTaskId,
                    InOptUseArchiveNameFolder=bUseArchiveFolder,
                )
            except Exception as Err:
                self._AppendUiLog(ELogLevel.Error, f"导入失败 [{os.path.basename(FilePath)}]：{Err}")
                continue

            if not ParsedItems:
                self._AppendUiLog(ELogLevel.Warn, f"文件无有效数据行：{os.path.basename(FilePath)}")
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

            self._AppendUiLog(
                ELogLevel.Info,
                f"已导入 [{os.path.basename(FilePath)}]：新增 {len(ParsedItems)} 条任务（当前列表共 {len(self._Tasks)} 条）。",
            )

        if InvalidAdded > 0:
            self._AppendUiLog(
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
            if ColIdx in (0, 4):
                CellItem.setTextAlignment(Qt.AlignCenter)
            else:
                CellItem.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            if RowBgColor is not None:
                CellItem.setBackground(QBrush(RowBgColor))
            if ColIdx == 4:
                CellItem.setForeground(QBrush(StatusFgColor))
            CellItem.setToolTip(Text)
            self._TaskTable.setItem(InRowIdx, ColIdx, CellItem)

    def _OnDeleteSelectedClicked(self) -> None:
        SelectedRows: List[int] = sorted(
            {Index.row() for Index in self._TaskTable.selectedIndexes()},
            reverse=True,
        )
        if not SelectedRows:
            self._AppendUiLog(ELogLevel.Warn, "请先在列表中选中需要删除的任务行。")
            return

        for RowIdx in SelectedRows:
            self._TaskTable.removeRow(RowIdx)
            del self._Tasks[RowIdx]

        self._RebuildTaskIndexMap()
        self._OverallProgLabel.setText(f"整体执行进度：0 / {len(self._Tasks)}")
        self._AppendUiLog(ELogLevel.Info, f"已从列表移除 {len(SelectedRows)} 项，剩余 {len(self._Tasks)} 项。")

    def _OnClearListClicked(self) -> None:
        if not self._Tasks:
            return
        self._ClearTaskList()
        self._AppendUiLog(ELogLevel.Info, "已清空任务列表。")

    def _AppendQuickMergeFiles(self, InSourceFiles: List[str], InDefaultExt: str) -> None:
        """
        Description:
            表格合并与 PDF 合并的快捷多文件直拖处理。首次触发时以首个文件所在目录与
            “{首个文件名}_合并{扩展名}”填充操作栏双输入框；若已在快捷模式则保留现有目录与文件名仅追加源文件。
        Arguments:
            InSourceFiles - Supplies: List[str]，拖入的待合并源文件路径列表。
            InDefaultExt - Supplies: str，默认输出扩展名（'.xlsx' 或 '.pdf'）。
        Return: None
        Environment:
            必须在主界面线程、无后台任务执行时调用。
        """
        if not InSourceFiles:
            return

        if not self._bQuickMergeMode:
            FirstFile: str = os.path.normpath(InSourceFiles[0])
            DefaultDir: str = os.path.dirname(FirstFile)
            FirstStem: str = os.path.splitext(os.path.basename(FirstFile))[0]
            DefaultName: str = f"{FirstStem}_合并{InDefaultExt}"
            self._QuickSaveDirEdit.setText(DefaultDir)
            self._QuickSaveNameEdit.setText(DefaultName)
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
                RawFields=(os.path.dirname(NormSrc), os.path.basename(NormSrc), self._QuickSaveDirEdit.text().strip(), self._QuickSaveNameEdit.text().strip()),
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
        self._AppendUiLog(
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
        """焦点移开（或按回车失焦）时将快捷合并保存目录与文件名实时同步至下方任务列表。"""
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
        # 清空列表后退出快捷合并模式，恢复默认操作栏提示
        self._bQuickMergeMode = False
        self._QuickMergeContainer.setVisible(False)
        self._DropHintLabel.setVisible(True)

    def _RebuildTaskIndexMap(self) -> None:
        self._TaskIdToRow = {Item.TaskId: Idx for Idx, Item in enumerate(self._Tasks)}

    def _SetRunningControlsState(self, InbRunning: bool) -> None:
        self._FunctionMenuButton.setEnabled(not InbRunning)
        self._GenerateTemplateBtn.setEnabled(not InbRunning)
        self._ConflictCombo.setEnabled(not InbRunning)
        self._UseArchiveNameCheck.setEnabled(not InbRunning)
        self._DryRunCheck.setEnabled(not InbRunning)
        self._ImportExcelBtn.setEnabled(not InbRunning)
        self._DeleteSelectedBtn.setEnabled(not InbRunning)
        self._ClearListBtn.setEnabled(not InbRunning)
        self._QuickSaveDirEdit.setEnabled(not InbRunning)
        self._QuickSaveNameEdit.setEnabled(not InbRunning)
        self._QuickBrowseDirBtn.setEnabled(not InbRunning)
        self._RunBtn.setEnabled(not InbRunning)
        self._PauseBtn.setEnabled(InbRunning)
        if not InbRunning:
            self._PauseBtn.setText("暂停")
        self._StopBtn.setEnabled(InbRunning)
        self._SaveSettingsBtn.setEnabled(not InbRunning)
        self._ResetSettingsBtn.setEnabled(not InbRunning)

    def _OnStartExecutionClicked(self) -> None:
        """
        Description:
            启动后台 TaskWorkerThread 执行当前队列中的全部任务。启动前重置非错误项状态、
            锁定参数与编辑控件、启用“暂停”与“立刻停止”按钮，并绑定进度/日志/完成信号。
        Arguments: None
        Return: None
        Environment:
            必须在主界面线程调用；任务列表为空时仅写告警日志并返回。
        """
        if not self._Tasks:
            self._AppendUiLog(ELogLevel.Warn, "任务列表为空，请先拖入或导入 .xlsx 参数文件。")
            return

        # 重置上次运行的状态（参数错误项保持 Invalid，其余重置为 Pending）
        for RowIdx, Item in enumerate(self._Tasks):
            if Item.Status != ETaskStatus.Invalid:
                Item.Status = ETaskStatus.Pending
                Item.Message = "等待执行"
                self._UpdateTableRow(RowIdx, Item)

        self._FileProgressBar.setValue(0)
        self._OverallProgressBar.setValue(0)
        # 每次重新开始执行时暂禁用“打开日志”，待本次运行完毕导出新日志后再刷新指向并启用
        self._LastExportedLogPath = ""
        self._OpenLastLogBtn.setEnabled(False)
        self._SetRunningControlsState(True)

        SelectedPolicy: EConflictPolicy = self._ConflictCombo.currentData()

        # 表格合并模式进入“开始识别 -> 生成快照 -> 弹出审批窗口”专属流程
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

        bDryRun: bool = self._DryRunCheck.isChecked()

        self._Worker = TaskWorkerThread(
            InTasks=self._Tasks,
            InFunctionType=self._CurrentFunction,
            InConflictPolicy=SelectedPolicy,
            InbDryRun=bDryRun,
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
            self._AppendUiLog(ELogLevel.Warn, "任务已暂停，点击“继续”可恢复执行，或点击“立刻停止”终止。")
        else:
            ActiveWorker.Resume()
            self._PauseBtn.setText("暂停")
            self._AppendUiLog(ELogLevel.Info, "已恢复执行批量任务。")

    def _OnStopExecutionClicked(self) -> None:
        ActiveWorker = self._RecognizeWorker if (self._RecognizeWorker and self._RecognizeWorker.isRunning()) else self._Worker
        if ActiveWorker is not None and ActiveWorker.isRunning():
            self._PauseBtn.setEnabled(False)
            self._StopBtn.setEnabled(False)
            self._AppendUiLog(ELogLevel.Warn, "正在请求立刻停止当前批量任务...")
            ActiveWorker.RequestStop()

    def _OnToggleCellPreviewExpanded(self) -> None:
        """在单行折叠与多行自动换行展开（1~5 行自适应高度，超出滚动）间切换单元格预览输入框。"""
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
        """计算预览框在当前视口宽度下自动换行后的总视觉行数。"""
        Doc = self._CellPreviewEdit.document()
        ViewportWidth: int = self._CellPreviewEdit.viewport().width()
        if ViewportWidth > 0:
            Doc.setTextWidth(float(ViewportWidth))

        TotalLines: int = 0
        Block = Doc.begin()
        while Block.isValid():
            Layout = Block.layout()
            LineCount: int = Layout.lineCount() if Layout is not None else 0
            TotalLines += max(1, LineCount)
            Block = Block.next()
        return max(kCellPreviewMinLines, TotalLines)

    def _AdjustCellPreviewHeight(self) -> None:
        """
        Description:
            根据展开/折叠状态与当前文本自动换行后的视觉行数动态调整单元格预览框高度：
            折叠态恒为 1 行高度；展开态在 [1, 5] 行间自适应展开，超出 5 行时锁定 5 行高度并由
            垂直滚动条承载剩余内容。
        Arguments: None
        Return: None
        Environment:
            必须在主界面线程调用。
        """
        LineHeight: int = max(14, self._CellPreviewEdit.fontMetrics().lineSpacing())
        SingleLineHeight: int = max(26, LineHeight + kCellPreviewChromeHeightPx)

        if not self._bCellPreviewExpanded:
            self._CellPreviewEdit.setFixedHeight(SingleLineHeight)
            return

        VisualLines: int = self._ComputeCellPreviewVisualLineCount()
        ClampedLines: int = max(kCellPreviewMinLines, min(kCellPreviewMaxLines, VisualLines))
        TargetHeight: int = max(SingleLineHeight, ClampedLines * LineHeight + kCellPreviewChromeHeightPx)
        self._CellPreviewEdit.setFixedHeight(TargetHeight)

    def resizeEvent(self, InEvent: QResizeEvent) -> None:
        super().resizeEvent(InEvent)
        if self._bCellPreviewExpanded:
            self._ScheduleAdjustCellPreviewHeight()

    def _OnTaskTableCurrentCellChanged(
        self,
        InCurrentRow: int,
        InCurrentCol: int,
        _InPrevRow: int,
        _InPrevCol: int,
    ) -> None:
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
        CellText: str = CellItem.text() if CellItem is not None else ""
        self._CellPreviewColLabel.setText(f"[{ColName}]")
        self._CellPreviewEdit.setPlainText(CellText)
        self._CellPreviewEdit.moveCursor(QTextCursor.Start)
        self._CellPreviewEdit.horizontalScrollBar().setValue(0)
        self._CellPreviewEdit.verticalScrollBar().setValue(0)
        self._ScheduleAdjustCellPreviewHeight()

    def _OnOpenLastReviewClicked(self) -> None:
        if not self._LastSnapshotPath or not os.path.isfile(self._LastSnapshotPath):
            self._OpenReviewBtn.setEnabled(False)
            self._AppendUiLog(ELogLevel.Error, "当前无有效可打开的最近审批快照文件。")
            return
        self._OpenSnapshotReviewDialog(self._LastSnapshotPath)

    def _OnTableRecognitionFinished(
        self,
        InProject: Optional[TableMergeProject],
        InErrMsg: str,
        InbWasCancelled: bool,
    ) -> None:
        self._SetRunningControlsState(False)
        self._FileProgLabel.setText("当前文件进度：识别已停止" if InbWasCancelled else "当前文件进度：识别完成")
        if InProject is None:
            self._AppendUiLog(ELogLevel.Error, InErrMsg or "未能生成表格合并识别快照。")
            return
        self._LastSnapshotPath = InProject.SnapshotPath
        self._OpenReviewBtn.setEnabled(True)
        self._ShowTableReviewDialog(InProject)

    def _OpenSnapshotReviewDialog(self, InSnapshotPath: str) -> None:
        try:
            Project: TableMergeProject = TableMergeSnapshotService.LoadSnapshot(InSnapshotPath)
            self._LastSnapshotPath = InSnapshotPath
            self._OpenReviewBtn.setEnabled(True)
            self._AppendUiLog(ELogLevel.Info, f"已加载识别快照继续审批：{InSnapshotPath}")
            self._ShowTableReviewDialog(Project)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"加载 .tpfmerge 快照失败：{Err}")

    def _ShowTableReviewDialog(self, InProject: TableMergeProject) -> None:
        """非模态打开或切换审批窗口：若已有审批窗口打开，切换前询问是否保存前一个审批。"""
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
        self._AppendUiLog(ELogLevel.Info, f"审批窗口已切换至：{InNewSnapshotPath}")

    def _OnReviewDialogClosed(self) -> None:
        self._ActiveReviewDialog = None

    def _OnReviewDialogLogExported(self, InExportedLogPath: str) -> None:
        self._LastExportedLogPath = InExportedLogPath
        self._OpenLastLogBtn.setEnabled(bool(InExportedLogPath and os.path.isfile(InExportedLogPath)))
        if InExportedLogPath:
            self._AppendUiLog(ELogLevel.Info, f"表格合并日志已导出：{InExportedLogPath}")

    def _OnWorkerProgressUpdated(self, InSnapshot: TaskProgressSnapshot) -> None:
        ShortLabel: str = InSnapshot.CurrentItemLabel
        if len(ShortLabel) > 24:
            ShortLabel = ShortLabel[:21] + "..."
        self._FileProgLabel.setText(f"当前文件进度：{ShortLabel}")
        self._FileProgressBar.setValue(InSnapshot.CurrentItemPercent)
        self._OverallProgLabel.setText(
            f"整体执行进度：{InSnapshot.CurrentTaskIndex} / {InSnapshot.TotalTaskCount}"
        )
        self._OverallProgressBar.setValue(InSnapshot.OverallPercent)

    def _OnWorkerLogEmitted(self, InEntry: LogRecordEntry) -> None:
        self._AppendUiLog(InEntry.Level, InEntry.Message, InEntry.TimestampText)

    def _OnWorkerItemStatusUpdated(
        self,
        InTaskId: int,
        InStatusText: str,
        InMessage: str,
        InTargetPath: str,
    ) -> None:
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
        """
        Description:
            响应后台批量任务结束信号，刷新“打开日志”按钮指向与可用态、恢复界面控件，
            并弹出一次性执行汇总窗口告知总执行数、成功数（含重命名数）与失败数。
        Arguments:
            InExportedLogPath - Supplies: str，自动导出的 .xlsx 日志完整路径。
            InbWasCancelled - Supplies: bool，本次任务是否因用户点击“立刻停止”中断。
            InOptSummary - Optionally supplies: Optional[Dict[str, int]]，各类状态计数汇总字典。
        Return: None
        Environment:
            必须在主界面线程调用（由 TaskWorkerThread.BatchFinished 跨线程信号触发）。
        """
        self._LastExportedLogPath = InExportedLogPath
        self._OpenLastLogBtn.setEnabled(bool(InExportedLogPath and os.path.isfile(InExportedLogPath)))
        self._SetRunningControlsState(False)
        if InbWasCancelled:
            self._FileProgLabel.setText("当前文件进度：已停止")
        else:
            self._FileProgLabel.setText("当前文件进度：已完成")

        if InOptSummary is not None:
            TotalCount: int = InOptSummary.get("Total", 0)
            PureSuccessCount: int = InOptSummary.get("Success", 0)
            RenamedSuccessCount: int = InOptSummary.get("SuccessRenamed", 0)
            AllSuccessCount: int = PureSuccessCount + RenamedSuccessCount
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
            self._AppendUiLog(ELogLevel.Error, "当前无有效可打开的最近运行日志文件。")
            return
        try:
            _OpenPathWithSystemDefault(self._LastExportedLogPath)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"打开日志文件失败：{Err}")

    def _OnOpenTemplateDirClicked(self) -> None:
        try:
            os.makedirs(self._Settings.TemplateDir, exist_ok=True)
            _OpenPathWithSystemDefault(self._Settings.TemplateDir)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"打开模板目录失败：{Err}")

    def _OnOpenLogsDirClicked(self) -> None:
        try:
            os.makedirs(self._Settings.LogsDir, exist_ok=True)
            _OpenPathWithSystemDefault(self._Settings.LogsDir)
        except Exception as Err:
            self._AppendUiLog(ELogLevel.Error, f"打开日志目录失败：{Err}")

    def _OnClearLogClicked(self) -> None:
        self._LogViewer.clear()

    def _AppendUiLog(self, InLevel: ELogLevel, InMessage: str, InOptTimestamp: str = "") -> None:
        TimeStr: str = InOptTimestamp if InOptTimestamp else datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        LineText: str = f"[{TimeStr}] [{InLevel.value}] {InMessage}"

        # 同步写入标准库轮转运行日志
        if InLevel == ELogLevel.Error:
            self._Logger.error(InMessage)
        elif InLevel == ELogLevel.Warn:
            self._Logger.warning(InMessage)
        else:
            self._Logger.info(InMessage)

        self._LogViewer.appendPlainText(LineText)

    def closeEvent(self, InEvent) -> None:
        """窗口关闭时确保后台线程安全停止，防止残留孤儿线程。"""
        for ActiveWorker in (self._Worker, self._RecognizeWorker):
            if ActiveWorker is not None and ActiveWorker.isRunning():
                ActiveWorker.RequestStop()
                ActiveWorker.wait(3000)
        InEvent.accept()
