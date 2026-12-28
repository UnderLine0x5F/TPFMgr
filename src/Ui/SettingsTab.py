# -*- coding: utf-8 -*-
"""参数设置标签页组件：负责配置文件路径切换、外部目录设置与运行参数持久化。"""

from datetime import datetime
import os
from typing import Optional

from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtWidgets import (
    QCheckBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from src.Core.Constants import ELogLevel
from src.Services.SettingsService import (
    AppSettings,
    SettingsService,
    kMaxAutoSaveReviewMin,
    kMaxCopyChunkSizeKB,
    kMaxDirSizeRefreshMs,
    kMaxDirStructRefreshMs,
    kMaxExcelAutoFilterRow,
    kMaxExcelFontSize,
    kMaxExcelFreezeToRow,
    kMaxExcelRowHeightPt,
    kMaxFileRetryDelaySec,
    kMaxFileRetryMaxCount,
    kMaxLogFileBackupCount,
    kMaxLogFileMaxMB,
    kMaxUiMaxLogLines,
    kMinAutoSaveReviewMin,
    kMinCopyChunkSizeKB,
    kMinDirSizeRefreshMs,
    kMinDirStructRefreshMs,
    kMinExcelAutoFilterRow,
    kMinExcelFontSize,
    kMinExcelFreezeToRow,
    kMinExcelRowHeightPt,
    kMinFileRetryDelaySec,
    kMinFileRetryMaxCount,
    kMinLogFileBackupCount,
    kMinLogFileMaxMB,
    kMinUiMaxLogLines,
)
from src.Services.SystemShellService import OpenPathWithSystemDefault
from src.Ui.NoWheelWidgets import NoWheelDoubleSpinBox, NoWheelSpinBox


class SettingsTab(QScrollArea):
    """独立的“参数设置”标签页，封装配置读写交互并通过信号通知主窗口热更新其他模块。"""

    SettingsApplied = pyqtSignal(object, str)  # (AppSettings, NoticeText)
    LogRequested = pyqtSignal(object, str)  # (ELogLevel, MessageText)

    def __init__(self, InSettings: AppSettings, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self._Settings: AppSettings = InSettings
        self.setFrameShape(QFrame.NoFrame)
        self.setWidgetResizable(True)
        self.setStyleSheet("QScrollArea { background-color: transparent; }")
        self._BuildUi()
        self.SyncFromSettings(InSettings)

    def _BuildUi(self) -> None:
        TabWidget: QWidget = QWidget(self)
        OuterLayout: QVBoxLayout = QVBoxLayout(TabWidget)
        OuterLayout.setContentsMargins(14, 12, 14, 12)
        OuterLayout.setSpacing(12)

        # 卡片 1：配置文件与目录路径设置
        DirCard: QFrame = QFrame(TabWidget)
        DirCard.setObjectName("SettingsCard")
        DirCardLayout: QVBoxLayout = QVBoxLayout(DirCard)
        DirCardLayout.setContentsMargins(14, 12, 14, 12)
        DirCardLayout.setSpacing(8)

        DirTitle: QLabel = QLabel("配置文件与目录设置（修改配置文件路径时，若目标已有配置则优先加载）", DirCard)
        DirTitle.setObjectName("SectionLabel")
        DirCardLayout.addWidget(DirTitle)

        CfgPathRow: QHBoxLayout = QHBoxLayout()
        CfgPathLbl: QLabel = QLabel("配置文件路径：", DirCard)
        CfgPathLbl.setFixedWidth(160)
        self._SettingsPathEdit: QLineEdit = QLineEdit(DirCard)
        self._SettingsPathEdit.setPlaceholderText("自定义 setting.json 完整路径（留空恢复默认）")
        BrowseCfgBtn: QPushButton = QPushButton("选择文件...", DirCard)
        BrowseCfgBtn.clicked.connect(self._OnBrowseSettingsFileClicked)
        ApplyCfgPathBtn: QPushButton = QPushButton("应用路径", DirCard)
        ApplyCfgPathBtn.clicked.connect(self._OnApplySettingsFilePathClicked)
        ResetCfgPathBtn: QPushButton = QPushButton("默认路径", DirCard)
        ResetCfgPathBtn.clicked.connect(self._OnResetSettingsFilePathClicked)
        CfgPathRow.addWidget(CfgPathLbl)
        CfgPathRow.addWidget(self._SettingsPathEdit, stretch=1)
        CfgPathRow.addWidget(BrowseCfgBtn)
        CfgPathRow.addWidget(ApplyCfgPathBtn)
        CfgPathRow.addWidget(ResetCfgPathBtn)
        DirCardLayout.addLayout(CfgPathRow)

        TemplateRow: QHBoxLayout = QHBoxLayout()
        TemplateLbl: QLabel = QLabel("模板目录：", DirCard)
        TemplateLbl.setFixedWidth(160)
        self._TemplateDirEdit: QLineEdit = QLineEdit(DirCard)
        self._TemplateDirEdit.setPlaceholderText("请选择或输入模板保存目录")
        BrowseTemplateBtn: QPushButton = QPushButton("浏览...", DirCard)
        BrowseTemplateBtn.clicked.connect(self._OnBrowseTemplateDirClicked)
        OpenTplBtn: QPushButton = QPushButton("打开目录", DirCard)
        OpenTplBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.TemplateDir, "模板目录"))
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
        OpenLogBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.LogsDir, "日志目录"))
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
        OpenReviewBtn.clicked.connect(lambda: self._OpenDirSafely(self._Settings.MergeReviewDir, "识别结果目录"))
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
        ParamCardLayout.setContentsMargins(14, 12, 14, 12)
        ParamCardLayout.setSpacing(8)

        ParamTitle: QLabel = QLabel("运行参数设置（点击保存后立即生效并持久化至配置文件）", ParamCard)
        ParamTitle.setObjectName("SectionLabel")
        ParamCardLayout.addWidget(ParamTitle)

        FormLayout: QFormLayout = QFormLayout()
        FormLayout.setSpacing(8)
        FormLayout.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self._ChunkSizeSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._ChunkSizeSpin.setRange(kMinCopyChunkSizeKB, kMaxCopyChunkSizeKB)
        self._ChunkSizeSpin.setSingleStep(128)
        self._ChunkSizeSpin.setSuffix(" KB")
        self._ChunkSizeSpin.setFixedWidth(180)
        FormLayout.addRow("单次任务分块缓冲区大小：", self._ChunkSizeSpin)

        self._RetryMaxSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._RetryMaxSpin.setRange(kMinFileRetryMaxCount, kMaxFileRetryMaxCount)
        self._RetryMaxSpin.setSuffix(" 次")
        self._RetryMaxSpin.setFixedWidth(180)
        FormLayout.addRow("占用冲突最大重试次数：", self._RetryMaxSpin)

        self._RetryDelaySpin: QDoubleSpinBox = NoWheelDoubleSpinBox(ParamCard)
        self._RetryDelaySpin.setRange(kMinFileRetryDelaySec, kMaxFileRetryDelaySec)
        self._RetryDelaySpin.setSingleStep(0.05)
        self._RetryDelaySpin.setDecimals(2)
        self._RetryDelaySpin.setSuffix(" 秒")
        self._RetryDelaySpin.setFixedWidth(180)
        FormLayout.addRow("冲突重试等待时间：", self._RetryDelaySpin)

        self._LogMaxMbSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._LogMaxMbSpin.setRange(kMinLogFileMaxMB, kMaxLogFileMaxMB)
        self._LogMaxMbSpin.setSuffix(" MB")
        self._LogMaxMbSpin.setFixedWidth(180)
        FormLayout.addRow("单日志文件上限：", self._LogMaxMbSpin)

        self._LogBackupSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._LogBackupSpin.setRange(kMinLogFileBackupCount, kMaxLogFileBackupCount)
        self._LogBackupSpin.setSuffix(" 份")
        self._LogBackupSpin.setFixedWidth(180)
        FormLayout.addRow("日志保留份数：", self._LogBackupSpin)

        self._UiMaxLogLinesSpin: QSpinBox = NoWheelSpinBox(ParamCard)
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
        self._AutoSaveReviewSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._AutoSaveReviewSpin.setRange(kMinAutoSaveReviewMin, kMaxAutoSaveReviewMin)
        self._AutoSaveReviewSpin.setSuffix(" 分钟")
        self._AutoSaveReviewSpin.setFixedWidth(96)
        AutoSaveRow.addWidget(self._AutoSaveReviewCheck)
        AutoSaveRow.addWidget(self._AutoSaveReviewSpin)
        AutoSaveRow.addStretch(1)
        FormLayout.addRow("表格合并快照自动保存：", AutoSaveRow)

        self._DirStructRefreshSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._DirStructRefreshSpin.setRange(kMinDirStructRefreshMs, kMaxDirStructRefreshMs)
        self._DirStructRefreshSpin.setSingleStep(500)
        self._DirStructRefreshSpin.setSuffix(" ms")
        self._DirStructRefreshSpin.setFixedWidth(180)
        FormLayout.addRow("文件结构重新遍历间隔：", self._DirStructRefreshSpin)

        self._DirSizeRefreshSpin: QSpinBox = NoWheelSpinBox(ParamCard)
        self._DirSizeRefreshSpin.setRange(kMinDirSizeRefreshMs, kMaxDirSizeRefreshMs)
        self._DirSizeRefreshSpin.setSingleStep(1000)
        self._DirSizeRefreshSpin.setSuffix(" ms")
        self._DirSizeRefreshSpin.setFixedWidth(180)
        FormLayout.addRow("文件大小重新统计间隔：", self._DirSizeRefreshSpin)

        ParamCardLayout.addLayout(FormLayout)
        OuterLayout.addWidget(ParamCard)

        # 卡片 3：模板与日志 Excel 样式设置
        ExcelCard: QFrame = QFrame(TabWidget)
        ExcelCard.setObjectName("SettingsCard")
        ExcelCardLayout: QVBoxLayout = QVBoxLayout(ExcelCard)
        ExcelCardLayout.setContentsMargins(14, 12, 14, 12)
        ExcelCardLayout.setSpacing(8)

        ExcelTitle: QLabel = QLabel("模板与日志 Excel 样式设置（同时作用于生成的模板与导出的运行日志）", ExcelCard)
        ExcelTitle.setObjectName("SectionLabel")
        ExcelCardLayout.addWidget(ExcelTitle)

        ExcelForm: QFormLayout = QFormLayout()
        ExcelForm.setSpacing(8)
        ExcelForm.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)

        self._ExcelFreezeRowSpin: QSpinBox = NoWheelSpinBox(ExcelCard)
        self._ExcelFreezeRowSpin.setRange(kMinExcelFreezeToRow, kMaxExcelFreezeToRow)
        self._ExcelFreezeRowSpin.setSuffix(" 行（0 表示不冻结）")
        self._ExcelFreezeRowSpin.setFixedWidth(180)
        ExcelForm.addRow("冻结至第几行：", self._ExcelFreezeRowSpin)

        FilterRowLayout: QHBoxLayout = QHBoxLayout()
        self._ExcelAutoFilterCheck: QCheckBox = QCheckBox("在第", ExcelCard)
        self._ExcelAutoFilterRowSpin: QSpinBox = NoWheelSpinBox(ExcelCard)
        self._ExcelAutoFilterRowSpin.setRange(kMinExcelAutoFilterRow, kMaxExcelAutoFilterRow)
        self._ExcelAutoFilterRowSpin.setFixedWidth(72)
        FilterRowLayout.addWidget(self._ExcelAutoFilterCheck)
        FilterRowLayout.addWidget(self._ExcelAutoFilterRowSpin)
        FilterRowLayout.addWidget(QLabel("行打开筛选", ExcelCard))
        FilterRowLayout.addStretch(1)
        ExcelForm.addRow("自动筛选：", FilterRowLayout)

        StyleFlagsRow: QHBoxLayout = QHBoxLayout()
        self._ExcelBordersCheck: QCheckBox = QCheckBox("添加所有框线", ExcelCard)
        self._ExcelHeaderBoldCheck: QCheckBox = QCheckBox("表头加粗", ExcelCard)
        StyleFlagsRow.addWidget(self._ExcelBordersCheck)
        StyleFlagsRow.addWidget(self._ExcelHeaderBoldCheck)
        StyleFlagsRow.addStretch(1)
        ExcelForm.addRow("框线与加粗：", StyleFlagsRow)

        self._ExcelHeaderFillEdit: QLineEdit = QLineEdit(ExcelCard)
        self._ExcelHeaderFillEdit.setPlaceholderText("#AABEFF")
        self._ExcelHeaderFillEdit.setFixedWidth(180)
        ExcelForm.addRow("表头单元格颜色：", self._ExcelHeaderFillEdit)

        self._ExcelTextColorEdit: QLineEdit = QLineEdit(ExcelCard)
        self._ExcelTextColorEdit.setPlaceholderText("#000000")
        self._ExcelTextColorEdit.setFixedWidth(180)
        ExcelForm.addRow("文本颜色：", self._ExcelTextColorEdit)

        self._ExcelFontNameEdit: QLineEdit = QLineEdit(ExcelCard)
        self._ExcelFontNameEdit.setPlaceholderText("微软雅黑")
        self._ExcelFontNameEdit.setFixedWidth(180)
        ExcelForm.addRow("字体：", self._ExcelFontNameEdit)

        self._ExcelFontSizeSpin: QSpinBox = NoWheelSpinBox(ExcelCard)
        self._ExcelFontSizeSpin.setRange(kMinExcelFontSize, kMaxExcelFontSize)
        self._ExcelFontSizeSpin.setSuffix(" 号")
        self._ExcelFontSizeSpin.setFixedWidth(180)
        ExcelForm.addRow("字号：", self._ExcelFontSizeSpin)

        self._ExcelRowHeightSpin: QDoubleSpinBox = NoWheelDoubleSpinBox(ExcelCard)
        self._ExcelRowHeightSpin.setRange(kMinExcelRowHeightPt, kMaxExcelRowHeightPt)
        self._ExcelRowHeightSpin.setSingleStep(1.0)
        self._ExcelRowHeightSpin.setDecimals(1)
        self._ExcelRowHeightSpin.setSuffix(" 磅")
        self._ExcelRowHeightSpin.setFixedWidth(180)
        ExcelForm.addRow("行高：", self._ExcelRowHeightSpin)

        ExcelCardLayout.addLayout(ExcelForm)
        OuterLayout.addWidget(ExcelCard)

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
        self._SaveSettingsBtn.clicked.connect(lambda: self._SaveCurrentSettings("全部参数已保存并立即生效"))
        ActionRow.addWidget(self._SaveSettingsBtn)

        OuterLayout.addLayout(ActionRow)
        OuterLayout.addStretch(1)
        self.setWidget(TabWidget)

    def SetEditable(self, InbEditable: bool) -> None:
        self._SaveSettingsBtn.setEnabled(InbEditable)
        self._ResetSettingsBtn.setEnabled(InbEditable)

    def SyncFromSettings(self, InSettings: AppSettings) -> None:
        """将外部最新 AppSettings 同步回设置表单控件。"""
        self._Settings = InSettings
        self._SettingsPathEdit.setText(SettingsService.GetSettingsFilePath())
        self._TemplateDirEdit.setText(InSettings.TemplateDir)
        self._LogsDirEdit.setText(InSettings.LogsDir)
        self._MergeReviewDirEdit.setText(InSettings.MergeReviewDir)
        self._ChunkSizeSpin.setValue(InSettings.CopyChunkSizeKB)
        self._RetryMaxSpin.setValue(InSettings.FileRetryMaxCount)
        self._RetryDelaySpin.setValue(InSettings.FileRetryDelaySec)
        self._LogMaxMbSpin.setValue(InSettings.LogFileMaxMB)
        self._LogBackupSpin.setValue(InSettings.LogFileBackupCount)
        self._UiMaxLogLinesSpin.setValue(InSettings.UiMaxLogLines)
        self._ShowLongPathPrefixCheck.setChecked(InSettings.bShowLongPathPrefixInLog)
        self._AutoSaveReviewCheck.setChecked(InSettings.bAutoSaveReviewSnapshot)
        self._AutoSaveReviewSpin.setValue(InSettings.AutoSaveReviewIntervalMin)
        self._DirStructRefreshSpin.setValue(InSettings.DirStructRefreshIntervalMs)
        self._DirSizeRefreshSpin.setValue(InSettings.DirSizeRefreshIntervalMs)
        self._ExcelFreezeRowSpin.setValue(InSettings.ExcelFreezeToRow)
        self._ExcelAutoFilterCheck.setChecked(InSettings.bExcelAutoFilterEnabled)
        self._ExcelAutoFilterRowSpin.setValue(InSettings.ExcelAutoFilterRow)
        self._ExcelBordersCheck.setChecked(InSettings.bExcelAddBorders)
        self._ExcelHeaderBoldCheck.setChecked(InSettings.bExcelHeaderBold)
        self._ExcelHeaderFillEdit.setText(InSettings.ExcelHeaderFillHex)
        self._ExcelTextColorEdit.setText(InSettings.ExcelTextColorHex)
        self._ExcelFontNameEdit.setText(InSettings.ExcelFontName)
        self._ExcelFontSizeSpin.setValue(InSettings.ExcelFontSize)
        self._ExcelRowHeightSpin.setValue(InSettings.ExcelRowHeightPt)

    def _OpenDirSafely(self, InDirPath: str, InLabel: str) -> None:
        try:
            os.makedirs(InDirPath, exist_ok=True)
            OpenPathWithSystemDefault(InDirPath)
        except Exception as Err:
            self.LogRequested.emit(ELogLevel.Error, f"打开{InLabel}失败：{Err}")

    def _OnBrowseSettingsFileClicked(self) -> None:
        CurrentPath: str = self._SettingsPathEdit.text().strip() or SettingsService.GetSettingsFilePath()
        SelectedPath, _ = QFileDialog.getSaveFileName(
            self,
            "选择或指定配置文件 (setting.json) 路径",
            CurrentPath,
            "JSON 配置文件 (*.json)",
            options=QFileDialog.DontConfirmOverwrite,
        )
        if SelectedPath:
            self._SettingsPathEdit.setText(os.path.normpath(SelectedPath))
            self._SwitchSettingsFilePath(SelectedPath)

    def _OnApplySettingsFilePathClicked(self) -> None:
        self._SwitchSettingsFilePath(self._SettingsPathEdit.text().strip())

    def _OnResetSettingsFilePathClicked(self) -> None:
        DefaultPath: str = SettingsService.GetDefaultSettingsFilePath()
        self._SettingsPathEdit.setText(DefaultPath)
        self._SwitchSettingsFilePath(DefaultPath)

    def _SwitchSettingsFilePath(self, InNewPath: str) -> None:
        try:
            NewSettings, WarningMsg, bLoadedExisting = SettingsService.SetCustomSettingsFilePath(
                InNewPath=InNewPath,
                InCurrentSettings=self._Settings,
            )
        except Exception as Err:
            ErrMsg: str = f"切换配置文件路径失败：{Err}"
            self._SettingsStatusLabel.setText(ErrMsg)
            self.LogRequested.emit(ELogLevel.Error, ErrMsg)
            return

        self.SyncFromSettings(NewSettings)
        ActivePath: str = SettingsService.GetSettingsFilePath()
        ActionDesc: str = (
            f"已切换配置文件路径并加载已有配置：{ActivePath}"
            if bLoadedExisting
            else f"已将当前配置迁移至新路径：{ActivePath}"
        )
        if WarningMsg:
            self.LogRequested.emit(ELogLevel.Warn, WarningMsg)
        self._SettingsStatusLabel.setText(f"{ActionDesc} ({datetime.now().strftime('%H:%M:%S')})")
        self.SettingsApplied.emit(NewSettings, ActionDesc)

    def _OnBrowseTemplateDirClicked(self) -> None:
        StartDir: str = self._TemplateDirEdit.text().strip() or self._Settings.TemplateDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择模板保存目录", StartDir)
        if SelectedDir:
            self._TemplateDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings("已更新模板目录并保存至配置文件")

    def _OnBrowseLogsDirClicked(self) -> None:
        StartDir: str = self._LogsDirEdit.text().strip() or self._Settings.LogsDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择日志保存目录", StartDir)
        if SelectedDir:
            self._LogsDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings("已更新日志目录并保存至配置文件")

    def _OnBrowseMergeReviewDirClicked(self) -> None:
        StartDir: str = self._MergeReviewDirEdit.text().strip() or self._Settings.MergeReviewDir
        SelectedDir: str = QFileDialog.getExistingDirectory(self, "选择识别结果保存目录", StartDir)
        if SelectedDir:
            self._MergeReviewDirEdit.setText(os.path.normpath(SelectedDir))
            self._SaveCurrentSettings("已更新识别结果目录并保存至配置文件")

    def _SaveCurrentSettings(self, InOptReason: str = "") -> None:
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
            DirStructRefreshIntervalMs=self._DirStructRefreshSpin.value(),
            DirSizeRefreshIntervalMs=self._DirSizeRefreshSpin.value(),
            ExcelFreezeToRow=self._ExcelFreezeRowSpin.value(),
            bExcelAddBorders=self._ExcelBordersCheck.isChecked(),
            ExcelHeaderFillHex=self._ExcelHeaderFillEdit.text().strip() or Defaults.ExcelHeaderFillHex,
            bExcelHeaderBold=self._ExcelHeaderBoldCheck.isChecked(),
            ExcelFontName=self._ExcelFontNameEdit.text().strip() or Defaults.ExcelFontName,
            ExcelFontSize=self._ExcelFontSizeSpin.value(),
            ExcelRowHeightPt=round(self._ExcelRowHeightSpin.value(), 1),
            ExcelTextColorHex=self._ExcelTextColorEdit.text().strip() or Defaults.ExcelTextColorHex,
            bExcelAutoFilterEnabled=self._ExcelAutoFilterCheck.isChecked(),
            ExcelAutoFilterRow=self._ExcelAutoFilterRowSpin.value(),
            TableMergeRuleConfig=dict(self._Settings.TableMergeRuleConfig),
        )

        try:
            os.makedirs(NewSettings.TemplateDir, exist_ok=True)
            os.makedirs(NewSettings.LogsDir, exist_ok=True)
            os.makedirs(NewSettings.MergeReviewDir, exist_ok=True)
            SavedPath: str = SettingsService.SaveSettings(NewSettings)
        except Exception as Err:
            ErrMsg: str = f"保存配置文件失败：{Err}"
            self._SettingsStatusLabel.setText(ErrMsg)
            self.LogRequested.emit(ELogLevel.Error, ErrMsg)
            return

        self.SyncFromSettings(NewSettings)
        Notice: str = InOptReason if InOptReason else f"设置已保存：{SavedPath}"
        self._SettingsStatusLabel.setText(f"{Notice} ({datetime.now().strftime('%H:%M:%S')})")
        self.SettingsApplied.emit(NewSettings, Notice)

    def _OnResetSettingsClicked(self) -> None:
        Defaults: AppSettings = SettingsService.CreateDefaultSettings()
        self.SyncFromSettings(Defaults)
        self._SaveCurrentSettings("已将目录与全部运行参数重置为默认值并写入配置文件")
