# -*- coding: utf-8 -*-
"""表格合并功能的分层缩进可折叠规则配置面板组件。"""

from typing import Optional

from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtGui import QWheelEvent
from PyQt5.QtWidgets import (
    QCheckBox,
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

from src.Core.Constants import EConflictPolicy
from src.Core.TableMergeModels import TableMergeConfig


kSubOptionIndentPx: int = 24  # 子级隶属勾选项的左侧视觉缩进像素
kOptionsScrollMaxHeightPx: int = 175  # 参数配置滚动区域最大高度，避免小窗口挤压任务列表


class _NoWheelSpinBox(QSpinBox):
    """禁用鼠标滚轮误改数值的 SpinBox，并将滚轮事件透传给外层滚动区域。"""

    def __init__(self, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self.setFocusPolicy(Qt.StrongFocus)

    def wheelEvent(self, InEvent: QWheelEvent) -> None:
        InEvent.ignore()


class TableMergeOptionsPanel(QFrame):
    """封装“表格合并”的全部表头识别、表尾识别、来源列与样式保留配置控件，采用层级缩进排版。"""

    ConfigChanged = pyqtSignal()

    def __init__(self, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self.setObjectName("TopToolbarCard")
        self._bExpanded: bool = True
        self._bSuppressChangeSignal: bool = False
        self._BuildUi()
        self._ConnectEvents()

    def _BuildUi(self) -> None:
        RootLayout: QVBoxLayout = QVBoxLayout(self)
        RootLayout.setContentsMargins(10, 6, 10, 6)
        RootLayout.setSpacing(6)

        # 顶栏：折叠按钮 + 简要说明
        HeaderRow: QHBoxLayout = QHBoxLayout()
        HeaderRow.setSpacing(8)
        self._ToggleBtn: QPushButton = QPushButton("▼ 表格合并识别规则配置", self)
        self._ToggleBtn.setObjectName("CompactToolButton")
        self._ToggleBtn.clicked.connect(self._OnToggleExpanded)
        HeaderRow.addWidget(self._ToggleBtn)

        self._RuleHintLabel: QLabel = QLabel(
            "拖入 1 个 .xlsx 传参 | 拖入多个表格快捷合并 | 拖入 .tpfmerge 继续审批",
            self,
        )
        self._RuleHintLabel.setObjectName("HintLabel")
        HeaderRow.addWidget(self._RuleHintLabel, stretch=1)
        RootLayout.addLayout(HeaderRow)

        # 可折叠内容滚动容器（支持上下滚动且不挤压下方任务表）
        self._ScrollArea: QScrollArea = QScrollArea(self)
        self._ScrollArea.setFrameShape(QFrame.NoFrame)
        self._ScrollArea.setWidgetResizable(True)
        self._ScrollArea.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self._ScrollArea.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        self._ScrollArea.setMaximumHeight(kOptionsScrollMaxHeightPx)
        self._ScrollArea.setStyleSheet("QScrollArea { background-color: transparent; }")

        self._ContentWidget: QWidget = QWidget(self._ScrollArea)
        self._ContentWidget.setStyleSheet("background-color: transparent;")
        ContentLayout: QVBoxLayout = QVBoxLayout(self._ContentWidget)
        ContentLayout.setContentsMargins(4, 2, 4, 2)
        ContentLayout.setSpacing(4)

        # ---- 区块 1：表头识别 ----
        HdrMainRow: QHBoxLayout = QHBoxLayout()
        HdrMainRow.setSpacing(6)
        self._DetectHeaderCheck: QCheckBox = QCheckBox("识别表头", self._ContentWidget)
        self._DetectHeaderCheck.setChecked(True)
        self._DetectHeaderCheck.setFixedWidth(110)
        self._HeaderScanRowsSpin: QSpinBox = _NoWheelSpinBox(self._ContentWidget)
        self._HeaderScanRowsSpin.setRange(1, 100)
        self._HeaderScanRowsSpin.setValue(8)
        self._HeaderScanRowsSpin.setFixedWidth(56)
        HdrMainRow.addWidget(self._DetectHeaderCheck)
        HdrMainRow.addWidget(QLabel("识别前", self._ContentWidget))
        HdrMainRow.addWidget(self._HeaderScanRowsSpin)
        HdrMainRow.addWidget(QLabel("行（综合已勾选项取最大行号）", self._ContentWidget))
        HdrMainRow.addStretch(1)
        ContentLayout.addLayout(HdrMainRow)

        HdrSubRow1: QHBoxLayout = QHBoxLayout()
        HdrSubRow1.setContentsMargins(kSubOptionIndentPx, 0, 0, 0)
        HdrSubRow1.setSpacing(8)
        self._HeaderMergedCheck: QCheckBox = QCheckBox("将合并单元格均作为表头", self._ContentWidget)
        self._HeaderMergedCheck.setChecked(True)
        self._HeaderMergedCheck.setFixedWidth(175)
        self._HeaderMaxColsCheck: QCheckBox = QCheckBox("首个最大列数所在行", self._ContentWidget)
        self._HeaderMaxColsCheck.setChecked(True)
        self._HeaderMaxColsCheck.setFixedWidth(155)
        self._HeaderDensityCheck: QCheckBox = QCheckBox("密度判断：允许内部空", self._ContentWidget)
        self._HeaderDensityCheck.setChecked(False)
        self._HeaderInnerBlanksSpin: QSpinBox = _NoWheelSpinBox(self._ContentWidget)
        self._HeaderInnerBlanksSpin.setRange(0, 50)
        self._HeaderInnerBlanksSpin.setValue(0)
        self._HeaderInnerBlanksSpin.setFixedWidth(52)
        HdrSubRow1.addWidget(self._HeaderMergedCheck)
        HdrSubRow1.addWidget(self._HeaderMaxColsCheck)
        HdrSubRow1.addWidget(self._HeaderDensityCheck)
        HdrSubRow1.addWidget(self._HeaderInnerBlanksSpin)
        HdrSubRow1.addWidget(QLabel("格", self._ContentWidget))
        HdrSubRow1.addStretch(1)
        ContentLayout.addLayout(HdrSubRow1)

        HdrSubRow2: QHBoxLayout = QHBoxLayout()
        HdrSubRow2.setContentsMargins(kSubOptionIndentPx, 0, 0, 0)
        HdrSubRow2.setSpacing(8)
        self._HeaderRegexCheck: QCheckBox = QCheckBox("正则匹配文本：", self._ContentWidget)
        self._HeaderRegexCheck.setFixedWidth(115)
        self._HeaderRegexEdit: QLineEdit = QLineEdit(self._ContentWidget)
        self._HeaderRegexEdit.setPlaceholderText("留空不启用")
        self._HeaderRegexEdit.setFixedWidth(180)
        self._HeaderRegexAllCheck: QCheckBox = QCheckBox("匹配所有出现对象", self._ContentWidget)
        HdrSubRow2.addWidget(self._HeaderRegexCheck)
        HdrSubRow2.addWidget(self._HeaderRegexEdit)
        HdrSubRow2.addWidget(self._HeaderRegexAllCheck)
        HdrSubRow2.addStretch(1)
        ContentLayout.addLayout(HdrSubRow2)

        # ---- 区块 2：表尾杂项识别 ----
        FtrMainRow: QHBoxLayout = QHBoxLayout()
        FtrMainRow.setSpacing(6)
        self._DetectFooterCheck: QCheckBox = QCheckBox("识别表尾杂项", self._ContentWidget)
        self._DetectFooterCheck.setChecked(True)
        self._DetectFooterCheck.setFixedWidth(110)
        self._FooterScanRowsSpin: QSpinBox = _NoWheelSpinBox(self._ContentWidget)
        self._FooterScanRowsSpin.setRange(1, 100)
        self._FooterScanRowsSpin.setValue(5)
        self._FooterScanRowsSpin.setFixedWidth(56)
        FtrMainRow.addWidget(self._DetectFooterCheck)
        FtrMainRow.addWidget(QLabel("识别后", self._ContentWidget))
        FtrMainRow.addWidget(self._FooterScanRowsSpin)
        FtrMainRow.addWidget(QLabel("行（综合已勾选项取最小行号并剔除其及以下）", self._ContentWidget))
        FtrMainRow.addStretch(1)
        ContentLayout.addLayout(FtrMainRow)

        FtrSubRow1: QHBoxLayout = QHBoxLayout()
        FtrSubRow1.setContentsMargins(kSubOptionIndentPx, 0, 0, 0)
        FtrSubRow1.setSpacing(8)
        self._FooterMergedCheck: QCheckBox = QCheckBox("将合并单元格均作为杂项", self._ContentWidget)
        self._FooterMergedCheck.setChecked(True)
        self._FooterMergedCheck.setFixedWidth(175)
        self._FooterMinColsCheck: QCheckBox = QCheckBox("最大列数不满", self._ContentWidget)
        self._FooterMinColsCheck.setChecked(True)
        self._FooterMinColsSpin: QSpinBox = _NoWheelSpinBox(self._ContentWidget)
        self._FooterMinColsSpin.setRange(0, 200)
        self._FooterMinColsSpin.setValue(8)
        self._FooterMinColsSpin.setFixedWidth(56)
        FtrSubRow1.addWidget(self._FooterMergedCheck)
        FtrSubRow1.addWidget(self._FooterMinColsCheck)
        FtrSubRow1.addWidget(self._FooterMinColsSpin)
        FtrSubRow1.addWidget(QLabel("列（填 0 不启用）", self._ContentWidget))
        FtrSubRow1.addStretch(1)
        ContentLayout.addLayout(FtrSubRow1)

        FtrSubRow2: QHBoxLayout = QHBoxLayout()
        FtrSubRow2.setContentsMargins(kSubOptionIndentPx, 0, 0, 0)
        FtrSubRow2.setSpacing(8)
        self._FooterRegexCheck: QCheckBox = QCheckBox("正则匹配文本：", self._ContentWidget)
        self._FooterRegexCheck.setFixedWidth(115)
        self._FooterRegexEdit: QLineEdit = QLineEdit(self._ContentWidget)
        self._FooterRegexEdit.setPlaceholderText("留空不启用")
        self._FooterRegexEdit.setFixedWidth(180)
        self._FooterRegexAllCheck: QCheckBox = QCheckBox("匹配所有出现对象", self._ContentWidget)
        FtrSubRow2.addWidget(self._FooterRegexCheck)
        FtrSubRow2.addWidget(self._FooterRegexEdit)
        FtrSubRow2.addWidget(self._FooterRegexAllCheck)
        FtrSubRow2.addStretch(1)
        ContentLayout.addLayout(FtrSubRow2)

        # ---- 区块 3：合并范围、样式与来源列选项 ----
        OutRow1: QHBoxLayout = QHBoxLayout()
        OutRow1.setSpacing(14)
        self._MergeAllSheetsCheck: QCheckBox = QCheckBox("合并对应表格所有表", self._ContentWidget)
        self._MergeAllSheetsCheck.setChecked(True)
        self._PreserveStyleCheck: QCheckBox = QCheckBox("保留单元格格式", self._ContentWidget)
        self._PreserveStyleCheck.setChecked(True)
        OutRow1.addWidget(self._MergeAllSheetsCheck)
        OutRow1.addWidget(self._PreserveStyleCheck)
        OutRow1.addStretch(1)
        ContentLayout.addLayout(OutRow1)

        OutRow2: QHBoxLayout = QHBoxLayout()
        OutRow2.setSpacing(8)
        self._AttachSourceCheck: QCheckBox = QCheckBox("附加来源列", self._ContentWidget)
        self._AttachSourceCheck.setChecked(False)
        self._AttachSourceCheck.setFixedWidth(96)
        self._SourceFileCheck: QCheckBox = QCheckBox("来源文件", self._ContentWidget)
        self._SourceFileCheck.setChecked(True)
        self._SourceSheetCheck: QCheckBox = QCheckBox("来源工作表", self._ContentWidget)
        self._SourceSheetCheck.setChecked(True)
        self._SourceRowCheck: QCheckBox = QCheckBox("来源行号", self._ContentWidget)
        self._SourceRowCheck.setChecked(True)
        self._FirstRowLinkCheck: QCheckBox = QCheckBox("首行加源文件超链接", self._ContentWidget)
        self._FirstRowLinkCheck.setChecked(False)
        OutRow2.addWidget(self._AttachSourceCheck)
        OutRow2.addWidget(self._SourceFileCheck)
        OutRow2.addWidget(self._SourceSheetCheck)
        OutRow2.addWidget(self._SourceRowCheck)
        OutRow2.addWidget(self._FirstRowLinkCheck)
        OutRow2.addStretch(1)
        ContentLayout.addLayout(OutRow2)

        self._ScrollArea.setWidget(self._ContentWidget)
        RootLayout.addWidget(self._ScrollArea)
        self._SyncEnabledStates()

    def _ConnectEvents(self) -> None:
        for Trigger in (
            self._DetectHeaderCheck,
            self._HeaderMaxColsCheck,
            self._HeaderDensityCheck,
            self._HeaderRegexCheck,
            self._DetectFooterCheck,
            self._FooterMinColsCheck,
            self._FooterRegexCheck,
            self._AttachSourceCheck,
        ):
            Trigger.stateChanged.connect(self._SyncEnabledStates)

        # 约束：开启“识别表头”时，3 个表头规则子勾选项不可全部取消
        for Chk in (self._HeaderMergedCheck, self._HeaderMaxColsCheck, self._HeaderRegexCheck):
            Chk.clicked.connect(lambda _Checked=False, InChk=Chk: self._EnsureAtLeastOneHeaderRule(InChk))

        # 监听全部配置控件变动，用于防抖持久化至 setting.json
        for Chk in (
            self._DetectHeaderCheck,
            self._HeaderMergedCheck,
            self._HeaderMaxColsCheck,
            self._HeaderDensityCheck,
            self._HeaderRegexCheck,
            self._HeaderRegexAllCheck,
            self._DetectFooterCheck,
            self._FooterMergedCheck,
            self._FooterMinColsCheck,
            self._FooterRegexCheck,
            self._FooterRegexAllCheck,
            self._MergeAllSheetsCheck,
            self._PreserveStyleCheck,
            self._AttachSourceCheck,
            self._SourceFileCheck,
            self._SourceSheetCheck,
            self._SourceRowCheck,
            self._FirstRowLinkCheck,
        ):
            Chk.stateChanged.connect(self._EmitConfigChanged)

        for Spin in (
            self._HeaderScanRowsSpin,
            self._HeaderInnerBlanksSpin,
            self._FooterScanRowsSpin,
            self._FooterMinColsSpin,
        ):
            Spin.valueChanged.connect(self._EmitConfigChanged)

        self._HeaderRegexEdit.textChanged.connect(self._EmitConfigChanged)
        self._FooterRegexEdit.textChanged.connect(self._EmitConfigChanged)

    def _EmitConfigChanged(self, *_Args) -> None:
        if not self._bSuppressChangeSignal:
            self.ConfigChanged.emit()

    def _OnToggleExpanded(self) -> None:
        self._bExpanded = not self._bExpanded
        self._ScrollArea.setVisible(self._bExpanded)
        self._ToggleBtn.setText(
            "▼ 表格合并识别规则配置" if self._bExpanded else "▶ 表格合并识别规则配置（已折叠）"
        )

    def _EnsureAtLeastOneHeaderRule(self, InClickedCheck: QCheckBox) -> None:
        if not self._DetectHeaderCheck.isChecked():
            return
        if not (
            self._HeaderMergedCheck.isChecked()
            or self._HeaderMaxColsCheck.isChecked()
            or self._HeaderRegexCheck.isChecked()
        ):
            InClickedCheck.setChecked(True)
            self._RuleHintLabel.setText("提示：开启“识别表头”时至少需保留一项表头识别规则。")

    def _SyncEnabledStates(self) -> None:
        """按父子隶属关系同步各子勾选项与输入框的启用态（如正则未勾选则禁用匹配所有）。"""
        bHdr: bool = self._DetectHeaderCheck.isChecked()
        for Widget in (
            self._HeaderScanRowsSpin,
            self._HeaderMergedCheck,
            self._HeaderMaxColsCheck,
            self._HeaderRegexCheck,
        ):
            Widget.setEnabled(bHdr)

        bDensityEnabled: bool = bHdr and self._HeaderMaxColsCheck.isChecked()
        self._HeaderDensityCheck.setEnabled(bDensityEnabled)
        self._HeaderInnerBlanksSpin.setEnabled(bDensityEnabled and self._HeaderDensityCheck.isChecked())

        bHdrRegexActive: bool = bHdr and self._HeaderRegexCheck.isChecked()
        self._HeaderRegexEdit.setEnabled(bHdrRegexActive)
        self._HeaderRegexAllCheck.setEnabled(bHdrRegexActive)
        if not bHdrRegexActive:
            self._HeaderRegexAllCheck.setChecked(False)

        bFtr: bool = self._DetectFooterCheck.isChecked()
        for Widget in (
            self._FooterScanRowsSpin,
            self._FooterMergedCheck,
            self._FooterMinColsCheck,
            self._FooterRegexCheck,
        ):
            Widget.setEnabled(bFtr)

        self._FooterMinColsSpin.setEnabled(bFtr and self._FooterMinColsCheck.isChecked())

        bFtrRegexActive: bool = bFtr and self._FooterRegexCheck.isChecked()
        self._FooterRegexEdit.setEnabled(bFtrRegexActive)
        self._FooterRegexAllCheck.setEnabled(bFtrRegexActive)
        if not bFtrRegexActive:
            self._FooterRegexAllCheck.setChecked(False)

        bSrc: bool = self._AttachSourceCheck.isChecked()
        for Widget in (
            self._SourceFileCheck,
            self._SourceSheetCheck,
            self._SourceRowCheck,
            self._FirstRowLinkCheck,
        ):
            Widget.setEnabled(bSrc)

    def ApplyConfig(self, InConfig: TableMergeConfig) -> None:
        """
        Description:
            将外部加载或重置的 TableMergeConfig 回填至界面各控件并同步启用态，回填期间静默阻塞
            ConfigChanged 信号以避免触发无意义的二次写盘。
        Arguments:
            InConfig - Supplies: TableMergeConfig，待应用至面板的表格合并识别规则配置对象。
        Return: None
        Environment:
            必须在主界面线程调用。
        """
        self._bSuppressChangeSignal = True
        try:
            self._DetectHeaderCheck.setChecked(InConfig.bDetectHeader)
            self._HeaderScanRowsSpin.setValue(InConfig.HeaderScanRows)
            self._HeaderMergedCheck.setChecked(InConfig.bHeaderMergedCells)
            self._HeaderMaxColsCheck.setChecked(InConfig.bHeaderFirstMaxCols)
            self._HeaderDensityCheck.setChecked(InConfig.bHeaderDensityCheck)
            self._HeaderInnerBlanksSpin.setValue(InConfig.HeaderMaxInnerBlanks)
            self._HeaderRegexCheck.setChecked(InConfig.bHeaderRegexEnabled)
            self._HeaderRegexEdit.setText(InConfig.HeaderRegexPattern)
            self._HeaderRegexAllCheck.setChecked(InConfig.bHeaderRegexMatchAll)

            self._DetectFooterCheck.setChecked(InConfig.bDetectFooter)
            self._FooterScanRowsSpin.setValue(InConfig.FooterScanRows)
            self._FooterMergedCheck.setChecked(InConfig.bFooterMergedCells)
            self._FooterMinColsCheck.setChecked(InConfig.bFooterMinColsEnabled)
            self._FooterMinColsSpin.setValue(InConfig.FooterMinColsThreshold)
            self._FooterRegexCheck.setChecked(InConfig.bFooterRegexEnabled)
            self._FooterRegexEdit.setText(InConfig.FooterRegexPattern)
            self._FooterRegexAllCheck.setChecked(InConfig.bFooterRegexMatchAll)

            self._MergeAllSheetsCheck.setChecked(InConfig.bMergeAllSheets)
            self._PreserveStyleCheck.setChecked(InConfig.bPreserveCellStyle)
            self._AttachSourceCheck.setChecked(InConfig.bAttachSourceCols)
            self._SourceFileCheck.setChecked(InConfig.bAttachSourceFile)
            self._SourceSheetCheck.setChecked(InConfig.bAttachSourceSheet)
            self._SourceRowCheck.setChecked(InConfig.bAttachSourceRow)
            self._FirstRowLinkCheck.setChecked(InConfig.bAddFirstRowHyperlink)
            self._SyncEnabledStates()
        finally:
            self._bSuppressChangeSignal = False

    def BuildConfig(self, InConflictPolicy: EConflictPolicy) -> TableMergeConfig:
        """收集面板全部选项并构建 TableMergeConfig 对象。"""
        return TableMergeConfig(
            bDetectHeader=self._DetectHeaderCheck.isChecked(),
            HeaderScanRows=self._HeaderScanRowsSpin.value(),
            bHeaderMergedCells=self._HeaderMergedCheck.isChecked(),
            bHeaderFirstMaxCols=self._HeaderMaxColsCheck.isChecked(),
            bHeaderDensityCheck=self._HeaderDensityCheck.isChecked(),
            HeaderMaxInnerBlanks=self._HeaderInnerBlanksSpin.value(),
            bHeaderRegexEnabled=self._HeaderRegexCheck.isChecked(),
            HeaderRegexPattern=self._HeaderRegexEdit.text().strip(),
            bHeaderRegexMatchAll=self._HeaderRegexAllCheck.isChecked(),
            bDetectFooter=self._DetectFooterCheck.isChecked(),
            FooterScanRows=self._FooterScanRowsSpin.value(),
            bFooterMergedCells=self._FooterMergedCheck.isChecked(),
            bFooterMinColsEnabled=self._FooterMinColsCheck.isChecked(),
            FooterMinColsThreshold=self._FooterMinColsSpin.value(),
            bFooterRegexEnabled=self._FooterRegexCheck.isChecked(),
            FooterRegexPattern=self._FooterRegexEdit.text().strip(),
            bFooterRegexMatchAll=self._FooterRegexAllCheck.isChecked(),
            bMergeAllSheets=self._MergeAllSheetsCheck.isChecked(),
            bPreserveCellStyle=self._PreserveStyleCheck.isChecked(),
            ConflictPolicy=InConflictPolicy.value,
            bAttachSourceCols=self._AttachSourceCheck.isChecked(),
            bAttachSourceFile=self._SourceFileCheck.isChecked(),
            bAttachSourceSheet=self._SourceSheetCheck.isChecked(),
            bAttachSourceRow=self._SourceRowCheck.isChecked(),
            bAddFirstRowHyperlink=self._FirstRowLinkCheck.isChecked(),
        )
