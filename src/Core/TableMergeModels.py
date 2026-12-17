# -*- coding: utf-8 -*-
"""表格合并功能的核心数据模型、配置对象与审批状态撤销/重做栈。"""

from dataclasses import asdict, dataclass, field
from typing import Any, Dict, List, Optional, Tuple

from src.Core.Constants import EConflictPolicy, ETableReviewStatus


kMaxUndoHistoryDepth: int = 100  # 审批窗口撤销/重做栈最大保留步数


@dataclass
class TableMergeConfig:
    """表格合并识别与合并阶段的全部用户配置项。"""

    # 表头识别配置
    bDetectHeader: bool = True
    HeaderScanRows: int = 8
    bHeaderMergedCells: bool = True
    bHeaderFirstMaxCols: bool = True
    bHeaderDensityCheck: bool = False
    HeaderMaxInnerBlanks: int = 0
    bHeaderRegexEnabled: bool = False
    HeaderRegexPattern: str = ""
    bHeaderRegexMatchAll: bool = False

    # 表尾杂项识别配置
    bDetectFooter: bool = True
    FooterScanRows: int = 5
    bFooterMergedCells: bool = True
    bFooterMinColsEnabled: bool = True
    FooterMinColsThreshold: int = 8
    bFooterRegexEnabled: bool = False
    FooterRegexPattern: str = ""
    bFooterRegexMatchAll: bool = False

    # 合并行为与输出选项
    bMergeAllSheets: bool = True
    bPreserveCellStyle: bool = True
    ConflictPolicy: str = EConflictPolicy.Rename.value

    # 来源列与首行超链接选项
    bAttachSourceCols: bool = False
    bAttachSourceFile: bool = True
    bAttachSourceSheet: bool = True
    bAttachSourceRow: bool = True
    bAddFirstRowHyperlink: bool = False

    def ToDict(self) -> Dict[str, Any]:
        return asdict(self)

    @classmethod
    def FromDict(cls, InData: Dict[str, Any]) -> "TableMergeConfig":
        Default = cls()
        Kwargs: Dict[str, Any] = {}
        for FieldName in asdict(Default).keys():
            if FieldName in InData:
                Kwargs[FieldName] = InData[FieldName]
        return cls(**Kwargs)


@dataclass
class CellStyleInfo:
    """可序列化复用的单元格完整外观与数字格式描述（覆盖字体、填充、四边边框与对齐）。"""

    NumberFormat: str = "General"
    FontName: str = ""
    FontSize: Optional[float] = None
    bFontBold: bool = False
    bFontItalic: bool = False
    FontUnderline: str = ""
    bFontStrike: bool = False
    FontColorHex: str = ""
    FillType: str = ""
    FillColorHex: str = ""
    HAlign: str = ""
    VAlign: str = ""
    bWrapText: bool = False
    bShrinkToFit: bool = False
    TextRotation: int = 0
    Indent: int = 0
    BorderLeftStyle: str = ""
    BorderLeftColor: str = ""
    BorderRightStyle: str = ""
    BorderRightColor: str = ""
    BorderTopStyle: str = ""
    BorderTopColor: str = ""
    BorderBottomStyle: str = ""
    BorderBottomColor: str = ""


@dataclass
class CellSnapshot:
    """快照中单个单元格的数值与格式封装。"""

    Value: Any = None
    Style: CellStyleInfo = field(default_factory=CellStyleInfo)


@dataclass
class TableSheetSnapshot:
    """单张参与合并的工作表完整内存快照与审批状态记录。"""

    RecordId: str
    OriginalOrder: int
    MergeOrder: int
    SourceExcelRow: int
    SourceFilePath: str
    SourceSheetName: str
    SnapshotSheetName: str
    TargetOutputPath: str
    Status: ETableReviewStatus = ETableReviewStatus.Pending
    HeaderRow: int = 1
    FooterRow: int = 2
    MaxRow: int = 1
    MaxCol: int = 1
    bIsCsv: bool = False
    SourceSheetTotalCount: int = 1
    RuleHitsSummary: str = ""
    WarningReasons: List[str] = field(default_factory=list)
    ExtraNotes: List[str] = field(default_factory=list)
    Rows: List[List[CellSnapshot]] = field(default_factory=list)
    bHasUncachedFormula: bool = False

    @property
    def bHasWarning(self) -> bool:
        return len(self.WarningReasons) > 0

    def GetPreviewRows(self, InCenterRow: int, InOptRadius: int = 2) -> List[Tuple[int, bool, List[str]]]:
        """
        Description:
            按 1-based 中心行号切片返回上下 InOptRadius 行（默认共 5 行）用于审批窗口预览。
            当行号超出 MaxRow（如 FooterRow = MaxRow + 1 表示无剔除）时返回空单元格列表占位。
        Arguments:
            InCenterRow - Supplies: int，中心定位行号（1-based，允许为 MaxRow + 1）。
            InOptRadius - Optionally supplies: int，上下扩展行数（默认 2，共 5 行）。
        Return:
            List[Tuple[int, bool, List[str]]]，每项为 (行号, 是否为中心指示行, 文本单元格列表)。
        Environment: None
        """
        Preview: List[Tuple[int, bool, List[str]]] = []
        StartRow: int = InCenterRow - InOptRadius
        EndRow: int = InCenterRow + InOptRadius
        for RowIdx in range(StartRow, EndRow + 1):
            bIsCenter: bool = RowIdx == InCenterRow
            if 1 <= RowIdx <= len(self.Rows):
                Texts: List[str] = [
                    "" if Cell.Value is None else str(Cell.Value) for Cell in self.Rows[RowIdx - 1]
                ]
            else:
                Texts = []
            Preview.append((RowIdx, bIsCenter, Texts))
        return Preview


@dataclass
class TableMergeProject:
    """一次“表格合并”识别会话的完整内存项目（含快照路径、配置、各表数据与撤销/重做栈）。"""

    SnapshotPath: str
    Config: TableMergeConfig
    Sheets: List[TableSheetSnapshot] = field(default_factory=list)
    UndoStack: List[List[Dict[str, Any]]] = field(default_factory=list)
    RedoStack: List[List[Dict[str, Any]]] = field(default_factory=list)

    def CaptureMetaState(self) -> List[Dict[str, Any]]:
        """捕获所有工作表的轻量审批元数据状态，用于压入撤销/重做栈。"""
        return [
            {
                "RecordId": Sheet.RecordId,
                "MergeOrder": Sheet.MergeOrder,
                "Status": Sheet.Status.value,
                "HeaderRow": Sheet.HeaderRow,
                "FooterRow": Sheet.FooterRow,
            }
            for Sheet in self.Sheets
        ]

    def ApplyMetaState(self, InState: List[Dict[str, Any]]) -> None:
        """将撤销/重做栈中保存的元数据快照回放至当前内存工作表列表。"""
        StateById: Dict[str, Dict[str, Any]] = {Entry["RecordId"]: Entry for Entry in InState}
        for Sheet in self.Sheets:
            Entry = StateById.get(Sheet.RecordId)
            if Entry is None:
                continue
            Sheet.MergeOrder = int(Entry["MergeOrder"])
            Sheet.Status = ETableReviewStatus(Entry["Status"])
            Sheet.HeaderRow = int(Entry["HeaderRow"])
            Sheet.FooterRow = int(Entry["FooterRow"])

    def PushUndoSnapshot(self) -> None:
        """在执行任意可撤销审批编辑前调用，保存当前元数据快照并清空重做栈。"""
        self.UndoStack.append(self.CaptureMetaState())
        if len(self.UndoStack) > kMaxUndoHistoryDepth:
            self.UndoStack = self.UndoStack[-kMaxUndoHistoryDepth:]
        self.RedoStack.clear()

    def Undo(self) -> bool:
        """执行撤销（Ctrl+Z），成功返回 True，栈空返回 False。"""
        if not self.UndoStack:
            return False
        self.RedoStack.append(self.CaptureMetaState())
        PrevState = self.UndoStack.pop()
        self.ApplyMetaState(PrevState)
        return True

    def Redo(self) -> bool:
        """执行重做（Ctrl+Y），成功返回 True，栈空返回 False。"""
        if not self.RedoStack:
            return False
        self.UndoStack.append(self.CaptureMetaState())
        NextState = self.RedoStack.pop()
        self.ApplyMetaState(NextState)
        return True
