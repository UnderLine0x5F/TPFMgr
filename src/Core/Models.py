# -*- coding: utf-8 -*-
"""TPFMgr 核心数据结构定义。"""

from dataclasses import dataclass, field
from typing import Optional, Tuple

from src.Core.Constants import EFunctionType, ELogLevel, ETaskStatus


@dataclass(frozen=True)
class MenuNode:
    """支持多级扩展的功能菜单节点。"""

    Title: str
    FunctionType: Optional[EFunctionType] = None
    Children: Tuple["MenuNode", ...] = field(default_factory=tuple)


@dataclass
class TaskItem:
    """待执行队列中的单条任务记录。"""

    TaskId: int
    FunctionType: EFunctionType
    SourceExcelPath: str
    ExcelRowNumber: int
    RawFields: Tuple[str, ...]
    ResolvedSourcePath: str = ""
    ResolvedTargetPath: str = ""
    Status: ETaskStatus = ETaskStatus.Pending
    Message: str = ""


@dataclass(frozen=True)
class TaskProgressSnapshot:
    """用于向 UI 汇报双进度条状态的快照对象。"""

    CurrentTaskIndex: int
    TotalTaskCount: int
    CurrentItemPercent: int
    OverallPercent: int
    CurrentItemLabel: str


@dataclass(frozen=True)
class LogRecordEntry:
    """界面明细日志与日志分发的单条记录。"""

    TimestampText: str
    Level: ELogLevel
    Message: str


@dataclass(frozen=True)
class ExecutionLogRow:
    """用于最终导出为 xlsx 运行报告的单条执行结果。"""

    TimestampText: str
    TaskId: int
    SourceExcelPath: str
    ExcelRowNumber: int
    FunctionType: str
    SourcePath: str
    TargetPath: str
    ActualPath: str
    Status: str
    DetailMessage: str
    ElapsedSeconds: float
    ExtraNote: str = ""


kDefaultExcelHeaderFillHex: str = "#AABEFF"
kDefaultExcelTextColorHex: str = "#000000"
kDefaultExcelFontName: str = "微软雅黑"
kDefaultExcelFontSize: int = 9
kDefaultExcelRowHeightPt: float = 13.0
kDefaultExcelFreezeToRow: int = 2
kDefaultExcelAutoFilterRow: int = 1


def NormalizeRgbHex6(InColorText: str, InFallbackHex: str) -> str:
    """将 '#AABEFF' 或 'FFAABEFF' 规范化为 6 位大写 RGB Hex（不含 #）。"""
    Clean: str = str(InColorText or "").strip().lstrip("#").upper()
    if len(Clean) == 8:
        Clean = Clean[2:]
    if len(Clean) == 6 and all(Ch in "0123456789ABCDEF" for Ch in Clean):
        return Clean
    return InFallbackHex.lstrip("#").upper()


@dataclass(frozen=True)
class ExcelStyleConfig:
    """模板与运行明细日志共用的 Excel 外观与交互样式配置。"""

    FreezeToRow: int = kDefaultExcelFreezeToRow
    bAddBorders: bool = True
    HeaderFillHex: str = kDefaultExcelHeaderFillHex
    bHeaderBold: bool = True
    FontName: str = kDefaultExcelFontName
    FontSize: int = kDefaultExcelFontSize
    RowHeightPt: float = kDefaultExcelRowHeightPt
    TextColorHex: str = kDefaultExcelTextColorHex
    bAutoFilterEnabled: bool = True
    AutoFilterRow: int = kDefaultExcelAutoFilterRow

    @property
    def FreezePaneCell(self) -> str:
        return f"A{self.FreezeToRow + 1}" if self.FreezeToRow > 0 else ""
