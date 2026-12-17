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
