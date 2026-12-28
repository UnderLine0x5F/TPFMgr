# -*- coding: utf-8 -*-
"""批量任务执行器抽象接口（ITaskBatchExecutor）与共享执行上下文（TaskExecutionContext）。"""

from abc import ABC, abstractmethod
from datetime import datetime
import os
import shutil
import threading
import time
from typing import Callable, List, Optional, Tuple
import uuid

from src.Core.Constants import (
    EConflictPolicy,
    EFunctionType,
    ELogLevel,
    ETaskStatus,
    kCopyChunkSizeBytes,
    kFileRetryDelaySec,
    kFileRetryMaxCount,
)
from src.Core.Exceptions import TaskCancelledError, TaskExecutionError
from src.Core.Models import ExecutionLogRow, LogRecordEntry, TaskItem, TaskProgressSnapshot
from src.Core.PathResolver import FormatPathForLog, ToWinLongPath


ProgressCallbackType = Callable[[TaskProgressSnapshot], None]
LogCallbackType = Callable[[LogRecordEntry], None]
ItemUpdateCallbackType = Callable[[int, ETaskStatus, str, str], None]


def NowTimestampText() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def IsPathInsideDirectory(InBaseDir: str, InCandidatePath: str) -> bool:
    """防止 Zip Slip 路径穿越：确保目标路径严格落在指定根目录内。"""
    AbsBase: str = os.path.abspath(InBaseDir)
    AbsCandidate: str = os.path.abspath(InCandidatePath)
    try:
        Common: str = os.path.commonpath([AbsBase, AbsCandidate])
        return Common == AbsBase
    except ValueError:
        return False


def IsSubPathOf(InParentDir: str, InChildPath: str) -> bool:
    """判断 InChildPath 是否位于 InParentDir 自身或其子目录下，用于防止文件夹自复制死循环。"""
    AbsParent: str = os.path.abspath(InParentDir)
    AbsChild: str = os.path.abspath(InChildPath)
    try:
        return os.path.commonpath([AbsParent, AbsChild]) == AbsParent
    except ValueError:
        return False


class TaskExecutionContext:
    """封装所有批量执行器共享的进度/日志回调、暂停/取消检查、重试与原子流式写盘能力。"""

    def __init__(
        self,
        InOptProgressCallback: Optional[ProgressCallbackType] = None,
        InOptLogCallback: Optional[LogCallbackType] = None,
        InOptItemUpdateCallback: Optional[ItemUpdateCallbackType] = None,
        InOptCopyChunkSizeBytes: int = kCopyChunkSizeBytes,
        InOptRetryMaxCount: int = kFileRetryMaxCount,
        InOptRetryDelaySec: float = kFileRetryDelaySec,
        InOptShowLongPathPrefixInLog: bool = False,
        InOptCancelEvent: Optional[threading.Event] = None,
        InOptPauseEvent: Optional[threading.Event] = None,
    ) -> None:
        self._ProgressCallback: Optional[ProgressCallbackType] = InOptProgressCallback
        self._LogCallback: Optional[LogCallbackType] = InOptLogCallback
        self._ItemUpdateCallback: Optional[ItemUpdateCallbackType] = InOptItemUpdateCallback
        self.CopyChunkSizeBytes: int = max(4096, InOptCopyChunkSizeBytes)
        self.RetryMaxCount: int = max(0, InOptRetryMaxCount)
        self.RetryDelaySec: float = max(0.01, InOptRetryDelaySec)
        self.bShowLongPathPrefixInLog: bool = InOptShowLongPathPrefixInLog
        self.CancelEvent: threading.Event = InOptCancelEvent or threading.Event()
        self.PauseEvent: Optional[threading.Event] = InOptPauseEvent

    def FormatLogPath(self, InPath: str) -> str:
        return FormatPathForLog(InPath, self.bShowLongPathPrefixInLog)

    def EmitLog(self, InLevel: ELogLevel, InMessage: str) -> None:
        if self._LogCallback is not None:
            self._LogCallback(LogRecordEntry(TimestampText=NowTimestampText(), Level=InLevel, Message=InMessage))

    def EmitProgress(
        self,
        InCurrentIndex: int,
        InTotalCount: int,
        InCurrentPercent: int,
        InOverallPercent: int,
        InLabel: str,
    ) -> None:
        if self._ProgressCallback is not None:
            self._ProgressCallback(
                TaskProgressSnapshot(
                    CurrentTaskIndex=InCurrentIndex,
                    TotalTaskCount=InTotalCount,
                    CurrentItemPercent=max(0, min(100, InCurrentPercent)),
                    OverallPercent=max(0, min(100, InOverallPercent)),
                    CurrentItemLabel=InLabel,
                )
            )

    def EmitItemUpdate(self, InTaskId: int, InStatus: ETaskStatus, InMessage: str, InTargetPath: str) -> None:
        if self._ItemUpdateCallback is not None:
            self._ItemUpdateCallback(InTaskId, InStatus, InMessage, InTargetPath)

    def CheckCancelled(self) -> None:
        """检查取消信号；若处于暂停状态则循环等待恢复，期间随时响应立刻停止。"""
        while self.PauseEvent is not None and self.PauseEvent.is_set():
            if self.CancelEvent.is_set():
                raise TaskCancelledError("用户主动停止任务")
            time.sleep(0.05)
        if self.CancelEvent.is_set():
            raise TaskCancelledError("用户主动停止任务")

    def RunWithRetry(self, InAction: Callable[[], None], InContextDesc: str) -> None:
        """对短暂文件锁或 I/O 抖动执行有次数上限的重试，不可恢复错误立即抛出。"""
        for Attempt in range(self.RetryMaxCount + 1):
            self.CheckCancelled()
            try:
                InAction()
                return
            except PermissionError as Err:
                if Attempt < self.RetryMaxCount:
                    self.EmitLog(
                        ELogLevel.Warn,
                        f"[重试 {Attempt + 1}/{self.RetryMaxCount}] {InContextDesc} 遇到权限/占用冲突：{Err}",
                    )
                    time.sleep(self.RetryDelaySec)
                    continue
                raise TaskExecutionError(f"{InContextDesc} 失败（文件被占用或无权限）：{Err}") from Err
            except OSError as Err:
                if Attempt < self.RetryMaxCount and getattr(Err, "winerror", None) in (32, 33):
                    self.EmitLog(
                        ELogLevel.Warn,
                        f"[重试 {Attempt + 1}/{self.RetryMaxCount}] {InContextDesc} 文件被占用：{Err}",
                    )
                    time.sleep(self.RetryDelaySec)
                    continue
                raise TaskExecutionError(f"{InContextDesc} 失败：{Err}") from Err

    def CopySingleFileStreamed(
        self,
        InSourceFile: str,
        InTargetFile: str,
        InBytesCallback: Callable[[int], None],
    ) -> None:
        """按分块流式复制单个文件并通过同目录临时文件原子替换落盘，异常或取消时自动清理半成品。"""
        TargetDir: str = os.path.dirname(os.path.abspath(InTargetFile))
        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
        TempPath: str = os.path.join(TargetDir, f".__tpfmgr_tmp_{uuid.uuid4().hex}")
        LongSrc: str = ToWinLongPath(InSourceFile)
        LongTemp: str = ToWinLongPath(TempPath)
        LongDst: str = ToWinLongPath(InTargetFile)

        try:
            with open(LongSrc, "rb") as SrcHandle, open(LongTemp, "wb") as DstHandle:
                while True:
                    self.CheckCancelled()
                    Chunk: bytes = SrcHandle.read(self.CopyChunkSizeBytes)
                    if not Chunk:
                        break
                    DstHandle.write(Chunk)
                    InBytesCallback(len(Chunk))

            try:
                shutil.copystat(LongSrc, LongTemp)
            except OSError:
                pass

            self.RunWithRetry(
                InAction=lambda: os.replace(LongTemp, LongDst),
                InContextDesc=f"写入目标文件 {self.FormatLogPath(InTargetFile)}",
            )
        except Exception:
            if os.path.exists(LongTemp):
                try:
                    os.remove(LongTemp)
                except OSError:
                    pass
            raise

    def RunSequentialTasks(
        self,
        InTasks: List[TaskItem],
        InFunctionType: EFunctionType,
        InSingleItemRunner: Callable[[TaskItem, Callable[[int, str], None]], Tuple[ETaskStatus, str, str]],
    ) -> List[ExecutionLogRow]:
        """
        Description:
            逐条执行类任务（批量复制、批量删除、批量解压）的公共骨架：统一处理暂停/停止检查、
            Invalid 跳过、平滑双进度条、非阻塞异常捕获与 ExecutionLogRow 采集。
        Arguments:
            InTasks - Mutates: List[TaskItem]，待执行任务列表。
            InFunctionType - Supplies: EFunctionType，当前功能类型。
            InSingleItemRunner - Supplies: Callable，单条任务处理器，返回 (状态, 明细, 实际路径)。
        Return:
            List[ExecutionLogRow]，全部任务的执行明细行。
        Environment:
            应在后台工作线程调用。
        """
        TotalCount: int = len(InTasks)
        ResultRows: List[ExecutionLogRow] = []

        for Index, Item in enumerate(InTasks, start=1):
            StartPerf: float = time.perf_counter()
            PlannedTargetPath: str = Item.ResolvedTargetPath

            try:
                self.CheckCancelled()
            except TaskCancelledError:
                pass
            if self.CancelEvent.is_set():
                Item.Status = ETaskStatus.Cancelled
                Item.Message = "任务开始前已停止"
                self.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, PlannedTargetPath)
                ResultRows.append(
                    ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=InFunctionType.value,
                        SourcePath=self.FormatLogPath(Item.ResolvedSourcePath),
                        TargetPath=self.FormatLogPath(PlannedTargetPath),
                        ActualPath="",
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                )
                continue

            BaseOverallPercent: int = int(((Index - 1) / max(1, TotalCount)) * 100)
            ItemLabel: str = os.path.basename(Item.ResolvedSourcePath) or f"任务 #{Item.TaskId}"
            self.EmitProgress(Index, TotalCount, 0, BaseOverallPercent, ItemLabel)

            if Item.Status == ETaskStatus.Invalid:
                self.EmitLog(
                    ELogLevel.Error,
                    f"任务 #{Item.TaskId} (第 {Item.ExcelRowNumber} 行) 参数错误，已跳过：{Item.Message}",
                )
                ResultRows.append(
                    ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=InFunctionType.value,
                        SourcePath=self.FormatLogPath(Item.ResolvedSourcePath),
                        TargetPath=self.FormatLogPath(PlannedTargetPath),
                        ActualPath="",
                        Status=ETaskStatus.Failed.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=time.perf_counter() - StartPerf,
                    )
                )
                self.EmitProgress(Index, TotalCount, 100, int((Index / max(1, TotalCount)) * 100), ItemLabel)
                continue

            Item.Status = ETaskStatus.Running
            Item.Message = "执行中..."
            self.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, PlannedTargetPath)

            def OnSubProgress(InSubPercent: int, InSubLabel: str = ItemLabel) -> None:
                SubFraction: float = max(0.0, min(1.0, InSubPercent / 100.0))
                SmoothOverall: int = int((((Index - 1) + SubFraction) / max(1, TotalCount)) * 100)
                self.EmitProgress(Index, TotalCount, InSubPercent, SmoothOverall, InSubLabel)

            ActualSavedPath: str = ""
            try:
                FinalStatus, DetailMsg, FinalTarget = InSingleItemRunner(Item, OnSubProgress)
                Item.Status = FinalStatus
                Item.Message = DetailMsg
                if FinalStatus in (ETaskStatus.Success, ETaskStatus.SuccessRenamed, ETaskStatus.DryRun):
                    ActualSavedPath = FinalTarget
                LogLevel: ELogLevel = ELogLevel.Warn if FinalStatus == ETaskStatus.Skipped else ELogLevel.Info
                self.EmitLog(LogLevel, f"任务 #{Item.TaskId} [{FinalStatus.value}] {DetailMsg}")
            except TaskCancelledError as CancelErr:
                Item.Status = ETaskStatus.Cancelled
                Item.Message = str(CancelErr)
                self.EmitLog(ELogLevel.Warn, f"任务 #{Item.TaskId} 已中断：{Item.Message}")
            except Exception as Err:
                Item.Status = ETaskStatus.Failed
                Item.Message = str(Err)
                self.EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")

            ElapsedSec: float = time.perf_counter() - StartPerf
            DisplayTarget: str = ActualSavedPath if ActualSavedPath else PlannedTargetPath
            self.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, DisplayTarget)
            ResultRows.append(
                ExecutionLogRow(
                    TimestampText=NowTimestampText(),
                    TaskId=Item.TaskId,
                    SourceExcelPath=Item.SourceExcelPath,
                    ExcelRowNumber=Item.ExcelRowNumber,
                    FunctionType=InFunctionType.value,
                    SourcePath=self.FormatLogPath(Item.ResolvedSourcePath),
                    TargetPath=self.FormatLogPath(PlannedTargetPath),
                    ActualPath=self.FormatLogPath(ActualSavedPath),
                    Status=Item.Status.value,
                    DetailMessage=Item.Message,
                    ElapsedSeconds=ElapsedSec,
                )
            )

            FinishedOverall: int = int((Index / max(1, TotalCount)) * 100)
            self.EmitProgress(
                Index,
                TotalCount,
                100 if Item.Status != ETaskStatus.Cancelled else 0,
                FinishedOverall,
                ItemLabel,
            )

        if self.CancelEvent.is_set():
            self.EmitLog(ELogLevel.Warn, "批量任务已按用户请求停止。")
        else:
            self.EmitLog(ELogLevel.Info, f"批量任务全部处理完毕，共处理 {len(ResultRows)} 项。")
        return ResultRows


class ITaskBatchExecutor(ABC):
    """批量任务策略执行器统一抽象接口，新增批量功能仅需实现此接口并注册至引擎路由表。"""

    @property
    @abstractmethod
    def FunctionType(self) -> EFunctionType:
        """返回该执行器负责的功能类型枚举。"""

    @property
    def bSupportsConflictPolicy(self) -> bool:
        """指示该功能是否适用“已有文件（覆盖/重命名/跳过）”冲突策略。"""
        return False

    @abstractmethod
    def ExecuteBatch(
        self,
        InTasks: List[TaskItem],
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
    ) -> List[ExecutionLogRow]:
        """执行整批任务并返回用于导出 Excel 报告的明细行列表。"""
