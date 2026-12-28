# -*- coding: utf-8 -*-
"""批量任务统一调度门面引擎：基于 ITaskBatchExecutor 注册表派发各功能执行器（零 if/elif 嵌套）。"""

import threading
from typing import Dict, List, Optional

from src.Core.Constants import (
    EConflictPolicy,
    EFunctionType,
    ELogLevel,
    kCopyChunkSizeBytes,
    kFileRetryDelaySec,
    kFileRetryMaxCount,
)
from src.Core.Exceptions import TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Services.TaskExecutors.BatchCompressExecutor import BatchCompressExecutor
from src.Services.TaskExecutors.BatchCopyExecutor import BatchCopyExecutor
from src.Services.TaskExecutors.BatchDeleteExecutor import BatchDeleteExecutor
from src.Services.TaskExecutors.BatchExtractExecutor import BatchExtractExecutor
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    ItemUpdateCallbackType,
    LogCallbackType,
    ProgressCallbackType,
    TaskExecutionContext,
)
from src.Services.TaskExecutors.PdfMergeExecutor import PdfMergeExecutor


def _CreateDefaultExecutorRegistry() -> Dict[EFunctionType, ITaskBatchExecutor]:
    """构建内置批量功能执行器注册表；新增功能仅需在此注册新的 ITaskBatchExecutor 实现。"""
    Executors: List[ITaskBatchExecutor] = [
        BatchCopyExecutor(),
        BatchDeleteExecutor(),
        BatchExtractExecutor(),
        BatchCompressExecutor(),
        PdfMergeExecutor(),
    ]
    return {Exec.FunctionType: Exec for Exec in Executors}


class FileTaskEngine:
    """批量任务门面调度器：维护执行器注册表并构造共享上下文，对外接口保持向后兼容。"""

    def __init__(
        self,
        InOptProgressCallback: Optional[ProgressCallbackType] = None,
        InOptLogCallback: Optional[LogCallbackType] = None,
        InOptItemUpdateCallback: Optional[ItemUpdateCallbackType] = None,
        InOptCopyChunkSizeBytes: int = kCopyChunkSizeBytes,
        InOptRetryMaxCount: int = kFileRetryMaxCount,
        InOptRetryDelaySec: float = kFileRetryDelaySec,
        InOptShowLongPathPrefixInLog: bool = False,
        InOptExecutors: Optional[Dict[EFunctionType, ITaskBatchExecutor]] = None,
    ) -> None:
        self._ProgressCallback: Optional[ProgressCallbackType] = InOptProgressCallback
        self._LogCallback: Optional[LogCallbackType] = InOptLogCallback
        self._ItemUpdateCallback: Optional[ItemUpdateCallbackType] = InOptItemUpdateCallback
        self._CopyChunkSizeBytes: int = max(4096, InOptCopyChunkSizeBytes)
        self._RetryMaxCount: int = max(0, InOptRetryMaxCount)
        self._RetryDelaySec: float = max(0.01, InOptRetryDelaySec)
        self._bShowLongPathPrefixInLog: bool = InOptShowLongPathPrefixInLog
        self._ExecutorRegistry: Dict[EFunctionType, ITaskBatchExecutor] = (
            dict(InOptExecutors) if InOptExecutors is not None else _CreateDefaultExecutorRegistry()
        )

    def RegisterExecutor(self, InExecutor: ITaskBatchExecutor) -> None:
        """动态注册或替换指定功能类型的批量执行器（满足开闭原则）。"""
        self._ExecutorRegistry[InExecutor.FunctionType] = InExecutor

    def ExecuteBatch(
        self,
        InTasks: List[TaskItem],
        InFunctionType: EFunctionType,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InOptPauseEvent: Optional[threading.Event] = None,
    ) -> List[ExecutionLogRow]:
        """
        Description:
            批量任务统一调度入口：依据 InFunctionType 从注册表查找对应 ITaskBatchExecutor 并构造
            TaskExecutionContext 执行整批任务。无对应执行器时抛出 TaskExecutionError。
        Arguments:
            InTasks - Mutates: List[TaskItem]，待执行任务列表，执行中会原地更新各条目状态与明细。
            InFunctionType - Supplies: EFunctionType，本次批量任务的功能类型。
            InConflictPolicy - Supplies: EConflictPolicy，目标已存在时的冲突策略。
            InbDryRun - Supplies: bool，为 True 时仅做只读校验与模拟统计，不修改任何物理文件。
            InCancelEvent - Supplies: threading.Event，置位后尽快安全中断并清理临时文件。
            InOptPauseEvent - Optionally supplies: Optional[threading.Event]，置位时暂停等待恢复或取消。
        Return:
            List[ExecutionLogRow]，与输入任务对应的执行结果明细列表（用于导出 Excel 日志）。
        Environment:
            应在后台工作线程调用；单次调用创建独立 TaskExecutionContext，支持并发安全隔离。
        """
        Executor: Optional[ITaskBatchExecutor] = self._ExecutorRegistry.get(InFunctionType)
        if Executor is None:
            raise TaskExecutionError(f"未注册对应的批量任务执行器：{InFunctionType.value}")

        Context: TaskExecutionContext = TaskExecutionContext(
            InOptProgressCallback=self._ProgressCallback,
            InOptLogCallback=self._LogCallback,
            InOptItemUpdateCallback=self._ItemUpdateCallback,
            InOptCopyChunkSizeBytes=self._CopyChunkSizeBytes,
            InOptRetryMaxCount=self._RetryMaxCount,
            InOptRetryDelaySec=self._RetryDelaySec,
            InOptShowLongPathPrefixInLog=self._bShowLongPathPrefixInLog,
            InOptCancelEvent=InCancelEvent,
            InOptPauseEvent=InOptPauseEvent,
        )

        ModeTag: str = "[仅预览 DryRun] " if InbDryRun else ""
        if Executor.bSupportsConflictPolicy:
            Context.EmitLog(
                ELogLevel.Info,
                f"{ModeTag}开始执行【{InFunctionType.value}】，共 {len(InTasks)} 项任务，冲突策略：{InConflictPolicy.value}",
            )
        else:
            Context.EmitLog(
                ELogLevel.Info,
                f"{ModeTag}开始执行【{InFunctionType.value}】，共 {len(InTasks)} 项任务",
            )

        return Executor.ExecuteBatch(
            InTasks=InTasks,
            InConflictPolicy=InConflictPolicy,
            InbDryRun=InbDryRun,
            InContext=Context,
        )
