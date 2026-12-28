# -*- coding: utf-8 -*-
"""批量删除任务执行器（实现 ITaskBatchExecutor，内置根目录保护与自底向上安全删除）。"""

import os
from typing import Callable, List, Tuple

from src.Core.Constants import EConflictPolicy, EFunctionType, ETaskStatus
from src.Core.Exceptions import TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathResolver import IsDriveOrSystemRoot, ToWinLongPath
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    TaskExecutionContext,
)


class BatchDeleteExecutor(ITaskBatchExecutor):
    """负责文件、符号链接与多级文件夹的批量安全删除（支持 DryRun 预览与中途停止）。"""

    @property
    def FunctionType(self) -> EFunctionType:
        return EFunctionType.BatchDelete

    def ExecuteBatch(
        self,
        InTasks: List[TaskItem],
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
    ) -> List[ExecutionLogRow]:
        return InContext.RunSequentialTasks(
            InTasks=InTasks,
            InFunctionType=self.FunctionType,
            InSingleItemRunner=lambda InItem, InReporter: self._ExecuteSingleDelete(
                InItem, InbDryRun, InContext, InReporter
            ),
        )

    @staticmethod
    def _ExecuteSingleDelete(
        InItem: TaskItem,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        TargetPath: str = InItem.ResolvedSourcePath
        if IsDriveOrSystemRoot(TargetPath):
            raise TaskExecutionError(f"安全拦截：禁止删除根目录：{TargetPath}")

        LongTargetPath: str = ToWinLongPath(TargetPath)
        if not os.path.exists(LongTargetPath) and not os.path.islink(LongTargetPath):
            raise TaskExecutionError(f"删除目标不存在：{InContext.FormatLogPath(TargetPath)}")

        BaseName: str = os.path.basename(os.path.normpath(TargetPath))

        if os.path.isfile(LongTargetPath) or os.path.islink(LongTargetPath):
            if InbDryRun:
                InProgressReporter(100, BaseName)
                return ETaskStatus.DryRun, f"[预览] 将删除文件：{InContext.FormatLogPath(TargetPath)}", ""
            InContext.RunWithRetry(
                InAction=lambda: os.remove(LongTargetPath),
                InContextDesc=f"删除文件 {InContext.FormatLogPath(TargetPath)}",
            )
            InProgressReporter(100, BaseName)
            return ETaskStatus.Success, f"文件已删除：{InContext.FormatLogPath(TargetPath)}", ""

        FilesToDelete: List[str] = []
        DirsToDelete: List[str] = []
        for WalkRoot, _SubDirs, FileNames in os.walk(LongTargetPath, topdown=False):
            InContext.CheckCancelled()
            for FileName in FileNames:
                FilesToDelete.append(os.path.join(WalkRoot, FileName))
            DirsToDelete.append(WalkRoot)

        TotalEntries: int = len(FilesToDelete) + len(DirsToDelete)
        if InbDryRun:
            InProgressReporter(100, BaseName)
            return (
                ETaskStatus.DryRun,
                f"[预览] 将删除文件夹（含 {len(FilesToDelete)} 个文件，{len(DirsToDelete)} 个目录）：{InContext.FormatLogPath(TargetPath)}",
                "",
            )

        ProcessedCount: int = 0
        for FilePath in FilesToDelete:
            InContext.CheckCancelled()
            InContext.RunWithRetry(
                InAction=lambda InPath=ToWinLongPath(FilePath): os.remove(InPath),
                InContextDesc=f"删除文件 {InContext.FormatLogPath(FilePath)}",
            )
            ProcessedCount += 1
            InProgressReporter(int((ProcessedCount / max(1, TotalEntries)) * 100), os.path.basename(FilePath))

        for DirPath in DirsToDelete:
            InContext.CheckCancelled()
            InContext.RunWithRetry(
                InAction=lambda InPath=ToWinLongPath(DirPath): os.rmdir(InPath),
                InContextDesc=f"删除目录 {InContext.FormatLogPath(DirPath)}",
            )
            ProcessedCount += 1
            InProgressReporter(int((ProcessedCount / max(1, TotalEntries)) * 100), os.path.basename(DirPath))

        InProgressReporter(100, BaseName)
        return (
            ETaskStatus.Success,
            f"文件夹已删除（共移除 {len(FilesToDelete)} 个文件）：{InContext.FormatLogPath(TargetPath)}",
            "",
        )
