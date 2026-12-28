# -*- coding: utf-8 -*-
"""批量复制任务执行器（实现 ITaskBatchExecutor，接入统一冲突决策）。"""

import os
from typing import Callable, List, Tuple

from src.Core.ConflictResolver import ConflictDecision, ResolveOutputConflict
from src.Core.Constants import EConflictPolicy, EFunctionType, ETaskStatus
from src.Core.Exceptions import TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathResolver import ToWinLongPath
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    IsSubPathOf,
    TaskExecutionContext,
)


class BatchCopyExecutor(ITaskBatchExecutor):
    """负责文件与文件夹的流式原子批量复制，统一应用覆盖/重命名/跳过冲突策略。"""

    @property
    def FunctionType(self) -> EFunctionType:
        return EFunctionType.BatchCopy

    @property
    def bSupportsConflictPolicy(self) -> bool:
        return True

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
            InSingleItemRunner=lambda InItem, InReporter: self._ExecuteSingleCopy(
                InItem, InConflictPolicy, InbDryRun, InContext, InReporter
            ),
        )

    @staticmethod
    def _ExecuteSingleCopy(
        InItem: TaskItem,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        SourcePath: str = InItem.ResolvedSourcePath
        TargetPath: str = InItem.ResolvedTargetPath
        LongSourcePath: str = ToWinLongPath(SourcePath)

        if not os.path.exists(LongSourcePath):
            raise TaskExecutionError(f"源路径不存在：{InContext.FormatLogPath(SourcePath)}")

        bIsSourceDir: bool = os.path.isdir(LongSourcePath)
        SourceBaseName: str = os.path.basename(os.path.normpath(SourcePath))

        if os.path.abspath(SourcePath).lower() == os.path.abspath(TargetPath).lower():
            if InConflictPolicy == EConflictPolicy.Skip:
                return ETaskStatus.Skipped, f"源与目标相同，已跳过：{InContext.FormatLogPath(TargetPath)}", TargetPath
            if InConflictPolicy == EConflictPolicy.Overwrite:
                return ETaskStatus.Skipped, f"源与目标相同，无需自我覆盖：{InContext.FormatLogPath(TargetPath)}", TargetPath

        Decision: ConflictDecision = ResolveOutputConflict(
            InTargetPath=TargetPath,
            InSourceName=SourceBaseName,
            InbIsDirectory=bIsSourceDir,
            InConflictPolicy=InConflictPolicy,
            InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
        )
        if Decision.bShouldSkip:
            return ETaskStatus.Skipped, f"{Decision.DetailTag}：{InContext.FormatLogPath(TargetPath)}", TargetPath

        FinalTarget: str = Decision.FinalPath
        bWasRenamed: bool = Decision.bWasRenamed

        if bIsSourceDir and IsSubPathOf(SourcePath, FinalTarget):
            raise TaskExecutionError(
                f"禁止将文件夹复制到其自身子目录中：{InContext.FormatLogPath(SourcePath)} -> {InContext.FormatLogPath(FinalTarget)}"
            )

        if InbDryRun:
            KindLabel: str = "文件夹" if bIsSourceDir else "文件"
            RenameTag: str = "（冲突将重命名）" if bWasRenamed else ""
            InProgressReporter(100, SourceBaseName)
            return (
                ETaskStatus.DryRun,
                f"[预览] 将复制{KindLabel}{RenameTag}：{InContext.FormatLogPath(SourcePath)} -> {InContext.FormatLogPath(FinalTarget)}",
                FinalTarget,
            )

        LongFinalTarget: str = ToWinLongPath(FinalTarget)
        if not bIsSourceDir:
            if os.path.isdir(LongFinalTarget):
                raise TaskExecutionError(
                    f"目标路径是已存在的文件夹，无法被单文件覆盖：{InContext.FormatLogPath(FinalTarget)}"
                )
            TotalBytes: int = os.path.getsize(LongSourcePath)
            CopiedBytes: int = 0

            def OnFileBytes(InDelta: int) -> None:
                nonlocal CopiedBytes
                CopiedBytes += InDelta
                Percent: int = 100 if TotalBytes == 0 else int((CopiedBytes / TotalBytes) * 100)
                InProgressReporter(Percent, os.path.basename(FinalTarget))

            InContext.CopySingleFileStreamed(SourcePath, FinalTarget, OnFileBytes)
            InProgressReporter(100, os.path.basename(FinalTarget))
            ActionDesc: str = "文件已复制（冲突已重命名）" if bWasRenamed else "文件已复制"
            return (
                Decision.SuccessStatus,
                f"{ActionDesc}：{InContext.FormatLogPath(SourcePath)} -> {InContext.FormatLogPath(FinalTarget)}",
                FinalTarget,
            )

        if os.path.isfile(LongFinalTarget):
            if InConflictPolicy == EConflictPolicy.Overwrite:
                InContext.RunWithRetry(
                    InAction=lambda: os.remove(LongFinalTarget),
                    InContextDesc=f"移除同名阻塞文件 {InContext.FormatLogPath(FinalTarget)}",
                )
            else:
                raise TaskExecutionError(f"目标路径存在同名文件：{InContext.FormatLogPath(FinalTarget)}")

        FilePairs: List[Tuple[str, str, int]] = []
        DirPaths: List[str] = [FinalTarget]
        TotalBytes = 0

        for WalkRoot, _SubDirs, FileNames in os.walk(LongSourcePath):
            InContext.CheckCancelled()
            RelDir: str = os.path.relpath(WalkRoot, LongSourcePath)
            DstDir: str = FinalTarget if RelDir == "." else os.path.join(FinalTarget, RelDir)
            DirPaths.append(DstDir)
            for FileName in FileNames:
                SrcFile: str = os.path.join(WalkRoot, FileName)
                DstFile: str = os.path.join(DstDir, FileName)
                FileSize: int = os.path.getsize(ToWinLongPath(SrcFile))
                TotalBytes += FileSize
                FilePairs.append((SrcFile, DstFile, FileSize))

        for DirToCreate in DirPaths:
            InContext.CheckCancelled()
            os.makedirs(ToWinLongPath(DirToCreate), exist_ok=True)

        CopiedBytes = 0
        for SrcFile, DstFile, _ in FilePairs:
            InContext.CheckCancelled()
            CurrentFileName: str = os.path.basename(SrcFile)

            def OnDirFileBytes(InDelta: int, InName: str = CurrentFileName) -> None:
                nonlocal CopiedBytes
                CopiedBytes += InDelta
                Percent: int = 100 if TotalBytes == 0 else int((CopiedBytes / TotalBytes) * 100)
                InProgressReporter(Percent, f"{SourceBaseName}/{InName}")

            InContext.CopySingleFileStreamed(SrcFile, DstFile, OnDirFileBytes)

        InProgressReporter(100, SourceBaseName)
        DirActionDesc: str = "文件夹已复制（冲突已重命名，" if bWasRenamed else "文件夹已复制（"
        return (
            Decision.SuccessStatus,
            f"{DirActionDesc}共 {len(FilePairs)} 个文件）：{InContext.FormatLogPath(SourcePath)} -> {InContext.FormatLogPath(FinalTarget)}",
            FinalTarget,
        )
