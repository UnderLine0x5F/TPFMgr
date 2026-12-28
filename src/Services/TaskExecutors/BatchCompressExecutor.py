# -*- coding: utf-8 -*-
"""批量压缩任务执行器（实现 ITaskBatchExecutor，同输出压缩包非连续自动归组合并打包）。"""

import os
import tarfile
import time
from typing import Dict, List, Tuple
import uuid
import zipfile

import py7zr

from src.Core.Constants import EConflictPolicy, EFunctionType, ELogLevel, ETaskStatus
from src.Core.Exceptions import TaskCancelledError, TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathResolver import ToWinLongPath
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    NowTimestampText,
    TaskExecutionContext,
)


class BatchCompressExecutor(ITaskBatchExecutor):
    """负责将指向同一输出压缩包路径的条目归组合并压入 ZIP / 7Z / TAR* 并原子落盘。"""

    @property
    def FunctionType(self) -> EFunctionType:
        return EFunctionType.BatchCompress

    @staticmethod
    def _AllocateUniqueArcRoot(InBaseName: str, InbIsDir: bool, InOutUsedRoots: set) -> str:
        Key: str = InBaseName.lower()
        if Key not in InOutUsedRoots:
            InOutUsedRoots.add(Key)
            return InBaseName
        Stem, Ext = (InBaseName, "") if InbIsDir else os.path.splitext(InBaseName)
        Index: int = 1
        while True:
            Candidate: str = f"{Stem}_{Index}{Ext}"
            if Candidate.lower() not in InOutUsedRoots:
                InOutUsedRoots.add(Candidate.lower())
                return Candidate
            Index += 1

    @staticmethod
    def _ResolveTarWriteMode(InArchivePath: str) -> str:
        LowerPath: str = InArchivePath.lower()
        if LowerPath.endswith((".tar.gz", ".tgz")):
            return "w:gz"
        if LowerPath.endswith((".tar.bz2", ".tbz2")):
            return "w:bz2"
        if LowerPath.endswith((".tar.xz", ".txz")):
            return "w:xz"
        if LowerPath.endswith(".tar"):
            return "w"
        return ""

    def ExecuteBatch(
        self,
        InTasks: List[TaskItem],
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
    ) -> List[ExecutionLogRow]:
        TotalCount: int = len(InTasks)
        ResultByTaskId: Dict[int, ExecutionLogRow] = {}
        ProcessedTasks: int = 0

        Groups: Dict[str, List[TaskItem]] = {}
        InvalidItems: List[TaskItem] = []

        for Item in InTasks:
            if Item.Status == ETaskStatus.Invalid:
                InvalidItems.append(Item)
                continue
            GroupKey: str = os.path.normcase(os.path.abspath(Item.ResolvedTargetPath))
            Groups.setdefault(GroupKey, []).append(Item)

        for InvalidItem in InvalidItems:
            ProcessedTasks += 1
            InContext.EmitLog(
                ELogLevel.Error,
                f"任务 #{InvalidItem.TaskId} (第 {InvalidItem.ExcelRowNumber} 行) 参数错误，已跳过：{InvalidItem.Message}",
            )
            ResultByTaskId[InvalidItem.TaskId] = ExecutionLogRow(
                TimestampText=NowTimestampText(),
                TaskId=InvalidItem.TaskId,
                SourceExcelPath=InvalidItem.SourceExcelPath,
                ExcelRowNumber=InvalidItem.ExcelRowNumber,
                FunctionType=EFunctionType.BatchCompress.value,
                SourcePath=InContext.FormatLogPath(InvalidItem.ResolvedSourcePath),
                TargetPath=InContext.FormatLogPath(InvalidItem.ResolvedTargetPath),
                ActualPath="",
                Status=ETaskStatus.Failed.value,
                DetailMessage=InvalidItem.Message,
                ElapsedSeconds=0.0,
            )
            InContext.EmitProgress(
                ProcessedTasks, TotalCount, 100, int((ProcessedTasks / max(1, TotalCount)) * 100), f"任务 #{InvalidItem.TaskId}"
            )

        InContext.EmitLog(
            ELogLevel.Info,
            f"批量压缩分组完成：共识别出 {len(Groups)} 个目标压缩包（同名输出路径已自动归组）。",
        )

        for GroupItems in Groups.values():
            FinalArchivePath: str = GroupItems[0].ResolvedTargetPath
            ArchiveLabel: str = os.path.basename(FinalArchivePath) or FinalArchivePath
            LowerTarget: str = FinalArchivePath.lower()
            TarWriteMode: str = self._ResolveTarWriteMode(FinalArchivePath)
            bIs7z: bool = LowerTarget.endswith(".7z")
            bIsZip: bool = LowerTarget.endswith(".zip") or (not bIs7z and not TarWriteMode)

            if InContext.CancelEvent.is_set():
                for PendingItem in GroupItems:
                    ProcessedTasks += 1
                    PendingItem.Status = ETaskStatus.Cancelled
                    PendingItem.Message = "任务开始前已停止"
                    InContext.EmitItemUpdate(PendingItem.TaskId, PendingItem.Status, PendingItem.Message, FinalArchivePath)
                    ResultByTaskId[PendingItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=PendingItem.TaskId,
                        SourceExcelPath=PendingItem.SourceExcelPath,
                        ExcelRowNumber=PendingItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(PendingItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=PendingItem.Status.value,
                        DetailMessage=PendingItem.Message,
                        ElapsedSeconds=0.0,
                    )
                continue

            UsedArcRoots: set = set()
            ValidEntriesByItem: List[Tuple[TaskItem, List[Tuple[str, str, bool]]]] = []
            GroupStartPerf: float = time.perf_counter()

            for Item in GroupItems:
                SourcePath: str = Item.ResolvedSourcePath
                LongSourcePath: str = ToWinLongPath(SourcePath)
                if not os.path.exists(LongSourcePath):
                    ProcessedTasks += 1
                    Item.Status = ETaskStatus.Failed
                    Item.Message = f"源路径不存在：{InContext.FormatLogPath(SourcePath)}"
                    InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                    InContext.EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")
                    ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(SourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                    InContext.EmitProgress(
                        ProcessedTasks, TotalCount, 100, int((ProcessedTasks / max(1, TotalCount)) * 100), ArchiveLabel
                    )
                    continue

                bIsDir: bool = os.path.isdir(LongSourcePath)
                ArcRootName: str = self._AllocateUniqueArcRoot(
                    os.path.basename(os.path.normpath(SourcePath)), bIsDir, UsedArcRoots
                )
                Entries: List[Tuple[str, str, bool]] = []
                if not bIsDir:
                    Entries.append((LongSourcePath, ArcRootName, False))
                else:
                    for WalkRoot, SubDirs, FileNames in os.walk(LongSourcePath):
                        RelDir: str = os.path.relpath(WalkRoot, LongSourcePath)
                        ArcDir: str = ArcRootName if RelDir == "." else os.path.join(ArcRootName, RelDir)
                        ArcDirPosix: str = ArcDir.replace("\\", "/")
                        if not SubDirs and not FileNames:
                            Entries.append((WalkRoot, ArcDirPosix, True))
                        for FileName in FileNames:
                            FullFile: str = os.path.join(WalkRoot, FileName)
                            Entries.append((ToWinLongPath(FullFile), f"{ArcDirPosix}/{FileName}", False))
                ValidEntriesByItem.append((Item, Entries))

            if not ValidEntriesByItem:
                continue

            if InbDryRun:
                for Idx, (Item, Entries) in enumerate(ValidEntriesByItem, start=1):
                    ProcessedTasks += 1
                    FileCnt: int = sum(1 for _, _, bDir in Entries if not bDir)
                    Item.Status = ETaskStatus.DryRun
                    Item.Message = f"[预览] 将压缩（{FileCnt} 个文件）至 {InContext.FormatLogPath(FinalArchivePath)}"
                    InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                    InContext.EmitLog(ELogLevel.Info, f"任务 #{Item.TaskId} [预览通过] {Item.Message}")
                    ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(Item.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath=InContext.FormatLogPath(FinalArchivePath),
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                    InContext.EmitProgress(
                        ProcessedTasks,
                        TotalCount,
                        int((Idx / max(1, len(ValidEntriesByItem))) * 100),
                        int((ProcessedTasks / max(1, TotalCount)) * 100),
                        ArchiveLabel,
                    )
                continue

            TempArchivePath: str = ""
            GroupValidCount: int = len(ValidEntriesByItem)
            CompletedValidItems: List[Tuple[TaskItem, int, float]] = []

            try:
                LongFinalArchivePath: str = ToWinLongPath(FinalArchivePath)
                if os.path.isdir(LongFinalArchivePath):
                    raise TaskExecutionError(f"目标压缩包路径是已存在的文件夹：{InContext.FormatLogPath(FinalArchivePath)}")

                TargetDir: str = os.path.dirname(os.path.abspath(FinalArchivePath))
                os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
                TempArchivePath = os.path.join(TargetDir, f".__tpfmgr_arc_{uuid.uuid4().hex}_{ArchiveLabel}")
                LongTempArchivePath: str = ToWinLongPath(TempArchivePath)

                TotalFileEntries: int = sum(max(1, len(Entries)) for _, Entries in ValidEntriesByItem)
                WrittenEntryCount: int = 0

                def _EmitWriteProgress() -> None:
                    nonlocal WrittenEntryCount
                    WrittenEntryCount += 1
                    GroupPct: int = int((WrittenEntryCount / max(1, TotalFileEntries)) * 100)
                    OverallPct: int = int(
                        ((ProcessedTasks + (WrittenEntryCount / max(1, TotalFileEntries)) * GroupValidCount) / max(1, TotalCount))
                        * 100
                    )
                    InContext.EmitProgress(
                        min(TotalCount, ProcessedTasks + 1), TotalCount, GroupPct, min(100, OverallPct), ArchiveLabel
                    )

                if bIsZip:
                    with zipfile.ZipFile(LongTempArchivePath, "w", compression=zipfile.ZIP_DEFLATED) as ZipHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf: float = time.perf_counter()
                            InContext.CheckCancelled()
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                            for FullPath, ArcName, bDir in Entries:
                                InContext.CheckCancelled()
                                if bDir:
                                    ZipHandle.writestr(ArcName.rstrip("/") + "/", b"")
                                else:
                                    ZipHandle.write(FullPath, arcname=ArcName)
                                _EmitWriteProgress()
                            CompletedValidItems.append((Item, sum(1 for _, _, d in Entries if not d), time.perf_counter() - ItemStartPerf))
                elif bIs7z:
                    with py7zr.SevenZipFile(LongTempArchivePath, mode="w") as SevenZipHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf = time.perf_counter()
                            InContext.CheckCancelled()
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                            for FullPath, ArcName, bDir in Entries:
                                InContext.CheckCancelled()
                                if bDir:
                                    SevenZipHandle.mkdir(ArcName)
                                else:
                                    SevenZipHandle.write(FullPath, arcname=ArcName)
                                _EmitWriteProgress()
                            CompletedValidItems.append((Item, sum(1 for _, _, d in Entries if not d), time.perf_counter() - ItemStartPerf))
                elif TarWriteMode:
                    with tarfile.open(LongTempArchivePath, TarWriteMode) as TarHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf = time.perf_counter()
                            InContext.CheckCancelled()
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                            for FullPath, ArcName, _ in Entries:
                                InContext.CheckCancelled()
                                TarHandle.add(FullPath, arcname=ArcName, recursive=False)
                                _EmitWriteProgress()
                            CompletedValidItems.append((Item, sum(1 for _, _, d in Entries if not d), time.perf_counter() - ItemStartPerf))

                InContext.CheckCancelled()
                InContext.RunWithRetry(
                    InAction=lambda InTmp=LongTempArchivePath, InDst=LongFinalArchivePath: os.replace(InTmp, InDst),
                    InContextDesc=f"落盘压缩包 {InContext.FormatLogPath(FinalArchivePath)}",
                )

                TotalFilesInArchive: int = sum(Cnt for _, Cnt, _ in CompletedValidItems)
                InContext.EmitLog(
                    ELogLevel.Info,
                    f"压缩包生成完成（包含 {len(CompletedValidItems)} 项来源，共 {TotalFilesInArchive} 个文件）：{InContext.FormatLogPath(FinalArchivePath)}",
                )
                for OkItem, FileCnt, ElapsedItem in CompletedValidItems:
                    ProcessedTasks += 1
                    OkItem.Status = ETaskStatus.Success
                    OkItem.Message = f"已压入（{FileCnt} 个文件）：{InContext.FormatLogPath(FinalArchivePath)}"
                    InContext.EmitItemUpdate(OkItem.TaskId, OkItem.Status, OkItem.Message, FinalArchivePath)
                    ResultByTaskId[OkItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=OkItem.TaskId,
                        SourceExcelPath=OkItem.SourceExcelPath,
                        ExcelRowNumber=OkItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(OkItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath=InContext.FormatLogPath(FinalArchivePath),
                        Status=OkItem.Status.value,
                        DetailMessage=OkItem.Message,
                        ElapsedSeconds=ElapsedItem,
                    )
                InContext.EmitProgress(
                    ProcessedTasks, TotalCount, 100, int((ProcessedTasks / max(1, TotalCount)) * 100), ArchiveLabel
                )
            except TaskCancelledError:
                for CancelItem, _ in ValidEntriesByItem:
                    ProcessedTasks += 1
                    CancelItem.Status = ETaskStatus.Cancelled
                    CancelItem.Message = "压缩已按用户请求停止，临时文件已清理"
                    InContext.EmitItemUpdate(CancelItem.TaskId, CancelItem.Status, CancelItem.Message, FinalArchivePath)
                    ResultByTaskId[CancelItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=CancelItem.TaskId,
                        SourceExcelPath=CancelItem.SourceExcelPath,
                        ExcelRowNumber=CancelItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(CancelItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=CancelItem.Status.value,
                        DetailMessage=CancelItem.Message,
                        ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                    )
            except Exception as Err:
                ErrMsg: str = f"生成压缩包失败（{InContext.FormatLogPath(FinalArchivePath)}）：{Err}"
                InContext.EmitLog(ELogLevel.Error, ErrMsg)
                for FailItem, _ in ValidEntriesByItem:
                    ProcessedTasks += 1
                    FailItem.Status = ETaskStatus.Failed
                    FailItem.Message = ErrMsg
                    InContext.EmitItemUpdate(FailItem.TaskId, FailItem.Status, FailItem.Message, FinalArchivePath)
                    ResultByTaskId[FailItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=FailItem.TaskId,
                        SourceExcelPath=FailItem.SourceExcelPath,
                        ExcelRowNumber=FailItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=InContext.FormatLogPath(FailItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=FailItem.Status.value,
                        DetailMessage=ErrMsg,
                        ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                    )
            finally:
                if TempArchivePath and os.path.exists(ToWinLongPath(TempArchivePath)):
                    try:
                        os.remove(ToWinLongPath(TempArchivePath))
                    except OSError:
                        pass

        OrderedResults: List[ExecutionLogRow] = [
            ResultByTaskId[Item.TaskId] for Item in InTasks if Item.TaskId in ResultByTaskId
        ]
        if InContext.CancelEvent.is_set():
            InContext.EmitLog(ELogLevel.Warn, "批量压缩任务已按用户请求停止。")
        else:
            InContext.EmitLog(ELogLevel.Info, f"批量压缩任务全部处理完毕，共处理 {len(OrderedResults)} 项。")
        return OrderedResults
