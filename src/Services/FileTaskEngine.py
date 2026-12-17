# -*- coding: utf-8 -*-
"""批量复制、批量删除、批量解压核心执行引擎。

设计原则：
- 不直接依赖任何 UI 框架（通过回调接口汇报进度、状态与明细日志）。
- 大文件复制与解压均采用流式分块读写，实时更新单文件进度并随时响应取消事件。
- 关键文件写入均采用同目录临时文件 + 原子替换策略，取消或异常时自动清理半成品。
"""

from datetime import datetime
import os
import shutil
import tarfile
import threading
import time
from typing import Callable, Dict, List, Optional, Tuple
import uuid
import zipfile

import pymupdf  # PyMuPDF，用于高性能 PDF 合并与页数校验
import py7zr  # 用于 .7z 压缩包解压与清单读取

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
from src.Core.PathResolver import (
    FormatPathForLog,
    IsDriveOrSystemRoot,
    PathResolver,
    StripArchiveSuffix,
    ToWinLongPath,
)


ProgressCallbackType = Callable[[TaskProgressSnapshot], None]
LogCallbackType = Callable[[LogRecordEntry], None]
ItemUpdateCallbackType = Callable[[int, ETaskStatus, str, str], None]


def _NowText() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _DecodeZipEntryName(InZipInfo: zipfile.ZipInfo) -> str:
    """修复 Windows 环境下非 UTF-8 标志位 ZIP 包中的中文文件名乱码问题。"""
    if InZipInfo.flag_bits & 0x800:
        return InZipInfo.filename
    try:
        RawBytes: bytes = InZipInfo.filename.encode("cp437")
    except UnicodeEncodeError:
        return InZipInfo.filename
    for Encoding in ("utf-8", "gbk", "gb18030"):
        try:
            return RawBytes.decode(Encoding)
        except UnicodeDecodeError:
            continue
    return InZipInfo.filename


def _IsPathInsideDirectory(InBaseDir: str, InCandidatePath: str) -> bool:
    """防止 Zip Slip 路径穿越：确保目标路径严格落在指定根目录内。"""
    AbsBase: str = os.path.abspath(InBaseDir)
    AbsCandidate: str = os.path.abspath(InCandidatePath)
    try:
        Common: str = os.path.commonpath([AbsBase, AbsCandidate])
        return Common == AbsBase
    except ValueError:
        # 跨盘符场景直接判定为越界
        return False


def _IsSubPathOf(InParentDir: str, InChildPath: str) -> bool:
    """判断 InChildPath 是否位于 InParentDir 自身或其子目录下，用于防止文件夹自复制死循环。"""
    AbsParent: str = os.path.abspath(InParentDir)
    AbsChild: str = os.path.abspath(InChildPath)
    try:
        return os.path.commonpath([AbsParent, AbsChild]) == AbsParent
    except ValueError:
        return False


class FileTaskEngine:
    """负责顺序执行任务队列并向外部回调实时汇报双进度与日志明细。"""

    def __init__(
        self,
        InOptProgressCallback: Optional[ProgressCallbackType] = None,
        InOptLogCallback: Optional[LogCallbackType] = None,
        InOptItemUpdateCallback: Optional[ItemUpdateCallbackType] = None,
        InOptCopyChunkSizeBytes: int = kCopyChunkSizeBytes,
        InOptRetryMaxCount: int = kFileRetryMaxCount,
        InOptRetryDelaySec: float = kFileRetryDelaySec,
        InOptShowLongPathPrefixInLog: bool = False,
    ) -> None:
        self._ProgressCallback: Optional[ProgressCallbackType] = InOptProgressCallback
        self._LogCallback: Optional[LogCallbackType] = InOptLogCallback
        self._ItemUpdateCallback: Optional[ItemUpdateCallbackType] = InOptItemUpdateCallback
        self._CopyChunkSizeBytes: int = max(4096, InOptCopyChunkSizeBytes)
        self._RetryMaxCount: int = max(0, InOptRetryMaxCount)
        self._RetryDelaySec: float = max(0.01, InOptRetryDelaySec)
        self._bShowLongPathPrefixInLog: bool = InOptShowLongPathPrefixInLog
        self._ActivePauseEvent: Optional[threading.Event] = None

    def _FmtLogPath(self, InPath: str) -> str:
        """按用户配置决定日志中的超长路径是否带 \\\\?\\ 前缀。"""
        return FormatPathForLog(InPath, self._bShowLongPathPrefixInLog)

    def _EmitLog(self, InLevel: ELogLevel, InMessage: str) -> None:
        if self._LogCallback is not None:
            self._LogCallback(LogRecordEntry(TimestampText=_NowText(), Level=InLevel, Message=InMessage))

    def _EmitProgress(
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

    def _EmitItemUpdate(self, InTaskId: int, InStatus: ETaskStatus, InMessage: str, InTargetPath: str) -> None:
        if self._ItemUpdateCallback is not None:
            self._ItemUpdateCallback(InTaskId, InStatus, InMessage, InTargetPath)

    def _CheckCancelled(self, InCancelEvent: threading.Event) -> None:
        """检查取消信号；若处于暂停状态则循环等待恢复，期间随时响应立刻停止。"""
        while self._ActivePauseEvent is not None and self._ActivePauseEvent.is_set():
            if InCancelEvent.is_set():
                raise TaskCancelledError("用户主动停止任务")
            time.sleep(0.05)
        if InCancelEvent.is_set():
            raise TaskCancelledError("用户主动停止任务")

    def _RunWithRetry(self, InAction: Callable[[], None], InCancelEvent: threading.Event, InContextDesc: str) -> None:
        """对短暂文件锁或 I/O 抖动执行有次数上限的重试，不可恢复错误立即抛出。"""
        for Attempt in range(self._RetryMaxCount + 1):
            self._CheckCancelled(InCancelEvent)
            try:
                InAction()
                return
            except PermissionError as Err:
                if Attempt < self._RetryMaxCount:
                    self._EmitLog(
                        ELogLevel.Warn,
                        f"[重试 {Attempt + 1}/{self._RetryMaxCount}] {InContextDesc} 遇到权限/占用冲突：{Err}",
                    )
                    time.sleep(self._RetryDelaySec)
                    continue
                raise TaskExecutionError(f"{InContextDesc} 失败（文件被占用或无权限）：{Err}") from Err
            except OSError as Err:
                if Attempt < self._RetryMaxCount and getattr(Err, "winerror", None) in (32, 33):
                    self._EmitLog(
                        ELogLevel.Warn,
                        f"[重试 {Attempt + 1}/{self._RetryMaxCount}] {InContextDesc} 文件被占用：{Err}",
                    )
                    time.sleep(self._RetryDelaySec)
                    continue
                raise TaskExecutionError(f"{InContextDesc} 失败：{Err}") from Err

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
            批量任务统一入口，负责绑定暂停事件并按功能类型路由至逐条执行（复制/删除/解压）或
            按同输出路径聚合执行（PDF合并/批量压缩）。单条失败仅记录日志不阻塞后续任务；
            无论正常完成或中途取消均返回已处理的全部结果明细行。
        Arguments:
            InTasks - Mutates: List[TaskItem]，待执行任务列表，执行中会原地更新各条目 Status/Message。
            InFunctionType - Supplies: EFunctionType，本次批量任务的功能类型。
            InConflictPolicy - Supplies: EConflictPolicy，目标已存在时的冲突策略（仅复制与解压生效）。
            InbDryRun - Supplies: bool，为 True 时仅做只读校验与模拟统计，不修改任何物理文件。
            InCancelEvent - Supplies: threading.Event，置位后在任务间隙及分块读写循环中立刻中断。
            InOptPauseEvent - Optionally supplies: Optional[threading.Event]，置位时暂停等待恢复或取消。
        Return:
            List[ExecutionLogRow]，与输入任务对应的执行结果明细列表（用于导出 Excel 日志）。
        Environment:
            应在后台工作线程调用；单次调用独占当前引擎实例的 _ActivePauseEvent，不可并发重入。
        """
        self._ActivePauseEvent = InOptPauseEvent
        try:
            return self._ExecuteBatchInternal(
                InTasks=InTasks,
                InFunctionType=InFunctionType,
                InConflictPolicy=InConflictPolicy,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
            )
        finally:
            self._ActivePauseEvent = None

    def _ExecuteBatchInternal(
        self,
        InTasks: List[TaskItem],
        InFunctionType: EFunctionType,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
    ) -> List[ExecutionLogRow]:
        """批量任务核心调度实现。"""
        TotalCount: int = len(InTasks)
        ResultRows: List[ExecutionLogRow] = []

        ModeTag: str = "[仅预览 DryRun] " if InbDryRun else ""
        if InFunctionType in (EFunctionType.BatchCopy, EFunctionType.BatchExtract):
            self._EmitLog(
                ELogLevel.Info,
                f"{ModeTag}开始执行【{InFunctionType.value}】，共 {TotalCount} 项任务，冲突策略：{InConflictPolicy.value}",
            )
        else:
            self._EmitLog(
                ELogLevel.Info,
                f"{ModeTag}开始执行【{InFunctionType.value}】，共 {TotalCount} 项任务",
            )

        # PDF 合并与批量压缩按“同一输出路径（可不连续）”分组且保持由上往下顺序聚合输出
        if InFunctionType == EFunctionType.PdfMerge:
            return self._ExecutePdfMergeBatch(
                InTasks=InTasks,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
            )
        if InFunctionType == EFunctionType.BatchCompress:
            return self._ExecuteCompressBatch(
                InTasks=InTasks,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
            )

        for Index, Item in enumerate(InTasks, start=1):
            StartPerf: float = time.perf_counter()
            PlannedTargetPath: str = Item.ResolvedTargetPath

            # 在开始下一条前响应暂停并检查是否已停止
            try:
                self._CheckCancelled(InCancelEvent)
            except TaskCancelledError:
                pass
            if InCancelEvent.is_set():
                Item.Status = ETaskStatus.Cancelled
                Item.Message = "任务开始前已停止"
                self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, PlannedTargetPath)
                ResultRows.append(
                    ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=InFunctionType.value,
                        SourcePath=self._FmtLogPath(Item.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(PlannedTargetPath),
                        ActualPath="",
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                )
                continue

            BaseOverallPercent: int = int(((Index - 1) / max(1, TotalCount)) * 100)
            ItemLabel: str = os.path.basename(Item.ResolvedSourcePath) or f"任务 #{Item.TaskId}"
            self._EmitProgress(Index, TotalCount, 0, BaseOverallPercent, ItemLabel)

            # 导入阶段已判定为参数错误的条目直接记失败跳过
            if Item.Status == ETaskStatus.Invalid:
                self._EmitLog(
                    ELogLevel.Error,
                    f"任务 #{Item.TaskId} (第 {Item.ExcelRowNumber} 行) 参数错误，已跳过：{Item.Message}",
                )
                ResultRows.append(
                    ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=InFunctionType.value,
                        SourcePath=self._FmtLogPath(Item.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(PlannedTargetPath),
                        ActualPath="",
                        Status=ETaskStatus.Failed.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=time.perf_counter() - StartPerf,
                    )
                )
                FinishedOverall: int = int((Index / max(1, TotalCount)) * 100)
                self._EmitProgress(Index, TotalCount, 100, FinishedOverall, ItemLabel)
                continue

            Item.Status = ETaskStatus.Running
            Item.Message = "执行中..."
            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, PlannedTargetPath)

            def OnSubProgress(InSubPercent: int, InSubLabel: str = ItemLabel) -> None:
                SubFraction: float = max(0.0, min(1.0, InSubPercent / 100.0))
                SmoothOverall: int = int((((Index - 1) + SubFraction) / max(1, TotalCount)) * 100)
                self._EmitProgress(Index, TotalCount, InSubPercent, SmoothOverall, InSubLabel)

            ActualSavedPath: str = ""
            try:
                if InFunctionType == EFunctionType.BatchCopy:
                    FinalStatus, DetailMsg, FinalTarget = self._ExecuteCopyTask(
                        InItem=Item,
                        InConflictPolicy=InConflictPolicy,
                        InbDryRun=InbDryRun,
                        InCancelEvent=InCancelEvent,
                        InProgressReporter=OnSubProgress,
                    )
                elif InFunctionType == EFunctionType.BatchDelete:
                    FinalStatus, DetailMsg, FinalTarget = self._ExecuteDeleteTask(
                        InItem=Item,
                        InbDryRun=InbDryRun,
                        InCancelEvent=InCancelEvent,
                        InProgressReporter=OnSubProgress,
                    )
                elif InFunctionType == EFunctionType.BatchExtract:
                    FinalStatus, DetailMsg, FinalTarget = self._ExecuteExtractTask(
                        InItem=Item,
                        InConflictPolicy=InConflictPolicy,
                        InbDryRun=InbDryRun,
                        InCancelEvent=InCancelEvent,
                        InProgressReporter=OnSubProgress,
                    )
                else:
                    raise TaskExecutionError(f"未知功能类型：{InFunctionType}")

                Item.Status = FinalStatus
                Item.Message = DetailMsg
                if FinalStatus in (ETaskStatus.Success, ETaskStatus.SuccessRenamed, ETaskStatus.DryRun):
                    ActualSavedPath = FinalTarget
                LogLevel: ELogLevel = ELogLevel.Warn if FinalStatus == ETaskStatus.Skipped else ELogLevel.Info
                self._EmitLog(LogLevel, f"任务 #{Item.TaskId} [{FinalStatus.value}] {DetailMsg}")
            except TaskCancelledError as CancelErr:
                Item.Status = ETaskStatus.Cancelled
                Item.Message = str(CancelErr)
                self._EmitLog(ELogLevel.Warn, f"任务 #{Item.TaskId} 已中断：{Item.Message}")
            except Exception as Err:
                Item.Status = ETaskStatus.Failed
                Item.Message = str(Err)
                self._EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")

            ElapsedSec: float = time.perf_counter() - StartPerf
            DisplayTargetInTable: str = ActualSavedPath if ActualSavedPath else PlannedTargetPath
            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, DisplayTargetInTable)
            ResultRows.append(
                ExecutionLogRow(
                    TimestampText=_NowText(),
                    TaskId=Item.TaskId,
                    SourceExcelPath=Item.SourceExcelPath,
                    ExcelRowNumber=Item.ExcelRowNumber,
                    FunctionType=InFunctionType.value,
                    SourcePath=self._FmtLogPath(Item.ResolvedSourcePath),
                    TargetPath=self._FmtLogPath(PlannedTargetPath),
                    ActualPath=self._FmtLogPath(ActualSavedPath),
                    Status=Item.Status.value,
                    DetailMessage=Item.Message,
                    ElapsedSeconds=ElapsedSec,
                )
            )

            FinishedOverall = int((Index / max(1, TotalCount)) * 100)
            self._EmitProgress(
                Index,
                TotalCount,
                100 if Item.Status != ETaskStatus.Cancelled else 0,
                FinishedOverall,
                ItemLabel,
            )

        if InCancelEvent.is_set():
            self._EmitLog(ELogLevel.Warn, "批量任务已按用户请求停止。")
        else:
            self._EmitLog(ELogLevel.Info, f"批量任务全部处理完毕，共处理 {len(ResultRows)} 项。")

        return ResultRows

    def _CopySingleFileStreamed(
        self,
        InSourceFile: str,
        InTargetFile: str,
        InCancelEvent: threading.Event,
        InBytesCallback: Callable[[int], None],
    ) -> None:
        """
        Description:
            按配置块大小流式复制单个文件。先写入目标同目录隐藏临时文件，复制完成后尝试保留元数据
            并通过 os.replace 原子落盘；若中途取消或异常则立刻删除半成品临时文件并向上抛出异常。
        Arguments:
            InSourceFile - Supplies: str，源物理文件完整路径。
            InTargetFile - Supplies: str，目标物理文件完整路径。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
            InBytesCallback - Supplies: Callable[[int], None]，每次写入数据块后回调增量字节数。
        Return: None
        Environment:
            在后台工作线程调用；要求目标父目录具备写权限。
        """
        TargetDir: str = os.path.dirname(os.path.abspath(InTargetFile))
        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
        TempPath: str = os.path.join(TargetDir, f".__tpfmgr_tmp_{uuid.uuid4().hex}")
        LongSrc: str = ToWinLongPath(InSourceFile)
        LongTemp: str = ToWinLongPath(TempPath)
        LongDst: str = ToWinLongPath(InTargetFile)

        try:
            with open(LongSrc, "rb") as SrcHandle, open(LongTemp, "wb") as DstHandle:
                while True:
                    self._CheckCancelled(InCancelEvent)
                    Chunk: bytes = SrcHandle.read(self._CopyChunkSizeBytes)
                    if not Chunk:
                        break
                    DstHandle.write(Chunk)
                    InBytesCallback(len(Chunk))

            try:
                shutil.copystat(LongSrc, LongTemp)
            except OSError:
                # 跨文件系统或只读属性导致元数据复制失败时不影响主体文件内容完整性
                pass

            self._RunWithRetry(
                InAction=lambda: os.replace(LongTemp, LongDst),
                InCancelEvent=InCancelEvent,
                InContextDesc=f"写入目标文件 {self._FmtLogPath(InTargetFile)}",
            )
        except Exception:
            if os.path.exists(LongTemp):
                try:
                    os.remove(LongTemp)
                except OSError:
                    pass
            raise

    def _ExecuteCopyTask(
        self,
        InItem: TaskItem,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """
        Description:
            执行单条批量复制任务，自动兼容文件与文件夹（含防父目录复制到自身子目录的死循环拦截）。
            依据冲突策略执行覆盖、跳过或按 _from_/_index_i 规则重命名；失败时抛出 TaskExecutionError。
        Arguments:
            InItem - Supplies: TaskItem，包含已解析源路径与目标路径的任务对象。
            InConflictPolicy - Supplies: EConflictPolicy，目标已存在时的冲突处理策略。
            InbDryRun - Supplies: bool，是否仅预览不实际复制。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
            InProgressReporter - Supplies: Callable[[int, str], None]，单任务百分比进度回调。
        Return:
            Tuple[ETaskStatus, str, str]，(最终状态, 详细信息, 实际落盘目标路径)。
        Environment:
            在后台工作线程调用。
        """
        SourcePath: str = InItem.ResolvedSourcePath
        TargetPath: str = InItem.ResolvedTargetPath
        LongSourcePath: str = ToWinLongPath(SourcePath)

        if not os.path.exists(LongSourcePath):
            raise TaskExecutionError(f"源路径不存在：{self._FmtLogPath(SourcePath)}")

        bIsSourceDir: bool = os.path.isdir(LongSourcePath)
        SourceBaseName: str = os.path.basename(os.path.normpath(SourcePath))

        # 源与目标完全相同时检查
        if os.path.abspath(SourcePath).lower() == os.path.abspath(TargetPath).lower():
            if InConflictPolicy == EConflictPolicy.Skip:
                return ETaskStatus.Skipped, f"源与目标相同，已跳过：{self._FmtLogPath(TargetPath)}", TargetPath
            if InConflictPolicy == EConflictPolicy.Overwrite:
                return ETaskStatus.Skipped, f"源与目标相同，无需自我覆盖：{self._FmtLogPath(TargetPath)}", TargetPath

        FinalTarget: str = TargetPath
        bWasRenamed: bool = False
        if os.path.exists(ToWinLongPath(TargetPath)):
            if InConflictPolicy == EConflictPolicy.Skip:
                return ETaskStatus.Skipped, f"目标已存在，按策略跳过：{self._FmtLogPath(TargetPath)}", TargetPath
            if InConflictPolicy == EConflictPolicy.Rename:
                FinalTarget = PathResolver.BuildConflictRenamedPath(
                    InTargetPath=TargetPath,
                    InSourceName=SourceBaseName,
                    InbIsDirectory=bIsSourceDir,
                    InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                )
                bWasRenamed = True

        if bIsSourceDir and _IsSubPathOf(SourcePath, FinalTarget):
            raise TaskExecutionError(
                f"禁止将文件夹复制到其自身子目录中：{self._FmtLogPath(SourcePath)} -> {self._FmtLogPath(FinalTarget)}"
            )

        if InbDryRun:
            KindLabel: str = "文件夹" if bIsSourceDir else "文件"
            RenameTag: str = "（冲突将重命名）" if bWasRenamed else ""
            InProgressReporter(100, SourceBaseName)
            return (
                ETaskStatus.DryRun,
                f"[预览] 将复制{KindLabel}{RenameTag}：{self._FmtLogPath(SourcePath)} -> {self._FmtLogPath(FinalTarget)}",
                FinalTarget,
            )

        LongFinalTarget: str = ToWinLongPath(FinalTarget)
        SuccessStatus: ETaskStatus = ETaskStatus.SuccessRenamed if bWasRenamed else ETaskStatus.Success
        if not bIsSourceDir:
            # 单文件复制：目标若原本是同名文件夹且策略为覆盖，无法直接文件覆盖文件夹
            if os.path.isdir(LongFinalTarget):
                raise TaskExecutionError(f"目标路径是已存在的文件夹，无法被单文件覆盖：{self._FmtLogPath(FinalTarget)}")
            TotalBytes: int = os.path.getsize(LongSourcePath)
            CopiedBytes: int = 0

            def OnFileBytes(InDelta: int) -> None:
                nonlocal CopiedBytes
                CopiedBytes += InDelta
                Percent: int = 100 if TotalBytes == 0 else int((CopiedBytes / TotalBytes) * 100)
                InProgressReporter(Percent, os.path.basename(FinalTarget))

            self._CopySingleFileStreamed(SourcePath, FinalTarget, InCancelEvent, OnFileBytes)
            InProgressReporter(100, os.path.basename(FinalTarget))
            ActionDesc: str = "文件已复制（冲突已重命名）" if bWasRenamed else "文件已复制"
            return (
                SuccessStatus,
                f"{ActionDesc}：{self._FmtLogPath(SourcePath)} -> {self._FmtLogPath(FinalTarget)}",
                FinalTarget,
            )

        # 文件夹复制
        if os.path.isfile(LongFinalTarget):
            if InConflictPolicy == EConflictPolicy.Overwrite:
                self._RunWithRetry(
                    InAction=lambda: os.remove(LongFinalTarget),
                    InCancelEvent=InCancelEvent,
                    InContextDesc=f"移除同名阻塞文件 {self._FmtLogPath(FinalTarget)}",
                )
            else:
                raise TaskExecutionError(f"目标路径存在同名文件：{self._FmtLogPath(FinalTarget)}")

        FilePairs: List[Tuple[str, str, int]] = []
        DirPaths: List[str] = [FinalTarget]
        TotalBytes = 0

        for WalkRoot, SubDirs, FileNames in os.walk(LongSourcePath):
            self._CheckCancelled(InCancelEvent)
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
            self._CheckCancelled(InCancelEvent)
            os.makedirs(ToWinLongPath(DirToCreate), exist_ok=True)

        CopiedBytes = 0
        for SrcFile, DstFile, _ in FilePairs:
            self._CheckCancelled(InCancelEvent)
            CurrentFileName: str = os.path.basename(SrcFile)

            def OnDirFileBytes(InDelta: int, InName: str = CurrentFileName) -> None:
                nonlocal CopiedBytes
                CopiedBytes += InDelta
                Percent: int = 100 if TotalBytes == 0 else int((CopiedBytes / TotalBytes) * 100)
                InProgressReporter(Percent, f"{SourceBaseName}/{InName}")

            self._CopySingleFileStreamed(SrcFile, DstFile, InCancelEvent, OnDirFileBytes)

        InProgressReporter(100, SourceBaseName)
        DirActionDesc: str = "文件夹已复制（冲突已重命名，" if bWasRenamed else "文件夹已复制（"
        return (
            SuccessStatus,
            f"{DirActionDesc}共 {len(FilePairs)} 个文件）：{self._FmtLogPath(SourcePath)} -> {self._FmtLogPath(FinalTarget)}",
            FinalTarget,
        )

    def _ExecuteDeleteTask(
        self,
        InItem: TaskItem,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """
        Description:
            执行单条批量删除任务，支持单文件、符号链接与多级文件夹（自底向上逐项移除以便汇报进度与
            即时停止）。内置磁盘根目录二次安全拦截；目标不存在或权限不足时抛出 TaskExecutionError。
        Arguments:
            InItem - Supplies: TaskItem，包含待删除路径的任务对象。
            InbDryRun - Supplies: bool，为 True 时仅统计将删除的文件/目录数而不执行真实删除。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
            InProgressReporter - Supplies: Callable[[int, str], None]，单任务百分比进度回调。
        Return:
            Tuple[ETaskStatus, str, str]，(最终状态, 详细信息, 空目标路径)。
        Environment:
            在后台工作线程调用；删除操作不可逆，生产环境建议先勾选 DryRun 核对清单。
        """
        TargetPath: str = InItem.ResolvedSourcePath
        if IsDriveOrSystemRoot(TargetPath):
            raise TaskExecutionError(f"安全拦截：禁止删除根目录：{TargetPath}")

        LongTargetPath: str = ToWinLongPath(TargetPath)
        if not os.path.exists(LongTargetPath) and not os.path.islink(LongTargetPath):
            raise TaskExecutionError(f"删除目标不存在：{self._FmtLogPath(TargetPath)}")

        BaseName: str = os.path.basename(os.path.normpath(TargetPath))

        if os.path.isfile(LongTargetPath) or os.path.islink(LongTargetPath):
            if InbDryRun:
                InProgressReporter(100, BaseName)
                return ETaskStatus.DryRun, f"[预览] 将删除文件：{self._FmtLogPath(TargetPath)}", ""
            self._RunWithRetry(
                InAction=lambda: os.remove(LongTargetPath),
                InCancelEvent=InCancelEvent,
                InContextDesc=f"删除文件 {self._FmtLogPath(TargetPath)}",
            )
            InProgressReporter(100, BaseName)
            return ETaskStatus.Success, f"文件已删除：{self._FmtLogPath(TargetPath)}", ""

        # 文件夹删除：自底向上枚举，便于实时更新单任务进度与即时停止
        FilesToDelete: List[str] = []
        DirsToDelete: List[str] = []
        for WalkRoot, SubDirs, FileNames in os.walk(LongTargetPath, topdown=False):
            self._CheckCancelled(InCancelEvent)
            for FileName in FileNames:
                FilesToDelete.append(os.path.join(WalkRoot, FileName))
            DirsToDelete.append(WalkRoot)

        TotalEntries: int = len(FilesToDelete) + len(DirsToDelete)
        if InbDryRun:
            InProgressReporter(100, BaseName)
            return (
                ETaskStatus.DryRun,
                f"[预览] 将删除文件夹（含 {len(FilesToDelete)} 个文件，{len(DirsToDelete)} 个目录）：{self._FmtLogPath(TargetPath)}",
                "",
            )

        ProcessedCount: int = 0
        for FilePath in FilesToDelete:
            self._CheckCancelled(InCancelEvent)
            self._RunWithRetry(
                InAction=lambda InPath=ToWinLongPath(FilePath): os.remove(InPath),
                InCancelEvent=InCancelEvent,
                InContextDesc=f"删除文件 {self._FmtLogPath(FilePath)}",
            )
            ProcessedCount += 1
            InProgressReporter(int((ProcessedCount / max(1, TotalEntries)) * 100), os.path.basename(FilePath))

        for DirPath in DirsToDelete:
            self._CheckCancelled(InCancelEvent)
            self._RunWithRetry(
                InAction=lambda InPath=ToWinLongPath(DirPath): os.rmdir(InPath),
                InCancelEvent=InCancelEvent,
                InContextDesc=f"删除目录 {self._FmtLogPath(DirPath)}",
            )
            ProcessedCount += 1
            InProgressReporter(int((ProcessedCount / max(1, TotalEntries)) * 100), os.path.basename(DirPath))

        InProgressReporter(100, BaseName)
        return (
            ETaskStatus.Success,
            f"文件夹已删除（共移除 {len(FilesToDelete)} 个文件）：{self._FmtLogPath(TargetPath)}",
            "",
        )

    def _ExecuteExtractTask(
        self,
        InItem: TaskItem,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """
        Description:
            按归档格式分发批量解压任务（支持 zip、7z 与 tar/tar.gz/tgz/tar.bz2/tar.xz）。
            所有子解压器均强制校验 Zip Slip 路径穿越并支持冲突策略与原子落盘；格式不支持则抛 TaskExecutionError。
        Arguments:
            InItem - Supplies: TaskItem，包含压缩包路径与解压根目录的任务对象。
            InConflictPolicy - Supplies: EConflictPolicy，解压成员与目标文件冲突时的处理策略。
            InbDryRun - Supplies: bool，是否仅预览归档内文件数量而不实际解压。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
            InProgressReporter - Supplies: Callable[[int, str], None]，单压缩包解压百分比进度回调。
        Return:
            Tuple[ETaskStatus, str, str]，(最终状态, 解压统计明细, 实际解压根目录)。
        Environment:
            在后台工作线程调用；.7z 格式依赖 py7zr 库。
        """
        ArchivePath: str = InItem.ResolvedSourcePath
        TargetDir: str = InItem.ResolvedTargetPath
        LongArchivePath: str = ToWinLongPath(ArchivePath)

        if not os.path.isfile(LongArchivePath):
            raise TaskExecutionError(f"压缩包不存在或不是文件：{self._FmtLogPath(ArchivePath)}")

        ArchiveName: str = os.path.basename(ArchivePath)
        ArchiveStem: str = StripArchiveSuffix(ArchiveName)
        LowerArchive: str = ArchiveName.lower()

        if zipfile.is_zipfile(LongArchivePath):
            return self._ExtractZipArchive(
                InArchivePath=ArchivePath,
                InArchiveStem=ArchiveStem,
                InTargetDir=TargetDir,
                InConflictPolicy=InConflictPolicy,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
                InProgressReporter=InProgressReporter,
            )

        if LowerArchive.endswith(".7z") or py7zr.is_7zfile(LongArchivePath):
            return self._Extract7zArchive(
                InArchivePath=ArchivePath,
                InArchiveStem=ArchiveStem,
                InTargetDir=TargetDir,
                InConflictPolicy=InConflictPolicy,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
                InProgressReporter=InProgressReporter,
            )

        if LowerArchive.endswith((".tar", ".tar.gz", ".tgz", ".tar.bz2", ".tbz2", ".tar.xz", ".txz")):
            return self._ExtractTarArchive(
                InArchivePath=ArchivePath,
                InArchiveStem=ArchiveStem,
                InTargetDir=TargetDir,
                InConflictPolicy=InConflictPolicy,
                InbDryRun=InbDryRun,
                InCancelEvent=InCancelEvent,
                InProgressReporter=InProgressReporter,
            )

        raise TaskExecutionError(
            f"不支持的压缩包格式（目前支持 zip / 7z / tar / tar.gz / tgz / tar.bz2 / tar.xz）：{ArchiveName}"
        )

    def _ExtractZipArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """流式解压 ZIP 归档，精确汇报单压缩包解压进度。"""
        with zipfile.ZipFile(ToWinLongPath(InArchivePath), "r") as ZipHandle:
            InfoList: List[zipfile.ZipInfo] = ZipHandle.infolist()
            TotalBytes: int = sum(Info.file_size for Info in InfoList if not Info.is_dir())

            if InbDryRun:
                FileCount: int = sum(1 for Info in InfoList if not Info.is_dir())
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 ZIP（共 {FileCount} 个文件）：{self._FmtLogPath(InArchivePath)} -> {self._FmtLogPath(InTargetDir)}",
                    InTargetDir,
                )

            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            ExtractedBytes: int = 0
            ExtractedFiles: int = 0
            RenamedFiles: int = 0
            SkippedFiles: int = 0

            for Info in InfoList:
                self._CheckCancelled(InCancelEvent)
                DecodedRelPath: str = _DecodeZipEntryName(Info)
                TargetEntryPath: str = os.path.normpath(os.path.join(InTargetDir, DecodedRelPath))
                if not _IsPathInsideDirectory(InTargetDir, TargetEntryPath):
                    raise TaskExecutionError(f"安全拦截：压缩包包含非法越界路径：{DecodedRelPath}")

                if Info.is_dir():
                    os.makedirs(ToWinLongPath(TargetEntryPath), exist_ok=True)
                    continue

                FinalEntryPath: str = TargetEntryPath
                if os.path.exists(ToWinLongPath(TargetEntryPath)):
                    if InConflictPolicy == EConflictPolicy.Skip:
                        SkippedFiles += 1
                        ExtractedBytes += Info.file_size
                        Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                        InProgressReporter(Percent, os.path.basename(DecodedRelPath))
                        continue
                    if InConflictPolicy == EConflictPolicy.Rename:
                        FinalEntryPath = PathResolver.BuildConflictRenamedPath(
                            InTargetPath=TargetEntryPath,
                            InSourceName=InArchiveStem,
                            InbIsDirectory=False,
                            InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                        )
                        RenamedFiles += 1

                EntryDir: str = os.path.dirname(FinalEntryPath)
                os.makedirs(ToWinLongPath(EntryDir), exist_ok=True)
                TempPath: str = os.path.join(EntryDir, f".__tpfmgr_zip_{uuid.uuid4().hex}")
                LongTempPath: str = ToWinLongPath(TempPath)
                LongFinalEntryPath: str = ToWinLongPath(FinalEntryPath)

                try:
                    with ZipHandle.open(Info, "r") as SrcStream, open(LongTempPath, "wb") as DstStream:
                        while True:
                            self._CheckCancelled(InCancelEvent)
                            Chunk: bytes = SrcStream.read(self._CopyChunkSizeBytes)
                            if not Chunk:
                                break
                            DstStream.write(Chunk)
                            ExtractedBytes += len(Chunk)
                            Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                            InProgressReporter(Percent, os.path.basename(FinalEntryPath))
                    self._RunWithRetry(
                        InAction=lambda: os.replace(LongTempPath, LongFinalEntryPath),
                        InCancelEvent=InCancelEvent,
                        InContextDesc=f"落盘解压文件 {self._FmtLogPath(FinalEntryPath)}",
                    )
                    ExtractedFiles += 1
                except Exception:
                    if os.path.exists(LongTempPath):
                        try:
                            os.remove(LongTempPath)
                        except OSError:
                            pass
                    raise

            InProgressReporter(100, os.path.basename(InArchivePath))
            FinalStatus: ETaskStatus = ETaskStatus.SuccessRenamed if RenamedFiles > 0 else ETaskStatus.Success
            Detail: str = (
                f"ZIP 解压完成（解压 {ExtractedFiles} 个，重命名 {RenamedFiles} 个，跳过 {SkippedFiles} 个）："
                f"{self._FmtLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _ExtractTarArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """流式解压 TAR 系列归档，精确汇报单压缩包解压进度。"""
        with tarfile.open(ToWinLongPath(InArchivePath), "r:*") as TarHandle:
            Members: List[tarfile.TarInfo] = TarHandle.getmembers()
            TotalBytes: int = sum(Member.size for Member in Members if Member.isfile())

            if InbDryRun:
                FileCount: int = sum(1 for Member in Members if Member.isfile())
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 TAR（共 {FileCount} 个文件）：{self._FmtLogPath(InArchivePath)} -> {self._FmtLogPath(InTargetDir)}",
                    InTargetDir,
                )

            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            ExtractedBytes: int = 0
            ExtractedFiles: int = 0
            RenamedFiles: int = 0
            SkippedFiles: int = 0

            for Member in Members:
                self._CheckCancelled(InCancelEvent)
                TargetEntryPath: str = os.path.normpath(os.path.join(InTargetDir, Member.name))
                if not _IsPathInsideDirectory(InTargetDir, TargetEntryPath):
                    raise TaskExecutionError(f"安全拦截：TAR 包含非法越界路径：{Member.name}")

                if Member.isdir():
                    os.makedirs(ToWinLongPath(TargetEntryPath), exist_ok=True)
                    continue

                if not Member.isfile():
                    # 忽略符号链接或设备节点等非普通文件，保障安全
                    continue

                FinalEntryPath: str = TargetEntryPath
                if os.path.exists(ToWinLongPath(TargetEntryPath)):
                    if InConflictPolicy == EConflictPolicy.Skip:
                        SkippedFiles += 1
                        ExtractedBytes += Member.size
                        Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                        InProgressReporter(Percent, os.path.basename(Member.name))
                        continue
                    if InConflictPolicy == EConflictPolicy.Rename:
                        FinalEntryPath = PathResolver.BuildConflictRenamedPath(
                            InTargetPath=TargetEntryPath,
                            InSourceName=InArchiveStem,
                            InbIsDirectory=False,
                            InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                        )
                        RenamedFiles += 1

                EntryDir: str = os.path.dirname(FinalEntryPath)
                os.makedirs(ToWinLongPath(EntryDir), exist_ok=True)
                TempPath: str = os.path.join(EntryDir, f".__tpfmgr_tar_{uuid.uuid4().hex}")
                LongTempPath: str = ToWinLongPath(TempPath)
                LongFinalEntryPath: str = ToWinLongPath(FinalEntryPath)

                SrcStream = TarHandle.extractfile(Member)
                if SrcStream is None:
                    continue

                try:
                    with SrcStream, open(LongTempPath, "wb") as DstStream:
                        while True:
                            self._CheckCancelled(InCancelEvent)
                            Chunk: bytes = SrcStream.read(self._CopyChunkSizeBytes)
                            if not Chunk:
                                break
                            DstStream.write(Chunk)
                            ExtractedBytes += len(Chunk)
                            Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                            InProgressReporter(Percent, os.path.basename(FinalEntryPath))
                    self._RunWithRetry(
                        InAction=lambda: os.replace(LongTempPath, LongFinalEntryPath),
                        InCancelEvent=InCancelEvent,
                        InContextDesc=f"落盘解压文件 {self._FmtLogPath(FinalEntryPath)}",
                    )
                    ExtractedFiles += 1
                except Exception:
                    if os.path.exists(LongTempPath):
                        try:
                            os.remove(LongTempPath)
                        except OSError:
                            pass
                    raise

            InProgressReporter(100, os.path.basename(InArchivePath))
            FinalStatus: ETaskStatus = ETaskStatus.SuccessRenamed if RenamedFiles > 0 else ETaskStatus.Success
            Detail: str = (
                f"TAR 解压完成（解压 {ExtractedFiles} 个，重命名 {RenamedFiles} 个，跳过 {SkippedFiles} 个）："
                f"{self._FmtLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _Extract7zArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """解压 7z 归档：先校验越界并解至临时目录，再按冲突策略原子落盘以保障安全与可中断。"""
        with py7zr.SevenZipFile(ToWinLongPath(InArchivePath), mode="r") as ArchiveHandle:
            FileInfos = ArchiveHandle.list()
            for Info in FileInfos:
                CandidatePath: str = os.path.normpath(os.path.join(InTargetDir, Info.filename))
                if not _IsPathInsideDirectory(InTargetDir, CandidatePath):
                    raise TaskExecutionError(f"安全拦截：7z 包含非法越界路径：{Info.filename}")

            FileCount: int = sum(1 for Info in FileInfos if not Info.is_directory)
            if InbDryRun:
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 7z（共 {FileCount} 个文件）：{self._FmtLogPath(InArchivePath)} -> {self._FmtLogPath(InTargetDir)}",
                    InTargetDir,
                )

            self._CheckCancelled(InCancelEvent)
            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            StagingDir: str = os.path.join(InTargetDir, f".__tpfmgr_7z_{uuid.uuid4().hex}")
            LongStagingDir: str = ToWinLongPath(StagingDir)
            os.makedirs(LongStagingDir, exist_ok=True)

            try:
                InProgressReporter(10, os.path.basename(InArchivePath))
                ArchiveHandle.extractall(path=LongStagingDir)
                self._CheckCancelled(InCancelEvent)

                ExtractedFiles: int = 0
                RenamedFiles: int = 0
                SkippedFiles: int = 0
                StagedFiles: List[Tuple[str, str]] = []

                for WalkRoot, SubDirs, FileNames in os.walk(LongStagingDir):
                    self._CheckCancelled(InCancelEvent)
                    RelDir: str = os.path.relpath(WalkRoot, LongStagingDir)
                    DstSubDir: str = InTargetDir if RelDir == "." else os.path.join(InTargetDir, RelDir)
                    os.makedirs(ToWinLongPath(DstSubDir), exist_ok=True)
                    for FileName in FileNames:
                        StagedFiles.append(
                            (os.path.join(WalkRoot, FileName), os.path.join(DstSubDir, FileName))
                        )

                TotalStaged: int = len(StagedFiles)
                for Idx, (StagedFile, TargetEntryPath) in enumerate(StagedFiles, start=1):
                    self._CheckCancelled(InCancelEvent)
                    FinalEntryPath: str = TargetEntryPath
                    if os.path.exists(ToWinLongPath(TargetEntryPath)):
                        if InConflictPolicy == EConflictPolicy.Skip:
                            SkippedFiles += 1
                            Percent: int = 10 + int((Idx / max(1, TotalStaged)) * 90)
                            InProgressReporter(Percent, os.path.basename(TargetEntryPath))
                            continue
                        if InConflictPolicy == EConflictPolicy.Rename:
                            FinalEntryPath = PathResolver.BuildConflictRenamedPath(
                                InTargetPath=TargetEntryPath,
                                InSourceName=InArchiveStem,
                                InbIsDirectory=False,
                                InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                            )
                            RenamedFiles += 1

                    os.makedirs(ToWinLongPath(os.path.dirname(FinalEntryPath)), exist_ok=True)
                    self._RunWithRetry(
                        InAction=lambda InSrc=ToWinLongPath(StagedFile), InDst=ToWinLongPath(FinalEntryPath): os.replace(InSrc, InDst),
                        InCancelEvent=InCancelEvent,
                        InContextDesc=f"落盘解压 7z 文件 {self._FmtLogPath(FinalEntryPath)}",
                    )
                    ExtractedFiles += 1
                    Percent = 10 + int((Idx / max(1, TotalStaged)) * 90)
                    InProgressReporter(Percent, os.path.basename(FinalEntryPath))
            finally:
                if os.path.exists(LongStagingDir):
                    shutil.rmtree(LongStagingDir, ignore_errors=True)

            InProgressReporter(100, os.path.basename(InArchivePath))
            FinalStatus: ETaskStatus = ETaskStatus.SuccessRenamed if RenamedFiles > 0 else ETaskStatus.Success
            Detail: str = (
                f"7z 解压完成（解压 {ExtractedFiles} 个，重命名 {RenamedFiles} 个，跳过 {SkippedFiles} 个）："
                f"{self._FmtLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _ExecutePdfMergeBatch(
        self,
        InTasks: List[TaskItem],
        InbDryRun: bool,
        InCancelEvent: threading.Event,
    ) -> List[ExecutionLogRow]:
        """
        Description:
            执行批量 PDF 合并。将所有合法任务按目标输出路径规范化归组（不要求在 Excel 中连续），
            严格按表格由上往下顺序依次合并至同一输出 PDF；采用同目录临时文件原子落盘，单条源 PDF
            损坏不阻塞同组其余有效文件，最终按原始任务顺序返回完整结果行。
        Arguments:
            InTasks - Mutates: List[TaskItem]，待合并任务列表，原地更新每条任务的执行状态与明细。
            InbDryRun - Supplies: bool，为 True 时仅校验源 PDF 可读性与页数，不生成输出文件。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
        Return:
            List[ExecutionLogRow]，按原始任务顺序排列的执行结果明细列表。
        Environment:
            在后台工作线程调用；依赖 pymupdf 库，内部 try/finally 保证 PDF 文档句柄与临时文件释放。
        """
        TotalCount: int = len(InTasks)
        ResultByTaskId: Dict[int, ExecutionLogRow] = {}
        ProcessedTasks: int = 0

        # 1. 先按目标输出路径归组，Python dict 保持首次出现顺序且组内保持原表格由上往下顺序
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
            self._EmitLog(
                ELogLevel.Error,
                f"任务 #{InvalidItem.TaskId} (第 {InvalidItem.ExcelRowNumber} 行) 参数错误，已跳过：{InvalidItem.Message}",
            )
            ResultByTaskId[InvalidItem.TaskId] = ExecutionLogRow(
                TimestampText=_NowText(),
                TaskId=InvalidItem.TaskId,
                SourceExcelPath=InvalidItem.SourceExcelPath,
                ExcelRowNumber=InvalidItem.ExcelRowNumber,
                FunctionType=EFunctionType.PdfMerge.value,
                SourcePath=self._FmtLogPath(InvalidItem.ResolvedSourcePath),
                TargetPath=self._FmtLogPath(InvalidItem.ResolvedTargetPath),
                ActualPath="",
                Status=ETaskStatus.Failed.value,
                DetailMessage=InvalidItem.Message,
                ElapsedSeconds=0.0,
            )
            self._EmitProgress(
                ProcessedTasks,
                TotalCount,
                100,
                int((ProcessedTasks / max(1, TotalCount)) * 100),
                f"任务 #{InvalidItem.TaskId}",
            )

        self._EmitLog(
            ELogLevel.Info,
            f"PDF 合并分组完成：共识别出 {len(Groups)} 个目标输出 PDF（含非连续行自动归组）。",
        )

        # 2. 逐组顺序合并（同名输出路径直接合并至同一 PDF，不走重命名/跳过策略）
        for GroupItems in Groups.values():
            FinalTarget: str = GroupItems[0].ResolvedTargetPath

            if InCancelEvent.is_set():
                for PendingItem in GroupItems:
                    ProcessedTasks += 1
                    PendingItem.Status = ETaskStatus.Cancelled
                    PendingItem.Message = "任务开始前已停止"
                    self._EmitItemUpdate(PendingItem.TaskId, PendingItem.Status, PendingItem.Message, FinalTarget)
                    ResultByTaskId[PendingItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=PendingItem.TaskId,
                        SourceExcelPath=PendingItem.SourceExcelPath,
                        ExcelRowNumber=PendingItem.ExcelRowNumber,
                        FunctionType=EFunctionType.PdfMerge.value,
                        SourcePath=self._FmtLogPath(PendingItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalTarget),
                        ActualPath="",
                        Status=PendingItem.Status.value,
                        DetailMessage=PendingItem.Message,
                        ElapsedSeconds=0.0,
                    )
                continue

            FinalOutputLabel: str = os.path.basename(FinalTarget) or FinalTarget
            GroupStartPerf: float = time.perf_counter()
            GroupTotal: int = len(GroupItems)
            MergedDoc: Optional[pymupdf.Document] = None if InbDryRun else pymupdf.open()
            TempPath: str = ""
            SucceededItems: List[Tuple[TaskItem, int, float]] = []
            bGroupCancelled: bool = False

            try:
                for GroupIdx, Item in enumerate(GroupItems, start=1):
                    ItemStartPerf: float = time.perf_counter()
                    try:
                        self._CheckCancelled(InCancelEvent)
                    except TaskCancelledError:
                        pass
                    if InCancelEvent.is_set():
                        bGroupCancelled = True
                        Item.Status = ETaskStatus.Cancelled
                        Item.Message = "合并过程中已停止"
                        self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                        ProcessedTasks += 1
                        ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Item.TaskId,
                            SourceExcelPath=Item.SourceExcelPath,
                            ExcelRowNumber=Item.ExcelRowNumber,
                            FunctionType=EFunctionType.PdfMerge.value,
                            SourcePath=self._FmtLogPath(Item.ResolvedSourcePath),
                            TargetPath=self._FmtLogPath(FinalTarget),
                            ActualPath="",
                            Status=Item.Status.value,
                            DetailMessage=Item.Message,
                            ElapsedSeconds=time.perf_counter() - ItemStartPerf,
                        )
                        continue

                    Item.Status = ETaskStatus.Running
                    Item.Message = f"正在合并至 {FinalOutputLabel} ({GroupIdx}/{GroupTotal})..."
                    self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)

                    SourcePdf: str = Item.ResolvedSourcePath
                    LongSourcePdf: str = ToWinLongPath(SourcePdf)
                    try:
                        if not os.path.isfile(LongSourcePdf):
                            raise TaskExecutionError(f"源 PDF 文件不存在：{self._FmtLogPath(SourcePdf)}")

                        with pymupdf.open(LongSourcePdf) as SrcDoc:
                            PageCount: int = len(SrcDoc)
                            if PageCount <= 0:
                                raise TaskExecutionError(f"源 PDF 无有效页面：{self._FmtLogPath(SourcePdf)}")
                            if not InbDryRun and MergedDoc is not None:
                                MergedDoc.insert_pdf(SrcDoc)

                        ElapsedItem: float = time.perf_counter() - ItemStartPerf
                        if InbDryRun:
                            Item.Status = ETaskStatus.DryRun
                            Item.Message = f"[预览] 第 {GroupIdx}/{GroupTotal} 顺位，将合并 {PageCount} 页 -> {self._FmtLogPath(FinalTarget)}"
                            Item.ResolvedTargetPath = FinalTarget
                            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                            self._EmitLog(ELogLevel.Info, f"任务 #{Item.TaskId} [预览通过] {Item.Message}")
                            ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                                TimestampText=_NowText(),
                                TaskId=Item.TaskId,
                                SourceExcelPath=Item.SourceExcelPath,
                                ExcelRowNumber=Item.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=self._FmtLogPath(SourcePdf),
                                TargetPath=self._FmtLogPath(FinalTarget),
                                ActualPath=self._FmtLogPath(FinalTarget),
                                Status=Item.Status.value,
                                DetailMessage=Item.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
                        else:
                            # 先暂存，待最终输出 PDF 原子落盘后再统一确认成功
                            SucceededItems.append((Item, PageCount, ElapsedItem))
                    except Exception as Err:
                        Item.Status = ETaskStatus.Failed
                        Item.Message = f"读取/合并 PDF 失败：{Err}"
                        Item.ResolvedTargetPath = FinalTarget
                        self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                        self._EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")
                        ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Item.TaskId,
                            SourceExcelPath=Item.SourceExcelPath,
                            ExcelRowNumber=Item.ExcelRowNumber,
                            FunctionType=EFunctionType.PdfMerge.value,
                            SourcePath=self._FmtLogPath(SourcePdf),
                            TargetPath=self._FmtLogPath(FinalTarget),
                            ActualPath="",
                            Status=Item.Status.value,
                            DetailMessage=Item.Message,
                            ElapsedSeconds=time.perf_counter() - ItemStartPerf,
                        )

                    ProcessedTasks += 1
                    GroupPercent: int = int((GroupIdx / max(1, GroupTotal)) * 100)
                    OverallPercent: int = int((ProcessedTasks / max(1, TotalCount)) * 100)
                    self._EmitProgress(ProcessedTasks, TotalCount, GroupPercent, OverallPercent, FinalOutputLabel)

                # 真实模式下执行原子保存
                if not InbDryRun and MergedDoc is not None:
                    if bGroupCancelled or InCancelEvent.is_set():
                        for PendingOkItem, _, ElapsedItem in SucceededItems:
                            PendingOkItem.Status = ETaskStatus.Cancelled
                            PendingOkItem.Message = "合并未落盘，已按用户请求停止"
                            self._EmitItemUpdate(
                                PendingOkItem.TaskId, PendingOkItem.Status, PendingOkItem.Message, FinalTarget
                            )
                            ResultByTaskId[PendingOkItem.TaskId] = ExecutionLogRow(
                                TimestampText=_NowText(),
                                TaskId=PendingOkItem.TaskId,
                                SourceExcelPath=PendingOkItem.SourceExcelPath,
                                ExcelRowNumber=PendingOkItem.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=self._FmtLogPath(PendingOkItem.ResolvedSourcePath),
                                TargetPath=self._FmtLogPath(FinalTarget),
                                ActualPath="",
                                Status=PendingOkItem.Status.value,
                                DetailMessage=PendingOkItem.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
                    elif SucceededItems:
                        LongFinalTarget: str = ToWinLongPath(FinalTarget)
                        if os.path.isdir(LongFinalTarget):
                            raise TaskExecutionError(f"输出路径是已存在的文件夹，无法写入 PDF：{self._FmtLogPath(FinalTarget)}")
                        TargetDir: str = os.path.dirname(os.path.abspath(FinalTarget))
                        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
                        TempPath = os.path.join(TargetDir, f".__tpfmgr_pdf_{uuid.uuid4().hex}.pdf")
                        LongTempPath: str = ToWinLongPath(TempPath)
                        MergedDoc.save(LongTempPath)
                        MergedDoc.close()
                        MergedDoc = None

                        self._RunWithRetry(
                            InAction=lambda InTmp=LongTempPath, InDst=LongFinalTarget: os.replace(InTmp, InDst),
                            InCancelEvent=InCancelEvent,
                            InContextDesc=f"落盘合并 PDF {self._FmtLogPath(FinalTarget)}",
                        )
                        TotalMergedPages: int = sum(PageCnt for _, PageCnt, _ in SucceededItems)
                        self._EmitLog(
                            ELogLevel.Info,
                            f"PDF 合并完成（共 {len(SucceededItems)} 个文件，{TotalMergedPages} 页）：{self._FmtLogPath(FinalTarget)}",
                        )
                        for OrderNum, (OkItem, PageCnt, ElapsedItem) in enumerate(SucceededItems, start=1):
                            OkItem.Status = ETaskStatus.Success
                            OkItem.Message = f"已按第 {OrderNum} 顺位合并（{PageCnt} 页）至 {self._FmtLogPath(FinalTarget)}"
                            OkItem.ResolvedTargetPath = FinalTarget
                            self._EmitItemUpdate(OkItem.TaskId, OkItem.Status, OkItem.Message, FinalTarget)
                            ResultByTaskId[OkItem.TaskId] = ExecutionLogRow(
                                TimestampText=_NowText(),
                                TaskId=OkItem.TaskId,
                                SourceExcelPath=OkItem.SourceExcelPath,
                                ExcelRowNumber=OkItem.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=self._FmtLogPath(OkItem.ResolvedSourcePath),
                                TargetPath=self._FmtLogPath(FinalTarget),
                                ActualPath=self._FmtLogPath(FinalTarget),
                                Status=OkItem.Status.value,
                                DetailMessage=OkItem.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
            except Exception as SaveErr:
                ErrMsg: str = f"保存合并 PDF 失败（{self._FmtLogPath(FinalTarget)}）：{SaveErr}"
                self._EmitLog(ELogLevel.Error, ErrMsg)
                for FailItem, _, _ in SucceededItems:
                    FailItem.Status = ETaskStatus.Failed
                    FailItem.Message = ErrMsg
                    FailItem.ResolvedTargetPath = FinalTarget
                    self._EmitItemUpdate(FailItem.TaskId, FailItem.Status, FailItem.Message, FinalTarget)
                    ResultByTaskId[FailItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=FailItem.TaskId,
                        SourceExcelPath=FailItem.SourceExcelPath,
                        ExcelRowNumber=FailItem.ExcelRowNumber,
                        FunctionType=EFunctionType.PdfMerge.value,
                        SourcePath=self._FmtLogPath(FailItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalTarget),
                        ActualPath="",
                        Status=FailItem.Status.value,
                        DetailMessage=ErrMsg,
                        ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                    )
            finally:
                if MergedDoc is not None:
                    try:
                        MergedDoc.close()
                    except Exception:
                        pass
                if TempPath and os.path.exists(ToWinLongPath(TempPath)):
                    try:
                        os.remove(ToWinLongPath(TempPath))
                    except OSError:
                        pass

        # 按原始任务表顺序输出日志行，方便与输入 Excel 对照
        OrderedResults: List[ExecutionLogRow] = [
            ResultByTaskId[Item.TaskId] for Item in InTasks if Item.TaskId in ResultByTaskId
        ]
        if InCancelEvent.is_set():
            self._EmitLog(ELogLevel.Warn, "PDF 合并批量任务已按用户请求停止。")
        else:
            self._EmitLog(ELogLevel.Info, f"PDF 合并批量任务全部处理完毕，共处理 {len(OrderedResults)} 项。")
        return OrderedResults

    @staticmethod
    def _AllocateUniqueArcRoot(InBaseName: str, InbIsDir: bool, InOutUsedRoots: set) -> str:
        """为同一压缩包内的不同源条目分配不冲突的顶层归档名称。"""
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
        """根据压缩包后缀确定 tarfile 写入模式，非 tar 格式返回空字符串。"""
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

    def _ExecuteCompressBatch(
        self,
        InTasks: List[TaskItem],
        InbDryRun: bool,
        InCancelEvent: threading.Event,
    ) -> List[ExecutionLogRow]:
        """
        Description:
            执行批量压缩。将指向同一输出压缩包路径的条目（不要求连续）自动归组并按由上往下顺序
            合并打入同一压缩包；根据输出后缀自动选择 zip（默认）、7z 或 tar* 格式，支持文件与文件夹混压、
            包内同名条目自动去重与临时文件原子落盘。
        Arguments:
            InTasks - Mutates: List[TaskItem]，待压缩任务列表，原地更新每条任务的执行状态与明细。
            InbDryRun - Supplies: bool，为 True 时仅校验源路径存在性与文件数统计，不生成压缩包。
            InCancelEvent - Supplies: threading.Event，取消/暂停检查事件。
        Return:
            List[ExecutionLogRow]，按原始任务顺序排列的执行结果明细列表。
        Environment:
            在后台工作线程调用；.7z 输出依赖 py7zr 库，临时归档文件由 finally 块保证清理。
        """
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
            self._EmitLog(
                ELogLevel.Error,
                f"任务 #{InvalidItem.TaskId} (第 {InvalidItem.ExcelRowNumber} 行) 参数错误，已跳过：{InvalidItem.Message}",
            )
            ResultByTaskId[InvalidItem.TaskId] = ExecutionLogRow(
                TimestampText=_NowText(),
                TaskId=InvalidItem.TaskId,
                SourceExcelPath=InvalidItem.SourceExcelPath,
                ExcelRowNumber=InvalidItem.ExcelRowNumber,
                FunctionType=EFunctionType.BatchCompress.value,
                SourcePath=self._FmtLogPath(InvalidItem.ResolvedSourcePath),
                TargetPath=self._FmtLogPath(InvalidItem.ResolvedTargetPath),
                ActualPath="",
                Status=ETaskStatus.Failed.value,
                DetailMessage=InvalidItem.Message,
                ElapsedSeconds=0.0,
            )
            self._EmitProgress(
                ProcessedTasks,
                TotalCount,
                100,
                int((ProcessedTasks / max(1, TotalCount)) * 100),
                f"任务 #{InvalidItem.TaskId}",
            )

        self._EmitLog(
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

            if InCancelEvent.is_set():
                for PendingItem in GroupItems:
                    ProcessedTasks += 1
                    PendingItem.Status = ETaskStatus.Cancelled
                    PendingItem.Message = "任务开始前已停止"
                    self._EmitItemUpdate(PendingItem.TaskId, PendingItem.Status, PendingItem.Message, FinalArchivePath)
                    ResultByTaskId[PendingItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=PendingItem.TaskId,
                        SourceExcelPath=PendingItem.SourceExcelPath,
                        ExcelRowNumber=PendingItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(PendingItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=PendingItem.Status.value,
                        DetailMessage=PendingItem.Message,
                        ElapsedSeconds=0.0,
                    )
                continue

            # 校验每个源项并展开为待写入归档的 (物理路径, 归档内相对路径, 是否目录) 清单
            UsedArcRoots: set = set()
            ValidEntriesByItem: List[Tuple[TaskItem, List[Tuple[str, str, bool]]]] = []
            GroupStartPerf: float = time.perf_counter()

            for Item in GroupItems:
                SourcePath: str = Item.ResolvedSourcePath
                LongSourcePath: str = ToWinLongPath(SourcePath)
                if not os.path.exists(LongSourcePath):
                    ProcessedTasks += 1
                    Item.Status = ETaskStatus.Failed
                    Item.Message = f"源路径不存在：{self._FmtLogPath(SourcePath)}"
                    self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                    self._EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")
                    ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(SourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                    self._EmitProgress(
                        ProcessedTasks,
                        TotalCount,
                        100,
                        int((ProcessedTasks / max(1, TotalCount)) * 100),
                        ArchiveLabel,
                    )
                    continue

                bIsDir: bool = os.path.isdir(LongSourcePath)
                ArcRootName: str = self._AllocateUniqueArcRoot(
                    os.path.basename(os.path.normpath(SourcePath)),
                    bIsDir,
                    UsedArcRoots,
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
                            ArcFilePosix: str = f"{ArcDirPosix}/{FileName}"
                            Entries.append((ToWinLongPath(FullFile), ArcFilePosix, False))
                ValidEntriesByItem.append((Item, Entries))

            if not ValidEntriesByItem:
                continue

            if InbDryRun:
                for Idx, (Item, Entries) in enumerate(ValidEntriesByItem, start=1):
                    ProcessedTasks += 1
                    FileCnt: int = sum(1 for _, _, bDir in Entries if not bDir)
                    Item.Status = ETaskStatus.DryRun
                    Item.Message = f"[预览] 将压缩（{FileCnt} 个文件）至 {self._FmtLogPath(FinalArchivePath)}"
                    self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)
                    self._EmitLog(ELogLevel.Info, f"任务 #{Item.TaskId} [预览通过] {Item.Message}")
                    ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=Item.TaskId,
                        SourceExcelPath=Item.SourceExcelPath,
                        ExcelRowNumber=Item.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(Item.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
                        ActualPath=self._FmtLogPath(FinalArchivePath),
                        Status=Item.Status.value,
                        DetailMessage=Item.Message,
                        ElapsedSeconds=0.0,
                    )
                    self._EmitProgress(
                        ProcessedTasks,
                        TotalCount,
                        int((Idx / max(1, len(ValidEntriesByItem))) * 100),
                        int((ProcessedTasks / max(1, TotalCount)) * 100),
                        ArchiveLabel,
                    )
                continue

            # 真实压缩：先写入同目录临时文件，全部完成后原子替换落盘
            TempArchivePath: str = ""
            bGroupCancelled: bool = False
            GroupValidCount: int = len(ValidEntriesByItem)
            CompletedValidItems: List[Tuple[TaskItem, int, float]] = []

            try:
                LongFinalArchivePath: str = ToWinLongPath(FinalArchivePath)
                if os.path.isdir(LongFinalArchivePath):
                    raise TaskExecutionError(f"目标压缩包路径是已存在的文件夹：{self._FmtLogPath(FinalArchivePath)}")

                TargetDir: str = os.path.dirname(os.path.abspath(FinalArchivePath))
                os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
                TempArchivePath = os.path.join(TargetDir, f".__tpfmgr_arc_{uuid.uuid4().hex}_{ArchiveLabel}")
                LongTempArchivePath: str = ToWinLongPath(TempArchivePath)

                TotalFileEntries: int = sum(
                    max(1, len(Entries)) for _, Entries in ValidEntriesByItem
                )
                WrittenEntryCount: int = 0

                if bIsZip:
                    with zipfile.ZipFile(LongTempArchivePath, "w", compression=zipfile.ZIP_DEFLATED) as ZipHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf: float = time.perf_counter()
                            self._CheckCancelled(InCancelEvent)
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)

                            for FullPath, ArcName, bDir in Entries:
                                self._CheckCancelled(InCancelEvent)
                                if bDir:
                                    ZipHandle.writestr(ArcName.rstrip("/") + "/", b"")
                                else:
                                    ZipHandle.write(FullPath, arcname=ArcName)
                                WrittenEntryCount += 1
                                GroupPct: int = int((WrittenEntryCount / max(1, TotalFileEntries)) * 100)
                                OverallPct: int = int(
                                    ((ProcessedTasks + (WrittenEntryCount / max(1, TotalFileEntries)) * GroupValidCount) / max(1, TotalCount))
                                    * 100
                                )
                                self._EmitProgress(
                                    min(TotalCount, ProcessedTasks + 1),
                                    TotalCount,
                                    GroupPct,
                                    min(100, OverallPct),
                                    ArchiveLabel,
                                )

                            FileCnt = sum(1 for _, _, bDir in Entries if not bDir)
                            CompletedValidItems.append((Item, FileCnt, time.perf_counter() - ItemStartPerf))

                elif bIs7z:
                    with py7zr.SevenZipFile(LongTempArchivePath, mode="w") as SevenZipHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf = time.perf_counter()
                            self._CheckCancelled(InCancelEvent)
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)

                            for FullPath, ArcName, bDir in Entries:
                                self._CheckCancelled(InCancelEvent)
                                if bDir:
                                    SevenZipHandle.mkdir(ArcName)
                                else:
                                    SevenZipHandle.write(FullPath, arcname=ArcName)
                                WrittenEntryCount += 1
                                GroupPct = int((WrittenEntryCount / max(1, TotalFileEntries)) * 100)
                                OverallPct = int(
                                    ((ProcessedTasks + (WrittenEntryCount / max(1, TotalFileEntries)) * GroupValidCount) / max(1, TotalCount))
                                    * 100
                                )
                                self._EmitProgress(
                                    min(TotalCount, ProcessedTasks + 1),
                                    TotalCount,
                                    GroupPct,
                                    min(100, OverallPct),
                                    ArchiveLabel,
                                )

                            FileCnt = sum(1 for _, _, bDir in Entries if not bDir)
                            CompletedValidItems.append((Item, FileCnt, time.perf_counter() - ItemStartPerf))

                elif TarWriteMode:
                    with tarfile.open(LongTempArchivePath, TarWriteMode) as TarHandle:
                        for Item, Entries in ValidEntriesByItem:
                            ItemStartPerf = time.perf_counter()
                            self._CheckCancelled(InCancelEvent)
                            Item.Status = ETaskStatus.Running
                            Item.Message = f"正在压缩至 {ArchiveLabel}..."
                            self._EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalArchivePath)

                            for FullPath, ArcName, _ in Entries:
                                self._CheckCancelled(InCancelEvent)
                                TarHandle.add(FullPath, arcname=ArcName, recursive=False)
                                WrittenEntryCount += 1
                                GroupPct = int((WrittenEntryCount / max(1, TotalFileEntries)) * 100)
                                OverallPct = int(
                                    ((ProcessedTasks + (WrittenEntryCount / max(1, TotalFileEntries)) * GroupValidCount) / max(1, TotalCount))
                                    * 100
                                )
                                self._EmitProgress(
                                    min(TotalCount, ProcessedTasks + 1),
                                    TotalCount,
                                    GroupPct,
                                    min(100, OverallPct),
                                    ArchiveLabel,
                                )

                            FileCnt = sum(1 for _, _, bDir in Entries if not bDir)
                            CompletedValidItems.append((Item, FileCnt, time.perf_counter() - ItemStartPerf))

                self._CheckCancelled(InCancelEvent)
                self._RunWithRetry(
                    InAction=lambda InTmp=LongTempArchivePath, InDst=LongFinalArchivePath: os.replace(InTmp, InDst),
                    InCancelEvent=InCancelEvent,
                    InContextDesc=f"落盘压缩包 {self._FmtLogPath(FinalArchivePath)}",
                )

                TotalFilesInArchive: int = sum(Cnt for _, Cnt, _ in CompletedValidItems)
                self._EmitLog(
                    ELogLevel.Info,
                    f"压缩包生成完成（包含 {len(CompletedValidItems)} 项来源，共 {TotalFilesInArchive} 个文件）：{self._FmtLogPath(FinalArchivePath)}",
                )
                for OkItem, FileCnt, ElapsedItem in CompletedValidItems:
                    ProcessedTasks += 1
                    OkItem.Status = ETaskStatus.Success
                    OkItem.Message = f"已压入（{FileCnt} 个文件）：{self._FmtLogPath(FinalArchivePath)}"
                    self._EmitItemUpdate(OkItem.TaskId, OkItem.Status, OkItem.Message, FinalArchivePath)
                    ResultByTaskId[OkItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=OkItem.TaskId,
                        SourceExcelPath=OkItem.SourceExcelPath,
                        ExcelRowNumber=OkItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(OkItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
                        ActualPath=self._FmtLogPath(FinalArchivePath),
                        Status=OkItem.Status.value,
                        DetailMessage=OkItem.Message,
                        ElapsedSeconds=ElapsedItem,
                    )
                self._EmitProgress(
                    ProcessedTasks,
                    TotalCount,
                    100,
                    int((ProcessedTasks / max(1, TotalCount)) * 100),
                    ArchiveLabel,
                )
            except TaskCancelledError:
                bGroupCancelled = True
                for CancelItem, _ in ValidEntriesByItem:
                    ProcessedTasks += 1
                    CancelItem.Status = ETaskStatus.Cancelled
                    CancelItem.Message = "压缩已按用户请求停止，临时文件已清理"
                    self._EmitItemUpdate(CancelItem.TaskId, CancelItem.Status, CancelItem.Message, FinalArchivePath)
                    ResultByTaskId[CancelItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=CancelItem.TaskId,
                        SourceExcelPath=CancelItem.SourceExcelPath,
                        ExcelRowNumber=CancelItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(CancelItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
                        ActualPath="",
                        Status=CancelItem.Status.value,
                        DetailMessage=CancelItem.Message,
                        ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                    )
            except Exception as Err:
                ErrMsg: str = f"生成压缩包失败（{self._FmtLogPath(FinalArchivePath)}）：{Err}"
                self._EmitLog(ELogLevel.Error, ErrMsg)
                for FailItem, _ in ValidEntriesByItem:
                    ProcessedTasks += 1
                    FailItem.Status = ETaskStatus.Failed
                    FailItem.Message = ErrMsg
                    self._EmitItemUpdate(FailItem.TaskId, FailItem.Status, FailItem.Message, FinalArchivePath)
                    ResultByTaskId[FailItem.TaskId] = ExecutionLogRow(
                        TimestampText=_NowText(),
                        TaskId=FailItem.TaskId,
                        SourceExcelPath=FailItem.SourceExcelPath,
                        ExcelRowNumber=FailItem.ExcelRowNumber,
                        FunctionType=EFunctionType.BatchCompress.value,
                        SourcePath=self._FmtLogPath(FailItem.ResolvedSourcePath),
                        TargetPath=self._FmtLogPath(FinalArchivePath),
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
        if InCancelEvent.is_set():
            self._EmitLog(ELogLevel.Warn, "批量压缩任务已按用户请求停止。")
        else:
            self._EmitLog(ELogLevel.Info, f"批量压缩任务全部处理完毕，共处理 {len(OrderedResults)} 项。")
        return OrderedResults
