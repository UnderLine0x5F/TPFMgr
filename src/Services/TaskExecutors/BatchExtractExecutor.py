# -*- coding: utf-8 -*-
"""批量解压任务执行器（实现 ITaskBatchExecutor，支持 ZIP / 7Z / RAR / TAR* 与统一冲突策略）。"""

import os
import shutil
import subprocess
import sys
import tarfile
from typing import Callable, List, Optional, Tuple
import uuid
import zipfile

import py7zr

from src.Core.ConflictResolver import ConflictDecision, ResolveOutputConflict
from src.Core.Constants import EConflictPolicy, EFunctionType, ETaskStatus
from src.Core.Exceptions import TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathResolver import StripArchiveSuffix, ToWinLongPath
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    IsPathInsideDirectory,
    TaskExecutionContext,
)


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


def _IsRarSignature(InLongPath: str) -> bool:
    """读取文件魔数判定是否为 RAR4 (Rar!\\x1a\\x07\\x00) 或 RAR5 (Rar!\\x1a\\x07\\x01\\x00)。"""
    try:
        with open(InLongPath, "rb") as Handle:
            Header: bytes = Handle.read(8)
        return Header.startswith(b"Rar!\x1a\x07\x00") or Header.startswith(b"Rar!\x1a\x07\x01\x00")
    except OSError:
        return False


def _SubprocessCreationFlags() -> int:
    return getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform.startswith("win") else 0


def _FindExecutable(InCandidates: Tuple[str, ...], InKnownWinPaths: Tuple[str, ...] = ()) -> str:
    for Cmd in InCandidates:
        Found: Optional[str] = shutil.which(Cmd)
        if Found:
            return Found
    for FullPath in InKnownWinPaths:
        if os.path.isfile(FullPath):
            return FullPath
    return ""


class BatchExtractExecutor(ITaskBatchExecutor):
    """负责 ZIP / 7Z / RAR / TAR* 压缩包批量解压、Zip Slip 安全校验与统一冲突策略处理。"""

    @property
    def FunctionType(self) -> EFunctionType:
        return EFunctionType.BatchExtract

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
            InSingleItemRunner=lambda InItem, InReporter: self._ExecuteSingleExtract(
                InItem, InConflictPolicy, InbDryRun, InContext, InReporter
            ),
        )

    def _ExecuteSingleExtract(
        self,
        InItem: TaskItem,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        ArchivePath: str = InItem.ResolvedSourcePath
        TargetDir: str = InItem.ResolvedTargetPath
        LongArchivePath: str = ToWinLongPath(ArchivePath)

        if not os.path.isfile(LongArchivePath):
            raise TaskExecutionError(f"压缩包不存在或不是文件：{InContext.FormatLogPath(ArchivePath)}")

        ArchiveName: str = os.path.basename(ArchivePath)
        ArchiveStem: str = StripArchiveSuffix(ArchiveName)
        LowerArchive: str = ArchiveName.lower()

        if zipfile.is_zipfile(LongArchivePath):
            return self._ExtractZipArchive(
                ArchivePath, ArchiveStem, TargetDir, InConflictPolicy, InbDryRun, InContext, InProgressReporter
            )
        if LowerArchive.endswith(".7z") or py7zr.is_7zfile(LongArchivePath):
            return self._Extract7zArchive(
                ArchivePath, ArchiveStem, TargetDir, InConflictPolicy, InbDryRun, InContext, InProgressReporter
            )
        if LowerArchive.endswith(".rar") or _IsRarSignature(LongArchivePath):
            return self._ExtractRarArchive(
                ArchivePath, ArchiveStem, TargetDir, InConflictPolicy, InbDryRun, InContext, InProgressReporter
            )
        if LowerArchive.endswith((".tar", ".tar.gz", ".tgz", ".tar.bz2", ".tbz2", ".tar.xz", ".txz")):
            return self._ExtractTarArchive(
                ArchivePath, ArchiveStem, TargetDir, InConflictPolicy, InbDryRun, InContext, InProgressReporter
            )

        raise TaskExecutionError(
            f"不支持的压缩包格式（目前支持 zip / 7z / rar / tar / tar.gz / tgz / tar.bz2 / tar.xz）：{ArchiveName}"
        )

    @staticmethod
    def _MoveStagedFilesWithConflictPolicy(
        InStagingDir: str,
        InTargetDir: str,
        InArchiveStem: str,
        InConflictPolicy: EConflictPolicy,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
        InFormatTag: str,
    ) -> Tuple[int, int, int]:
        """将已解压至临时 Staging 目录的文件按统一冲突策略原子落盘，返回 (解压数, 重命名数, 跳过数)。"""
        LongStagingDir: str = ToWinLongPath(InStagingDir)
        StagedFiles: List[Tuple[str, str]] = []
        for WalkRoot, _SubDirs, FileNames in os.walk(LongStagingDir):
            InContext.CheckCancelled()
            RelDir: str = os.path.relpath(WalkRoot, LongStagingDir)
            DstSubDir: str = InTargetDir if RelDir == "." else os.path.join(InTargetDir, RelDir)
            if not IsPathInsideDirectory(InTargetDir, DstSubDir):
                raise TaskExecutionError(f"安全拦截：{InFormatTag} 解压包含非法越界目录：{RelDir}")
            os.makedirs(ToWinLongPath(DstSubDir), exist_ok=True)
            for FileName in FileNames:
                DstFile: str = os.path.normpath(os.path.join(DstSubDir, FileName))
                if not IsPathInsideDirectory(InTargetDir, DstFile):
                    raise TaskExecutionError(f"安全拦截：{InFormatTag} 解压包含非法越界文件：{FileName}")
                StagedFiles.append((os.path.join(WalkRoot, FileName), DstFile))

        ExtractedFiles: int = 0
        RenamedFiles: int = 0
        SkippedFiles: int = 0
        TotalStaged: int = len(StagedFiles)

        for Idx, (StagedFile, TargetEntryPath) in enumerate(StagedFiles, start=1):
            InContext.CheckCancelled()
            Decision: ConflictDecision = ResolveOutputConflict(
                InTargetPath=TargetEntryPath,
                InSourceName=InArchiveStem,
                InbIsDirectory=False,
                InConflictPolicy=InConflictPolicy,
                InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
            )
            if Decision.bShouldSkip:
                SkippedFiles += 1
                InProgressReporter(10 + int((Idx / max(1, TotalStaged)) * 90), os.path.basename(TargetEntryPath))
                continue
            if Decision.bWasRenamed:
                RenamedFiles += 1

            FinalEntryPath: str = Decision.FinalPath
            os.makedirs(ToWinLongPath(os.path.dirname(FinalEntryPath)), exist_ok=True)
            InContext.RunWithRetry(
                InAction=lambda InSrc=ToWinLongPath(StagedFile), InDst=ToWinLongPath(FinalEntryPath): os.replace(InSrc, InDst),
                InContextDesc=f"落盘解压 {InFormatTag} 文件 {InContext.FormatLogPath(FinalEntryPath)}",
            )
            ExtractedFiles += 1
            InProgressReporter(10 + int((Idx / max(1, TotalStaged)) * 90), os.path.basename(FinalEntryPath))

        return ExtractedFiles, RenamedFiles, SkippedFiles

    def _ExtractZipArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        with zipfile.ZipFile(ToWinLongPath(InArchivePath), "r") as ZipHandle:
            InfoList: List[zipfile.ZipInfo] = ZipHandle.infolist()
            TotalBytes: int = sum(Info.file_size for Info in InfoList if not Info.is_dir())

            if InbDryRun:
                FileCount: int = sum(1 for Info in InfoList if not Info.is_dir())
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 ZIP（共 {FileCount} 个文件）：{InContext.FormatLogPath(InArchivePath)} -> {InContext.FormatLogPath(InTargetDir)}",
                    InTargetDir,
                )

            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            ExtractedBytes: int = 0
            ExtractedFiles: int = 0
            RenamedFiles: int = 0
            SkippedFiles: int = 0

            for Info in InfoList:
                InContext.CheckCancelled()
                DecodedRelPath: str = _DecodeZipEntryName(Info)
                TargetEntryPath: str = os.path.normpath(os.path.join(InTargetDir, DecodedRelPath))
                if not IsPathInsideDirectory(InTargetDir, TargetEntryPath):
                    raise TaskExecutionError(f"安全拦截：压缩包包含非法越界路径：{DecodedRelPath}")

                if Info.is_dir():
                    os.makedirs(ToWinLongPath(TargetEntryPath), exist_ok=True)
                    continue

                Decision: ConflictDecision = ResolveOutputConflict(
                    InTargetPath=TargetEntryPath,
                    InSourceName=InArchiveStem,
                    InbIsDirectory=False,
                    InConflictPolicy=InConflictPolicy,
                    InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                )
                if Decision.bShouldSkip:
                    SkippedFiles += 1
                    ExtractedBytes += Info.file_size
                    Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                    InProgressReporter(Percent, os.path.basename(DecodedRelPath))
                    continue
                if Decision.bWasRenamed:
                    RenamedFiles += 1

                FinalEntryPath: str = Decision.FinalPath
                EntryDir: str = os.path.dirname(FinalEntryPath)
                os.makedirs(ToWinLongPath(EntryDir), exist_ok=True)
                TempPath: str = os.path.join(EntryDir, f".__tpfmgr_zip_{uuid.uuid4().hex}")
                LongTempPath: str = ToWinLongPath(TempPath)
                LongFinalEntryPath: str = ToWinLongPath(FinalEntryPath)

                try:
                    with ZipHandle.open(Info, "r") as SrcStream, open(LongTempPath, "wb") as DstStream:
                        while True:
                            InContext.CheckCancelled()
                            Chunk: bytes = SrcStream.read(InContext.CopyChunkSizeBytes)
                            if not Chunk:
                                break
                            DstStream.write(Chunk)
                            ExtractedBytes += len(Chunk)
                            Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                            InProgressReporter(Percent, os.path.basename(FinalEntryPath))
                    InContext.RunWithRetry(
                        InAction=lambda: os.replace(LongTempPath, LongFinalEntryPath),
                        InContextDesc=f"落盘解压文件 {InContext.FormatLogPath(FinalEntryPath)}",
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
                f"{InContext.FormatLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _ExtractTarArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        with tarfile.open(ToWinLongPath(InArchivePath), "r:*") as TarHandle:
            Members: List[tarfile.TarInfo] = TarHandle.getmembers()
            TotalBytes: int = sum(Member.size for Member in Members if Member.isfile())

            if InbDryRun:
                FileCount: int = sum(1 for Member in Members if Member.isfile())
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 TAR（共 {FileCount} 个文件）：{InContext.FormatLogPath(InArchivePath)} -> {InContext.FormatLogPath(InTargetDir)}",
                    InTargetDir,
                )

            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            ExtractedBytes: int = 0
            ExtractedFiles: int = 0
            RenamedFiles: int = 0
            SkippedFiles: int = 0

            for Member in Members:
                InContext.CheckCancelled()
                TargetEntryPath: str = os.path.normpath(os.path.join(InTargetDir, Member.name))
                if not IsPathInsideDirectory(InTargetDir, TargetEntryPath):
                    raise TaskExecutionError(f"安全拦截：TAR 包含非法越界路径：{Member.name}")

                if Member.isdir():
                    os.makedirs(ToWinLongPath(TargetEntryPath), exist_ok=True)
                    continue
                if not Member.isfile():
                    continue

                Decision: ConflictDecision = ResolveOutputConflict(
                    InTargetPath=TargetEntryPath,
                    InSourceName=InArchiveStem,
                    InbIsDirectory=False,
                    InConflictPolicy=InConflictPolicy,
                    InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                )
                if Decision.bShouldSkip:
                    SkippedFiles += 1
                    ExtractedBytes += Member.size
                    Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                    InProgressReporter(Percent, os.path.basename(Member.name))
                    continue
                if Decision.bWasRenamed:
                    RenamedFiles += 1

                FinalEntryPath: str = Decision.FinalPath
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
                            InContext.CheckCancelled()
                            Chunk: bytes = SrcStream.read(InContext.CopyChunkSizeBytes)
                            if not Chunk:
                                break
                            DstStream.write(Chunk)
                            ExtractedBytes += len(Chunk)
                            Percent = 100 if TotalBytes == 0 else int((ExtractedBytes / TotalBytes) * 100)
                            InProgressReporter(Percent, os.path.basename(FinalEntryPath))
                    InContext.RunWithRetry(
                        InAction=lambda: os.replace(LongTempPath, LongFinalEntryPath),
                        InContextDesc=f"落盘解压文件 {InContext.FormatLogPath(FinalEntryPath)}",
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
                f"{InContext.FormatLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _Extract7zArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        with py7zr.SevenZipFile(ToWinLongPath(InArchivePath), mode="r") as ArchiveHandle:
            FileInfos = ArchiveHandle.list()
            for Info in FileInfos:
                CandidatePath: str = os.path.normpath(os.path.join(InTargetDir, Info.filename))
                if not IsPathInsideDirectory(InTargetDir, CandidatePath):
                    raise TaskExecutionError(f"安全拦截：7z 包含非法越界路径：{Info.filename}")

            FileCount: int = sum(1 for Info in FileInfos if not Info.is_directory)
            if InbDryRun:
                InProgressReporter(100, os.path.basename(InArchivePath))
                return (
                    ETaskStatus.DryRun,
                    f"[预览] 将解压 7z（共 {FileCount} 个文件）：{InContext.FormatLogPath(InArchivePath)} -> {InContext.FormatLogPath(InTargetDir)}",
                    InTargetDir,
                )

            InContext.CheckCancelled()
            os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
            StagingDir: str = os.path.join(InTargetDir, f".__tpfmgr_7z_{uuid.uuid4().hex}")
            LongStagingDir: str = ToWinLongPath(StagingDir)
            os.makedirs(LongStagingDir, exist_ok=True)

            try:
                InProgressReporter(10, os.path.basename(InArchivePath))
                ArchiveHandle.extractall(path=LongStagingDir)
                InContext.CheckCancelled()
                ExtractedFiles, RenamedFiles, SkippedFiles = self._MoveStagedFilesWithConflictPolicy(
                    StagingDir, InTargetDir, InArchiveStem, InConflictPolicy, InContext, InProgressReporter, "7z"
                )
            finally:
                if os.path.exists(LongStagingDir):
                    shutil.rmtree(LongStagingDir, ignore_errors=True)

            InProgressReporter(100, os.path.basename(InArchivePath))
            FinalStatus: ETaskStatus = ETaskStatus.SuccessRenamed if RenamedFiles > 0 else ETaskStatus.Success
            Detail: str = (
                f"7z 解压完成（解压 {ExtractedFiles} 个，重命名 {RenamedFiles} 个，跳过 {SkippedFiles} 个）："
                f"{InContext.FormatLogPath(InTargetDir)}"
            )
            return FinalStatus, Detail, InTargetDir

    def _ExtractRarArchive(
        self,
        InArchivePath: str,
        InArchiveStem: str,
        InTargetDir: str,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
        InProgressReporter: Callable[[int, str], None],
    ) -> Tuple[ETaskStatus, str, str]:
        """
        Description:
            解压 RAR4/RAR5 归档：优先使用 Windows 内置 tar.exe（bsdtar/libarchive）零依赖解压，
            若失败（如加密包或未内置 bsdtar）则自动回退探测本机 UnRAR.exe / 7z.exe / Bandizip.exe。
            全部先解至临时 Staging 目录再做 Zip Slip 校验与统一冲突原子落盘。
        Arguments:
            InArchivePath - Supplies: str，源 RAR 文件路径。
            InArchiveStem - Supplies: str，去后缀后的压缩包主名（用于冲突重命名 _from_ 标记）。
            InTargetDir - Supplies: str，目标解压根目录。
            InConflictPolicy - Supplies: EConflictPolicy，目标已存在时的冲突策略。
            InbDryRun - Supplies: bool，是否仅预览。
            InContext - Supplies: TaskExecutionContext，共享执行上下文。
            InProgressReporter - Supplies: Callable[[int, str], None]，进度回调。
        Return:
            Tuple[ETaskStatus, str, str]，(最终状态, 解压统计明细, 实际解压根目录)。
        Environment:
            依赖 Windows 内置 tar.exe (bsdtar) 或本机已安装的 UnRAR / 7-Zip / Bandizip CLI。
        """
        TarExe: str = _FindExecutable(("bsdtar", "tar"))
        UnrarExe: str = _FindExecutable(
            ("unrar", "UnRAR"),
            (r"C:\Program Files\WinRAR\UnRAR.exe", r"C:\Program Files (x86)\WinRAR\UnRAR.exe"),
        )
        SevenZExe: str = _FindExecutable(
            ("7z", "7za"),
            (r"C:\Program Files\7-Zip\7z.exe", r"C:\Program Files (x86)\7-Zip\7z.exe"),
        )
        BandizipExe: str = _FindExecutable(
            ("Bandizip", "bc"),
            (r"C:\Program Files\Bandizip\Bandizip.exe", r"D:\Program\Bandizip\Bandizip.EXE"),
        )

        # DryRun 预览优先通过 tar -tf 读取清单并做路径越界检查
        if InbDryRun:
            EntryCountDesc: str = "未知文件数"
            if TarExe:
                ListProc = subprocess.run(
                    [TarExe, "-tf", InArchivePath],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    creationflags=_SubprocessCreationFlags(),
                )
                if ListProc.returncode == 0:
                    Lines = [L.strip() for L in ListProc.stdout.splitlines() if L.strip()]
                    for RelEntry in Lines:
                        Candidate = os.path.normpath(os.path.join(InTargetDir, RelEntry))
                        if not IsPathInsideDirectory(InTargetDir, Candidate):
                            raise TaskExecutionError(f"安全拦截：RAR 包含非法越界路径：{RelEntry}")
                    FileCnt = sum(1 for L in Lines if not L.endswith(("/", "\\")))
                    EntryCountDesc = f"共 {FileCnt} 个文件"
            InProgressReporter(100, os.path.basename(InArchivePath))
            return (
                ETaskStatus.DryRun,
                f"[预览] 将解压 RAR（{EntryCountDesc}）：{InContext.FormatLogPath(InArchivePath)} -> {InContext.FormatLogPath(InTargetDir)}",
                InTargetDir,
            )

        InContext.CheckCancelled()
        os.makedirs(ToWinLongPath(InTargetDir), exist_ok=True)
        StagingDir: str = os.path.join(InTargetDir, f".__tpfmgr_rar_{uuid.uuid4().hex}")
        LongStagingDir: str = ToWinLongPath(StagingDir)
        os.makedirs(LongStagingDir, exist_ok=True)

        # 按优先级组装可用后端命令列表
        Backends: List[Tuple[str, List[str]]] = []
        if TarExe:
            Backends.append(("bsdtar", [TarExe, "-xf", InArchivePath, "-C", StagingDir]))
        if UnrarExe:
            Backends.append(("UnRAR", [UnrarExe, "x", "-o+", "-y", "-p-", InArchivePath, StagingDir + os.sep]))
        if SevenZExe:
            Backends.append(("7-Zip", [SevenZExe, "x", "-y", "-p", f"-o{StagingDir}", InArchivePath]))
        if BandizipExe:
            Backends.append(("Bandizip", [BandizipExe, "x", "-y", f"-o:{StagingDir}", InArchivePath]))

        if not Backends:
            shutil.rmtree(LongStagingDir, ignore_errors=True)
            raise TaskExecutionError("当前系统未检测到可用的 RAR 解压后端（tar/bsdtar、UnRAR、7z 或 Bandizip）。")

        try:
            InProgressReporter(10, os.path.basename(InArchivePath))
            BackendErrors: List[str] = []
            bExtractedOk: bool = False
            UsedBackend: str = ""

            for BackendName, CmdArgs in Backends:
                InContext.CheckCancelled()
                # 清理上一个失败后端可能残留的半成品
                for RemEntry in os.listdir(LongStagingDir):
                    RemPath = os.path.join(LongStagingDir, RemEntry)
                    if os.path.isdir(RemPath):
                        shutil.rmtree(RemPath, ignore_errors=True)
                    else:
                        try:
                            os.remove(RemPath)
                        except OSError:
                            pass
                Proc = subprocess.run(
                    CmdArgs,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    creationflags=_SubprocessCreationFlags(),
                )
                if Proc.returncode == 0:
                    bExtractedOk = True
                    UsedBackend = BackendName
                    break
                ErrDetail: str = (Proc.stderr or Proc.stdout or "").strip()
                BackendErrors.append(f"{BackendName}(退出码{Proc.returncode}): {ErrDetail[:160]}")

            if not bExtractedOk:
                raise TaskExecutionError(
                    f"RAR 解压失败（可能为加密压缩包或文件损坏）：{' | '.join(BackendErrors)}"
                )

            InContext.CheckCancelled()
            ExtractedFiles, RenamedFiles, SkippedFiles = self._MoveStagedFilesWithConflictPolicy(
                StagingDir, InTargetDir, InArchiveStem, InConflictPolicy, InContext, InProgressReporter, "RAR"
            )
        finally:
            if os.path.exists(LongStagingDir):
                shutil.rmtree(LongStagingDir, ignore_errors=True)

        InProgressReporter(100, os.path.basename(InArchivePath))
        FinalStatus: ETaskStatus = ETaskStatus.SuccessRenamed if RenamedFiles > 0 else ETaskStatus.Success
        Detail: str = (
            f"RAR 解压完成[{UsedBackend}]（解压 {ExtractedFiles} 个，重命名 {RenamedFiles} 个，跳过 {SkippedFiles} 个）："
            f"{InContext.FormatLogPath(InTargetDir)}"
        )
        return FinalStatus, Detail, InTargetDir
