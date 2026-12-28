# -*- coding: utf-8 -*-
"""物理文件系统目录扫描服务（负责 os.scandir / stat I/O 与单活跃树缓存管理）。"""

import os
import threading
from typing import Optional, Tuple

from src.Core.FsTreeModel import FsItemNode, FsTreeOperations


kMaxRecursiveScanDepth: int = 99999  # 深度扫描允许的最大递归层数保护上限


class FileSystemScanService:
    """高性能物理目录递归扫描服务，仅缓存当前活跃单棵目录树防止内存泄漏并支持取消信号。"""

    def __init__(self) -> None:
        self._CacheLock: threading.Lock = threading.Lock()
        self._CachedRootPath: str = ""
        self._CachedRootNode: Optional[FsItemNode] = None
        self._bCachedHasFileSize: bool = False

    @property
    def bCachedHasFileSize(self) -> bool:
        with self._CacheLock:
            return self._bCachedHasFileSize

    def ClearCache(self) -> None:
        """显式释放当前活跃目录树缓存。"""
        with self._CacheLock:
            self._CachedRootPath = ""
            self._CachedRootNode = None
            self._bCachedHasFileSize = False

    def ScanDirectory(
        self,
        InTargetDir: str,
        InOptForceRescan: bool = False,
        InOptDeepScan: bool = True,
        InOptCollectFileSize: bool = True,
        InOptCancelEvent: Optional[threading.Event] = None,
    ) -> Tuple[bool, Optional[FsItemNode], str]:
        """
        Description:
            扫描本地物理目录并构建内存节点树，按需复用当前活跃缓存子树减少重复磁盘 I/O。
            浅扫描仅遍历第 0 层直属项以防大目录卡顿；不采集文件大小时跳过 stat 系统调用提速。
            支持通过 InOptCancelEvent 提前中断大目录遍历，内部捕获无权限目录异常不向外抛出。
        Arguments:
            InTargetDir - Supplies: str，待扫描的目标目录路径。
            InOptForceRescan - Optionally supplies: bool，是否忽略内存缓存强制重扫磁盘。
            InOptDeepScan - Optionally supplies: bool，是否递归扫描所有子目录。
            InOptCollectFileSize - Optionally supplies: bool，是否通过 stat 读取每个文件字节数。
            InOptCancelEvent - Optionally supplies: Optional[threading.Event]，置位时提前终止扫描。
        Return:
            Tuple[bool, Optional[FsItemNode], str]，(是否成功, 树根节点或 None, 失败或取消原因)。
        Environment:
            可在后台工作线程安全调用；内部对活跃缓存读写加互斥锁保护。
        """
        # 规范化输入路径并校验物理目录存在性
        CleanInput: str = InTargetDir.strip()
        if not CleanInput:
            return False, None, "路径不能为空"

        NormTargetDir: str = os.path.normpath(os.path.abspath(CleanInput))
        if not os.path.isdir(NormTargetDir):
            return False, None, f"路径不存在或不是文件夹：{NormTargetDir}"

        # 命中有效深度缓存时直接复用原树或剪枝子树
        with self._CacheLock:
            bCacheValidForSize: bool = (not InOptCollectFileSize) or self._bCachedHasFileSize
            if (
                not InOptForceRescan
                and InOptDeepScan
                and bCacheValidForSize
                and self._CachedRootNode is not None
            ):
                if NormTargetDir == self._CachedRootPath:
                    return True, self._CachedRootNode, ""
                if NormTargetDir.startswith(self._CachedRootPath + os.sep):
                    SubRoot: Optional[FsItemNode] = FsTreeOperations.FindSubNode(
                        self._CachedRootNode, NormTargetDir
                    )
                    if SubRoot is not None:
                        return True, SubRoot, ""

        # 构建虚拟根节点、执行物理磁盘遍历并调用 Core 层汇总目录统计指标
        NewRootNode: FsItemNode = FsItemNode(
            Name=os.path.basename(NormTargetDir) or NormTargetDir,
            FullPath=NormTargetDir,
            RelPath="",
            bIsDir=True,
            Depth=-1,
            Parent=None,
        )

        MaxAllowedDepth: int = kMaxRecursiveScanDepth if InOptDeepScan else 0
        bWasCancelled: bool = self._RecursiveScan(
            InDirPath=NormTargetDir,
            InOutParentNode=NewRootNode,
            InDepth=0,
            InMaxAllowedDepth=MaxAllowedDepth,
            InbCollectFileSize=InOptCollectFileSize,
            InOptCancelEvent=InOptCancelEvent,
        )
        if bWasCancelled:
            return False, None, "扫描已取消"

        FsTreeOperations.AggregateNodeMetrics(NewRootNode)

        # 仅保留单棵最新深度扫描结果，切目录自动替换释放旧树内存
        if InOptDeepScan:
            with self._CacheLock:
                self._CachedRootPath = NormTargetDir
                self._CachedRootNode = NewRootNode
                self._bCachedHasFileSize = InOptCollectFileSize

        return True, NewRootNode, ""

    def _RecursiveScan(
        self,
        InDirPath: str,
        InOutParentNode: FsItemNode,
        InDepth: int,
        InMaxAllowedDepth: int,
        InbCollectFileSize: bool,
        InOptCancelEvent: Optional[threading.Event] = None,
    ) -> bool:
        """基于 os.scandir 递归构建节点树，返回是否因取消事件提前中断。"""
        if InOptCancelEvent is not None and InOptCancelEvent.is_set():
            return True

        try:
            with os.scandir(InDirPath) as Entries:
                ParentRel: str = InOutParentNode.RelPath
                for Entry in Entries:
                    if InOptCancelEvent is not None and InOptCancelEvent.is_set():
                        return True
                    try:
                        bIsDir: bool = Entry.is_dir(follow_symlinks=False)
                        EntryFullPath: str = Entry.path
                        EntryRelPath: str = (
                            Entry.name if not ParentRel else os.path.join(ParentRel, Entry.name)
                        )

                        ChildNode: FsItemNode = FsItemNode(
                            Name=Entry.name,
                            FullPath=EntryFullPath,
                            RelPath=EntryRelPath,
                            bIsDir=bIsDir,
                            Depth=InDepth,
                            Parent=InOutParentNode,
                        )

                        if not bIsDir:
                            if InbCollectFileSize:
                                try:
                                    ChildNode.FileSizeBytes = Entry.stat(follow_symlinks=False).st_size
                                except (OSError, PermissionError):
                                    ChildNode.FileSizeBytes = 0
                        elif InDepth < InMaxAllowedDepth:
                            bSubCancelled: bool = self._RecursiveScan(
                                InDirPath=EntryFullPath,
                                InOutParentNode=ChildNode,
                                InDepth=InDepth + 1,
                                InMaxAllowedDepth=InMaxAllowedDepth,
                                InbCollectFileSize=InbCollectFileSize,
                                InOptCancelEvent=InOptCancelEvent,
                            )
                            if bSubCancelled:
                                return True

                        InOutParentNode.Children.append(ChildNode)
                    except (OSError, PermissionError):
                        continue
        except (OSError, PermissionError):
            pass
        return False
