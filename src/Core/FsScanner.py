# -*- coding: utf-8 -*-
"""目录遍历扫描、内存树缓存与平铺树形分支生成核心模块。"""

from dataclasses import dataclass, field
import os
from typing import Dict, List, Optional, Tuple


kMaxRecursiveScanDepth: int = 99999  # 深度扫描允许的最大递归层数保护上限


@dataclass
class FsItemNode:
    """内存目录树中的单个文件或文件夹节点。"""

    Name: str
    FullPath: str
    RelPath: str
    bIsDir: bool
    Depth: int
    Parent: Optional["FsItemNode"] = None
    FileSizeBytes: int = 0
    DirectFileCount: int = 0
    DirectDirCount: int = 0
    RecursiveFileCount: int = 0
    RecursiveDirCount: int = 0
    Children: List["FsItemNode"] = field(default_factory=list)


class FsScanner:
    """高性能物理目录递归扫描与内存树缓存管理器。

    设计说明：
    - 切换目录时支持仅扫第 0 层（浅扫描），避免误选巨型根目录时界面卡死。
    - 仅当用户请求统计文件大小时才执行 stat 系统调用，提升纯结构遍历速度。
    - 已深度缓存的目录树支持任意子目录的剪枝复用，减少重复磁盘 I/O。
    """

    def __init__(self) -> None:
        self._CachedRootPath: str = ""
        self._CachedRootNode: Optional[FsItemNode] = None
        self._bCachedHasFileSize: bool = False
        self._RootCacheMap: Dict[str, FsItemNode] = {}

    @property
    def bCachedHasFileSize(self) -> bool:
        return self._bCachedHasFileSize

    def ScanDirectory(
        self,
        InTargetDir: str,
        InOptForceRescan: bool = False,
        InOptDeepScan: bool = True,
        InOptCollectFileSize: bool = True,
    ) -> Tuple[bool, Optional[FsItemNode], str]:
        """
        Description:
            扫描本地物理目录并构建内存节点树，按需复用已缓存的子树避免重复磁盘 I/O。
            浅扫描仅遍历第 0 层直属项以防大目录卡顿；不采集文件大小时跳过 stat 系统调用提速。
            内部捕获无权限目录异常，不向外抛出文件系统异常。
        Arguments:
            InTargetDir - Supplies: str，待扫描的目标目录路径。
            InOptForceRescan - Optionally supplies: bool，是否忽略内存缓存强制重扫磁盘。
            InOptDeepScan - Optionally supplies: bool，是否递归扫描所有子目录。
            InOptCollectFileSize - Optionally supplies: bool，是否通过 stat 读取每个文件字节数。
        Return:
            Tuple[bool, Optional[FsItemNode], str]，(是否成功, 树根节点或 None, 失败原因)。
        Environment:
            非线程安全，单实例仅由单个调用方（通常为主界面线程）串行调用。
        """
        # 规范化输入路径并校验物理目录存在性
        CleanInput: str = InTargetDir.strip()
        if not CleanInput:
            return False, None, "路径不能为空"

        NormTargetDir: str = os.path.normpath(os.path.abspath(CleanInput))
        if not os.path.isdir(NormTargetDir):
            return False, None, f"路径不存在或不是文件夹：{NormTargetDir}"

        # 命中有效深度缓存时直接复用原树或剪枝子树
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
                SubRoot: Optional[FsItemNode] = self._FindSubNode(self._CachedRootNode, NormTargetDir)
                if SubRoot is not None:
                    return True, SubRoot, ""

        # 构建虚拟根节点、执行磁盘遍历并后序汇总目录统计指标
        NewRootNode: FsItemNode = FsItemNode(
            Name=os.path.basename(NormTargetDir) or NormTargetDir,
            FullPath=NormTargetDir,
            RelPath="",
            bIsDir=True,
            Depth=-1,
            Parent=None,
        )

        MaxAllowedDepth: int = kMaxRecursiveScanDepth if InOptDeepScan else 0
        self._RecursiveScan(
            InDirPath=NormTargetDir,
            InOutParentNode=NewRootNode,
            InDepth=0,
            InMaxAllowedDepth=MaxAllowedDepth,
            InbCollectFileSize=InOptCollectFileSize,
        )
        self._AggregateNodeMetrics(NewRootNode)

        # 仅深度扫描结果写入全量缓存
        if InOptDeepScan:
            self._CachedRootPath = NormTargetDir
            self._CachedRootNode = NewRootNode
            self._bCachedHasFileSize = InOptCollectFileSize
            self._RootCacheMap[NormTargetDir] = NewRootNode

        return True, NewRootNode, ""

    def _FindSubNode(self, InCurrentNode: FsItemNode, InTargetFullPath: str) -> Optional[FsItemNode]:
        """在已缓存树中剪枝查找绝对路径完全匹配的子树节点。"""
        if InCurrentNode.FullPath == InTargetFullPath:
            return InCurrentNode

        for Child in InCurrentNode.Children:
            if InTargetFullPath == Child.FullPath or InTargetFullPath.startswith(Child.FullPath + os.sep):
                Found: Optional[FsItemNode] = self._FindSubNode(Child, InTargetFullPath)
                if Found is not None:
                    return Found
        return None

    def _RecursiveScan(
        self,
        InDirPath: str,
        InOutParentNode: FsItemNode,
        InDepth: int,
        InMaxAllowedDepth: int,
        InbCollectFileSize: bool,
    ) -> None:
        """基于 os.scandir 递归构建节点树，直接由父级相对路径拼接避免高频 os.path.relpath 开销。"""
        try:
            with os.scandir(InDirPath) as Entries:
                ParentRel: str = InOutParentNode.RelPath
                for Entry in Entries:
                    try:
                        bIsDir: bool = Entry.is_dir(follow_symlinks=False)
                        EntryFullPath: str = Entry.path
                        EntryRelPath: str = Entry.name if not ParentRel else os.path.join(ParentRel, Entry.name)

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
                            self._RecursiveScan(
                                InDirPath=EntryFullPath,
                                InOutParentNode=ChildNode,
                                InDepth=InDepth + 1,
                                InMaxAllowedDepth=InMaxAllowedDepth,
                                InbCollectFileSize=InbCollectFileSize,
                            )

                        InOutParentNode.Children.append(ChildNode)
                    except (OSError, PermissionError):
                        continue
        except (OSError, PermissionError):
            pass

    def _AggregateNodeMetrics(self, InOutNode: FsItemNode) -> Tuple[int, int, int]:
        """后序遍历汇总目录总字节数、递归文件数与递归子目录数。"""
        if not InOutNode.bIsDir:
            return InOutNode.FileSizeBytes, 1, 0

        TotalBytes: int = 0
        TotalFiles: int = 0
        TotalDirs: int = 0

        for Child in InOutNode.Children:
            if not Child.bIsDir:
                InOutNode.DirectFileCount += 1
                TotalFiles += 1
                TotalBytes += Child.FileSizeBytes
            else:
                InOutNode.DirectDirCount += 1
                TotalDirs += 1
                SubBytes, SubFiles, SubDirs = self._AggregateNodeMetrics(Child)
                TotalBytes += SubBytes
                TotalFiles += SubFiles
                TotalDirs += SubDirs

        InOutNode.FileSizeBytes = TotalBytes
        InOutNode.RecursiveFileCount = TotalFiles
        InOutNode.RecursiveDirCount = TotalDirs
        return TotalBytes, TotalFiles, TotalDirs

    @staticmethod
    def CalculateMaxDepth(InRootNode: FsItemNode) -> int:
        """计算目录树中实际存在的最大相对深度（直属子项为 0）。"""
        if not InRootNode.Children:
            return 0

        MaxDepthVal: int = 0

        def _Walk(InNode: FsItemNode) -> None:
            nonlocal MaxDepthVal
            for Sub in InNode.Children:
                if Sub.Depth > MaxDepthVal:
                    MaxDepthVal = Sub.Depth
                if Sub.bIsDir:
                    _Walk(Sub)

        _Walk(InRootNode)
        return MaxDepthVal

    @staticmethod
    def GenerateFlattenedList(
        InRootNode: FsItemNode,
        InMaxAllowedDepth: int,
        InOptStatType: str = "ALL",
        InOptSortKey: str = "以文件名称正序",
    ) -> List[Tuple[FsItemNode, str, str]]:
        """
        Description:
            按指定排序键对每层同级子项排序、施加最大深度上限与文件/文件夹类型过滤，
            并生成携带树形分支字符（┣、┗、┃）及 TAB 缩进前缀的平铺结果列表。
        Arguments:
            InRootNode - Supplies: FsItemNode，已扫描完成的目录树根节点。
            InMaxAllowedDepth - Supplies: int，允许展开的最大深度（直属子项为 0）。
            InOptStatType - Optionally supplies: str，过滤类型（'ALL'、'仅文件' 或 '仅文件夹'）。
            InOptSortKey - Optionally supplies: str，排序维度与升降序描述文本。
        Return:
            List[Tuple[FsItemNode, str, str]]，每项为 (节点对象, 树形文本分支前缀, 纯 TAB 缩进前缀)。
        Environment: None
        """
        ResultList: List[Tuple[FsItemNode, str, str]] = []

        def _SortChildren(InChildren: List[FsItemNode]) -> List[FsItemNode]:
            bReverse: bool = "倒序" in InOptSortKey
            if "文件大小" in InOptSortKey:
                return sorted(InChildren, key=lambda InNode: InNode.FileSizeBytes, reverse=bReverse)
            if "文件数" in InOptSortKey:
                return sorted(
                    InChildren,
                    key=lambda InNode: (InNode.RecursiveFileCount + InNode.RecursiveDirCount),
                    reverse=bReverse,
                )
            return sorted(InChildren, key=lambda InNode: InNode.Name.lower(), reverse=bReverse)

        def _Traverse(InCurrent: FsItemNode, InAncestorsLastFlags: List[bool]) -> None:
            SortedChildren: List[FsItemNode] = _SortChildren(InCurrent.Children)
            TotalChildren: int = len(SortedChildren)

            for Idx, Child in enumerate(SortedChildren):
                if Child.Depth > InMaxAllowedDepth:
                    continue

                bIsLastChild: bool = Idx == TotalChildren - 1
                TextPrefix: str = ""
                TabPrefix: str = "\t" * Child.Depth

                if Child.Depth > 0:
                    for AncestorIdx, bAncestorIsLast in enumerate(InAncestorsLastFlags):
                        if AncestorIdx == 0:
                            continue
                        TextPrefix += "  " if bAncestorIsLast else "┃ "
                    TextPrefix += "┗" if bIsLastChild else "┣"

                bShouldInclude: bool = True
                if InOptStatType == "仅文件" and Child.bIsDir:
                    bShouldInclude = False
                elif InOptStatType == "仅文件夹" and not Child.bIsDir:
                    bShouldInclude = False

                if bShouldInclude:
                    ResultList.append((Child, TextPrefix, TabPrefix))

                if Child.bIsDir and Child.Depth < InMaxAllowedDepth:
                    _Traverse(Child, InAncestorsLastFlags + [bIsLastChild])

        _Traverse(InRootNode, [])
        return ResultList
