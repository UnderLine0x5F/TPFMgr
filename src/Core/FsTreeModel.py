# -*- coding: utf-8 -*-
"""目录遍历纯内存节点树数据结构与树形运算核心模块（零物理磁盘 I/O 依赖）。"""

from dataclasses import dataclass, field
import os
from typing import List, Optional, Tuple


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


class FsTreeOperations:
    """目录节点树的纯内存汇总、子树查找、深度计算与平铺树形生成算法。"""

    @classmethod
    def AggregateNodeMetrics(cls, InOutNode: FsItemNode) -> Tuple[int, int, int]:
        """后序遍历汇总目录总字节数、递归文件数与递归子目录数。"""
        if not InOutNode.bIsDir:
            return InOutNode.FileSizeBytes, 1, 0

        TotalBytes: int = 0
        TotalFiles: int = 0
        TotalDirs: int = 0
        InOutNode.DirectFileCount = 0
        InOutNode.DirectDirCount = 0

        for Child in InOutNode.Children:
            if not Child.bIsDir:
                InOutNode.DirectFileCount += 1
                TotalFiles += 1
                TotalBytes += Child.FileSizeBytes
            else:
                InOutNode.DirectDirCount += 1
                TotalDirs += 1
                SubBytes, SubFiles, SubDirs = cls.AggregateNodeMetrics(Child)
                TotalBytes += SubBytes
                TotalFiles += SubFiles
                TotalDirs += SubDirs

        InOutNode.FileSizeBytes = TotalBytes
        InOutNode.RecursiveFileCount = TotalFiles
        InOutNode.RecursiveDirCount = TotalDirs
        return TotalBytes, TotalFiles, TotalDirs

    @classmethod
    def FindSubNode(cls, InCurrentNode: FsItemNode, InTargetFullPath: str) -> Optional[FsItemNode]:
        """在已缓存树中剪枝查找绝对路径完全匹配的子树节点。"""
        if InCurrentNode.FullPath == InTargetFullPath:
            return InCurrentNode

        for Child in InCurrentNode.Children:
            if InTargetFullPath == Child.FullPath or InTargetFullPath.startswith(Child.FullPath + os.sep):
                Found: Optional[FsItemNode] = cls.FindSubNode(Child, InTargetFullPath)
                if Found is not None:
                    return Found
        return None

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
