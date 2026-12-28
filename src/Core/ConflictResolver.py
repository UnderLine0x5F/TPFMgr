# -*- coding: utf-8 -*-
"""统一“已有文件（覆盖/重命名/跳过）”冲突决策核心模块（纯逻辑，零磁盘 I/O 依赖）。"""

from dataclasses import dataclass
from typing import Callable

from src.Core.Constants import EConflictPolicy, ETaskStatus
from src.Core.PathResolver import PathResolver


@dataclass(frozen=True)
class ConflictDecision:
    """单次目标路径冲突判定结果。"""

    FinalPath: str
    bTargetExisted: bool
    bShouldSkip: bool
    bWasRenamed: bool
    SuccessStatus: ETaskStatus
    DetailTag: str


def ResolveOutputConflict(
    InTargetPath: str,
    InSourceName: str,
    InbIsDirectory: bool,
    InConflictPolicy: EConflictPolicy,
    InExistsChecker: Callable[[str], bool],
) -> ConflictDecision:
    """
    Description:
        统一处理批量复制、批量解压、PDF 合并与表格合并的“已有文件”冲突策略：
        - 目标不存在：直接写入原目标路径，状态为“成功”；
        - 目标已存在 + 跳过：标记 bShouldSkip=True；
        - 目标已存在 + 重命名：按 _from_{来源主名} / _index_{i} 规则生成新路径，状态为“成功但重命名”；
        - 目标已存在 + 覆盖：保留原目标路径覆盖写入，状态为“成功”。
    Arguments:
        InTargetPath - Supplies: str，计划输出的目标文件或目录路径。
        InSourceName - Supplies: str，用于拼接 _from_ 标记的来源名称（多文件合并时传首个源文件名）。
        InbIsDirectory - Supplies: bool，目标是否为目录（目录不切分扩展名）。
        InConflictPolicy - Supplies: EConflictPolicy，当前选择的冲突策略枚举。
        InExistsChecker - Supplies: Callable[[str], bool]，判断候选路径是否已存在的回调。
    Return:
        ConflictDecision，包含最终路径、是否跳过、是否重命名及标准日志状态与说明标签。
    Environment: None
    """
    if not InExistsChecker(InTargetPath):
        return ConflictDecision(
            FinalPath=InTargetPath,
            bTargetExisted=False,
            bShouldSkip=False,
            bWasRenamed=False,
            SuccessStatus=ETaskStatus.Success,
            DetailTag="",
        )

    if InConflictPolicy == EConflictPolicy.Skip:
        return ConflictDecision(
            FinalPath=InTargetPath,
            bTargetExisted=True,
            bShouldSkip=True,
            bWasRenamed=False,
            SuccessStatus=ETaskStatus.Skipped,
            DetailTag="目标已存在，按策略跳过",
        )

    if InConflictPolicy == EConflictPolicy.Rename:
        RenamedPath: str = PathResolver.BuildConflictRenamedPath(
            InTargetPath=InTargetPath,
            InSourceName=InSourceName,
            InbIsDirectory=InbIsDirectory,
            InExistsChecker=InExistsChecker,
        )
        return ConflictDecision(
            FinalPath=RenamedPath,
            bTargetExisted=True,
            bShouldSkip=False,
            bWasRenamed=True,
            SuccessStatus=ETaskStatus.SuccessRenamed,
            DetailTag="目标冲突已重命名",
        )

    return ConflictDecision(
        FinalPath=InTargetPath,
        bTargetExisted=True,
        bShouldSkip=False,
        bWasRenamed=False,
        SuccessStatus=ETaskStatus.Success,
        DetailTag="目标已存在，已覆盖",
    )
