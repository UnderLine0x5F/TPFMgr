# -*- coding: utf-8 -*-
"""TPFMgr 项目异常体系定义。"""


class TpfMgrError(Exception):
    """TPFMgr 项目基础异常类。"""


class PathValidationError(TpfMgrError):
    """路径参数非法或不符合约定规则时抛出。"""


class ExcelFormatError(TpfMgrError):
    """Excel 文件无法读取或表头格式不匹配时抛出。"""


class TaskExecutionError(TpfMgrError):
    """单条文件操作任务执行失败时抛出。"""


class TaskCancelledError(TpfMgrError):
    """用户主动触发立刻停止时抛出，用于快速中断流式任务。"""
