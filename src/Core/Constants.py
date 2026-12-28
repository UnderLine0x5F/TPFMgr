# -*- coding: utf-8 -*-
"""TPFMgr 核心常量与枚举定义模块。"""

from enum import Enum
from typing import Dict, Tuple


class EFunctionType(str, Enum):
    """支持的功能类型枚举。"""

    BatchCopy = "批量复制"
    BatchDelete = "批量删除"
    BatchExtract = "批量解压"
    BatchCompress = "批量压缩"
    PdfMerge = "PDF合并"
    TableMerge = "表格合并"


class ETableReviewStatus(str, Enum):
    """表格合并识别快照的单张工作表审批状态枚举。"""

    Pending = "待审批"
    Approved = "已审批"
    Executed = "已执行"
    Excluded = "剔除"


class EConflictPolicy(str, Enum):
    """目标已存在时的冲突处理策略枚举。"""

    Overwrite = "覆盖"
    Rename = "重命名"
    Skip = "跳过"


class ETaskStatus(str, Enum):
    """单条任务的生命周期状态枚举。"""

    Pending = "待执行"
    Invalid = "参数错误"
    Running = "执行中"
    Success = "成功"
    SuccessRenamed = "成功但重命名"
    Skipped = "已跳过"
    DryRun = "预览通过"
    Failed = "失败"
    Cancelled = "已取消"


class ELogLevel(str, Enum):
    """明细日志级别枚举。"""

    Info = "INFO"
    Warn = "WARN"
    Error = "ERROR"


# 应用元信息
kAppName: str = "TPFMgr"
kAppVersion: str = "1.0.0"

# 目录与配置文件名称常量
kTemplateDirName: str = "template"
kLogsDirName: str = "logs"
kMergeReviewDirName: str = "merge_reviews"
kMergeSnapshotSuffix: str = ".tpfmerge"
kSettingsFileName: str = "setting.json"
kAppRuntimeLogFileName: str = "tpfmgr_runtime.log"

# 可由用户配置覆盖的默认运行参数（持久化于 setting.json）
kDefaultCopyChunkSizeKB: int = 1024  # 单次分块复制/解压大小默认 1024 KB (1MB)
kCopyChunkSizeBytes: int = kDefaultCopyChunkSizeKB * 1024
kFileRetryMaxCount: int = 2  # 遇到短暂文件锁冲突时的最大重试次数
kFileRetryDelaySec: float = 0.25  # 重试间隔秒数
kDefaultLogFileMaxMB: int = 5  # 运行日志文件轮转阈值默认 5 MB
kLogFileMaxBytes: int = kDefaultLogFileMaxMB * 1024 * 1024
kLogFileBackupCount: int = 3  # 运行日志保留历史份数
kUiMaxLogLines: int = 5000  # 界面日志区最大保留行数，防止大批量任务撑爆内存
kWinLongPathThreshold: int = 260  # Windows 传统 MAX_PATH 阈值，超过该长度视为超长路径

# 支持的压缩包后缀（按长度降序，确保优先匹配 .tar.gz 等双后缀）
kSupportedArchiveSuffixes: Tuple[str, ...] = (
    ".tar.gz",
    ".tar.bz2",
    ".tar.xz",
    ".tgz",
    ".tbz2",
    ".txz",
    ".tar",
    ".zip",
    ".7z",
    ".rar",
)

# 各功能对应的 Excel 模板标准表头定义
kFunctionHeadersMap: Dict[EFunctionType, Tuple[str, ...]] = {
    EFunctionType.BatchCopy: ("原路径", "原文件", "保存路径", "保存文件"),
    EFunctionType.BatchDelete: ("删除路径", "删除文件"),
    EFunctionType.BatchExtract: ("压缩包路径", "压缩包", "解压至"),
    EFunctionType.BatchCompress: ("原路径", "原文件", "压缩包路径", "压缩包"),
    EFunctionType.PdfMerge: ("PDF路径", "PDF文件", "输出PDF路径", "输出PDF文件"),
    EFunctionType.TableMerge: ("原路径", "原文件", "保存路径", "保存文件"),
}

# 运行结果导出 Excel 的标准表头
kResultLogHeaders: Tuple[str, ...] = (
    "时间",
    "任务序号",
    "来源Excel",
    "Excel行号",
    "功能类型",
    "源路径",
    "目标路径",
    "实际路径",
    "执行状态",
    "详细信息",
    "附加提示",
    "耗时(秒)",
)
