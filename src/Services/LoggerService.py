# -*- coding: utf-8 -*-
"""TPFMgr 轻量级运行日志服务（复用 Python 标准库 logging，支持热更新轮转参数）。"""

import logging
from logging.handlers import RotatingFileHandler
import os

from src.Core.Constants import (
    kAppName,
    kAppRuntimeLogFileName,
    kLogFileBackupCount,
    kLogFileMaxBytes,
)
from src.Core.PathEnvironment import PathEnvironment


def CreateAppLogger(
    InOptLogsDir: str = "",
    InOptMaxBytes: int = kLogFileMaxBytes,
    InOptBackupCount: int = kLogFileBackupCount,
) -> logging.Logger:
    """
    Description:
        初始化或热更新带有文件轮转能力的标准库 Logger 实例。重配前会安全 flush 并关闭旧的
        Handler，防止修改日志目录或轮转上限后残留文件句柄泄漏。
    Arguments:
        InOptLogsDir - Optionally supplies: str，日志存放目录；为空时回退默认 logs 目录。
        InOptMaxBytes - Optionally supplies: int，单日志文件轮转字节上限（最小钳位 1MB）。
        InOptBackupCount - Optionally supplies: int，轮转保留的历史备份份数（最小钳位 1）。
    Return:
        logging.Logger，已完成轮转 Handler 绑定的应用全局 Logger。
    Environment:
        建议在主线程初始化或无后台日志密集写入时调用；要求目标日志目录具备写权限。
    """
    # 清理并释放旧 Handler，支持运行中热更新日志目录与轮转参数
    Logger: logging.Logger = logging.getLogger(kAppName)
    Logger.setLevel(logging.INFO)

    for OldHandler in list(Logger.handlers):
        try:
            OldHandler.flush()
            OldHandler.close()
        except OSError:
            pass
        Logger.removeHandler(OldHandler)

    # 确保目录存在并挂载新的 RotatingFileHandler
    LogsDir: str = InOptLogsDir if InOptLogsDir else PathEnvironment.GetLogsDir()
    os.makedirs(LogsDir, exist_ok=True)
    LogFilePath: str = os.path.join(LogsDir, kAppRuntimeLogFileName)

    Formatter: logging.Formatter = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    FileHandler: RotatingFileHandler = RotatingFileHandler(
        filename=LogFilePath,
        maxBytes=max(1024 * 1024, InOptMaxBytes),
        backupCount=max(1, InOptBackupCount),
        encoding="utf-8",
    )
    FileHandler.setFormatter(Formatter)
    Logger.addHandler(FileHandler)
    return Logger
