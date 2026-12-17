# -*- coding: utf-8 -*-
"""运行路径环境定位模块，统一兼容直接运行源码与 PyInstaller 单文件打包运行两种外部路径基准。"""

import os
import sys

from src.Core.Constants import kLogsDirName, kTemplateDirName


class PathEnvironment:
    """定位程序真实所在根目录及外部持久化目录（./template、./logs）。无外部状态依赖。"""

    @staticmethod
    def GetAppBaseDir() -> str:
        """
        Description:
            获取程序真实的根目录。PyInstaller 打包为单文件运行时 __file__ 会指向系统临时解压目录
            (_MEIPASS)，因此冻结态下改取 sys.executable 所在目录，确保外部配置、模板与日志落在 exe 同级。
        Arguments: None
        Return:
            str，规范化的程序根目录绝对路径。
        Environment: None
        """
        if getattr(sys, "frozen", False):
            return os.path.dirname(os.path.abspath(sys.executable))
        CurrentDir: str = os.path.dirname(os.path.abspath(__file__))
        return os.path.abspath(os.path.join(CurrentDir, "..", ".."))

    @staticmethod
    def GetTemplateDir(InOptBaseDir: str = "") -> str:
        """获取默认模板目录路径，若目录不存在则自动创建。"""
        BaseDir: str = InOptBaseDir if InOptBaseDir else PathEnvironment.GetAppBaseDir()
        TemplateDir: str = os.path.join(BaseDir, kTemplateDirName)
        os.makedirs(TemplateDir, exist_ok=True)
        return TemplateDir

    @staticmethod
    def GetLogsDir(InOptBaseDir: str = "") -> str:
        """获取默认日志目录路径，若目录不存在则自动创建。"""
        BaseDir: str = InOptBaseDir if InOptBaseDir else PathEnvironment.GetAppBaseDir()
        LogsDir: str = os.path.join(BaseDir, kLogsDirName)
        os.makedirs(LogsDir, exist_ok=True)
        return LogsDir
