# -*- coding: utf-8 -*-
"""操作系统外壳交互服务（调用系统默认程序打开文件或目录）。"""

import os
import subprocess
import sys


def OpenPathWithSystemDefault(InPath: str) -> None:
    """跨平台调用系统默认关联程序打开本地文件或目录。"""
    if sys.platform.startswith("win"):
        os.startfile(InPath)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", InPath])
    else:
        subprocess.Popen(["xdg-open", InPath])
