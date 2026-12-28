# -*- coding: utf-8 -*-
"""TPFMgr 应用启动入口。依赖 PyQt5 桌面环境与高分屏 DPI 缩放能力。"""

import sys

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QApplication

from src.Core.Constants import kAppName
from src.Ui.MainWindow import MainWindow
from src.Ui.NoWheelWidgets import GlobalNoWheelSpinFilter


def Main() -> int:
    """
    Description:
        初始化 PyQt5 高分屏缩放属性、创建主窗口并进入 GUI 事件循环。
    Arguments: None
    Return:
        int，应用程序退出状态码（0 表示正常退出）。
    Environment:
        必须在进程主线程调用；高分屏属性须在实例化 QApplication 之前设置。
    """
    # 开启高分屏适配并初始化应用上下文
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    App: QApplication = QApplication(sys.argv)
    App.setApplicationName(kAppName)
    NoWheelFilter: GlobalNoWheelSpinFilter = GlobalNoWheelSpinFilter(App)
    App.installEventFilter(NoWheelFilter)

    # 启动主界面并阻塞等待事件循环结束
    Window: MainWindow = MainWindow()
    Window.show()
    return App.exec_()


if __name__ == "__main__":
    sys.exit(Main())
