# -*- coding: utf-8 -*-
"""禁用鼠标滚轮误改数值的公共数值输入框组件与全局事件过滤器。"""

from typing import Optional

from PyQt5.QtCore import QEvent, QObject, Qt
from PyQt5.QtGui import QWheelEvent
from PyQt5.QtWidgets import QAbstractSpinBox, QDoubleSpinBox, QSpinBox, QWidget


class NoWheelSpinBox(QSpinBox):
    """禁用鼠标滚轮调整数值的整数输入框，滚轮事件透传给外层滚动容器。"""

    def __init__(self, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self.setFocusPolicy(Qt.StrongFocus)

    def wheelEvent(self, InEvent: QWheelEvent) -> None:
        InEvent.ignore()


class NoWheelDoubleSpinBox(QDoubleSpinBox):
    """禁用鼠标滚轮调整数值的浮点数输入框，滚轮事件透传给外层滚动容器。"""

    def __init__(self, InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptParent)
        self.setFocusPolicy(Qt.StrongFocus)

    def wheelEvent(self, InEvent: QWheelEvent) -> None:
        InEvent.ignore()


class GlobalNoWheelSpinFilter(QObject):
    """全局 QApplication 事件过滤器：兜底拦截任何漏网的普通 QAbstractSpinBox 滚轮调值行为。"""

    def eventFilter(self, InWatched: QObject, InEvent: QEvent) -> bool:
        if (
            InEvent.type() == QEvent.Wheel
            and isinstance(InWatched, QAbstractSpinBox)
            and not isinstance(InWatched, (NoWheelSpinBox, NoWheelDoubleSpinBox))
        ):
            InEvent.ignore()
            return True
        return super().eventFilter(InWatched, InEvent)
