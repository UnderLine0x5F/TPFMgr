# -*- coding: utf-8 -*-
"""支持拖拽文件夹/文件与回车确认的路径输入框组件。"""

import os
from typing import Optional

from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtGui import QDragEnterEvent, QDropEvent, QKeyEvent
from PyQt5.QtWidgets import QLineEdit, QWidget


class DragDropPathEdit(QLineEdit):
    """允许直接拖入文件或文件夹的路径输入框（拖入文件时自动提取其父目录）。"""

    PathConfirmed = pyqtSignal(str)

    def __init__(self, InOptDefaultText: str = "", InOptParent: Optional[QWidget] = None) -> None:
        super().__init__(InOptDefaultText, InOptParent)
        self.setAcceptDrops(True)
        self.setPlaceholderText("请输入或拖入文件夹/文件路径，按回车确认...")

    def dragEnterEvent(self, InEvent: QDragEnterEvent) -> None:
        if InEvent.mimeData().hasUrls():
            InEvent.acceptProposedAction()
        else:
            super().dragEnterEvent(InEvent)

    def dropEvent(self, InEvent: QDropEvent) -> None:
        MimeData = InEvent.mimeData()
        if MimeData.hasUrls():
            Urls = MimeData.urls()
            if Urls:
                LocalPath: str = Urls[0].toLocalFile()
                if LocalPath:
                    ResolvedDir: str = os.path.dirname(LocalPath) if os.path.isfile(LocalPath) else LocalPath
                    NormDir: str = os.path.normpath(ResolvedDir)
                    self.setText(NormDir)
                    InEvent.acceptProposedAction()
                    self.PathConfirmed.emit(NormDir)
                    return
        super().dropEvent(InEvent)

    def keyPressEvent(self, InEvent: QKeyEvent) -> None:
        if InEvent.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.PathConfirmed.emit(self.text().strip())
        super().keyPressEvent(InEvent)
