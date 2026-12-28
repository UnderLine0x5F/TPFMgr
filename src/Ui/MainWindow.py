# -*- coding: utf-8 -*-
"""TPFMgr 主窗口装配与跨标签页协调器（Solarized Light 风格）。"""

from typing import List

from PyQt5.QtGui import (
    QDragEnterEvent,
    QDragLeaveEvent,
    QDragMoveEvent,
    QDropEvent,
    QGuiApplication,
    QShowEvent,
)
from PyQt5.QtWidgets import QMainWindow, QTabWidget, QVBoxLayout, QWidget

from src.Core.Constants import ELogLevel, kAppName, kAppVersion
from src.Services.LoggerService import CreateAppLogger
from src.Services.SettingsService import AppSettings, SettingsService
from src.Services.WinAdminDropService import WinAdminDropService
from src.Ui.BatchOperationsTab import BatchOperationsTab
from src.Ui.DirTraversalTab import DirTraversalTab
from src.Ui.SettingsTab import SettingsTab
from src.Ui.SolarizedTheme import BuildSolarizedLightQss


class MainWindow(QMainWindow):
    """TPFMgr 顶层主窗口：装配目录遍历、批量操作与参数设置三标签页，并统一协调拖放与配置热更新。"""

    def __init__(self) -> None:
        super().__init__()
        self._Settings, LoadWarning = SettingsService.LoadSettings()
        self._Logger = CreateAppLogger(
            InOptLogsDir=self._Settings.LogsDir,
            InOptMaxBytes=self._Settings.LogFileMaxBytes,
            InOptBackupCount=self._Settings.LogFileBackupCount,
        )
        self._bAdminDropInitialized: bool = False

        self.setWindowTitle(f"{kAppName} v{kAppVersion} - Excel 驱动批量文件管理工具")
        self.setMinimumSize(680, 480)
        self._ApplyAdaptiveWindowGeometry()
        self.setAcceptDrops(True)
        self.setStyleSheet(BuildSolarizedLightQss())

        self._BuildUi()

        if LoadWarning:
            self._BatchTab.AppendUiLog(ELogLevel.Warn, LoadWarning)
        self._BatchTab.AppendUiLog(
            ELogLevel.Info,
            f"程序已就绪。模板目录：{self._Settings.TemplateDir} | 日志目录：{self._Settings.LogsDir}",
        )

    def _ApplyAdaptiveWindowGeometry(self) -> None:
        """依据主屏幕可用工作区尺寸自适应计算初始窗口宽高并居中摆放。"""
        Screen = QGuiApplication.primaryScreen()
        if Screen is None:
            self.resize(960, 640)
            return

        AvailRect = Screen.availableGeometry()
        TargetWidth: int = min(max(720, min(1040, int(AvailRect.width() * 0.72))), int(AvailRect.width() * 0.92))
        TargetHeight: int = min(max(520, min(680, int(AvailRect.height() * 0.76))), int(AvailRect.height() * 0.92))
        self.resize(TargetWidth, TargetHeight)

        PosX: int = AvailRect.x() + max(0, (AvailRect.width() - TargetWidth) // 2)
        PosY: int = AvailRect.y() + max(0, (AvailRect.height() - TargetHeight) // 2)
        self.move(PosX, PosY)

    def _BuildUi(self) -> None:
        CentralWidget: QWidget = QWidget(self)
        self.setCentralWidget(CentralWidget)
        RootLayout: QVBoxLayout = QVBoxLayout(CentralWidget)
        RootLayout.setContentsMargins(8, 8, 8, 8)
        RootLayout.setSpacing(6)

        self._TabWidget: QTabWidget = QTabWidget(self)
        self._DirTraversalTab: DirTraversalTab = DirTraversalTab(
            InOptParent=self,
            InOptStructRefreshMs=self._Settings.DirStructRefreshIntervalMs,
            InOptSizeRefreshMs=self._Settings.DirSizeRefreshIntervalMs,
        )
        self._BatchTab: BatchOperationsTab = BatchOperationsTab(self._Settings, self)
        self._SettingsTab: SettingsTab = SettingsTab(self._Settings, self)

        self._TabWidget.addTab(self._DirTraversalTab, "目录遍历")
        self._TabWidget.addTab(self._BatchTab, "批量操作")
        self._TabWidget.addTab(self._SettingsTab, "参数设置")
        self._TabWidget.currentChanged.connect(self._OnMainTabChanged)
        RootLayout.addWidget(self._TabWidget)

        # 跨标签页信号联动
        self._BatchTab.RunningStateChanged.connect(lambda InRunning: self._SettingsTab.SetEditable(not InRunning))
        self._BatchTab.LogEmittedForFile.connect(self._WriteLogToFileLogger)
        self._SettingsTab.SettingsApplied.connect(self._OnSettingsApplied)
        self._SettingsTab.LogRequested.connect(self._BatchTab.AppendUiLog)

    def _OnMainTabChanged(self, _InIndex: int) -> None:
        """切换顶层标签页时同步目录遍历即时刷新线程的激活/挂起状态。"""
        self._DirTraversalTab.SetTabActive(self._TabWidget.currentWidget() is self._DirTraversalTab)

    def _WriteLogToFileLogger(self, InLevel: ELogLevel, InMessage: str) -> None:
        if InLevel == ELogLevel.Error:
            self._Logger.error(InMessage)
        elif InLevel == ELogLevel.Warn:
            self._Logger.warning(InMessage)
        else:
            self._Logger.info(InMessage)

    def _OnSettingsApplied(self, InNewSettings: AppSettings, InNotice: str) -> None:
        """配置保存或切换配置文件路径后，统一热更新 Logger、批量操作页与目录遍历刷新间隔。"""
        self._Settings = InNewSettings
        self._Logger = CreateAppLogger(
            InOptLogsDir=InNewSettings.LogsDir,
            InOptMaxBytes=InNewSettings.LogFileMaxBytes,
            InOptBackupCount=InNewSettings.LogFileBackupCount,
        )
        self._BatchTab.ApplySettings(InNewSettings)
        self._DirTraversalTab.UpdateRefreshIntervals(
            InNewSettings.DirStructRefreshIntervalMs,
            InNewSettings.DirSizeRefreshIntervalMs,
        )
        if InNotice:
            self._BatchTab.AppendUiLog(ELogLevel.Info, InNotice)

    def showEvent(self, InEvent: QShowEvent) -> None:
        """窗口首次显示后若检测到以管理员权限运行，则自动切换至 Win32 WM_DROPFILES 拖放通道。"""
        super().showEvent(InEvent)
        if not self._bAdminDropInitialized and WinAdminDropService.IsRunningAsAdmin():
            self._bAdminDropInitialized = True
            if WinAdminDropService.EnableAdminFileDropForHwnd(int(self.winId())):
                self._BatchTab.AppendUiLog(
                    ELogLevel.Info,
                    "检测到当前以管理员权限运行，已自动启用 Win32 文件拖放通道以绕过 UIPI 拦截。",
                )

    def nativeEvent(self, InEventType: bytes, InMessage: object):  # type: ignore[override]
        """在管理员权限运行时捕获底层 Win32 WM_DROPFILES 消息并分发至当前激活标签页。"""
        DroppedPaths: List[str] = WinAdminDropService.TryExtractDroppedFilesFromNativeMessage(
            InEventType, InMessage
        )
        if DroppedPaths:
            self._DispatchDroppedLocalPaths(DroppedPaths)
            return True, 0
        return super().nativeEvent(InEventType, InMessage)

    def _DispatchDroppedLocalPaths(self, InDroppedPaths: List[str]) -> bool:
        """统一分流普通 Qt 拖放与管理员 WM_DROPFILES 拖入的本地路径列表。"""
        if not InDroppedPaths:
            return False
        if self._TabWidget.currentWidget() is self._DirTraversalTab:
            if self._DirTraversalTab.ApplyDroppedLocalPaths(InDroppedPaths):
                return True

        if self._BatchTab.bIsTaskRunning:
            self._BatchTab.AppendUiLog(ELogLevel.Warn, "任务执行中，暂不允许拖入新文件。")
            return False

        self._TabWidget.setCurrentWidget(self._BatchTab)
        self._BatchTab.ImportFiles(InDroppedPaths)
        return True

    def dragEnterEvent(self, InEvent: QDragEnterEvent) -> None:
        if self._BatchTab.bIsTaskRunning:
            InEvent.ignore()
            return
        if InEvent.mimeData().hasUrls():
            InEvent.acceptProposedAction()
            self._BatchTab.SetDragActiveVisual(True)
        else:
            InEvent.ignore()

    def dragMoveEvent(self, InEvent: QDragMoveEvent) -> None:
        if self._BatchTab.bIsTaskRunning or not InEvent.mimeData().hasUrls():
            InEvent.ignore()
            return
        InEvent.acceptProposedAction()

    def dragLeaveEvent(self, InEvent: QDragLeaveEvent) -> None:
        self._BatchTab.SetDragActiveVisual(False)
        InEvent.accept()

    def dropEvent(self, InEvent: QDropEvent) -> None:
        self._BatchTab.SetDragActiveVisual(False)
        DroppedPaths: List[str] = [
            Url.toLocalFile() for Url in InEvent.mimeData().urls() if Url.isLocalFile()
        ]
        if self._DispatchDroppedLocalPaths(DroppedPaths):
            InEvent.acceptProposedAction()
        else:
            InEvent.ignore()

    def closeEvent(self, InEvent) -> None:
        """窗口关闭时确保目录遍历刷新线程与批量任务线程全部安全停止释放。"""
        self._DirTraversalTab.ShutdownThreads()
        self._BatchTab.ShutdownWorkers()
        InEvent.accept()
