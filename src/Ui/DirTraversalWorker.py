# -*- coding: utf-8 -*-
"""目录遍历后台工作线程模块：包含按需单次扫描线程与可挂起/释放的即时刷新线程。"""

import threading
import time
from typing import Optional

from PyQt5.QtCore import QThread, pyqtSignal

from src.Core.FsTreeModel import FsItemNode
from src.Services.FileSystemScanService import FileSystemScanService


class DirScanWorkerThread(QThread):
    """在后台线程中执行单次目录扫描，彻底避免大目录 I/O 阻塞主界面渲染线程。"""

    # (RequestId, bSuccess, RootNodeOrNone, ErrMsg, bDeepScan, bCollectFileSize, bPathSwitched, bSetDepthToMax)
    ScanFinished = pyqtSignal(int, bool, object, str, bool, bool, bool, bool)

    def __init__(
        self,
        InScanner: FileSystemScanService,
        InRequestId: int,
        InTargetDir: str,
        InbForceRescan: bool,
        InbDeepScan: bool,
        InbCollectFileSize: bool,
        InbPathSwitched: bool,
        InbSetDepthToMax: bool = False,
    ) -> None:
        super().__init__()
        self._Scanner: FileSystemScanService = InScanner
        self._RequestId: int = InRequestId
        self._TargetDir: str = InTargetDir
        self._bForceRescan: bool = InbForceRescan
        self._bDeepScan: bool = InbDeepScan
        self._bCollectFileSize: bool = InbCollectFileSize
        self._bPathSwitched: bool = InbPathSwitched
        self._bSetDepthToMax: bool = InbSetDepthToMax
        self._CancelEvent: threading.Event = threading.Event()

    def RequestCancel(self) -> None:
        self._CancelEvent.set()

    def run(self) -> None:
        bSuccess, RootNode, ErrMsg = self._Scanner.ScanDirectory(
            InTargetDir=self._TargetDir,
            InOptForceRescan=self._bForceRescan,
            InOptDeepScan=self._bDeepScan,
            InOptCollectFileSize=self._bCollectFileSize,
            InOptCancelEvent=self._CancelEvent,
        )
        if self._CancelEvent.is_set():
            return
        self.ScanFinished.emit(
            self._RequestId,
            bSuccess,
            RootNode,
            ErrMsg,
            self._bDeepScan,
            self._bCollectFileSize,
            self._bPathSwitched,
            self._bSetDepthToMax,
        )


class DirAutoRefreshThread(QThread):
    """
    目录遍历“即时刷新”专属后台线程：
    - 勾选“即时刷新”时创建并运行，取消勾选时立即终止并释放线程资源；
    - 离开“目录遍历”标签页时通过事件阻塞挂起（零空转），切回标签页时自动唤醒；
    - 按“文件结构重遍历间隔(ms)”与“文件大小重统计间隔(ms)”独立调度，仅当“文件大小”非“不统计”时才重新统计大小。
    """

    # (ScannedDir, RootNodeOrNone, bDeepScan, bCollectedFileSize)
    AutoRefreshReady = pyqtSignal(str, object, bool, bool)

    def __init__(
        self,
        InTargetDir: str,
        InbDeepScan: bool,
        InbNeedFileSize: bool,
        InStructIntervalMs: int,
        InSizeIntervalMs: int,
        InbTabActive: bool = True,
    ) -> None:
        super().__init__()
        self._Lock: threading.Lock = threading.Lock()
        self._TargetDir: str = InTargetDir
        self._bDeepScan: bool = InbDeepScan
        self._bNeedFileSize: bool = InbNeedFileSize
        self._StructIntervalSec: float = max(0.2, InStructIntervalMs / 1000.0)
        self._SizeIntervalSec: float = max(0.5, InSizeIntervalMs / 1000.0)
        self._bTabActive: bool = InbTabActive

        self._StopEvent: threading.Event = threading.Event()
        self._CycleCancelEvent: threading.Event = threading.Event()
        self._WakeEvent: threading.Event = threading.Event()
        self._Scanner: FileSystemScanService = FileSystemScanService()

    def UpdateWatchParams(
        self,
        InTargetDir: str,
        InbDeepScan: bool,
        InbNeedFileSize: bool,
        InStructIntervalMs: int,
        InSizeIntervalMs: int,
    ) -> None:
        """热更新监控路径、扫描深度、大小统计开关与双间隔（单位 ms）。"""
        with self._Lock:
            bPathChanged: bool = InTargetDir != self._TargetDir
            self._TargetDir = InTargetDir
            self._bDeepScan = InbDeepScan
            self._bNeedFileSize = InbNeedFileSize
            self._StructIntervalSec = max(0.2, InStructIntervalMs / 1000.0)
            self._SizeIntervalSec = max(0.5, InSizeIntervalMs / 1000.0)
        if bPathChanged:
            self._CycleCancelEvent.set()
        self._WakeEvent.set()

    def SetTabActive(self, InbActive: bool) -> None:
        """切换标签页可见态：离开目录遍历页时挂起线程，切回时立刻唤醒恢复。"""
        with self._Lock:
            self._bTabActive = InbActive
        if not InbActive:
            self._CycleCancelEvent.set()
        self._WakeEvent.set()

    def StopAndRelease(self) -> None:
        """通知线程安全终止并释放资源（用于取消勾选“即时刷新”或关闭程序）。"""
        self._StopEvent.set()
        self._CycleCancelEvent.set()
        self._WakeEvent.set()

    def run(self) -> None:
        """
        Description:
            常驻刷新主循环：未处于“目录遍历”标签页时完全阻塞挂起；处于激活态时按结构间隔与
            文件大小间隔计算最近一次到期时间，唤醒后执行物理目录遍历并将结果发回 UI 线程渲染。
        Arguments: None
        Return: None
        Environment:
            运行在独立 QThread 工作线程；取消勾选或窗口退出时由 StopAndRelease 安全唤醒退出。
        """
        Now: float = time.monotonic()
        LastStructAt: float = Now
        LastSizeAt: float = Now

        while not self._StopEvent.is_set():
            with self._Lock:
                bActive: bool = self._bTabActive
                TargetDir: str = self._TargetDir
                bDeepScan: bool = self._bDeepScan
                bNeedSize: bool = self._bNeedFileSize
                StructInterval: float = self._StructIntervalSec
                SizeInterval: float = self._SizeIntervalSec

            # 未处于“目录遍历”标签页时彻底挂起等待，不消耗 CPU
            if not bActive or not TargetDir:
                self._WakeEvent.wait()
                self._WakeEvent.clear()
                self._CycleCancelEvent.clear()
                if self._StopEvent.is_set():
                    break
                # 切回标签页后重置计时基准，避免积压立刻连扫
                ResumeNow: float = time.monotonic()
                LastStructAt = ResumeNow
                LastSizeAt = ResumeNow
                continue

            CurNow: float = time.monotonic()
            NextStructWait: float = (LastStructAt + StructInterval) - CurNow
            NextSizeWait: float = ((LastSizeAt + SizeInterval) - CurNow) if bNeedSize else float("inf")
            WaitSec: float = min(NextStructWait, NextSizeWait)

            if WaitSec > 0.0:
                self._WakeEvent.wait(timeout=WaitSec)
                self._WakeEvent.clear()
                if self._StopEvent.is_set():
                    break
                continue

            # 到达间隔点：决定本次是否需要重新统计文件大小
            self._CycleCancelEvent.clear()
            ScanStart: float = time.monotonic()
            bShouldCollectSize: bool = bNeedSize and ((ScanStart - LastSizeAt) >= SizeInterval)
            bEffectiveDeep: bool = bDeepScan or bShouldCollectSize

            bSuccess, RootNode, _ = self._Scanner.ScanDirectory(
                InTargetDir=TargetDir,
                InOptForceRescan=True,
                InOptDeepScan=bEffectiveDeep,
                InOptCollectFileSize=bShouldCollectSize,
                InOptCancelEvent=self._CycleCancelEvent,
            )

            FinishAt: float = time.monotonic()
            LastStructAt = FinishAt
            if bShouldCollectSize:
                LastSizeAt = FinishAt

            if self._StopEvent.is_set() or self._CycleCancelEvent.is_set():
                continue

            with self._Lock:
                bStillActive: bool = self._bTabActive and (self._TargetDir == TargetDir)
            if bStillActive and bSuccess and RootNode is not None:
                self.AutoRefreshReady.emit(TargetDir, RootNode, bEffectiveDeep, bShouldCollectSize)

        self._Scanner.ClearCache()
