# -*- coding: utf-8 -*-
"""PyQt5 后台任务工作线程封装，桥接 FileTaskEngine 与主窗口信号。"""

import threading
from typing import List, Optional

from PyQt5.QtCore import QThread, pyqtSignal

from src.Core.Constants import EConflictPolicy, EFunctionType, ELogLevel, ETaskStatus
from src.Core.Models import ExecutionLogRow, LogRecordEntry, TaskItem, TaskProgressSnapshot
from src.Services.ExcelService import ExcelService
from src.Services.FileTaskEngine import FileTaskEngine
from src.Services.SettingsService import AppSettings


class TaskWorkerThread(QThread):
    """在独立线程中运行批量文件任务，结束后自动导出 xlsx 日志报告。"""

    ProgressUpdated = pyqtSignal(object)  # TaskProgressSnapshot
    LogEmitted = pyqtSignal(object)  # LogRecordEntry
    ItemStatusUpdated = pyqtSignal(int, str, str, str)  # TaskId, StatusText, Message, TargetPath
    BatchFinished = pyqtSignal(str, bool, object)  # ExportedLogPath, bWasCancelled, SummaryDict

    def __init__(
        self,
        InTasks: List[TaskItem],
        InFunctionType: EFunctionType,
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InOptSettings: Optional[AppSettings] = None,
    ) -> None:
        super().__init__()
        self._Tasks: List[TaskItem] = InTasks
        self._FunctionType: EFunctionType = InFunctionType
        self._ConflictPolicy: EConflictPolicy = InConflictPolicy
        self._bDryRun: bool = InbDryRun
        self._Settings: Optional[AppSettings] = InOptSettings
        self._CancelEvent: threading.Event = threading.Event()
        self._PauseEvent: threading.Event = threading.Event()

    @property
    def bIsPaused(self) -> bool:
        return self._PauseEvent.is_set()

    def Pause(self) -> None:
        """暂停当前批量任务（安全停在下一检查点，不丢数据）。"""
        self._PauseEvent.set()

    def Resume(self) -> None:
        """恢复已暂停的批量任务。"""
        self._PauseEvent.clear()

    def RequestStop(self) -> None:
        """触发即时停止信号，工作线程与分块读写循环会立即响应中断（含暂停态）。"""
        self._CancelEvent.set()
        self._PauseEvent.clear()

    def run(self) -> None:
        """
        Description:
            QThread 后台执行入口（PyQt5 框架要求覆盖小写 run）。依据当前 AppSettings 装配
            FileTaskEngine 运行整批任务，结束后（包含主动停止场景）自动将结果导出为 .xlsx 日志
            并通过 BatchFinished 信号通知主窗口恢复控件状态。
        Arguments: None
        Return: None
        Environment:
            在 QThread 独立工作线程中运行；所有 UI 状态更新均通过 Qt 跨线程信号派发至主线程。
        """
        # 装配执行引擎并注入来自 setting.json 的运行参数
        EngineKwargs = {
            "InOptProgressCallback": self._OnProgress,
            "InOptLogCallback": self._OnLog,
            "InOptItemUpdateCallback": self._OnItemUpdated,
        }
        LogsDir: str = ""
        if self._Settings is not None:
            EngineKwargs["InOptCopyChunkSizeBytes"] = self._Settings.CopyChunkSizeBytes
            EngineKwargs["InOptRetryMaxCount"] = self._Settings.FileRetryMaxCount
            EngineKwargs["InOptRetryDelaySec"] = self._Settings.FileRetryDelaySec
            EngineKwargs["InOptShowLongPathPrefixInLog"] = self._Settings.bShowLongPathPrefixInLog
            LogsDir = self._Settings.LogsDir

        Engine: FileTaskEngine = FileTaskEngine(**EngineKwargs)

        # 执行批量任务并收集全部结果明细
        ResultRows: List[ExecutionLogRow] = Engine.ExecuteBatch(
            InTasks=self._Tasks,
            InFunctionType=self._FunctionType,
            InConflictPolicy=self._ConflictPolicy,
            InbDryRun=self._bDryRun,
            InCancelEvent=self._CancelEvent,
            InOptPauseEvent=self._PauseEvent,
        )

        # 无论正常完成或中途停止，均尝试自动导出 .xlsx 执行日志
        ExportedPath: str = ""
        try:
            ExportedPath = ExcelService.ExportExecutionLogs(
                InFunctionType=self._FunctionType,
                InLogRows=ResultRows,
                InOptLogsDir=LogsDir,
                InOptStyleConfig=(
                    self._Settings.BuildExcelStyleConfig() if self._Settings is not None else None
                ),
            )
            self._OnLog(
                LogRecordEntry(
                    TimestampText="",
                    Level=ELogLevel.Info,
                    Message=f"运行明细日志已自动保存为 Excel：{ExportedPath}",
                )
            )
        except Exception as Err:
            self._OnLog(
                LogRecordEntry(
                    TimestampText="",
                    Level=ELogLevel.Error,
                    Message=f"导出运行日志 Excel 失败：{Err}",
                )
            )

        SummaryDict = {
            "Total": len(ResultRows),
            "Success": sum(
                1 for Row in ResultRows
                if Row.Status in (ETaskStatus.Success.value, ETaskStatus.DryRun.value)
            ),
            "SuccessRenamed": sum(
                1 for Row in ResultRows if Row.Status == ETaskStatus.SuccessRenamed.value
            ),
            "Failed": sum(
                1 for Row in ResultRows
                if Row.Status in (ETaskStatus.Failed.value, ETaskStatus.Invalid.value)
            ),
            "Skipped": sum(1 for Row in ResultRows if Row.Status == ETaskStatus.Skipped.value),
            "Cancelled": sum(1 for Row in ResultRows if Row.Status == ETaskStatus.Cancelled.value),
        }
        self.BatchFinished.emit(ExportedPath, self._CancelEvent.is_set(), SummaryDict)

    def _OnProgress(self, InSnapshot: TaskProgressSnapshot) -> None:
        self.ProgressUpdated.emit(InSnapshot)

    def _OnLog(self, InEntry: LogRecordEntry) -> None:
        self.LogEmitted.emit(InEntry)

    def _OnItemUpdated(
        self,
        InTaskId: int,
        InStatus: ETaskStatus,
        InMessage: str,
        InTargetPath: str,
    ) -> None:
        self.ItemStatusUpdated.emit(InTaskId, InStatus.value, InMessage, InTargetPath)
