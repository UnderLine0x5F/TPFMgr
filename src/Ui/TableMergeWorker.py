# -*- coding: utf-8 -*-
"""表格合并后台识别线程：负责逐文件加载识别、生成 .tpfmerge 快照并汇报进度。"""

from datetime import datetime
import os
import threading
import time
from typing import List

from PyQt5.QtCore import QThread, pyqtSignal

from src.Core.Constants import ELogLevel, ETaskStatus
from src.Core.Models import LogRecordEntry, TaskItem, TaskProgressSnapshot
from src.Core.TableMergeModels import TableMergeConfig, TableMergeProject, TableSheetSnapshot
from src.Services.TableMergeSnapshotService import TableMergeSnapshotService
from src.Services.TableRecognizer import TableRecognizer


def _NowText() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class TableRecognizeWorkerThread(QThread):
    """在后台线程中执行表格识别并原子生成 .tpfmerge 离线快照，避免阻塞主界面。"""

    ProgressUpdated = pyqtSignal(object)  # TaskProgressSnapshot
    LogEmitted = pyqtSignal(object)  # LogRecordEntry
    ItemStatusUpdated = pyqtSignal(int, str, str, str)  # TaskId, StatusText, Message, TargetPath
    RecognitionFinished = pyqtSignal(object, str, bool)  # TableMergeProject or None, ErrorMsg, bWasCancelled

    def __init__(
        self,
        InTasks: List[TaskItem],
        InConfig: TableMergeConfig,
        InReviewDir: str,
    ) -> None:
        super().__init__()
        self._Tasks: List[TaskItem] = InTasks
        self._Config: TableMergeConfig = InConfig
        self._ReviewDir: str = InReviewDir
        self._CancelEvent: threading.Event = threading.Event()
        self._PauseEvent: threading.Event = threading.Event()

    @property
    def bIsPaused(self) -> bool:
        return self._PauseEvent.is_set()

    def Pause(self) -> None:
        self._PauseEvent.set()

    def Resume(self) -> None:
        self._PauseEvent.clear()

    def RequestStop(self) -> None:
        self._CancelEvent.set()
        self._PauseEvent.clear()

    def _EmitLog(self, InLevel: ELogLevel, InMsg: str) -> None:
        self.LogEmitted.emit(LogRecordEntry(TimestampText=_NowText(), Level=InLevel, Message=InMsg))

    def run(self) -> None:
        """
        Description:
            逐条识别输入任务中的源表格文件（支持 .xlsx/.xls/.csv，拦截文件夹），汇总为
            TableMergeProject 并原子保存为 .tpfmerge 快照，最后发射 RecognitionFinished 信号。
        Arguments: None
        Return: None
        Environment:
            在 QThread 独立工作线程运行；所有 UI 更新均通过 Qt 跨线程信号派发。
        """
        TotalCount: int = len(self._Tasks)
        AllSheets: List[TableSheetSnapshot] = []
        NextOrder: int = 1
        NextSnapIdx: int = 1

        self._EmitLog(ELogLevel.Info, f"开始识别待合并表格，共 {TotalCount} 条文件记录...")

        for Idx, Item in enumerate(self._Tasks, start=1):
            while self._PauseEvent.is_set():
                if self._CancelEvent.is_set():
                    break
                time.sleep(0.05)

            if self._CancelEvent.is_set():
                Item.Status = ETaskStatus.Cancelled
                Item.Message = "识别已停止"
                self.ItemStatusUpdated.emit(Item.TaskId, Item.Status.value, Item.Message, Item.ResolvedTargetPath)
                continue

            Label: str = os.path.basename(Item.ResolvedSourcePath) or f"任务 #{Item.TaskId}"
            self.ProgressUpdated.emit(
                TaskProgressSnapshot(
                    CurrentTaskIndex=Idx,
                    TotalTaskCount=TotalCount,
                    CurrentItemPercent=10,
                    OverallPercent=int(((Idx - 1) / max(1, TotalCount)) * 100),
                    CurrentItemLabel=Label,
                )
            )

            if Item.Status == ETaskStatus.Invalid:
                self._EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 参数错误，已跳过：{Item.Message}")
                continue

            Item.Status = ETaskStatus.Running
            Item.Message = "识别中..."
            self.ItemStatusUpdated.emit(Item.TaskId, Item.Status.value, Item.Message, Item.ResolvedTargetPath)

            try:
                Sheets = TableRecognizer.LoadAndRecognizeWorkbook(
                    InSourcePath=Item.ResolvedSourcePath,
                    InTargetOutputPath=Item.ResolvedTargetPath,
                    InSourceExcelRow=Item.ExcelRowNumber,
                    InConfig=self._Config,
                    InStartOrder=NextOrder,
                    InStartSnapshotIndex=NextSnapIdx,
                )
                AllSheets.extend(Sheets)
                NextOrder += len(Sheets)
                NextSnapIdx += len(Sheets)

                WarnCount: int = sum(1 for S in Sheets if S.bHasWarning)
                Item.Status = ETaskStatus.Success
                Item.Message = f"已识别 {len(Sheets)} 张表" + (f"（{WarnCount} 张标黄预警）" if WarnCount else "")
                self._EmitLog(ELogLevel.Info, f"任务 #{Item.TaskId} {Item.Message}：{Label}")
            except Exception as Err:
                Item.Status = ETaskStatus.Failed
                Item.Message = str(Err)
                self._EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 识别失败：{Item.Message}")

            self.ItemStatusUpdated.emit(Item.TaskId, Item.Status.value, Item.Message, Item.ResolvedTargetPath)
            self.ProgressUpdated.emit(
                TaskProgressSnapshot(
                    CurrentTaskIndex=Idx,
                    TotalTaskCount=TotalCount,
                    CurrentItemPercent=100,
                    OverallPercent=int((Idx / max(1, TotalCount)) * 100),
                    CurrentItemLabel=Label,
                )
            )

        if not AllSheets:
            self.RecognitionFinished.emit(None, "未能识别出任何可合并的有效工作表。", self._CancelEvent.is_set())
            return

        # 生成 .tpfmerge 离线快照并原子保存
        try:
            SnapPath: str = TableMergeSnapshotService.BuildDefaultSnapshotPath(self._ReviewDir)
            Project: TableMergeProject = TableMergeProject(
                SnapshotPath=SnapPath,
                Config=self._Config,
                Sheets=AllSheets,
            )
            self._EmitLog(ELogLevel.Info, f"正在写入离线识别快照（共 {len(AllSheets)} 张表）...")
            TableMergeSnapshotService.SaveSnapshot(Project)
            self._EmitLog(ELogLevel.Info, f"离线识别快照已保存：{SnapPath}")
            self.RecognitionFinished.emit(Project, "", self._CancelEvent.is_set())
        except Exception as Err:
            ErrMsg: str = f"保存 .tpfmerge 快照失败：{Err}"
            self._EmitLog(ELogLevel.Error, ErrMsg)
            self.RecognitionFinished.emit(None, ErrMsg, self._CancelEvent.is_set())
