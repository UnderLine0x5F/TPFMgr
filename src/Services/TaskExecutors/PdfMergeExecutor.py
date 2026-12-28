# -*- coding: utf-8 -*-
"""PDF 合并任务执行器（实现 ITaskBatchExecutor，同目标非连续归组并接入统一冲突策略）。"""

import os
import time
from typing import Dict, List, Optional, Tuple
import uuid

import pymupdf

from src.Core.ConflictResolver import ConflictDecision, ResolveOutputConflict
from src.Core.Constants import EConflictPolicy, EFunctionType, ELogLevel, ETaskStatus
from src.Core.Exceptions import TaskCancelledError, TaskExecutionError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathResolver import ToWinLongPath
from src.Services.TaskExecutors.ITaskBatchExecutor import (
    ITaskBatchExecutor,
    NowTimestampText,
    TaskExecutionContext,
)


class PdfMergeExecutor(ITaskBatchExecutor):
    """负责将同目标输出 PDF（支持非连续行）按由上往下顺序合并，并统一应用覆盖/重命名/跳过策略。"""

    @property
    def FunctionType(self) -> EFunctionType:
        return EFunctionType.PdfMerge

    @property
    def bSupportsConflictPolicy(self) -> bool:
        return True

    def ExecuteBatch(
        self,
        InTasks: List[TaskItem],
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InContext: TaskExecutionContext,
    ) -> List[ExecutionLogRow]:
        TotalCount: int = len(InTasks)
        ResultByTaskId: Dict[int, ExecutionLogRow] = {}
        ProcessedTasks: int = 0

        Groups: Dict[str, List[TaskItem]] = {}
        InvalidItems: List[TaskItem] = []

        for Item in InTasks:
            if Item.Status == ETaskStatus.Invalid:
                InvalidItems.append(Item)
                continue
            GroupKey: str = os.path.normcase(os.path.abspath(Item.ResolvedTargetPath))
            Groups.setdefault(GroupKey, []).append(Item)

        for InvalidItem in InvalidItems:
            ProcessedTasks += 1
            InContext.EmitLog(
                ELogLevel.Error,
                f"任务 #{InvalidItem.TaskId} (第 {InvalidItem.ExcelRowNumber} 行) 参数错误，已跳过：{InvalidItem.Message}",
            )
            ResultByTaskId[InvalidItem.TaskId] = ExecutionLogRow(
                TimestampText=NowTimestampText(),
                TaskId=InvalidItem.TaskId,
                SourceExcelPath=InvalidItem.SourceExcelPath,
                ExcelRowNumber=InvalidItem.ExcelRowNumber,
                FunctionType=EFunctionType.PdfMerge.value,
                SourcePath=InContext.FormatLogPath(InvalidItem.ResolvedSourcePath),
                TargetPath=InContext.FormatLogPath(InvalidItem.ResolvedTargetPath),
                ActualPath="",
                Status=ETaskStatus.Failed.value,
                DetailMessage=InvalidItem.Message,
                ElapsedSeconds=0.0,
            )
            InContext.EmitProgress(
                ProcessedTasks, TotalCount, 100, int((ProcessedTasks / max(1, TotalCount)) * 100), f"任务 #{InvalidItem.TaskId}"
            )

        InContext.EmitLog(
            ELogLevel.Info,
            f"PDF 合并分组完成：共识别出 {len(Groups)} 个目标输出 PDF（含非连续行自动归组）。",
        )

        for GroupItems in Groups.values():
            PlannedTarget: str = GroupItems[0].ResolvedTargetPath
            FirstSourceName: str = os.path.basename(GroupItems[0].ResolvedSourcePath)

            if InContext.CancelEvent.is_set():
                for PendingItem in GroupItems:
                    ProcessedTasks += 1
                    PendingItem.Status = ETaskStatus.Cancelled
                    PendingItem.Message = "任务开始前已停止"
                    InContext.EmitItemUpdate(PendingItem.TaskId, PendingItem.Status, PendingItem.Message, PlannedTarget)
                    ResultByTaskId[PendingItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=PendingItem.TaskId,
                        SourceExcelPath=PendingItem.SourceExcelPath,
                        ExcelRowNumber=PendingItem.ExcelRowNumber,
                        FunctionType=EFunctionType.PdfMerge.value,
                        SourcePath=InContext.FormatLogPath(PendingItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(PlannedTarget),
                        ActualPath="",
                        Status=PendingItem.Status.value,
                        DetailMessage=PendingItem.Message,
                        ElapsedSeconds=0.0,
                    )
                continue

            # 统一应用“已有文件（覆盖/重命名/跳过）”策略：仅当目标磁盘位置已有同名 PDF 时触发
            Decision: ConflictDecision = ResolveOutputConflict(
                InTargetPath=PlannedTarget,
                InSourceName=FirstSourceName,
                InbIsDirectory=False,
                InConflictPolicy=InConflictPolicy,
                InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
            )
            if Decision.bShouldSkip:
                for SkipItem in GroupItems:
                    ProcessedTasks += 1
                    SkipItem.Status = ETaskStatus.Skipped
                    SkipItem.Message = f"{Decision.DetailTag}：{InContext.FormatLogPath(PlannedTarget)}"
                    InContext.EmitItemUpdate(SkipItem.TaskId, SkipItem.Status, SkipItem.Message, PlannedTarget)
                    ResultByTaskId[SkipItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=SkipItem.TaskId,
                        SourceExcelPath=SkipItem.SourceExcelPath,
                        ExcelRowNumber=SkipItem.ExcelRowNumber,
                        FunctionType=EFunctionType.PdfMerge.value,
                        SourcePath=InContext.FormatLogPath(SkipItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(PlannedTarget),
                        ActualPath="",
                        Status=SkipItem.Status.value,
                        DetailMessage=SkipItem.Message,
                        ElapsedSeconds=0.0,
                    )
                InContext.EmitLog(ELogLevel.Warn, f"目标 PDF 已存在，按策略整组跳过：{InContext.FormatLogPath(PlannedTarget)}")
                InContext.EmitProgress(
                    ProcessedTasks,
                    TotalCount,
                    100,
                    int((ProcessedTasks / max(1, TotalCount)) * 100),
                    os.path.basename(PlannedTarget),
                )
                continue

            FinalTarget: str = Decision.FinalPath
            bWasRenamed: bool = Decision.bWasRenamed
            FinalOutputLabel: str = os.path.basename(FinalTarget) or FinalTarget
            GroupStartPerf: float = time.perf_counter()
            GroupTotal: int = len(GroupItems)
            MergedDoc: Optional[pymupdf.Document] = None if InbDryRun else pymupdf.open()
            TempPath: str = ""
            SucceededItems: List[Tuple[TaskItem, int, float]] = []
            bGroupCancelled: bool = False

            try:
                for GroupIdx, Item in enumerate(GroupItems, start=1):
                    ItemStartPerf: float = time.perf_counter()
                    try:
                        InContext.CheckCancelled()
                    except TaskCancelledError:
                        pass
                    if InContext.CancelEvent.is_set():
                        bGroupCancelled = True
                        Item.Status = ETaskStatus.Cancelled
                        Item.Message = "合并过程中已停止"
                        InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                        ProcessedTasks += 1
                        ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                            TimestampText=NowTimestampText(),
                            TaskId=Item.TaskId,
                            SourceExcelPath=Item.SourceExcelPath,
                            ExcelRowNumber=Item.ExcelRowNumber,
                            FunctionType=EFunctionType.PdfMerge.value,
                            SourcePath=InContext.FormatLogPath(Item.ResolvedSourcePath),
                            TargetPath=InContext.FormatLogPath(PlannedTarget),
                            ActualPath="",
                            Status=Item.Status.value,
                            DetailMessage=Item.Message,
                            ElapsedSeconds=time.perf_counter() - ItemStartPerf,
                        )
                        continue

                    Item.Status = ETaskStatus.Running
                    Item.Message = f"正在合并至 {FinalOutputLabel} ({GroupIdx}/{GroupTotal})..."
                    InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)

                    SourcePdf: str = Item.ResolvedSourcePath
                    LongSourcePdf: str = ToWinLongPath(SourcePdf)
                    try:
                        if not os.path.isfile(LongSourcePdf):
                            raise TaskExecutionError(f"源 PDF 文件不存在：{InContext.FormatLogPath(SourcePdf)}")

                        with pymupdf.open(LongSourcePdf) as SrcDoc:
                            PageCount: int = len(SrcDoc)
                            if PageCount <= 0:
                                raise TaskExecutionError(f"源 PDF 无有效页面：{InContext.FormatLogPath(SourcePdf)}")
                            if not InbDryRun and MergedDoc is not None:
                                MergedDoc.insert_pdf(SrcDoc)

                        ElapsedItem: float = time.perf_counter() - ItemStartPerf
                        if InbDryRun:
                            RenameTag: str = "（目标冲突将重命名）" if bWasRenamed else ""
                            Item.Status = ETaskStatus.DryRun
                            Item.Message = (
                                f"[预览] 第 {GroupIdx}/{GroupTotal} 顺位，将合并 {PageCount} 页{RenameTag} -> "
                                f"{InContext.FormatLogPath(FinalTarget)}"
                            )
                            Item.ResolvedTargetPath = FinalTarget
                            InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                            InContext.EmitLog(ELogLevel.Info, f"任务 #{Item.TaskId} [预览通过] {Item.Message}")
                            ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                                TimestampText=NowTimestampText(),
                                TaskId=Item.TaskId,
                                SourceExcelPath=Item.SourceExcelPath,
                                ExcelRowNumber=Item.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=InContext.FormatLogPath(SourcePdf),
                                TargetPath=InContext.FormatLogPath(PlannedTarget),
                                ActualPath=InContext.FormatLogPath(FinalTarget),
                                Status=Item.Status.value,
                                DetailMessage=Item.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
                        else:
                            SucceededItems.append((Item, PageCount, ElapsedItem))
                    except Exception as Err:
                        Item.Status = ETaskStatus.Failed
                        Item.Message = f"读取/合并 PDF 失败：{Err}"
                        Item.ResolvedTargetPath = FinalTarget
                        InContext.EmitItemUpdate(Item.TaskId, Item.Status, Item.Message, FinalTarget)
                        InContext.EmitLog(ELogLevel.Error, f"任务 #{Item.TaskId} 失败：{Item.Message}")
                        ResultByTaskId[Item.TaskId] = ExecutionLogRow(
                            TimestampText=NowTimestampText(),
                            TaskId=Item.TaskId,
                            SourceExcelPath=Item.SourceExcelPath,
                            ExcelRowNumber=Item.ExcelRowNumber,
                            FunctionType=EFunctionType.PdfMerge.value,
                            SourcePath=InContext.FormatLogPath(SourcePdf),
                            TargetPath=InContext.FormatLogPath(PlannedTarget),
                            ActualPath="",
                            Status=Item.Status.value,
                            DetailMessage=Item.Message,
                            ElapsedSeconds=time.perf_counter() - ItemStartPerf,
                        )

                    ProcessedTasks += 1
                    GroupPercent: int = int((GroupIdx / max(1, GroupTotal)) * 100)
                    OverallPercent: int = int((ProcessedTasks / max(1, TotalCount)) * 100)
                    InContext.EmitProgress(ProcessedTasks, TotalCount, GroupPercent, OverallPercent, FinalOutputLabel)

                if not InbDryRun and MergedDoc is not None:
                    if bGroupCancelled or InContext.CancelEvent.is_set():
                        for PendingOkItem, _, ElapsedItem in SucceededItems:
                            PendingOkItem.Status = ETaskStatus.Cancelled
                            PendingOkItem.Message = "合并未落盘，已按用户请求停止"
                            InContext.EmitItemUpdate(
                                PendingOkItem.TaskId, PendingOkItem.Status, PendingOkItem.Message, FinalTarget
                            )
                            ResultByTaskId[PendingOkItem.TaskId] = ExecutionLogRow(
                                TimestampText=NowTimestampText(),
                                TaskId=PendingOkItem.TaskId,
                                SourceExcelPath=PendingOkItem.SourceExcelPath,
                                ExcelRowNumber=PendingOkItem.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=InContext.FormatLogPath(PendingOkItem.ResolvedSourcePath),
                                TargetPath=InContext.FormatLogPath(PlannedTarget),
                                ActualPath="",
                                Status=PendingOkItem.Status.value,
                                DetailMessage=PendingOkItem.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
                    elif SucceededItems:
                        LongFinalTarget: str = ToWinLongPath(FinalTarget)
                        if os.path.isdir(LongFinalTarget):
                            raise TaskExecutionError(
                                f"输出路径是已存在的文件夹，无法写入 PDF：{InContext.FormatLogPath(FinalTarget)}"
                            )
                        TargetDir: str = os.path.dirname(os.path.abspath(FinalTarget))
                        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
                        TempPath = os.path.join(TargetDir, f".__tpfmgr_pdf_{uuid.uuid4().hex}.pdf")
                        LongTempPath: str = ToWinLongPath(TempPath)
                        MergedDoc.save(LongTempPath)
                        MergedDoc.close()
                        MergedDoc = None

                        InContext.RunWithRetry(
                            InAction=lambda InTmp=LongTempPath, InDst=LongFinalTarget: os.replace(InTmp, InDst),
                            InContextDesc=f"落盘合并 PDF {InContext.FormatLogPath(FinalTarget)}",
                        )
                        TotalMergedPages: int = sum(PageCnt for _, PageCnt, _ in SucceededItems)
                        RenameNote: str = "（目标冲突已重命名）" if bWasRenamed else ""
                        InContext.EmitLog(
                            ELogLevel.Info,
                            f"PDF 合并完成{RenameNote}（共 {len(SucceededItems)} 个文件，{TotalMergedPages} 页）："
                            f"{InContext.FormatLogPath(FinalTarget)}",
                        )
                        for OrderNum, (OkItem, PageCnt, ElapsedItem) in enumerate(SucceededItems, start=1):
                            OkItem.Status = Decision.SuccessStatus
                            OkItem.Message = (
                                f"已按第 {OrderNum} 顺位合并（{PageCnt} 页）{RenameNote}至 "
                                f"{InContext.FormatLogPath(FinalTarget)}"
                            )
                            OkItem.ResolvedTargetPath = FinalTarget
                            InContext.EmitItemUpdate(OkItem.TaskId, OkItem.Status, OkItem.Message, FinalTarget)
                            ResultByTaskId[OkItem.TaskId] = ExecutionLogRow(
                                TimestampText=NowTimestampText(),
                                TaskId=OkItem.TaskId,
                                SourceExcelPath=OkItem.SourceExcelPath,
                                ExcelRowNumber=OkItem.ExcelRowNumber,
                                FunctionType=EFunctionType.PdfMerge.value,
                                SourcePath=InContext.FormatLogPath(OkItem.ResolvedSourcePath),
                                TargetPath=InContext.FormatLogPath(PlannedTarget),
                                ActualPath=InContext.FormatLogPath(FinalTarget),
                                Status=OkItem.Status.value,
                                DetailMessage=OkItem.Message,
                                ElapsedSeconds=ElapsedItem,
                            )
            except Exception as SaveErr:
                ErrMsg: str = f"保存合并 PDF 失败（{InContext.FormatLogPath(FinalTarget)}）：{SaveErr}"
                InContext.EmitLog(ELogLevel.Error, ErrMsg)
                for FailItem, _, _ in SucceededItems:
                    FailItem.Status = ETaskStatus.Failed
                    FailItem.Message = ErrMsg
                    FailItem.ResolvedTargetPath = FinalTarget
                    InContext.EmitItemUpdate(FailItem.TaskId, FailItem.Status, FailItem.Message, FinalTarget)
                    ResultByTaskId[FailItem.TaskId] = ExecutionLogRow(
                        TimestampText=NowTimestampText(),
                        TaskId=FailItem.TaskId,
                        SourceExcelPath=FailItem.SourceExcelPath,
                        ExcelRowNumber=FailItem.ExcelRowNumber,
                        FunctionType=EFunctionType.PdfMerge.value,
                        SourcePath=InContext.FormatLogPath(FailItem.ResolvedSourcePath),
                        TargetPath=InContext.FormatLogPath(PlannedTarget),
                        ActualPath="",
                        Status=FailItem.Status.value,
                        DetailMessage=ErrMsg,
                        ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                    )
            finally:
                if MergedDoc is not None:
                    try:
                        MergedDoc.close()
                    except Exception:
                        pass
                if TempPath and os.path.exists(ToWinLongPath(TempPath)):
                    try:
                        os.remove(ToWinLongPath(TempPath))
                    except OSError:
                        pass

        OrderedResults: List[ExecutionLogRow] = [
            ResultByTaskId[Item.TaskId] for Item in InTasks if Item.TaskId in ResultByTaskId
        ]
        if InContext.CancelEvent.is_set():
            InContext.EmitLog(ELogLevel.Warn, "PDF 合并批量任务已按用户请求停止。")
        else:
            InContext.EmitLog(ELogLevel.Info, f"PDF 合并批量任务全部处理完毕，共处理 {len(OrderedResults)} 项。")
        return OrderedResults
