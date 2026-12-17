# -*- coding: utf-8 -*-
"""表格合并核心执行引擎：按目标分组、MergeOrder 排序、异构表头对齐、样式保真与首行超链接。"""

from datetime import datetime
import os
import threading
import time
from typing import Callable, Dict, List, Optional, Set, Tuple
import uuid

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from src.Core.Constants import EConflictPolicy, EFunctionType, ELogLevel, ETableReviewStatus, ETaskStatus
from src.Core.Exceptions import TaskCancelledError
from src.Core.Models import ExecutionLogRow, LogRecordEntry, TaskProgressSnapshot
from src.Core.PathResolver import FormatPathForLog, PathResolver, ToWinLongPath
from src.Core.TableMergeModels import (
    CellSnapshot,
    CellStyleInfo,
    TableMergeConfig,
    TableMergeProject,
    TableSheetSnapshot,
)
from src.Services.TableMergeSnapshotService import _StyleObjectCache
from src.Services.TableRecognizer import CleanAndDeduplicateHeaders


kMaxExcelHyperlinkLength: int = 255  # Excel 对外部文件超链接地址的安全长度上限


def _NowText() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _BuildSourceHyperlink(
    InSourceFilePath: str,
    InSheetName: str,
    InRowNumber: int,
    InbIsCsv: bool,
) -> Tuple[str, str]:
    """构建源文件定位超链接；返回 (HyperlinkTarget, ExtraWarningNote)。"""
    PosixPath: str = os.path.abspath(InSourceFilePath).replace("\\", "/")
    if InbIsCsv:
        LinkUrl: str = f"file:///{PosixPath}"
        Note: str = "CSV 无工作表概念，首行超链接已指向 CSV 文件本身"
    else:
        EscapedSheet: str = InSheetName.replace("'", "''")
        LinkUrl = f"file:///{PosixPath}#'{EscapedSheet}'!A{InRowNumber}"
        Note = ""

    if len(LinkUrl) > kMaxExcelHyperlinkLength:
        return "", f"源路径超长({len(LinkUrl)}字符)，超过 Excel 超链接长度限制，已跳过添加超链接"
    return LinkUrl, Note


class TableMergeEngine:
    """负责将审批通过的内存工作表快照按异构表头对齐合并并原子落盘输出。"""

    def __init__(
        self,
        InOptProgressCallback: Optional[Callable[[TaskProgressSnapshot], None]] = None,
        InOptLogCallback: Optional[Callable[[LogRecordEntry], None]] = None,
        InOptShowLongPathPrefixInLog: bool = False,
    ) -> None:
        self._ProgressCallback = InOptProgressCallback
        self._LogCallback = InOptLogCallback
        self._bShowLongPathPrefixInLog: bool = InOptShowLongPathPrefixInLog

    def _FmtLogPath(self, InPath: str) -> str:
        return FormatPathForLog(InPath, self._bShowLongPathPrefixInLog)

    def _EmitLog(self, InLevel: ELogLevel, InMessage: str) -> None:
        if self._LogCallback is not None:
            self._LogCallback(LogRecordEntry(TimestampText=_NowText(), Level=InLevel, Message=InMessage))

    def _EmitProgress(self, InIdx: int, InTotal: int, InItemPct: int, InOverallPct: int, InLabel: str) -> None:
        if self._ProgressCallback is not None:
            self._ProgressCallback(
                TaskProgressSnapshot(
                    CurrentTaskIndex=InIdx,
                    TotalTaskCount=InTotal,
                    CurrentItemPercent=max(0, min(100, InItemPct)),
                    OverallPercent=max(0, min(100, InOverallPct)),
                    CurrentItemLabel=InLabel,
                )
            )

    def ExecuteMergeForApproved(
        self,
        InOutProject: TableMergeProject,
        InSelectedRecordIds: Set[str],
        InConflictPolicy: EConflictPolicy,
        InbDryRun: bool,
        InCancelEvent: threading.Event,
    ) -> List[ExecutionLogRow]:
        """
        Description:
            对用户在审批窗口“已审批”标签页中勾选的工作表执行异构表头合并。
            同目标保存路径的工作表自动归组并严格按 MergeOrder 升序合并，相同表头列对齐、新表头在右侧追加，
            剔除表尾杂项行及以下内容；保留原数值与单元格格式，仅在每个源表首行按需添加源文件超链接。
            成功合并后原地将对应快照状态更新为 ETableReviewStatus.Executed。
        Arguments:
            InOutProject - Mutates: TableMergeProject，当前审批项目对象（成功后更新工作表状态）。
            InSelectedRecordIds - Supplies: Set[str]，用户勾选参与本次合并的 RecordId 集合。
            InConflictPolicy - Supplies: EConflictPolicy，目标输出文件已存在时的冲突策略（覆盖/重命名/跳过）。
            InbDryRun - Supplies: bool，为 True 时仅校验与模拟统计，不写出物理文件也不变更状态。
            InCancelEvent - Supplies: threading.Event，置位时尽快中断合并并清理临时文件。
        Return:
            List[ExecutionLogRow]，本次合并的全部执行结果明细行（含附加提示 ExtraNote）。
        Environment:
            可在主线程或后台工作线程调用；写出目标文件采用同目录临时文件原子替换。
        """
        # 筛选已审批且被勾选的工作表，按目标输出路径分组并按 MergeOrder 排序
        SelectedSheets: List[TableSheetSnapshot] = [
            Sheet
            for Sheet in InOutProject.Sheets
            if Sheet.RecordId in InSelectedRecordIds and Sheet.Status == ETableReviewStatus.Approved
        ]
        if not SelectedSheets:
            return []

        Groups: Dict[str, List[TableSheetSnapshot]] = {}
        for Sheet in sorted(SelectedSheets, key=lambda InS: (InS.MergeOrder, InS.OriginalOrder)):
            GroupKey: str = os.path.normcase(os.path.abspath(Sheet.TargetOutputPath))
            Groups.setdefault(GroupKey, []).append(Sheet)

        Config: TableMergeConfig = InOutProject.Config
        TotalSheets: int = len(SelectedSheets)
        ProcessedSheets: int = 0
        ResultRows: List[ExecutionLogRow] = []

        # 逐目标输出文件执行异构表头合并与原子落盘
        for GroupSheets in Groups.values():
            PlannedTarget: str = GroupSheets[0].TargetOutputPath
            TargetLabel: str = os.path.basename(PlannedTarget) or PlannedTarget
            FirstSourceName: str = os.path.basename(GroupSheets[0].SourceFilePath)
            GroupStartPerf: float = time.perf_counter()

            if InCancelEvent.is_set():
                for Sheet in GroupSheets:
                    ProcessedSheets += 1
                    ResultRows.append(
                        ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Sheet.MergeOrder,
                            SourceExcelPath=InOutProject.SnapshotPath,
                            ExcelRowNumber=Sheet.SourceExcelRow,
                            FunctionType=EFunctionType.TableMerge.value,
                            SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                            TargetPath=self._FmtLogPath(PlannedTarget),
                            ActualPath="",
                            Status=ETaskStatus.Cancelled.value,
                            DetailMessage="合并开始前已停止",
                            ElapsedSeconds=0.0,
                            ExtraNote="；".join(Sheet.ExtraNotes),
                        )
                    )
                continue

            # 处理输出文件冲突策略（覆盖 / 重命名 / 跳过）
            FinalTarget: str = PlannedTarget
            bWasRenamed: bool = False
            if os.path.exists(ToWinLongPath(PlannedTarget)):
                if InConflictPolicy == EConflictPolicy.Skip:
                    for Sheet in GroupSheets:
                        ProcessedSheets += 1
                        ResultRows.append(
                            ExecutionLogRow(
                                TimestampText=_NowText(),
                                TaskId=Sheet.MergeOrder,
                                SourceExcelPath=InOutProject.SnapshotPath,
                                ExcelRowNumber=Sheet.SourceExcelRow,
                                FunctionType=EFunctionType.TableMerge.value,
                                SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                                TargetPath=self._FmtLogPath(PlannedTarget),
                                ActualPath="",
                                Status=ETaskStatus.Skipped.value,
                                DetailMessage=f"目标文件已存在，按策略跳过：{self._FmtLogPath(PlannedTarget)}",
                                ElapsedSeconds=0.0,
                                ExtraNote="；".join(Sheet.ExtraNotes),
                            )
                        )
                    self._EmitLog(ELogLevel.Warn, f"目标合并文件已存在，整组跳过：{self._FmtLogPath(PlannedTarget)}")
                    continue
                if InConflictPolicy == EConflictPolicy.Rename:
                    FinalTarget = PathResolver.BuildConflictRenamedPath(
                        InTargetPath=PlannedTarget,
                        InSourceName=FirstSourceName,
                        InbIsDirectory=False,
                        InExistsChecker=lambda InP: os.path.exists(ToWinLongPath(InP)),
                    )
                    bWasRenamed = True

            # 组装全局有序表头与每张表的映射数据行
            SourcePrefixCols: List[str] = []
            if Config.bAttachSourceCols:
                if Config.bAttachSourceFile:
                    SourcePrefixCols.append("来源文件")
                if Config.bAttachSourceSheet:
                    SourcePrefixCols.append("来源工作表")
                if Config.bAttachSourceRow:
                    SourcePrefixCols.append("来源行号")

            DataHeaders: List[str] = []
            DataHeaderIndexMap: Dict[str, int] = {}
            DataHeaderStyles: Dict[str, CellStyleInfo] = {}
            PreparedSheetBlocks: List[
                Tuple[TableSheetSnapshot, List[str], List[int], List[Tuple[int, List[CellSnapshot]]]]
            ] = []

            for Sheet in GroupSheets:
                HeaderIdx: int = max(1, min(Sheet.HeaderRow, max(1, len(Sheet.Rows))))
                FooterIdx: int = max(HeaderIdx + 1, min(Sheet.FooterRow, len(Sheet.Rows) + 1))
                HeaderCells: List[CellSnapshot] = Sheet.Rows[HeaderIdx - 1] if Sheet.Rows else []
                DataSlice: List[Tuple[int, List[CellSnapshot]]] = [
                    (RowNum, Sheet.Rows[RowNum - 1])
                    for RowNum in range(HeaderIdx + 1, FooterIdx)
                    if RowNum <= len(Sheet.Rows)
                ]

                SheetColNames, SheetColIndices, _ = CleanAndDeduplicateHeaders(
                    HeaderCells, [RowCells for _, RowCells in DataSlice]
                )
                for LocalIdx, ColName in enumerate(SheetColNames):
                    if ColName not in DataHeaderIndexMap:
                        DataHeaderIndexMap[ColName] = len(DataHeaders)
                        DataHeaders.append(ColName)
                        SrcColIdx: int = SheetColIndices[LocalIdx]
                        if SrcColIdx < len(HeaderCells):
                            DataHeaderStyles[ColName] = HeaderCells[SrcColIdx].Style
                        else:
                            DataHeaderStyles[ColName] = CellStyleInfo()

                PreparedSheetBlocks.append((Sheet, SheetColNames, SheetColIndices, DataSlice))

            FullHeaders: List[str] = SourcePrefixCols + DataHeaders

            if InbDryRun:
                for Sheet, _, _, DataSlice in PreparedSheetBlocks:
                    ProcessedSheets += 1
                    ResultRows.append(
                        ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Sheet.MergeOrder,
                            SourceExcelPath=InOutProject.SnapshotPath,
                            ExcelRowNumber=Sheet.SourceExcelRow,
                            FunctionType=EFunctionType.TableMerge.value,
                            SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                            TargetPath=self._FmtLogPath(PlannedTarget),
                            ActualPath=self._FmtLogPath(FinalTarget),
                            Status=ETaskStatus.DryRun.value,
                            DetailMessage=f"[预览] 将合并 {len(DataSlice)} 行数据（共 {len(FullHeaders)} 列）-> {self._FmtLogPath(FinalTarget)}",
                            ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                            ExtraNote="；".join(Sheet.ExtraNotes),
                        )
                    )
                continue

            # 写入输出工作簿并原子落盘
            TempPath: str = ""
            OutWb: Optional[openpyxl.Workbook] = None
            StyleCache: _StyleObjectCache = _StyleObjectCache()
            SheetExtraNotesMap: Dict[str, List[str]] = {}

            try:
                OutWb = openpyxl.Workbook()
                OutWs = OutWb.active
                OutWs.title = "合并结果"

                # 写入合并后的表头行：数据列沿用首个找到该表头的源表头格式与数值格式，不强行覆盖
                PrefixColCount: int = len(SourcePrefixCols)
                for ColIdx, ColName in enumerate(FullHeaders, start=1):
                    HCell = OutWs.cell(row=1, column=ColIdx, value=ColName)
                    if ColIdx > PrefixColCount:
                        OrigStyle: CellStyleInfo = DataHeaderStyles.get(ColName, CellStyleInfo())
                        StyleCache.ApplyToCell(HCell, OrigStyle, Config.bPreserveCellStyle)
                OutWs.freeze_panes = "A2"

                CurrentOutRow: int = 2
                SourceRowColPos: int = (
                    SourcePrefixCols.index("来源行号") + 1 if "来源行号" in SourcePrefixCols else 1
                )

                for BlockIdx, (Sheet, SheetColNames, SheetColIndices, DataSlice) in enumerate(
                    PreparedSheetBlocks, start=1
                ):
                    if InCancelEvent.is_set():
                        raise TaskCancelledError("用户主动停止表格合并")

                    NotesForSheet: List[str] = list(Sheet.ExtraNotes)
                    bFirstRowLinkAdded: bool = False

                    for SrcRowNum, RowCells in DataSlice:
                        if InCancelEvent.is_set():
                            raise TaskCancelledError("用户主动停止表格合并")

                        # 写入可选来源追踪列
                        PrefixWriteCol: int = 1
                        if Config.bAttachSourceCols:
                            if Config.bAttachSourceFile:
                                OutWs.cell(
                                    row=CurrentOutRow,
                                    column=PrefixWriteCol,
                                    value=os.path.basename(Sheet.SourceFilePath),
                                )
                                PrefixWriteCol += 1
                            if Config.bAttachSourceSheet:
                                OutWs.cell(
                                    row=CurrentOutRow,
                                    column=PrefixWriteCol,
                                    value=Sheet.SourceSheetName,
                                )
                                PrefixWriteCol += 1
                            if Config.bAttachSourceRow:
                                OutWs.cell(
                                    row=CurrentOutRow,
                                    column=PrefixWriteCol,
                                    value=SrcRowNum,
                                )
                                PrefixWriteCol += 1

                        # 按列名映射到目标列写入数据与格式
                        for LocalIdx, ColName in enumerate(SheetColNames):
                            SrcColIdx: int = SheetColIndices[LocalIdx]
                            DstColPos: int = PrefixColCount + DataHeaderIndexMap[ColName] + 1
                            CellSnap: CellSnapshot = (
                                RowCells[SrcColIdx] if SrcColIdx < len(RowCells) else CellSnapshot()
                            )
                            OutCell = OutWs.cell(row=CurrentOutRow, column=DstColPos, value=CellSnap.Value)
                            StyleCache.ApplyToCell(OutCell, CellSnap.Style, Config.bPreserveCellStyle)

                        # 仅在该工作表被合并的第 1 条数据行上按需添加源文件超链接
                        if Config.bAttachSourceCols and Config.bAddFirstRowHyperlink and not bFirstRowLinkAdded:
                            LinkUrl, LinkNote = _BuildSourceHyperlink(
                                InSourceFilePath=Sheet.SourceFilePath,
                                InSheetName=Sheet.SourceSheetName,
                                InRowNumber=SrcRowNum,
                                InbIsCsv=Sheet.bIsCsv,
                            )
                            if LinkUrl:
                                LinkCell = OutWs.cell(row=CurrentOutRow, column=SourceRowColPos)
                                LinkCell.hyperlink = LinkUrl
                                LinkCell.font = Font(
                                    name="Microsoft YaHei",
                                    size=10,
                                    color="268BD2",
                                    underline="single",
                                )
                            if LinkNote:
                                NotesForSheet.append(LinkNote)
                            bFirstRowLinkAdded = True

                        CurrentOutRow += 1

                    SheetExtraNotesMap[Sheet.RecordId] = NotesForSheet
                    ProcessedSheets += 1
                    GroupPct: int = int((BlockIdx / max(1, len(PreparedSheetBlocks))) * 100)
                    OverallPct: int = int((ProcessedSheets / max(1, TotalSheets)) * 100)
                    self._EmitProgress(ProcessedSheets, TotalSheets, GroupPct, OverallPct, TargetLabel)

                # 原子保存合并后的目标 .xlsx 文件
                TargetDir: str = os.path.dirname(os.path.abspath(FinalTarget))
                os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
                TempPath = os.path.join(TargetDir, f".__tpfmgr_merge_{uuid.uuid4().hex}_{TargetLabel}")
                LongTemp: str = ToWinLongPath(TempPath)
                LongFinal: str = ToWinLongPath(FinalTarget)

                OutWb.save(LongTemp)
                OutWb.close()
                OutWb = None
                os.replace(LongTemp, LongFinal)

                SuccessStatus: ETaskStatus = ETaskStatus.SuccessRenamed if bWasRenamed else ETaskStatus.Success
                ElapsedGroup: float = time.perf_counter() - GroupStartPerf
                self._EmitLog(
                    ELogLevel.Info,
                    f"表格合并完成（{len(PreparedSheetBlocks)} 张表，共 {CurrentOutRow - 2} 行数据）：{self._FmtLogPath(FinalTarget)}",
                )

                for Sheet, _, _, DataSlice in PreparedSheetBlocks:
                    Sheet.Status = ETableReviewStatus.Executed
                    ResultRows.append(
                        ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Sheet.MergeOrder,
                            SourceExcelPath=InOutProject.SnapshotPath,
                            ExcelRowNumber=Sheet.SourceExcelRow,
                            FunctionType=EFunctionType.TableMerge.value,
                            SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                            TargetPath=self._FmtLogPath(PlannedTarget),
                            ActualPath=self._FmtLogPath(FinalTarget),
                            Status=SuccessStatus.value,
                            DetailMessage=(
                                f"已合并 {len(DataSlice)} 行"
                                + ("（目标冲突已重命名）" if bWasRenamed else "")
                                + f" -> {self._FmtLogPath(FinalTarget)}"
                            ),
                            ElapsedSeconds=ElapsedGroup,
                            ExtraNote="；".join(SheetExtraNotesMap.get(Sheet.RecordId, Sheet.ExtraNotes)),
                        )
                    )
            except TaskCancelledError:
                for Sheet, _, _, _ in PreparedSheetBlocks:
                    ResultRows.append(
                        ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Sheet.MergeOrder,
                            SourceExcelPath=InOutProject.SnapshotPath,
                            ExcelRowNumber=Sheet.SourceExcelRow,
                            FunctionType=EFunctionType.TableMerge.value,
                            SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                            TargetPath=self._FmtLogPath(PlannedTarget),
                            ActualPath="",
                            Status=ETaskStatus.Cancelled.value,
                            DetailMessage="合并已中断，临时文件已清理",
                            ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                            ExtraNote="；".join(Sheet.ExtraNotes),
                        )
                    )
            except Exception as Err:
                ErrMsg: str = f"表格合并输出失败（{self._FmtLogPath(FinalTarget)}）：{Err}"
                self._EmitLog(ELogLevel.Error, ErrMsg)
                for Sheet, _, _, _ in PreparedSheetBlocks:
                    ResultRows.append(
                        ExecutionLogRow(
                            TimestampText=_NowText(),
                            TaskId=Sheet.MergeOrder,
                            SourceExcelPath=InOutProject.SnapshotPath,
                            ExcelRowNumber=Sheet.SourceExcelRow,
                            FunctionType=EFunctionType.TableMerge.value,
                            SourcePath=self._FmtLogPath(f"{Sheet.SourceFilePath} [{Sheet.SourceSheetName}]"),
                            TargetPath=self._FmtLogPath(PlannedTarget),
                            ActualPath="",
                            Status=ETaskStatus.Failed.value,
                            DetailMessage=ErrMsg,
                            ElapsedSeconds=time.perf_counter() - GroupStartPerf,
                            ExtraNote="；".join(Sheet.ExtraNotes),
                        )
                    )
            finally:
                if OutWb is not None:
                    try:
                        OutWb.close()
                    except Exception:
                        pass
                if TempPath and os.path.exists(ToWinLongPath(TempPath)):
                    try:
                        os.remove(ToWinLongPath(TempPath))
                    except OSError:
                        pass

        return ResultRows
