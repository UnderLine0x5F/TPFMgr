# -*- coding: utf-8 -*-
"""Excel 模板生成、任务表解析导入与运行日志导出服务。"""

from datetime import datetime
import os
from typing import List, Sequence, Tuple
import uuid

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from src.Core.Constants import (
    EFunctionType,
    ETaskStatus,
    kAppName,
    kFunctionHeadersMap,
    kResultLogHeaders,
)
from src.Core.Exceptions import ExcelFormatError, PathValidationError
from src.Core.Models import ExecutionLogRow, TaskItem
from src.Core.PathEnvironment import PathEnvironment
from src.Core.PathResolver import NormalizeCellText, PathResolver, ToWinLongPath


# 导出/模板 Excel 采用与 Solarized Light 呼应的柔和表头与状态底色
kExcelHeaderFillHex: str = "EEE8D5"
kExcelHeaderFontHex: str = "586E75"
kExcelSuccessFillHex: str = "E8F4E5"
kExcelRenamedFillHex: str = "E3F2FD"
kExcelFailedFillHex: str = "FCE4E4"
kExcelWarnFillHex: str = "FDF3D7"


class ExcelService:
    """负责 .xlsx 模板原子生成、任务导入解析及运行明细日志导出。"""

    @staticmethod
    def _SaveWorkbookAtomically(InWorkbook: openpyxl.Workbook, InTargetPath: str) -> None:
        """先写入同目录临时文件再执行原子替换，防止异常中断损坏目标文件。"""
        TargetDir: str = os.path.dirname(os.path.abspath(InTargetPath))
        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)
        TempFileName: str = f".__tmp_{uuid.uuid4().hex}_{os.path.basename(InTargetPath)}"
        TempFilePath: str = os.path.join(TargetDir, TempFileName)
        LongTempPath: str = ToWinLongPath(TempFilePath)
        LongTargetPath: str = ToWinLongPath(InTargetPath)
        try:
            InWorkbook.save(LongTempPath)
            os.replace(LongTempPath, LongTargetPath)
        except Exception:
            if os.path.exists(LongTempPath):
                try:
                    os.remove(LongTempPath)
                except OSError:
                    pass
            raise

    @staticmethod
    def _ApplyHeaderStyle(InWorksheet: object, InHeaders: Sequence[str]) -> None:
        """统一美化 Excel 第 1 行表头并冻结首行。"""
        HeaderFill: PatternFill = PatternFill(
            start_color=kExcelHeaderFillHex,
            end_color=kExcelHeaderFillHex,
            fill_type="solid",
        )
        HeaderFont: Font = Font(name="Microsoft YaHei", size=10, bold=True, color=kExcelHeaderFontHex)
        HeaderAlign: Alignment = Alignment(horizontal="center", vertical="center")

        for ColIdx, HeaderText in enumerate(InHeaders, start=1):
            Cell = InWorksheet.cell(row=1, column=ColIdx, value=HeaderText)
            Cell.fill = HeaderFill
            Cell.font = HeaderFont
            Cell.alignment = HeaderAlign
            ColumnLetter: str = openpyxl.utils.get_column_letter(ColIdx)
            InWorksheet.column_dimensions[ColumnLetter].width = max(24, len(HeaderText) * 3 + 8)

        InWorksheet.row_dimensions[1].height = 24
        InWorksheet.freeze_panes = "A2"

    @classmethod
    def GenerateTemplate(cls, InFunctionType: EFunctionType, InOptTemplateDir: str = "") -> str:
        """
        Description:
            在指定模板目录下生成带时间戳命名（{功能名}_模板_YYYYMMDD_HHMMSS.xlsx）的空白标准表头模板，
            同秒内重复生成自动追加递增序号防覆盖，采用临时文件原子落盘。
        Arguments:
            InFunctionType - Supplies: EFunctionType，目标功能类型枚举。
            InOptTemplateDir - Optionally supplies: str，自定义模板目录；为空时回退默认 template 目录。
        Return:
            str，已落盘的模板 .xlsx 文件完整路径。
        Environment:
            要求目标目录具备写权限；生成的 Workbook 在函数返回前由本函数负责关闭释放。
        """
        # 确保目录存在并生成防同秒重名的目标文件名
        TemplateDir: str = InOptTemplateDir if InOptTemplateDir else PathEnvironment.GetTemplateDir()
        os.makedirs(TemplateDir, exist_ok=True)

        Headers: Tuple[str, ...] = kFunctionHeadersMap[InFunctionType]
        TimeStamp: str = datetime.now().strftime("%Y%m%d_%H%M%S")
        BaseFileName: str = f"{InFunctionType.value}_模板_{TimeStamp}.xlsx"
        CandidatePath: str = os.path.join(TemplateDir, BaseFileName)

        Counter: int = 1
        while os.path.exists(CandidatePath):
            CandidatePath = os.path.join(
                TemplateDir,
                f"{InFunctionType.value}_模板_{TimeStamp}_{Counter}.xlsx",
            )
            Counter += 1

        # 写入表头样式并执行原子落盘
        Workbook: openpyxl.Workbook = openpyxl.Workbook()
        Worksheet = Workbook.active
        Worksheet.title = InFunctionType.value
        cls._ApplyHeaderStyle(Worksheet, Headers)

        cls._SaveWorkbookAtomically(Workbook, CandidatePath)
        Workbook.close()
        return CandidatePath

    @classmethod
    def ParseTasksFromExcel(
        cls,
        InExcelPath: str,
        InFunctionType: EFunctionType,
        InStartTaskId: int,
        InOptUseArchiveNameFolder: bool = False,
    ) -> List[TaskItem]:
        """
        Description:
            以只读流式模式解析用户拖入的 .xlsx 参数表。支持表头不在第 1 行（逐行按整单元格精确匹配
            定位首个命中标准表头字段的行）以及缺少部分表头列（缺失列在数据行中统一视作空字符串）；
            单行路径规则非法不会中断整个文件导入，而是标记为 ETaskStatus.Invalid；若文件损坏或全表
            未命中任何该功能标准表头字段则抛出 ExcelFormatError。
        Arguments:
            InExcelPath - Supplies: str，待解析的 .xlsx 文件路径。
            InFunctionType - Supplies: EFunctionType，当前激活的功能类型。
            InStartTaskId - Supplies: int，本次导入起始分配的任务序号。
            InOptUseArchiveNameFolder - Optionally supplies: bool，批量解压时是否以压缩包名建立子目录。
        Return:
            List[TaskItem]，跳过全空行后的解析任务列表（含合法与参数错误条目）。
        Environment:
            无线程限制；内部通过 try/finally 确保只读 Workbook 句柄成对关闭。
        """
        # 校验文件存在性与扩展名
        LongExcelPath: str = ToWinLongPath(InExcelPath)
        if not os.path.isfile(LongExcelPath):
            raise ExcelFormatError(f"文件不存在或不是有效文件：{InExcelPath}")

        if not InExcelPath.lower().endswith(".xlsx"):
            raise ExcelFormatError(f"仅支持 .xlsx 格式文件：{os.path.basename(InExcelPath)}")

        ExpectedHeaders: Tuple[str, ...] = kFunctionHeadersMap[InFunctionType]
        ExpectedHeaderSet = set(ExpectedHeaders)
        try:
            Workbook: openpyxl.Workbook = openpyxl.load_workbook(
                filename=LongExcelPath,
                read_only=True,
                data_only=True,
            )
        except Exception as Err:
            raise ExcelFormatError(f"无法读取 Excel 文件（可能已损坏或被加密）：{Err}") from Err

        # 逐行按整单元格精确匹配定位表头行，缺失的表头列默认视作空值
        try:
            Worksheet = Workbook.active
            RowIterator = Worksheet.iter_rows(values_only=True)

            HeaderIndexMap = {}
            HeaderRowNumber: int = 0
            for PhysicalRowNum, RowValues in enumerate(RowIterator, start=1):
                if RowValues is None:
                    continue
                NormalizedCells: List[str] = [NormalizeCellText(Val) for Val in RowValues]
                MatchedMap = {}
                for ColIdx, CellText in enumerate(NormalizedCells):
                    # 仅整单元格精确匹配，绝不匹配包含表头子串的说明文字
                    if CellText in ExpectedHeaderSet and CellText not in MatchedMap:
                        MatchedMap[CellText] = ColIdx
                if MatchedMap:
                    HeaderIndexMap = MatchedMap
                    HeaderRowNumber = PhysicalRowNum
                    break

            if not HeaderIndexMap:
                raise ExcelFormatError(
                    f"未定位到有效表头行！当前功能【{InFunctionType.value}】期望包含以下任意标准表头"
                    f"（需整单元格精确匹配）：{list(ExpectedHeaders)}"
                )

            # 从表头行的下一行开始提取数据，未出现的表头列统一视作空字符串
            TaskList: List[TaskItem] = []
            NextTaskId: int = InStartTaskId

            for RowNumber, RowValues in enumerate(RowIterator, start=HeaderRowNumber + 1):
                if RowValues is None:
                    continue
                ExtractedFields: Tuple[str, ...] = tuple(
                    NormalizeCellText(RowValues[HeaderIndexMap[ColName]])
                    if (ColName in HeaderIndexMap and HeaderIndexMap[ColName] < len(RowValues))
                    else ""
                    for ColName in ExpectedHeaders
                )
                # 跳过全空行
                if all(not Field for Field in ExtractedFields):
                    continue

                Item: TaskItem = cls.BuildTaskItemFromRawFields(
                    InTaskId=NextTaskId,
                    InFunctionType=InFunctionType,
                    InSourceExcelPath=InExcelPath,
                    InExcelRowNumber=RowNumber,
                    InRawFields=ExtractedFields,
                    InOptUseArchiveNameFolder=InOptUseArchiveNameFolder,
                )
                TaskList.append(Item)
                NextTaskId += 1

            return TaskList
        finally:
            Workbook.close()

    @staticmethod
    def BuildTaskItemFromRawFields(
        InTaskId: int,
        InFunctionType: EFunctionType,
        InSourceExcelPath: str,
        InExcelRowNumber: int,
        InRawFields: Tuple[str, ...],
        InOptUseArchiveNameFolder: bool = False,
    ) -> TaskItem:
        """
        Description:
            依据当前功能类型调用 PathResolver 解析单行原始单元格文本并生成 TaskItem。
            路径校验失败时捕获 PathValidationError 并写入 Invalid 状态与原因，不向外抛出异常。
        Arguments:
            InTaskId - Supplies: int，分配给该任务的唯一递增序号。
            InFunctionType - Supplies: EFunctionType，目标功能类型。
            InSourceExcelPath - Supplies: str，来源 .xlsx 文件路径。
            InExcelRowNumber - Supplies: int，该行在原 Excel 中的物理行号（从 2 开始）。
            InRawFields - Supplies: Tuple[str, ...]，按标准表头顺序提取的单元格文本元组。
            InOptUseArchiveNameFolder - Optionally supplies: bool，批量解压时是否以压缩包名建子目录。
        Return:
            TaskItem，解析并标记好初始状态（Pending 或 Invalid）的任务对象。
        Environment: None
        """
        Item: TaskItem = TaskItem(
            TaskId=InTaskId,
            FunctionType=InFunctionType,
            SourceExcelPath=InSourceExcelPath,
            ExcelRowNumber=InExcelRowNumber,
            RawFields=InRawFields,
        )
        try:
            if InFunctionType == EFunctionType.BatchCopy:
                SourcePath: str = PathResolver.ResolveSourcePath(
                    InRawPath=InRawFields[0],
                    InRawFileName=InRawFields[1],
                    InOptPathLabel="原路径",
                    InOptFileLabel="原文件",
                )
                TargetPath: str = PathResolver.ResolveCopyTargetPath(
                    InResolvedSourcePath=SourcePath,
                    InRawSavePath=InRawFields[2],
                    InRawSaveFileName=InRawFields[3],
                )
                Item.ResolvedSourcePath = SourcePath
                Item.ResolvedTargetPath = TargetPath
            elif InFunctionType == EFunctionType.BatchDelete:
                DeletePath: str = PathResolver.ResolveDeleteTargetPath(
                    InRawDeletePath=InRawFields[0],
                    InRawDeleteFileName=InRawFields[1],
                )
                Item.ResolvedSourcePath = DeletePath
                Item.ResolvedTargetPath = ""
            elif InFunctionType == EFunctionType.BatchExtract:
                ArchivePath, ExtractDir = PathResolver.ResolveExtractPaths(
                    InRawArchivePath=InRawFields[0],
                    InRawArchiveFileName=InRawFields[1],
                    InRawExtractTo=InRawFields[2],
                    InbUseArchiveNameFolder=InOptUseArchiveNameFolder,
                )
                Item.ResolvedSourcePath = ArchivePath
                Item.ResolvedTargetPath = ExtractDir
            elif InFunctionType == EFunctionType.BatchCompress:
                SourcePath, ArchivePath = PathResolver.ResolveCompressPaths(
                    InRawSourcePath=InRawFields[0],
                    InRawSourceFileName=InRawFields[1],
                    InRawArchivePath=InRawFields[2],
                    InRawArchiveFileName=InRawFields[3],
                )
                Item.ResolvedSourcePath = SourcePath
                Item.ResolvedTargetPath = ArchivePath
            elif InFunctionType == EFunctionType.PdfMerge:
                SourcePdfPath, OutputPdfPath = PathResolver.ResolvePdfMergePaths(
                    InRawPdfPath=InRawFields[0],
                    InRawPdfFileName=InRawFields[1],
                    InRawOutputPdfPath=InRawFields[2],
                    InRawOutputPdfFileName=InRawFields[3],
                )
                Item.ResolvedSourcePath = SourcePdfPath
                Item.ResolvedTargetPath = OutputPdfPath
            elif InFunctionType == EFunctionType.TableMerge:
                SourceTablePath, OutputTablePath = PathResolver.ResolveTableMergePaths(
                    InRawSourcePath=InRawFields[0],
                    InRawSourceFileName=InRawFields[1],
                    InRawSavePath=InRawFields[2],
                    InRawSaveFileName=InRawFields[3],
                )
                Item.ResolvedSourcePath = SourceTablePath
                Item.ResolvedTargetPath = OutputTablePath
            else:
                raise PathValidationError(f"不支持的功能类型：{InFunctionType}")

            Item.Status = ETaskStatus.Pending
            Item.Message = "就绪"
        except PathValidationError as Err:
            Item.Status = ETaskStatus.Invalid
            Item.Message = str(Err)

        return Item

    @classmethod
    def ExportExecutionLogs(
        cls,
        InFunctionType: EFunctionType,
        InLogRows: Sequence[ExecutionLogRow],
        InOptLogsDir: str = "",
    ) -> str:
        """
        Description:
            将批量任务执行结果按状态着色（成功绿/失败红/跳过与取消黄）并原子导出为
            {功能名}_日志_YYYYMMDD_HHMMSS.xlsx 报告文件。
        Arguments:
            InFunctionType - Supplies: EFunctionType，本次执行的功能类型。
            InLogRows - Supplies: Sequence[ExecutionLogRow]，全部任务的执行结果明细行序列。
            InOptLogsDir - Optionally supplies: str，自定义日志输出目录；为空时回退默认 logs 目录。
        Return:
            str，已成功落盘的日志 .xlsx 文件完整路径。
        Environment:
            可在后台工作线程调用；要求目标日志目录具备写权限，Workbook 由本函数内部释放。
        """
        # 构建防同秒覆盖的日志文件名
        LogsDir: str = InOptLogsDir if InOptLogsDir else PathEnvironment.GetLogsDir()
        os.makedirs(LogsDir, exist_ok=True)

        TimeStamp: str = datetime.now().strftime("%Y%m%d_%H%M%S")
        BaseName: str = f"{InFunctionType.value}_日志_{TimeStamp}.xlsx"
        TargetPath: str = os.path.join(LogsDir, BaseName)

        Counter: int = 1
        while os.path.exists(TargetPath):
            TargetPath = os.path.join(LogsDir, f"{InFunctionType.value}_日志_{TimeStamp}_{Counter}.xlsx")
            Counter += 1

        # 填充结果行、应用状态底色与固定列宽，最后原子落盘
        Workbook: openpyxl.Workbook = openpyxl.Workbook()
        Worksheet = Workbook.active
        Worksheet.title = "执行日志"
        cls._ApplyHeaderStyle(Worksheet, kResultLogHeaders)

        SuccessFill = PatternFill(start_color=kExcelSuccessFillHex, end_color=kExcelSuccessFillHex, fill_type="solid")
        RenamedFill = PatternFill(start_color=kExcelRenamedFillHex, end_color=kExcelRenamedFillHex, fill_type="solid")
        FailedFill = PatternFill(start_color=kExcelFailedFillHex, end_color=kExcelFailedFillHex, fill_type="solid")
        WarnFill = PatternFill(start_color=kExcelWarnFillHex, end_color=kExcelWarnFillHex, fill_type="solid")
        BodyFont = Font(name="Microsoft YaHei", size=10)

        for RowIdx, RowData in enumerate(InLogRows, start=2):
            Values = (
                RowData.TimestampText,
                RowData.TaskId,
                os.path.basename(RowData.SourceExcelPath),
                RowData.ExcelRowNumber,
                RowData.FunctionType,
                RowData.SourcePath,
                RowData.TargetPath,
                RowData.ActualPath,
                RowData.Status,
                RowData.DetailMessage,
                RowData.ExtraNote,
                round(RowData.ElapsedSeconds, 3),
            )
            StatusFill = None
            if RowData.Status == ETaskStatus.SuccessRenamed.value:
                StatusFill = RenamedFill
            elif RowData.Status in (ETaskStatus.Success.value, ETaskStatus.DryRun.value):
                StatusFill = SuccessFill
            elif RowData.Status in (ETaskStatus.Failed.value, ETaskStatus.Invalid.value):
                StatusFill = FailedFill
            elif RowData.Status in (ETaskStatus.Skipped.value, ETaskStatus.Cancelled.value):
                StatusFill = WarnFill

            for ColIdx, CellVal in enumerate(Values, start=1):
                Cell = Worksheet.cell(row=RowIdx, column=ColIdx, value=CellVal)
                Cell.font = BodyFont
                if StatusFill is not None:
                    Cell.fill = StatusFill

        # 自动调整关键路径列宽度
        ColumnWidths = {
            "A": 20,
            "B": 10,
            "C": 22,
            "D": 11,
            "E": 12,
            "F": 42,
            "G": 42,
            "H": 42,
            "I": 14,
            "J": 48,
            "K": 36,
            "L": 12,
        }
        for ColLetter, Width in ColumnWidths.items():
            Worksheet.column_dimensions[ColLetter].width = Width

        cls._SaveWorkbookAtomically(Workbook, TargetPath)
        Workbook.close()
        return TargetPath
