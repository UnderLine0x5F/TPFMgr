# -*- coding: utf-8 -*-
"""表格合并多格式加载（.xlsx/.xls/.csv）与多规则表头/表尾智能识别引擎。"""

import csv
from datetime import datetime
import os
import re
from typing import Any, Dict, List, Optional, Set, Tuple

import openpyxl
import xlrd

from src.Core.Constants import ETableReviewStatus
from src.Core.Exceptions import TaskExecutionError
from src.Core.PathResolver import ToWinLongPath
from src.Core.TableMergeModels import (
    CellSnapshot,
    CellStyleInfo,
    TableMergeConfig,
    TableSheetSnapshot,
)


kSupportedTableExtensions: Tuple[str, ...] = (".xlsx", ".xls", ".csv")
kCsvFallbackEncodings: Tuple[str, ...] = ("utf-8-sig", "utf-8", "gb18030", "gbk")


def CleanHeaderText(InRawValue: Any) -> str:
    """去除表头单元格中的中英文空格（含全角空格）与换行符。"""
    if InRawValue is None:
        return ""
    Text: str = str(InRawValue)
    return re.sub(r"[\s\u3000\r\n]+", "", Text)


def CleanAndDeduplicateHeaders(
    InHeaderRowCells: List[CellSnapshot],
    InDataRows: List[List[CellSnapshot]],
) -> Tuple[List[str], List[int], List[str]]:
    """
    Description:
        清洗表头行并处理重复表头与空表头列。同表重复列名第 1 次保留原名、第 2 次起从 _1 递增编号；
        空表头但下方有效数据行存在非空值时自动命名为 未命名列_1、未命名列_2... 并返回预警提示。
    Arguments:
        InHeaderRowCells - Supplies: List[CellSnapshot]，识别出的表头行单元格列表。
        InDataRows - Supplies: List[List[CellSnapshot]]，表头与表尾之间的有效数据行列表。
    Return:
        Tuple[List[str], List[int], List[str]]，(最终有效列名列表, 对应的0-based列索引列表, 触发的预警原因列表)。
    Environment: None
    """
    MaxCols: int = max(
        len(InHeaderRowCells),
        max((len(Row) for Row in InDataRows), default=0),
    )
    FinalNames: List[str] = []
    SelectedColIndices: List[int] = []
    Warnings: List[str] = []

    SeenCount: Dict[str, int] = {}
    UnnamedIndex: int = 0
    bHasDuplicate: bool = False
    bHasUnnamedWithData: bool = False

    for ColIdx in range(MaxCols):
        RawVal: Any = InHeaderRowCells[ColIdx].Value if ColIdx < len(InHeaderRowCells) else None
        Cleaned: str = CleanHeaderText(RawVal)

        if not Cleaned:
            # 仅当该列下方确实存在非空数据时才补名纳入，避免末尾纯空列污染结果
            bColHasData: bool = any(
                ColIdx < len(DataRow) and DataRow[ColIdx].Value not in (None, "")
                for DataRow in InDataRows
            )
            if not bColHasData:
                continue
            UnnamedIndex += 1
            Cleaned = f"未命名列_{UnnamedIndex}"
            bHasUnnamedWithData = True

        if Cleaned in SeenCount:
            SeenCount[Cleaned] += 1
            DedupName: str = f"{Cleaned}_{SeenCount[Cleaned]}"
            while DedupName in SeenCount:
                SeenCount[Cleaned] += 1
                DedupName = f"{Cleaned}_{SeenCount[Cleaned]}"
            SeenCount[DedupName] = 0
            FinalNames.append(DedupName)
            bHasDuplicate = True
        else:
            SeenCount[Cleaned] = 0
            FinalNames.append(Cleaned)
        SelectedColIndices.append(ColIdx)

    if bHasUnnamedWithData:
        Warnings.append("存在空表头列但下方有数据（已自动补名）")
    if bHasDuplicate:
        Warnings.append("存在同表重复表头（已自动编号 _1/_2）")

    return FinalNames, SelectedColIndices, Warnings


def _IsNonEmptyCell(InCell: CellSnapshot) -> bool:
    if InCell.Value is None:
        return False
    if isinstance(InCell.Value, str):
        return InCell.Value.strip() != ""
    return True


def _CountRowNonEmptyAndInnerBlanks(InRow: List[CellSnapshot]) -> Tuple[int, int]:
    """统计单行的非空单元格数，以及首个非空格与末个非空格之间的内部空格数。"""
    NonEmptyIndices: List[int] = [Idx for Idx, Cell in enumerate(InRow) if _IsNonEmptyCell(Cell)]
    if not NonEmptyIndices:
        return 0, 0
    Span: int = NonEmptyIndices[-1] - NonEmptyIndices[0] + 1
    InnerBlanks: int = Span - len(NonEmptyIndices)
    return len(NonEmptyIndices), InnerBlanks


def _ExtractColorSpec(InColorObj: Any, InOptIgnoreAutoIndexed: bool = False) -> str:
    """提取 openpyxl Color 对象为可序列化字符串（支持 rgb / theme / indexed 三种色彩模式）。"""
    if InColorObj is None:
        return ""
    try:
        ColorType = getattr(InColorObj, "type", None)
        if ColorType == "rgb":
            Rgb: str = str(InColorObj.rgb or "")
            if len(Rgb) == 8 and Rgb != "00000000":
                return f"rgb:{Rgb}"
            if len(Rgb) == 6:
                return f"rgb:FF{Rgb}"
        elif ColorType == "theme":
            ThemeIdx = getattr(InColorObj, "theme", None)
            if ThemeIdx is not None:
                TintVal: float = float(getattr(InColorObj, "tint", 0.0) or 0.0)
                return f"theme:{int(ThemeIdx)}:{round(TintVal, 6)}"
        elif ColorType == "indexed":
            IdxVal = getattr(InColorObj, "indexed", None)
            if IdxVal is not None:
                IntIdx: int = int(IdxVal)
                # 64/65 为系统默认前/背景索引色；在单元格填充中忽略以防误刷成纯黑底纹
                if InOptIgnoreAutoIndexed and IntIdx in (64, 65):
                    return ""
                return f"indexed:{IntIdx}"
    except Exception:
        pass
    return ""


def _ExtractBorderSide(InSideObj: Any) -> Tuple[str, str]:
    """提取单条边框的线型与颜色规范字符串。"""
    if InSideObj is None:
        return "", ""
    StyleStr: str = str(getattr(InSideObj, "style", "") or "")
    if not StyleStr:
        return "", ""
    ColorSpec: str = _ExtractColorSpec(getattr(InSideObj, "color", None), InOptIgnoreAutoIndexed=True)
    return StyleStr, ColorSpec


def _ExtractOpenpyxlCellStyle(InCell: Any, InbPreserveStyle: bool) -> CellStyleInfo:
    """
    Description:
        提取 openpyxl 单元格的数字格式与完整外观样式（字体、填充、对齐、四边独立边框线型与颜色），
        兼容 RGB、Excel 主题色（theme+tint）与索引色（indexed）。
    Arguments:
        InCell - Supplies: Any，openpyxl Cell 实例。
        InbPreserveStyle - Supplies: bool，是否提取完整外观样式；为 False 时仅保留数字格式。
    Return:
        CellStyleInfo，可序列化复用的单元格样式快照对象。
    Environment: None
    """
    NumFmt: str = str(InCell.number_format or "General")
    if not InbPreserveStyle:
        return CellStyleInfo(NumberFormat=NumFmt)

    FontObj = InCell.font
    FillObj = InCell.fill
    AlignObj = InCell.alignment
    BorderObj = InCell.border

    FillTypeStr: str = ""
    FillColorSpec: str = ""
    if FillObj is not None:
        RawFillType: str = str(getattr(FillObj, "fill_type", "") or "")
        if RawFillType and RawFillType.lower() != "none":
            FillColorSpec = _ExtractColorSpec(
                getattr(FillObj, "fgColor", None), InOptIgnoreAutoIndexed=True
            ) or _ExtractColorSpec(
                getattr(FillObj, "start_color", None), InOptIgnoreAutoIndexed=True
            )
            if FillColorSpec or RawFillType != "solid":
                FillTypeStr = RawFillType

    LeftStyle, LeftColor = _ExtractBorderSide(getattr(BorderObj, "left", None))
    RightStyle, RightColor = _ExtractBorderSide(getattr(BorderObj, "right", None))
    TopStyle, TopColor = _ExtractBorderSide(getattr(BorderObj, "top", None))
    BottomStyle, BottomColor = _ExtractBorderSide(getattr(BorderObj, "bottom", None))

    RawUnderline = getattr(FontObj, "underline", None)
    UnderlineStr: str = str(RawUnderline) if RawUnderline and RawUnderline != "none" else ""

    return CellStyleInfo(
        NumberFormat=NumFmt,
        FontName=str(getattr(FontObj, "name", "") or ""),
        FontSize=getattr(FontObj, "size", None),
        bFontBold=bool(getattr(FontObj, "bold", False)),
        bFontItalic=bool(getattr(FontObj, "italic", False)),
        FontUnderline=UnderlineStr,
        bFontStrike=bool(getattr(FontObj, "strike", False)),
        FontColorHex=_ExtractColorSpec(getattr(FontObj, "color", None), InOptIgnoreAutoIndexed=True),
        FillType=FillTypeStr,
        FillColorHex=FillColorSpec,
        HAlign=str(getattr(AlignObj, "horizontal", "") or ""),
        VAlign=str(getattr(AlignObj, "vertical", "") or ""),
        bWrapText=bool(getattr(AlignObj, "wrap_text", False)),
        bShrinkToFit=bool(getattr(AlignObj, "shrink_to_fit", False)),
        TextRotation=int(getattr(AlignObj, "text_rotation", 0) or 0),
        Indent=int(getattr(AlignObj, "indent", 0) or 0),
        BorderLeftStyle=LeftStyle,
        BorderLeftColor=LeftColor,
        BorderRightStyle=RightStyle,
        BorderRightColor=RightColor,
        BorderTopStyle=TopStyle,
        BorderTopColor=TopColor,
        BorderBottomStyle=BottomStyle,
        BorderBottomColor=BottomColor,
    )


kXlrdBorderStyleMap: Dict[int, str] = {
    1: "thin",
    2: "medium",
    3: "dashed",
    4: "dotted",
    5: "thick",
    6: "double",
    7: "hair",
    8: "mediumDashed",
    9: "dashDot",
    10: "mediumDashDot",
    11: "dashDotDot",
    12: "mediumDashDotDot",
    13: "slantDashDot",
}

kXlrdHAlignMap: Dict[int, str] = {
    1: "left",
    2: "center",
    3: "right",
    4: "fill",
    5: "justify",
    6: "centerContinuous",
    7: "distributed",
}

kXlrdVAlignMap: Dict[int, str] = {
    0: "top",
    1: "center",
    2: "bottom",
    3: "justify",
    4: "distributed",
}


def _XlrdColourToRgbSpec(InBook: Any, InColourIndex: int) -> str:
    """将 xlrd 调色板索引映射为 rgb:FFRRGGBB；系统自动色或无效索引返回空串。"""
    if InColourIndex in (0, 64, 65):
        return ""
    RgbTuple = getattr(InBook, "colour_map", {}).get(InColourIndex)
    if not RgbTuple or len(RgbTuple) < 3:
        return ""
    return f"rgb:FF{int(RgbTuple[0]):02X}{int(RgbTuple[1]):02X}{int(RgbTuple[2]):02X}"


def _ExtractXlrdCellStyle(
    InBook: Any,
    InXCell: Any,
    InFallbackNumFmt: str,
    InbPreserveStyle: bool,
) -> CellStyleInfo:
    """从 xlrd 工作簿的 XF 记录提取 .xls 单元格的真实数字格式、字体、填充、四边边框与对齐方式。"""
    XfIndex: int = getattr(InXCell, "xf_index", -1)
    XfList = getattr(InBook, "xf_list", [])
    if XfIndex < 0 or XfIndex >= len(XfList):
        return CellStyleInfo(NumberFormat=InFallbackNumFmt)

    XfObj = XfList[XfIndex]
    FmtObj = getattr(InBook, "format_map", {}).get(XfObj.format_key)
    NumFmt: str = str(getattr(FmtObj, "format_str", "") or "") or InFallbackNumFmt
    if not InbPreserveStyle:
        return CellStyleInfo(NumberFormat=NumFmt)

    FontList = getattr(InBook, "font_list", [])
    FontObj = FontList[XfObj.font_index] if 0 <= XfObj.font_index < len(FontList) else None
    FontName: str = str(getattr(FontObj, "name", "") or "") if FontObj is not None else ""
    FontSize: Optional[float] = (
        round(float(FontObj.height) / 20.0, 1) if FontObj is not None and FontObj.height else None
    )
    bFontBold: bool = bool(getattr(FontObj, "bold", False)) if FontObj is not None else False
    bFontItalic: bool = bool(getattr(FontObj, "italic", False)) if FontObj is not None else False
    bFontStrike: bool = bool(getattr(FontObj, "struck_out", False)) if FontObj is not None else False
    FontUnderline: str = "single" if (FontObj is not None and getattr(FontObj, "underlined", False)) else ""
    FontColor: str = (
        _XlrdColourToRgbSpec(InBook, int(getattr(FontObj, "colour_index", 0)))
        if FontObj is not None
        else ""
    )

    FillTypeStr: str = ""
    FillColor: str = ""
    BgObj = getattr(XfObj, "background", None)
    if BgObj is not None and getattr(BgObj, "fill_pattern", 0) != 0:
        FillColor = _XlrdColourToRgbSpec(InBook, int(getattr(BgObj, "pattern_colour_index", 64)))
        if FillColor:
            FillTypeStr = "solid"

    BorderObj = getattr(XfObj, "border", None)
    LeftStyle: str = kXlrdBorderStyleMap.get(getattr(BorderObj, "left_line_style", 0), "")
    RightStyle: str = kXlrdBorderStyleMap.get(getattr(BorderObj, "right_line_style", 0), "")
    TopStyle: str = kXlrdBorderStyleMap.get(getattr(BorderObj, "top_line_style", 0), "")
    BottomStyle: str = kXlrdBorderStyleMap.get(getattr(BorderObj, "bottom_line_style", 0), "")
    LeftColor: str = (
        _XlrdColourToRgbSpec(InBook, int(getattr(BorderObj, "left_colour_index", 64))) if LeftStyle else ""
    )
    RightColor: str = (
        _XlrdColourToRgbSpec(InBook, int(getattr(BorderObj, "right_colour_index", 64))) if RightStyle else ""
    )
    TopColor: str = (
        _XlrdColourToRgbSpec(InBook, int(getattr(BorderObj, "top_colour_index", 64))) if TopStyle else ""
    )
    BottomColor: str = (
        _XlrdColourToRgbSpec(InBook, int(getattr(BorderObj, "bottom_colour_index", 64))) if BottomStyle else ""
    )

    AlignObj = getattr(XfObj, "alignment", None)
    HAlign: str = kXlrdHAlignMap.get(getattr(AlignObj, "hor_align", 0), "")
    VAlign: str = kXlrdVAlignMap.get(getattr(AlignObj, "vert_align", -1), "")
    bWrapText: bool = bool(getattr(AlignObj, "text_wrapped", False))
    bShrinkToFit: bool = bool(getattr(AlignObj, "shrink_to_fit", False))
    Indent: int = int(getattr(AlignObj, "indent_level", 0) or 0)

    return CellStyleInfo(
        NumberFormat=NumFmt,
        FontName=FontName,
        FontSize=FontSize,
        bFontBold=bFontBold,
        bFontItalic=bFontItalic,
        FontUnderline=FontUnderline,
        bFontStrike=bFontStrike,
        FontColorHex=FontColor,
        FillType=FillTypeStr,
        FillColorHex=FillColor,
        HAlign=HAlign,
        VAlign=VAlign,
        bWrapText=bWrapText,
        bShrinkToFit=bShrinkToFit,
        Indent=Indent,
        BorderLeftStyle=LeftStyle,
        BorderLeftColor=LeftColor,
        BorderRightStyle=RightStyle,
        BorderRightColor=RightColor,
        BorderTopStyle=TopStyle,
        BorderTopColor=TopColor,
        BorderBottomStyle=BottomStyle,
        BorderBottomColor=BottomColor,
    )


class TableRecognizer:
    """负责加载 .xlsx/.xls/.csv 源工作簿，并按多规则执行表头与表尾杂项识别及预警检测。"""

    @classmethod
    def LoadAndRecognizeWorkbook(
        cls,
        InSourcePath: str,
        InTargetOutputPath: str,
        InSourceExcelRow: int,
        InConfig: TableMergeConfig,
        InStartOrder: int,
        InStartSnapshotIndex: int,
    ) -> List[TableSheetSnapshot]:
        """
        Description:
            读取单个源表格文件（支持 .xlsx/.xls/.csv，禁止文件夹）并依据配置识别每张参与合并的
            工作表的表头行、表尾杂项行与 6 类预警标记，返回完整内存快照列表。
            文件不存在、为文件夹或格式不受支持时抛出 TaskExecutionError。
        Arguments:
            InSourcePath - Supplies: str，源表格文件完整路径。
            InTargetOutputPath - Supplies: str，归属的目标合并输出文件路径。
            InSourceExcelRow - Supplies: int，该文件在导入参数表中的物理行号。
            InConfig - Supplies: TableMergeConfig，表头/表尾识别与合并配置。
            InStartOrder - Supplies: int，本次分配的起始顺位编号。
            InStartSnapshotIndex - Supplies: int，快照内 DATA_xxxx 表名起始序号。
        Return:
            List[TableSheetSnapshot]，解析并完成初步识别的工作表快照列表。
        Environment:
            可在后台工作线程调用；内部确保所有打开的工作簿文件句柄成对关闭。
        """
        # 校验物理文件存在且禁止传入文件夹
        LongPath: str = ToWinLongPath(InSourcePath)
        if os.path.isdir(LongPath):
            raise TaskExecutionError(f"表格合并模式不允许传入文件夹：{InSourcePath}")
        if not os.path.isfile(LongPath):
            raise TaskExecutionError(f"源表格文件不存在：{InSourcePath}")

        LowerPath: str = InSourcePath.lower()
        if LowerPath.endswith(".xlsx"):
            RawSheets = cls._LoadXlsxFile(LongPath, InConfig)
        elif LowerPath.endswith(".xls"):
            RawSheets = cls._LoadXlsFile(LongPath, InConfig)
        elif LowerPath.endswith(".csv"):
            RawSheets = cls._LoadCsvFile(LongPath)
        else:
            raise TaskExecutionError(
                f"不支持的表格格式（目前支持 .xlsx / .xls / .csv）：{os.path.basename(InSourcePath)}"
            )

        TotalSheetCount: int = len(RawSheets)
        if TotalSheetCount == 0:
            raise TaskExecutionError(f"源表格不包含任何工作表：{InSourcePath}")

        # 按“是否合并所有表”裁剪参与识别的工作表
        ExtraNotesForAll: List[str] = []
        if not InConfig.bMergeAllSheets and TotalSheetCount > 1:
            ExtraNotesForAll.append(
                f"未勾选合并所有表，原工作簿含 {TotalSheetCount} 张表，仅取首张【{RawSheets[0][0]}】"
            )
            RawSheets = RawSheets[:1]

        Results: List[TableSheetSnapshot] = []
        CurrentOrder: int = InStartOrder
        CurrentSnapIdx: int = InStartSnapshotIndex

        # 对每张参与合并的工作表执行表头/表尾识别与预警检测
        for SheetName, Rows, MergedRows, bHasUncachedFormula, bIsCsv in RawSheets:
            MaxRow: int = len(Rows)
            MaxCol: int = max((len(R) for R in Rows), default=0)
            HeaderRow, FooterRow, RuleSummary, Warnings = cls.AnalyzeSheetStructure(
                InRows=Rows,
                InMergedRows=MergedRows,
                InConfig=InConfig,
                InbHasUncachedFormula=bHasUncachedFormula,
            )

            Snap: TableSheetSnapshot = TableSheetSnapshot(
                RecordId=f"REC_{CurrentSnapIdx:04d}",
                OriginalOrder=CurrentOrder,
                MergeOrder=CurrentOrder,
                SourceExcelRow=InSourceExcelRow,
                SourceFilePath=InSourcePath,
                SourceSheetName=SheetName,
                SnapshotSheetName=f"DATA_{CurrentSnapIdx:04d}",
                TargetOutputPath=InTargetOutputPath,
                Status=ETableReviewStatus.Pending,
                HeaderRow=HeaderRow,
                FooterRow=FooterRow,
                MaxRow=MaxRow,
                MaxCol=MaxCol,
                bIsCsv=bIsCsv,
                SourceSheetTotalCount=TotalSheetCount,
                RuleHitsSummary=RuleSummary,
                WarningReasons=Warnings,
                ExtraNotes=list(ExtraNotesForAll),
                Rows=Rows,
                bHasUncachedFormula=bHasUncachedFormula,
            )
            Results.append(Snap)
            CurrentOrder += 1
            CurrentSnapIdx += 1

        return Results

    @staticmethod
    def AnalyzeSheetStructure(
        InRows: List[List[CellSnapshot]],
        InMergedRows: Set[int],
        InConfig: TableMergeConfig,
        InOptHasUncachedFormula: bool = False,
        InbHasUncachedFormula: bool = False,
    ) -> Tuple[int, int, str, List[str]]:
        """
        Description:
            纯逻辑分析单张工作表的表头行、表尾杂项起始行、命中规则摘要与 6 类标黄预警原因。
            表头取各启用规则命中行号的最大值；表尾严格在 [max(表头行+1, MaxRow-K+1), MaxRow]
            范围内取各启用规则命中行号的最小值（无命中则返回 MaxRow + 1）。
        Arguments:
            InRows - Supplies: List[List[CellSnapshot]]，工作表完整二维单元格数据（0-based）。
            InMergedRows - Supplies: Set[int]，包含合并单元格的所有物理行号集合（1-based）。
            InConfig - Supplies: TableMergeConfig，识别规则配置对象。
            InOptHasUncachedFormula - Optionally supplies: bool，是否存在无缓存结果的公式单元格。
            InbHasUncachedFormula - Optionally supplies: bool，兼容关键字参数，含义同上。
        Return:
            Tuple[int, int, str, List[str]]，(表头行1-based, 表尾行1-based, 规则命中摘要, 标黄预警原因列表)。
        Environment: None
        """
        MaxRow: int = len(InRows)
        if MaxRow == 0:
            return 1, 2, "空表", ["有效数据行数为 0（空表）"]

        bFormulaMissing: bool = InOptHasUncachedFormula or InbHasUncachedFormula
        HeaderHits: Dict[str, int] = {}
        Warnings: List[str] = []

        # 定位 UsedRange 首个非空行，确保“识别前 N 行”严格落在有效 UsedRange 内
        FirstNonEmptyRow: int = 1
        for RIdx in range(1, MaxRow + 1):
            if any(_IsNonEmptyCell(C) for C in InRows[RIdx - 1]):
                FirstNonEmptyRow = RIdx
                break

        # 阶段 1：表头识别（UsedRange 前 N 行，取各已勾选规则的最大命中行）
        if InConfig.bDetectHeader:
            ScanStart: int = FirstNonEmptyRow
            ScanEnd: int = min(MaxRow, ScanStart + max(1, InConfig.HeaderScanRows) - 1)

            # 规则 1：合并单元格所在最大行
            if InConfig.bHeaderMergedCells:
                MergedInRange = [R for R in InMergedRows if ScanStart <= R <= ScanEnd]
                if MergedInRange:
                    HeaderHits["合并单元格"] = max(MergedInRange)

            # 规则 2：首个最大列数所在行（可选内部空格密度判断）
            if InConfig.bHeaderFirstMaxCols:
                BestRow: Optional[int] = None
                BestColCount: int = -1
                for RowNum in range(ScanStart, ScanEnd + 1):
                    NonEmptyCnt, InnerBlanks = _CountRowNonEmptyAndInnerBlanks(InRows[RowNum - 1])
                    if NonEmptyCnt == 0:
                        continue
                    if InConfig.bHeaderDensityCheck and InnerBlanks > max(0, InConfig.HeaderMaxInnerBlanks):
                        continue
                    if NonEmptyCnt > BestColCount:
                        BestColCount = NonEmptyCnt
                        BestRow = RowNum
                if BestRow is not None:
                    HeaderHits["最大列数"] = BestRow

            # 规则 3：正则匹配文本
            if InConfig.bHeaderRegexEnabled and InConfig.HeaderRegexPattern.strip():
                try:
                    Pattern = re.compile(InConfig.HeaderRegexPattern.strip())
                    MatchedRows: List[int] = []
                    for RowNum in range(ScanStart, ScanEnd + 1):
                        RowMatched: bool = any(
                            Cell.Value is not None and Pattern.search(str(Cell.Value)) is not None
                            for Cell in InRows[RowNum - 1]
                        )
                        if RowMatched:
                            MatchedRows.append(RowNum)
                            if not InConfig.bHeaderRegexMatchAll:
                                break
                    if MatchedRows:
                        HeaderHits["正则"] = max(MatchedRows)
                except re.error as Err:
                    Warnings.append(f"表头正则表达式语法错误：{Err}")

            HeaderRow: int = max(HeaderHits.values()) if HeaderHits else ScanStart
            if len(set(HeaderHits.values())) > 1:
                DiffDesc: str = "、".join(f"{K}→第{V}行" for K, V in HeaderHits.items())
                Warnings.append(f"多条表头规则命中行存在差异（{DiffDesc}）")
        else:
            HeaderRow = FirstNonEmptyRow
            HeaderHits["默认首行"] = FirstNonEmptyRow

        # 阶段 2：表尾杂项识别（严格限定在 [max(表头行+1, MaxRow-K+1), MaxRow] 取最小命中行）
        FooterHits: Dict[str, int] = {}
        FooterRow: int = MaxRow + 1

        if InConfig.bDetectFooter and HeaderRow < MaxRow:
            FooterStart: int = max(HeaderRow + 1, MaxRow - max(1, InConfig.FooterScanRows) + 1)

            # 规则 1：合并单元格
            if InConfig.bFooterMergedCells:
                MergedTail = [R for R in InMergedRows if FooterStart <= R <= MaxRow]
                if MergedTail:
                    FooterHits["合并单元格"] = min(MergedTail)

            # 规则 2：最大非空列数不满阈值 L（L <= 0 时不启用）
            if InConfig.bFooterMinColsEnabled and InConfig.FooterMinColsThreshold > 0:
                for RowNum in range(FooterStart, MaxRow + 1):
                    NonEmptyCnt, _ = _CountRowNonEmptyAndInnerBlanks(InRows[RowNum - 1])
                    if NonEmptyCnt < InConfig.FooterMinColsThreshold:
                        FooterHits["列数不足"] = RowNum
                        break

            # 规则 3：正则匹配文本
            if InConfig.bFooterRegexEnabled and InConfig.FooterRegexPattern.strip():
                try:
                    Pattern = re.compile(InConfig.FooterRegexPattern.strip())
                    MatchedTail: List[int] = []
                    for RowNum in range(FooterStart, MaxRow + 1):
                        RowMatched = any(
                            Cell.Value is not None and Pattern.search(str(Cell.Value)) is not None
                            for Cell in InRows[RowNum - 1]
                        )
                        if RowMatched:
                            MatchedTail.append(RowNum)
                            if not InConfig.bFooterRegexMatchAll:
                                break
                    if MatchedTail:
                        FooterHits["正则"] = min(MatchedTail)
                except re.error as Err:
                    Warnings.append(f"表尾正则表达式语法错误：{Err}")

            if FooterHits:
                FooterRow = min(FooterHits.values())

        # 阶段 3：6 类标黄预警综合检查
        HeaderCells: List[CellSnapshot] = InRows[HeaderRow - 1] if 1 <= HeaderRow <= MaxRow else []
        HeaderColCount, _ = _CountRowNonEmptyAndInnerBlanks(HeaderCells)
        if (
            InConfig.bDetectFooter
            and InConfig.bFooterMinColsEnabled
            and InConfig.FooterMinColsThreshold > 0
            and 0 < HeaderColCount < InConfig.FooterMinColsThreshold
        ):
            Warnings.append(
                f"窄表预警：表头仅 {HeaderColCount} 列 < 表尾列数阈值 {InConfig.FooterMinColsThreshold}"
            )

        DataRows: List[List[CellSnapshot]] = InRows[HeaderRow : FooterRow - 1] if FooterRow > HeaderRow + 1 else []
        if not DataRows:
            Warnings.append("有效数据行数为 0（空表或表头紧贴表尾）")

        _, _, HeaderWarnings = CleanAndDeduplicateHeaders(HeaderCells, DataRows)
        Warnings.extend(HeaderWarnings)

        if bFormulaMissing:
            Warnings.append("源表包含未缓存计算结果的公式单元格（读取值可能为空）")

        HeaderSummary: str = "，".join(f"{K}:L{V}" for K, V in HeaderHits.items()) or f"L{HeaderRow}"
        FooterSummary: str = (
            "，".join(f"{K}:L{V}" for K, V in FooterHits.items()) if FooterHits else "无剔除"
        )
        RuleSummary: str = f"表头[{HeaderSummary}] | 表尾[{FooterSummary}]"

        return HeaderRow, FooterRow, RuleSummary, Warnings

    @staticmethod
    def _LoadXlsxFile(
        InLongPath: str,
        InConfig: TableMergeConfig,
    ) -> List[Tuple[str, List[List[CellSnapshot]], Set[int], bool, bool]]:
        """加载 .xlsx 文件，同时读取计算缓存值、单元格样式、合并单元格范围并检测无缓存公式。"""
        WbVal = openpyxl.load_workbook(filename=InLongPath, data_only=True)
        WbFormula = openpyxl.load_workbook(filename=InLongPath, data_only=False, read_only=True)
        try:
            SheetResults: List[Tuple[str, List[List[CellSnapshot]], Set[int], bool, bool]] = []
            for SheetName in WbVal.sheetnames:
                WsVal = WbVal[SheetName]
                WsFormula = WbFormula[SheetName]

                MergedRows: Set[int] = set()
                for MergedRange in WsVal.merged_cells.ranges:
                    for RIdx in range(MergedRange.min_row, MergedRange.max_row + 1):
                        MergedRows.add(RIdx)

                # 读取原始公式表用于发现无缓存结果的公式单元格
                FormulaRows: List[Tuple[Any, ...]] = list(WsFormula.iter_rows(values_only=True))
                bHasUncachedFormula: bool = False

                MaxRow: int = WsVal.max_row or 0
                MaxCol: int = WsVal.max_column or 0
                RowsData: List[List[CellSnapshot]] = []

                for RIdx in range(1, MaxRow + 1):
                    RowCells: List[CellSnapshot] = []
                    FormulaRow = FormulaRows[RIdx - 1] if RIdx - 1 < len(FormulaRows) else ()
                    for CIdx in range(1, MaxCol + 1):
                        CellObj = WsVal.cell(row=RIdx, column=CIdx)
                        Val: Any = CellObj.value
                        if Val is None and CIdx - 1 < len(FormulaRow):
                            RawF = FormulaRow[CIdx - 1]
                            if isinstance(RawF, str) and RawF.startswith("="):
                                bHasUncachedFormula = True
                        StyleInfo: CellStyleInfo = _ExtractOpenpyxlCellStyle(
                            CellObj, InConfig.bPreserveCellStyle
                        )
                        RowCells.append(CellSnapshot(Value=Val, Style=StyleInfo))
                    RowsData.append(RowCells)

                # 裁剪尾部完全空白的物理行，避免 UsedRange 尾部大量空行干扰表尾识别
                while RowsData and not any(_IsNonEmptyCell(C) for C in RowsData[-1]):
                    RowsData.pop()

                SheetResults.append((SheetName, RowsData, MergedRows, bHasUncachedFormula, False))
            return SheetResults
        finally:
            WbVal.close()
            WbFormula.close()

    @staticmethod
    def _LoadXlsFile(
        InLongPath: str,
        InConfig: TableMergeConfig,
    ) -> List[Tuple[str, List[List[CellSnapshot]], Set[int], bool, bool]]:
        """使用 xlrd 加载老格式 .xls 工作簿，保留日期/数字值与合并单元格范围。"""
        Book = xlrd.open_workbook(filename=InLongPath, formatting_info=True)
        try:
            SheetResults: List[Tuple[str, List[List[CellSnapshot]], Set[int], bool, bool]] = []
            for Sheet in Book.sheets():
                MergedRows: Set[int] = set()
                for RLo, RHi, _CLo, _CHi in getattr(Sheet, "merged_cells", []):
                    for RIdx in range(RLo + 1, RHi + 1):
                        MergedRows.add(RIdx)

                RowsData: List[List[CellSnapshot]] = []
                for RIdx in range(Sheet.nrows):
                    RowCells: List[CellSnapshot] = []
                    for CIdx in range(Sheet.ncols):
                        XCell = Sheet.cell(RIdx, CIdx)
                        Val: Any = XCell.value
                        NumFmt: str = "General"
                        if XCell.ctype == xlrd.XL_CELL_EMPTY:
                            Val = None
                        elif XCell.ctype == xlrd.XL_CELL_DATE:
                            try:
                                DateTuple = xlrd.xldate_as_tuple(Val, Book.datemode)
                                Val = datetime(*DateTuple)
                                NumFmt = "yyyy-mm-dd"
                            except Exception:
                                pass
                        elif XCell.ctype == xlrd.XL_CELL_TEXT:
                            NumFmt = "@"
                        StyleInfo: CellStyleInfo = _ExtractXlrdCellStyle(
                            Book, XCell, NumFmt, InConfig.bPreserveCellStyle
                        )
                        RowCells.append(CellSnapshot(Value=Val, Style=StyleInfo))
                    RowsData.append(RowCells)

                while RowsData and not any(_IsNonEmptyCell(C) for C in RowsData[-1]):
                    RowsData.pop()

                SheetResults.append((Sheet.name, RowsData, MergedRows, False, False))
            return SheetResults
        finally:
            Book.release_resources()

    @staticmethod
    def _LoadCsvFile(
        InLongPath: str,
    ) -> List[Tuple[str, List[List[CellSnapshot]], Set[int], bool, bool]]:
        """自动探测常见中文编码加载 .csv 文件，全部文本以 '@' 格式保护防止前导零/长卡号失真。"""
        DecodedText: Optional[str] = None
        for Encoding in kCsvFallbackEncodings:
            try:
                with open(InLongPath, "r", encoding=Encoding, newline="") as Handle:
                    DecodedText = Handle.read()
                break
            except UnicodeDecodeError:
                continue

        if DecodedText is None:
            with open(InLongPath, "r", encoding="utf-8", errors="replace", newline="") as Handle:
                DecodedText = Handle.read()

        RowsData: List[List[CellSnapshot]] = []
        Reader = csv.reader(DecodedText.splitlines())
        for RawRow in Reader:
            RowCells: List[CellSnapshot] = [
                CellSnapshot(
                    Value=TextVal if TextVal != "" else None,
                    Style=CellStyleInfo(NumberFormat="@"),
                )
                for TextVal in RawRow
            ]
            RowsData.append(RowCells)

        while RowsData and not any(_IsNonEmptyCell(C) for C in RowsData[-1]):
            RowsData.pop()

        SheetTitle: str = os.path.splitext(os.path.basename(InLongPath))[0]
        return [(SheetTitle, RowsData, set(), False, True)]
