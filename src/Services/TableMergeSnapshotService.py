# -*- coding: utf-8 -*-
"""表格合并离线快照（.tpfmerge，底层标准 .xlsx 格式）原子读写与样式复用服务。"""

from datetime import datetime
import json
import os
from typing import Any, Dict, List, Optional, Tuple
import uuid

import openpyxl
from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side

from src.Core.Constants import ETableReviewStatus, kMergeSnapshotSuffix
from src.Core.Exceptions import ExcelFormatError
from src.Core.PathResolver import ToWinLongPath
from src.Core.TableMergeModels import (
    CellSnapshot,
    CellStyleInfo,
    TableMergeConfig,
    TableMergeProject,
    TableSheetSnapshot,
)
from src.Services.TableRecognizer import _ExtractOpenpyxlCellStyle


kSnapshotMetaSheetName: str = "_TPF_META"
kSnapshotConfigSheetName: str = "_TPF_CONFIG"
kSnapshotHistorySheetName: str = "_TPF_HISTORY"

kSnapshotMetaHeaders: Tuple[str, ...] = (
    "RecordId",
    "OriginalOrder",
    "MergeOrder",
    "SourceExcelRow",
    "SourceFilePath",
    "SourceSheetName",
    "SnapshotSheetName",
    "TargetOutputPath",
    "Status",
    "HeaderRow",
    "FooterRow",
    "MaxRow",
    "MaxCol",
    "bIsCsv",
    "SourceSheetTotalCount",
    "RuleHitsSummary",
    "WarningReasonsJson",
    "ExtraNotesJson",
    "bHasUncachedFormula",
)


def _BuildOpenpyxlColor(InColorSpec: str) -> Optional[Color]:
    """将 _ExtractColorSpec 产出的颜色规范字符串还原为 openpyxl Color 对象（支持 rgb/theme/indexed）。"""
    if not InColorSpec:
        return None
    try:
        if InColorSpec.startswith("rgb:"):
            RgbHex: str = InColorSpec[4:]
            if len(RgbHex) == 8:
                return Color(rgb=RgbHex)
            if len(RgbHex) == 6:
                return Color(rgb="FF" + RgbHex)
        elif InColorSpec.startswith("theme:"):
            Parts = InColorSpec.split(":")
            if len(Parts) >= 3:
                return Color(theme=int(Parts[1]), tint=float(Parts[2]))
        elif InColorSpec.startswith("indexed:"):
            return Color(indexed=int(InColorSpec[8:]))
        elif len(InColorSpec) == 8:
            return Color(rgb=InColorSpec)
        elif len(InColorSpec) == 6:
            return Color(rgb="FF" + InColorSpec)
    except Exception:
        return None
    return None


def _BuildOpenpyxlSide(InStyle: str, InColorSpec: str) -> Optional[Side]:
    """构建单条边框 Side 对象；无边框线型返回 None。"""
    if not InStyle:
        return None
    ColorObj = _BuildOpenpyxlColor(InColorSpec)
    if ColorObj is not None:
        return Side(style=InStyle, color=ColorObj)
    return Side(style=InStyle)


class _StyleObjectCache:
    """按样式签名缓存 openpyxl 样式对象，高保真还原字体、填充、四边边框与对齐并避免大表内存膨胀。"""

    def __init__(self) -> None:
        self._FontCache: Dict[Tuple[Any, ...], Font] = {}
        self._FillCache: Dict[Tuple[str, str], PatternFill] = {}
        self._AlignCache: Dict[Tuple[Any, ...], Alignment] = {}
        self._BorderCache: Dict[Tuple[str, ...], Border] = {}

    def ApplyToCell(self, InOutCell: Any, InStyle: CellStyleInfo, InbPreserveStyle: bool) -> None:
        """将 CellStyleInfo 完整写入目标 openpyxl 单元格（始终保留数字格式，按需写入外观样式）。"""
        if InStyle.NumberFormat:
            InOutCell.number_format = InStyle.NumberFormat
        if not InbPreserveStyle:
            return

        # 还原字体（名称、字号、加粗、斜体、下划线、删除线、RGB/Theme/Indexed 颜色）
        if (
            InStyle.FontName
            or InStyle.FontSize
            or InStyle.bFontBold
            or InStyle.bFontItalic
            or InStyle.FontUnderline
            or InStyle.bFontStrike
            or InStyle.FontColorHex
        ):
            FontKey = (
                InStyle.FontName,
                InStyle.FontSize,
                InStyle.bFontBold,
                InStyle.bFontItalic,
                InStyle.FontUnderline,
                InStyle.bFontStrike,
                InStyle.FontColorHex,
            )
            CachedFont = self._FontCache.get(FontKey)
            if CachedFont is None:
                FontKwargs: Dict[str, Any] = {
                    "bold": InStyle.bFontBold,
                    "italic": InStyle.bFontItalic,
                    "strike": InStyle.bFontStrike,
                }
                if InStyle.FontName:
                    FontKwargs["name"] = InStyle.FontName
                if InStyle.FontSize:
                    FontKwargs["size"] = InStyle.FontSize
                if InStyle.FontUnderline:
                    FontKwargs["underline"] = InStyle.FontUnderline
                FontColorObj = _BuildOpenpyxlColor(InStyle.FontColorHex)
                if FontColorObj is not None:
                    FontKwargs["color"] = FontColorObj
                CachedFont = Font(**FontKwargs)
                self._FontCache[FontKey] = CachedFont
            InOutCell.font = CachedFont

        # 还原背景填充（支持纯色与非纯色图案、RGB/Theme/Indexed 颜色）
        EffectiveFillType: str = InStyle.FillType or ("solid" if InStyle.FillColorHex else "")
        if EffectiveFillType and (InStyle.FillColorHex or EffectiveFillType != "solid"):
            FillKey = (EffectiveFillType, InStyle.FillColorHex)
            CachedFill = self._FillCache.get(FillKey)
            if CachedFill is None:
                FillColorObj = _BuildOpenpyxlColor(InStyle.FillColorHex)
                if FillColorObj is not None:
                    CachedFill = PatternFill(
                        fgColor=FillColorObj,
                        fill_type=EffectiveFillType,
                    )
                else:
                    CachedFill = PatternFill(fill_type=EffectiveFillType)
                self._FillCache[FillKey] = CachedFill
            InOutCell.fill = CachedFill

        # 还原对齐方式（水平/垂直对齐、自动换行、缩小填充、旋转、缩进）
        if (
            InStyle.HAlign
            or InStyle.VAlign
            or InStyle.bWrapText
            or InStyle.bShrinkToFit
            or InStyle.TextRotation
            or InStyle.Indent
        ):
            AlignKey = (
                InStyle.HAlign,
                InStyle.VAlign,
                InStyle.bWrapText,
                InStyle.bShrinkToFit,
                InStyle.TextRotation,
                InStyle.Indent,
            )
            CachedAlign = self._AlignCache.get(AlignKey)
            if CachedAlign is None:
                AlignKwargs: Dict[str, Any] = {
                    "wrap_text": InStyle.bWrapText,
                    "shrink_to_fit": InStyle.bShrinkToFit,
                }
                if InStyle.HAlign:
                    AlignKwargs["horizontal"] = InStyle.HAlign
                if InStyle.VAlign:
                    AlignKwargs["vertical"] = InStyle.VAlign
                if InStyle.TextRotation:
                    AlignKwargs["text_rotation"] = InStyle.TextRotation
                if InStyle.Indent:
                    AlignKwargs["indent"] = InStyle.Indent
                CachedAlign = Alignment(**AlignKwargs)
                self._AlignCache[AlignKey] = CachedAlign
            InOutCell.alignment = CachedAlign

        # 还原四边独立边框线型与颜色（保留原边框粗细、双线、虚线与颜色，不再硬编码浅灰细线）
        if (
            InStyle.BorderLeftStyle
            or InStyle.BorderRightStyle
            or InStyle.BorderTopStyle
            or InStyle.BorderBottomStyle
        ):
            BorderKey = (
                InStyle.BorderLeftStyle,
                InStyle.BorderLeftColor,
                InStyle.BorderRightStyle,
                InStyle.BorderRightColor,
                InStyle.BorderTopStyle,
                InStyle.BorderTopColor,
                InStyle.BorderBottomStyle,
                InStyle.BorderBottomColor,
            )
            CachedBorder = self._BorderCache.get(BorderKey)
            if CachedBorder is None:
                BorderKwargs: Dict[str, Any] = {}
                LeftSide = _BuildOpenpyxlSide(InStyle.BorderLeftStyle, InStyle.BorderLeftColor)
                RightSide = _BuildOpenpyxlSide(InStyle.BorderRightStyle, InStyle.BorderRightColor)
                TopSide = _BuildOpenpyxlSide(InStyle.BorderTopStyle, InStyle.BorderTopColor)
                BottomSide = _BuildOpenpyxlSide(InStyle.BorderBottomStyle, InStyle.BorderBottomColor)
                if LeftSide is not None:
                    BorderKwargs["left"] = LeftSide
                if RightSide is not None:
                    BorderKwargs["right"] = RightSide
                if TopSide is not None:
                    BorderKwargs["top"] = TopSide
                if BottomSide is not None:
                    BorderKwargs["bottom"] = BottomSide
                CachedBorder = Border(**BorderKwargs)
                self._BorderCache[BorderKey] = CachedBorder
            InOutCell.border = CachedBorder


class TableMergeSnapshotService:
    """负责 .tpfmerge 快照包（底层标准 .xlsx 格式）的创建、原子保存与重新加载。"""

    @staticmethod
    def BuildDefaultSnapshotPath(InReviewDir: str) -> str:
        """在识别结果目录下生成带时间戳的唯一 .tpfmerge 快照路径。"""
        os.makedirs(ToWinLongPath(InReviewDir), exist_ok=True)
        Stamp: str = datetime.now().strftime("%Y%m%d_%H%M%S")
        Candidate: str = os.path.join(InReviewDir, f"表格合并_识别快照_{Stamp}{kMergeSnapshotSuffix}")
        Counter: int = 1
        while os.path.exists(ToWinLongPath(Candidate)):
            Candidate = os.path.join(
                InReviewDir, f"表格合并_识别快照_{Stamp}_{Counter}{kMergeSnapshotSuffix}"
            )
            Counter += 1
        return Candidate

    @classmethod
    def SaveSnapshot(cls, InProject: TableMergeProject) -> str:
        """
        Description:
            将内存中的 TableMergeProject 完整原子保存为 .tpfmerge 文件（标准 .xlsx 结构，WPS 可直接打开）。
            包含 _TPF_META 元数据表、_TPF_CONFIG 配置表、_TPF_HISTORY 撤销/重做历史表与全部 DATA_xxxx 数据表。
        Arguments:
            InProject - Supplies: TableMergeProject，待持久化的表格合并识别项目对象。
        Return:
            str，最终保存成功的 .tpfmerge 完整路径。
        Environment:
            可在主线程或后台线程调用；要求目标快照目录具备写权限，内部通过临时文件原子替换防损坏。
        """
        TargetPath: str = InProject.SnapshotPath
        TargetDir: str = os.path.dirname(os.path.abspath(TargetPath))
        os.makedirs(ToWinLongPath(TargetDir), exist_ok=True)

        Workbook: openpyxl.Workbook = openpyxl.Workbook()
        StyleCache: _StyleObjectCache = _StyleObjectCache()

        # 写入元数据索引表 _TPF_META
        MetaSheet = Workbook.active
        MetaSheet.title = kSnapshotMetaSheetName
        MetaSheet.append(list(kSnapshotMetaHeaders))
        for Sheet in InProject.Sheets:
            MetaSheet.append(
                [
                    Sheet.RecordId,
                    Sheet.OriginalOrder,
                    Sheet.MergeOrder,
                    Sheet.SourceExcelRow,
                    Sheet.SourceFilePath,
                    Sheet.SourceSheetName,
                    Sheet.SnapshotSheetName,
                    Sheet.TargetOutputPath,
                    Sheet.Status.value,
                    Sheet.HeaderRow,
                    Sheet.FooterRow,
                    Sheet.MaxRow,
                    Sheet.MaxCol,
                    1 if Sheet.bIsCsv else 0,
                    Sheet.SourceSheetTotalCount,
                    Sheet.RuleHitsSummary,
                    json.dumps(Sheet.WarningReasons, ensure_ascii=False),
                    json.dumps(Sheet.ExtraNotes, ensure_ascii=False),
                    1 if Sheet.bHasUncachedFormula else 0,
                ]
            )

        # 写入配置表 _TPF_CONFIG 与撤销/重做历史表 _TPF_HISTORY
        ConfigSheet = Workbook.create_sheet(title=kSnapshotConfigSheetName)
        ConfigSheet.append(["Key", "ValueJson"])
        ConfigSheet.append(["Config", json.dumps(InProject.Config.ToDict(), ensure_ascii=False)])

        HistorySheet = Workbook.create_sheet(title=kSnapshotHistorySheetName)
        HistorySheet.append(["StackName", "PayloadJson"])
        HistorySheet.append(["UndoStack", json.dumps(InProject.UndoStack, ensure_ascii=False)])
        HistorySheet.append(["RedoStack", json.dumps(InProject.RedoStack, ensure_ascii=False)])

        # 写入每张源工作表的完整数值与单元格格式快照
        bPreserveStyle: bool = InProject.Config.bPreserveCellStyle
        for Sheet in InProject.Sheets:
            DataSheet = Workbook.create_sheet(title=Sheet.SnapshotSheetName)
            for RowIdx, RowCells in enumerate(Sheet.Rows, start=1):
                for ColIdx, CellSnap in enumerate(RowCells, start=1):
                    CellObj = DataSheet.cell(row=RowIdx, column=ColIdx, value=CellSnap.Value)
                    StyleCache.ApplyToCell(CellObj, CellSnap.Style, bPreserveStyle)

        # 原子写入临时文件后替换目标 .tpfmerge
        TempPath: str = os.path.join(TargetDir, f".__tmp_{uuid.uuid4().hex}_{os.path.basename(TargetPath)}")
        LongTemp: str = ToWinLongPath(TempPath)
        LongTarget: str = ToWinLongPath(TargetPath)
        try:
            Workbook.save(LongTemp)
            Workbook.close()
            os.replace(LongTemp, LongTarget)
        except Exception:
            try:
                Workbook.close()
            except Exception:
                pass
            if os.path.exists(LongTemp):
                try:
                    os.remove(LongTemp)
                except OSError:
                    pass
            raise

        return TargetPath

    @classmethod
    def LoadSnapshot(cls, InSnapshotPath: str) -> TableMergeProject:
        """
        Description:
            加载已保存的 .tpfmerge 快照文件并还原为完整的 TableMergeProject（含元数据、数据样式与
            Undo/Redo 历史栈）。文件缺失或缺少必需系统表时抛出 ExcelFormatError。
        Arguments:
            InSnapshotPath - Supplies: str，待加载的 .tpfmerge 快照文件路径。
        Return:
            TableMergeProject，已还原至内存的完整审批项目对象。
        Environment:
            无线程限制；内部通过 try/finally 确保打开的 openpyxl Workbook 句柄释放。
        """
        LongPath: str = ToWinLongPath(InSnapshotPath)
        if not os.path.isfile(LongPath):
            raise ExcelFormatError(f"识别快照文件不存在：{InSnapshotPath}")

        try:
            with open(LongPath, "rb") as FileHandle:
                Workbook = openpyxl.load_workbook(filename=FileHandle, data_only=True)
        except Exception as Err:
            raise ExcelFormatError(f"无法读取 .tpfmerge 快照文件：{Err}") from Err

        try:
            if kSnapshotMetaSheetName not in Workbook.sheetnames:
                raise ExcelFormatError("无效的 .tpfmerge 快照：缺少 _TPF_META 元数据表")

            # 恢复配置对象
            Config: TableMergeConfig = TableMergeConfig()
            if kSnapshotConfigSheetName in Workbook.sheetnames:
                CfgWs = Workbook[kSnapshotConfigSheetName]
                for Row in CfgWs.iter_rows(min_row=2, values_only=True):
                    if Row and Row[0] == "Config" and Row[1]:
                        Config = TableMergeConfig.FromDict(json.loads(str(Row[1])))

            # 恢复撤销/重做历史栈
            UndoStack: List[List[Dict[str, Any]]] = []
            RedoStack: List[List[Dict[str, Any]]] = []
            if kSnapshotHistorySheetName in Workbook.sheetnames:
                HistWs = Workbook[kSnapshotHistorySheetName]
                for Row in HistWs.iter_rows(min_row=2, values_only=True):
                    if not Row or len(Row) < 2 or not Row[1]:
                        continue
                    if Row[0] == "UndoStack":
                        UndoStack = json.loads(str(Row[1]))
                    elif Row[0] == "RedoStack":
                        RedoStack = json.loads(str(Row[1]))

            # 恢复每张表的元数据与对应 DATA_xxxx 完整单元格快照
            MetaWs = Workbook[kSnapshotMetaSheetName]
            Sheets: List[TableSheetSnapshot] = []
            for Row in MetaWs.iter_rows(min_row=2, values_only=True):
                if not Row or not Row[0]:
                    continue
                SnapSheetName: str = str(Row[6])
                RowsData: List[List[CellSnapshot]] = []
                if SnapSheetName in Workbook.sheetnames:
                    DataWs = Workbook[SnapSheetName]
                    MaxR: int = DataWs.max_row or 0
                    MaxC: int = DataWs.max_column or 0
                    for RIdx in range(1, MaxR + 1):
                        RowCells: List[CellSnapshot] = []
                        for CIdx in range(1, MaxC + 1):
                            CellObj = DataWs.cell(row=RIdx, column=CIdx)
                            StyleInfo: CellStyleInfo = _ExtractOpenpyxlCellStyle(
                                CellObj, Config.bPreserveCellStyle
                            )
                            RowCells.append(CellSnapshot(Value=CellObj.value, Style=StyleInfo))
                        RowsData.append(RowCells)

                SheetSnap: TableSheetSnapshot = TableSheetSnapshot(
                    RecordId=str(Row[0]),
                    OriginalOrder=int(Row[1]),
                    MergeOrder=int(Row[2]),
                    SourceExcelRow=int(Row[3]),
                    SourceFilePath=str(Row[4] or ""),
                    SourceSheetName=str(Row[5] or ""),
                    SnapshotSheetName=SnapSheetName,
                    TargetOutputPath=str(Row[7] or ""),
                    Status=ETableReviewStatus(str(Row[8] or ETableReviewStatus.Pending.value)),
                    HeaderRow=int(Row[9] or 1),
                    FooterRow=int(Row[10] or (len(RowsData) + 1)),
                    MaxRow=int(Row[11] or len(RowsData)),
                    MaxCol=int(Row[12] or 0),
                    bIsCsv=bool(Row[13]),
                    SourceSheetTotalCount=int(Row[14] or 1),
                    RuleHitsSummary=str(Row[15] or ""),
                    WarningReasons=json.loads(str(Row[16])) if Row[16] else [],
                    ExtraNotes=json.loads(str(Row[17])) if Row[17] else [],
                    Rows=RowsData,
                    bHasUncachedFormula=bool(Row[18]) if len(Row) > 18 else False,
                )
                Sheets.append(SheetSnap)

            return TableMergeProject(
                SnapshotPath=InSnapshotPath,
                Config=Config,
                Sheets=Sheets,
                UndoStack=UndoStack,
                RedoStack=RedoStack,
            )
        finally:
            Workbook.close()
