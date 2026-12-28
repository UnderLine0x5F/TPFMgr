# -*- coding: utf-8 -*-
"""公共 openpyxl 单元格样式对象缓存模块，供快照服务与表格合并引擎共享复用。"""

from typing import Any, Dict, Optional, Tuple

from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side

from src.Core.TableMergeModels import CellStyleInfo


def BuildOpenpyxlColor(InColorSpec: str) -> Optional[Color]:
    """将颜色规范字符串还原为 openpyxl Color 对象（支持 rgb / theme / indexed）。"""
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


def BuildOpenpyxlSide(InStyle: str, InColorSpec: str) -> Optional[Side]:
    """构建单条边框 Side 对象；无边框线型返回 None。"""
    if not InStyle:
        return None
    ColorObj = BuildOpenpyxlColor(InColorSpec)
    if ColorObj is not None:
        return Side(style=InStyle, color=ColorObj)
    return Side(style=InStyle)


class ExcelStyleCache:
    """按样式签名缓存 openpyxl 样式对象，高保真还原字体、填充、四边边框与对齐并避免大表内存膨胀。"""

    def __init__(self) -> None:
        self._FontCache: Dict[Tuple[Any, ...], Font] = {}
        self._FillCache: Dict[Tuple[str, str], PatternFill] = {}
        self._AlignCache: Dict[Tuple[Any, ...], Alignment] = {}
        self._BorderCache: Dict[Tuple[str, ...], Border] = {}

    def ApplyToCell(self, InOutCell: Any, InStyle: CellStyleInfo, InbPreserveStyle: bool) -> None:
        """
        Description:
            将 CellStyleInfo 完整写入目标 openpyxl 单元格：始终保留数字格式，当 InbPreserveStyle
            为 True 时按缓存复用并还原字体、背景填充、对齐与四边独立边框线型/颜色。
        Arguments:
            InOutCell - Mutates: Any，待写入样式的 openpyxl Cell 对象。
            InStyle - Supplies: CellStyleInfo，源单元格提取出的样式快照对象。
            InbPreserveStyle - Supplies: bool，是否还原外观样式（False 时仅保留数字格式）。
        Return: None
        Environment: None
        """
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
                FontColorObj = BuildOpenpyxlColor(InStyle.FontColorHex)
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
                FillColorObj = BuildOpenpyxlColor(InStyle.FillColorHex)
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

        # 还原四边独立边框线型与颜色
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
                LeftSide = BuildOpenpyxlSide(InStyle.BorderLeftStyle, InStyle.BorderLeftColor)
                RightSide = BuildOpenpyxlSide(InStyle.BorderRightStyle, InStyle.BorderRightColor)
                TopSide = BuildOpenpyxlSide(InStyle.BorderTopStyle, InStyle.BorderTopColor)
                BottomSide = BuildOpenpyxlSide(InStyle.BorderBottomStyle, InStyle.BorderBottomColor)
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
