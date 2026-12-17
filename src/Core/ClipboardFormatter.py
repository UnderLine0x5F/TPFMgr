# -*- coding: utf-8 -*-
"""目录遍历剪贴板文本格式化纯逻辑模块（支持 EXCEL TSV 与 Markdown 表格）。"""

from typing import Any, Dict, List


class ClipboardFormatter:
    """将目录遍历表格行转换为可直接粘贴至 Excel 或 Markdown 文档的文本。"""

    @staticmethod
    def FormatData(
        InHeaders: List[str],
        InRowsData: List[Dict[str, Any]],
        InExportFormat: str,
        InCopyStyle: str,
        InbIncludeHeader: bool,
    ) -> str:
        """
        Description:
            将目录遍历表格行格式化为可直接粘贴至 Excel 的 TSV 文本或 Markdown 管道表格。
            在 EXCEL + TAB制表符 模式下，由于不同深度文件名占据多列缩进，会自动在表头和每行
            文件名后补齐对应数量的 \\t，确保后续列在 Excel 中严格垂直对齐。
        Arguments:
            InHeaders - Supplies: List[str]，当前表格可见列标题列表。
            InRowsData - Supplies: List[Dict[str, Any]]，包含 RawName、Depth 及各列值的行字典列表。
            InExportFormat - Supplies: str，目标格式（'EXCEL' 或 'Markdown'）。
            InCopyStyle - Supplies: str，层级展示风格（'TAB制表符'、'文本制表符'、'同级' 或 '可视'）。
            InbIncludeHeader - Supplies: bool，输出首行是否包含表头。
        Return:
            str，格式化后的多行文本；表头与数据均为空时返回空字符串。
        Environment: None
        """
        if not InRowsData and not InHeaders:
            return ""

        OutputLines: List[str] = []
        bIsMarkdown: bool = InExportFormat.upper() == "MARKDOWN"
        MaxDataDepth: int = max((Row.get("Depth", 0) for Row in InRowsData), default=0)

        # 生成表头行（EXCEL TAB 模式下补齐文件名跨列缩进占位符）
        if InbIncludeHeader and InHeaders:
            if bIsMarkdown:
                OutputLines.append("| " + " | ".join(InHeaders) + " |")
                OutputLines.append("| " + " | ".join(["---"] * len(InHeaders)) + " |")
            else:
                if InCopyStyle == "TAB制表符" and len(InHeaders) > 1 and InHeaders[0] == "文件名":
                    PaddingTabs: int = MaxDataDepth + 1
                    HeaderLine: str = InHeaders[0] + ("\t" * PaddingTabs) + "\t".join(InHeaders[1:])
                else:
                    HeaderLine = "\t".join(InHeaders)
                OutputLines.append(HeaderLine)

        # 逐行按所选缩进风格拼接首列文件名与其余可见列
        for RowMap in InRowsData:
            RowCells: List[str] = []
            BaseName: str = str(RowMap.get("RawName", ""))
            TextPrefix: str = str(RowMap.get("TextPrefix", ""))
            VisualName: str = str(RowMap.get("VisualName", BaseName))
            ItemDepth: int = int(RowMap.get("Depth", 0))

            if InCopyStyle == "TAB制表符":
                if not bIsMarkdown:
                    LeadingTabs: str = "\t" * ItemDepth
                    TrailingTabCount: int = max(1, MaxDataDepth - ItemDepth + 1) if len(InHeaders) > 1 else 0
                    FinalFileName: str = f"{LeadingTabs}{BaseName}{'\t' * TrailingTabCount}"
                else:
                    FinalFileName = f"{'&nbsp;&nbsp;' * ItemDepth}{BaseName}"
            elif InCopyStyle == "文本制表符":
                FinalFileName = f"{TextPrefix}{BaseName}"
            elif InCopyStyle == "同级":
                FinalFileName = BaseName
            else:
                FinalFileName = VisualName

            for ColHeader in InHeaders:
                if ColHeader == "文件名":
                    RowCells.append(FinalFileName)
                else:
                    RowCells.append(str(RowMap.get(ColHeader, "")))

            if bIsMarkdown:
                LineStr: str = "| " + " | ".join(RowCells) + " |"
            elif InCopyStyle == "TAB制表符" and len(InHeaders) > 1:
                LineStr = f"{RowCells[0]}" + "\t".join(RowCells[1:])
            else:
                LineStr = "\t".join(RowCells)

            OutputLines.append(LineStr)

        return "\n".join(OutputLines)
