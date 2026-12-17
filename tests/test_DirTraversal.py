# -*- coding: utf-8 -*-
"""FsScanner 与 ClipboardFormatter 单元测试。"""

import os
import tempfile
import unittest

from src.Core.ClipboardFormatter import ClipboardFormatter
from src.Core.FsScanner import FsScanner


class TestDirTraversalCore(unittest.TestCase):
    """验证目录遍历扫描、深度统计、树形分支与剪贴板对齐格式化逻辑。"""

    def test_ScannerShallowDeepAndFlatten(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            SubDir: str = os.path.join(TempDir, "alpha")
            os.makedirs(SubDir)
            RootFile: str = os.path.join(TempDir, "root.txt")
            InnerFile: str = os.path.join(SubDir, "child.txt")
            with open(RootFile, "wb") as F:
                F.write(b"1234")
            with open(InnerFile, "wb") as F:
                F.write(b"123456")

            Scanner: FsScanner = FsScanner()
            # 浅扫描仅第 0 层
            bOk, ShallowRoot, _ = Scanner.ScanDirectory(TempDir, InOptDeepScan=False, InOptCollectFileSize=False)
            self.assertTrue(bOk)
            self.assertIsNotNone(ShallowRoot)
            self.assertEqual(FsScanner.CalculateMaxDepth(ShallowRoot), 0)

            # 深度扫描 + 统计大小
            bOkDeep, DeepRoot, _ = Scanner.ScanDirectory(TempDir, InOptDeepScan=True, InOptCollectFileSize=True)
            self.assertTrue(bOkDeep)
            self.assertEqual(FsScanner.CalculateMaxDepth(DeepRoot), 1)
            self.assertEqual(DeepRoot.FileSizeBytes, 10)
            self.assertEqual(DeepRoot.RecursiveFileCount, 2)
            self.assertEqual(DeepRoot.RecursiveDirCount, 1)

            Flattened = FsScanner.GenerateFlattenedList(
                InRootNode=DeepRoot,
                InMaxAllowedDepth=1,
                InOptStatType="ALL",
                InOptSortKey="以文件名称正序",
            )
            Names = [Node.Name for Node, _, _ in Flattened]
            self.assertEqual(Names, ["alpha", "child.txt", "root.txt"])
            # 子节点 child.txt 应有树形末端分支符 ┗
            self.assertEqual(Flattened[1][1], "┗")

    def test_ClipboardFormatterExcelTabAndMarkdown(self) -> None:
        Headers = ["文件名", "文件路径"]
        Rows = [
            {
                "RawName": "dirA",
                "TextPrefix": "",
                "VisualName": "dirA",
                "Depth": 0,
                "文件路径": r".\dirA",
            },
            {
                "RawName": "a.txt",
                "TextPrefix": "┗",
                "VisualName": "┗a.txt",
                "Depth": 1,
                "文件路径": r".\dirA\a.txt",
            },
        ]

        ExcelText: str = ClipboardFormatter.FormatData(
            InHeaders=Headers,
            InRowsData=Rows,
            InExportFormat="EXCEL",
            InCopyStyle="TAB制表符",
            InbIncludeHeader=True,
        )
        Lines = ExcelText.splitlines()
        self.assertEqual(Lines[0], "文件名\t\t文件路径")
        self.assertEqual(Lines[1], "dirA\t\t.\\dirA")
        self.assertEqual(Lines[2], "\ta.txt\t.\\dirA\\a.txt")

        MdText: str = ClipboardFormatter.FormatData(
            InHeaders=Headers,
            InRowsData=Rows,
            InExportFormat="Markdown",
            InCopyStyle="文本制表符",
            InbIncludeHeader=True,
        )
        self.assertIn("| 文件名 | 文件路径 |", MdText)
        self.assertIn("| ┗a.txt | .\\dirA\\a.txt |", MdText)


if __name__ == "__main__":
    unittest.main()
