# -*- coding: utf-8 -*-
"""ExcelService 模板生成、导入校验与日志导出单元测试。"""

import os
import tempfile
import unittest

import openpyxl

from src.Core.Constants import EFunctionType, ETaskStatus
from src.Core.Exceptions import ExcelFormatError
from src.Core.Models import ExecutionLogRow
from src.Services.ExcelService import ExcelService


class TestExcelService(unittest.TestCase):
    """测试模板递增生成、任务表解析（含错误行容错）与日志导出。"""

    def test_GenerateTemplateTimestampNaming(self) -> None:
        import re

        with tempfile.TemporaryDirectory() as TempDir:
            FirstPath: str = ExcelService.GenerateTemplate(EFunctionType.BatchCopy, TempDir)
            SecondPath: str = ExcelService.GenerateTemplate(EFunctionType.BatchCopy, TempDir)
            FirstName: str = os.path.basename(FirstPath)
            SecondName: str = os.path.basename(SecondPath)
            self.assertRegex(FirstName, r"^批量复制_模板_\d{8}_\d{6}\.xlsx$")
            self.assertNotEqual(FirstName, SecondName)

            Wb = openpyxl.load_workbook(FirstPath)
            Headers = [Cell.value for Cell in Wb.active[1]]
            Wb.close()
            self.assertEqual(Headers, ["原路径", "原文件", "保存路径", "保存文件"])

    def test_ParseCopyExcelWithValidAndInvalidRows(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            XlsxPath: str = os.path.join(TempDir, "tasks.xlsx")
            Wb = openpyxl.Workbook()
            Ws = Wb.active
            Ws.append(["原路径", "原文件", "保存路径", "保存文件"])
            Ws.append([r"C:\a", "a.txt", "C:\\b\\", ""])
            Ws.append(["C:\\d\\", "", "C:\\b\\", ""])  # 故意构造非法行
            Wb.save(XlsxPath)
            Wb.close()

            Tasks = ExcelService.ParseTasksFromExcel(XlsxPath, EFunctionType.BatchCopy, 1)
            self.assertEqual(len(Tasks), 2)
            self.assertEqual(Tasks[0].Status, ETaskStatus.Pending)
            self.assertEqual(Tasks[0].ResolvedSourcePath, r"C:\a\a.txt")
            self.assertEqual(Tasks[0].ResolvedTargetPath, r"C:\b\a.txt")
            self.assertEqual(Tasks[1].Status, ETaskStatus.Invalid)

    def test_ParseExcelHeaderNotInFirstRowAndMissingColumns(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            XlsxPath: str = os.path.join(TempDir, "offset_header.xlsx")
            Wb = openpyxl.Workbook()
            Ws = Wb.active
            Ws.append(["项目说明：请勿修改以下格式"])
            Ws.append(["原路径说明", "保存路径备注"])  # 子串干扰行，不应匹配为表头
            Ws.append([None, None])
            Ws.append(["原路径", "保存路径"])  # 第 4 行表头，且缺少“原文件”和“保存文件”列
            Ws.append([r"C:\a\a.txt", "C:\\b\\"])
            Wb.save(XlsxPath)
            Wb.close()

            Tasks = ExcelService.ParseTasksFromExcel(XlsxPath, EFunctionType.BatchCopy, 1)
            self.assertEqual(len(Tasks), 1)
            self.assertEqual(Tasks[0].ExcelRowNumber, 5)
            self.assertEqual(Tasks[0].Status, ETaskStatus.Pending)
            self.assertEqual(Tasks[0].ResolvedSourcePath, r"C:\a\a.txt")
            self.assertEqual(Tasks[0].ResolvedTargetPath, r"C:\b\a.txt")

    def test_ParseExcelNoMatchingHeaderRaises(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            XlsxPath: str = os.path.join(TempDir, "no_header.xlsx")
            Wb = openpyxl.Workbook()
            Ws = Wb.active
            Ws.append(["原路径说明", "其他列"])
            Ws.append([r"C:\a\a.txt", "C:\\b\\"])
            Wb.save(XlsxPath)
            Wb.close()

            with self.assertRaises(ExcelFormatError):
                ExcelService.ParseTasksFromExcel(XlsxPath, EFunctionType.BatchCopy, 1)

    def test_ExportExecutionLogs(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            Rows = [
                ExecutionLogRow(
                    TimestampText="2026-12-14 15:30:00",
                    TaskId=1,
                    SourceExcelPath=r"C:\demo.xlsx",
                    ExcelRowNumber=2,
                    FunctionType=EFunctionType.BatchCopy.value,
                    SourcePath=r"C:\a\a.txt",
                    TargetPath=r"C:\b\a.txt",
                    ActualPath=r"C:\b\a_from_a.txt",
                    Status=ETaskStatus.SuccessRenamed.value,
                    DetailMessage="文件已复制（冲突已重命名）",
                    ElapsedSeconds=0.123,
                )
            ]
            LogPath: str = ExcelService.ExportExecutionLogs(EFunctionType.BatchCopy, Rows, TempDir)
            self.assertTrue(os.path.isfile(LogPath))
            self.assertRegex(os.path.basename(LogPath), r"^批量复制_日志_\d{8}_\d{6}\.xlsx$")
            Wb = openpyxl.load_workbook(LogPath)
            Headers = [Cell.value for Cell in Wb.active[1]]
            self.assertIn("实际路径", Headers)
            self.assertEqual(Wb.active.max_row, 2)
            Wb.close()


if __name__ == "__main__":
    unittest.main()
