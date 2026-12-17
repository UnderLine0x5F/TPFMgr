# -*- coding: utf-8 -*-
"""表格合并识别引擎、.tpfmerge 快照与异构表头合并全量单元测试。"""

import os
import tempfile
import threading
import unittest

import openpyxl

from src.Core.Constants import EConflictPolicy, ETableReviewStatus, ETaskStatus
from src.Core.TableMergeModels import TableMergeConfig, TableMergeProject
from src.Services.TableMergeEngine import TableMergeEngine
from src.Services.TableMergeSnapshotService import TableMergeSnapshotService
from src.Services.TableRecognizer import CleanAndDeduplicateHeaders, TableRecognizer


class TestTableMergePipeline(unittest.TestCase):
    """验证表头/表尾识别、.tpfmerge 快照读写、Undo/Redo 与异构表头合并闭环。"""

    def test_RecognizeSnapshotUndoAndHeterogeneousMerge(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            # 构造表 1：第 1 行合并标题，第 2 行表头 (A, B)，3 行数据，第 6 行表尾“共3条”
            Src1Path: str = os.path.join(TempDir, "t1.xlsx")
            Wb1 = openpyxl.Workbook()
            Ws1 = Wb1.active
            Ws1.title = "账单1"
            Ws1["A1"] = "银行交易明细"
            Ws1.merge_cells("A1:B1")
            Ws1.append(["A ", " B\n"])  # 含空格与换行符，验证自动清洗
            Ws1["A2"].number_format = "@"
            Ws1["A2"].font = openpyxl.styles.Font(name="SimSun", size=12, bold=True)
            Ws1["A2"].fill = openpyxl.styles.PatternFill(start_color="FFCCE5FF", end_color="FFCCE5FF", fill_type="solid")
            Ws1.append([1, 2])
            Ws1.append([2, 3])
            Ws1.append([3, 4])
            Ws1.append(["共3条"])
            Wb1.save(Src1Path)
            Wb1.close()

            # 构造表 2：CSV 文件，表头 (A, C)，2 行数据，末尾“共2条”
            Src2Path: str = os.path.join(TempDir, "t2.csv")
            with open(Src2Path, "w", encoding="utf-8-sig", newline="") as F:
                F.write("A,C\n4,5\n5,6\n共2条\n")

            OutMergedPath: str = os.path.join(TempDir, "merged.xlsx")
            Config: TableMergeConfig = TableMergeConfig(
                bDetectHeader=True,
                HeaderScanRows=8,
                bHeaderMergedCells=True,
                bHeaderFirstMaxCols=True,
                bDetectFooter=True,
                FooterScanRows=5,
                bFooterMergedCells=True,
                bFooterMinColsEnabled=True,
                FooterMinColsThreshold=2,
                bAttachSourceCols=True,
                bAttachSourceFile=True,
                bAttachSourceSheet=True,
                bAttachSourceRow=True,
                bAddFirstRowHyperlink=True,
            )

            Snaps1 = TableRecognizer.LoadAndRecognizeWorkbook(
                InSourcePath=Src1Path,
                InTargetOutputPath=OutMergedPath,
                InSourceExcelRow=2,
                InConfig=Config,
                InStartOrder=1,
                InStartSnapshotIndex=1,
            )
            Snaps2 = TableRecognizer.LoadAndRecognizeWorkbook(
                InSourcePath=Src2Path,
                InTargetOutputPath=OutMergedPath,
                InSourceExcelRow=3,
                InConfig=Config,
                InStartOrder=2,
                InStartSnapshotIndex=2,
            )
            self.assertEqual(Snaps1[0].HeaderRow, 2)
            self.assertEqual(Snaps1[0].FooterRow, 6)
            self.assertEqual(Snaps2[0].HeaderRow, 1)
            self.assertEqual(Snaps2[0].FooterRow, 4)

            # 创建项目并测试撤销/重做 + 快照原子落盘与重载
            SnapPath: str = TableMergeSnapshotService.BuildDefaultSnapshotPath(TempDir)
            Project = TableMergeProject(
                SnapshotPath=SnapPath,
                Config=Config,
                Sheets=Snaps1 + Snaps2,
            )
            Project.PushUndoSnapshot()
            Project.Sheets[0].Status = ETableReviewStatus.Approved
            Project.Sheets[1].Status = ETableReviewStatus.Approved

            # 验证撤销与重做
            self.assertTrue(Project.Undo())
            self.assertEqual(Project.Sheets[0].Status, ETableReviewStatus.Pending)
            self.assertTrue(Project.Redo())
            self.assertEqual(Project.Sheets[0].Status, ETableReviewStatus.Approved)

            TableMergeSnapshotService.SaveSnapshot(Project)
            Reloaded = TableMergeSnapshotService.LoadSnapshot(SnapPath)
            self.assertEqual(len(Reloaded.Sheets), 2)
            self.assertEqual(len(Reloaded.UndoStack), 1)
            self.assertEqual(Reloaded.Sheets[0].Status, ETableReviewStatus.Approved)

            # 执行异构表头合并
            Engine = TableMergeEngine()
            SelectedIds = {S.RecordId for S in Reloaded.Sheets}
            Rows = Engine.ExecuteMergeForApproved(
                InOutProject=Reloaded,
                InSelectedRecordIds=SelectedIds,
                InConflictPolicy=EConflictPolicy.Rename,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual([R.Status for R in Rows], [ETaskStatus.Success.value, ETaskStatus.Success.value])
            self.assertEqual(Reloaded.Sheets[0].Status, ETableReviewStatus.Executed)
            self.assertTrue(os.path.isfile(OutMergedPath))

            # 校验合并结果：表头应为 [来源文件, 来源工作表, 来源行号, A, B, C]，数据共 5 行
            OutWb = openpyxl.load_workbook(OutMergedPath)
            OutWs = OutWb.active
            Headers = [Cell.value for Cell in OutWs[1]]
            self.assertEqual(Headers, ["来源文件", "来源工作表", "来源行号", "A", "B", "C"])
            # 验证合并表头 'A'（第 4 列）沿用源表 1 表头的原始数字格式、字体与填充色
            HeaderACell = OutWs.cell(row=1, column=4)
            self.assertEqual(HeaderACell.number_format, "@")
            self.assertEqual(HeaderACell.font.name, "SimSun")
            self.assertEqual(HeaderACell.fill.start_color.rgb, "FFCCE5FF")
            self.assertEqual(OutWs.max_row, 6)
            # 第 1 张表首行（第 2 行）应有超链接，第 2 行（第 3 行）不应有超链接
            self.assertIsNotNone(OutWs.cell(row=2, column=3).hyperlink)
            self.assertIsNone(OutWs.cell(row=3, column=3).hyperlink)
            # 第 2 张表（CSV）首行（第 5 行）应有超链接，且第 4 列 A='4'、第 5 列 B=None、第 6 列 C='5'
            self.assertIsNotNone(OutWs.cell(row=5, column=3).hyperlink)
            self.assertEqual(OutWs.cell(row=5, column=4).value, "4")
            self.assertIsNone(OutWs.cell(row=5, column=5).value)
            self.assertEqual(OutWs.cell(row=5, column=6).value, "5")
            OutWb.close()

            # 撤回至已审批后再次以 Rename 策略导出，应生成 merged_from_t1.xlsx 且状态为“成功但重命名”
            Reloaded.Sheets[0].Status = ETableReviewStatus.Approved
            Reloaded.Sheets[1].Status = ETableReviewStatus.Approved
            RenameRows = Engine.ExecuteMergeForApproved(
                InOutProject=Reloaded,
                InSelectedRecordIds=SelectedIds,
                InConflictPolicy=EConflictPolicy.Rename,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(RenameRows[0].Status, ETaskStatus.SuccessRenamed.value)
            self.assertTrue(os.path.isfile(os.path.join(TempDir, "merged_from_t1.xlsx")))

    def test_PreserveFullCellBordersThemeColorsAndUsedRangeHeader(self) -> None:
        from openpyxl.styles import Alignment, Border, Color, Font, PatternFill, Side

        with tempfile.TemporaryDirectory() as TempDir:
            # 构造顶部含 10 行空白的表格，验证 UsedRange 首行起算“识别前 8 行”以及四边边框/主题色保真
            SrcPath: str = os.path.join(TempDir, "styled.xlsx")
            Wb = openpyxl.Workbook()
            Ws = Wb.active
            Ws.title = "样式表"
            Ws.cell(row=11, column=1, value="日期")
            Ws.cell(row=11, column=2, value="金额")
            Ws.cell(row=12, column=1, value="2026-12-17")
            Ws.cell(row=12, column=2, value=12345.67)

            DataCell = Ws.cell(row=12, column=2)
            DataCell.number_format = "#,##0.00"
            DataCell.font = Font(
                name="Arial",
                size=11,
                bold=True,
                italic=True,
                underline="single",
                strike=True,
                color=Color(theme=4, tint=-0.25),
            )
            DataCell.fill = PatternFill(fgColor=Color(theme=5, tint=0.6), fill_type="solid")
            DataCell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True, indent=2)
            DataCell.border = Border(
                top=Side(style="medium", color="FF000000"),
                bottom=Side(style="double", color="FF112233"),
                left=Side(style="thin", color="FF0000FF"),
            )
            Wb.save(SrcPath)
            Wb.close()

            OutMergedPath: str = os.path.join(TempDir, "styled_out.xlsx")
            Config = TableMergeConfig(HeaderScanRows=8, FooterMinColsThreshold=0, bPreserveCellStyle=True)
            Snaps = TableRecognizer.LoadAndRecognizeWorkbook(
                InSourcePath=SrcPath,
                InTargetOutputPath=OutMergedPath,
                InSourceExcelRow=2,
                InConfig=Config,
                InStartOrder=1,
                InStartSnapshotIndex=1,
            )
            # 顶部 10 行全空，UsedRange 首行是第 11 行，因此表头必须正确识别为第 11 行
            self.assertEqual(Snaps[0].HeaderRow, 11)

            SnapPath: str = os.path.join(TempDir, "styled.tpfmerge")
            Project = TableMergeProject(SnapshotPath=SnapPath, Config=Config, Sheets=Snaps)
            Project.Sheets[0].Status = ETableReviewStatus.Approved
            TableMergeSnapshotService.SaveSnapshot(Project)
            Reloaded = TableMergeSnapshotService.LoadSnapshot(SnapPath)

            Engine = TableMergeEngine()
            Rows = Engine.ExecuteMergeForApproved(
                InOutProject=Reloaded,
                InSelectedRecordIds={Reloaded.Sheets[0].RecordId},
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(Rows[0].Status, ETaskStatus.Success.value)

            OutWb = openpyxl.load_workbook(OutMergedPath)
            OutWs = OutWb.active
            OutCell = OutWs.cell(row=2, column=2)
            self.assertEqual(OutCell.number_format, "#,##0.00")
            self.assertEqual(OutCell.font.name, "Arial")
            self.assertTrue(OutCell.font.bold)
            self.assertTrue(OutCell.font.italic)
            self.assertEqual(OutCell.font.underline, "single")
            self.assertTrue(OutCell.font.strike)
            self.assertEqual(OutCell.font.color.type, "theme")
            self.assertEqual(OutCell.font.color.theme, 4)
            self.assertEqual(OutCell.fill.fill_type, "solid")
            self.assertEqual(OutCell.fill.fgColor.type, "theme")
            self.assertEqual(OutCell.fill.fgColor.theme, 5)
            self.assertEqual(OutCell.alignment.horizontal, "right")
            self.assertEqual(OutCell.alignment.indent, 2)
            self.assertEqual(OutCell.border.top.style, "medium")
            self.assertEqual(OutCell.border.top.color.rgb, "FF000000")
            self.assertEqual(OutCell.border.bottom.style, "double")
            self.assertEqual(OutCell.border.bottom.color.rgb, "FF112233")
            self.assertEqual(OutCell.border.left.style, "thin")
            self.assertEqual(OutCell.border.left.color.rgb, "FF0000FF")
            self.assertTrue(OutCell.border.right is None or OutCell.border.right.style is None)
            OutWb.close()


if __name__ == "__main__":
    unittest.main()
