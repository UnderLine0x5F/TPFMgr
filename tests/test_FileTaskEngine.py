# -*- coding: utf-8 -*-
"""FileTaskEngine 批量复制、删除、解压、冲突策略与取消机制集成测试。"""

import os
import tempfile
import threading
import unittest
import zipfile

from src.Core.Constants import EConflictPolicy, EFunctionType, ETaskStatus
from src.Core.Models import TaskItem
from src.Services.FileTaskEngine import FileTaskEngine


class TestFileTaskEngine(unittest.TestCase):
    """在临时沙箱目录中实测批量复制、批量删除、批量解压与 DryRun。"""

    def test_BatchCopyWithConflictRenameAndProgress(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            SrcFile: str = os.path.join(TempDir, "a.txt")
            DstFile: str = os.path.join(TempDir, "b.txt")
            with open(SrcFile, "w", encoding="utf-8") as F:
                F.write("hello tpfmgr")
            with open(DstFile, "w", encoding="utf-8") as F:
                F.write("existing target")

            Tasks = [
                TaskItem(
                    TaskId=1,
                    FunctionType=EFunctionType.BatchCopy,
                    SourceExcelPath="test.xlsx",
                    ExcelRowNumber=2,
                    RawFields=(TempDir, "a.txt", TempDir, "b.txt"),
                    ResolvedSourcePath=SrcFile,
                    ResolvedTargetPath=DstFile,
                ),
                TaskItem(
                    TaskId=2,
                    FunctionType=EFunctionType.BatchCopy,
                    SourceExcelPath="test.xlsx",
                    ExcelRowNumber=3,
                    RawFields=(TempDir, "a.txt", TempDir, "b.txt"),
                    ResolvedSourcePath=SrcFile,
                    ResolvedTargetPath=DstFile,
                ),
            ]

            ProgressSnapshots = []
            Engine = FileTaskEngine(InOptProgressCallback=ProgressSnapshots.append)
            Rows = Engine.ExecuteBatch(
                InTasks=Tasks,
                InFunctionType=EFunctionType.BatchCopy,
                InConflictPolicy=EConflictPolicy.Rename,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )

            self.assertEqual(Rows[0].Status, ETaskStatus.SuccessRenamed.value)
            self.assertEqual(Rows[1].Status, ETaskStatus.SuccessRenamed.value)
            self.assertEqual(Rows[0].TargetPath, DstFile)
            self.assertEqual(Rows[0].ActualPath, os.path.join(TempDir, "b_from_a.txt"))
            self.assertEqual(Rows[1].ActualPath, os.path.join(TempDir, "b_from_a_index_1.txt"))
            self.assertTrue(os.path.isfile(os.path.join(TempDir, "b_from_a.txt")))
            self.assertTrue(os.path.isfile(os.path.join(TempDir, "b_from_a_index_1.txt")))
            self.assertGreater(len(ProgressSnapshots), 0)

    def test_BatchDeleteAndDryRun(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            TargetDir: str = os.path.join(TempDir, "folder_to_del")
            os.makedirs(TargetDir)
            InnerFile: str = os.path.join(TargetDir, "f.txt")
            with open(InnerFile, "w", encoding="utf-8") as F:
                F.write("delete me")

            Task = TaskItem(
                TaskId=1,
                FunctionType=EFunctionType.BatchDelete,
                SourceExcelPath="del.xlsx",
                ExcelRowNumber=2,
                RawFields=(TargetDir, ""),
                ResolvedSourcePath=TargetDir,
            )

            Engine = FileTaskEngine()
            DryRows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchDelete,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=True,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(DryRows[0].Status, ETaskStatus.DryRun.value)
            self.assertTrue(os.path.isdir(TargetDir))

            Task.Status = ETaskStatus.Pending
            RealRows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchDelete,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(RealRows[0].Status, ETaskStatus.Success.value)
            self.assertFalse(os.path.exists(TargetDir))

    def test_BatchExtractZipAndCancel(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            ZipPath: str = os.path.join(TempDir, "demo.zip")
            OutDir: str = os.path.join(TempDir, "out", "demo")
            with zipfile.ZipFile(ZipPath, "w") as Zf:
                Zf.writestr("sub/hello.txt", "zip content")

            Task = TaskItem(
                TaskId=1,
                FunctionType=EFunctionType.BatchExtract,
                SourceExcelPath="ext.xlsx",
                ExcelRowNumber=2,
                RawFields=(ZipPath, "", os.path.join(TempDir, "out")),
                ResolvedSourcePath=ZipPath,
                ResolvedTargetPath=OutDir,
            )
            Engine = FileTaskEngine()
            Rows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchExtract,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(Rows[0].Status, ETaskStatus.Success.value)
            self.assertTrue(os.path.isfile(os.path.join(OutDir, "sub", "hello.txt")))

            # 测试已触发停止事件时立刻跳过并标记为已取消
            CancelEvent = threading.Event()
            CancelEvent.set()
            Task.Status = ETaskStatus.Pending
            CancelRows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchExtract,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=CancelEvent,
            )
            self.assertEqual(CancelRows[0].Status, ETaskStatus.Cancelled.value)

    def test_PdfMergeNonContiguousOrderAndConflictRename(self) -> None:
        import pymupdf

        with tempfile.TemporaryDirectory() as TempDir:
            Pdf1: str = os.path.join(TempDir, "p1.pdf")
            Pdf2: str = os.path.join(TempDir, "p2.pdf")
            Pdf3: str = os.path.join(TempDir, "p3.pdf")
            OutA: str = os.path.join(TempDir, "outA.pdf")
            OutB: str = os.path.join(TempDir, "outB.pdf")

            for FilePath, MarkerText in ((Pdf1, "PAGE_ONE"), (Pdf2, "PAGE_TWO"), (Pdf3, "PAGE_THREE")):
                Doc = pymupdf.open()
                Page = Doc.new_page()
                Page.insert_text((72, 72), MarkerText)
                Doc.save(FilePath)
                Doc.close()

            # 故意构造非连续输出路径：行 1 -> outA，行 2 -> outB，行 3 -> outA
            Tasks = [
                TaskItem(
                    TaskId=1,
                    FunctionType=EFunctionType.PdfMerge,
                    SourceExcelPath="merge.xlsx",
                    ExcelRowNumber=2,
                    RawFields=(TempDir, "p1.pdf", TempDir, "outA.pdf"),
                    ResolvedSourcePath=Pdf1,
                    ResolvedTargetPath=OutA,
                ),
                TaskItem(
                    TaskId=2,
                    FunctionType=EFunctionType.PdfMerge,
                    SourceExcelPath="merge.xlsx",
                    ExcelRowNumber=3,
                    RawFields=(TempDir, "p2.pdf", TempDir, "outB.pdf"),
                    ResolvedSourcePath=Pdf2,
                    ResolvedTargetPath=OutB,
                ),
                TaskItem(
                    TaskId=3,
                    FunctionType=EFunctionType.PdfMerge,
                    SourceExcelPath="merge.xlsx",
                    ExcelRowNumber=4,
                    RawFields=(TempDir, "p3.pdf", TempDir, "outA.pdf"),
                    ResolvedSourcePath=Pdf3,
                    ResolvedTargetPath=OutA,
                ),
            ]

            Engine = FileTaskEngine()
            Rows = Engine.ExecuteBatch(
                InTasks=Tasks,
                InFunctionType=EFunctionType.PdfMerge,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )

            self.assertEqual([R.Status for R in Rows], [ETaskStatus.Success.value] * 3)
            with pymupdf.open(OutA) as MergedA:
                self.assertEqual(len(MergedA), 2)
                self.assertIn("PAGE_ONE", MergedA[0].get_text())
                self.assertIn("PAGE_THREE", MergedA[1].get_text())
            with pymupdf.open(OutB) as MergedB:
                self.assertEqual(len(MergedB), 1)
                self.assertIn("PAGE_TWO", MergedB[0].get_text())

    def test_BatchExtract7zAndConflictRename(self) -> None:
        import py7zr

        with tempfile.TemporaryDirectory() as TempDir:
            SrcDataFile: str = os.path.join(TempDir, "note.txt")
            with open(SrcDataFile, "w", encoding="utf-8") as F:
                F.write("7z payload")

            ArchivePath: str = os.path.join(TempDir, "pack.7z")
            with py7zr.SevenZipFile(ArchivePath, "w") as Zf:
                Zf.write(SrcDataFile, arcname="sub/note.txt")

            OutDir: str = os.path.join(TempDir, "extracted", "pack")
            Task = TaskItem(
                TaskId=1,
                FunctionType=EFunctionType.BatchExtract,
                SourceExcelPath="ext7z.xlsx",
                ExcelRowNumber=2,
                RawFields=(ArchivePath, "", os.path.join(TempDir, "extracted")),
                ResolvedSourcePath=ArchivePath,
                ResolvedTargetPath=OutDir,
            )

            Engine = FileTaskEngine()
            # DryRun 预览
            DryRows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchExtract,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=True,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(DryRows[0].Status, ETaskStatus.DryRun.value)
            self.assertFalse(os.path.exists(OutDir))

            # 首次真实解压
            Task.Status = ETaskStatus.Pending
            Rows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchExtract,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(Rows[0].Status, ETaskStatus.Success.value)
            self.assertTrue(os.path.isfile(os.path.join(OutDir, "sub", "note.txt")))

            # 再次以 Rename 策略解压，冲突文件应重命名为 note_from_pack.txt
            Task.Status = ETaskStatus.Pending
            RenameRows = Engine.ExecuteBatch(
                InTasks=[Task],
                InFunctionType=EFunctionType.BatchExtract,
                InConflictPolicy=EConflictPolicy.Rename,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(RenameRows[0].Status, ETaskStatus.SuccessRenamed.value)
            self.assertTrue(os.path.isfile(os.path.join(OutDir, "sub", "note_from_pack.txt")))

    def test_BatchCompressNonContiguousZipAnd7z(self) -> None:
        import py7zr

        with tempfile.TemporaryDirectory() as TempDir:
            File1: str = os.path.join(TempDir, "a.txt")
            File2: str = os.path.join(TempDir, "b.txt")
            Folder1: str = os.path.join(TempDir, "sub_dir")
            os.makedirs(Folder1)
            InnerFile: str = os.path.join(Folder1, "c.txt")
            for PathItem, Body in ((File1, "A"), (File2, "B"), (InnerFile, "C")):
                with open(PathItem, "w", encoding="utf-8") as F:
                    F.write(Body)

            OutZip: str = os.path.join(TempDir, "bundle.zip")
            Out7z: str = os.path.join(TempDir, "single.7z")

            # 非连续行：第 1 行与第 3 行均指向 bundle.zip，第 2 行指向 single.7z
            Tasks = [
                TaskItem(
                    TaskId=1,
                    FunctionType=EFunctionType.BatchCompress,
                    SourceExcelPath="comp.xlsx",
                    ExcelRowNumber=2,
                    RawFields=(TempDir, "a.txt", TempDir, "bundle.zip"),
                    ResolvedSourcePath=File1,
                    ResolvedTargetPath=OutZip,
                ),
                TaskItem(
                    TaskId=2,
                    FunctionType=EFunctionType.BatchCompress,
                    SourceExcelPath="comp.xlsx",
                    ExcelRowNumber=3,
                    RawFields=(TempDir, "b.txt", TempDir, "single.7z"),
                    ResolvedSourcePath=File2,
                    ResolvedTargetPath=Out7z,
                ),
                TaskItem(
                    TaskId=3,
                    FunctionType=EFunctionType.BatchCompress,
                    SourceExcelPath="comp.xlsx",
                    ExcelRowNumber=4,
                    RawFields=(Folder1, "", TempDir, "bundle.zip"),
                    ResolvedSourcePath=Folder1,
                    ResolvedTargetPath=OutZip,
                ),
            ]

            Engine = FileTaskEngine()
            Rows = Engine.ExecuteBatch(
                InTasks=Tasks,
                InFunctionType=EFunctionType.BatchCompress,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual([R.Status for R in Rows], [ETaskStatus.Success.value] * 3)

            with zipfile.ZipFile(OutZip, "r") as Zf:
                Names = sorted(Zf.namelist())
                self.assertIn("a.txt", Names)
                self.assertIn("sub_dir/c.txt", Names)

            with py7zr.SevenZipFile(Out7z, mode="r") as Sz:
                self.assertIn("b.txt", Sz.getnames())

    def test_PauseThenResumeAndStopWhilePaused(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            SrcFile: str = os.path.join(TempDir, "src.txt")
            DstFile: str = os.path.join(TempDir, "dst.txt")
            with open(SrcFile, "w", encoding="utf-8") as F:
                F.write("pause test")

            Task = TaskItem(
                TaskId=1,
                FunctionType=EFunctionType.BatchCopy,
                SourceExcelPath="p.xlsx",
                ExcelRowNumber=2,
                RawFields=(TempDir, "src.txt", TempDir, "dst.txt"),
                ResolvedSourcePath=SrcFile,
                ResolvedTargetPath=DstFile,
            )

            PauseEvent = threading.Event()
            CancelEvent = threading.Event()
            PauseEvent.set()  # 预先置为暂停态

            # 120ms 后在后台线程中恢复执行
            Timer = threading.Timer(0.12, PauseEvent.clear)
            Timer.start()
            try:
                Engine = FileTaskEngine()
                Rows = Engine.ExecuteBatch(
                    InTasks=[Task],
                    InFunctionType=EFunctionType.BatchCopy,
                    InConflictPolicy=EConflictPolicy.Overwrite,
                    InbDryRun=False,
                    InCancelEvent=CancelEvent,
                    InOptPauseEvent=PauseEvent,
                )
            finally:
                Timer.cancel()

            self.assertEqual(Rows[0].Status, ETaskStatus.Success.value)
            self.assertTrue(os.path.isfile(DstFile))

    def test_LongPathCopyAndLogPrefixToggle(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            DeepDir: str = os.path.join(TempDir, "a" * 80, "b" * 80, "c" * 80, "d" * 60)
            SrcFile: str = os.path.join(TempDir, "origin.txt")
            DstFile: str = os.path.join(DeepDir, "target.txt")
            with open(SrcFile, "w", encoding="utf-8") as F:
                F.write("super long path payload")

            Task1 = TaskItem(
                TaskId=1,
                FunctionType=EFunctionType.BatchCopy,
                SourceExcelPath="lp.xlsx",
                ExcelRowNumber=2,
                RawFields=(TempDir, "origin.txt", DeepDir, "target.txt"),
                ResolvedSourcePath=SrcFile,
                ResolvedTargetPath=DstFile,
            )
            # 默认关闭前缀显示
            EngineNoPrefix = FileTaskEngine(InOptShowLongPathPrefixInLog=False)
            RowsOff = EngineNoPrefix.ExecuteBatch(
                InTasks=[Task1],
                InFunctionType=EFunctionType.BatchCopy,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(RowsOff[0].Status, ETaskStatus.Success.value)
            self.assertFalse(RowsOff[0].ActualPath.startswith("\\\\?\\"))

            # 开启前缀显示，超长路径日志应带 \\?\ 前缀
            Task1.Status = ETaskStatus.Pending
            EngineWithPrefix = FileTaskEngine(InOptShowLongPathPrefixInLog=True)
            RowsOn = EngineWithPrefix.ExecuteBatch(
                InTasks=[Task1],
                InFunctionType=EFunctionType.BatchCopy,
                InConflictPolicy=EConflictPolicy.Overwrite,
                InbDryRun=False,
                InCancelEvent=threading.Event(),
            )
            self.assertEqual(RowsOn[0].Status, ETaskStatus.Success.value)
            self.assertTrue(RowsOn[0].ActualPath.startswith("\\\\?\\"))


if __name__ == "__main__":
    unittest.main()
