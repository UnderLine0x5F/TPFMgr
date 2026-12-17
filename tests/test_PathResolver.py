# -*- coding: utf-8 -*-
"""PathResolver 路径解析与冲突重命名全量单元测试。"""

import unittest

from src.Core.Exceptions import PathValidationError
from src.Core.PathResolver import PathResolver


class TestPathResolver(unittest.TestCase):
    """验证需求中约定的全部路径组合与重命名规则。"""

    def test_CopySourceFileVariants(self) -> None:
        Expected: str = r"C:\a\a.txt"
        self.assertEqual(PathResolver.ResolveSourcePath(r"C:\a", "a.txt"), Expected)
        self.assertEqual(PathResolver.ResolveSourcePath(r"C:\a\\", "a.txt"), Expected)
        self.assertEqual(PathResolver.ResolveSourcePath(r"C:\a\a.txt", ""), Expected)

    def test_CopySourceFolderOrNoExtVariants(self) -> None:
        Expected: str = r"C:\d"
        self.assertEqual(PathResolver.ResolveSourcePath(r"C:\d", ""), Expected)
        self.assertEqual(PathResolver.ResolveSourcePath("C:\\", "d"), Expected)

    def test_TrailingSeparatorWithoutFileNameRaises(self) -> None:
        with self.assertRaises(PathValidationError):
            PathResolver.ResolveSourcePath("C:\\d\\", "")
        with self.assertRaises(PathValidationError):
            PathResolver.ResolveSourcePath("C:\\", "")

    def test_CopyTargetPreserveName(self) -> None:
        Result: str = PathResolver.ResolveCopyTargetPath(r"C:\a\a.txt", "C:\\b\\", "")
        self.assertEqual(Result, r"C:\b\a.txt")

    def test_CopyTargetRenameVariants(self) -> None:
        Expected: str = r"C:\c\c"
        self.assertEqual(PathResolver.ResolveCopyTargetPath(r"C:\a\a.txt", r"C:\c\c", ""), Expected)
        self.assertEqual(PathResolver.ResolveCopyTargetPath(r"C:\a\a.txt", "C:\\c\\", "c"), Expected)
        self.assertEqual(PathResolver.ResolveCopyTargetPath(r"C:\a\a.txt", r"C:\c", "c"), Expected)

    def test_DeleteTargetVariantsAndRootGuard(self) -> None:
        self.assertEqual(PathResolver.ResolveDeleteTargetPath(r"C:\a", ""), r"C:\a")
        self.assertEqual(PathResolver.ResolveDeleteTargetPath("C:\\", "a"), r"C:\a")
        self.assertEqual(PathResolver.ResolveDeleteTargetPath(r"C:\b\b.txt", ""), r"C:\b\b.txt")
        self.assertEqual(PathResolver.ResolveDeleteTargetPath(r"C:\b", "b.txt"), r"C:\b\b.txt")
        self.assertEqual(PathResolver.ResolveDeleteTargetPath("C:\\b\\", "b.txt"), r"C:\b\b.txt")
        with self.assertRaises(PathValidationError):
            PathResolver.ResolveDeleteTargetPath("C:\\", "")

    def test_ExtractPathsWithAndWithoutArchiveFolder(self) -> None:
        Arch, DstWith = PathResolver.ResolveExtractPaths(r"C:\a.zip", "", "D:\\", True)
        self.assertEqual(Arch, r"C:\a.zip")
        self.assertEqual(DstWith, r"D:\a")

        _, DstWithout = PathResolver.ResolveExtractPaths(r"C:\a.zip", "", "D:\\", False)
        self.assertEqual(DstWithout, "D:\\")

        _, DstTarGz = PathResolver.ResolveExtractPaths(r"C:\pkg.tar.gz", "", r"D:\out", True)
        self.assertEqual(DstTarGz, r"D:\out\pkg")

    def test_ConflictRenameFileAndFolder(self) -> None:
        ExistingSet = {r"C:\b.txt"}
        FirstRename: str = PathResolver.BuildConflictRenamedPath(
            InTargetPath=r"C:\b.txt",
            InSourceName="a.txt",
            InbIsDirectory=False,
            InExistsChecker=lambda InP: InP in ExistingSet,
        )
        self.assertEqual(FirstRename, r"C:\b_from_a.txt")

        ExistingSet.add(r"C:\b_from_a.txt")
        SecondRename: str = PathResolver.BuildConflictRenamedPath(
            InTargetPath=r"C:\b.txt",
            InSourceName="a.txt",
            InbIsDirectory=False,
            InExistsChecker=lambda InP: InP in ExistingSet,
        )
        self.assertEqual(SecondRename, r"C:\b_from_a_index_1.txt")

        ExistingSet.add(r"C:\b_from_a_index_1.txt")
        ThirdRename: str = PathResolver.BuildConflictRenamedPath(
            InTargetPath=r"C:\b.txt",
            InSourceName="a.txt",
            InbIsDirectory=False,
            InExistsChecker=lambda InP: InP in ExistingSet,
        )
        self.assertEqual(ThirdRename, r"C:\b_from_a_index_2.txt")

        DirExisting = {r"C:\dstDir", r"C:\dstDir_from_srcDir"}
        DirRename: str = PathResolver.BuildConflictRenamedPath(
            InTargetPath=r"C:\dstDir",
            InSourceName="srcDir",
            InbIsDirectory=True,
            InExistsChecker=lambda InP: InP in DirExisting,
        )
        self.assertEqual(DirRename, r"C:\dstDir_from_srcDir_index_1")

    def test_PdfMergePathVariantsAndTrailingError(self) -> None:
        Src1, Out1 = PathResolver.ResolvePdfMergePaths(r"C:\a", "a.pdf", r"D:\out", "merged.pdf")
        Src2, Out2 = PathResolver.ResolvePdfMergePaths("C:\\a\\", "a.pdf", "D:\\out\\", "merged.pdf")
        Src3, Out3 = PathResolver.ResolvePdfMergePaths(r"C:\a\a.pdf", "", r"D:\out\merged.pdf", "")
        self.assertEqual(Src1, r"C:\a\a.pdf")
        self.assertEqual(Src2, r"C:\a\a.pdf")
        self.assertEqual(Src3, r"C:\a\a.pdf")
        self.assertEqual(Out1, r"D:\out\merged.pdf")
        self.assertEqual(Out2, r"D:\out\merged.pdf")
        self.assertEqual(Out3, r"D:\out\merged.pdf")

        with self.assertRaises(PathValidationError):
            PathResolver.ResolvePdfMergePaths("C:\\a\\", "", r"D:\out\merged.pdf", "")
        with self.assertRaises(PathValidationError):
            PathResolver.ResolvePdfMergePaths(r"C:\a\a.pdf", "", "D:\\out\\", "")

    def test_BatchCompressPathVariantsAndTrailingError(self) -> None:
        Src1, Arc1 = PathResolver.ResolveCompressPaths(r"C:\a", "a.txt", r"D:\pkg", "out.zip")
        Src2, Arc2 = PathResolver.ResolveCompressPaths("C:\\a\\", "a.txt", "D:\\pkg\\", "out.zip")
        Src3, Arc3 = PathResolver.ResolveCompressPaths(r"C:\a\a.txt", "", r"D:\pkg\out.zip", "")
        self.assertEqual((Src1, Arc1), (r"C:\a\a.txt", r"D:\pkg\out.zip"))
        self.assertEqual((Src2, Arc2), (r"C:\a\a.txt", r"D:\pkg\out.zip"))
        self.assertEqual((Src3, Arc3), (r"C:\a\a.txt", r"D:\pkg\out.zip"))
        with self.assertRaises(PathValidationError):
            PathResolver.ResolveCompressPaths("C:\\a\\", "", r"D:\pkg\out.zip", "")
        with self.assertRaises(PathValidationError):
            PathResolver.ResolveCompressPaths(r"C:\a\a.txt", "", "D:\\pkg\\", "")


if __name__ == "__main__":
    unittest.main()
