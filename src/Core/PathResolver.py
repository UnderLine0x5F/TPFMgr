# -*- coding: utf-8 -*-
"""纯逻辑路径解析与重命名冲突算法模块（无任何文件系统 I/O 依赖）。"""

import os
import sys
from typing import Callable, Tuple

from src.Core.Constants import kSupportedArchiveSuffixes, kWinLongPathThreshold
from src.Core.Exceptions import PathValidationError


def ToWinLongPath(InPath: str) -> str:
    """
    Description:
        在 Windows 下为绝对路径添加 \\\\?\\（或 UNC 路径的 \\\\?\\UNC\\）前缀，绕过传统 260 字符
        MAX_PATH 限制。添加前会强制规范化并转为绝对路径，避免含相对段导致 Win32 API 拒识。
    Arguments:
        InPath - Supplies: str，待转换的物理路径。
    Return:
        str，Windows 下带 \\\\?\\ 前缀的绝对路径；空路径或非 Windows 系统原样返回。
    Environment: None
    """
    if not InPath or not sys.platform.startswith("win"):
        return InPath
    if InPath.startswith("\\\\?\\"):
        return InPath
    AbsPath: str = os.path.normpath(os.path.abspath(InPath))
    if AbsPath.startswith("\\\\"):
        return "\\\\?\\UNC\\" + AbsPath[2:]
    return "\\\\?\\" + AbsPath


def StripWinLongPathPrefix(InPath: str) -> str:
    """移除 Windows 长路径前缀（\\\\?\\ 或 \\\\?\\UNC\\），还原为便于展示和复制到资源管理器的常规路径。"""
    if not InPath:
        return InPath
    if InPath.startswith("\\\\?\\UNC\\"):
        return "\\\\" + InPath[8:]
    if InPath.startswith("\\\\?\\"):
        return InPath[4:]
    return InPath


def FormatPathForLog(InPath: str, InbShowLongPathPrefix: bool) -> str:
    """按用户设置格式化日志中的路径：仅当开启开关且为 Windows 超长路径(>=260字符)时显示 \\\\?\\ 前缀。"""
    CleanPath: str = StripWinLongPathPrefix(InPath)
    if not CleanPath:
        return ""
    if InbShowLongPathPrefix and sys.platform.startswith("win") and len(CleanPath) >= kWinLongPathThreshold:
        return ToWinLongPath(CleanPath)
    return CleanPath


def NormalizeCellText(InRawValue: object) -> str:
    """将 Excel 单元格原始值安全规范为去首尾空白的字符串。"""
    if InRawValue is None:
        return ""
    return str(InRawValue).strip()


def HasTrailingSeparator(InPathText: str) -> bool:
    """判断路径字符串是否以正斜杠或反斜杠结尾。"""
    return InPathText.endswith("\\") or InPathText.endswith("/")


def IsDriveOrSystemRoot(InPathText: str) -> bool:
    """判断规范化路径是否为系统根目录或磁盘根目录（如 C:\\、D:\\、/）。"""
    CleanPath: str = os.path.normpath(InPathText)
    Drive, Tail = os.path.splitdrive(CleanPath)
    if Tail in ("", "\\", "/"):
        return True
    if not Drive and CleanPath in ("\\", "/"):
        return True
    return False


def StripArchiveSuffix(InFileName: str) -> str:
    """去除压缩包扩展名（优先识别 .tar.gz 等双后缀）。"""
    LowerName: str = InFileName.lower()
    for Suffix in kSupportedArchiveSuffixes:
        if LowerName.endswith(Suffix):
            Stem: str = InFileName[: len(InFileName) - len(Suffix)]
            return Stem if Stem else InFileName
    Stem, _ = os.path.splitext(InFileName)
    return Stem if Stem else InFileName


def _ValidateRelativeNameSegment(InFileName: str, InFieldLabel: str) -> None:
    """校验文件名列不包含绝对路径或跨目录穿越片段。"""
    if os.path.isabs(InFileName):
        raise PathValidationError(f"{InFieldLabel}不能为绝对路径：{InFileName}")
    NormalizedParts = InFileName.replace("/", "\\").split("\\")
    if ".." in NormalizedParts:
        raise PathValidationError(f"{InFieldLabel}不允许包含上级目录跳转(..) ：{InFileName}")


class PathResolver:
    """集中处理批量复制、批量删除、批量解压的路径解析与冲突重命名逻辑。"""

    @staticmethod
    def ResolveSourcePath(
        InRawPath: str,
        InRawFileName: str,
        InOptPathLabel: str = "原路径",
        InOptFileLabel: str = "原文件",
    ) -> str:
        """
        Description:
            解析“路径列 + 文件名列”组合为规范化的完整路径。文件名列为空且路径以分隔符结尾
            （如 C:\\d\\）或直接指向磁盘根目录时抛出 PathValidationError；无后缀路径允许指向文件夹或无后缀文件。
        Arguments:
            InRawPath - Supplies: str，Excel 中的路径列原始文本。
            InRawFileName - Supplies: str，Excel 中的文件名列原始文本（可为空）。
            InOptPathLabel - Optionally supplies: str，用于错误提示的路径列中文名称。
            InOptFileLabel - Optionally supplies: str，用于错误提示的文件列中文名称。
        Return:
            str，规范化后的源路径字符串。
        Environment: None
        """
        # 清洗输入并校验路径非空
        CleanPath: str = NormalizeCellText(InRawPath)
        CleanFile: str = NormalizeCellText(InRawFileName)

        if not CleanPath:
            raise PathValidationError(f"{InOptPathLabel}不能为空")

        # 文件名列为空时校验禁止尾分隔符与根目录
        if not CleanFile:
            if HasTrailingSeparator(CleanPath):
                raise PathValidationError(
                    f"{InOptFileLabel}为空时，{InOptPathLabel}不能以路径分隔符结尾：{CleanPath}"
                )
            ResolvedPath: str = os.path.normpath(CleanPath)
            if IsDriveOrSystemRoot(ResolvedPath):
                raise PathValidationError(f"{InOptPathLabel}不能直接指向磁盘根目录：{CleanPath}")
            return ResolvedPath

        # 文件名列非空时拦截跨目录穿越并拼接规范路径
        _ValidateRelativeNameSegment(CleanFile, InOptFileLabel)
        if HasTrailingSeparator(CleanFile):
            raise PathValidationError(f"{InOptFileLabel}不能以路径分隔符结尾：{CleanFile}")

        ResolvedPath = os.path.normpath(os.path.join(CleanPath, CleanFile))
        if IsDriveOrSystemRoot(ResolvedPath):
            raise PathValidationError(f"解析后的路径非法（指向根目录）：{ResolvedPath}")
        return ResolvedPath

    @staticmethod
    def ResolveCopyTargetPath(
        InResolvedSourcePath: str,
        InRawSavePath: str,
        InRawSaveFileName: str,
    ) -> str:
        """
        Description:
            解析批量复制的目标完整路径。保存文件非空时拼接改名；保存文件为空且保存路径以分隔符结尾
            （如 C:\\b\\）时沿用原名称复制到该目录内；不以分隔符结尾（如 C:\\c\\c）时直接作为新路径与新名称。
            输入非法时抛出 PathValidationError。
        Arguments:
            InResolvedSourcePath - Supplies: str，已解析完成的源完整路径，用于提取默认文件名。
            InRawSavePath - Supplies: str，Excel 中的保存路径原始文本。
            InRawSaveFileName - Supplies: str，Excel 中的保存文件名原始文本（可为空）。
        Return:
            str，规范化后的目标保存完整路径。
        Environment: None
        """
        # 校验保存路径与源基础名称
        CleanSavePath: str = NormalizeCellText(InRawSavePath)
        CleanSaveFile: str = NormalizeCellText(InRawSaveFileName)

        if not CleanSavePath:
            raise PathValidationError("保存路径不能为空")

        SourceBaseName: str = os.path.basename(os.path.normpath(InResolvedSourcePath))
        if not SourceBaseName:
            raise PathValidationError(f"无法从源路径提取有效名称：{InResolvedSourcePath}")

        # 按“显式新文件名 / 目录尾斜杠保原名 / 直接目标路径”三分支解析
        if CleanSaveFile:
            _ValidateRelativeNameSegment(CleanSaveFile, "保存文件")
            if HasTrailingSeparator(CleanSaveFile):
                raise PathValidationError(f"保存文件不能以路径分隔符结尾：{CleanSaveFile}")
            return os.path.normpath(os.path.join(CleanSavePath, CleanSaveFile))

        if HasTrailingSeparator(CleanSavePath):
            return os.path.normpath(os.path.join(CleanSavePath, SourceBaseName))

        ResolvedTarget: str = os.path.normpath(CleanSavePath)
        if IsDriveOrSystemRoot(ResolvedTarget):
            raise PathValidationError(f"保存路径不能为不带文件名的根目录：{CleanSavePath}")
        return ResolvedTarget

    @staticmethod
    def ResolveDeleteTargetPath(InRawDeletePath: str, InRawDeleteFileName: str) -> str:
        """
        Description:
            解析批量删除目标路径，额外拦截磁盘根目录防止灾难性误删；非法时抛出 PathValidationError。
        Arguments:
            InRawDeletePath - Supplies: str，Excel 中的删除路径原始文本。
            InRawDeleteFileName - Supplies: str，Excel 中的删除文件名原始文本（可为空）。
        Return:
            str，规范化后的安全删除目标路径。
        Environment: None
        """
        ResolvedPath: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawDeletePath,
            InRawFileName=InRawDeleteFileName,
            InOptPathLabel="删除路径",
            InOptFileLabel="删除文件",
        )
        if IsDriveOrSystemRoot(ResolvedPath):
            raise PathValidationError(f"安全拦截：禁止删除磁盘根目录：{ResolvedPath}")
        return ResolvedPath

    @staticmethod
    def ResolveExtractPaths(
        InRawArchivePath: str,
        InRawArchiveFileName: str,
        InRawExtractTo: str,
        InbUseArchiveNameFolder: bool,
    ) -> Tuple[str, str]:
        """
        Description:
            解析批量解压的压缩包路径与目标解压根目录；开启以压缩包命名时自动去除双后缀并追加子目录。
            路径非法时抛出 PathValidationError。
        Arguments:
            InRawArchivePath - Supplies: str，压缩包路径原始文本。
            InRawArchiveFileName - Supplies: str，压缩包文件名原始文本（可为空）。
            InRawExtractTo - Supplies: str，解压至目标目录原始文本。
            InbUseArchiveNameFolder - Supplies: bool，是否以压缩包去后缀名建立子目录。
        Return:
            Tuple[str, str]，(规范化压缩包路径, 最终解压根目录)。
        Environment: None
        """
        ResolvedArchivePath: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawArchivePath,
            InRawFileName=InRawArchiveFileName,
            InOptPathLabel="压缩包路径",
            InOptFileLabel="压缩包",
        )
        CleanExtractTo: str = NormalizeCellText(InRawExtractTo)
        if not CleanExtractTo:
            raise PathValidationError("解压至路径不能为空")

        BaseTargetDir: str = os.path.normpath(CleanExtractTo)
        if InbUseArchiveNameFolder:
            ArchiveFileName: str = os.path.basename(ResolvedArchivePath)
            ArchiveFolderName: str = StripArchiveSuffix(ArchiveFileName)
            FinalTargetDir: str = os.path.normpath(os.path.join(BaseTargetDir, ArchiveFolderName))
        else:
            FinalTargetDir = BaseTargetDir

        return ResolvedArchivePath, FinalTargetDir

    @staticmethod
    def ResolveCompressPaths(
        InRawSourcePath: str,
        InRawSourceFileName: str,
        InRawArchivePath: str,
        InRawArchiveFileName: str,
    ) -> Tuple[str, str]:
        """
        Description:
            解析批量压缩的源路径（文件或文件夹）与输出压缩包完整路径；非法时抛出 PathValidationError。
        Arguments:
            InRawSourcePath - Supplies: str，原路径原始文本。
            InRawSourceFileName - Supplies: str，原文件原始文本（可为空）。
            InRawArchivePath - Supplies: str，输出压缩包路径原始文本。
            InRawArchiveFileName - Supplies: str，输出压缩包文件名原始文本（可为空）。
        Return:
            Tuple[str, str]，(规范化源路径, 规范化输出压缩包路径)。
        Environment: None
        """
        ResolvedSource: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawSourcePath,
            InRawFileName=InRawSourceFileName,
            InOptPathLabel="原路径",
            InOptFileLabel="原文件",
        )
        ResolvedArchive: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawArchivePath,
            InRawFileName=InRawArchiveFileName,
            InOptPathLabel="压缩包路径",
            InOptFileLabel="压缩包",
        )
        return ResolvedSource, ResolvedArchive

    @staticmethod
    def ResolvePdfMergePaths(
        InRawPdfPath: str,
        InRawPdfFileName: str,
        InRawOutputPdfPath: str,
        InRawOutputPdfFileName: str,
    ) -> Tuple[str, str]:
        """
        Description:
            解析 PDF 合并的输入 PDF 路径与输出 PDF 完整路径；路径为空或无文件名时以分隔符结尾则抛出 PathValidationError。
        Arguments:
            InRawPdfPath - Supplies: str，源 PDF 路径原始文本。
            InRawPdfFileName - Supplies: str，源 PDF 文件名原始文本（可为空）。
            InRawOutputPdfPath - Supplies: str，输出 PDF 路径原始文本。
            InRawOutputPdfFileName - Supplies: str，输出 PDF 文件名原始文本（可为空）。
        Return:
            Tuple[str, str]，(规范化源 PDF 路径, 规范化输出 PDF 路径)。
        Environment: None
        """
        ResolvedSourcePdf: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawPdfPath,
            InRawFileName=InRawPdfFileName,
            InOptPathLabel="PDF路径",
            InOptFileLabel="PDF文件",
        )
        ResolvedOutputPdf: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawOutputPdfPath,
            InRawFileName=InRawOutputPdfFileName,
            InOptPathLabel="输出PDF路径",
            InOptFileLabel="输出PDF文件",
        )
        return ResolvedSourcePdf, ResolvedOutputPdf

    @staticmethod
    def ResolveTableMergePaths(
        InRawSourcePath: str,
        InRawSourceFileName: str,
        InRawSavePath: str,
        InRawSaveFileName: str,
    ) -> Tuple[str, str]:
        """
        Description:
            解析表格合并的源表格文件路径与目标输出文件路径。源与目标均须指向具体文件
            （文件列为空且路径以分隔符结尾时抛出 PathValidationError）。
        Arguments:
            InRawSourcePath - Supplies: str，原路径原始文本。
            InRawSourceFileName - Supplies: str，原文件原始文本（可为空）。
            InRawSavePath - Supplies: str，保存路径原始文本。
            InRawSaveFileName - Supplies: str，保存文件原始文本（可为空）。
        Return:
            Tuple[str, str]，(规范化源表格文件路径, 规范化目标合并文件路径)。
        Environment: None
        """
        ResolvedSource: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawSourcePath,
            InRawFileName=InRawSourceFileName,
            InOptPathLabel="原路径",
            InOptFileLabel="原文件",
        )
        ResolvedTarget: str = PathResolver.ResolveSourcePath(
            InRawPath=InRawSavePath,
            InRawFileName=InRawSaveFileName,
            InOptPathLabel="保存路径",
            InOptFileLabel="保存文件",
        )
        return ResolvedSource, ResolvedTarget

    @staticmethod
    def BuildConflictRenamedPath(
        InTargetPath: str,
        InSourceName: str,
        InbIsDirectory: bool,
        InExistsChecker: Callable[[str], bool],
    ) -> str:
        """
        Description:
            当目标路径已存在时，按约定规则生成不冲突的新路径。首次冲突生成
            {目标主名}_from_{来源主名}{后缀}（如 b_from_a.txt），继续冲突则从 1 开始追加 _index_{i}；
            文件夹不切分扩展名。通过注入 InExistsChecker 解耦磁盘 I/O 以支持纯内存单元测试。
        Arguments:
            InTargetPath - Supplies: str，发生冲突的原始目标路径。
            InSourceName - Supplies: str，来源文件或文件夹名称（用于拼接 _from_ 标记）。
            InbIsDirectory - Supplies: bool，指示目标是否为文件夹。
            InExistsChecker - Supplies: Callable[[str], bool]，判断候选路径是否已存在的回调。
        Return:
            str，保证不冲突的规范化目标路径。
        Environment: None
        """
        # 拆分目录、目标主名/扩展名与来源主名
        NormalizedTarget: str = os.path.normpath(InTargetPath)
        ParentDir: str = os.path.dirname(NormalizedTarget)
        TargetBaseName: str = os.path.basename(NormalizedTarget)
        CleanSourceName: str = os.path.basename(os.path.normpath(InSourceName))

        if InbIsDirectory:
            TargetStem: str = TargetBaseName
            TargetExt: str = ""
            SourceStem: str = CleanSourceName
        else:
            TargetStem, TargetExt = os.path.splitext(TargetBaseName)
            SourceStem, _ = os.path.splitext(CleanSourceName)
            if not SourceStem:
                SourceStem = CleanSourceName

        # 优先尝试 _from_{SourceStem}，若仍冲突则递增尝试 _index_{i}
        FirstCandidateName: str = f"{TargetStem}_from_{SourceStem}{TargetExt}"
        FirstCandidatePath: str = os.path.normpath(os.path.join(ParentDir, FirstCandidateName))
        if not InExistsChecker(FirstCandidatePath):
            return FirstCandidatePath

        Index: int = 1
        while True:
            NextCandidateName: str = f"{TargetStem}_from_{SourceStem}_index_{Index}{TargetExt}"
            NextCandidatePath: str = os.path.normpath(os.path.join(ParentDir, NextCandidateName))
            if not InExistsChecker(NextCandidatePath):
                return NextCandidatePath
            Index += 1
