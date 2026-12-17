# -*- coding: utf-8 -*-
"""应用设置持久化服务（setting.json 原子读写、边界校验与默认值恢复）。"""

from dataclasses import asdict, dataclass, field
import json
import os
from typing import Any, Dict, List, Tuple
import uuid

from src.Core.Constants import (
    EConflictPolicy,
    kDefaultCopyChunkSizeKB,
    kDefaultLogFileMaxMB,
    kFileRetryDelaySec,
    kFileRetryMaxCount,
    kLogFileBackupCount,
    kLogsDirName,
    kMergeReviewDirName,
    kSettingsFileName,
    kTemplateDirName,
    kUiMaxLogLines,
)
from src.Core.PathEnvironment import PathEnvironment
from src.Core.TableMergeModels import TableMergeConfig


# 各项用户参数的合法边界（防止手工改坏 setting.json 导致除零或内存暴涨）
kMinCopyChunkSizeKB: int = 64
kMaxCopyChunkSizeKB: int = 65536
kMinFileRetryMaxCount: int = 0
kMaxFileRetryMaxCount: int = 20
kMinFileRetryDelaySec: float = 0.05
kMaxFileRetryDelaySec: float = 30.0
kMinLogFileMaxMB: int = 1
kMaxLogFileMaxMB: int = 200
kMinLogFileBackupCount: int = 1
kMaxLogFileBackupCount: int = 50
kMinUiMaxLogLines: int = 100
kMaxUiMaxLogLines: int = 50000
kDefaultBatchTableColumnWidths: Tuple[int, ...] = (52, 165, 320, 320, 86, 260)
kMinTableColumnWidthPx: int = 36
kMaxTableColumnWidthPx: int = 2400
kDefaultAutoSaveReviewMin: int = 3
kMinAutoSaveReviewMin: int = 1
kMaxAutoSaveReviewMin: int = 60


@dataclass
class AppSettings:
    """持久化至 setting.json 的全部可配置参数。"""

    TemplateDir: str
    LogsDir: str
    MergeReviewDir: str = ""
    CopyChunkSizeKB: int = kDefaultCopyChunkSizeKB
    FileRetryMaxCount: int = kFileRetryMaxCount
    FileRetryDelaySec: float = kFileRetryDelaySec
    LogFileMaxMB: int = kDefaultLogFileMaxMB
    LogFileBackupCount: int = kLogFileBackupCount
    UiMaxLogLines: int = kUiMaxLogLines
    BatchTableColumnWidths: List[int] = field(
        default_factory=lambda: list(kDefaultBatchTableColumnWidths)
    )
    bShowLongPathPrefixInLog: bool = False
    bAutoSaveReviewSnapshot: bool = True
    AutoSaveReviewIntervalMin: int = kDefaultAutoSaveReviewMin
    TableMergeRuleConfig: Dict[str, Any] = field(
        default_factory=lambda: TableMergeConfig().ToDict()
    )

    @property
    def CopyChunkSizeBytes(self) -> int:
        return self.CopyChunkSizeKB * 1024

    @property
    def LogFileMaxBytes(self) -> int:
        return self.LogFileMaxMB * 1024 * 1024


def _ClampInt(InValue: Any, InDefault: int, InMin: int, InMax: int) -> int:
    try:
        Parsed: int = int(InValue)
    except (TypeError, ValueError):
        return InDefault
    return max(InMin, min(InMax, Parsed))


def _ClampFloat(InValue: Any, InDefault: float, InMin: float, InMax: float) -> float:
    try:
        Parsed: float = float(InValue)
    except (TypeError, ValueError):
        return InDefault
    return round(max(InMin, min(InMax, Parsed)), 3)


def _SanitizeColumnWidths(InRawValue: Any) -> List[int]:
    """校验批量操作表格的 6 列记忆宽度，非法或缺失项回退默认宽度。"""
    Defaults: List[int] = list(kDefaultBatchTableColumnWidths)
    if not isinstance(InRawValue, list) or len(InRawValue) != len(Defaults):
        return Defaults
    Result: List[int] = []
    for Idx, RawWidth in enumerate(InRawValue):
        Result.append(
            _ClampInt(RawWidth, Defaults[Idx], kMinTableColumnWidthPx, kMaxTableColumnWidthPx)
        )
    return Result


def _SanitizeTableMergeRuleConfig(InRawValue: Any) -> Dict[str, Any]:
    """校验并钳位表格合并识别规则配置字典，缺失或非法字段回退默认值。"""
    DefaultCfg: TableMergeConfig = TableMergeConfig()
    if not isinstance(InRawValue, dict):
        return DefaultCfg.ToDict()

    ValidPolicies = {Policy.value for Policy in EConflictPolicy}
    RawPolicy: str = str(InRawValue.get("ConflictPolicy", DefaultCfg.ConflictPolicy))
    SafePolicy: str = RawPolicy if RawPolicy in ValidPolicies else DefaultCfg.ConflictPolicy

    bDetectHeader: bool = bool(InRawValue.get("bDetectHeader", DefaultCfg.bDetectHeader))
    bHeaderMerged: bool = bool(InRawValue.get("bHeaderMergedCells", DefaultCfg.bHeaderMergedCells))
    bHeaderFirstMax: bool = bool(
        InRawValue.get("bHeaderFirstMaxCols", DefaultCfg.bHeaderFirstMaxCols)
    )
    bHeaderRegex: bool = bool(
        InRawValue.get("bHeaderRegexEnabled", DefaultCfg.bHeaderRegexEnabled)
    )
    if bDetectHeader and not (bHeaderMerged or bHeaderFirstMax or bHeaderRegex):
        bHeaderFirstMax = True

    Sanitized: TableMergeConfig = TableMergeConfig(
        bDetectHeader=bDetectHeader,
        HeaderScanRows=_ClampInt(
            InRawValue.get("HeaderScanRows"), DefaultCfg.HeaderScanRows, 1, 100
        ),
        bHeaderMergedCells=bHeaderMerged,
        bHeaderFirstMaxCols=bHeaderFirstMax,
        bHeaderDensityCheck=bool(
            InRawValue.get("bHeaderDensityCheck", DefaultCfg.bHeaderDensityCheck)
        ),
        HeaderMaxInnerBlanks=_ClampInt(
            InRawValue.get("HeaderMaxInnerBlanks"), DefaultCfg.HeaderMaxInnerBlanks, 0, 50
        ),
        bHeaderRegexEnabled=bHeaderRegex,
        HeaderRegexPattern=str(
            InRawValue.get("HeaderRegexPattern", DefaultCfg.HeaderRegexPattern) or ""
        ).strip(),
        bHeaderRegexMatchAll=bool(
            InRawValue.get("bHeaderRegexMatchAll", DefaultCfg.bHeaderRegexMatchAll)
        )
        and bHeaderRegex,
        bDetectFooter=bool(InRawValue.get("bDetectFooter", DefaultCfg.bDetectFooter)),
        FooterScanRows=_ClampInt(
            InRawValue.get("FooterScanRows"), DefaultCfg.FooterScanRows, 1, 100
        ),
        bFooterMergedCells=bool(
            InRawValue.get("bFooterMergedCells", DefaultCfg.bFooterMergedCells)
        ),
        bFooterMinColsEnabled=bool(
            InRawValue.get("bFooterMinColsEnabled", DefaultCfg.bFooterMinColsEnabled)
        ),
        FooterMinColsThreshold=_ClampInt(
            InRawValue.get("FooterMinColsThreshold"), DefaultCfg.FooterMinColsThreshold, 0, 200
        ),
        bFooterRegexEnabled=bool(
            InRawValue.get("bFooterRegexEnabled", DefaultCfg.bFooterRegexEnabled)
        ),
        FooterRegexPattern=str(
            InRawValue.get("FooterRegexPattern", DefaultCfg.FooterRegexPattern) or ""
        ).strip(),
        bFooterRegexMatchAll=bool(
            InRawValue.get("bFooterRegexMatchAll", DefaultCfg.bFooterRegexMatchAll)
        )
        and bool(InRawValue.get("bFooterRegexEnabled", DefaultCfg.bFooterRegexEnabled)),
        bMergeAllSheets=bool(InRawValue.get("bMergeAllSheets", DefaultCfg.bMergeAllSheets)),
        bPreserveCellStyle=bool(
            InRawValue.get("bPreserveCellStyle", DefaultCfg.bPreserveCellStyle)
        ),
        ConflictPolicy=SafePolicy,
        bAttachSourceCols=bool(InRawValue.get("bAttachSourceCols", DefaultCfg.bAttachSourceCols)),
        bAttachSourceFile=bool(InRawValue.get("bAttachSourceFile", DefaultCfg.bAttachSourceFile)),
        bAttachSourceSheet=bool(
            InRawValue.get("bAttachSourceSheet", DefaultCfg.bAttachSourceSheet)
        ),
        bAttachSourceRow=bool(InRawValue.get("bAttachSourceRow", DefaultCfg.bAttachSourceRow)),
        bAddFirstRowHyperlink=bool(
            InRawValue.get("bAddFirstRowHyperlink", DefaultCfg.bAddFirstRowHyperlink)
        ),
    )
    return Sanitized.ToDict()


class SettingsService:
    """负责加载、校验、重置并原子保存 setting.json。"""

    @staticmethod
    def GetSettingsFilePath(InOptBaseDir: str = "") -> str:
        BaseDir: str = InOptBaseDir if InOptBaseDir else PathEnvironment.GetAppBaseDir()
        return os.path.join(BaseDir, kSettingsFileName)

    @staticmethod
    def CreateDefaultSettings(InOptBaseDir: str = "") -> AppSettings:
        BaseDir: str = InOptBaseDir if InOptBaseDir else PathEnvironment.GetAppBaseDir()
        return AppSettings(
            TemplateDir=os.path.join(BaseDir, kTemplateDirName),
            LogsDir=os.path.join(BaseDir, kLogsDirName),
            MergeReviewDir=os.path.join(BaseDir, kMergeReviewDirName),
            CopyChunkSizeKB=kDefaultCopyChunkSizeKB,
            FileRetryMaxCount=kFileRetryMaxCount,
            FileRetryDelaySec=kFileRetryDelaySec,
            LogFileMaxMB=kDefaultLogFileMaxMB,
            LogFileBackupCount=kLogFileBackupCount,
            UiMaxLogLines=kUiMaxLogLines,
        )

    @classmethod
    def LoadSettings(cls, InOptBaseDir: str = "") -> Tuple[AppSettings, str]:
        """
        Description:
            从程序目录加载 setting.json 并对所有数值参数做上下界钳位校验。首次启动文件不存在时
            自动落盘默认配置；若 JSON 损坏或结构非法则安全回退默认值并返回告警说明，不抛出异常。
        Arguments:
            InOptBaseDir - Optionally supplies: str，配置文件所在根目录；为空时取程序真实根目录。
        Return:
            Tuple[AppSettings, str]，(校验后的设置对象, 读取异常时的中文告警信息或空串)。
        Environment:
            无线程限制；若文件不存在则会尝试向目录写入默认 setting.json。
        """
        # 首次运行缺失配置文件时生成默认 setting.json
        Defaults: AppSettings = cls.CreateDefaultSettings(InOptBaseDir)
        SettingsPath: str = cls.GetSettingsFilePath(InOptBaseDir)

        if not os.path.isfile(SettingsPath):
            try:
                cls.SaveSettings(Defaults, InOptBaseDir)
            except OSError:
                pass
            return Defaults, ""

        # 读取并解析 JSON，损坏时直接回退默认配置
        try:
            with open(SettingsPath, "r", encoding="utf-8") as FileHandle:
                RawData: Dict[str, Any] = json.load(FileHandle)
            if not isinstance(RawData, dict):
                raise ValueError("setting.json 根节点不是 JSON 对象")
        except Exception as Err:
            return Defaults, f"读取 setting.json 失败，已回退默认配置：{Err}"

        # 逐字段清洗与边界钳位，防止手工改坏配置引发运行异常
        RawTemplateDir: str = str(RawData.get("TemplateDir", "")).strip()
        RawLogsDir: str = str(RawData.get("LogsDir", "")).strip()
        RawMergeReviewDir: str = str(RawData.get("MergeReviewDir", "")).strip()

        Loaded: AppSettings = AppSettings(
            TemplateDir=os.path.normpath(RawTemplateDir) if RawTemplateDir else Defaults.TemplateDir,
            LogsDir=os.path.normpath(RawLogsDir) if RawLogsDir else Defaults.LogsDir,
            MergeReviewDir=(
                os.path.normpath(RawMergeReviewDir) if RawMergeReviewDir else Defaults.MergeReviewDir
            ),
            CopyChunkSizeKB=_ClampInt(
                RawData.get("CopyChunkSizeKB"),
                Defaults.CopyChunkSizeKB,
                kMinCopyChunkSizeKB,
                kMaxCopyChunkSizeKB,
            ),
            FileRetryMaxCount=_ClampInt(
                RawData.get("FileRetryMaxCount"),
                Defaults.FileRetryMaxCount,
                kMinFileRetryMaxCount,
                kMaxFileRetryMaxCount,
            ),
            FileRetryDelaySec=_ClampFloat(
                RawData.get("FileRetryDelaySec"),
                Defaults.FileRetryDelaySec,
                kMinFileRetryDelaySec,
                kMaxFileRetryDelaySec,
            ),
            LogFileMaxMB=_ClampInt(
                RawData.get("LogFileMaxMB"),
                Defaults.LogFileMaxMB,
                kMinLogFileMaxMB,
                kMaxLogFileMaxMB,
            ),
            LogFileBackupCount=_ClampInt(
                RawData.get("LogFileBackupCount"),
                Defaults.LogFileBackupCount,
                kMinLogFileBackupCount,
                kMaxLogFileBackupCount,
            ),
            UiMaxLogLines=_ClampInt(
                RawData.get("UiMaxLogLines"),
                Defaults.UiMaxLogLines,
                kMinUiMaxLogLines,
                kMaxUiMaxLogLines,
            ),
            BatchTableColumnWidths=_SanitizeColumnWidths(RawData.get("BatchTableColumnWidths")),
            bShowLongPathPrefixInLog=bool(RawData.get("bShowLongPathPrefixInLog", False)),
            bAutoSaveReviewSnapshot=bool(RawData.get("bAutoSaveReviewSnapshot", True)),
            AutoSaveReviewIntervalMin=_ClampInt(
                RawData.get("AutoSaveReviewIntervalMin"),
                Defaults.AutoSaveReviewIntervalMin,
                kMinAutoSaveReviewMin,
                kMaxAutoSaveReviewMin,
            ),
            TableMergeRuleConfig=_SanitizeTableMergeRuleConfig(
                RawData.get("TableMergeRuleConfig")
            ),
        )
        return Loaded, ""

    @classmethod
    def SaveSettings(cls, InSettings: AppSettings, InOptBaseDir: str = "") -> str:
        """
        Description:
            将设置对象序列化为 UTF-8 JSON 并以“同目录临时文件 + os.replace 原子替换”方式落盘，
            防止中途断电或异常中断损坏原 setting.json；写入失败时自动清理临时文件并向上抛出异常。
        Arguments:
            InSettings - Supplies: AppSettings，待持久化的配置对象。
            InOptBaseDir - Optionally supplies: str，配置文件所在根目录；为空时取程序真实根目录。
        Return:
            str，最终保存成功的 setting.json 绝对路径。
        Environment:
            要求目标根目录具备写权限；单进程主线程调用，不负责跨进程文件锁。
        """
        SettingsPath: str = cls.GetSettingsFilePath(InOptBaseDir)
        ParentDir: str = os.path.dirname(os.path.abspath(SettingsPath))
        os.makedirs(ParentDir, exist_ok=True)

        TempPath: str = os.path.join(ParentDir, f".__tmp_{uuid.uuid4().hex}_{kSettingsFileName}")
        Payload: Dict[str, Any] = asdict(InSettings)
        try:
            with open(TempPath, "w", encoding="utf-8") as FileHandle:
                json.dump(Payload, FileHandle, ensure_ascii=False, indent=2)
            os.replace(TempPath, SettingsPath)
        except Exception:
            if os.path.exists(TempPath):
                try:
                    os.remove(TempPath)
                except OSError:
                    pass
            raise
        return SettingsPath
