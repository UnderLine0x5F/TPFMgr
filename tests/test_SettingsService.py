# -*- coding: utf-8 -*-
"""SettingsService setting.json 持久化与容错单元测试。"""

import os
import tempfile
import unittest

from src.Core.TableMergeModels import TableMergeConfig
from src.Services.SettingsService import AppSettings, SettingsService


class TestSettingsService(unittest.TestCase):
    """验证 setting.json 读写、自定义目录持久化、越界保护与损坏回退。"""

    def test_SaveAndReloadSettings(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            CustomTpl: str = os.path.join(TempDir, "my_tpl")
            CustomLogs: str = os.path.join(TempDir, "my_logs")
            SavedObj: AppSettings = AppSettings(
                TemplateDir=CustomTpl,
                LogsDir=CustomLogs,
                CopyChunkSizeKB=2048,
                FileRetryMaxCount=5,
                FileRetryDelaySec=0.5,
                LogFileMaxMB=10,
                LogFileBackupCount=6,
                UiMaxLogLines=8000,
                BatchTableColumnWidths=[60, 180, 400, 410, 95, 300],
                bShowLongPathPrefixInLog=True,
            )
            SettingsService.SaveSettings(SavedObj, TempDir)
            Loaded, WarningMsg = SettingsService.LoadSettings(TempDir)

            self.assertEqual(WarningMsg, "")
            self.assertEqual(Loaded.TemplateDir, os.path.normpath(CustomTpl))
            self.assertEqual(Loaded.LogsDir, os.path.normpath(CustomLogs))
            self.assertEqual(Loaded.CopyChunkSizeKB, 2048)
            self.assertEqual(Loaded.FileRetryMaxCount, 5)
            self.assertEqual(Loaded.FileRetryDelaySec, 0.5)
            self.assertEqual(Loaded.LogFileMaxMB, 10)
            self.assertEqual(Loaded.LogFileBackupCount, 6)
            self.assertEqual(Loaded.UiMaxLogLines, 8000)
            self.assertEqual(Loaded.BatchTableColumnWidths, [60, 180, 400, 410, 95, 300])
            self.assertTrue(Loaded.bShowLongPathPrefixInLog)

    def test_CorruptedJsonFallbackToDefaults(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            SettingsPath: str = SettingsService.GetSettingsFilePath(TempDir)
            with open(SettingsPath, "w", encoding="utf-8") as Handle:
                Handle.write("{invalid json!!!")

            Loaded, WarningMsg = SettingsService.LoadSettings(TempDir)
            Defaults: AppSettings = SettingsService.CreateDefaultSettings(TempDir)
            self.assertNotEqual(WarningMsg, "")
            self.assertEqual(Loaded.TemplateDir, Defaults.TemplateDir)
            self.assertEqual(Loaded.CopyChunkSizeKB, Defaults.CopyChunkSizeKB)

    def test_TableMergeRuleConfigPersistenceAndSanitize(self) -> None:
        with tempfile.TemporaryDirectory() as TempDir:
            CustomRule = TableMergeConfig(
                HeaderScanRows=12,
                bHeaderDensityCheck=True,
                HeaderMaxInnerBlanks=2,
                bHeaderRegexEnabled=True,
                HeaderRegexPattern="日期|摘要",
                bHeaderRegexMatchAll=True,
                FooterScanRows=7,
                FooterMinColsThreshold=4,
                bAttachSourceCols=True,
                bAddFirstRowHyperlink=True,
            )
            SavedObj = SettingsService.CreateDefaultSettings(TempDir)
            SavedObj.TableMergeRuleConfig = CustomRule.ToDict()
            SettingsService.SaveSettings(SavedObj, TempDir)

            Loaded, WarningMsg = SettingsService.LoadSettings(TempDir)
            self.assertEqual(WarningMsg, "")
            Restored = TableMergeConfig.FromDict(Loaded.TableMergeRuleConfig)
            self.assertEqual(Restored.HeaderScanRows, 12)
            self.assertTrue(Restored.bHeaderDensityCheck)
            self.assertEqual(Restored.HeaderMaxInnerBlanks, 2)
            self.assertTrue(Restored.bHeaderRegexEnabled)
            self.assertEqual(Restored.HeaderRegexPattern, "日期|摘要")
            self.assertTrue(Restored.bHeaderRegexMatchAll)
            self.assertEqual(Restored.FooterScanRows, 7)
            self.assertEqual(Restored.FooterMinColsThreshold, 4)
            self.assertTrue(Restored.bAttachSourceCols)
            self.assertTrue(Restored.bAddFirstRowHyperlink)


if __name__ == "__main__":
    unittest.main()
