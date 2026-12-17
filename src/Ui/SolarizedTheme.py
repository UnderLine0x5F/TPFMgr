# -*- coding: utf-8 -*-
"""Solarized Light 主题配色与 PyQt5 样式表定义。"""

# Solarized Light 官方标准调色板
kSolarizedBase3: str = "#fdf6e3"  # 主背景
kSolarizedBase2: str = "#eee8d5"  # 卡片/表头/次级背景
kSolarizedBase1: str = "#93a1a1"  # 弱化文本/边框
kSolarizedBase0: str = "#839496"  # 辅助文本
kSolarizedBase00: str = "#657b83"  # 主文本
kSolarizedBase01: str = "#586e75"  # 标题与强调文本
kSolarizedYellow: str = "#b58900"
kSolarizedOrange: str = "#cb4b16"
kSolarizedRed: str = "#dc322f"
kSolarizedBlue: str = "#268bd2"
kSolarizedCyan: str = "#2aa198"
kSolarizedGreen: str = "#859900"

# 状态辅助浅底色
kStatusSuccessBg: str = "#edf5e6"
kStatusErrorBg: str = "#fbe9e7"
kStatusWarnBg: str = "#fbf2d6"


def BuildSolarizedLightQss() -> str:
    """构建完整的 Solarized Light QSS 样式表。"""
    return f"""
    QMainWindow, QWidget {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase00};
        font-family: "Microsoft YaHei UI", "Segoe UI", sans-serif;
        font-size: 12px;
    }}

    QFrame#TopToolbarCard, QFrame#ProgressCard, QFrame#DropHintBanner {{
        background-color: {kSolarizedBase2};
        border: 1px solid #dcd3bd;
        border-radius: 6px;
    }}

    QFrame#DropHintBanner[dragActive="true"] {{
        background-color: #e6f0e8;
        border: 2px dashed {kSolarizedCyan};
    }}

    QLabel {{
        background-color: transparent;
        color: {kSolarizedBase00};
    }}

    QLabel#TitleLabel {{
        background-color: transparent;
        color: {kSolarizedBase01};
        font-size: 14px;
        font-weight: bold;
    }}

    QLabel#SectionLabel {{
        background-color: transparent;
        color: {kSolarizedBase01};
        font-weight: bold;
    }}

    QLabel#HintLabel {{
        background-color: transparent;
        color: {kSolarizedBase0};
        font-size: 11px;
    }}

    QPushButton {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        border: 1px solid #c9bfa8;
        border-radius: 4px;
        padding: 4px 10px;
        font-weight: 500;
    }}

    QPushButton:hover {{
        background-color: #f5eedc;
        border-color: {kSolarizedBlue};
    }}

    QPushButton:pressed {{
        background-color: #e5dec9;
    }}

    QPushButton:disabled {{
        background-color: #f3ede0;
        color: {kSolarizedBase1};
        border-color: #dcd5c5;
    }}

    QPushButton#FunctionMenuButton {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        border: 1px solid {kSolarizedBlue};
        font-weight: bold;
        min-width: 116px;
        text-align: left;
        padding: 4px 10px;
    }}

    QPushButton#PrimaryButton {{
        background-color: {kSolarizedBlue};
        color: {kSolarizedBase3};
        border: 1px solid #1f76b4;
        font-weight: bold;
    }}

    QPushButton#PrimaryButton:hover {{
        background-color: #2c96e0;
    }}

    QPushButton#PrimaryButton:disabled {{
        background-color: #9ec4de;
        border-color: #9ec4de;
        color: {kSolarizedBase3};
    }}

    QPushButton#DangerButton {{
        background-color: {kSolarizedRed};
        color: {kSolarizedBase3};
        border: 1px solid #b82522;
        font-weight: bold;
    }}

    QPushButton#DangerButton:hover {{
        background-color: #e24441;
    }}

    QPushButton#DangerButton:disabled {{
        background-color: #dfb0ae;
        border-color: #dfb0ae;
        color: {kSolarizedBase3};
    }}

    QPushButton#AccentButton {{
        background-color: {kSolarizedCyan};
        color: {kSolarizedBase3};
        border: 1px solid #228780;
        font-weight: bold;
    }}

    QPushButton#AccentButton:hover {{
        background-color: #30b2a8;
    }}

    QPushButton#CompactToolButton {{
        padding: 4px 6px;
        min-width: 0px;
        font-weight: bold;
    }}

    QComboBox {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        border: 1px solid #c9bfa8;
        border-radius: 4px;
        padding: 3px 8px;
        min-width: 78px;
    }}

    QComboBox:hover {{
        border-color: {kSolarizedBlue};
    }}

    QComboBox::drop-down {{
        border: none;
        width: 22px;
    }}

    QComboBox QAbstractItemView {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        selection-background-color: {kSolarizedBase2};
        selection-color: {kSolarizedBlue};
        border: 1px solid #c9bfa8;
    }}

    QMenu {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        border: 1px solid #c9bfa8;
        padding: 4px;
    }}

    QMenu::item {{
        padding: 6px 24px 6px 14px;
        border-radius: 3px;
    }}

    QMenu::item:selected {{
        background-color: {kSolarizedBase2};
        color: {kSolarizedBlue};
    }}

    QCheckBox {{
        color: {kSolarizedBase01};
        spacing: 6px;
        background-color: transparent;
    }}

    QTableWidget {{
        background-color: {kSolarizedBase3};
        alternate-background-color: #f7f0dd;
        color: {kSolarizedBase00};
        gridline-color: #e2dac4;
        border: 1px solid #d5ccb5;
        border-radius: 4px;
        selection-background-color: #dde8eb;
        selection-color: {kSolarizedBase01};
    }}

    QHeaderView::section {{
        background-color: {kSolarizedBase2};
        color: {kSolarizedBase01};
        font-weight: bold;
        padding: 4px 6px;
        border: none;
        border-right: 1px solid #d5ccb5;
        border-bottom: 1px solid #d5ccb5;
    }}

    QProgressBar {{
        background-color: {kSolarizedBase3};
        border: 1px solid #ccc2ab;
        border-radius: 4px;
        text-align: center;
        color: {kSolarizedBase01};
        font-weight: bold;
        font-size: 11px;
        height: 17px;
    }}

    QProgressBar::chunk {{
        background-color: {kSolarizedCyan};
        border-radius: 3px;
    }}

    QProgressBar#OverallProgressBar::chunk {{
        background-color: {kSolarizedBlue};
    }}

    QPlainTextEdit#LogViewer {{
        background-color: #faf4e1;
        color: {kSolarizedBase00};
        border: 1px solid #d5ccb5;
        border-radius: 4px;
        font-family: "Consolas", "Cascadia Mono", "Microsoft YaHei UI", monospace;
        font-size: 11px;
    }}

    QSplitter::handle {{
        background-color: #e2dac4;
        height: 4px;
    }}

    QTabWidget::pane {{
        border: 1px solid #d5ccb5;
        border-radius: 6px;
        background-color: {kSolarizedBase3};
        top: -1px;
    }}

    QTabBar::tab {{
        background-color: {kSolarizedBase2};
        color: {kSolarizedBase00};
        border: 1px solid #d5ccb5;
        border-bottom: none;
        border-top-left-radius: 5px;
        border-top-right-radius: 5px;
        padding: 5px 14px;
        margin-right: 3px;
        font-weight: 500;
    }}

    QTabBar::tab:selected {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBlue};
        font-weight: bold;
        border-bottom: 2px solid {kSolarizedBlue};
    }}

    QTabBar::tab:hover:!selected {{
        background-color: #f4edd9;
    }}

    QFrame#SettingsCard {{
        background-color: {kSolarizedBase2};
        border: 1px solid #dcd3bd;
        border-radius: 6px;
    }}

    QLineEdit, QSpinBox, QDoubleSpinBox {{
        background-color: {kSolarizedBase3};
        color: {kSolarizedBase01};
        border: 1px solid #c9bfa8;
        border-radius: 4px;
        padding: 3px 6px;
    }}

    QLineEdit:focus, QSpinBox:focus, QDoubleSpinBox:focus {{
        border-color: {kSolarizedBlue};
    }}
    """
