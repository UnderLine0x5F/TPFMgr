# TPFMgr — Tabular Patch File Manager

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![PyQt5](https://img.shields.io/badge/GUI-PyQt5-41CD52.svg)](https://pypi.org/project/PyQt5/)
[![License: GPL v3](https://img.shields.io/badge/License-GPLv3-blue.svg)](LICENSE)

**TPFMgr（Tabular Patch File Manager）** 是一款基于 Python + PyQt5 构建的 **Solarized Light** 风格桌面工具，主打 **“通过拖入 Excel 表格驱动批量文件与表格处理”**。

相比一次性命令行脚本，TPFMgr 将待处理清单沉淀为可复用、可核对的 `.xlsx` 参数表，并在执行完成后自动导出带明细与实际落盘路径的 `.xlsx` 运行报告；针对日常办公高频痛点，还内置了 **目录遍历**、**PDF/压缩包归组合并**、**Windows 超长路径（`\\?\`）兼容** 以及 **表格合并离线快照审批工作流**。

---

## 核心功能一览

### 1. 目录遍历（Directory Traversal）
- 支持拖拽文件夹或手动浏览切换目录，按需浅/深扫描并缓存目录树，深入层数支持 `<` / `>` / `MAX` 快速调节。
- 基于文件系统原生属性（`os.scandir`）准确区分 **无后缀文件** 与 **文件夹**，支持 `不统计` / `文件+文件夹` / `仅文件` / `仅文件夹` 筛选。
- 支持统计文件大小、文件数与相对/绝对路径，支持双向排序与平滑滚动。
- 内置 4 种结构化剪贴板导出格式（`TAB制表符` 含 Excel 跨列自动补齐、`文本制表符`、`同级`、`可视`），支持一键复制为 `EXCEL` 或 `Markdown`。

![目录遍历界面](image/dir_traversal.png)

### 2. 批量操作（Excel 驱动 + 快捷直拖）
支持一键生成对应功能的标准 `.xlsx` 模板（自动打开），拖入 `.xlsx` 参数表后先解析入队预览，可删除选中项/清空列表，确认无误后再执行；运行全程支持 **暂停/继续**、**立刻停止** 与 **DryRun 仅预览**，双进度条实时展示单文件与整体进度，且报错不弹窗阻塞。

| 功能模块 | 模板表头 | 核心特性 |
| :--- | :--- | :--- |
| **批量复制** | `原路径`、`原文件`、`保存路径`、`保存文件` | 同时支持文件与文件夹；支持 `覆盖` / `重命名`（`_from_{源名}` 及 `_index_1` 递增） / `跳过` 冲突策略 |
| **批量删除** | `删除路径`、`删除文件` | 内置磁盘根目录安全拦截与 DryRun 预演保护 |
| **批量解压** | `压缩包路径`、`压缩包`、`解压至` | 支持 `.zip` / `.7z` / `.tar*`，内置防路径穿越（Zip Slip）校验，可选“是否以压缩包命名”建子目录 |
| **批量压缩** | `原路径`、`原文件`、`压缩包路径`、`压缩包` | 同输出路径（即使表格中不连续）自动归组合并压入同一 `.zip` / `.7z` / `.tar*` |
| **PDF 合并** | `PDF路径`、`PDF文件`、`输出PDF路径`、`输出PDF文件` | 同输出路径按表内由上至下顺序合并；支持直接拖入 1 个或多个 `.pdf` 进入快捷合并模式 |
| **表格合并** | `原路径`、`原文件`、`保存路径`、`保存文件` | 兼容 `.xlsx` / `.xls` / `.csv`；支持多规则自动识别表头与表尾杂项、离线快照审批与异构表头保留格式合并；支持直拖多个表格快捷合并 |

> **智能解析特性**：
> - 所有功能的路径与文件名列均兼容 `C:\a` + `a.txt`、`C:\a\` + `a.txt`、`C:\a\a.txt` + 空 三种等价写法；
> - 支持导入表头不在第 1 行的 Excel（自动整单元格精确匹配定位表头行），缺失可选列自动视作空值；
> - 底部自带类 Excel **单元格预览栏**（可折叠单行 / 展开 1~5 行自适应高度与滚动条），方便查看超长路径。

![批量复制界面](image/batch_copy.png)

![表格快捷合并界面](image/quick_table_merge.png)

### 3. 表格合并专属：离线快照审批工作流（`.tpfmerge`）
针对财务、审计、汇总等复杂异构表格场景，TPFMgr 在识别与真正合并之间引入了可视化审批环节：
- **多规则自动识别**：支持按合并单元格、首个最大列数行（可选密度检查）、正则匹配定位表头；按合并单元格、列数阈值、正则匹配剔除表尾杂项（如“合计/共 N 条”）。
- **离线快照（`.tpfmerge`）**：识别完成后将数据与单元格格式打包为独立 `.tpfmerge` 快照（标准 `.xlsx` 结构，可直接用 WPS / Excel 打开），后续合并不再依赖原文件位置；拖入 `.tpfmerge` 可随时恢复未完成的审批。
- **四标签页审批窗口**：提供 `待审批` / `已审批` / `已执行` / `剔除` 四个状态分区；支持双侧 5 行上下文预览与 `↑`/`↓` 微调表头/表尾行、同组顺序微调、按异常标黄筛选、`Ctrl+A` / `Ctrl` / `Shift` 批量选择、`Ctrl+Z`/`Ctrl+Y` 撤销重做以及定时自动保存。
- **高保真合并输出**：同名表头自动对齐、异构表头自动右扩并沿用首个源表头的原始单元格与数字格式（完整保留边框、主题色与 `.xls` 样式）；可选附加 `来源文件` / `来源工作表` / `来源行号` 及工作表首行源文件超链接。

![表格合并识别审批窗口](image/table_merge_review.png)

### 4. 参数设置与工程可靠性
- **持久化配置（`setting.json`）**：模板目录、日志目录、识别结果目录、分块缓冲区大小、占用冲突重试策略、日志轮转上限、表格列宽记忆、表格合并识别规则配置与审批自动保存间隔均支持持久化与一键重置。
- **超长路径支持**：Windows 底层文件 I/O 自动启用 `\\?\` 扩展前缀，突破 260 字符 `MAX_PATH` 限制（日志中默认隐藏前缀以便直接复制到资源管理器，可在设置中开启显示）。
- **原子落盘保护**：配置文件与导出结果均采用“同目录临时文件 + 原子替换”写入，避免异常中断损坏原文件。

---

## 快速开始

### 环境要求
- Windows 10 / 11（推荐）
- Python 3.10 及以上版本

### 安装依赖并运行
```bash
git clone https://github.com/UnderLine0x5F/TPFMgr.git
cd TPFMgr
pip install -r requirements.txt
python main.py
```

### 运行单元测试
```bash
python -m unittest discover -s tests -v
```

### 打包为独立可执行文件（Windows）
项目已兼容源码运行与 PyInstaller 打包运行（外部配置文件与输出目录自动定位到可执行程序真实所在目录）：
```bash
pip install pyinstaller
pyinstaller --noconsole --name TPFMgr main.py
```

---

## 项目结构

```text
TPFMgr/
├── main.py                              # 程序入口
├── requirements.txt                     # Python 第三方依赖清单
├── src/
│   ├── Core/                            # 纯逻辑核心层（无外部 I/O 依赖，可独立单测）
│   │   ├── Constants.py                 # 枚举、表头模板与全局常量
│   │   ├── Models.py                    # 任务队列、进度与日志数据模型
│   │   ├── TableMergeModels.py          # 表格合并配置、快照与撤销/重做栈模型
│   │   ├── PathEnvironment.py           # 源码/打包双模式根目录解析
│   │   ├── PathResolver.py              # 路径规范化、冲突重命名与 \\?\ 转换
│   │   ├── FsScanner.py                 # 目录树扫描与缓存
│   │   └── ClipboardFormatter.py        # 多种风格剪贴板格式化器
│   ├── Services/                        # 业务服务与持久化层
│   │   ├── SettingsService.py           # setting.json 校验与原子读写
│   │   ├── LoggerService.py             # 轮转日志配置
│   │   ├── ExcelService.py              # 模板生成、Excel 解析与运行日志导出
│   │   ├── FileTaskEngine.py            # 复制/删除/解压/压缩/PDF合并执行引擎
│   │   ├── TableRecognizer.py           # 表格读取与表头/表尾规则识别
│   │   ├── TableMergeSnapshotService.py # .tpfmerge 离线快照读写
│   │   └── TableMergeEngine.py          # 异构表头高保真合并引擎
│   └── Ui/                              # PyQt5 界面层（Solarized Light 主题）
│       ├── MainWindow.py                # 主窗口（目录遍历 / 批量操作 / 参数设置）
│       ├── DirTraversalTab.py           # 目录遍历标签页
│       ├── TableMergeOptionsPanel.py    # 表格合并识别规则配置面板
│       ├── TableMergeReviewDialog.py    # 表格合并四标签页审批窗口
│       ├── TaskWorker.py                # 批量任务后台工作线程
│       ├── TableMergeWorker.py          # 表格识别后台工作线程
│       ├── DragDropPathEdit.py          # 支持拖拽的路径输入框
│       └── SolarizedTheme.py            # Solarized Light 样式表
└── tests/                               # 单元测试套件（unittest）
```

---

## 维护说明

本项目为个人日常使用的效率工具开源分享，**更新随缘，暂不处理 Issue**；如有定制需求欢迎自行 Fork 修改。

---

## 开源协议

本项目基于 [GNU General Public License v3.0 (GPL-3.0)](LICENSE) 开源。  
Author: [UnderLine0x5F](https://github.com/UnderLine0x5F)
