<div align="center">
  <img src="assets/icon.png" alt="MC File 文件夹整理工具图标" width="128">
  <h1>文件夹整理工具</h1>
  <p><strong>Folder Tidy Tool</strong></p>
  <p>按 Excel 分类、生成目录清单、批量重命名和同名文件归组的 Windows 桌面工具。</p>
  <p>A Windows desktop app for Excel-based classification, directory listings, batch renaming, and file grouping.</p>
  <p>
    <a href="#简体中文">简体中文</a> ·
    <a href="#english">English</a> ·
    <a href="https://github.com/SoulRui/folder-tidy-tool/releases/latest"><strong>下载 Windows 版 / Download</strong></a>
  </p>
  <p>
    <img src="https://img.shields.io/badge/platform-Windows%2064--bit-0078D6" alt="Windows 64-bit">
    <img src="https://img.shields.io/badge/version-v1.1.0-059669" alt="Version 1.1.0">
    <img src="https://img.shields.io/badge/Python-3.10%2B-3776AB" alt="Python 3.10+">
  </p>
</div>

> **用户提供的最后版本 / Last user-provided version: `v1.0.5`**（[`4e429d8`](https://github.com/SoulRui/folder-tidy-tool/commit/4e429d82d7b8610be381582d883fb0e80a3eccb2)）
>
> 本次版本 / This release: **`v1.1.0`** · [更新日志 / Changelog](CHANGELOG.md)

---

## 简体中文

### 功能简介

- **按 Excel 分类整理**：根据编号与层级目录，批量移动或复制顶层子文件夹、文件。
- **生成目录清单**：递归列出所有子文件夹和文件，输出带层级路径和大小的 Excel 清单。
- **按 Excel 批量重命名**：读取“旧名称 → 新名称”映射，处理子文件夹或文件。
- **同名文件归组**：按完整文件名或前 N 位字符创建文件夹并移入文件，适用于 Shapefile 等多文件数据集。
- **拖拽与路径记忆**：可将文件或文件夹拖入输入框；在本地记住上次使用的路径。
- **操作预览与报告**：分类、重命名和归组在执行前列出原项目、目标位置和冲突原因。执行后可以打开 Excel 报告与输出目录。

软件界面目前为简体中文，本主页同时提供英文说明。所有文件都在本机处理，不会由本工具上传到网络。

### 界面

v1.1.0 的分类预览可查看匹配依据、目标位置和冲突。示例使用虚构数据，在 Linux 上截图。另见 [v1.0.5 基线界面](docs/images/app-screenshot.png)。

<p align="center">
  <img src="docs/images/app-preview-v1.1.0.png" alt="文件夹整理工具 v1.1.0 的分类预览" width="900">
</p>

### 下载与运行

1. 打开 **[Releases 页面](https://github.com/SoulRui/folder-tidy-tool/releases/latest)**。
2. 下载 **`folder-tidy-tool-v1.1.0-windows-x64.exe`**。
3. 双击运行，无需安装 Python、Excel 或其他运行环境。
4. 发布程序为 **Windows 64 位免安装版本**，已包含 openpyxl 和拖拽组件。
5. 程序未购买代码签名证书，Windows SmartScreen 可能显示提示。请从本仓库 Releases 下载，并用同一发布页的 `SHA256SUMS.txt` 核对校验值。

校验命令：

```powershell
certutil -hashfile "folder-tidy-tool-v1.1.0-windows-x64.exe" SHA256
```

### 一、按 Excel 分类整理

1. 在“按Excel分类整理”选项卡中选择分类 Excel 和待处理文件夹。
2. 选择“对文件夹调整”或“对里面的文件调整”。只处理待处理目录的**顶层项目**，不会递归移动更深层的内容。
3. 选择“移动”或“复制到新目录”。复制模式的输出目录须位于源目录之外。
4. 生成预览，核对匹配依据、目标位置和冲突后再执行。处理完成后可直接打开结果报告。

匹配与输出规则：

- 表头可位于前 10 行；编号列支持“编号、文件夹名、文件名、名称、ID、图号”等相近名称。
- 层级列支持“一级、二级、三级……”或“第1级、第2级……”，层数不限，使用最深非空层级。
- 优先匹配完整名称和“146号图斑”这样的明确编号。一般数字按完整数字匹配，忽略日期和独立年份。文件名末尾的重复项括号不参与匹配。文字和混合编号支持不区分大小写的包含匹配。
- 未匹配项目进入 `整理失败`；目标位置已有同名项目时跳过并记录冲突，不覆盖现有内容。
- 分类表中的编号层级均为空时跳过该项目。
- 输出 `整理结果报告_时间戳.xlsx`，包含逐项结果和汇总。

示例分类表（仓库中的 [classification-example.xlsx](examples/classification-example.xlsx)）：

| 编号 | 一级 | 二级 | 三级 |
| --- | --- | --- | --- |
| DEMO-001 | 示例项目 | 区域A | 有树 |
| DEMO-002 | 示例项目 | 区域A | 无树 |
| DEMO-003 | 示例项目 | 区域B | 道路 |

例如，`DEMO-001 外业照片` 文件夹会归入 `示例项目/区域A/有树/DEMO-001 外业照片`。

### 二、生成目录清单

1. 打开“目录清单”选项卡。
2. 选择要扫描的文件夹。
3. 可选：选择比对 Excel，按分类整理的匹配规则为顶层文件夹标注分类去向；也可用「另存为」指定清单保存位置。
4. 点击“生成目录清单”。

清单包含名称、类型、相对路径、深度、分级路径列及文件大小（KB）。未指定保存位置时，在扫描目录下生成 `目录清单_时间戳.xlsx`。

### 三、按 Excel 批量重命名

1. 打开“批量重命名”选项卡，选择重命名 Excel 和待处理文件夹。
2. 选择只处理子文件夹或只处理文件，再选择原位重命名或复制到新目录。
3. 生成预览并核对新名称，然后执行。完成后可打开 `重命名结果报告_时间戳.xlsx`。

Excel 规则：

- 自动识别前 10 行中含“旧/原/old/before”和“新/new/after”的表头列。
- 无表头时按 **A 列旧名称、B 列新名称**处理。
- 文件优先按去扩展名匹配；新名称不带扩展名时保留原扩展名。
- 未匹配项目保留原样。原位重命名支持链式改名、名称互换和仅修改大小写。已有的无关目标与重复目标会在预览里标记为冲突。

示例：[rename-example.xlsx](examples/rename-example.xlsx)

| 旧名称 | 新名称 |
| --- | --- |
| DEMO-001 | 示例地块_001 |
| Old Folder | 新文件夹 |
| draft | 报告_最终 |

### 四、同名文件归组

在“同名文件归组”选项卡中选择文件所在目录，然后选择：

- **按完整文件名**：`name.shp`、`name.shx`、`name.dbf` 等移入 `name` 文件夹。
- **按文件名前 N 位**：以文件名前 N 个字符作为文件夹名。
- **扩展名过滤**：例如 `jpg,shp`，留空表示处理全部文件。

先预览归组去向，再执行移动。此功能只处理顶层文件，跳过目标冲突并生成结果报告。

### Excel 与数据安全说明

- 支持 `.xlsx` 和 `.xlsm`。旧版 `.xls` 请先另存为 `.xlsx`。
- 移动和原位重命名会修改原始目录。重要数据请先备份，或用复制模式试跑。操作记录可以用来核对中途失败的项目。
- 复制模式的输出目录须位于源目录之外。
- 路径配置仅保存在本机 `%APPDATA%/文件夹整理工具/config.json`。
- 仓库 `examples/` 中的两个 Excel 均为虚构演示数据，可用于试跑。

如果任务中断，先在输出目录找本次的 `文件整理操作记录_*.jsonl`。用 `source`、`destination` 和 `temporary` 核对文件实际位置。若最后没有 `completed` 记录，请保留 `.folder-tidy-*` 临时目录，直到核对完其中的文件，再为剩余项目重新生成预览。

### MC 统一图标模板

本项目遵循《MC Software Visual Identity System V1.0》，采用 26% 白色品牌区和 74% 功能区：

- `assets/icon.svg`：1024 × 1024 可编辑矢量图，采用规范中的 MC 主标与 File 类型字样。
- `assets/icon.png`：1024 × 1024 PNG 预览与 README 展示图。
- `assets/icon.ico`：包含多种 Windows 图标尺寸，用于窗口和 EXE。

### 从源码运行

要求：Windows、Python 3.10 或更高版本，以及 Python 自带的 tkinter。

在项目根目录执行（PowerShell）：

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python folder_tidy_tool.py
```

`openpyxl` 用于 Excel 读写，`tkinterdnd2` 用于拖拽导入。缺少拖拽组件时仍可运行，但需使用浏览按钮。

### 自行打包 EXE

```powershell
python -m pip install -r requirements.txt PyInstaller
pyinstaller --clean "文件夹整理工具.spec"
```

输出包括 `dist/文件夹整理工具.exe`（图形版）和 `dist/文件夹整理工具-cli.exe`（命令行版）。打包配置已包含窗口图标、EXE 图标和拖拽组件资源。

### 命令行用法

以下示例使用 Release 附件文件名；自行打包时请换成实际 EXE 路径。

```powershell
# 分类整理：文件夹和文件，复制到新目录
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe classify "D:\Demo\classification.xlsx" "D:\Demo\Input" both copy "D:\Demo\Output"

# 按 Excel 重命名子文件夹（原位移动）
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe rename "D:\Demo\rename.xlsx" "D:\Demo\Input" dirs move

# 递归生成目录清单
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe scan "D:\Demo\Input" "D:\Demo\listing.xlsx"

# 同名不同扩展名文件归组
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe group "D:\Demo\Input" full

# 按文件名前 5 位归组，只处理 jpg 和 shp
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe group "D:\Demo\Input" prefix 5 --extensions jpg,shp
```

分类、重命名和归组可加上 `--dry-run`，只列出计划，不创建目录或写入文件。再加 `--json` 可输出供脚本读取的结果。例如 `python folder_tidy_tool.py group "D:\Demo\Input" full --dry-run --json`。

命令退出码为 `0` 时，请查看输出中的跳过项和冲突。运行或报告错误返回 `1`，用法错误返回 `2`。

在终端中请使用带 `-cli.exe` 的命令行版，或运行 `python folder_tidy_tool.py ...`。命令行输出使用 UTF-8。

### 项目结构

```text
folder-tidy-tool/
├── assets/                       # MC 品牌头像、SVG 模板、PNG 和 ICO
├── docs/images/                  # 不含历史路径的界面截图
├── examples/                     # 虚构分类与重命名 Excel 示例
├── folder_tidy_tool.py           # 入口、Excel 规则与 CLI
├── tidy_gui.py                   # 桌面界面
├── tidy_plan.py                  # 操作预览、执行与报告
├── 文件夹整理工具.spec            # PyInstaller 配置
├── requirements.txt
└── README.md
```

### 许可

目前尚未单独指定开源许可证。公开源代码不等同于授予复制、修改或再分发的开源授权。

---

## English

### Overview

Folder Tidy Tool is a Windows desktop app for repetitive file and folder organization:

- **Excel-based classification**: move or copy top-level folders/files into category paths from an Excel workbook.
- **Directory listings**: recursively export folder/file names, relative paths, hierarchy columns, and sizes to Excel.
- **Batch renaming**: apply an old-name-to-new-name Excel mapping to folders or files.
- **File grouping**: group files by full basename or a prefix of N characters, useful for multi-file datasets such as Shapefiles.
- **Drag and drop and remembered paths**: drop items onto path fields and remember recent locations locally.
- **Preview and reports**: classification, renaming, and grouping show source items, destinations, and conflicts before execution. Results include an Excel report and shortcuts to open the report and output folder.

The interface is currently in Simplified Chinese, with full English documentation below. Processing is local; the app does not upload your files.

### Screenshot

The v1.1.0 classification preview shows why each item matched, where it will go, and which items conflict. The screenshot uses sample data and was taken on Linux. See also the [v1.0.5 baseline interface](docs/images/app-screenshot.png).

<p align="center">
  <img src="docs/images/app-preview-v1.1.0.png" alt="Folder Tidy Tool v1.1.0 classification preview" width="900">
</p>

### Download and run

1. Open the **[Releases page](https://github.com/SoulRui/folder-tidy-tool/releases/latest)**.
2. Download **`folder-tidy-tool-v1.1.0-windows-x64.exe`**.
3. Double-click it. Python, Microsoft Excel, and additional runtimes are not required.
4. The portable **64-bit Windows** build includes openpyxl and drag-and-drop resources.
5. Windows SmartScreen may warn about the unsigned executable. Download it from this repository and compare the hash with `SHA256SUMS.txt` from the same release.

```powershell
certutil -hashfile "folder-tidy-tool-v1.1.0-windows-x64.exe" SHA256
```

### Using the four tools

#### 1. Classify with Excel

Choose a classification workbook and input folder, select what to process and how, then check the preview before executing. The tool processes **top-level items** only.

- Header detection scans the first 10 rows and recognizes ID/name columns plus arbitrary numbered hierarchy levels.
- Exact names and explicit plot numbers take priority. Other numeric IDs match complete numbers. Matching ignores dates and standalone years, and ignores trailing duplicate suffixes in file names. Text and mixed IDs support case-insensitive substring matching.
- Empty category paths are skipped. Unmatched items go to `整理失败`; same-name destination conflicts are skipped without overwriting.
- A `整理结果报告_时间戳.xlsx` report records each result and a summary.

Use the fictional [classification-example.xlsx](examples/classification-example.xlsx) for a safe trial:

| ID | Level 1 | Level 2 | Level 3 |
| --- | --- | --- | --- |
| DEMO-001 | 示例项目 | 区域A | 有树 |
| DEMO-002 | 示例项目 | 区域A | 无树 |
| DEMO-003 | 示例项目 | 区域B | 道路 |

For example, a folder named `DEMO-001 field photos` is classified under `示例项目/区域A/有树`.

#### 2. Generate a directory listing

Select a folder to scan, optionally choose a comparison workbook and an output path in the Save As dialog, then generate the report. Top-level folder comparison uses the classification matching rules. The workbook includes names, types, relative paths, depth, hierarchy columns, and sizes in KB. If no output path is provided, `目录清单_时间戳.xlsx` is created in the scanned directory.

#### 3. Rename with Excel

Select a rename workbook and input directory, choose what to process and how, and check the preview before executing.

- The first 10 rows are scanned for old/original and new name headers.
- Without a recognized header, column A is the old name and column B is the new name.
- Files are matched by basename first. Original extensions are preserved when the new name has no extension.
- In-place renaming supports chains, swaps, and case-only changes. The preview flags occupied or duplicate targets. Execution writes a timestamped Excel report.

Try the fictional [rename-example.xlsx](examples/rename-example.xlsx).

#### 4. Group same-named files

Group top-level files by full basename (`name.shp`, `name.shx`, and `name.dbf` go into `name`) or by the first N characters. An optional extension filter such as `jpg,shp` limits the processed files. Preview the destinations before moving files. The operation skips destination conflicts and writes an Excel report.

### Excel support and safety

- Use `.xlsx` or `.xlsm`. Save legacy `.xls` files as `.xlsx` first.
- Move and in-place rename operations change the source directory. Back up important data or start with copy mode. Consult the operation journal if a batch stops partway.
- Copy mode requires an output directory outside the source directory.
- Recent paths are stored only in `%APPDATA%/文件夹整理工具/config.json`.
- Both included workbooks contain fictional demonstration data.

If a batch stops partway, find its `文件整理操作记录_*.jsonl` in the output directory. Use the `source`, `destination`, and `temporary` fields to check where each item is. If the journal has no `completed` entry, keep any `.folder-tidy-*` directories until you have checked their contents, then generate a new preview for the remaining items.

### Reusable MC icon

This project follows MC Software Visual Identity System V1.0. `assets/icon.svg` is the editable 1024 × 1024 vector with the canonical MC mark, File type label, and folder organization artwork. The corresponding PNG is the preview, and the ICO provides multiple Windows icon sizes.

### Run from source

Requirements: Windows, Python 3.10 or later, and tkinter.

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python folder_tidy_tool.py
```

openpyxl handles Excel files, and tkinterdnd2 enables drag and drop. Without the optional drag-and-drop package, the GUI still runs with browse buttons.

### Build the executable

```powershell
python -m pip install -r requirements.txt PyInstaller
pyinstaller --clean "文件夹整理工具.spec"
```

The build produces `dist/文件夹整理工具.exe` (GUI) and `dist/文件夹整理工具-cli.exe` (command line). The spec includes window and executable icons and drag-and-drop resources.

### Command line

The examples below use the release asset name. Replace it with your actual executable path if you build it yourself.

```powershell
# Classify folders and files into a separate output directory
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe classify "D:\Demo\classification.xlsx" "D:\Demo\Input" both copy "D:\Demo\Output"

# Rename folders in place
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe rename "D:\Demo\rename.xlsx" "D:\Demo\Input" dirs move

# Export a recursive directory listing
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe scan "D:\Demo\Input" "D:\Demo\listing.xlsx"

# Group by complete basename
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe group "D:\Demo\Input" full

# Group by a five-character prefix and filter extensions
.\folder-tidy-tool-v1.1.0-windows-x64-cli.exe group "D:\Demo\Input" prefix 5 --extensions jpg,shp
```

Add `--dry-run` to classify, rename, or group to preview file operations without writing files or creating directories. Add `--json` for machine-readable output, for example `python folder_tidy_tool.py group "D:\Demo\Input" full --dry-run --json`.

Exit code `0` can include skipped items or destination conflicts. Check the command output for details. Input, execution, or report errors return `1`, and argument errors return `2`.

Use the `-cli.exe` executable or `python folder_tidy_tool.py ...` from a terminal. Command output is encoded as UTF-8.

### Project layout

```text
folder-tidy-tool/
├── assets/                       # MC avatar, SVG template, PNG, and ICO
├── docs/images/                  # Screenshot with no remembered private paths
├── examples/                     # Fictional classification and rename workbooks
├── folder_tidy_tool.py           # Entry point, Excel rules, and CLI
├── tidy_gui.py                   # Desktop interface
├── tidy_plan.py                  # Plans, execution, and reports
├── 文件夹整理工具.spec            # PyInstaller configuration
├── requirements.txt
└── README.md
```

### License

No separate open-source license has been specified yet. Making the source public does not, by itself, grant open-source rights to copy, modify, or redistribute it.
