# Office 旧格式批量转换工具 / Batch Office Format Converter

[中文说明](#中文说明) | [English](#english)

[![Latest Release](https://img.shields.io/badge/release-v2.3.1-blue)](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/tag/v2.3.1)

> **直接下载新版程序（无需安装 Python，按需选一个即可）**：
> - **Windows 64 位轻量版（约 14.5 MB，推荐日常使用）**：[下载 `OfficeConverter_v2.3.1.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1.exe) —— 批量转 `.doc` / `.xls`，内置「检测/安装 LibreOffice」按钮。
> - **Windows 64 位完整 Markdown 版（约 62.8 MB，开箱即用）**：[下载 `OfficeConverter_v2.3.1_Full_Markdown.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1_Full_Markdown.exe) —— 内置微软 MarkItDown，双击即可离线导出 Markdown，不用装任何依赖。
> - **Windows 32 位轻量版（约 9.8 MB，兼容 32 位老电脑）**：[下载 `OfficeConverter_v2.3.1_win32.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1_win32.exe) —— 批量转 `.doc` / `.xls`（32 位不含内置 Markdown，因 `onnxruntime` 官方仅支持 64 位）。

---

## 中文说明

### 这个工具是干什么的？
一个轻量、离线、本地运行的 Windows 批量办公文档转换工具。帮你把一个文件夹（包括所有子文件夹）里的老格式文档批量转成新格式，**默认绝不动、不删、不覆盖你的原件**，放心反复运行。

### 全部功能一览

| 功能模块 | 具体说明 | 所在入口 | 状态 |
|---|---|---|---|
| **DOC → DOCX / XLS → XLSX 批量转换** | 递归扫描子目录，自动跳过 `~$` 临时文件、归档目录和已存在的同名目标；支持 Microsoft Office 与 WPS（COM 接口）。 | GUI / CLI / EXE | 已实测（WPS 环境） |
| **原件安全保护** | **默认保留原件**；目标已存在、保存异常、校验失败、并发冲突、点击取消时绝不移动或删除原件；归档保留相对目录结构（不同子目录同名文件不会互相覆盖）；跨盘归档校验 SHA-256。 | GUI / CLI / EXE | 自动化回归已通过 |
| **输出完整性校验** | 先写入目标同卷独立临时目录（`.bofc_tmp_*`），关闭文档后校验非空、ZIP 完整、`[Content_Types].xml` 及关键 XML 部件，再无覆盖发布。 | GUI / CLI / EXE | 自动化回归已通过 |
| **取消保护与防卡死** | 点击“停止转换”后立即触发多检查点取消，不再处理后续原件并清理临时目录；运行期间锁定配置和语言菜单；关闭窗口时非阻塞等待清理完毕。 | GUI / EXE | 真实 Tkinter 测试已通过 |
| **Office / WPS 实例隔离** | 优先用 `DispatchEx` 创建独立实例；若检测到已有打开的办公软件或无法确认独享，立即停止并提示保存关闭后重试，**绝不关闭你正在编辑的文档**。 | GUI / CLI / EXE | 已实测（WPS 常驻环境） |
| **保留原始时间戳** | 可选将原文件的创建、访问、修改时间同步到转换后的新文件。 | GUI / CLI / EXE | 已实测（WPS 环境） |
| **中英双语界面** | 菜单栏可随时切换「中文 / English」（默认中文），实时显示进度条、统计数字（可转换/已转换/跳过/冲突/错误/归档失败）和可保存的日志。 | GUI / EXE | 自动化回归已通过 |
| **本地 Markdown 批量导出（v2.2.0）** | 可选调用微软 **MarkItDown**（纯本地离线、禁用外部插件），导出 `Markdown/子目录/合同.doc.md` 避免同名冲突；自动生成 JSON/CSV 导出清单；空文本标记为“待检查”。 | GUI 勾选 / CLI `--markdown`、`--markdown-only` | 已实测（合成 DOCX/XLSX） |
| **LibreOffice 后端扩展（v2.3.0 / v2.3.1）** | 可选调用系统安装的 LibreOffice（`soffice`），将 `.doc`/`.wps` → `.docx`，`.xls`/`.et` → `.xlsx`，`.ppt`/`.dps` → `.pptx`；GUI 内置「检测/安装 LibreOffice」按钮（走 Windows `winget` 一键安装）。 | GUI 按钮 / CLI `--engine libreoffice` | 实验性（模拟测试通过，未实机测 LibreOffice） |

### 快速使用

#### 1. 普通用户（推荐，直接双击）
1. 按需下载 [轻量版 `OfficeConverter_v2.3.1.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1.exe) 或 [完整 Markdown 版 `OfficeConverter_v2.3.1_Full_Markdown.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1_Full_Markdown.exe) 并双击打开。
2. 点击 **浏览** 选择要转换的文件夹。
3. 默认选项即可安全转换（保留原件、保留时间戳）。
   - 如需把原件移到「旧格式文件」备份文件夹，勾选对应选项。
   - 如需转换后删除原件，勾选后启动前会弹出二次确认（含宏文档转换可能丢失宏，删除不可撤销）。
4. 点击 **开始转换**；随时可点击 **停止转换**。

#### 2. 使用 Python 源码运行
```bash
# 基础依赖
pip install pywin32

# 启动 v2.3 GUI 主程序（支持含空格和中文路径）
python office_converter_gui-V2.1.py
# 或直接双击
启动GUI转换工具.bat

# 启动旧版 v2.0 兼容 GUI
python office_converter_gui.py
```

#### 3. 命令行（CLI）常用示例
```bash
# 查看版本号
python office_converter.py --version

# 默认转换（保留原件）
python office_converter.py --dir "你的目录"

# 转换并按相对目录归档原件
python office_converter.py --dir "你的目录" --archive

# 【v2.2】导出本地 Markdown（需先安装可选依赖）
pip install "markitdown[docx,xls,xlsx]"
# 升级 Office 格式同时导出 Markdown
python office_converter.py --dir "你的目录" --markdown
# 仅导出 Markdown（不移动原件、不生成新 Office 文件）
python office_converter.py --dir "你的目录" --markdown-only

# 【v2.3 实验性】用 LibreOffice 转换 .wps / .et / .dps / .ppt
python office_converter.py --dir "你的目录" --engine libreoffice
# 如果未加入 PATH，可显式指定路径
python office_converter.py --dir "你的目录" --engine libreoffice --soffice "C:\Program Files\LibreOffice\program\soffice.exe"
```

### 版本历史与下载
- **[v2.3.1](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/tag/v2.3.1)**（最新）：提供轻量版 + 完整 Markdown 版双 EXE 下载包；GUI 新增「检测/安装 LibreOffice」一键按钮。
- **[v2.3.0](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/tag/v2.3.0)**：新增可选 LibreOffice 后端（支持 `.wps`/`.et`/`.dps`/`.ppt`），汇总 `v2.1.1` + `v2.2.0` 全部功能。
- **[v2.2.0](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/tag/v2.2.0)**：新增基于微软 MarkItDown 的可选本地 Markdown 批量导出与清单。
- **`v2.1.1`**（Tag）：原件安全保护、多点取消、语言切换修复、COM 实例隔离。
- 详细变更记录见 [CHANGELOG.md](CHANGELOG.md)。

### 已知限制与注意事项
- **Markdown 不能替代原件**：实测 `markitdown 0.1.10` + `pandas 2.2.3` 导出表格时，纯数字前导零（如 `001`）可能被转为 `1`；空文档或纯图片扫描件会被标记为 `needs_review`（待检查）。
- **LibreOffice 后端为实验性**：本机尚未安装 LibreOffice，当前通过 8 项模拟测试验证流程；正式批量使用前建议先用副本测试。
- **Microsoft Office 实机验证**：当前真实转换在 WPS 后台常驻环境通过；Microsoft Office 环境欢迎反馈实测结果。
- **宏文档风险**：转换后的 `.docx`/`.xlsx` 不保留 VBA 宏，重要含宏文件请保留原件。
- **EXE 版本选择**：`OfficeConverter_v2.3.1.exe`（轻量版，约 14.5 MB）不含 `markitdown`；需要双击直接导出 Markdown 请下载 `OfficeConverter_v2.3.1_Full_Markdown.exe`（约 62.8 MB）。

### 自动化测试
```bash
# 运行全部 53 项自动化测试（使用临时目录和模拟对象，不接触真实文档）
python -m unittest discover -s tests -p "test_*.py" -v

# 手动实机 DOC/XLS 转换验证（请先保存并关闭已打开的 Office/WPS）
python tests/manual_live_conversion_test.py
```

---

## English

### Overview
A lightweight, offline Windows utility (Tkinter GUI, CLI, and standalone EXE) for batch-converting legacy Office files (`.doc`, `.xls`) into modern Open XML formats (`.docx`, `.xlsx`). It **keeps original files untouched by default**, prevents overwriting existing targets, and is safe to re-run on the same folder.

### Features at a Glance

| Feature | Description | Entry | Status |
|---|---|---|---|
| **DOC → DOCX / XLS → XLSX** | Recursively scans subfolders; skips `~$` temp files, archive dirs, and existing targets. Works with Microsoft Office and WPS COM. | GUI / CLI / EXE | Live-tested (WPS) |
| **Original File Safety** | Keeps originals by default. Never moves or deletes originals on skip, failure, conflict, or cancel. Archives preserve relative paths; cross-volume moves verify SHA-256. | GUI / CLI / EXE | Automated tests passing |
| **Output Integrity Check** | Writes to an isolated same-volume staging directory (`.bofc_tmp_*`), validates ZIP integrity, `[Content_Types].xml`, and core XML parts, then publishes atomically without overwriting. | GUI / CLI / EXE | Automated tests passing |
| **Cancellation & Stability** | Multi-checkpoint `threading.Event` cancel; locks config & Language menu while running; non-blocking safe close with `after_cancel()` timer cleanup. | GUI / EXE | Real Tkinter tests passing |
| **Office / WPS Isolation** | Prefers `DispatchEx`. If instance exclusivity cannot be confirmed, immediately aborts that format pass without calling `Open`/`SaveAs`/`Close`/`Quit` on user sessions. | GUI / CLI / EXE | Live-tested (WPS running) |
| **Preserve Timestamps** | Optionally copies creation, access, and modification timestamps from source files to outputs. | GUI / CLI / EXE | Live-tested (WPS) |
| **Bilingual UI** | Switch between Chinese (default) and English; shows progress bar, detailed counters, and saveable logs. | GUI / EXE | Automated tests passing |
| **Local Markdown Export (v2.2.0)** | Optional offline export via Microsoft **MarkItDown** (`enable_plugins=False`). Keeps full original filenames (e.g., `Markdown/A/contract.doc.md`), writes JSON/CSV manifests, flags empty text as `needs_review`. | GUI checkbox / CLI `--markdown`, `--markdown-only` | Live-tested (synthetic DOCX/XLSX) |
| **LibreOffice Backend (v2.3.0)** | Optional `soffice` backend supporting `.doc`/`.wps` → `.docx`, `.xls`/`.et` → `.xlsx`, `.ppt`/`.dps` → `.pptx` with isolated `UserInstallation` and timeout cleanup. | CLI `--engine libreoffice` | Experimental (mock-tested) |

### Quick Start
- **Standalone EXEs (no Python required)**:
  - 64-bit Lite (~14.5 MB): [`OfficeConverter_v2.3.1.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1.exe)
  - 64-bit Full Markdown (~62.8 MB, bundles MarkItDown): [`OfficeConverter_v2.3.1_Full_Markdown.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1_Full_Markdown.exe)
  - 32-bit Lite (~9.8 MB): [`OfficeConverter_v2.3.1_win32.exe`](https://github.com/EatWorld/BatchOfficeFormatConverter/releases/download/v2.3.1/OfficeConverter_v2.3.1_win32.exe)
- **From source**:
  ```bash
  pip install pywin32
  python office_converter_gui-V2.1.py
  # Optional Markdown export
  pip install "markitdown[docx,xls,xlsx]"
  python office_converter.py --dir "your/folder" --markdown
  # Optional LibreOffice backend (experimental)
  python office_converter.py --dir "your/folder" --engine libreoffice
  ```

### Known Limitations
- **Markdown cannot replace originals**: `markitdown 0.1.10` + `pandas 2.2.3` may normalize leading zeros in spreadsheet cells (e.g., `001` → `1`). Empty/image-only files are marked `needs_review`.
- **LibreOffice backend is experimental** until verified with a real LibreOffice installation.
- **Standalone EXE excludes optional `markitdown` stack** to stay lightweight (~14.5 MB). Use Python source for Markdown export.
- See [CHANGELOG.md](CHANGELOG.md) for full release notes.
