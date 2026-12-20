# Office 旧格式批量转换工具 / Batch Office Format Converter

[中文](#中文说明) | [English](#english)

---

## 中文说明

### 简介
本工具提供基于 Python + Tkinter 的图形界面（GUI）与命令行工具（CLI），用于将指定目录及其子目录下的旧版 Microsoft Office 文件（`.doc`、`.xls`）批量转换为现代格式（`.docx`、`.xlsx`）。支持中英文双语界面、实时进度监控与原件安全保护。

**当前版本**：`v2.3.0`（原件安全保护 + 可选本地 Markdown 导出 + 可选 LibreOffice 扩展后端）

### 核心特性（v2.1.1）
- **原件安全第一**：
  - 默认**保留原件**，不再自动移动或删除原始文件。
  - 目标文件已存在时严格跳过，绝不移动或删除原件。
  - 仅在本次成功转换、关闭文档、通过 OOXML/ZIP 完整性校验并无覆盖发布后，才允许按用户显式选择执行归档或删除。
  - 归档保留相对目录结构（如 `甲/合同.doc`、`乙/合同.doc` 不会相互冲突），禁止归档目录与输入目录相同。
  - 删除（原“覆盖”）模式须经用户显式二次确认。
- **取消与稳定性**：
  - 基于 `threading.Event` 的多检查点取消保护；保存过程中或发布成功后取消，不再执行后续原件处理，自动清理临时目录。
  - 不可变任务配置快照：运行期间禁用配置控件与语言菜单，防止中途误改模式或触发 `TclError`。
  - 非阻塞安全退出：关闭窗口时先确认，再等待后台线程清理完成后销毁窗口。
- **Office/WPS 实例隔离**：
  - 优先使用 `DispatchEx` 创建独立 COM 实例。
  - 若无法确认实例为本次任务独享，立即停止转换并提示保存关闭已打开的 Office/WPS 后重试，绝不触碰或关闭用户原有会话。
- **双语界面与时间戳保留**：
  - 支持中文 / English 界面切换（默认中文）。
  - 可选保留原文件创建、访问与修改时间。

### 运行方式
```bash
# 安装依赖
pip install pywin32

# 推荐：运行 v2.1.1 GUI 主程序（支持带空格和中文路径）
python office_converter_gui-V2.1.py
# 或双击 Windows 批处理启动器
启动GUI转换工具.bat

# 兼容旧版 GUI（v2.0）
python office_converter_gui.py

# 命令行版本（默认保留原件）
python office_converter.py --dir "你的目录"
# 显式开启归档（保留相对目录）
python office_converter.py --dir "你的目录" --archive
# 可选：导出本地 Markdown（需 pip install "markitdown[docx,xls,xlsx]"）
python office_converter.py --dir "你的目录" --markdown
# 仅导出 Markdown（不移动原件、不发布新 Office 文件）
python office_converter.py --dir "你的目录" --markdown-only

# 可选（实验性）：使用系统安装的 LibreOffice 转换 .wps/.et/.dps/.ppt
python office_converter.py --dir "你的目录" --engine libreoffice
# 显式指定 soffice 路径
python office_converter.py --dir "你的目录" --engine libreoffice --soffice "C:\Program Files\LibreOffice\program\soffice.exe"

# 查看版本
python office_converter.py --version
```

### 测试
```bash
# 自动化回归测试（使用临时目录与模拟 COM，不接触真实文档）
python -m unittest discover -s tests -p "test_p0_*.py" -v

# 手动实机转换验证（请先关闭所有已打开的 WPS/Office 窗口）
python tests/manual_live_conversion_test.py
```

### 文件结构
```text
BatchOfficeFormatConverter/
├── office_converter_gui-V2.1.py      # GUI 主程序（推荐）
├── office_converter_gui.py           # GUI 兼容旧版（v2.0）
├── office_converter.py               # 命令行版本
├── office_safety.py                  # 共享安全保护、扫描、临时发布、归档与 COM 隔离模块
├── tests/
│   ├── test_p0_safety.py             # 原件安全、取消与配置快照测试
│   ├── test_p0_gui_tk.py             # 真实 Tkinter 交互回归测试
│   ├── test_p0_com_isolation.py      # COM 实例隔离与共享实例零调用测试
│   └── manual_live_conversion_test.py # 独立手动实机验证脚本
├── 启动GUI转换工具.bat               # Windows 启动脚本
├── CHANGELOG.md                      # 中英双语更新日志
└── README.md                         # 说明文档
```

---

## English

### Overview
A lightweight Windows desktop utility (Python + Tkinter GUI and CLI) that recursively converts legacy Microsoft Office files (`.doc`, `.xls`) into modern Open XML formats (`.docx`, `.xlsx`). It supports bilingual UI (Chinese default / English), real-time progress tracking, and strict original-file safety guarantees.

**Current version**: `v2.3.0` (Original Safety + Optional Local Markdown Export + Optional LibreOffice Backend)

### Key Features (v2.1.1)
- **Original File Safety First**:
  - Defaults to **keeping original files** untouched (no automatic move or delete).
  - Strictly skips when target already exists — never moves or deletes originals on skip, failure, conflict, or cancellation.
  - Converts into an isolated same-volume temporary directory (`.bofc_tmp_*`), validates ZIP integrity, `[Content_Types].xml`, and required XML parts (`word/document.xml` / `xl/workbook.xml`), and publishes atomically without overwriting existing targets.
  - Archives preserve relative directory structure (e.g., `A/contract.doc` and `B/contract.doc` never collide). Archive root cannot equal source root.
  - Cross-volume archiving verifies both file size and SHA-256 before removing source.
  - Delete mode (overwrite) requires explicit confirmation before starting.
- **Cancellation & UI Stability**:
  - Multi-checkpoint `threading.Event` cancellation prevents original deletion/archiving after stop and cleans up staging directories.
  - Immutable per-run configuration snapshot prevents UI changes from altering an active job; config controls and the Language menu are disabled while running.
  - Non-blocking safe window close waits for background cleanup without freezing the UI thread.
  - All pending Tkinter `after()` timers are cancelled before window destruction.
- **Office / WPS Instance Isolation**:
  - Prefers `DispatchEx` to create an isolated COM instance.
  - If ownership cannot be confirmed (visible window, open documents, or fallback to `Dispatch`), conversion stops immediately with a bilingual prompt — never calling `Open`, `SaveAs`, `Close`, or `Quit` on a user's running session.

### Usage
```bash
# Install dependency
pip install pywin32

# Recommended: launch GUI v2.1.1 (safe with spaces and Unicode paths)
python office_converter_gui-V2.1.py
# Or double-click the Windows launcher
启动GUI转换工具.bat

# Legacy GUI (v2.0)
python office_converter_gui.py

# CLI (keeps originals by default)
python office_converter.py --dir "your/folder"
# Explicitly archive originals while preserving relative paths
python office_converter.py --dir "your/folder" --archive
# Show version
python office_converter.py --version
```

### Testing
```bash
# Automated regression suite (synthetic samples + fake COM, touches no user files)
python -m unittest discover -s tests -p "test_p0_*.py" -v

# Standalone live conversion verification (close all running Office/WPS windows first)
python tests/manual_live_conversion_test.py
```

### License Notice
Please refer to the repository commit history and author statement before redistributing. Upstream dependencies (`pywin32`, etc.) retain their respective licenses.
