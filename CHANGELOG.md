# 更新日志 / Changelog

## v2.3.1 — 双版本 EXE（含内置 Markdown 版）与一键检测/安装 LibreOffice / Dual EXEs & LibreOffice Installer Button

### 中文说明
- 提供两个免安装单文件下载包，彻底免去手动配置 Python 依赖：
  - **`OfficeConverter_v2.3.1.exe`**（轻量版，约 14.5 MB）：只转 `.doc`/`.xls` 直接双击用。
  - **`OfficeConverter_v2.3.1_Full_Markdown.exe`**（完整版，内置微软 MarkItDown）：双击即可离线批量导出 Markdown，无需安装 Python 或任何依赖。
- GUI 界面新增 **「检测/安装 LibreOffice」**（English: `Check/Install LibreOffice`）按钮：
  - 已安装时显示 `soffice` 路径及用法提示；
  - 未安装时引导通过 Windows 自带 `winget` 一键自动下载安装（若系统无 `winget` 则打开官方下载页）。
- 关于弹窗版本号同步更新为 `2.3.1`。

### English
- Dual standalone EXE releases for zero-setup usage:
  - **`OfficeConverter_v2.3.1.exe`** (Lite, ~14.5 MB): lightweight `.doc`/`.xls` converter.
  - **`OfficeConverter_v2.3.1_Full_Markdown.exe`** (Full, bundles Microsoft MarkItDown): offline Markdown export out of the box with no Python setup.
- Added **Check/Install LibreOffice** button in both Chinese and English GUIs: shows detected `soffice` path if installed, or offers one-click installation via Windows `winget` (falls back to official download page if `winget` is unavailable).
- Updated About dialog version to `2.3.1`.

---

## v2.3.0 — 可选 LibreOffice 后端（支持 WPS/ET/DPS/PPT）/ Optional LibreOffice Backend

### 中文说明
- 新增 `libreoffice_backend.py`，参考 MIT 许可的 `AndersonBY/wps2office` 调用模式，支持系统已安装的 LibreOffice（`soffice`）。
- 过滤器映射：`.doc`/`.wps` → `.docx`，`.xls`/`.et` → `.xlsx`，`.ppt`/`.dps` → `.pptx`。
- 参数列表启动（无 shell 拼接），每次转换使用独立临时 `UserInstallation`（`Path.as_uri()` 兼容中文和空格路径），默认 `180` 秒超时，超时或取消仅终止本任务子进程，绝不关闭用户已有 Office/WPS。
- 复用 `office_safety.py`：先落同卷临时目录、校验 ZIP 及关键 XML 部件（含 `ppt/presentation.xml`），再无覆盖原子发布与原件保护。
- CLI 新增 `--engine {office,libreoffice}` 与 `--soffice PATH`（默认仍为 `office` COM 引擎，保持轻量不改变原有行为）。
- **验证状态**：已通过全部 53 项自动化测试（含 8 项模拟 `soffice` 测试）；由于当前环境未安装 LibreOffice，真实 `soffice` 转换保持**实验性（未实测）**状态，安装后即可直接使用。

### English
- Added `libreoffice_backend.py` (referencing the MIT-licensed `AndersonBY/wps2office` invocation pattern) to support system-installed LibreOffice (`soffice`).
- Filter mappings: `.doc`/`.wps` → `.docx`, `.xls`/`.et` → `.xlsx`, `.ppt`/`.dps` → `.pptx`.
- Launches with an argument list (no shell string), isolated per-task `UserInstallation` via `Path.as_uri()`, 180s default timeout, and kills only its own subprocess on timeout/cancel without touching user Office/WPS processes.
- Reuses `office_safety.py` for same-volume staging, OOXML ZIP validation (including `ppt/presentation.xml`), non-overwriting publish, and original-file safety.
- Added CLI flags `--engine {office,libreoffice}` and `--soffice PATH` (default remains `office` COM).
- **Verification status**: 53/53 automated tests pass (including 8 mocked `soffice` tests). Live LibreOffice conversion is marked **experimental (not live-tested)** until LibreOffice is installed.

---

## v2.2.0 — 可选本地 Markdown 批量导出 / Optional Local Markdown Export

### 中文说明
- 新增 `markdown_exporter.py`，通过公开 API 调用微软 **MarkItDown**（`MarkItDown(enable_plugins=False).convert_local(str(path)).text_content`），纯本地离线运行、不启用外部插件。
- 惰性导入可选依赖 `markitdown[docx,xls,xlsx]`：普通 Office 格式转换零额外依赖，未安装时给出明确安装提示且不影响基础功能。
- 导出路径保留完整原文件名（例如 `Markdown/甲/合同.doc.md`、`Markdown/甲/合同.xls.md`），避免同名不同扩展名冲突；已存在目标严格跳过不覆盖。
- CLI 新增 `--markdown`、`--markdown-only`、`--markdown-dir`；主 GUI 新增默认关闭的「同时导出 Markdown（可选）」复选框并纳入不可变任务配置快照。
- 导出结束后生成 `markdown_manifest.json` 与 `markdown_manifest.csv` 清单，记录相对路径、引擎、Office 状态、Markdown 状态、原件状态、字符数、输出路径及错误原因；空文本（含 `markitdown 0.1.10` 对空 DOCX 返回的 `"b''"`）标记为 `needs_review`（待检查）。
- **已知限制**：实测 `markitdown 0.1.10` + `pandas 2.2.3` 导出 Excel 时，纯数字前导零（如 `001`）可能被转为 `1`；Markdown 仅供检索/阅读，不可替代原件。

### English
- Added `markdown_exporter.py` calling Microsoft **MarkItDown** public API (`MarkItDown(enable_plugins=False).convert_local(str(path)).text_content`) strictly offline with plugins disabled.
- Lazy-imports optional dependency `markitdown[docx,xls,xlsx]`: normal Office conversion requires zero extra packages and reports a clear install hint when missing.
- Preserves full original filenames (e.g., `Markdown/A/contract.doc.md`, `Markdown/A/contract.xls.md`) to prevent collisions; never overwrites existing Markdown files.
- Added CLI flags `--markdown`, `--markdown-only`, `--markdown-dir`, and a default-OFF GUI checkbox `Also Export Markdown (Optional)` wired into `ConversionConfig`.
- Generates `markdown_manifest.json` and `markdown_manifest.csv` manifests; marks empty text (including the literal `"b''"` returned by `markitdown 0.1.10` for empty DOCX) as `needs_review`.
- **Known limitation**: under `markitdown 0.1.10` + `pandas 2.2.3`, leading zeros in spreadsheet cells (e.g., `001`) may be normalized to `1`; Markdown is for reading/search only and cannot replace originals.

---

## v2.1.1 — P0 原件安全保护与稳定性修复 / Original Safety & Stability

### 中文说明

#### 原件安全与并发保护
- 新增共享安全模块 `office_safety.py`，统一处理扫描过滤、临时目录发布、OOXML 校验、相对路径归档与原件处理。
- 修复 `office_converter_gui-V2.1.py`、`office_converter_gui.py`、`office_converter.py` 在目标已存在（跳过）时仍移动或删除原件的缺陷。
- 默认策略调整为**保留原件**；归档需显式勾选，覆盖/删除模式需显式二次确认且仅在本次成功转换、校验并发布后生效。
- 输出先写入目标同卷独立临时目录（`.bofc_tmp_*`），关闭文档后校验 ZIP 完整性、`[Content_Types].xml` 及关键 XML 部件，再通过同卷 `os.rename` 无覆盖发布。
- 归档保留相对目录结构；禁止归档根目录与输入根目录相同；修复自定义归档目录为输入目录上级目录时误排除输入文件的问题。
- 跨磁盘归档（`EXDEV`）补充 SHA-256 校验与失败清理恢复逻辑。

#### 取消任务、配置快照与 GUI 稳定性
- 引入 `threading.Event` 与多处取消检查点，确保保存过程中或发布成功后取消不再移动/删除原件，并清理临时目录。
- 引入不可变任务配置快照 `ConversionConfig`，运行期间禁用配置控件与语言菜单，后台线程通过队列与主线程 `after()` 更新界面。
- 修复转换期间切换语言导致控件重建与 `TclError` 的问题；修复英文底部面板缺少 `status_label` 及进度条未绑定变量的问题。
- 新增防重复启动保护 `is_task_running()`，以及非阻塞安全退出 `on_closing()` / `_poll_close_when_idle()`，窗口销毁前取消未执行的 `after()` 定时任务。

#### Office/WPS 实例隔离
- 新增 `create_isolated_office_app` / `safe_quit_office_app`：优先使用 `DispatchEx` 创建独立实例；若无法确认实例为本次任务独享，立即停止该类型转换，绝不对共享实例调用 `Open` / `SaveAs` / `Close` / `Quit` 或修改属性。
- 无可转换文件时不创建 COM 实例。

#### 启动修复与测试
- 修复 `启动GUI转换工具.bat` 指向不存在的 `run_gui.py` 的问题，改为带引号调用 `office_converter_gui-V2.1.py`。
- 新增 38 项自动化回归测试与独立实机验证脚本 `tests/manual_live_conversion_test.py`。

---

### English

#### Original File Safety & Concurrency
- Added shared safety module `office_safety.py` for scanning, staging, OOXML validation, relative-path archiving, and original-file handling.
- Fixed the defect across `office_converter_gui-V2.1.py`, `office_converter_gui.py`, and `office_converter.py` where originals were moved or deleted when skipping an existing target.
- Changed default handling to **keep originals**; archiving is opt-in and delete/overwrite mode requires explicit confirmation and only runs after a fresh, verified publish.
- Outputs are written to a same-volume staging directory (`.bofc_tmp_*`), verified for ZIP integrity, `[Content_Types].xml`, and core XML parts, then published atomically via non-overwriting `os.rename`.
- Preserves relative directory paths during archiving; rejects archive root equal to source root; fixes parent archive directories excluding source files.
- Added SHA-256 verification and cleanup-on-failure for cross-volume (`EXDEV`) archiving.

#### Cancellation, Snapshots & GUI Stability
- Added `threading.Event` with multi-point cancellation checks so cancelling during save or after publish never moves or deletes originals and always removes staging directories.
- Added immutable `ConversionConfig` snapshot; disables config controls and Language menu during runs; routes all UI updates through thread-safe queues and main-thread `after()`.
- Fixed language switching recreating widgets mid-run (`TclError`); fixed missing `status_label` and unbound `progress_bar` variable in the English bottom panel.
- Added `is_task_running()` re-entry guard, non-blocking safe close (`on_closing()` / `_poll_close_when_idle()`), and `after_cancel()` cleanup before window destruction.

#### Office / WPS Instance Isolation
- Added `create_isolated_office_app` / `safe_quit_office_app`: prefers `DispatchEx`; if exclusivity cannot be confirmed, immediately aborts that format pass without modifying properties or calling `Open` / `SaveAs` / `Close` / `Quit` on the shared instance.
- Skips COM creation entirely when there are no convertible files.

#### Launcher & Tests
- Fixed `启动GUI转换工具.bat` to invoke quoted `office_converter_gui-V2.1.py` instead of missing `run_gui.py`.
- Added 38 automated regression tests and standalone live verification script `tests/manual_live_conversion_test.py`.
