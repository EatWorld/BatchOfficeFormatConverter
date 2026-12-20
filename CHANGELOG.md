# Changelog

## v2.1.1 (P0 原件安全保护与稳定性修复)

### 原件安全与并发保护
- 新增共享安全模块 `office_safety.py`，统一处理扫描过滤、临时目录发布、OOXML 校验、归档相对路径与原件处理。
- 修复 `office_converter_gui-V2.1.py`、`office_converter_gui.py`、`office_converter.py` 在目标文件已存在（跳过）时仍移动或删除原件的严重缺陷。
- 默认策略调整为**保留原件**；归档需用户显式勾选，覆盖/删除模式需显式二次确认且仅在本次成功转换、校验并发布后生效。
- 输出先写入目标同卷独立临时目录（`.bofc_tmp_*`），关闭文档后校验 ZIP 完整性、`[Content_Types].xml` 及关键 XML 部件，再通过同卷 `os.rename` 无覆盖发布；遇到并发冲突时保留原件与新目标并单独统计。
- 归档保留相对目录结构，避免不同子目录同名文件冲突；禁止归档根目录与输入根目录相同；修复自定义归档目录为输入目录上级目录时误排除全部输入文件的问题。
- 跨磁盘归档（`EXDEV`）补充 SHA-256 完整性校验与失败清理恢复逻辑。

### 取消任务、配置快照与 GUI 稳定性
- 引入 `threading.Event` 与 5 处取消检查点，确保保存过程中或发布成功后收到取消指令时，不再移动或删除原件，并清理临时目录。
- 新增不可变任务配置快照 `ConversionConfig`，运行期间禁用配置控件与语言菜单，不再重新读取界面变量决定是否删除原件。
- 后台线程改为通过消息队列与主线程 `after()` 调度更新界面。
- 修复转换期间切换语言导致控件重建与 `TclError` 的问题；修复英文底部面板缺少 `status_label` 及进度条未绑定变量的问题。
- 新增防重复启动保护 `is_task_running()`，覆盖任务运行中与停止清理中状态。
- 新增非阻塞安全退出 `on_closing()` / `_poll_close_when_idle()`，并在窗口销毁前取消未执行的 `after()` 定时任务。

### Office/WPS 实例隔离
- 新增 `create_isolated_office_app` / `safe_quit_office_app`：优先使用 `DispatchEx` 创建独立实例，并保守核查可见性与打开文档数；仅确认由本次任务独享创建且退出时无打开文档的实例才调用 `Quit`，避免误关用户正在使用的 WPS/Office 会话。

### 启动修复与测试
- 修复 `启动GUI转换工具.bat` 指向不存在的 `run_gui.py` 的问题，改为带引号调用 `office_converter_gui-V2.1.py`（支持含空格和中文路径）。
- 更新 `README.md` 真实入口与默认原件策略说明，新增 `.gitignore`（忽略 `__pycache__/` 与 `*.pyc`）。
- 新增 P0 回归测试套件：`tests/test_p0_safety.py`、`tests/test_p0_gui_tk.py`、`tests/test_p0_com_isolation.py`。
