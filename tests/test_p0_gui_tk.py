# -*- coding: utf-8 -*-
"""P0 真实 Tkinter 控件交互回归测试。

覆盖两个 GUI 入口（office_converter_gui-V2.1.py 与 office_converter_gui.py）：
- 空闲状态中英文反复切换后控件引用有效
- 切换语言后启动转换
- 转换期间尝试切换语言（不得重建控件或破坏任务状态）
- 转换期间重复点击开始（防重入保护）
- 停止过程中尝试重新启动（后台线程尚未退出时禁止重启）
- 点击停止后配置控件恢复
- 转换期间关闭窗口（取消确认继续任务；确认后非阻塞等待后台清理完成）
"""

import importlib.util
import os
import shutil
import sys
import tempfile
import threading
import tkinter as tk
import types
import unittest
import zipfile
from unittest import mock

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)


def _make_valid_ooxml(path, kind="doc"):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    main_part = "word/document.xml" if kind == "doc" else "xl/workbook.xml"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types/>')
        zf.writestr(main_part, '<?xml version="1.0" encoding="UTF-8"?><root/>')


def _build_fake_win32_modules(save_hook=None):
    class FakeComError(Exception):
        def __init__(self, msg="fake com error", hresult=0):
            super().__init__(msg)
            self.hresult = hresult

    pythoncom_mod = types.ModuleType("pythoncom")
    pythoncom_mod.COINIT_APARTMENTTHREADED = 0
    pythoncom_mod.com_error = FakeComError
    pythoncom_mod.CoInitializeEx = lambda *_a, **_kw: None
    pythoncom_mod.CoUninitialize = lambda *_a, **_kw: None

    class FakeDoc:
        def __init__(self, src):
            self.src = src

        def SaveAs2(self, out_path, FileFormat=12):
            if save_hook:
                save_hook("doc", self.src, out_path)
            _make_valid_ooxml(out_path, "doc")

        def Close(self, SaveChanges=0):
            pass

    class FakeWord:
        def __init__(self):
            self.Visible = False
            self.DisplayAlerts = 0
            self.Documents = types.SimpleNamespace(Open=lambda p, **_kw: FakeDoc(p), Count=0)

        def Quit(self, SaveChanges=0):
            pass

    class FakeWb:
        def __init__(self, src):
            self.src = src
            self.HasPassword = False

        def SaveAs(self, out_path, FileFormat=51):
            if save_hook:
                save_hook("xls", self.src, out_path)
            _make_valid_ooxml(out_path, "xls")

        def Close(self, SaveChanges=False):
            pass

    class FakeExcel:
        def __init__(self):
            self.Visible = False
            self.DisplayAlerts = False
            self.Workbooks = types.SimpleNamespace(Open=lambda p, **_kw: FakeWb(p), Count=0)

        def Quit(self):
            pass

    def dispatch(prog_id):
        if prog_id == "Word.Application":
            return FakeWord()
        if prog_id == "Excel.Application":
            return FakeExcel()
        raise ValueError(prog_id)

    win32com_mod = types.ModuleType("win32com")
    win32com_client = types.ModuleType("win32com.client")
    win32com_client.Dispatch = dispatch
    win32com_client.DispatchEx = dispatch
    win32com_mod.client = win32com_client

    pywintypes_mod = types.ModuleType("pywintypes")
    pywintypes_mod.error = OSError
    pywintypes_mod.Time = lambda ts: ts

    win32file_mod = types.ModuleType("win32file")
    win32file_mod.CreateFile = lambda *_a, **_kw: 1
    win32file_mod.SetFileTime = lambda *_a, **_kw: None
    win32file_mod.CloseHandle = lambda *_a, **_kw: None

    win32con_mod = types.ModuleType("win32con")
    win32con_mod.GENERIC_WRITE = 0
    win32con_mod.FILE_SHARE_READ = 0
    win32con_mod.FILE_SHARE_WRITE = 0
    win32con_mod.OPEN_EXISTING = 0
    win32con_mod.FILE_ATTRIBUTE_NORMAL = 0

    return {
        "pythoncom": pythoncom_mod,
        "win32com": win32com_mod,
        "win32com.client": win32com_client,
        "pywintypes": pywintypes_mod,
        "win32file": win32file_mod,
        "win32con": win32con_mod,
    }


def _load_gui_module(name, filename, fake_mods):
    path = os.path.join(REPO_ROOT, filename)
    with mock.patch.dict(sys.modules, fake_mods):
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod


def _pump_tk(root, predicate=None, timeout_sec=3.0):
    import time

    deadline = time.monotonic() + timeout_sec
    while time.monotonic() < deadline:
        try:
            root.update()
        except tk.TclError:
            return True
        if predicate is not None and predicate():
            return True
        time.sleep(0.01)
    return predicate() if predicate is not None else False


class _BaseGuiTkTests:
    GUI_FILE = None

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_tk_")
        self.doc_path = os.path.join(self.tmpdir, "sample.doc")
        with open(self.doc_path, "wb") as f:
            f.write(b"FAKE_DOC")

        self.save_entered = threading.Event()
        self.allow_save_finish = threading.Event()
        self.cleanup_done = threading.Event()

        def save_hook(_kind, _src, _out):
            self.save_entered.set()
            self.allow_save_finish.wait(timeout=3.0)

        self.fake_mods = _build_fake_win32_modules(save_hook=save_hook)
        self.mod = _load_gui_module(
            f"tk_{os.path.basename(self.GUI_FILE).replace('.', '_').replace('-', '_')}",
            self.GUI_FILE,
            self.fake_mods,
        )
        self.root = tk.Tk()
        self.root.withdraw()
        self.app = self.mod.OfficeConverterGUI(self.root)
        self.app.source_dir.set(self.tmpdir)
        self.app.convert_doc.set(True)
        self.app.convert_xls.set(False)
        self.app.preserve_timestamps.set(False)
        self.app.archive_originals.set(False)

    def tearDown(self):
        self.allow_save_finish.set()
        if hasattr(self.app, "cancel_event"):
            self.app.cancel_event.set()
        self.app.is_converting = False
        t = getattr(self.app, "conversion_thread", None)
        if t is not None and t.is_alive():
            t.join(timeout=2.0)
        if hasattr(self.app, "_cancel_after_jobs"):
            self.app._cancel_after_jobs()
        try:
            self.root.destroy()
        except tk.TclError:
            pass
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _assert_widgets_alive(self):
        for attr in ("status_label", "start_button", "stop_button", "stats_label", "log_text", "progress_bar"):
            w = getattr(self.app, attr)
            self.assertTrue(w.winfo_exists(), f"控件 {attr} 已失效！")

    def test_idle_language_switch_round_trip(self):
        for lang in ("English", "中文", "English", "中文"):
            self.app.language.set(lang)
            self.app.change_language()
            self.root.update()
            self._assert_widgets_alive()

    def test_switch_language_then_start_and_stop(self):
        self.app.language.set("English")
        self.app.change_language()
        self.root.update()
        self._assert_widgets_alive()

        with mock.patch.dict(sys.modules, self.fake_mods), mock.patch.object(
            self.mod.messagebox, "showinfo"
        ):
            self.app.start_conversion()
            self.assertTrue(_pump_tk(self.root, self.save_entered.is_set, timeout_sec=2.0))
            self.app.stop_conversion()
            self.allow_save_finish.set()
            self.assertTrue(
                _pump_tk(
                    self.root,
                    lambda: not self.app.conversion_thread.is_alive()
                    and str(self.app.start_button.cget("state")) == "normal",
                    timeout_sec=3.0,
                )
            )
            self._assert_widgets_alive()

    def test_language_switch_blocked_during_conversion(self):
        with mock.patch.dict(sys.modules, self.fake_mods), mock.patch.object(
            self.mod.messagebox, "showinfo"
        ), mock.patch.object(self.mod.messagebox, "showwarning"):
            self.app.start_conversion()
            self.assertTrue(_pump_tk(self.root, self.save_entered.is_set, timeout_sec=2.0))
            old_start = self.app.start_button
            old_status = self.app.status_label

            # 尝试在转换期间切换语言
            self.app.language.set("English")
            self.app.change_language()
            self.root.update()

            self.assertIs(self.app.start_button, old_start, "转换期间切换语言重建了 start_button！")
            self.assertIs(self.app.status_label, old_status, "转换期间切换语言重建了 status_label！")
            self.assertEqual(str(self.app.start_button.cget("state")), "disabled", "转换期间开始按钮不应重新可用！")
            self.assertEqual(str(self.app.stop_button.cget("state")), "normal", "转换期间停止按钮不应被禁用！")
            self.assertEqual(self.app.language.get(), "中文", "转换期间语言变量应回滚保持原语言！")

            # 结束任务后应恢复正常
            self.app.stop_conversion()
            self.allow_save_finish.set()
            self.assertTrue(
                _pump_tk(
                    self.root,
                    lambda: not self.app.conversion_thread.is_alive()
                    and str(self.app.start_button.cget("state")) == "normal",
                    timeout_sec=3.0,
                )
            )
            self._assert_widgets_alive()

    def test_duplicate_start_and_restart_while_stopping_blocked(self):
        with mock.patch.dict(sys.modules, self.fake_mods), mock.patch.object(
            self.mod.messagebox, "showinfo"
        ), mock.patch.object(self.mod.messagebox, "showwarning"):
            self.app.start_conversion()
            self.assertTrue(_pump_tk(self.root, self.save_entered.is_set, timeout_sec=2.0))
            first_thread = self.app.conversion_thread

            # 转换期间重复调用 start_conversion
            self.app.start_conversion()
            self.assertIs(self.app.conversion_thread, first_thread, "转换期间重复启动了第二个线程！")

            # 点击停止但后台尚未退出期间，禁止重新启动
            self.app.stop_conversion()
            self.assertTrue(first_thread.is_alive())
            self.app.start_conversion()
            self.assertIs(self.app.conversion_thread, first_thread, "停止过程中后台未退出时不应启动第二个线程！")

            self.allow_save_finish.set()
            self.assertTrue(
                _pump_tk(
                    self.root,
                    lambda: not first_thread.is_alive()
                    and str(self.app.start_button.cget("state")) == "normal",
                    timeout_sec=3.0,
                )
            )
            # 配置控件恢复检查
            self.assertEqual(str(self.app.directory_entry.cget("state")), "normal")

    def test_close_window_cancel_confirm_and_wait_cleanup(self):
        self.assertTrue(hasattr(self.app, "on_closing"), "缺少统一的 on_closing 安全退出方法！")
        with mock.patch.dict(sys.modules, self.fake_mods), mock.patch.object(
            self.mod.messagebox, "showinfo"
        ):
            self.app.start_conversion()
            self.assertTrue(_pump_tk(self.root, self.save_entered.is_set, timeout_sec=2.0))

            # 取消退出确认 -> 保持任务继续运行且窗口未销毁
            with mock.patch.object(self.mod.messagebox, "askokcancel", return_value=False):
                self.app.on_closing()
            self.assertTrue(self.app.is_converting)
            self.assertFalse(self.app.cancel_event.is_set())
            self.assertTrue(self.root.winfo_exists())

            # 确认退出 -> 置位 cancel_event，非阻塞等待后台线程结束才销毁窗口
            with mock.patch.object(self.mod.messagebox, "askokcancel", return_value=True):
                self.app.on_closing()
            self.assertTrue(self.app.cancel_event.is_set())
            # 后台尚未释放时，窗口仍存在（非阻塞）
            self.assertTrue(self.root.winfo_exists(), "后台未退出前不应立即销毁窗口！")

            def _is_destroyed():
                try:
                    return not self.root.winfo_exists()
                except tk.TclError:
                    return True

            self.allow_save_finish.set()
            destroyed = _pump_tk(self.root, _is_destroyed, timeout_sec=3.0)
            self.assertTrue(destroyed, "后台线程退出后窗口应自动销毁！")
            self.assertFalse(self.app.conversion_thread.is_alive())


class TestV21GuiTk(_BaseGuiTkTests, unittest.TestCase):
    GUI_FILE = "office_converter_gui-V2.1.py"


class TestLegacyGuiTk(_BaseGuiTkTests, unittest.TestCase):
    GUI_FILE = "office_converter_gui.py"


if __name__ == "__main__":
    unittest.main(verbosity=2)
