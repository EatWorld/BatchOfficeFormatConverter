# -*- coding: utf-8 -*-
"""P0 COM 实例隔离与所有权安全释放测试（模拟 Office/WPS）。

验证：
1. create_isolated_office_app / safe_quit_office_app 的所有权保守判定。
2. 当 owns_instance=False 时，CLI 与两个 GUI 对共享 Word/Excel 实例的
   Open / SaveAs / SaveAs2 / Close / Quit 调用次数全部为 0，且不修改
   Visible / DisplayAlerts。
3. 无可转换文件时不会创建对应的 COM 实例。
"""

import importlib.util
import os
import queue
import shutil
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

import office_safety


class _SpyOfficeApp:
    def __init__(self, visible=False, doc_count=0, book_count=0, display_alerts="UNCHANGED"):
        self._visible = visible
        self._display_alerts = display_alerts
        self.visible_writes = 0
        self.display_alerts_writes = 0
        self.open_calls = 0
        self.save_calls = 0
        self.close_calls = 0
        self.quit_calls = 0
        self.Documents = types.SimpleNamespace(Count=doc_count, Open=self._open)
        self.Workbooks = types.SimpleNamespace(Count=book_count, Open=self._open)

    @property
    def Visible(self):
        return self._visible

    @Visible.setter
    def Visible(self, value):
        self.visible_writes += 1
        self._visible = value

    @property
    def DisplayAlerts(self):
        return self._display_alerts

    @DisplayAlerts.setter
    def DisplayAlerts(self, value):
        self.display_alerts_writes += 1
        self._display_alerts = value

    def _open(self, *_a, **_kw):
        self.open_calls += 1
        app = self

        class _Doc:
            HasPassword = False

            def SaveAs2(self, *_a, **_kw):
                app.save_calls += 1

            def SaveAs(self, *_a, **_kw):
                app.save_calls += 1

            def Close(self, *_a, **_kw):
                app.close_calls += 1

        return _Doc()

    def Quit(self, *_a, **_kw):
        self.quit_calls += 1


def _make_fake_win32_for_spy(spy_app, use_dispatch_ex_fail=False):
    pythoncom_mod = types.ModuleType("pythoncom")
    pythoncom_mod.COINIT_APARTMENTTHREADED = 0
    pythoncom_mod.com_error = Exception
    pythoncom_mod.CoInitializeEx = lambda *_a, **_kw: None
    pythoncom_mod.CoUninitialize = lambda *_a, **_kw: None

    win32com_mod = types.ModuleType("win32com")
    win32com_client = types.ModuleType("win32com.client")
    win32com_client.Dispatch = lambda _pid: spy_app
    if use_dispatch_ex_fail:
        def _fail(_pid):
            raise RuntimeError("DispatchEx unavailable")
        win32com_client.DispatchEx = _fail
    else:
        win32com_client.DispatchEx = lambda _pid: spy_app
    win32com_mod.client = win32com_client

    pywintypes_mod = types.ModuleType("pywintypes")
    pywintypes_mod.error = OSError
    pywintypes_mod.Time = lambda ts: ts

    win32file_mod = types.ModuleType("win32file")
    win32con_mod = types.ModuleType("win32con")

    return {
        "pythoncom": pythoncom_mod,
        "win32com": win32com_mod,
        "win32com.client": win32com_client,
        "pywintypes": pywintypes_mod,
        "win32file": win32file_mod,
        "win32con": win32con_mod,
    }


def _load_mod(name, filename, fake_mods):
    with mock.patch.dict(sys.modules, fake_mods):
        spec = importlib.util.spec_from_file_location(name, os.path.join(REPO_ROOT, filename))
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod


class _DummyVar:
    def __init__(self, v):
        self._v = v

    def get(self):
        return self._v


def _make_headless_gui(mod, src_dir):
    obj = object.__new__(mod.OfficeConverterGUI)
    obj.source_dir = _DummyVar(src_dir)
    obj.convert_doc = _DummyVar(True)
    obj.convert_xls = _DummyVar(True)
    obj.preserve_timestamps = _DummyVar(False)
    obj.archive_originals = _DummyVar(False)
    obj.use_custom_archive = _DummyVar(False)
    obj.custom_archive_dir = _DummyVar("")
    obj.log_queue = queue.Queue()
    obj.progress_queue = queue.Queue()
    obj.stats_queue = queue.Queue()
    obj.ui_queue = queue.Queue()
    obj.cancel_event = threading.Event()
    obj.is_converting = True
    obj.total_files = 1
    obj.converted_files = 0
    obj.skipped_files = 0
    obj.error_files = 0
    obj.archive_error_files = 0
    obj.conflict_files = 0
    return obj


class TestComInstanceIsolation(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_com_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_dispatchex_clean_hidden_instance_owned_and_quit(self):
        app_obj = _SpyOfficeApp(visible=False, doc_count=0)
        client = types.SimpleNamespace(
            DispatchEx=lambda _pid: app_obj,
            Dispatch=lambda _pid: self.fail("不应回退到 Dispatch"),
        )
        app, owns = office_safety.create_isolated_office_app(client, "Word.Application")
        self.assertIs(app, app_obj)
        self.assertTrue(owns)
        self.assertTrue(office_safety.safe_quit_office_app(app, owns, prog_id="Word.Application"))
        self.assertEqual(app_obj.quit_calls, 1)

    def test_dispatchex_visible_instance_not_owned_and_not_quit(self):
        app_obj = _SpyOfficeApp(visible=True, doc_count=0)
        client = types.SimpleNamespace(DispatchEx=lambda _pid: app_obj, Dispatch=lambda _pid: app_obj)
        app, owns = office_safety.create_isolated_office_app(client, "Word.Application")
        self.assertFalse(owns)
        self.assertFalse(office_safety.safe_quit_office_app(app, owns, prog_id="Word.Application"))
        self.assertEqual(app_obj.quit_calls, 0)

    def test_dispatchex_with_open_docs_not_owned_and_not_quit(self):
        app_obj = _SpyOfficeApp(visible=False, book_count=1)
        client = types.SimpleNamespace(DispatchEx=lambda _pid: app_obj, Dispatch=lambda _pid: app_obj)
        app, owns = office_safety.create_isolated_office_app(client, "Excel.Application")
        self.assertFalse(owns)
        self.assertFalse(office_safety.safe_quit_office_app(app, owns, prog_id="Excel.Application"))
        self.assertEqual(app_obj.quit_calls, 0)

    def test_dispatchex_failure_falls_back_to_dispatch_without_ownership(self):
        app_obj = _SpyOfficeApp(visible=False, doc_count=0)

        def fail_ex(_pid):
            raise RuntimeError("DispatchEx unavailable")

        client = types.SimpleNamespace(DispatchEx=fail_ex, Dispatch=lambda _pid: app_obj)
        app, owns = office_safety.create_isolated_office_app(client, "Word.Application")
        self.assertIs(app, app_obj)
        self.assertFalse(owns)
        self.assertFalse(office_safety.safe_quit_office_app(app, owns, prog_id="Word.Application"))
        self.assertEqual(app_obj.quit_calls, 0)

    def test_owned_instance_refuses_quit_if_user_opened_doc_later(self):
        app_obj = _SpyOfficeApp(visible=False, doc_count=0)
        client = types.SimpleNamespace(DispatchEx=lambda _pid: app_obj)
        app, owns = office_safety.create_isolated_office_app(client, "Word.Application")
        self.assertTrue(owns)
        app_obj.Documents.Count = 1
        self.assertFalse(office_safety.safe_quit_office_app(app, owns, prog_id="Word.Application"))
        self.assertEqual(app_obj.quit_calls, 0)

    def _assert_shared_instance_untouched(self, entry_file, ext, visible=True, open_count=0, fail_ex=False):
        src_dir = os.path.join(self.tmpdir, f"shared_{entry_file}_{ext}_{visible}_{open_count}_{fail_ex}")
        os.makedirs(src_dir, exist_ok=True)
        src_file = os.path.join(src_dir, f"user_doc.{ext}")
        with open(src_file, "wb") as f:
            f.write(b"ORIG")

        spy = _SpyOfficeApp(
            visible=visible,
            doc_count=open_count if ext == "doc" else 0,
            book_count=open_count if ext == "xls" else 0,
        )
        fake_mods = _make_fake_win32_for_spy(spy, use_dispatch_ex_fail=fail_ex)
        mod = _load_mod(f"mod_{entry_file}_{ext}_{visible}_{fail_ex}", entry_file, fake_mods)

        with mock.patch.dict(sys.modules, fake_mods):
            if entry_file == "office_converter.py":
                if ext == "doc":
                    mod.convert_doc_to_docx(src_dir, None)
                else:
                    mod.convert_xls_to_xlsx(src_dir, None)
            else:
                gui = _make_headless_gui(mod, src_dir)
                if ext == "doc":
                    gui.convert_doc_files(src_dir, None, 0)
                else:
                    gui.convert_xls_files(src_dir, None, 0)

        self.assertEqual(spy.open_calls, 0, f"[{entry_file}/{ext}] 不得对共享实例调用 Open")
        self.assertEqual(spy.save_calls, 0, f"[{entry_file}/{ext}] 不得对共享实例调用 SaveAs/SaveAs2")
        self.assertEqual(spy.close_calls, 0, f"[{entry_file}/{ext}] 不得对共享实例调用 Close")
        self.assertEqual(spy.quit_calls, 0, f"[{entry_file}/{ext}] 不得对共享实例调用 Quit")
        self.assertEqual(spy.visible_writes, 0, f"[{entry_file}/{ext}] 不得修改共享实例 Visible")
        self.assertEqual(spy.display_alerts_writes, 0, f"[{entry_file}/{ext}] 不得修改共享实例 DisplayAlerts")
        self.assertTrue(os.path.exists(src_file))

    def test_all_entries_refuse_shared_word_and_excel_instances(self):
        for entry in ("office_converter.py", "office_converter_gui-V2.1.py", "office_converter_gui.py"):
            for ext in ("doc", "xls"):
                with self.subTest(entry=entry, ext=ext, case="visible"):
                    self._assert_shared_instance_untouched(entry, ext, visible=True, open_count=0)
                with self.subTest(entry=entry, ext=ext, case="open_doc"):
                    self._assert_shared_instance_untouched(entry, ext, visible=False, open_count=1)
                with self.subTest(entry=entry, ext=ext, case="dispatch_fallback"):
                    self._assert_shared_instance_untouched(entry, ext, visible=False, open_count=0, fail_ex=True)

    def test_empty_dir_does_not_create_com_instance(self):
        empty_dir = os.path.join(self.tmpdir, "empty_dir")
        os.makedirs(empty_dir, exist_ok=True)
        called = []

        pythoncom_mod = types.ModuleType("pythoncom")
        pythoncom_mod.COINIT_APARTMENTTHREADED = 0
        pythoncom_mod.com_error = Exception
        pythoncom_mod.CoInitializeEx = lambda *_a, **_kw: None
        pythoncom_mod.CoUninitialize = lambda *_a, **_kw: None

        win32com_mod = types.ModuleType("win32com")
        win32com_client = types.ModuleType("win32com.client")
        win32com_client.Dispatch = lambda pid: called.append(("Dispatch", pid))
        win32com_client.DispatchEx = lambda pid: called.append(("DispatchEx", pid))
        win32com_mod.client = win32com_client

        fake_mods = {
            "pythoncom": pythoncom_mod,
            "win32com": win32com_mod,
            "win32com.client": win32com_client,
            "pywintypes": types.ModuleType("pywintypes"),
            "win32file": types.ModuleType("win32file"),
            "win32con": types.ModuleType("win32con"),
        }
        mod = _load_mod("cli_empty_check", "office_converter.py", fake_mods)
        with mock.patch.dict(sys.modules, fake_mods):
            mod.convert_doc_to_docx(empty_dir, None)
            mod.convert_xls_to_xlsx(empty_dir, None)
        self.assertEqual(called, [], "无可转换文件时不应创建任何 COM 实例！")


if __name__ == "__main__":
    unittest.main(verbosity=2)
