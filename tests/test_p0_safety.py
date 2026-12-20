# -*- coding: utf-8 -*-
"""P0 回归测试：原件安全保护、冲突防覆盖、归档相对路径、扫描过滤及启动修复。

使用临时目录、合成样本与假 COM 对象，不接触任何真实文档，也不需要启动真实 Word/Excel。
"""

import hashlib
import importlib.util
import os
from pathlib import Path
import queue
import shutil
import sys
import tempfile
import threading
import types
import unittest
import zipfile
from unittest import mock

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def make_valid_ooxml(path, kind="doc"):
    """生成最小可通过结构校验的合成 DOCX/XLSX ZIP 文件。"""
    os.makedirs(os.path.dirname(path), exist_ok=True)
    main_part = "word/document.xml" if kind == "doc" else "xl/workbook.xml"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types/>')
        zf.writestr(main_part, '<?xml version="1.0" encoding="UTF-8"?><root/>')


def make_corrupt_zip(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(b"NOT_A_VALID_ZIP_CONTENT")


def write_bytes(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(data)


class _DummyVar:
    def __init__(self, value=None):
        self._value = value

    def get(self):
        return self._value

    def set(self, value):
        self._value = value


def _build_fake_win32_modules(word_save_fn=None, excel_save_fn=None, on_word_open=None, on_excel_open=None):
    """构造用于导入三个入口的最小 fake pythoncom / win32com / pywintypes / win32file 模块。"""

    class FakeComError(Exception):
        def __init__(self, msg="fake com error", hresult=0):
            super().__init__(msg)
            self.hresult = hresult

    pythoncom_mod = types.ModuleType("pythoncom")
    pythoncom_mod.COINIT_APARTMENTTHREADED = 0
    pythoncom_mod.com_error = FakeComError
    pythoncom_mod.CoInitializeEx = lambda *_a, **_kw: None
    pythoncom_mod.CoUninitialize = lambda *_a, **_kw: None

    class FakeDocument:
        def __init__(self, src_path):
            self.src_path = src_path
            self.closed = False

        def SaveAs2(self, out_path, FileFormat=12):
            if word_save_fn:
                word_save_fn(self.src_path, out_path, FileFormat)
            else:
                make_valid_ooxml(out_path, "doc")

        def Close(self, SaveChanges=0):
            self.closed = True

    class FakeWordApp:
        def __init__(self):
            self.Visible = False
            self.DisplayAlerts = 0
            self.quit_called = False
            self.Documents = types.SimpleNamespace(Open=self._open, Count=0)

        def _open(self, path, ReadOnly=True, PasswordDocument=""):
            if on_word_open:
                on_word_open(path)
            return FakeDocument(path)

        def Quit(self, SaveChanges=0):
            self.quit_called = True

    class FakeWorkbook:
        def __init__(self, src_path):
            self.src_path = src_path
            self.HasPassword = False
            self.closed = False

        def SaveAs(self, out_path, FileFormat=51):
            if excel_save_fn:
                excel_save_fn(self.src_path, out_path, FileFormat)
            else:
                make_valid_ooxml(out_path, "xls")

        def Close(self, SaveChanges=False):
            self.closed = True

    class FakeExcelApp:
        def __init__(self):
            self.Visible = False
            self.DisplayAlerts = False
            self.quit_called = False
            self.Workbooks = types.SimpleNamespace(Open=self._open, Count=0)

        def _open(self, path, **_kw):
            if on_excel_open:
                on_excel_open(path)
            return FakeWorkbook(path)

        def Quit(self):
            self.quit_called = True

    def dispatch(prog_id):
        if prog_id == "Word.Application":
            return FakeWordApp()
        if prog_id == "Excel.Application":
            return FakeExcelApp()
        raise ValueError(f"Unexpected Dispatch: {prog_id}")

    win32com_mod = types.ModuleType("win32com")
    win32com_client_mod = types.ModuleType("win32com.client")
    win32com_client_mod.Dispatch = dispatch
    win32com_client_mod.DispatchEx = dispatch
    win32com_mod.client = win32com_client_mod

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
        "win32com.client": win32com_client_mod,
        "pywintypes": pywintypes_mod,
        "win32file": win32file_mod,
        "win32con": win32con_mod,
    }


def _load_module_from_path(name, path, fake_mods):
    with mock.patch.dict(sys.modules, fake_mods):
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod


def _make_headless_gui(mod, is_v21=True):
    """不启动 Tk 窗口，仅构造转换方法所需的最小实例属性。"""
    obj = object.__new__(mod.OfficeConverterGUI)
    obj.root = types.SimpleNamespace(update_idletasks=lambda: None)
    obj.source_dir = _DummyVar("")
    obj.convert_doc = _DummyVar(True)
    obj.convert_xls = _DummyVar(True)
    obj.preserve_timestamps = _DummyVar(False)
    obj.archive_originals = _DummyVar(False)
    obj.use_custom_archive = _DummyVar(False)
    obj.custom_archive_dir = _DummyVar("")
    if is_v21:
        obj.overwrite_original = _DummyVar(False)
    obj.language = _DummyVar("中文")
    obj.log_queue = queue.Queue()
    obj.progress_queue = queue.Queue()
    obj.stats_queue = queue.Queue()
    obj.ui_queue = queue.Queue()
    obj.cancel_event = threading.Event()
    obj.is_converting = True
    obj.total_files = 0
    obj.converted_files = 0
    obj.skipped_files = 0
    obj.error_files = 0
    obj.archive_error_files = 0
    obj.conflict_files = 0
    obj.active_config = None
    return obj


class TestP0OriginalSafety(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_p0_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    # ------------------------------------------------------------------
    # 1. 已有同名目标：原件和目标哈希不变，无归档，计一次跳过（三入口 × 两格式）
    # ------------------------------------------------------------------
    def _assert_existing_target_untouched_gui(self, filename, is_v21, mode):
        src_dir = os.path.join(self.tmpdir, f"case_{filename}_{is_v21}_{mode}")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        os.makedirs(archive_dir, exist_ok=True)
        src_path = os.path.join(src_dir, f"a.{filename}")
        dst_ext = "docx" if filename == "doc" else "xlsx"
        dst_path = os.path.join(src_dir, f"a.{dst_ext}")
        write_bytes(src_path, b"ORIGINAL_SOURCE_BYTES")
        write_bytes(dst_path, b"EXISTING_TARGET_BYTES")
        src_hash = sha256_file(src_path)
        dst_hash = sha256_file(dst_path)

        fake_mods = _build_fake_win32_modules()
        target_py = "office_converter_gui-V2.1.py" if is_v21 else "office_converter_gui.py"
        mod = _load_module_from_path(
            f"gui_{'v21' if is_v21 else 'legacy'}_{filename}_{mode}",
            os.path.join(REPO_ROOT, target_py),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=is_v21)
        gui.source_dir.set(src_dir)
        gui.total_files = 1
        if mode == "archive":
            gui.archive_originals.set(True)
        elif mode == "overwrite" and is_v21:
            gui.overwrite_original.set(True)

        with mock.patch.dict(sys.modules, fake_mods):
            if filename == "doc":
                gui.convert_doc_files(src_dir, archive_dir if mode == "archive" else None, 0)
            else:
                gui.convert_xls_files(src_dir, archive_dir if mode == "archive" else None, 0)

        self.assertTrue(os.path.exists(src_path), f"[{target_py}/{filename}/{mode}] 跳过时原件被移动或删除！")
        self.assertEqual(sha256_file(src_path), src_hash, "原件哈希发生变化！")
        self.assertTrue(os.path.exists(dst_path), "目标文件丢失！")
        self.assertEqual(sha256_file(dst_path), dst_hash, "目标文件被覆盖！")
        self.assertEqual(os.listdir(archive_dir), [], "跳过时不应产生归档文件！")
        self.assertEqual(gui.skipped_files, 1, "应计为 1 次跳过！")
        self.assertEqual(gui.converted_files, 0, "不应计为成功转换！")

    def test_v21_existing_target_doc_keep_archive_overwrite(self):
        for mode in ("keep", "archive", "overwrite"):
            with self.subTest(mode=mode):
                self._assert_existing_target_untouched_gui("doc", True, mode)

    def test_v21_existing_target_xls_keep_archive_overwrite(self):
        for mode in ("keep", "archive", "overwrite"):
            with self.subTest(mode=mode):
                self._assert_existing_target_untouched_gui("xls", True, mode)

    def test_legacy_gui_existing_target_doc_and_xls(self):
        for ext in ("doc", "xls"):
            for mode in ("keep", "archive"):
                with self.subTest(ext=ext, mode=mode):
                    self._assert_existing_target_untouched_gui(ext, False, mode)

    def test_cli_existing_target_doc_and_xls(self):
        for ext in ("doc", "xls"):
            with self.subTest(ext=ext):
                src_dir = os.path.join(self.tmpdir, f"cli_{ext}")
                archive_dir = os.path.join(src_dir, "旧格式文件")
                os.makedirs(archive_dir, exist_ok=True)
                src_path = os.path.join(src_dir, f"a.{ext}")
                dst_ext = "docx" if ext == "doc" else "xlsx"
                dst_path = os.path.join(src_dir, f"a.{dst_ext}")
                write_bytes(src_path, b"CLI_ORIG")
                write_bytes(dst_path, b"CLI_DST")
                src_hash = sha256_file(src_path)
                dst_hash = sha256_file(dst_path)

                fake_mods = _build_fake_win32_modules()
                mod = _load_module_from_path(
                    f"cli_mod_{ext}",
                    os.path.join(REPO_ROOT, "office_converter.py"),
                    fake_mods,
                )
                with mock.patch.dict(sys.modules, fake_mods):
                    if ext == "doc":
                        mod.convert_doc_to_docx(src_dir, archive_dir)
                    else:
                        mod.convert_xls_to_xlsx(src_dir, archive_dir)

                self.assertTrue(os.path.exists(src_path), f"[CLI/{ext}] 跳过时原件被移动！")
                self.assertEqual(sha256_file(src_path), src_hash)
                self.assertEqual(sha256_file(dst_path), dst_hash)
                self.assertEqual(os.listdir(archive_dir), [], f"[CLI/{ext}] 跳过时不应归档！")

    # ------------------------------------------------------------------
    # 2. 两个子目录各有合同.doc：归档保留相对路径，重复运行不重扫归档
    # ------------------------------------------------------------------
    def test_archive_preserves_relative_path_and_excludes_from_rescan(self):
        src_dir = os.path.join(self.tmpdir, "中文 目录 测试")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        f1 = os.path.join(src_dir, "甲", "合同.doc")
        f2 = os.path.join(src_dir, "乙", "合同.doc")
        write_bytes(f1, b"CONTRACT_A")
        write_bytes(f2, b"CONTRACT_B")
        h1 = sha256_file(f1)
        h2 = sha256_file(f2)

        fake_mods = _build_fake_win32_modules()
        mod = _load_module_from_path(
            "gui_v21_relpath",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(True)
        gui.count_files()
        self.assertEqual(gui.total_files, 2)

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, archive_dir, 0)

        a1 = os.path.join(archive_dir, "甲", "合同.doc")
        a2 = os.path.join(archive_dir, "乙", "合同.doc")
        self.assertTrue(os.path.exists(a1), "归档未保留相对路径 甲/合同.doc")
        self.assertTrue(os.path.exists(a2), "归档未保留相对路径 乙/合同.doc")
        self.assertEqual(sha256_file(a1), h1)
        self.assertEqual(sha256_file(a2), h2)
        self.assertEqual(gui.converted_files, 2)

        # 重复运行扫描不应把归档目录里的文件再计入
        gui.count_files()
        self.assertEqual(gui.total_files, 0, "重复运行不应重新扫描归档目录！")

    # ------------------------------------------------------------------
    # 3. 目标在转换过程中被别的进程创建：保留新目标与原件，报告冲突
    # ------------------------------------------------------------------
    def test_concurrent_target_creation_preserves_both_and_reports_conflict(self):
        src_dir = os.path.join(self.tmpdir, "race_case")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        src_path = os.path.join(src_dir, "report.doc")
        dst_path = os.path.join(src_dir, "report.docx")
        write_bytes(src_path, b"SRC_DATA")
        src_hash = sha256_file(src_path)
        external_bytes = b"CREATED_BY_OTHER_PROCESS"

        def racing_save(_src, out_path, _fmt):
            make_valid_ooxml(out_path, "doc")
            # 模拟另一进程在发布前创建了最终目标
            write_bytes(dst_path, external_bytes)

        fake_mods = _build_fake_win32_modules(word_save_fn=racing_save)
        mod = _load_module_from_path(
            "gui_v21_race",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(True)
        gui.total_files = 1

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, archive_dir, 0)

        self.assertTrue(os.path.exists(src_path), "冲突时原件必须保留！")
        self.assertEqual(sha256_file(src_path), src_hash)
        self.assertEqual(Path(dst_path).read_bytes(), external_bytes, "竞争出现的目标文件被覆盖！")
        self.assertEqual(gui.converted_files, 0, "冲突不应计为成功转换！")

    # ------------------------------------------------------------------
    # 4. 损坏 ZIP / 保存异常：原件不动，无半成品冒充成功
    # ------------------------------------------------------------------
    def test_corrupt_zip_output_rejected_and_original_kept(self):
        src_dir = os.path.join(self.tmpdir, "corrupt_zip")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        src_path = os.path.join(src_dir, "bad.doc")
        dst_path = os.path.join(src_dir, "bad.docx")
        write_bytes(src_path, b"BAD_DOC")
        src_hash = sha256_file(src_path)

        def save_corrupt(_src, out_path, _fmt):
            make_corrupt_zip(out_path)

        fake_mods = _build_fake_win32_modules(word_save_fn=save_corrupt)
        mod = _load_module_from_path(
            "gui_v21_corrupt",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(True)
        gui.total_files = 1

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, archive_dir, 0)

        self.assertTrue(os.path.exists(src_path), "损坏输出时原件必须保留！")
        self.assertEqual(sha256_file(src_path), src_hash)
        self.assertFalse(os.path.exists(dst_path), "损坏的半成品不应发布到最终目标！")
        self.assertEqual(gui.converted_files, 0)
        self.assertEqual(gui.error_files, 1)

    def test_save_exception_leaves_original_and_continues_next_file(self):
        src_dir = os.path.join(self.tmpdir, "save_err")
        f1 = os.path.join(src_dir, "1_fail.doc")
        f2 = os.path.join(src_dir, "2_ok.doc")
        write_bytes(f1, b"FAIL_SRC")
        write_bytes(f2, b"OK_SRC")

        def save_fn(src, out_path, _fmt):
            if "1_fail" in src:
                raise RuntimeError("disk full")
            make_valid_ooxml(out_path, "doc")

        fake_mods = _build_fake_win32_modules(word_save_fn=save_fn)
        mod = _load_module_from_path(
            "gui_v21_save_err",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.total_files = 2

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, None, 0)

        self.assertTrue(os.path.exists(f1))
        self.assertFalse(os.path.exists(os.path.join(src_dir, "1_fail.docx")))
        self.assertTrue(os.path.exists(os.path.join(src_dir, "2_ok.docx")))
        self.assertEqual(gui.error_files, 1)
        self.assertEqual(gui.converted_files, 1)

    # ------------------------------------------------------------------
    # 5. 归档同名冲突：保留成果与原件，单独报告归档失败
    # ------------------------------------------------------------------
    def test_archive_conflict_keeps_output_and_source_and_reports_archive_failure(self):
        src_dir = os.path.join(self.tmpdir, "arch_conflict")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        src_path = os.path.join(src_dir, "dup.doc")
        existing_archive = os.path.join(archive_dir, "dup.doc")
        write_bytes(src_path, b"NEW_SRC")
        write_bytes(existing_archive, b"OLD_ARCHIVED")

        fake_mods = _build_fake_win32_modules()
        mod = _load_module_from_path(
            "gui_v21_arch_conflict",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(True)
        gui.total_files = 1

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, archive_dir, 0)

        self.assertTrue(os.path.exists(os.path.join(src_dir, "dup.docx")), "生成的成果必须保留！")
        self.assertTrue(os.path.exists(src_path), "归档冲突时原件必须保留！")
        self.assertEqual(Path(existing_archive).read_bytes(), b"OLD_ARCHIVED", "已有归档文件不应被覆盖！")
        self.assertEqual(gui.converted_files, 1)
        self.assertEqual(gui.archive_error_files, 1)
        self.assertEqual(gui.error_files, 0, "归档失败应与转换失败分开统计！")

    # ------------------------------------------------------------------
    # 6. 扫描排除 ~$ 临时文件；禁止归档根与输入根相同
    # ------------------------------------------------------------------
    def test_scan_excludes_temp_and_archive_files(self):
        src_dir = os.path.join(self.tmpdir, "scan_filter")
        write_bytes(os.path.join(src_dir, "real.doc"), b"R1")
        write_bytes(os.path.join(src_dir, "~$real.doc"), b"TMP")
        write_bytes(os.path.join(src_dir, "real.xls"), b"R2")
        write_bytes(os.path.join(src_dir, "旧格式文件", "archived.doc"), b"OLD")

        fake_mods = _build_fake_win32_modules()
        mod = _load_module_from_path(
            "gui_v21_scan",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(True)
        gui.count_files()
        self.assertEqual(gui.total_files, 2, "扫描总数应排除 ~$ 和归档目录！")

    # ------------------------------------------------------------------
    # 7. 默认保留原件 + 启动脚本不再引用不存在的 run_gui.py
    # ------------------------------------------------------------------
    def test_launcher_bat_points_to_existing_entry(self):
        bat_path = os.path.join(REPO_ROOT, "启动GUI转换工具.bat")
        with open(bat_path, "r", encoding="utf-8") as f:
            content = f.read()
        self.assertNotIn("run_gui.py", content, "BAT 仍引用不存在的 run_gui.py！")
        self.assertIn("office_converter_gui-V2.1.py", content, "BAT 未指向主入口 office_converter_gui-V2.1.py！")


class TestP0CancellationAndSnapshot(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_p0_cancel_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _trigger_cancel(self, gui):
        if hasattr(gui, "cancel_event") and isinstance(gui.cancel_event, threading.Event):
            gui.cancel_event.set()
        gui.is_converting = False

    def _assert_no_temp_dirs(self, directory):
        leftovers = []
        for root, dirs, _ in os.walk(directory):
            for d in dirs:
                if d.startswith(".bofc_tmp_"):
                    leftovers.append(os.path.join(root, d))
        self.assertEqual(leftovers, [], f"取消或结束后遗留了临时目录: {leftovers}")

    # ------------------------------------------------------------------
    # 1. DOC / XLS 保存过程中取消任务（删除模式）：原件必须保留，无后续文件处理，临时目录清理
    # ------------------------------------------------------------------
    def _run_cancel_during_save(self, ext, is_v21, mode):
        src_dir = os.path.join(self.tmpdir, f"cancel_{ext}_{is_v21}_{mode}")
        archive_dir = os.path.join(src_dir, "旧格式文件")
        f1 = os.path.join(src_dir, f"1_first.{ext}")
        f2 = os.path.join(src_dir, f"2_second.{ext}")
        write_bytes(f1, b"FIRST_ORIG")
        write_bytes(f2, b"SECOND_ORIG")
        h1 = sha256_file(f1)
        h2 = sha256_file(f2)
        dst_ext = "docx" if ext == "doc" else "xlsx"
        dst1 = os.path.join(src_dir, f"1_first.{dst_ext}")
        dst2 = os.path.join(src_dir, f"2_second.{dst_ext}")

        gui_ref = {}

        def cancel_on_save(src, out_path, _fmt):
            make_valid_ooxml(out_path, ext)
            # 保存完成后立刻触发取消
            self._trigger_cancel(gui_ref["gui"])

        fake_mods = _build_fake_win32_modules(
            word_save_fn=cancel_on_save if ext == "doc" else None,
            excel_save_fn=cancel_on_save if ext == "xls" else None,
        )
        target_py = "office_converter_gui-V2.1.py" if is_v21 else "office_converter_gui.py"
        mod = _load_module_from_path(
            f"gui_cancel_{'v21' if is_v21 else 'legacy'}_{ext}_{mode}",
            os.path.join(REPO_ROOT, target_py),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=is_v21)
        gui_ref["gui"] = gui
        gui.source_dir.set(src_dir)
        gui.total_files = 2
        if mode == "delete" and is_v21:
            gui.overwrite_original.set(True)
        elif mode == "archive":
            gui.archive_originals.set(True)

        with mock.patch.dict(sys.modules, fake_mods):
            if ext == "doc":
                gui.convert_doc_files(src_dir, archive_dir if mode == "archive" else None, 0)
            else:
                gui.convert_xls_files(src_dir, archive_dir if mode == "archive" else None, 0)

        self.assertTrue(os.path.exists(f1), f"[{target_py}/{ext}/{mode}] 取消后第一个原件被移动或删除！")
        self.assertEqual(sha256_file(f1), h1)
        self.assertTrue(os.path.exists(f2), f"[{target_py}/{ext}/{mode}] 取消后第二个原件被处理！")
        self.assertEqual(sha256_file(f2), h2)
        self.assertFalse(os.path.exists(dst1), f"[{target_py}/{ext}/{mode}] 保存后已取消不应继续发布目标文件！")
        self.assertFalse(os.path.exists(dst2), f"[{target_py}/{ext}/{mode}] 取消后不应继续处理后续文件！")
        if os.path.isdir(archive_dir):
            self.assertEqual(os.listdir(archive_dir), [], "取消后不应产生归档文件！")
        self._assert_no_temp_dirs(src_dir)

    def test_v21_doc_cancel_during_save_delete_mode(self):
        self._run_cancel_during_save("doc", True, "delete")

    def test_v21_xls_cancel_during_save_delete_mode(self):
        self._run_cancel_during_save("xls", True, "delete")

    def test_v21_doc_cancel_during_save_archive_mode(self):
        self._run_cancel_during_save("doc", True, "archive")

    def test_v21_xls_cancel_during_save_archive_mode(self):
        self._run_cancel_during_save("xls", True, "archive")

    def test_legacy_doc_cancel_during_save_archive_mode(self):
        self._run_cancel_during_save("doc", False, "archive")

    def test_legacy_xls_cancel_during_save_archive_mode(self):
        self._run_cancel_during_save("xls", False, "archive")

    # ------------------------------------------------------------------
    # 2. 发布成功后、处理原件前取消任务：成果可保留，但不得归档或删除原件
    # ------------------------------------------------------------------
    def test_cancel_after_publish_before_original_handling(self):
        for ext, mode in (("doc", "delete"), ("doc", "archive"), ("xls", "delete"), ("xls", "archive")):
            with self.subTest(ext=ext, mode=mode):
                src_dir = os.path.join(self.tmpdir, f"after_pub_{ext}_{mode}")
                archive_dir = os.path.join(src_dir, "旧格式文件")
                src_path = os.path.join(src_dir, f"pub.{ext}")
                dst_ext = "docx" if ext == "doc" else "xlsx"
                dst_path = os.path.join(src_dir, f"pub.{dst_ext}")
                write_bytes(src_path, b"ORIG_AFTER_PUB")
                src_hash = sha256_file(src_path)

                fake_mods = _build_fake_win32_modules()
                mod = _load_module_from_path(
                    f"gui_v21_after_pub_{ext}_{mode}",
                    os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
                    fake_mods,
                )
                gui = _make_headless_gui(mod, is_v21=True)
                gui.source_dir.set(src_dir)
                gui.total_files = 1
                if mode == "delete":
                    gui.overwrite_original.set(True)
                else:
                    gui.archive_originals.set(True)

                real_publish = mod.publish_without_overwrite

                def publish_then_cancel(staged, final):
                    res = real_publish(staged, final)
                    # 发布成功后、处理原件前触发取消
                    self._trigger_cancel(gui)
                    return res

                with mock.patch.dict(sys.modules, fake_mods), mock.patch.object(
                    mod, "publish_without_overwrite", side_effect=publish_then_cancel
                ):
                    if ext == "doc":
                        gui.convert_doc_files(src_dir, archive_dir if mode == "archive" else None, 0)
                    else:
                        gui.convert_xls_files(src_dir, archive_dir if mode == "archive" else None, 0)

                self.assertTrue(os.path.exists(dst_path), "已成功发布的成果应保留！")
                self.assertTrue(os.path.exists(src_path), "发布后收到取消指令，不得删除或移动原件！")
                self.assertEqual(sha256_file(src_path), src_hash)
                if os.path.isdir(archive_dir):
                    self.assertEqual(os.listdir(archive_dir), [], "取消后不得继续归档原件！")
                self._assert_no_temp_dirs(src_dir)

    # ------------------------------------------------------------------
    # 3. 任务运行期间修改界面选项，不得改变已确认的处理模式（不可变快照）
    # ------------------------------------------------------------------
    def test_runtime_ui_option_change_does_not_alter_snapshot(self):
        src_dir = os.path.join(self.tmpdir, "snapshot_case")
        src_path = os.path.join(src_dir, "keepme.doc")
        dst_path = os.path.join(src_dir, "keepme.docx")
        write_bytes(src_path, b"KEEP_ME_BYTES")

        gui_ref = {}

        def mutate_ui_on_save(_src, out_path, _fmt):
            make_valid_ooxml(out_path, "doc")
            # 模拟用户在任务运行期间切换了界面选项为“直接覆盖删除原件”
            gui_ref["gui"].overwrite_original.set(True)
            gui_ref["gui"].archive_originals.set(True)

        fake_mods = _build_fake_win32_modules(word_save_fn=mutate_ui_on_save)
        mod = _load_module_from_path(
            "gui_v21_snapshot",
            os.path.join(REPO_ROOT, "office_converter_gui-V2.1.py"),
            fake_mods,
        )
        gui = _make_headless_gui(mod, is_v21=True)
        gui_ref["gui"] = gui
        gui.source_dir.set(src_dir)
        gui.archive_originals.set(False)
        gui.use_custom_archive.set(False)
        gui.overwrite_original.set(False)
        # 如果支持 build_conversion_config，构建任务开始时的不可变快照
        self.assertTrue(hasattr(gui, "build_conversion_config"), "缺少任务不可变配置快照方法 build_conversion_config！")
        cfg = gui.build_conversion_config()
        gui.active_config = cfg
        gui.total_files = 1

        with mock.patch.dict(sys.modules, fake_mods):
            gui.convert_doc_files(src_dir, None, 0, config=cfg)

        self.assertTrue(os.path.exists(dst_path))
        self.assertTrue(os.path.exists(src_path), "运行期间修改界面选项导致原件被删除！")

    # ------------------------------------------------------------------
    # 4. 自定义归档目录为输入目录上级目录时，不得排除输入目录
    # ------------------------------------------------------------------
    def test_parent_archive_dir_does_not_exclude_source_files(self):
        import office_safety

        parent_archive = os.path.join(self.tmpdir, "parent_root")
        src_dir = os.path.join(parent_archive, "input_docs")
        doc_path = os.path.join(src_dir, "contract.doc")
        write_bytes(doc_path, b"DOC_INSIDE_PARENT_ARCHIVE")

        found = office_safety.scan_convertible_files(
            src_dir,
            include_doc=True,
            include_xls=False,
            excluded_dirs=[parent_archive],
        )
        self.assertEqual(
            found,
            [("doc", os.path.normpath(doc_path))],
            "自定义归档目录为输入目录上级目录时，错误排除了全部输入文件！",
        )

    # ------------------------------------------------------------------
    # 5. 跨磁盘归档（EXDEV）复制完整性校验与失败恢复
    # ------------------------------------------------------------------
    def test_cross_volume_archive_verifies_hash_and_recovers_on_failure(self):
        import errno
        import office_safety

        src_dir = os.path.join(self.tmpdir, "xdev_src")
        archive_root = os.path.join(self.tmpdir, "xdev_dst")
        src_path = os.path.join(src_dir, "sub", "data.doc")
        write_bytes(src_path, b"CROSS_VOLUME_PAYLOAD_123456")
        src_hash = sha256_file(src_path)

        # 5a: 正常跨盘移动 -> 成功、哈希一致、原件移走
        def fake_exdev_rename(_s, _d):
            raise OSError(errno.EXDEV, "Invalid cross-device link")

        with mock.patch("os.rename", side_effect=fake_exdev_rename):
            status, detail = office_safety.handle_original_file(
                src_path,
                src_dir,
                mode="archive",
                archive_root=archive_root,
                conversion_succeeded=True,
                target_published=True,
            )
        self.assertEqual(status, "archived", f"跨盘归档应成功: {detail}")
        self.assertFalse(os.path.exists(src_path))
        self.assertEqual(sha256_file(detail), src_hash)

        # 5b: 复制后内容损坏（哈希不一致）-> 必须保留原件并清理不完整目标
        src2 = os.path.join(src_dir, "sub", "corrupt_copy.doc")
        write_bytes(src2, b"GOOD_SOURCE_DATA")
        h2 = sha256_file(src2)
        expected_dst2 = os.path.join(archive_root, "sub", "corrupt_copy.doc")

        def bad_copy2(_s, d):
            write_bytes(d, b"CORRUPTED_TARGET")

        with mock.patch("os.rename", side_effect=fake_exdev_rename), mock.patch(
            "shutil.copy2", side_effect=bad_copy2
        ):
            status2, _detail2 = office_safety.handle_original_file(
                src2,
                src_dir,
                mode="archive",
                archive_root=archive_root,
                conversion_succeeded=True,
                target_published=True,
            )
        self.assertEqual(status2, "archive_error", "哈希不一致时必须报错！")
        self.assertTrue(os.path.exists(src2), "跨盘复制校验失败时必须保留原件！")
        self.assertEqual(sha256_file(src2), h2)
        self.assertFalse(os.path.exists(expected_dst2), "跨盘复制校验失败时必须清理不完整目标！")


if __name__ == "__main__":
    unittest.main(verbosity=2)
