# -*- coding: utf-8 -*-
"""v2.3 LibreOffice 后端单元测试（模拟 soffice 调用，不依赖本机安装 LibreOffice）。"""

import os
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import unittest
from unittest import mock
import zipfile

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

import libreoffice_backend as lo


def _make_ooxml(path, main_part):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types/>')
        zf.writestr(main_part, '<?xml version="1.0" encoding="UTF-8"?><root/>')


class TestV23LibreOfficeBackend(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_v23_中文 空格_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _assert_no_temp_dirs(self):
        for _root, dirs, _files in os.walk(self.tmpdir):
            for d in dirs:
                self.assertFalse(d.startswith(".bofc_tmp_"), f"遗留临时目录: {d}")

    def test_discover_soffice_explicit_and_which(self):
        fake_bin = os.path.join(self.tmpdir, "soffice.exe")
        Path(fake_bin).write_bytes(b"FAKE")
        self.assertEqual(lo.discover_soffice(fake_bin), os.path.abspath(fake_bin))
        self.assertIsNone(lo.discover_soffice(os.path.join(self.tmpdir, "missing.exe")))
        with mock.patch("shutil.which", return_value=fake_bin):
            self.assertEqual(lo.discover_soffice(), fake_bin)

    def test_build_command_uses_file_uri_and_arg_list(self):
        profile = os.path.join(self.tmpdir, "用户 配置")
        os.makedirs(profile, exist_ok=True)
        cmd = lo.build_soffice_command(
            r"C:\LibreOffice\soffice.exe",
            os.path.join(self.tmpdir, "测试.wps"),
            os.path.join(self.tmpdir, "out"),
            "docx:Office Open XML Text",
            profile,
        )
        self.assertIsInstance(cmd, list)
        self.assertTrue(cmd[1].startswith("-env:UserInstallation=file:///"))
        self.assertIn("--headless", cmd)
        self.assertIn("docx:Office Open XML Text", cmd)

    def test_convert_wps_et_dps_ppt_success_and_keeps_original(self):
        cases = [
            ("合同.wps", ".docx", "word/document.xml"),
            ("报表.et", ".xlsx", "xl/workbook.xml"),
            ("演示.dps", ".pptx", "ppt/presentation.xml"),
            ("汇报.ppt", ".pptx", "ppt/presentation.xml"),
        ]
        for filename, expected_ext, main_part in cases:
            with self.subTest(filename=filename):
                src = os.path.join(self.tmpdir, filename)
                Path(src).write_bytes(b"SRC_BYTES")
                expected_dst = os.path.splitext(src)[0] + expected_ext

                def ok_runner(cmd, _staging, staged_target, _timeout, mp=main_part):
                    self.assertIn("--convert-to", cmd)
                    _make_ooxml(staged_target, mp)
                    return 0, ""

                res = lo.convert_single_with_libreoffice(
                    src,
                    self.tmpdir,
                    soffice_path="soffice",
                    preserve_timestamps=False,
                    original_mode="keep",
                    runner=ok_runner,
                )
                self.assertEqual(res["status"], "converted")
                self.assertEqual(res["original_status"], "kept")
                self.assertTrue(os.path.isfile(expected_dst))
                self.assertEqual(Path(src).read_bytes(), b"SRC_BYTES")
        self._assert_no_temp_dirs()

    def test_existing_target_skipped_without_calling_soffice(self):
        src = os.path.join(self.tmpdir, "dup.wps")
        dst = os.path.join(self.tmpdir, "dup.docx")
        Path(src).write_bytes(b"ORIG")
        Path(dst).write_bytes(b"EXISTING")
        called = []

        res = lo.convert_single_with_libreoffice(
            src,
            self.tmpdir,
            soffice_path="soffice",
            preserve_timestamps=False,
            runner=lambda *_a: called.append(1) or (0, ""),
        )
        self.assertEqual(res["status"], "skipped")
        self.assertEqual(called, [])
        self.assertEqual(Path(src).read_bytes(), b"ORIG")
        self.assertEqual(Path(dst).read_bytes(), b"EXISTING")

    def test_concurrent_target_creation_reports_conflict(self):
        src = os.path.join(self.tmpdir, "race.wps")
        dst = os.path.join(self.tmpdir, "race.docx")
        Path(src).write_bytes(b"ORIG")

        def race_runner(_cmd, _staging, staged_target, _timeout):
            _make_ooxml(staged_target, "word/document.xml")
            Path(dst).write_bytes(b"OTHER_PROC")
            return 0, ""

        res = lo.convert_single_with_libreoffice(
            src,
            self.tmpdir,
            soffice_path="soffice",
            preserve_timestamps=False,
            original_mode="archive",
            archive_root=os.path.join(self.tmpdir, "旧格式文件"),
            runner=race_runner,
        )
        self.assertEqual(res["status"], "conflict")
        self.assertEqual(Path(src).read_bytes(), b"ORIG")
        self.assertEqual(Path(dst).read_bytes(), b"OTHER_PROC")
        self._assert_no_temp_dirs()

    def test_corrupt_output_rejected_and_original_kept(self):
        src = os.path.join(self.tmpdir, "bad.et")
        dst = os.path.join(self.tmpdir, "bad.xlsx")
        Path(src).write_bytes(b"ORIG")

        def bad_runner(_cmd, _staging, staged_target, _timeout):
            Path(staged_target).write_bytes(b"NOT_A_ZIP")
            return 0, ""

        res = lo.convert_single_with_libreoffice(
            src,
            self.tmpdir,
            soffice_path="soffice",
            preserve_timestamps=False,
            runner=bad_runner,
        )
        self.assertEqual(res["status"], "error")
        self.assertFalse(os.path.exists(dst))
        self.assertEqual(Path(src).read_bytes(), b"ORIG")
        self._assert_no_temp_dirs()

    def test_cancel_after_soffice_abandons_publish_and_cleans_up(self):
        src = os.path.join(self.tmpdir, "cancel.dps")
        dst = os.path.join(self.tmpdir, "cancel.pptx")
        Path(src).write_bytes(b"ORIG")
        ev = threading.Event()

        def cancel_runner(_cmd, _staging, staged_target, _timeout):
            _make_ooxml(staged_target, "ppt/presentation.xml")
            ev.set()
            return 0, ""

        res = lo.convert_single_with_libreoffice(
            src,
            self.tmpdir,
            soffice_path="soffice",
            preserve_timestamps=False,
            cancel_event=ev,
            runner=cancel_runner,
        )
        self.assertEqual(res["status"], "cancelled")
        self.assertFalse(os.path.exists(dst))
        self.assertEqual(Path(src).read_bytes(), b"ORIG")
        self._assert_no_temp_dirs()

    def test_unsupported_extension_rejected(self):
        src = os.path.join(self.tmpdir, "notes.txt")
        Path(src).write_bytes(b"TEXT")
        res = lo.convert_single_with_libreoffice(src, self.tmpdir, soffice_path="soffice")
        self.assertEqual(res["status"], "unsupported")


if __name__ == "__main__":
    unittest.main(verbosity=2)
