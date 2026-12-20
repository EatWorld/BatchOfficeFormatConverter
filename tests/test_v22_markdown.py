# -*- coding: utf-8 -*-
"""v2.2 可选本地 Markdown 导出测试。

使用临时目录与模拟 MarkItDown 转换器，不依赖外部网络或真实 Office/WPS。
"""

import csv
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import types
import unittest
from unittest import mock

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

import markdown_exporter
import office_converter


class _FakeConverter:
    def __init__(self, text_map=None, error_map=None):
        self.text_map = text_map or {}
        self.error_map = error_map or {}
        self.calls = []

    def convert_local(self, path):
        self.calls.append(os.path.normpath(path))
        name = os.path.basename(path)
        if name in self.error_map:
            raise RuntimeError(self.error_map[name])
        text = self.text_map.get(name, f"# Content of {name}\n\n| Col1 | Col2 |\n|---|---|\n| A | B |\n")
        return types.SimpleNamespace(text_content=text)


class TestV22MarkdownExport(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="bofc_v22_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_same_stem_different_extensions_do_not_collide(self):
        src_dir = os.path.join(self.tmpdir, "docs")
        sub = os.path.join(src_dir, "甲")
        os.makedirs(sub, exist_ok=True)
        docx_p = os.path.join(sub, "合同.docx")
        xls_p = os.path.join(sub, "合同.xls")
        xlsx_p = os.path.join(sub, "合同.xlsx")
        for p in (docx_p, xls_p, xlsx_p):
            Path(p).write_bytes(b"SYNTHETIC")

        conv = _FakeConverter()
        summary = office_converter.export_markdown_batch(
            src_dir,
            only_markdown=True,
            converter=conv,
            log_fn=lambda _m: None,
        )
        self.assertEqual(summary["exported"], 3)
        self.assertTrue(os.path.isfile(os.path.join(src_dir, "Markdown", "甲", "合同.docx.md")))
        self.assertTrue(os.path.isfile(os.path.join(src_dir, "Markdown", "甲", "合同.xls.md")))
        self.assertTrue(os.path.isfile(os.path.join(src_dir, "Markdown", "甲", "合同.xlsx.md")))

        # 校验 JSON & CSV 清单字段齐全
        json_path, csv_path = summary["manifest"]
        records = json.loads(Path(json_path).read_text(encoding="utf-8"))
        self.assertEqual(len(records), 3)
        for col in markdown_exporter.MANIFEST_COLUMNS:
            self.assertIn(col, records[0])
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(len(rows), 3)

    def test_existing_markdown_is_skipped_without_overwrite(self):
        src_dir = os.path.join(self.tmpdir, "skip_md")
        os.makedirs(src_dir, exist_ok=True)
        docx_p = os.path.join(src_dir, "report.docx")
        Path(docx_p).write_bytes(b"DOCX")
        md_p = os.path.join(src_dir, "Markdown", "report.docx.md")
        os.makedirs(os.path.dirname(md_p), exist_ok=True)
        Path(md_p).write_text("EXISTING_MD", encoding="utf-8")

        conv = _FakeConverter()
        summary = office_converter.export_markdown_batch(
            src_dir,
            only_markdown=True,
            converter=conv,
            log_fn=lambda _m: None,
        )
        self.assertEqual(summary["skipped"], 1)
        self.assertEqual(summary["exported"], 0)
        self.assertEqual(Path(md_p).read_text(encoding="utf-8"), "EXISTING_MD")
        self.assertEqual(conv.calls, [])

    def test_empty_text_marked_needs_review(self):
        src_dir = os.path.join(self.tmpdir, "empty_md")
        os.makedirs(src_dir, exist_ok=True)
        Path(os.path.join(src_dir, "scan_only.docx")).write_bytes(b"IMG")

        conv = _FakeConverter(text_map={"scan_only.docx": "   \n\t  "})
        summary = office_converter.export_markdown_batch(
            src_dir,
            only_markdown=True,
            converter=conv,
            log_fn=lambda _m: None,
        )
        self.assertEqual(summary["needs_review"], 1)
        self.assertEqual(summary["exported"], 0)
        self.assertEqual(summary["records"][0]["markdown_status"], "needs_review")
        self.assertEqual(summary["records"][0]["char_count"], 0)

    def test_missing_dependency_reports_install_hint_without_crash(self):
        src_dir = os.path.join(self.tmpdir, "no_dep")
        os.makedirs(src_dir, exist_ok=True)
        Path(os.path.join(src_dir, "a.docx")).write_bytes(b"DOCX")
        logs = []
        with mock.patch.object(markdown_exporter, "is_markitdown_available", return_value=False):
            summary = office_converter.export_markdown_batch(
                src_dir,
                only_markdown=True,
                converter=None,
                log_fn=logs.append,
            )
        self.assertEqual(summary["missing_dependency"], 1)
        self.assertTrue(any("markitdown" in m for m in logs))
        self.assertTrue(os.path.exists(os.path.join(src_dir, "a.docx")))

    def test_unverified_old_docx_not_reused_but_fresh_docx_is_reused(self):
        src_dir = os.path.join(self.tmpdir, "fresh_check")
        os.makedirs(src_dir, exist_ok=True)
        old_doc = os.path.join(src_dir, "old.doc")
        old_docx = os.path.join(src_dir, "old.docx")
        fresh_doc = os.path.join(src_dir, "fresh.doc")
        fresh_docx = os.path.join(src_dir, "fresh.docx")
        for p in (old_doc, old_docx, fresh_doc, fresh_docx):
            Path(p).write_bytes(b"SYNTHETIC")

        conv = _FakeConverter()
        summary = office_converter.export_markdown_batch(
            src_dir,
            only_markdown=False,
            fresh_outputs={fresh_doc: fresh_docx},
            converter=conv,
            log_fn=lambda _m: None,
        )
        by_rel = {r["rel_path"]: r for r in summary["records"]}
        self.assertEqual(by_rel["old.doc"]["markdown_status"], "skipped_no_fresh_output")
        self.assertEqual(by_rel["fresh.doc"]["markdown_status"], "exported")
        self.assertTrue(os.path.isfile(os.path.join(src_dir, "Markdown", "fresh.doc.md")))

    def test_markdown_failure_preserves_original_and_office_output(self):
        src_dir = os.path.join(self.tmpdir, "fail_md")
        os.makedirs(src_dir, exist_ok=True)
        docx_p = os.path.join(src_dir, "broken.docx")
        Path(docx_p).write_bytes(b"KEEP_ME")

        conv = _FakeConverter(error_map={"broken.docx": "parse error"})
        summary = office_converter.export_markdown_batch(
            src_dir,
            only_markdown=True,
            converter=conv,
            log_fn=lambda _m: None,
        )
        self.assertEqual(summary["failed"], 1)
        self.assertTrue(os.path.exists(docx_p))
        self.assertEqual(Path(docx_p).read_bytes(), b"KEEP_ME")

    def test_nested_markdown_dir_excluded_from_rescan(self):
        src_dir = os.path.join(self.tmpdir, "nested")
        os.makedirs(os.path.join(src_dir, "Markdown", "sub"), exist_ok=True)
        Path(os.path.join(src_dir, "real.xlsx")).write_bytes(b"XLSX")
        Path(os.path.join(src_dir, "Markdown", "sub", "ignored.xlsx")).write_bytes(b"IGNORED")

        found = markdown_exporter.scan_markdown_sources(
            src_dir,
            excluded_dirs=[os.path.join(src_dir, "Markdown")],
        )
        self.assertEqual(found, [("xlsx", os.path.normpath(os.path.join(src_dir, "real.xlsx")))])


if __name__ == "__main__":
    unittest.main(verbosity=2)
