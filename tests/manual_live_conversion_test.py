# -*- coding: utf-8 -*-
"""独立手动实机转换测试脚本（仅使用临时目录与自行生成的合成文档）。

使用前提：
  请先保存并关闭所有正在运行的 Microsoft Office / WPS 进程。
  脚本启动前会只读检测现有办公进程；若发现正在运行的会话，将安全退出而不执行转换。

运行方法：
  python tests/manual_live_conversion_test.py
"""

import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import time

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def list_office_processes():
    """只读列出当前运行的 Office/WPS 相关进程 PID 与名称。"""
    ps_cmd = (
        "Get-Process -ErrorAction SilentlyContinue | "
        "Where-Object { $_.ProcessName -match '^(wps|et|wpp|winword|excel|powerpnt|ksolaunch)$' } | "
        "ForEach-Object { \"$($_.Id):$($_.ProcessName)\" }"
    )
    res = subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, text=True)
    items = {}
    for line in res.stdout.splitlines():
        line = line.strip()
        if ":" in line:
            pid_s, name = line.split(":", 1)
            if pid_s.isdigit():
                items[int(pid_s)] = name
    return items


def main():
    import pythoncom
    import win32com.client
    from office_converter import convert_doc_to_docx, convert_xls_to_xlsx
    from office_safety import create_isolated_office_app, safe_quit_office_app

    before_procs = list_office_processes()
    if before_procs:
        print(f"安全中止：检测到已有 Office/WPS 进程正在运行: {before_procs}")
        print("请先保存并关闭所有办公软件，确认空闲后再运行本实机测试脚本。")
        return 2

    tmpdir = tempfile.mkdtemp(prefix="BOFC 实机 测试 ")
    print(f"临时测试目录: {tmpdir}")
    doc_src = os.path.join(tmpdir, "合成 测试 文档.doc")
    docx_dst = os.path.join(tmpdir, "合成 测试 文档.docx")
    xls_src = os.path.join(tmpdir, "合成 测试 表格.xls")
    xlsx_dst = os.path.join(tmpdir, "合成 测试 表格.xlsx")
    expected_text = "BatchOfficeFormatConverter v2.1.1 实机测试正文"

    try:
        # 1. 创建合成 DOC / XLS 测试样本并设置历史时间戳
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        word_app, owns_word = create_isolated_office_app(win32com.client, "Word.Application", log_fn=print)
        if not owns_word:
            print("安全中止：无法获取独享 Word/WPS 实例用于生成样本。")
            return 2
        try:
            word_app.Visible = False
            word_app.DisplayAlerts = 0
            doc = word_app.Documents.Add()
            doc.Content.Text = expected_text
            doc.SaveAs2(doc_src, FileFormat=0)  # wdFormatDocument (.doc)
            doc.Close(SaveChanges=0)
        finally:
            safe_quit_office_app(word_app, owns_word, prog_id="Word.Application", log_fn=print)

        excel_app, owns_excel = create_isolated_office_app(win32com.client, "Excel.Application", log_fn=print)
        if not owns_excel:
            print("安全中止：无法获取独享 Excel/WPS 实例用于生成样本。")
            return 2
        try:
            excel_app.DisplayAlerts = False
            wb = excel_app.Workbooks.Add()
            ws = wb.Worksheets(1)
            ws.Range("A1").Value = 12
            ws.Range("A2").Value = 30
            ws.Range("A3").Formula = "=SUM(A1:A2)"
            wb.SaveAs(xls_src, FileFormat=56)  # xlExcel8 (.xls)
            wb.Close(SaveChanges=False)
        finally:
            safe_quit_office_app(excel_app, owns_excel, prog_id="Excel.Application", log_fn=print)
        pythoncom.CoUninitialize()

        # 写入一个过去的时间戳用于验证保留效果
        old_ts = time.time() - 86400 * 30
        os.utime(doc_src, (old_ts, old_ts))
        os.utime(xls_src, (old_ts, old_ts))
        doc_hash = sha256_file(doc_src)
        xls_hash = sha256_file(xls_src)
        doc_mtime = os.path.getmtime(doc_src)
        xls_mtime = os.path.getmtime(xls_src)

        # 2. 执行转换（默认保留原件模式）
        doc_stats = convert_doc_to_docx(tmpdir, None)
        xls_stats = convert_xls_to_xlsx(tmpdir, None)
        assert doc_stats["converted"] == 1 and doc_stats["errors"] == 0, doc_stats
        assert xls_stats["converted"] == 1 and xls_stats["errors"] == 0, xls_stats
        assert os.path.exists(docx_dst) and os.path.exists(xlsx_dst)

        # 3. 校验原件哈希与时间戳保留
        assert sha256_file(doc_src) == doc_hash, "DOC 原件哈希变化！"
        assert sha256_file(xls_src) == xls_hash, "XLS 原件哈希变化！"
        assert abs(os.path.getmtime(docx_dst) - doc_mtime) < 2.0, "DOCX 修改时间未保留！"
        assert abs(os.path.getmtime(xlsx_dst) - xls_mtime) < 2.0, "XLSX 修改时间未保留！"

        # 4. 重新打开成品核验内容与公式
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        word_app, owns_word = create_isolated_office_app(win32com.client, "Word.Application", log_fn=print)
        assert owns_word
        try:
            word_app.Visible = False
            word_app.DisplayAlerts = 0
            doc = word_app.Documents.Open(docx_dst, ReadOnly=True)
            actual_text = doc.Content.Text.strip()
            doc.Close(SaveChanges=0)
            assert expected_text in actual_text, f"Word 正文不一致: {actual_text!r}"
        finally:
            safe_quit_office_app(word_app, owns_word, prog_id="Word.Application", log_fn=print)

        excel_app, owns_excel = create_isolated_office_app(win32com.client, "Excel.Application", log_fn=print)
        assert owns_excel
        try:
            excel_app.DisplayAlerts = False
            wb = excel_app.Workbooks.Open(xlsx_dst, ReadOnly=True)
            ws = wb.Worksheets(1)
            val = ws.Range("A3").Value
            formula = ws.Range("A3").Formula
            wb.Close(SaveChanges=False)
            assert val == 42, f"Excel 公式结果不一致: {val!r}"
            assert str(formula).upper() == "=SUM(A1:A2)", f"Excel 公式不一致: {formula!r}"
        finally:
            safe_quit_office_app(excel_app, owns_excel, prog_id="Excel.Application", log_fn=print)
        pythoncom.CoUninitialize()

        # 5. 二次运行验证自动跳过且原件/成品哈希不变
        docx_hash = sha256_file(docx_dst)
        xlsx_hash = sha256_file(xlsx_dst)
        doc_stats2 = convert_doc_to_docx(tmpdir, None)
        xls_stats2 = convert_xls_to_xlsx(tmpdir, None)
        assert doc_stats2["skipped"] == 1 and doc_stats2["converted"] == 0, doc_stats2
        assert xls_stats2["skipped"] == 1 and xls_stats2["converted"] == 0, xls_stats2
        assert sha256_file(doc_src) == doc_hash and sha256_file(docx_dst) == docx_hash
        assert sha256_file(xls_src) == xls_hash and sha256_file(xlsx_dst) == xlsx_hash

        # 6. 检查无本任务遗留的 Office/WPS 进程
        after_procs = list_office_processes()
        leftover = {pid: name for pid, name in after_procs.items() if pid not in before_procs}
        assert not leftover, f"检测到遗留 Office/WPS 进程: {leftover}"

        print("实机转换测试全部通过！")
        return 0
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
