# -*- coding: utf-8 -*-
"""v2.3 LibreOffice (soffice) 转换后端模块。

设计参考 AndersonBY/wps2office (MIT) 的 LibreOffice 调用思路：
- 自动探测系统 soffice 可执行文件，支持显式路径覆盖。
- 参数列表启动（无 shell 拼接），每次转换使用独立临时 UserInstallation（Path.as_uri()）。
- 默认 180 秒超时，超时或取消仅终止本次任务启动的子进程，绝不关闭用户已有办公进程。
- 输出先落入目标同卷独立临时目录，校验非空及 OOXML ZIP 结构后再无覆盖发布。
"""

import os
from pathlib import Path
import shutil
import subprocess
import tempfile
import zipfile
from typing import Dict, List, Optional, Tuple

from office_safety import (
    cleanup_staging_dir,
    create_staging_dir,
    handle_original_file,
    publish_without_overwrite,
    set_file_times_safe,
)

DEFAULT_TIMEOUT_SECONDS = 180

# 扩展名 -> (目标扩展名, LibreOffice convert-to 过滤器, 关键 OOXML 部件)
LIBREOFFICE_FILTERS: Dict[str, Tuple[str, str, str]] = {
    ".doc": (".docx", "docx:Office Open XML Text", "word/document.xml"),
    ".wps": (".docx", "docx:Office Open XML Text", "word/document.xml"),
    ".xls": (".xlsx", "xlsx:Calc MS Excel 2007 XML", "xl/workbook.xml"),
    ".et": (".xlsx", "xlsx:Calc MS Excel 2007 XML", "xl/workbook.xml"),
    ".ppt": (".pptx", "pptx:Impress MS PowerPoint 2007 XML", "ppt/presentation.xml"),
    ".dps": (".pptx", "pptx:Impress MS PowerPoint 2007 XML", "ppt/presentation.xml"),
}


def discover_soffice(explicit_path: Optional[str] = None) -> Optional[str]:
    """按优先级探测系统安装的 LibreOffice soffice 可执行文件。"""
    if explicit_path:
        p = os.path.abspath(explicit_path)
        if os.path.isfile(p):
            return p
        return None

    for cmd in ("soffice", "soffice.exe", "soffice.com"):
        found = shutil.which(cmd)
        if found:
            return found

    candidates = (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/usr/local/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    )
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


def validate_ooxml_with_part(path: str, required_part: str) -> Tuple[bool, str]:
    """校验 OOXML 输出文件：非空、ZIP 完整、含 [Content_Types].xml 及指定主部件。"""
    if not path or not os.path.isfile(path):
        return False, "输出文件不存在"
    try:
        if os.path.getsize(path) <= 0:
            return False, "输出文件为空"
    except OSError as e:
        return False, f"无法读取输出文件大小: {e}"

    try:
        with zipfile.ZipFile(path, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                return False, f"ZIP 校验损坏（部件: {bad}）"
            names = set(zf.namelist())
    except zipfile.BadZipFile:
        return False, "输出文件不是有效的 ZIP/OOXML 文件"
    except OSError as e:
        return False, f"读取输出 ZIP 失败: {e}"

    if "[Content_Types].xml" not in names:
        return False, "缺少 [Content_Types].xml"
    if required_part not in names:
        return False, f"缺少关键部件 {required_part}"
    return True, ""


def build_soffice_command(
    soffice_path: str,
    src_path: str,
    out_dir: str,
    convert_filter: str,
    profile_dir: str,
) -> List[str]:
    """构造无 shell 拼接的 LibreOffice 命令行参数列表。"""
    profile_uri = Path(profile_dir).resolve().as_uri()
    return [
        soffice_path,
        f"-env:UserInstallation={profile_uri}",
        "--headless",
        "--nologo",
        "--nodefault",
        "--norestore",
        "--convert-to",
        convert_filter,
        "--outdir",
        out_dir,
        src_path,
    ]


def convert_single_with_libreoffice(
    src_path: str,
    source_dir: str,
    *,
    soffice_path: str,
    timeout_seconds: int = DEFAULT_TIMEOUT_SECONDS,
    preserve_timestamps: bool = True,
    original_mode: str = "keep",
    archive_root: Optional[str] = None,
    cancel_event=None,
    runner=None,
    log_fn=None,
) -> Dict[str, object]:
    """使用 LibreOffice 转换单个支持格式文件，严格执行原件保护与无覆盖发布。

    runner: 可选注入的 subprocess 执行函数（用于单元测试）。
    """

    def _log(msg):
        if log_fn:
            log_fn(msg)

    ext = os.path.splitext(src_path)[1].lower()
    if ext not in LIBREOFFICE_FILTERS:
        return {"status": "unsupported", "src": src_path, "dst": "", "error": f"不支持的扩展名: {ext}"}

    target_ext, convert_filter, required_part = LIBREOFFICE_FILTERS[ext]
    final_path = os.path.normpath(os.path.splitext(src_path)[0] + target_ext)

    if cancel_event is not None and cancel_event.is_set():
        return {"status": "cancelled", "src": src_path, "dst": final_path, "error": "任务已取消"}

    if not os.path.isfile(src_path):
        return {"status": "skipped", "src": src_path, "dst": final_path, "error": "源文件不存在"}

    if os.path.exists(final_path):
        _log(f"跳过（目标文件已存在，保留原件）: {final_path}")
        return {"status": "skipped", "src": src_path, "dst": final_path, "error": "目标文件已存在"}

    staging_dir = None
    profile_dir = None
    try:
        staging_dir, staged_target = create_staging_dir(final_path)
        profile_dir = tempfile.mkdtemp(prefix="bofc_lo_profile_")
        cmd = build_soffice_command(soffice_path, src_path, staging_dir, convert_filter, profile_dir)

        if runner is not None:
            returncode, stderr_text = runner(cmd, staging_dir, staged_target, timeout_seconds)
        else:
            proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                shell=False,
            )
            try:
                _out, err = proc.communicate(timeout=timeout_seconds)
                returncode, stderr_text = proc.returncode, err or ""
            except subprocess.TimeoutExpired:
                proc.kill()
                try:
                    proc.wait(timeout=5)
                except Exception:
                    pass
                return {
                    "status": "error",
                    "src": src_path,
                    "dst": final_path,
                    "error": f"LibreOffice 转换超时（>{timeout_seconds}s），已终止本任务子进程",
                }

        if cancel_event is not None and cancel_event.is_set():
            return {"status": "cancelled", "src": src_path, "dst": final_path, "error": "任务已取消（放弃发布）"}

        if returncode != 0:
            return {
                "status": "error",
                "src": src_path,
                "dst": final_path,
                "error": f"LibreOffice 返回错误码 {returncode}: {stderr_text.strip()}",
            }

        valid, reason = validate_ooxml_with_part(staged_target, required_part)
        if not valid:
            return {
                "status": "error",
                "src": src_path,
                "dst": final_path,
                "error": f"输出校验失败: {reason}",
            }

        if cancel_event is not None and cancel_event.is_set():
            return {"status": "cancelled", "src": src_path, "dst": final_path, "error": "任务已取消（放弃发布）"}

        pub_status, pub_msg = publish_without_overwrite(staged_target, final_path)
        if pub_status == "conflict":
            return {"status": "conflict", "src": src_path, "dst": final_path, "error": pub_msg}
        if pub_status != "published":
            return {"status": "error", "src": src_path, "dst": final_path, "error": pub_msg}

        if preserve_timestamps:
            set_file_times_safe(final_path, src_path, log_fn=_log)

        if cancel_event is not None and cancel_event.is_set():
            return {"status": "converted", "original_status": "kept", "src": src_path, "dst": final_path, "error": ""}

        orig_status, orig_detail = handle_original_file(
            src_path,
            source_dir,
            mode=original_mode,
            archive_root=archive_root,
            conversion_succeeded=True,
            target_published=True,
            cancel_event=cancel_event,
        )
        return {
            "status": "converted",
            "original_status": orig_status,
            "original_detail": orig_detail,
            "src": src_path,
            "dst": final_path,
            "error": "" if orig_status != "archive_error" else orig_detail,
        }
    finally:
        if staging_dir:
            cleanup_staging_dir(staging_dir)
        if profile_dir:
            shutil.rmtree(profile_dir, ignore_errors=True)
