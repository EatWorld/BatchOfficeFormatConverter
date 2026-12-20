# -*- coding: utf-8 -*-
"""v2.2 可选本地 Markdown 导出模块（基于 Microsoft MarkItDown 公开 API）。

设计原则：
- 不重复造轮子：只调用公开接口 MarkItDown(enable_plugins=False).convert_local(str(path)).text_content。
- 惰性导入：模块加载时不导入 markitdown，普通 Office 格式转换零额外依赖。
- 防覆盖：导出路径保留完整原文件名（例如 Markdown/甲/合同.doc.md），已存在则跳过。
- 仅本地离线：enable_plugins=False，不启用外部插件或云服务。
"""

import csv
import json
import os
from typing import Dict, List, Optional, Tuple

DEFAULT_MARKDOWN_DIR_NAME = "Markdown"
INSTALL_HINT = 'pip install "markitdown[docx,xls,xlsx]"'
MANIFEST_COLUMNS = (
    "rel_path",
    "engine",
    "office_status",
    "markdown_status",
    "original_status",
    "char_count",
    "output_path",
    "error",
)


def is_markitdown_available() -> bool:
    """检查当前环境是否已安装 markitdown（惰性探测，不缓存失败以支持动态安装）。"""
    try:
        import markitdown  # noqa: F401
        return True
    except ImportError:
        return False


def get_missing_dependency_message() -> str:
    return (
        f"未安装可选依赖 markitdown，无法导出 Markdown。请运行: {INSTALL_HINT} "
        f"(Optional dependency markitdown is not installed. Run: {INSTALL_HINT})"
    )


def build_markdown_output_path(source_dir: str, src_path: str, markdown_root: Optional[str] = None) -> str:
    """计算 Markdown 导出路径，保留完整原扩展名以避免同名冲突。

    示例：
      source_dir = D:\\docs
      src_path   = D:\\docs\\甲\\合同.doc
      输出       = D:\\docs\\Markdown\\甲\\合同.doc.md
    """
    root = markdown_root if markdown_root else os.path.join(source_dir, DEFAULT_MARKDOWN_DIR_NAME)
    rel_path = os.path.relpath(os.path.abspath(src_path), os.path.abspath(source_dir))
    return os.path.normpath(os.path.join(root, rel_path + ".md"))


def scan_markdown_sources(source_dir: str, excluded_dirs=None) -> List[Tuple[str, str]]:
    """扫描支持导出 Markdown 的本地文档（.doc / .docx / .xls / .xlsx）。

    自动排除 .bofc_tmp_*、~$ 临时文件及指定排除目录（含默认 Markdown 输出目录）。
    """
    from office_safety import _effective_excluded_dirs, is_office_temp_file, is_subpath, is_temp_dir_name, should_skip_dir

    results = []
    exts = {
        ".doc": "doc",
        ".docx": "docx",
        ".xls": "xls",
        ".xlsx": "xlsx",
    }
    excluded = _effective_excluded_dirs(source_dir, excluded_dirs)

    for root, dirs, files in os.walk(source_dir):
        dirs[:] = sorted(
            d for d in dirs
            if not is_temp_dir_name(d)
            and not any(is_subpath(os.path.join(root, d), ex) for ex in excluded)
        )
        if should_skip_dir(root, excluded):
            continue
        for name in sorted(files):
            if is_office_temp_file(name):
                continue
            ext = os.path.splitext(name)[1].lower()
            if ext in exts:
                results.append((exts[ext], os.path.normpath(os.path.join(root, name))))
    return results


def _write_text_no_overwrite(output_path: str, content: str) -> Tuple[str, str]:
    """原子创建并写入 Markdown 文件，若已存在则拒绝覆盖。"""
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    try:
        fd = os.open(output_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
    except FileExistsError:
        return "skipped_exists", f"目标 Markdown 已存在（拒绝覆盖）: {output_path}"
    except OSError as e:
        return "failed", f"创建 Markdown 文件失败: {e}"

    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(content)
        return "exported", ""
    except Exception as e:
        try:
            os.remove(output_path)
        except OSError:
            pass
        return "failed", f"写入 Markdown 内容失败: {e}"


def make_manifest_record(
    *,
    source_dir: str,
    src_path: str,
    engine: str = "markitdown",
    office_status: str = "skipped",
    markdown_status: str = "skipped",
    original_status: str = "kept",
    char_count: int = 0,
    output_path: str = "",
    error: str = "",
) -> Dict[str, object]:
    rel_path = os.path.relpath(os.path.abspath(src_path), os.path.abspath(source_dir))
    return {
        "rel_path": rel_path,
        "engine": engine,
        "office_status": office_status,
        "markdown_status": markdown_status,
        "original_status": original_status,
        "char_count": int(char_count),
        "output_path": output_path,
        "error": error,
    }


def export_file_to_markdown(
    input_path: str,
    source_dir: str,
    *,
    original_src_path: Optional[str] = None,
    markdown_root: Optional[str] = None,
    converter=None,
) -> Dict[str, object]:
    """将单个本地文件（DOCX/XLS/XLSX 等）导出为 Markdown。

    - original_src_path: 若本次复用的是临时/新生成的中间 DOCX/XLSX，传入原始 .doc/.xls 路径以生成正确输出名。
    - converter: 可选注入的 MarkItDown 兼容对象（用于单元测试）。
    """
    src_for_name = original_src_path if original_src_path else input_path
    out_path = build_markdown_output_path(source_dir, src_for_name, markdown_root=markdown_root)

    if os.path.exists(out_path):
        return make_manifest_record(
            source_dir=source_dir,
            src_path=src_for_name,
            markdown_status="skipped_exists",
            output_path=out_path,
            error="目标 Markdown 已存在，已跳过",
        )

    if converter is None:
        try:
            from markitdown import MarkItDown
        except ImportError:
            return make_manifest_record(
                source_dir=source_dir,
                src_path=src_for_name,
                markdown_status="missing_dependency",
                output_path=out_path,
                error=get_missing_dependency_message(),
            )
        converter = MarkItDown(enable_plugins=False)

    try:
        result = converter.convert_local(str(input_path))
        text = getattr(result, "text_content", "") or ""
    except Exception as e:
        return make_manifest_record(
            source_dir=source_dir,
            src_path=src_for_name,
            markdown_status="failed",
            output_path=out_path,
            error=f"MarkItDown 提取失败: {e}",
        )

    stripped = text.strip()
    if stripped == "b''":
        # markitdown 0.1.x 在部分空 DOCX 下可能返回字面量 "b''"
        stripped = ""
    char_count = len(stripped)
    if char_count == 0:
        return make_manifest_record(
            source_dir=source_dir,
            src_path=src_for_name,
            markdown_status="needs_review",
            char_count=0,
            output_path=out_path,
            error="提取文本为空（可能为纯图片或扫描件，待检查）",
        )

    status, err = _write_text_no_overwrite(out_path, text)
    return make_manifest_record(
        source_dir=source_dir,
        src_path=src_for_name,
        markdown_status=status,
        char_count=char_count,
        output_path=out_path,
        error=err,
    )


def write_manifest_files(records: List[Dict[str, object]], markdown_root: str) -> Tuple[str, str]:
    """在 Markdown 输出目录下写入 JSON 与 CSV 导出清单（不覆盖已有文件时加时间戳后缀）。"""
    os.makedirs(markdown_root, exist_ok=True)
    json_path = os.path.join(markdown_root, "markdown_manifest.json")
    csv_path = os.path.join(markdown_root, "markdown_manifest.csv")
    if os.path.exists(json_path) or os.path.exists(csv_path):
        import time
        stamp = time.strftime("%Y%m%d_%H%M%S")
        json_path = os.path.join(markdown_root, f"markdown_manifest_{stamp}.json")
        csv_path = os.path.join(markdown_root, f"markdown_manifest_{stamp}.csv")

    with open(json_path, "w", encoding="utf-8") as jf:
        json.dump(records, jf, ensure_ascii=False, indent=2)

    with open(csv_path, "w", encoding="utf-8-sig", newline="") as cf:
        writer = csv.DictWriter(cf, fieldnames=list(MANIFEST_COLUMNS))
        writer.writeheader()
        for row in records:
            writer.writerow({col: row.get(col, "") for col in MANIFEST_COLUMNS})

    return json_path, csv_path
