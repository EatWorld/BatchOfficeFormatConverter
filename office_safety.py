# -*- coding: utf-8 -*-
"""共享的原件安全保护、目录扫描、临时发布与归档辅助模块（P0）。

仅依赖 Python 标准库；保留时间戳逻辑复用原有 pywin32 调用（惰性导入）。
"""

from dataclasses import dataclass
import errno
import hashlib
import os
import shutil
import tempfile
import time
from typing import Optional, Tuple
import zipfile

APP_VERSION = "2.3.1"
TEMP_DIR_PREFIX = ".bofc_tmp_"
DEFAULT_ARCHIVE_DIR_NAME = "旧格式文件"


@dataclass(frozen=True)
class ConversionConfig:
    """不可变的单次转换任务配置快照。"""

    source_dir: str
    convert_doc: bool
    convert_xls: bool
    preserve_timestamps: bool
    original_mode: str = "keep"  # 'keep' | 'archive' | 'delete'
    archive_dir: Optional[str] = None
    excluded_dirs: Tuple[str, ...] = ()
    export_markdown: bool = False
    markdown_only: bool = False
    markdown_dir: Optional[str] = None


def _norm_real(path):
    return os.path.normcase(os.path.normpath(os.path.realpath(path)))


def is_same_dir(dir_a, dir_b):
    if not dir_a or not dir_b:
        return False
    return _norm_real(dir_a) == _norm_real(dir_b)


def is_subpath(child, parent):
    if not child or not parent:
        return False
    try:
        child_n = _norm_real(child)
        parent_n = _norm_real(parent)
        return os.path.commonpath([child_n, parent_n]) == parent_n
    except ValueError:
        # 不同盘符
        return False


def validate_archive_dir(source_dir, archive_dir):
    """校验归档目录是否合法（禁止归档根目录与输入根目录相同）。"""
    if not archive_dir:
        return True, ""
    if is_same_dir(source_dir, archive_dir):
        return False, "归档目录不能与待转换的输入目录相同"
    return True, ""


def is_temp_dir_name(name):
    return name.startswith(TEMP_DIR_PREFIX)


def is_office_temp_file(filename):
    lower = filename.lower()
    return lower.startswith("~$") or lower.startswith("~")


def should_skip_dir(dirpath, excluded_dirs=None):
    base = os.path.basename(os.path.normpath(dirpath))
    if is_temp_dir_name(base):
        return True
    if not excluded_dirs:
        return False
    for ex in excluded_dirs:
        if ex and is_subpath(dirpath, ex):
            return True
    return False


def _sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _effective_excluded_dirs(source_dir, excluded_dirs):
    """过滤掉作为 source_dir 严格上级目录的排除项，避免误排除全部输入文件。"""
    src_real = _norm_real(source_dir)
    effective = []
    for d in excluded_dirs or []:
        if not d:
            continue
        abs_d = os.path.abspath(d)
        ex_real = _norm_real(abs_d)
        # 若排除目录是输入目录的严格上级目录，不能将输入目录本身整棵排除
        if ex_real != src_real and is_subpath(src_real, ex_real):
            continue
        effective.append(abs_d)
    return effective


def scan_convertible_files(source_dir, include_doc=True, include_xls=True, excluded_dirs=None):
    """统一扫描并过滤待转换文件，供统计总数和实际处理共用。

    排除归档目录、输出/临时目录（.bofc_tmp_*）及 ~$ 临时文件。
    返回列表：[(kind, abs_path), ...]，其中 kind 为 'doc' 或 'xls'。
    """
    results = []
    excluded = _effective_excluded_dirs(source_dir, excluded_dirs)

    for root, dirs, files in os.walk(source_dir):
        # 就地剪枝，避免遍历归档目录和临时目录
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
            lower = name.lower()
            if include_doc and lower.endswith(".doc"):
                results.append(("doc", os.path.normpath(os.path.join(root, name))))
            elif include_xls and lower.endswith(".xls"):
                results.append(("xls", os.path.normpath(os.path.join(root, name))))

    return results


def create_staging_dir(target_path):
    """在目标文件同目录（同卷）创建独立临时目录，并保留目标扩展名。"""
    target_dir = os.path.dirname(os.path.abspath(target_path))
    os.makedirs(target_dir, exist_ok=True)
    staging_dir = tempfile.mkdtemp(prefix=TEMP_DIR_PREFIX, dir=target_dir)
    staged_output = os.path.join(staging_dir, os.path.basename(target_path))
    return staging_dir, staged_output


def cleanup_staging_dir(staging_dir):
    if staging_dir and os.path.isdir(staging_dir):
        shutil.rmtree(staging_dir, ignore_errors=True)


def validate_ooxml_file(path, expected_kind):
    """校验关闭后的 DOCX/XLSX 输出文件：非空、ZIP 完整、包含必需 XML 部件。"""
    if not path or not os.path.isfile(path):
        return False, "输出文件不存在"
    try:
        if os.path.getsize(path) <= 0:
            return False, "输出文件为空"
    except OSError as e:
        return False, f"无法读取输出文件大小: {e}"

    required_part = "word/document.xml" if expected_kind == "doc" else "xl/workbook.xml"
    try:
        with zipfile.ZipFile(path, "r") as zf:
            bad_member = zf.testzip()
            if bad_member is not None:
                return False, f"ZIP 校验损坏（部件: {bad_member}）"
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


def publish_without_overwrite(staged_path, final_path):
    """将已校验的临时文件发布到最终路径，拒绝覆盖已存在目标。

    返回 (status, error_message)，status 为 'published' / 'conflict' / 'error'。
    """
    if os.path.exists(final_path):
        return "conflict", f"目标文件已存在（拒绝覆盖）: {final_path}"
    try:
        # Windows 上同卷 os.rename 在目标已存在时会抛出 FileExistsError，避免 TOCTOU 覆盖
        os.rename(staged_path, final_path)
        return "published", ""
    except FileExistsError:
        return "conflict", f"目标文件在转换期间被其他进程创建（拒绝覆盖）: {final_path}"
    except OSError as e:
        if e.errno == errno.EEXIST or getattr(e, "winerror", None) in (80, 183):
            return "conflict", f"目标文件在转换期间被其他进程创建（拒绝覆盖）: {final_path}"
        return "error", f"发布输出文件失败: {e}"


def build_archive_path(source_dir, src_path, archive_root):
    """保留相对目录结构计算归档目标路径。"""
    rel_path = os.path.relpath(os.path.abspath(src_path), os.path.abspath(source_dir))
    return os.path.normpath(os.path.join(archive_root, rel_path))


def _move_file_no_overwrite(src_path, dst_path):
    """移动文件且严禁覆盖目标文件。目标存在时抛出 FileExistsError。"""
    if os.path.exists(dst_path):
        raise FileExistsError(f"归档目标已存在: {dst_path}")
    try:
        os.rename(src_path, dst_path)
    except FileExistsError:
        raise
    except OSError as e:
        if e.errno == errno.EEXIST or getattr(e, "winerror", None) in (80, 183):
            raise FileExistsError(f"归档目标已存在: {dst_path}") from e
        if e.errno == errno.EXDEV or getattr(e, "winerror", None) == 17:
            # 跨卷：先计算源哈希，原子占位创建目标，复制后校验大小与 SHA-256 一致再删除源文件
            src_size = os.path.getsize(src_path)
            src_hash = _sha256_file(src_path)
            fd = os.open(dst_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            try:
                shutil.copy2(src_path, dst_path)
                if os.path.getsize(dst_path) != src_size:
                    raise IOError("跨卷归档复制后文件大小不一致")
                if _sha256_file(dst_path) != src_hash:
                    raise IOError("跨卷归档复制后 SHA-256 校验不一致")
            except Exception:
                try:
                    os.remove(dst_path)
                except OSError:
                    pass
                raise
            os.remove(src_path)
        else:
            raise


def handle_original_file(
    src_path,
    source_dir,
    *,
    mode="keep",
    archive_root=None,
    conversion_succeeded=False,
    target_published=False,
    cancel_event=None,
):
    """原件处理共享函数。

    只有在本次成功生成、校验并发布输出且任务未取消时，才允许归档或删除原件。
    跳过、失败、取消时必须直接返回，不动原件。

    mode:
      - 'keep'    （默认）保留原件不动
      - 'archive' 归档原件到 archive_root，保留相对目录，同名冲突时保留原件并报错
      - 'delete'  仅在显式确认覆盖/删除模式且本次成功发布时删除原件

    返回 (status, detail):
      status 为 'kept' / 'archived' / 'deleted' / 'archive_error'
    """
    if cancel_event is not None and cancel_event.is_set():
        return "kept", "任务已取消，已保留原件"

    if not conversion_succeeded or not target_published:
        return "kept", "未成功发布新输出，已保留原件"

    if mode == "keep":
        return "kept", "按设置保留原件"

    if mode == "delete":
        if not os.path.exists(src_path):
            return "archive_error", f"原件已不存在，无法删除: {src_path}"
        try:
            os.remove(src_path)
            return "deleted", src_path
        except OSError as e:
            return "archive_error", f"删除原件失败: {e}"

    if mode == "archive":
        if not archive_root:
            return "archive_error", "未指定归档目录，已保留原件"
        ok, reason = validate_archive_dir(source_dir, archive_root)
        if not ok:
            return "archive_error", f"{reason}，已保留原件"
        if not os.path.exists(src_path):
            return "archive_error", f"原件已不存在，无法归档: {src_path}"

        dst_path = build_archive_path(source_dir, src_path, archive_root)
        try:
            os.makedirs(os.path.dirname(dst_path), exist_ok=True)
            _move_file_no_overwrite(src_path, dst_path)
            return "archived", dst_path
        except FileExistsError:
            return "archive_error", f"归档位置已存在同名文件（冲突已保留原件）: {dst_path}"
        except OSError as e:
            return "archive_error", f"归档失败（已保留原件）: {e}"

    return "kept", f"未知原件处理模式 '{mode}'，已安全保留原件"


def set_file_times_safe(target_path, source_path, log_fn=None, max_retries=5, retry_delay=0.5):
    """复用原有时间戳保留逻辑（Windows pywin32），失败仅记录警告不影响成果。"""
    import pywintypes
    import win32con
    import win32file

    def _log(msg):
        if log_fn:
            log_fn(msg)

    for attempt in range(max_retries):
        handle = None
        try:
            source_stat = os.stat(source_path)
            win_creation_time = pywintypes.Time(source_stat.st_ctime)
            win_access_time = pywintypes.Time(source_stat.st_atime)
            win_modify_time = pywintypes.Time(source_stat.st_mtime)

            handle = win32file.CreateFile(
                target_path,
                win32con.GENERIC_WRITE,
                win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE,
                None,
                win32con.OPEN_EXISTING,
                win32con.FILE_ATTRIBUTE_NORMAL,
                None,
            )
            win32file.SetFileTime(handle, win_creation_time, win_access_time, win_modify_time)
            return True
        except pywintypes.error as e:
            if getattr(e, "winerror", None) == 32 and attempt < max_retries - 1:
                time.sleep(retry_delay)
            else:
                _log(f"警告: 无法设置时间戳 {os.path.basename(target_path)}: {e}")
                return False
        except Exception as e:
            _log(f"警告: 设置时间戳时发生错误: {e}")
            return False
        finally:
            if handle is not None:
                try:
                    win32file.CloseHandle(handle)
                except Exception:
                    pass
    return False


def _safe_open_count(app, prog_id):
    """安全查询当前 Office/WPS 实例已打开的文档/工作簿数量。无法确认时返回 None。"""
    try:
        if prog_id == "Word.Application":
            docs = getattr(app, "Documents", None)
            if docs is not None and hasattr(docs, "Count"):
                return int(docs.Count)
        elif prog_id == "Excel.Application":
            books = getattr(app, "Workbooks", None)
            if books is not None and hasattr(books, "Count"):
                return int(books.Count)
    except Exception:
        return None
    return None


def create_isolated_office_app(win32com_client, prog_id, log_fn=None):
    """优先使用 DispatchEx 创建独立 COM 实例，并返回 (app, owns_instance)。

    保守原则：
    - 仅当 DispatchEx 成功创建、初始打开文档数为 0 且窗口未处于可见状态时，
      才标记 owns_instance=True（允许任务结束时 Quit）。
    - 若 DispatchEx 不可用/失败并回退到 Dispatch，或检测到已有打开文档/可见窗口，
      一律标记 owns_instance=False，任务结束时绝不调用 Quit，以免关闭用户正在使用的程序。
    """

    def _log(msg):
        if log_fn:
            log_fn(msg)

    app = None
    used_dispatch_ex = False
    if hasattr(win32com_client, "DispatchEx"):
        try:
            app = win32com_client.DispatchEx(prog_id)
            used_dispatch_ex = True
        except Exception as e:
            _log(f"警告: DispatchEx({prog_id}) 不可用或失败，尝试保守回退 Dispatch（退出时不会关闭实例）: {e}")

    if app is None:
        app = win32com_client.Dispatch(prog_id)
        return app, False

    if not used_dispatch_ex:
        return app, False

    # 保守核查：若返回实例已经可见或已打开文档，视为非独享实例
    try:
        if bool(getattr(app, "Visible", False)):
            _log(f"警告: {prog_id} 返回的实例已处于可见状态，按共享实例保守处理（退出时不会关闭）。")
            return app, False
    except Exception:
        return app, False

    open_count = _safe_open_count(app, prog_id)
    if open_count is None or open_count > 0:
        _log(f"警告: {prog_id} 无法确认实例为空（当前文档数: {open_count}），按共享实例保守处理（退出时不会关闭）。")
        return app, False

    return app, True


def safe_quit_office_app(app, owns_instance, *, prog_id="", log_fn=None):
    """仅当确认由本次任务独享创建且无残留打开文档时，才调用 Quit。"""

    def _log(msg):
        if log_fn:
            log_fn(msg)

    if app is None:
        return False

    if not owns_instance:
        _log(f"提示: 保留非独享或无法确认所有权的 {prog_id or 'Office'} 实例，不执行 Quit。")
        return False

    open_count = _safe_open_count(app, prog_id)
    if open_count is None or open_count > 0:
        _log(f"提示: {prog_id or 'Office'} 实例当前仍有打开文档或无法确认状态（数量: {open_count}），跳过 Quit。")
        return False

    try:
        if prog_id == "Word.Application":
            app.Quit(SaveChanges=0)
        else:
            app.Quit()
        return True
    except Exception as e:
        _log(f"尝试退出 {prog_id or 'Office'} 时发生错误: {e}")
        return False
