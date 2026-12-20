import argparse
import os
import win32com.client
import pythoncom

from office_safety import (
    APP_VERSION,
    DEFAULT_ARCHIVE_DIR_NAME,
    cleanup_staging_dir,
    create_isolated_office_app,
    create_staging_dir,
    handle_original_file,
    publish_without_overwrite,
    safe_quit_office_app,
    scan_convertible_files,
    set_file_times_safe,
    validate_archive_dir,
    validate_ooxml_file,
)


def set_file_times(target_path, source_path):
    return set_file_times_safe(target_path, source_path, log_fn=print)


def create_old_files_folder(source_directory):
    old_files_path = os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)
    if not os.path.exists(old_files_path):
        try:
            os.makedirs(old_files_path)
            print(f"创建文件夹: {old_files_path}")
        except OSError as e:
            print(f"错误：无法创建文件夹 '{old_files_path}': {e}")
            return None
    else:
        print(f"文件夹 '{old_files_path}' 已存在.")
    return old_files_path


def _resolve_archive_mode(source_directory, old_files_path):
    if not old_files_path:
        return "keep", None
    ok, reason = validate_archive_dir(source_directory, old_files_path)
    if not ok:
        print(f"错误: {reason}，本次将安全保留所有原件。")
        return "keep", None
    return "archive", old_files_path


def convert_doc_to_docx(source_directory, old_files_path=None):
    print("开始处理 DOC 文件...")
    mode, archive_root = _resolve_archive_mode(source_directory, old_files_path)
    excluded_dirs = [archive_root] if archive_root else [os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)]
    targets = scan_convertible_files(source_directory, include_doc=True, include_xls=False, excluded_dirs=excluded_dirs)
    stats = {"converted": 0, "skipped": 0, "errors": 0, "conflicts": 0, "archive_errors": 0}
    if not targets:
        print("未找到需要转换的 DOC 文件，不启动 Word/WPS。")
        return stats

    word_app = None
    owns_word = False
    try:
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        word_app, owns_word = create_isolated_office_app(win32com.client, "Word.Application", log_fn=print)
        if not owns_word:
            print(
                "错误: 无法确认 Word/WPS 实例为本次任务独享，已安全停止 DOC 转换。"
                "请先保存并关闭已打开的 Word/WPS 后重试。"
                " (Cannot confirm exclusive Word/WPS instance. Please save and close it, then retry.)"
            )
            stats["errors"] += len(targets)
            return stats
        word_app.Visible = False
        word_app.DisplayAlerts = 0

        for _, doc_file_path in targets:
            base, _ = os.path.splitext(doc_file_path)
            docx_file_path = base + ".docx"
            print(f"尝试处理 {doc_file_path} ...")

            if not os.path.exists(doc_file_path):
                print(f"跳过（文件不存在）: {doc_file_path}")
                stats["skipped"] += 1
                continue

            if os.path.exists(docx_file_path):
                print(f"警告: 目标文件 {docx_file_path} 已存在。跳过转换（保留原件）。")
                stats["skipped"] += 1
                continue

            doc = None
            staging_dir = None
            converted_ok = False
            published_ok = False

            try:
                staging_dir, staged_output = create_staging_dir(docx_file_path)
                print(f"正在转换 {doc_file_path} 为 {docx_file_path} ...")
                doc = word_app.Documents.Open(doc_file_path, ReadOnly=True, PasswordDocument="")
                doc.SaveAs2(staged_output, FileFormat=12)  # wdFormatXMLDocument = 12
                doc.Close(SaveChanges=0)
                doc = None

                valid, reason = validate_ooxml_file(staged_output, "doc")
                if not valid:
                    print(f"错误: 转换输出校验失败 {doc_file_path}: {reason}。原件已保留。")
                    stats["errors"] += 1
                    continue

                pub_status, pub_msg = publish_without_overwrite(staged_output, docx_file_path)
                if pub_status == "conflict":
                    print(f"冲突: {pub_msg}。原件已保留。")
                    stats["conflicts"] += 1
                    continue
                if pub_status != "published":
                    print(f"错误: {pub_msg}。原件已保留。")
                    stats["errors"] += 1
                    continue

                converted_ok = True
                published_ok = True
                stats["converted"] += 1
                print(f"转换成功: {docx_file_path}")
                set_file_times(docx_file_path, doc_file_path)

            except pythoncom.com_error as ce:
                error_message = str(ce).lower()
                hresult = getattr(ce, "hresult", 0)
                password_keywords = ["password", "密码", "protected", "-2146824422", "-2146822422", "incorrect password", "incorrect document password"]
                office_problem_keywords = ["office检测到此文件存在一个问题", "office has detected a problem with this file"]
                if any(k in error_message for k in password_keywords) or hresult in (-2146824422, -2146822422):
                    print(f"文件 {doc_file_path} 受密码保护或打开时需要密码，跳过转换。原件已保留。")
                    stats["skipped"] += 1
                elif any(k in error_message for k in office_problem_keywords) or hresult == -2147352567:
                    print(f"文件 {doc_file_path} Office检测到问题或无法打开，跳过转换。原件已保留。")
                    stats["skipped"] += 1
                else:
                    print(f"处理文件 {doc_file_path} 时发生COM错误: {ce}。原件已保留。")
                    stats["errors"] += 1
            except Exception as e:
                print(f"处理文件 {doc_file_path} 失败: {e}。原件已保留。")
                stats["errors"] += 1
            finally:
                if doc:
                    try:
                        doc.Close(SaveChanges=0)
                    except Exception as e_close:
                        print(f"关闭文档 {os.path.basename(doc_file_path)} 时额外出错: {e_close}")
                if staging_dir:
                    cleanup_staging_dir(staging_dir)

            if converted_ok and published_ok:
                status, detail = handle_original_file(
                    doc_file_path,
                    source_directory,
                    mode=mode,
                    archive_root=archive_root,
                    conversion_succeeded=converted_ok,
                    target_published=published_ok,
                )
                if status == "archived":
                    print(f"归档成功: {doc_file_path} -> {detail}")
                elif status == "archive_error":
                    stats["archive_errors"] += 1
                    print(f"归档失败: {detail}")

    except pythoncom.com_error as e_dispatch:
        print(f"初始化Word Dispatch或Word全局操作时出错: {e_dispatch}")
    except Exception as e:
        print(f"初始化Word或处理DOC文件时发生未知错误: {e}")
    finally:
        safe_quit_office_app(word_app, owns_word, prog_id="Word.Application", log_fn=print)
        pythoncom.CoUninitialize()
    return stats


def convert_xls_to_xlsx(source_directory, old_files_path=None):
    print("开始处理 XLS 文件...")
    mode, archive_root = _resolve_archive_mode(source_directory, old_files_path)
    excluded_dirs = [archive_root] if archive_root else [os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)]
    targets = scan_convertible_files(source_directory, include_doc=False, include_xls=True, excluded_dirs=excluded_dirs)
    stats = {"converted": 0, "skipped": 0, "errors": 0, "conflicts": 0, "archive_errors": 0}
    if not targets:
        print("未找到需要转换的 XLS 文件，不启动 Excel/WPS。")
        return stats

    excel_app = None
    owns_excel = False
    try:
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        excel_app, owns_excel = create_isolated_office_app(win32com.client, "Excel.Application", log_fn=print)
        if not owns_excel:
            print(
                "错误: 无法确认 Excel/WPS 实例为本次任务独享，已安全停止 XLS 转换。"
                "请先保存并关闭已打开的 Excel/WPS 后重试。"
                " (Cannot confirm exclusive Excel/WPS instance. Please save and close it, then retry.)"
            )
            stats["errors"] += len(targets)
            return stats
        try:
            excel_app.DisplayAlerts = False
        except pythoncom.com_error as e_alerts:
            print(f"警告: 无法设置Excel的DisplayAlerts属性: {e_alerts}. 尝试继续...")

        for _, xls_file_path in targets:
            base, _ = os.path.splitext(xls_file_path)
            xlsx_file_path = base + ".xlsx"
            print(f"尝试处理 {xls_file_path} ...")

            if not os.path.exists(xls_file_path):
                print(f"跳过（文件不存在）: {xls_file_path}")
                stats["skipped"] += 1
                continue

            if os.path.exists(xlsx_file_path):
                print(f"警告: 目标文件 {xlsx_file_path} 已存在。跳过转换（保留原件）。")
                stats["skipped"] += 1
                continue

            workbook = None
            staging_dir = None
            converted_ok = False
            published_ok = False

            try:
                staging_dir, staged_output = create_staging_dir(xlsx_file_path)
                print(f"正在转换 {xls_file_path} 为 {xlsx_file_path} ...")
                workbook = excel_app.Workbooks.Open(
                    xls_file_path,
                    UpdateLinks=0,
                    ReadOnly=True,
                    Format=None,
                    Password="",
                    IgnoreReadOnlyRecommended=True,
                    CorruptLoad=1,  # xlRepairFile
                )

                if hasattr(workbook, "HasPassword") and workbook.HasPassword:
                    print(f"文件 {xls_file_path} 打开后仍指示受密码保护，跳过转换。原件已保留。")
                    workbook.Close(SaveChanges=False)
                    workbook = None
                    stats["skipped"] += 1
                    continue

                workbook.SaveAs(staged_output, FileFormat=51)  # xlOpenXMLWorkbook = 51
                workbook.Close(SaveChanges=False)
                workbook = None

                valid, reason = validate_ooxml_file(staged_output, "xls")
                if not valid:
                    print(f"错误: 转换输出校验失败 {xls_file_path}: {reason}。原件已保留。")
                    stats["errors"] += 1
                    continue

                pub_status, pub_msg = publish_without_overwrite(staged_output, xlsx_file_path)
                if pub_status == "conflict":
                    print(f"冲突: {pub_msg}。原件已保留。")
                    stats["conflicts"] += 1
                    continue
                if pub_status != "published":
                    print(f"错误: {pub_msg}。原件已保留。")
                    stats["errors"] += 1
                    continue

                converted_ok = True
                published_ok = True
                stats["converted"] += 1
                print(f"转换成功: {xlsx_file_path}")
                set_file_times(xlsx_file_path, xls_file_path)

            except pythoncom.com_error as ce:
                error_message = str(ce).lower()
                hresult = getattr(ce, "hresult", 0)
                password_keywords = ["password", "密码", "protected", "cannot open the specified file"]
                if any(k in error_message for k in password_keywords) or hresult == -2146827284:
                    print(f"文件 {xls_file_path} 打开/保存时遇到问题（可能受密码保护或格式不受支持），跳过转换。原件已保留。")
                    stats["skipped"] += 1
                elif hresult == -2147352567:
                    print(f"文件 {xls_file_path} Office检测到问题或无法打开，跳过转换。原件已保留。")
                    stats["skipped"] += 1
                else:
                    print(f"处理文件 {xls_file_path} 时发生COM错误: {ce}。原件已保留。")
                    stats["errors"] += 1
            except Exception as e:
                print(f"处理文件 {xls_file_path} 失败: {e}。原件已保留。")
                stats["errors"] += 1
            finally:
                if workbook:
                    try:
                        workbook.Close(SaveChanges=False)
                    except Exception as e_close:
                        print(f"关闭工作簿 {os.path.basename(xls_file_path)} 时额外出错: {e_close}")
                if staging_dir:
                    cleanup_staging_dir(staging_dir)

            if converted_ok and published_ok:
                status, detail = handle_original_file(
                    xls_file_path,
                    source_directory,
                    mode=mode,
                    archive_root=archive_root,
                    conversion_succeeded=converted_ok,
                    target_published=published_ok,
                )
                if status == "archived":
                    print(f"归档成功: {xls_file_path} -> {detail}")
                elif status == "archive_error":
                    stats["archive_errors"] += 1
                    print(f"归档失败: {detail}")

    except pythoncom.com_error as e_dispatch:
        print(f"初始化Excel Dispatch或Excel全局操作时出错: {e_dispatch}")
    except Exception as e:
        print(f"初始化Excel或处理XLS文件时发生未知错误: {e}")
    finally:
        safe_quit_office_app(excel_app, owns_excel, prog_id="Excel.Application", log_fn=print)
        pythoncom.CoUninitialize()
    return stats


def main():
    parser = argparse.ArgumentParser(description=f"批量将 DOC/XLS 转换为 DOCX/XLSX v{APP_VERSION}（默认保留原件）")
    parser.add_argument("--version", action="version", version=f"BatchOfficeFormatConverter v{APP_VERSION}")
    parser.add_argument("--dir", dest="source_dir", default=os.path.dirname(os.path.abspath(__file__)), help="待转换目录路径")
    parser.add_argument("--archive", action="store_true", help="将本次成功转换并校验发布的原件归档（保留相对目录）")
    parser.add_argument("--archive-dir", default=None, help="自定义归档根目录（需配合 --archive 使用，不能与输入目录相同）")
    args = parser.parse_args()

    source_dir = os.path.abspath(args.source_dir)
    if not os.path.isdir(source_dir):
        print(f"错误：目录不存在或无效: {source_dir}")
        return 1

    print(f"将在以下目录执行操作: {source_dir}")
    old_files_destination = None
    if args.archive:
        if args.archive_dir:
            candidate = os.path.abspath(args.archive_dir)
            ok, reason = validate_archive_dir(source_dir, candidate)
            if not ok:
                print(f"错误：{reason}")
                return 1
            os.makedirs(candidate, exist_ok=True)
            old_files_destination = candidate
        else:
            old_files_destination = create_old_files_folder(source_dir)
            if old_files_destination is None:
                return 1
    else:
        print("原件策略：默认保留原件（如需归档请加 --archive）。")

    doc_stats = convert_doc_to_docx(source_dir, old_files_destination)
    xls_stats = convert_xls_to_xlsx(source_dir, old_files_destination)
    print(
        f"汇总：成功 {doc_stats['converted'] + xls_stats['converted']} | "
        f"跳过 {doc_stats['skipped'] + xls_stats['skipped']} | "
        f"冲突 {doc_stats['conflicts'] + xls_stats['conflicts']} | "
        f"转换错误 {doc_stats['errors'] + xls_stats['errors']} | "
        f"归档失败 {doc_stats['archive_errors'] + xls_stats['archive_errors']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
