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


def convert_doc_to_docx(source_directory, old_files_path=None, *, fresh_outputs=None, excluded_extra=None):
    print("开始处理 DOC 文件...")
    mode, archive_root = _resolve_archive_mode(source_directory, old_files_path)
    excluded_dirs = [archive_root] if archive_root else [os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)]
    if excluded_extra:
        excluded_dirs.extend(excluded_extra)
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
                if fresh_outputs is not None:
                    fresh_outputs[os.path.normpath(doc_file_path)] = os.path.normpath(docx_file_path)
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


def convert_xls_to_xlsx(source_directory, old_files_path=None, *, fresh_outputs=None, excluded_extra=None):
    print("开始处理 XLS 文件...")
    mode, archive_root = _resolve_archive_mode(source_directory, old_files_path)
    excluded_dirs = [archive_root] if archive_root else [os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME)]
    if excluded_extra:
        excluded_dirs.extend(excluded_extra)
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
                if fresh_outputs is not None:
                    fresh_outputs[os.path.normpath(xls_file_path)] = os.path.normpath(xlsx_file_path)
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


def export_markdown_batch(
    source_directory,
    markdown_root=None,
    *,
    only_markdown=False,
    fresh_outputs=None,
    excluded_dirs=None,
    converter=None,
    log_fn=print,
):
    """批量导出本地 Markdown（仅在显式启用时调用，绝不自动移动/删除原件）。"""
    from markdown_exporter import (
        DEFAULT_MARKDOWN_DIR_NAME,
        export_file_to_markdown,
        get_missing_dependency_message,
        is_markitdown_available,
        make_manifest_record,
        scan_markdown_sources,
        write_manifest_files,
    )

    md_root = os.path.abspath(markdown_root) if markdown_root else os.path.join(source_directory, DEFAULT_MARKDOWN_DIR_NAME)
    if converter is None and not is_markitdown_available():
        log_fn(f"警告: {get_missing_dependency_message()}")
        return {"exported": 0, "skipped": 0, "needs_review": 0, "failed": 0, "missing_dependency": 1, "records": [], "manifest": ()}

    excluded = list(excluded_dirs or [])
    excluded.append(os.path.join(source_directory, DEFAULT_ARCHIVE_DIR_NAME))
    excluded.append(md_root)
    items = scan_markdown_sources(source_directory, excluded_dirs=excluded)
    fresh = {os.path.normpath(k): os.path.normpath(v) for k, v in (fresh_outputs or {}).items()}

    records = []
    word_app = None
    owns_word = False
    com_inited = False

    def _ensure_word():
        nonlocal word_app, owns_word, com_inited
        if word_app is not None:
            return word_app, owns_word
        import pythoncom
        import win32com.client

        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        com_inited = True
        word_app, owns_word = create_isolated_office_app(win32com.client, "Word.Application", log_fn=log_fn)
        if not owns_word:
            return None, False
        word_app.Visible = False
        word_app.DisplayAlerts = 0
        return word_app, True

    try:
        for kind, src_path in items:
            norm_src = os.path.normpath(src_path)
            if kind == "doc":
                if norm_src in fresh:
                    rec = export_file_to_markdown(
                        fresh[norm_src],
                        source_directory,
                        original_src_path=norm_src,
                        markdown_root=md_root,
                        converter=converter,
                    )
                    rec["office_status"] = "converted"
                    records.append(rec)
                elif only_markdown:
                    app, ok = _ensure_word()
                    if not ok:
                        records.append(
                            make_manifest_record(
                                source_dir=source_directory,
                                src_path=norm_src,
                                office_status="blocked_shared_instance",
                                markdown_status="failed",
                                error="无法确认 Word/WPS 实例独享，无法为 DOC 生成临时 DOCX",
                            )
                        )
                        continue
                    staging_dir = None
                    doc = None
                    try:
                        tmp_docx_name = os.path.splitext(norm_src)[0] + ".docx"
                        staging_dir, staged_docx = create_staging_dir(tmp_docx_name)
                        doc = app.Documents.Open(norm_src, ReadOnly=True, PasswordDocument="")
                        doc.SaveAs2(staged_docx, FileFormat=12)
                        doc.Close(SaveChanges=0)
                        doc = None
                        valid, reason = validate_ooxml_file(staged_docx, "doc")
                        if not valid:
                            records.append(
                                make_manifest_record(
                                    source_dir=source_directory,
                                    src_path=norm_src,
                                    office_status="failed",
                                    markdown_status="failed",
                                    error=f"临时 DOCX 校验失败: {reason}",
                                )
                            )
                            continue
                        rec = export_file_to_markdown(
                            staged_docx,
                            source_directory,
                            original_src_path=norm_src,
                            markdown_root=md_root,
                            converter=converter,
                        )
                        rec["office_status"] = "temp_converted"
                        records.append(rec)
                    except Exception as e:
                        records.append(
                            make_manifest_record(
                                source_dir=source_directory,
                                src_path=norm_src,
                                office_status="failed",
                                markdown_status="failed",
                                error=str(e),
                            )
                        )
                    finally:
                        if doc:
                            try:
                                doc.Close(SaveChanges=0)
                            except Exception:
                                pass
                        if staging_dir:
                            cleanup_staging_dir(staging_dir)
                else:
                    # 严格禁止将来源不明的旧 DOCX 作为本次中间文件
                    records.append(
                        make_manifest_record(
                            source_dir=source_directory,
                            src_path=norm_src,
                            office_status="skipped_existing_or_failed",
                            markdown_status="skipped_no_fresh_output",
                            error="未产生本次已验证 DOCX，不使用来源不明的旧目标文件",
                        )
                    )
            elif kind == "xls":
                target_for_md = fresh.get(norm_src, norm_src)
                office_st = "converted" if norm_src in fresh else "skipped"
                rec = export_file_to_markdown(
                    target_for_md,
                    source_directory,
                    original_src_path=norm_src,
                    markdown_root=md_root,
                    converter=converter,
                )
                rec["office_status"] = office_st
                records.append(rec)
            else:
                # docx / xlsx 直接提取
                rec = export_file_to_markdown(
                    norm_src,
                    source_directory,
                    original_src_path=norm_src,
                    markdown_root=md_root,
                    converter=converter,
                )
                rec["office_status"] = "skipped_modern_format"
                records.append(rec)
    finally:
        if word_app is not None:
            safe_quit_office_app(word_app, owns_word, prog_id="Word.Application", log_fn=log_fn)
        if com_inited:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    manifest_paths = write_manifest_files(records, md_root) if records else ()
    summary = {
        "exported": sum(1 for r in records if r["markdown_status"] == "exported"),
        "skipped": sum(1 for r in records if str(r["markdown_status"]).startswith("skipped")),
        "needs_review": sum(1 for r in records if r["markdown_status"] == "needs_review"),
        "failed": sum(1 for r in records if r["markdown_status"] in ("failed", "missing_dependency")),
        "missing_dependency": sum(1 for r in records if r["markdown_status"] == "missing_dependency"),
        "records": records,
        "manifest": manifest_paths,
    }
    log_fn(
        f"Markdown 导出汇总：成功 {summary['exported']} | 跳过 {summary['skipped']} | "
        f"待检查 {summary['needs_review']} | 失败 {summary['failed']}"
    )
    return summary


def main():
    parser = argparse.ArgumentParser(description=f"批量将 DOC/XLS 转换为 DOCX/XLSX v{APP_VERSION}（默认保留原件）")
    parser.add_argument("--version", action="version", version=f"BatchOfficeFormatConverter v{APP_VERSION}")
    parser.add_argument("--dir", dest="source_dir", default=os.path.dirname(os.path.abspath(__file__)), help="待转换目录路径")
    parser.add_argument("--archive", action="store_true", help="将本次成功转换并校验发布的原件归档（保留相对目录）")
    parser.add_argument("--archive-dir", default=None, help="自定义归档根目录（需配合 --archive 使用，不能与输入目录相同）")
    parser.add_argument("--markdown", action="store_true", help="升级 Office 格式的同时导出本地 Markdown（需 markitdown）")
    parser.add_argument("--markdown-only", action="store_true", help="仅导出本地 Markdown，不发布 DOCX/XLSX 且不移动原件")
    parser.add_argument("--markdown-dir", default=None, help="自定义 Markdown 输出目录（默认为 <输入目录>/Markdown）")
    parser.add_argument("--engine", choices=("office", "libreoffice"), default="office", help="转换引擎：office（默认 COM）或 libreoffice（支持 WPS/ET/DPS/PPT）")
    parser.add_argument("--soffice", default=None, help="显式指定 LibreOffice soffice 可执行文件路径")
    args = parser.parse_args()

    source_dir = os.path.abspath(args.source_dir)
    if not os.path.isdir(source_dir):
        print(f"错误：目录不存在或无效: {source_dir}")
        return 1

    print(f"将在以下目录执行操作: {source_dir}")
    if args.markdown_only:
        export_markdown_batch(
            source_dir,
            markdown_root=args.markdown_dir,
            only_markdown=True,
        )
        return 0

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

    fresh_outputs = {} if args.markdown else None
    excluded_extra = [os.path.abspath(args.markdown_dir)] if args.markdown_dir else None
    if args.engine == "libreoffice":
        from libreoffice_backend import LIBREOFFICE_FILTERS, convert_single_with_libreoffice, discover_soffice
        from office_safety import is_office_temp_file, is_subpath, is_temp_dir_name

        soffice_path = discover_soffice(args.soffice)
        if not soffice_path:
            print("错误：未找到 LibreOffice (soffice)，请先安装 LibreOffice 或通过 --soffice 指定路径。")
            return 1
        print(f"使用 LibreOffice 引擎: {soffice_path}")
        excluded = [old_files_destination] if old_files_destination else [os.path.join(source_dir, DEFAULT_ARCHIVE_DIR_NAME)]
        if args.markdown_dir:
            excluded.append(os.path.abspath(args.markdown_dir))
        lo_stats = {"converted": 0, "skipped": 0, "conflict": 0, "error": 0}
        for root, dirs, files in os.walk(source_dir):
            dirs[:] = sorted(
                d for d in dirs
                if not is_temp_dir_name(d) and not any(is_subpath(os.path.join(root, d), ex) for ex in excluded if ex)
            )
            for name in sorted(files):
                if is_office_temp_file(name):
                    continue
                if os.path.splitext(name)[1].lower() not in LIBREOFFICE_FILTERS:
                    continue
                src_file = os.path.join(root, name)
                res = convert_single_with_libreoffice(
                    src_file,
                    source_dir,
                    soffice_path=soffice_path,
                    original_mode="archive" if old_files_destination else "keep",
                    archive_root=old_files_destination,
                    log_fn=print,
                )
                st = res.get("status")
                if st in lo_stats:
                    lo_stats[st] += 1
                if st == "converted" and fresh_outputs is not None:
                    fresh_outputs[os.path.normpath(src_file)] = os.path.normpath(res["dst"])
        print(f"LibreOffice 汇总：成功 {lo_stats['converted']} | 跳过 {lo_stats['skipped']} | 冲突 {lo_stats['conflict']} | 错误 {lo_stats['error']}")
        if args.markdown:
            export_markdown_batch(
                source_dir,
                markdown_root=args.markdown_dir,
                only_markdown=False,
                fresh_outputs=fresh_outputs,
                excluded_dirs=excluded,
            )
        return 0

    doc_stats = convert_doc_to_docx(source_dir, old_files_destination, fresh_outputs=fresh_outputs, excluded_extra=excluded_extra)
    xls_stats = convert_xls_to_xlsx(source_dir, old_files_destination, fresh_outputs=fresh_outputs, excluded_extra=excluded_extra)
    print(
        f"汇总：成功 {doc_stats['converted'] + xls_stats['converted']} | "
        f"跳过 {doc_stats['skipped'] + xls_stats['skipped']} | "
        f"冲突 {doc_stats['conflicts'] + xls_stats['conflicts']} | "
        f"转换错误 {doc_stats['errors'] + xls_stats['errors']} | "
        f"归档失败 {doc_stats['archive_errors'] + xls_stats['archive_errors']}"
    )
    if args.markdown:
        export_markdown_batch(
            source_dir,
            markdown_root=args.markdown_dir,
            only_markdown=False,
            fresh_outputs=fresh_outputs,
            excluded_dirs=[old_files_destination] if old_files_destination else None,
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
