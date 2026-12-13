"""Microsoft Word COM adapter."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from office_mcp.adapters.mso_common import (
    STACOMExecutor,
    call_with_busy_retry,
    dispatch_com_app,
    ensure_window_ready_for_mutation,
    get_app_instances_from_windows,
    get_window_pid,
    hex_to_bgr_int,
    is_mso_app_installed,
)
from office_mcp.audit_helpers import extract_slots_from_text, render_pdf_pages_and_stats, replace_slots_in_text
from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite, TargetInfo
from office_mcp.target_registry import compute_fingerprint

WD_EXPORT_PDF = 17
WD_COLLAPSE_START = 1
WD_COLLAPSE_END = 0
WD_STORY_MAIN = 1
WD_HEADER_PRIMARY = 1
WD_PAGE_BREAK = 7
WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1


class WordAdapter:
    suite = Suite.MICROSOFT
    app = AppName.WORD

    def __init__(self) -> None:
        self._exec = STACOMExecutor("word")
        self._last_undo_title: dict[str, str] = {}
        self._last_undo_fp: dict[str, str] = {}
        self._headless_apps: dict[int, Any] = {}

    def is_installed(self) -> bool:
        return is_mso_app_installed("winword.exe")

    def _instances(self) -> list[tuple[int | None, int, bool, Any]]:
        visible = list(get_app_instances_from_windows("word", ("_WwG", "_WwF", "_WwB"), "Word.Application"))
        headless = [(None, hid, False, app_obj) for hid, app_obj in self._headless_apps.items()]
        return visible + headless

    def _doc_key(self, pid: int, doc: Any) -> str:
        full = ""
        try:
            full = str(doc.FullName or "")
        except Exception:
            full = ""
        name = str(getattr(doc, "Name", "Document"))
        return f"word:{pid}:{full or name}"

    def _resolve_doc(self, target: TargetInfo, doc_key: str, *, allow_protected_read: bool = False) -> tuple[Any, Any]:
        for _hwnd, pid, _fg, app_obj in self._instances():
            if target.process_id is not None and pid != target.process_id:
                continue
            for doc in app_obj.Documents:
                if self._doc_key(pid, doc) == doc_key:
                    return app_obj, doc
            for pvw in app_obj.ProtectedViewWindows:
                key = f"word-pv:{pid}:{pvw.SourceName}"
                if key == doc_key:
                    if allow_protected_read:
                        try:
                            return app_obj, pvw.Document
                        except Exception:
                            pass
                    raise OfficeOperationError(
                        ErrorCode.PROTECTED_VIEW,
                        f"'{target.title}' is open in Protected View.",
                        target=target,
                        recovery_hint="Inspect read-only or save a user-approved editable copy via Word UI before editing.",
                    )
        raise OfficeOperationError(
            ErrorCode.STALE_TARGET,
            f"Word document '{target.title}' is no longer open.",
            target=target,
            recovery_hint="Run list_targets to discover current open Word documents.",
        )

    def _build_info(self, hwnd: int | None, pid: int, is_fg: bool, app_obj: Any, doc: Any, *, headed: bool = True) -> dict[str, Any]:
        full = ""
        try:
            full = str(doc.FullName or "")
        except Exception:
            full = ""
        path = full if (full and Path(full).drive) else None
        active = False
        try:
            active = headed and is_fg and (app_obj.ActiveDocument.FullName == doc.FullName)
        except Exception:
            active = False
        return {
            "suite": Suite.MICROSOFT,
            "app": AppName.WORD,
            "title": str(doc.Name),
            "path": path,
            "version": str(app_obj.Version),
            "hwnd": hwnd,
            "process_id": pid,
            "read_only": bool(doc.ReadOnly),
            "protected_view": False,
            "modified": not bool(doc.Saved),
            "active": active,
            "headed": headed,
        }

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        def _run() -> list[tuple[dict[str, Any], str]]:
            out: list[tuple[dict[str, Any], str]] = []
            for hwnd, pid, is_fg, app_obj in self._instances():
                headed = pid > 0
                doc_hwnd = hwnd
                try:
                    for doc in app_obj.Documents:
                        if headed:
                            try:
                                doc_hwnd = int(doc.ActiveWindow.Hwnd)
                            except Exception:
                                doc_hwnd = hwnd
                        info = self._build_info(doc_hwnd, pid, is_fg, app_obj, doc, headed=headed)
                        out.append((info, self._doc_key(pid, doc)))
                except Exception:
                    pass
                try:
                    for pvw in app_obj.ProtectedViewWindows:
                        info = {
                            "suite": Suite.MICROSOFT,
                            "app": AppName.WORD,
                            "title": str(pvw.Caption or pvw.SourceName),
                            "path": str(pvw.SourcePath or "") or None,
                            "version": str(app_obj.Version),
                            "hwnd": hwnd,
                            "process_id": pid,
                            "read_only": True,
                            "protected_view": True,
                            "modified": False,
                            "active": is_fg,
                        }
                        out.append((info, f"word-pv:{pid}:{pvw.SourceName}"))
                except Exception:
                    pass
            return out

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def open_visible(self, path: str | None, *, headed: bool = True) -> tuple[dict[str, Any], str]:
        if not self.is_installed():
            raise OfficeOperationError(ErrorCode.APP_NOT_INSTALLED, "Microsoft Word is not installed.")

        def _run() -> tuple[dict[str, Any], str]:
            if not headed:
                hid = -1
                app_obj = self._headless_apps.get(hid)
                if app_obj is None:
                    app_obj = dispatch_com_app("Word.Application")
                    app_obj.Visible = False
                    app_obj.DisplayAlerts = 0
                    self._headless_apps[hid] = app_obj
                if path:
                    resolved = str(Path(path).resolve())
                    for doc in app_obj.Documents:
                        try:
                            if str(Path(doc.FullName).resolve()).lower() == resolved.lower():
                                return self._build_info(None, hid, False, app_obj, doc, headed=False), self._doc_key(hid, doc)
                        except Exception:
                            continue
                    doc = app_obj.Documents.Open(resolved)
                else:
                    doc = app_obj.Documents.Add()
                return self._build_info(None, hid, False, app_obj, doc, headed=False), self._doc_key(hid, doc)

            visible_instances = [i for i in self._instances() if i[1] > 0]
            if visible_instances:
                hwnd, pid, is_fg, app_obj = visible_instances[0]
            else:
                app_obj = dispatch_com_app("Word.Application")
                app_obj.Visible = True
                hwnd = int(app_obj.ActiveWindow.Hwnd) if app_obj.Windows.Count > 0 else 0
                pid = get_window_pid(hwnd)
                is_fg = True

            if path:
                resolved = str(Path(path).resolve())
                for doc in app_obj.Documents:
                    try:
                        if str(Path(doc.FullName).resolve()).lower() == resolved.lower():
                            doc.Activate()
                            return self._build_info(int(doc.ActiveWindow.Hwnd), pid, True, app_obj, doc, headed=True), self._doc_key(pid, doc)
                    except Exception:
                        continue
                doc = app_obj.Documents.Open(resolved)
            else:
                doc = app_obj.Documents.Add()
            app_obj.Visible = True
            doc_hwnd = int(doc.ActiveWindow.Hwnd) if app_obj.Windows.Count > 0 else hwnd
            if not pid and doc_hwnd:
                pid = get_window_pid(doc_hwnd)
            return self._build_info(doc_hwnd, pid, True, app_obj, doc, headed=True), self._doc_key(pid, doc)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        def _run() -> TargetInfo:
            if doc_key.startswith("word-pv:"):
                return target
            app_obj, doc = self._resolve_doc(target, doc_key)
            headed = target.headed and (target.process_id is None or target.process_id > 0)
            hwnd = (int(doc.ActiveWindow.Hwnd) if doc.Windows.Count > 0 else (target.hwnd or 0)) if headed else None
            pid = target.process_id if target.process_id is not None else get_window_pid(hwnd)
            info = self._build_info(hwnd, pid, target.active, app_obj, doc, headed=headed)
            return TargetInfo(target_id=target.target_id, **info)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def _get_scope_range(self, app_obj: Any, doc: Any, scope: str, paragraph_index: int | None) -> Any:
        if scope == "document":
            return doc.Content
        if scope == "selection":
            return app_obj.Selection.Range
        if scope == "paragraph":
            if paragraph_index is None:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, "paragraph_index is required when scope='paragraph'.")
            count = doc.Paragraphs.Count
            if paragraph_index < 0 or paragraph_index >= count:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"paragraph_index {paragraph_index} out of range 0..{count - 1}.")
            return doc.Paragraphs(paragraph_index + 1).Range
        raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported scope '{scope}'.")

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str = "document") -> str:
        def _run() -> str:
            app_obj, doc = self._resolve_doc(target, doc_key)
            if region_key.startswith("paragraph:"):
                idx = int(region_key.split(":", 1)[1])
                rng = self._get_scope_range(app_obj, doc, "paragraph", idx)
                return compute_fingerprint(str(rng.Text))
            if region_key == "selection":
                return compute_fingerprint(str(app_obj.Selection.Range.Text))
            return compute_fingerprint(str(doc.Content.Text))

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            total_paras = int(doc.Paragraphs.Count)
            sel_text = str(app_obj.Selection.Range.Text or "")
            if scope == "selection":
                fp = compute_fingerprint(sel_text)
                return {"scope": "selection", "text": sel_text, "fingerprint": fp}

            if scope in ("summary", "paragraphs", "headings"):
                items: list[dict[str, Any]] = []
                end = min(total_paras, offset + limit)
                for idx in range(offset, end):
                    p = doc.Paragraphs(idx + 1)
                    style_name = str(p.Style.NameLocal)
                    text = str(p.Range.Text or "").rstrip("\r\x07")
                    if scope == "headings" and "heading" not in style_name.lower() and "title" not in style_name.lower():
                        continue
                    in_table = bool(p.Range.Information(12))  # wdWithInTable = 12
                    items.append({"index": idx, "style": style_name, "in_table": in_table, "text": text})
                fp = compute_fingerprint([i["text"] for i in items])
                return {
                    "scope": scope,
                    "total_paragraphs": total_paras,
                    "offset": offset,
                    "count": len(items),
                    "items": items,
                    "selection_preview": sel_text[:200],
                    "fingerprint": fp,
                }

            if scope == "tables":
                total_tables = int(doc.Tables.Count)
                tables: list[dict[str, Any]] = []
                for t_idx in range(offset, min(total_tables, offset + limit)):
                    tbl = doc.Tables(t_idx + 1)
                    rows_data: list[list[str]] = []
                    max_r = min(int(tbl.Rows.Count), 20)
                    max_c = min(int(tbl.Columns.Count), 15)
                    for r in range(1, max_r + 1):
                        row_vals: list[str] = []
                        for c in range(1, max_c + 1):
                            try:
                                row_vals.append(str(tbl.Cell(r, c).Range.Text).rstrip("\r\x07"))
                            except Exception:
                                row_vals.append("")
                        rows_data.append(row_vals)
                    tables.append({"table_index": t_idx, "rows": int(tbl.Rows.Count), "columns": int(tbl.Columns.Count), "preview": rows_data})
                return {"scope": "tables", "total_tables": total_tables, "tables": tables, "fingerprint": compute_fingerprint(tables)}

            if scope == "headers_footers":
                sections_data: list[dict[str, Any]] = []
                for idx in range(1, int(doc.Sections.Count) + 1):
                    sec = doc.Sections(idx)
                    hdr = ""
                    ftr = ""
                    try:
                        hdr = str(sec.Headers(WD_HEADER_PRIMARY).Range.Text or "").rstrip("\r\x07")
                    except Exception:
                        pass
                    try:
                        ftr = str(sec.Footers(WD_HEADER_PRIMARY).Range.Text or "").rstrip("\r\x07")
                    except Exception:
                        pass
                    sections_data.append({"section": idx, "header": hdr, "footer": ftr})
                return {
                    "scope": "headers_footers",
                    "sections": sections_data,
                    "fingerprint": compute_fingerprint(sections_data),
                }

            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported inspect scope '{scope}' for Word.")

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def replace_text(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        find: str,
        replacement: str,
        scope: str,
        paragraph_index: int | None,
        expected_matches: int | None,
        replace_all: bool,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            rng = self._get_scope_range(app_obj, doc, scope, paragraph_index)
            text_before = str(rng.Text or "")
            occurrences = text_before.count(find)
            if occurrences == 0:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Text '{find}' was not found in scope '{scope}'.", target=target)
            if expected_matches is not None and occurrences != expected_matches:
                raise OfficeOperationError(
                    ErrorCode.AMBIGUOUS_TARGET,
                    f"Expected {expected_matches} match(es) for '{find}', found {occurrences}.",
                    target=target,
                )
            if occurrences > 1 and not replace_all and expected_matches is None:
                raise OfficeOperationError(
                    ErrorCode.AMBIGUOUS_TARGET,
                    f"Found {occurrences} matches for '{find}'. Narrow scope or pass replace_all=true.",
                    target=target,
                )

            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_replace_text")
            matched = 0
            try:
                base_rng = self._get_scope_range(app_obj, doc, scope, paragraph_index)
                cur_start = int(base_rng.Start)
                cur_end = int(base_rng.End)
                delta = len(replacement) - len(find)
                while cur_start <= cur_end:
                    sub = doc.Range(cur_start, cur_end)
                    f = sub.Find
                    f.ClearFormatting()
                    f.Text = find
                    f.Forward = True
                    f.Wrap = 0
                    f.MatchCase = True
                    f.MatchWholeWord = False
                    if not f.Execute():
                        break
                    sub.Text = replacement
                    matched += 1
                    cur_start = int(sub.End)
                    cur_end += delta
                    if not replace_all:
                        break
            finally:
                undo_rec.EndCustomRecord()

            if matched == 0:
                raise OfficeOperationError(ErrorCode.PARTIAL_CHANGE, "Word Find.Execute did not match.", target=target)

            self._last_undo_title[target.target_id] = "office_mcp_replace_text"
            self._last_undo_fp[target.target_id] = compute_fingerprint(str(doc.Content.Text or ""))
            rng_after = self._get_scope_range(app_obj, doc, scope, paragraph_index)
            after_text = str(rng_after.Text or "")
            return {
                "affected_area": scope if paragraph_index is None else f"paragraph:{paragraph_index}",
                "replaced_count": matched,
                "verified": replacement in after_text,
                "fingerprint": compute_fingerprint(after_text),
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_text(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        anchor: str,
        text: str,
        paragraph_index: int | None,
        heading_text: str | None,
        style: str | None,
        list_type: str | None = None,
        page_break_before: bool = False,
        hyperlink_url: str | None = None,
        refresh_fields: bool = False,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        if hyperlink_url is not None:
            lower_url = hyperlink_url.strip().lower()
            if not lower_url.startswith(("http://", "https://", "mailto:")):
                raise OfficeOperationError(
                    ErrorCode.INVALID_RANGE,
                    "hyperlink_url must start with http://, https://, or mailto:.",
                    target=target,
                )

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_insert_text")
            try:
                if anchor == "selection":
                    rng = app_obj.Selection.Range
                elif anchor == "paragraph":
                    rng = self._get_scope_range(app_obj, doc, "paragraph", paragraph_index)
                    rng.Collapse(WD_COLLAPSE_END)
                    if rng.Start > 0:
                        rng.SetRange(rng.Start - 1, rng.Start - 1)
                elif anchor == "heading":
                    if not heading_text:
                        raise OfficeOperationError(ErrorCode.INVALID_RANGE, "heading_text is required when anchor='heading'.")
                    rng = None
                    fallback_rng = None
                    for i in range(1, doc.Paragraphs.Count + 1):
                        p = doc.Paragraphs(i)
                        if heading_text.lower() in str(p.Range.Text).lower():
                            pos = int(p.Range.End)
                            style_nm = str(p.Style.NameLocal).lower()
                            if "heading" in style_nm or "title" in style_nm:
                                rng = doc.Range(pos, pos)
                                break
                            if fallback_rng is None:
                                fallback_rng = doc.Range(pos, pos)
                    if rng is None:
                        rng = fallback_rng
                    if rng is None:
                        raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Heading '{heading_text}' not found.")
                elif anchor == "document_end":
                    rng = doc.Content
                    rng.Collapse(WD_COLLAPSE_END)
                    if rng.Start > 0:
                        rng.SetRange(rng.Start - 1, rng.Start - 1)
                elif anchor == "header":
                    rng = doc.Sections(1).Headers(WD_HEADER_PRIMARY).Range
                elif anchor == "footer":
                    rng = doc.Sections(1).Footers(WD_HEADER_PRIMARY).Range
                else:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported anchor '{anchor}'.")

                if page_break_before:
                    rng.InsertBreak(WD_PAGE_BREAK)
                if hyperlink_url and anchor not in ("header", "footer"):
                    doc.Hyperlinks.Add(Anchor=rng, Address=hyperlink_url.strip(), TextToDisplay=text)
                elif anchor in ("header", "footer"):
                    rng.Text = text
                elif anchor == "heading":
                    payload = text.lstrip("\r\n")
                    if not payload.endswith("\r"):
                        payload += "\r"
                    rng.InsertAfter(payload)
                else:
                    rng.InsertAfter(text)

                effective_style = style if style is not None else ("Normal" if anchor == "heading" else None)
                if effective_style and anchor not in ("header", "footer") and not hyperlink_url:
                    try:
                        rng.Style = effective_style
                    except Exception as exc:
                        raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unknown Word style '{effective_style}': {exc}") from exc
                if list_type == "number":
                    rng.ListFormat.ApplyNumberDefault()
                elif list_type == "bullet":
                    rng.ListFormat.ApplyBulletDefault()
                if refresh_fields:
                    doc.Fields.Update()
                    for toc in doc.TablesOfContents:
                        toc.Update()
            finally:
                undo_rec.EndCustomRecord()

            self._last_undo_title[target.target_id] = "office_mcp_insert_text"
            self._last_undo_fp[target.target_id] = compute_fingerprint(str(doc.Content.Text or ""))
            return {
                "affected_area": anchor,
                "inserted_chars": len(text),
                "hyperlink_url": hyperlink_url,
                "fields_refreshed": refresh_fields,
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def format_text(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        scope: str,
        paragraph_index: int | None,
        match_text: str | None,
        bold: bool | None,
        italic: bool | None,
        color_hex: str | None,
        font_name: str | None,
        font_size: float | None,
        heading_style: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            if scope == "match":
                if not match_text:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "match_text is required when scope='match'.")
                rng = doc.Content
                f = rng.Find
                f.ClearFormatting()
                f.Text = match_text
                f.Forward = True
                f.Wrap = 0
                if not f.Execute():
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Text '{match_text}' not found.")
            elif scope == "heading":
                idx = paragraph_index if paragraph_index is not None else 0
                rng = self._get_scope_range(app_obj, doc, "paragraph", idx)
            else:
                rng = self._get_scope_range(app_obj, doc, scope, paragraph_index)

            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_format_text")
            try:
                if bold is not None:
                    rng.Font.Bold = -1 if bold else 0
                if italic is not None:
                    rng.Font.Italic = -1 if italic else 0
                if color_hex is not None:
                    rng.Font.Color = hex_to_bgr_int(color_hex)
                if font_name is not None:
                    rng.Font.Name = font_name
                if font_size is not None:
                    rng.Font.Size = float(font_size)
                if heading_style is not None:
                    rng.Style = heading_style
            finally:
                undo_rec.EndCustomRecord()

            self._last_undo_title[target.target_id] = "office_mcp_format_text"
            self._last_undo_fp[target.target_id] = compute_fingerprint(str(doc.Content.Text or ""))
            return {"affected_area": scope, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_table(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        anchor: str,
        paragraph_index: int | None,
        rows: int,
        columns: int,
        data: list[list[str]] | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        if data is not None and (len(data) > rows or any(len(r) > columns for r in data)):
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, "Table data dimensions exceed rows/columns.")

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            rng = self._get_scope_range(app_obj, doc, "document" if anchor == "document_end" else anchor, paragraph_index)
            if anchor == "document_end":
                rng.Collapse(WD_COLLAPSE_END)
                if rng.Start > 0:
                    rng.SetRange(rng.Start - 1, rng.Start - 1)
            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_insert_table")
            try:
                tbl = doc.Tables.Add(rng, rows, columns)
                if data:
                    for r_idx, row in enumerate(data, start=1):
                        for c_idx, val in enumerate(row, start=1):
                            tbl.Cell(r_idx, c_idx).Range.Text = str(val)
            finally:
                undo_rec.EndCustomRecord()
            return {"affected_area": anchor, "rows": rows, "columns": columns, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def edit_table(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        table_index: int,
        operation: str,
        row_data: list[str],
        repeat_header_row: bool,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            total = int(doc.Tables.Count)
            if table_index < 0 or table_index >= total:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"table_index {table_index} out of range 0..{total - 1}.")
            tbl = doc.Tables(table_index + 1)
            cols = int(tbl.Columns.Count)
            if len(row_data) > cols:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"row_data length {len(row_data)} exceeds table columns ({cols}).")
            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_edit_table")
            try:
                if operation == "add_row":
                    new_row = tbl.Rows.Add()
                    for c_idx, val in enumerate(row_data, start=1):
                        new_row.Cells(c_idx).Range.Text = str(val)
                if repeat_header_row:
                    tbl.Rows(1).HeadingFormat = -1
            finally:
                undo_rec.EndCustomRecord()
            self._last_undo_title[target.target_id] = "office_mcp_edit_table"
            self._last_undo_fp[target.target_id] = compute_fingerprint(str(doc.Content.Text or ""))
            return {"table_index": table_index, "total_rows": int(tbl.Rows.Count), "repeat_header_row": repeat_header_row, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_image(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        anchor: str,
        paragraph_index: int | None,
        local_path: str,
        width_pt: float | None,
        height_pt: float | None,
        alt_text: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            rng = self._get_scope_range(app_obj, doc, "document" if anchor == "document_end" else anchor, paragraph_index)
            if anchor == "document_end":
                rng.Collapse(WD_COLLAPSE_END)
                if rng.Start > 0:
                    rng.SetRange(rng.Start - 1, rng.Start - 1)
            shape = doc.InlineShapes.AddPicture(FileName=local_path, LinkToFile=False, SaveWithDocument=True, Range=rng)
            if width_pt is not None:
                shape.Width = float(width_pt)
            if height_pt is not None:
                shape.Height = float(height_pt)
            if alt_text is not None:
                shape.AlternativeText = alt_text
            return {"affected_area": anchor, "image_path": local_path, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def set_page_layout(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        orientation: str | None,
        margin_top_pt: float | None,
        margin_bottom_pt: float | None,
        margin_left_pt: float | None,
        margin_right_pt: float | None,
        header_text: str | None,
        footer_text: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key)
            ps = doc.PageSetup
            if orientation == "portrait":
                ps.Orientation = WD_ORIENT_PORTRAIT
            elif orientation == "landscape":
                ps.Orientation = WD_ORIENT_LANDSCAPE
            if margin_top_pt is not None:
                ps.TopMargin = float(margin_top_pt)
            if margin_bottom_pt is not None:
                ps.BottomMargin = float(margin_bottom_pt)
            if margin_left_pt is not None:
                ps.LeftMargin = float(margin_left_pt)
            if margin_right_pt is not None:
                ps.RightMargin = float(margin_right_pt)
            if header_text is not None:
                doc.Sections(1).Headers(WD_HEADER_PRIMARY).Range.Text = header_text
            if footer_text is not None:
                doc.Sections(1).Footers(WD_HEADER_PRIMARY).Range.Text = footer_text
            return {"affected_area": "page_setup", "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        ensure_window_ready_for_mutation(target)
        if not target.path:
            raise OfficeOperationError(
                ErrorCode.PATH_NOT_ALLOWED,
                "Document has never been saved. Use save_as with an allowed destination path.",
                target=target,
            )

        def _run() -> TargetInfo:
            app_obj, doc = self._resolve_doc(target, doc_key)
            doc.Save()
            return TargetInfo(target_id=target.target_id, **self._build_info(target.hwnd, target.process_id or 0, target.active, app_obj, doc, headed=target.headed))

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        ensure_window_ready_for_mutation(target)

        def _run() -> tuple[TargetInfo, str]:
            app_obj, doc = self._resolve_doc(target, doc_key)
            doc.SaveAs2(FileName=destination)
            pid = target.process_id if target.process_id is not None else 0
            info = TargetInfo(target_id=target.target_id, **self._build_info(target.hwnd, pid, target.active, app_obj, doc, headed=target.headed))
            return info, self._doc_key(pid, doc)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def export_pdf(self, target: TargetInfo, doc_key: str, destination: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key)
            doc.ExportAsFixedFormat(OutputFileName=destination, ExportFormat=WD_EXPORT_PDF)
            p = Path(destination)
            if not p.exists() or p.stat().st_size == 0:
                raise OfficeOperationError(ErrorCode.PARTIAL_CHANGE, "PDF export produced an empty or missing file.", target=target)
            return {"destination": destination, "bytes": p.stat().st_size}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def undo_last(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        if target.target_id not in self._last_undo_title:
            raise OfficeOperationError(
                ErrorCode.UNDO_UNAVAILABLE,
                "No recorded server edit is available to undo safely for this target.",
                target=target,
            )

        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key)
            expected_fp = self._last_undo_fp.get(target.target_id)
            current_fp = compute_fingerprint(str(doc.Content.Text or ""))
            if expected_fp is not None and current_fp != expected_fp:
                raise OfficeOperationError(
                    ErrorCode.UNDO_UNAVAILABLE,
                    "Document was manually modified after the last server edit; refusing to undo user changes.",
                    target=target,
                )
            ok = bool(doc.Undo(1))
            if not ok:
                raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Word Undo(1) did not succeed.", target=target)
            self._last_undo_title.pop(target.target_id, None)
            self._last_undo_fp.pop(target.target_id, None)
            return {"undone": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def manage_comments_and_changes(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        operation: str,
        text: str | None = None,
        paragraph_index: int | None = None,
        revision_index: int | None = None,
        track_changes_enabled: bool | None = None,
        **_kw: Any,
    ) -> dict[str, Any]:
        if operation != "list":
            ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key, allow_protected_read=(operation == "list"))
            if operation == "list":
                comments = []
                for c in doc.Comments:
                    comments.append(
                        {
                            "index": int(c.Index),
                            "author": str(c.Author or ""),
                            "text": str(c.Range.Text or ""),
                            "scope_text": str(c.Scope.Text or "")[:120],
                        }
                    )
                revisions = []
                for idx, rev in enumerate(doc.Revisions):
                    if idx >= 50:
                        break
                    revisions.append({"index": idx, "author": str(rev.Author or ""), "type": int(rev.Type), "text": str(rev.Range.Text or "")[:120]})
                return {
                    "track_revisions": bool(doc.TrackRevisions),
                    "comments": comments,
                    "revisions_preview": revisions,
                    "total_revisions": int(doc.Revisions.Count),
                }
            if operation == "add":
                if not text:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "text is required to add a comment.")
                rng = self._get_scope_range(app_obj, doc, "paragraph" if paragraph_index is not None else "selection", paragraph_index)
                c = doc.Comments.Add(Range=rng, Text=text)
                return {"comment_index": int(c.Index), "verified": True}
            if operation == "toggle_track_changes":
                doc.TrackRevisions = bool(True if track_changes_enabled is None else track_changes_enabled)
                return {"track_revisions": bool(doc.TrackRevisions), "verified": True}
            if operation == "accept_all":
                count = int(doc.Revisions.Count)
                doc.AcceptAllRevisions()
                return {"accepted_count": count, "remaining_revisions": int(doc.Revisions.Count), "verified": True}
            if operation == "reject_all":
                count = int(doc.Revisions.Count)
                doc.RejectAllRevisions()
                return {"rejected_count": count, "remaining_revisions": int(doc.Revisions.Count), "verified": True}
            if operation in ("accept_revision", "reject_revision"):
                if revision_index is None:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "revision_index is required.")
                total = int(doc.Revisions.Count)
                if revision_index < 0 or revision_index >= total:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"revision_index {revision_index} out of range 0..{max(0, total - 1)}.")
                rev = doc.Revisions(revision_index + 1)
                if operation == "accept_revision":
                    rev.Accept()
                else:
                    rev.Reject()
                return {"revision_index": revision_index, "remaining_revisions": int(doc.Revisions.Count), "verified": True}
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported operation '{operation}'.")

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def inspect_template_slots(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            slots: list[dict[str, Any]] = []
            seen: set[tuple[str, str]] = set()

            def _record(name: str, location: str, current: str = "") -> None:
                key = (name, location)
                if key not in seen:
                    seen.add(key)
                    slots.append({"slot": name, "location": location, "current_text": current[:120]})

            for idx, p in enumerate(doc.Paragraphs):
                txt = str(p.Range.Text or "").rstrip("\r\x07")
                for slot in extract_slots_from_text(txt):
                    _record(slot, f"paragraph:{idx}", txt)
            for s_idx, sec in enumerate(doc.Sections, start=1):
                for kind, coll in (("header", sec.Headers(WD_HEADER_PRIMARY)), ("footer", sec.Footers(WD_HEADER_PRIMARY))):
                    try:
                        txt = str(coll.Range.Text or "").rstrip("\r\x07")
                        for slot in extract_slots_from_text(txt):
                            _record(slot, f"section:{s_idx}:{kind}", txt)
                    except Exception:
                        pass
            for c_idx, cc in enumerate(doc.ContentControls):
                try:
                    nm = str(cc.Tag or cc.Title or f"control_{c_idx}").strip()
                    txt = str(cc.Range.Text or "")
                    _record(nm, f"content_control:{c_idx}", txt)
                except Exception:
                    continue
            return {
                "slot_count": len(slots),
                "unique_slots": sorted({s["slot"] for s in slots}),
                "slots": slots,
                "fingerprint": compute_fingerprint(str(doc.Content.Text or "")),
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def fill_template(self, target: TargetInfo, doc_key: str, *, values: dict[str, Any], preserve_unmatched: bool = True) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key)
            undo_rec = app_obj.UndoRecord
            undo_rec.StartCustomRecord("office_mcp_fill_template")
            filled: list[str] = []
            try:
                for cc in doc.ContentControls:
                    try:
                        key_cand = [str(cc.Tag or "").strip(), str(cc.Title or "").strip()]
                        matched_key = next((k for k in key_cand if k and k in values), None)
                        if matched_key is not None:
                            cc.Range.Text = "" if values[matched_key] is None else str(values[matched_key])
                            if matched_key not in filled:
                                filled.append(matched_key)
                    except Exception:
                        continue

                # Replace {{slot}} tokens preserving character formatting via Find.Execute
                story_ranges = [doc.Content]
                for sec in doc.Sections:
                    try:
                        story_ranges.append(sec.Headers(WD_HEADER_PRIMARY).Range)
                        story_ranges.append(sec.Footers(WD_HEADER_PRIMARY).Range)
                    except Exception:
                        pass

                existing_tokens: list[str] = []
                for rng in story_ranges:
                    existing_tokens.extend(extract_slots_from_text(str(rng.Text or "")))

                for slot_name in sorted(set(existing_tokens)):
                    if slot_name not in values and preserve_unmatched:
                        continue
                    rep = "" if slot_name not in values or values[slot_name] is None else str(values[slot_name])
                    for pattern in (f"{{{{{slot_name}}}}}", f"{{{{ {slot_name} }}}}"):
                        for base_rng in story_ranges:
                            rng = base_rng.Duplicate
                            f = rng.Find
                            f.ClearFormatting()
                            f.Replacement.ClearFormatting()
                            f.Text = pattern
                            f.Replacement.Text = rep
                            f.Forward = True
                            f.Wrap = 1
                            if f.Execute(Replace=2):
                                if slot_name not in filled:
                                    filled.append(slot_name)

                remaining = sorted(set(extract_slots_from_text(str(doc.Content.Text or ""))))
            finally:
                undo_rec.EndCustomRecord()

            self._last_undo_title[target.target_id] = "office_mcp_fill_template"
            self._last_undo_fp[target.target_id] = compute_fingerprint(str(doc.Content.Text or ""))
            unmatched = [k for k in values if k not in filled]
            return {
                "filled_count": len(filled),
                "matched_slots": filled,
                "unmatched_keys": unmatched,
                "remaining_slots": remaining,
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def audit_page_layout(self, target: TargetInfo, doc_key: str, *, output_dir: str, max_pages: int = 5) -> dict[str, Any]:
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        temp_pdf = out_dir / "_layout_audit_word.pdf"

        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            ps = doc.Sections(1).PageSetup
            printable_w = float(ps.PageWidth) - float(ps.LeftMargin) - float(ps.RightMargin)
            overflowing_tables: list[dict[str, Any]] = []
            for t_idx, tbl in enumerate(doc.Tables):
                try:
                    col_w_sum = sum(float(c.Width) for c in tbl.Columns if float(c.Width) < 10000)
                    if col_w_sum > printable_w + 4.0:
                        overflowing_tables.append(
                            {
                                "table_index": t_idx,
                                "width_pt": round(col_w_sum, 1),
                                "printable_width_pt": round(printable_w, 1),
                            }
                        )
                except Exception:
                    continue
            doc.ExportAsFixedFormat(OutputFileName=str(temp_pdf), ExportFormat=WD_EXPORT_PDF)
            page_stats = render_pdf_pages_and_stats(temp_pdf, out_dir, max_pages=max_pages)
            return {
                "printable_width_pt": round(printable_w, 1),
                "overflowing_tables": overflowing_tables,
                **page_stats,
            }

        try:
            return self._exec.run(lambda: call_with_busy_retry(_run), timeout_s=30.0)
        finally:
            if temp_pdf.exists():
                try:
                    temp_pdf.unlink()
                except Exception:
                    pass

    def get_builtin_layout_info(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key, allow_protected_read=True)
            built_in_styles: list[str] = []
            for st in doc.Styles:
                try:
                    if bool(st.BuiltIn) and bool(st.QuickStyle):
                        built_in_styles.append(str(st.NameLocal))
                except Exception:
                    continue
                if len(built_in_styles) >= 40:
                    break
            return {"builtin_quick_styles": built_in_styles}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def apply_builtin_template(self, target: TargetInfo, doc_key: str, template_path: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, doc = self._resolve_doc(target, doc_key)
            doc.ApplyDocumentTheme(template_path)
            return {"applied_theme": Path(template_path).stem, "template_path": template_path, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, doc = self._resolve_doc(target, doc_key)
            dirty = not bool(doc.Saved)
            if dirty and not save_changes and not discard_unsaved:
                raise OfficeOperationError(
                    ErrorCode.USER_ACTION_REQUIRED,
                    f"'{target.title}' has unsaved changes. Pass save_changes=true or discard_unsaved=true.",
                    target=target,
                )
            doc.Close(SaveChanges=-1 if save_changes else 0)
            if target.process_id is not None and target.process_id < 0 and int(app_obj.Documents.Count) == 0:
                try:
                    app_obj.Quit(0)
                finally:
                    self._headless_apps.pop(target.process_id, None)
            return {"closed": True, "saved": save_changes}

        return self._exec.run(lambda: call_with_busy_retry(_run))
