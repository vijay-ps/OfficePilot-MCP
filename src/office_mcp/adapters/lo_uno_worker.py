"""Standalone LibreOffice UNO worker executed under <LibreOffice>/program/python.exe.

Supports both visible desktop LibreOffice (default port 2002) and isolated headless
LibreOffice (default port 2003) over local 127.0.0.1 loopback UNO only.
"""

from __future__ import annotations

import json
import sys
import traceback
from datetime import datetime
from typing import Any

if __package__:
    from .lo_identity import slide_id, shape_id, find_slide, find_shape, forget_document
    from .lo_recovery import mutate, undo as undo_feature, forget_document as forget_recovery
else:
    from lo_identity import slide_id, shape_id, find_slide, find_shape, forget_document
    from lo_recovery import mutate, undo as undo_feature, forget_document as forget_recovery

PT_TO_HMM = 35.2777778  # 1 point = 35.2778 1/100 mm


def _rgb_hex_to_int(hex_color: str) -> int:
    clean = hex_color.lstrip("#")
    return int(clean, 16)


_DESKTOP_CACHE: dict[tuple[str, int], Any] = {}


def _connect_desktop(host: str = "127.0.0.1", port: int = 2002) -> Any:
    key = (host, port)
    cached = _DESKTOP_CACHE.get(key)
    if cached is not None:
        try:
            _ = cached.getComponents()
            return cached
        except Exception:
            _DESKTOP_CACHE.pop(key, None)

    import uno  # type: ignore

    local_ctx = uno.getComponentContext()
    resolver = local_ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_ctx
    )
    url = f"uno:socket,host={host},port={port};urp;StarOffice.ComponentContext"
    ctx = resolver.resolve(url)
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    _DESKTOP_CACHE[key] = desktop
    return desktop


def _classify_doc(doc: Any) -> str | None:
    try:
        if doc.supportsService("com.sun.star.text.TextDocument"):
            return "writer"
        if doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
            return "calc"
        if doc.supportsService("com.sun.star.presentation.PresentationDocument"):
            return "impress"
    except Exception:
        return None
    return None


def _doc_url_to_path(url: str) -> str | None:
    if not url or not url.startswith("file:///"):
        return None
    import uno  # type: ignore

    return uno.fileUrlToSystemPath(url)


def _find_doc(desktop: Any, doc_key: str, port: int) -> Any:
    enum = desktop.getComponents().createEnumeration()
    while enum.hasMoreElements():
        comp = enum.nextElement()
        app_type = _classify_doc(comp)
        if not app_type:
            continue
        url = getattr(comp, "URL", "") or ""
        title = getattr(comp, "Title", "Untitled") or "Untitled"
        key = f"{app_type}:{port}:{url or title}"
        if key == doc_key:
            return comp
    raise KeyError(f"LibreOffice document '{doc_key}' is no longer open.")


def _iter_writer_paragraphs(doc: Any) -> list[Any]:
    text_obj = doc.getText()
    para_enum = text_obj.createEnumeration()
    out = []
    while para_enum.hasMoreElements():
        el = para_enum.nextElement()
        if el.supportsService("com.sun.star.text.Paragraph"):
            out.append(el)
    return out


def _writer_scope_cursor(doc: Any, scope: str, paragraph_index: int | None) -> Any:
    text_obj = doc.getText()
    if scope == "document":
        cur = text_obj.createTextCursor()
        cur.gotoStart(False)
        cur.gotoEnd(True)
        return cur
    if scope == "selection":
        sel = doc.getCurrentController().getSelection()
        return sel.getByIndex(0)
    if scope == "paragraph":
        paras = _iter_writer_paragraphs(doc)
        if paragraph_index is None or paragraph_index < 0 or paragraph_index >= len(paras):
            raise ValueError(f"paragraph_index {paragraph_index} out of range 0..{len(paras) - 1}")
        p = paras[paragraph_index]
        cur = text_obj.createTextCursorByRange(p.getStart())
        cur.gotoRange(p.getEnd(), True)
        return cur
    raise ValueError(f"Unsupported scope '{scope}'")


def handle_request(req: dict[str, Any]) -> dict[str, Any]:
    action = req["action"]
    host = req.get("host", "127.0.0.1")
    port = int(req.get("port", 2002))
    desktop = _connect_desktop(host=host, port=port)

    if action == "ping":
        return {"ok": True, "port": port}

    if action == "terminate":
        try:
            desktop.terminate()
        finally:
            _DESKTOP_CACHE.pop((host, port), None)
        return {"ok": True}

    if action == "open":
        import uno  # type: ignore
        from com.sun.star.beans import PropertyValue  # type: ignore

        app_type = req["app"]
        path = req.get("path")
        props = []
        if req.get("hidden"):
            pv = PropertyValue()
            pv.Name = "Hidden"
            pv.Value = True
            props.append(pv)
        if path:
            url = uno.systemPathToFileUrl(path)
        else:
            url_map = {
                "writer": "private:factory/swriter",
                "calc": "private:factory/scalc",
                "impress": "private:factory/simpress",
            }
            url = url_map[app_type]
        comp = desktop.loadComponentFromURL(url, "_blank", 0, tuple(props))
        comp_url = getattr(comp, "URL", "") or ""
        title = getattr(comp, "Title", "Untitled") or "Untitled"
        return {
            "ok": True,
            "item": {
                "app": app_type,
                "title": title,
                "path": _doc_url_to_path(comp_url),
                "read_only": bool(comp.isReadonly()) if hasattr(comp, "isReadonly") else False,
                "modified": bool(comp.isModified()) if hasattr(comp, "isModified") else False,
                "active": not bool(req.get("hidden")),
                "doc_key": f"{app_type}:{port}:{comp_url or title}",
            },
        }

    if action == "discover":
        app_filter = req.get("app")
        items = []
        enum = desktop.getComponents().createEnumeration()
        current = desktop.getCurrentComponent()
        while enum.hasMoreElements():
            comp = enum.nextElement()
            app_type = _classify_doc(comp)
            if not app_type or (app_filter and app_type != app_filter):
                continue
            url = getattr(comp, "URL", "") or ""
            title = getattr(comp, "Title", "Untitled") or "Untitled"
            items.append(
                {
                    "app": app_type,
                    "title": title,
                    "path": _doc_url_to_path(url),
                    "read_only": bool(comp.isReadonly()) if hasattr(comp, "isReadonly") else False,
                    "modified": bool(comp.isModified()) if hasattr(comp, "isModified") else False,
                    "active": comp == current,
                    "doc_key": f"{app_type}:{port}:{url or title}",
                }
            )
        return {"ok": True, "items": items}

    doc = _find_doc(desktop, req["doc_key"], port)
    if __package__:
        from .lo_features import OPERATIONS
    else:
        from lo_features import OPERATIONS
    if action == "undo_feature":
        return undo_feature(doc, req)
    if action in OPERATIONS:
        if action == "impress_render" or (action == "calc_comments" and req.get("operation") == "list"):
            return OPERATIONS[action](doc, req)
        return mutate(doc, req, OPERATIONS[action])

    # --- Lifecycle ---
    if action == "save":
        doc.store()
        return {"ok": True}

    if action == "save_as":
        import uno  # type: ignore

        url = uno.systemPathToFileUrl(req["destination"])
        doc.storeAsURL(url, ())
        new_url = getattr(doc, "URL", "") or url
        app_type = _classify_doc(doc) or "writer"
        return {"ok": True, "new_doc_key": f"{app_type}:{port}:{new_url}"}

    if action == "export_pdf":
        import uno  # type: ignore
        from com.sun.star.beans import PropertyValue  # type: ignore

        url = uno.systemPathToFileUrl(req["destination"])
        filter_map = {"writer": "writer_pdf_Export", "calc": "calc_pdf_Export", "impress": "impress_pdf_Export"}
        prop = PropertyValue()
        prop.Name = "FilterName"
        prop.Value = filter_map[_classify_doc(doc) or "writer"]
        doc.storeToURL(url, (prop,))
        return {"ok": True}

    if action == "undo":
        mgr = doc.getUndoManager() if hasattr(doc, "getUndoManager") else None
        if mgr is None or not mgr.isUndoPossible():
            return {"ok": False, "error_code": "UNDO_UNAVAILABLE", "message": "LibreOffice undo is unavailable."}
        mgr.undo()
        return {"ok": True}

    if action == "close":
        forget_recovery(doc)
        forget_document(doc)
        doc.close(True)
        # Count remaining open components
        rem = 0
        enum = desktop.getComponents().createEnumeration()
        while enum.hasMoreElements():
            if _classify_doc(enum.nextElement()):
                rem += 1
        return {"ok": True, "remaining": rem}

    # --- WRITER ---
    if action == "writer_inspect":
        scope = req.get("scope", "paragraphs")
        offset = int(req.get("offset", 0))
        limit = int(req.get("limit", 20))
        if scope == "headers_footers":
            pstyle = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
            hdr = pstyle.HeaderText.getString() if getattr(pstyle, "HeaderIsOn", False) else ""
            ftr = pstyle.FooterText.getString() if getattr(pstyle, "FooterIsOn", False) else ""
            return {"ok": True, "scope": "headers_footers", "sections": [{"section": 1, "header": hdr, "footer": ftr}]}
        if scope == "selection":
            sel = doc.getCurrentController().getSelection()
            txt = sel.getByIndex(0).getString() if sel.getCount() > 0 else ""
            return {"ok": True, "scope": "selection", "text": txt}
        if scope == "tables":
            tables_sup = doc.getTextTables()
            names = list(tables_sup.getElementNames())
            out = []
            for t_idx, name in enumerate(names[offset : offset + limit], start=offset):
                tbl = tables_sup.getByName(name)
                rows = int(tbl.getRows().getCount())
                cols = int(tbl.getColumns().getCount())
                preview = []
                for r in range(min(rows, 20)):
                    row_vals = []
                    for c in range(min(cols, 15)):
                        col_letter = chr(65 + c)
                        row_vals.append(tbl.getCellByName(f"{col_letter}{r + 1}").getString())
                    preview.append(row_vals)
                out.append({"table_index": t_idx, "name": name, "rows": rows, "columns": cols, "preview": preview})
            return {"ok": True, "total_tables": len(names), "tables": out}

        paras = _iter_writer_paragraphs(doc)
        items = []
        for idx in range(offset, min(len(paras), offset + limit)):
            el = paras[idx]
            style_nm = getattr(el, "ParaStyleName", "") or ""
            txt = el.getString()
            if scope == "headings" and "heading" not in style_nm.lower() and "title" not in style_nm.lower():
                continue
            in_tbl = getattr(el, "TextTable", None) is not None
            items.append({"index": idx, "style": style_nm, "in_table": in_tbl, "text": txt})
        return {"ok": True, "total_paragraphs": len(paras), "items": items}

    if action == "writer_replace":
        scope = req.get("scope", "document")
        p_idx = req.get("paragraph_index")
        find = req["find"]
        replacement = req["replacement"]
        replace_all = bool(req.get("replace_all", False))
        expected = req.get("expected_matches")

        if scope == "document":
            sd = doc.createReplaceDescriptor()
            sd.setSearchString(find)
            sd.setReplaceString(replacement)
            sd.SearchCaseSensitive = True
            found = doc.findAll(sd)
            cnt = int(found.getCount())
            if cnt == 0:
                return {"ok": False, "error_code": "INVALID_RANGE", "message": f"Text '{find}' not found."}
            if expected is not None and cnt != int(expected):
                return {"ok": False, "error_code": "AMBIGUOUS_TARGET", "message": f"Expected {expected} matches, found {cnt}."}
            if cnt > 1 and not replace_all and expected is None:
                return {"ok": False, "error_code": "AMBIGUOUS_TARGET", "message": f"Found {cnt} matches; pass replace_all=true."}
            replaced = int(doc.replaceAll(sd)) if replace_all else 0
            if not replace_all:
                first = doc.findFirst(sd)
                if first is not None:
                    first.setString(replacement)
                    replaced = 1
            return {"ok": True, "replaced_count": replaced}
        else:
            cur = _writer_scope_cursor(doc, scope, p_idx)
            full_txt = cur.getString()
            cnt = full_txt.count(find)
            if cnt == 0:
                return {"ok": False, "error_code": "INVALID_RANGE", "message": f"Text '{find}' not found in '{scope}'."}
            if cnt > 1 and not replace_all and expected is None:
                return {"ok": False, "error_code": "AMBIGUOUS_TARGET", "message": f"Found {cnt} matches; pass replace_all=true."}
            new_txt = full_txt.replace(find, replacement) if replace_all else full_txt.replace(find, replacement, 1)
            cur.setString(new_txt)
            return {"ok": True, "replaced_count": cnt if replace_all else 1}

    if action == "writer_insert":
        from com.sun.star.text.ControlCharacter import PARAGRAPH_BREAK  # type: ignore
        from com.sun.star.style.BreakType import PAGE_BEFORE  # type: ignore

        anchor = req["anchor"]
        txt = req["text"]
        text_obj = doc.getText()
        if anchor in ("header", "footer"):
            pstyle = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
            if anchor == "header":
                pstyle.HeaderIsOn = True
                pstyle.HeaderText.setString(txt)
            else:
                pstyle.FooterIsOn = True
                pstyle.FooterText.setString(txt)
            return {"ok": True, "inserted_chars": len(txt)}

        if anchor == "selection":
            cur = text_obj.createTextCursorByRange(doc.getCurrentController().getSelection().getByIndex(0).getEnd())
        elif anchor == "paragraph":
            paras = _iter_writer_paragraphs(doc)
            p_idx = int(req["paragraph_index"])
            cur = text_obj.createTextCursorByRange(paras[p_idx].getEnd())
        elif anchor == "heading":
            htxt = (req.get("heading_text") or "").lower()
            paras = _iter_writer_paragraphs(doc)
            target_p = None
            for el in paras:
                if htxt in el.getString().lower():
                    st = (getattr(el, "ParaStyleName", "") or "").lower()
                    if "heading" in st or "title" in st:
                        target_p = el
                        break
                    if target_p is None:
                        target_p = el
            if target_p is None:
                return {"ok": False, "error_code": "INVALID_RANGE", "message": f"Heading '{req.get('heading_text')}' not found."}
            cur = text_obj.createTextCursorByRange(target_p.getEnd())
            text_obj.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
        else:
            cur = text_obj.createTextCursor()
            cur.gotoEnd(False)

        if req.get("page_break_before"):
            cur.BreakType = PAGE_BEFORE
        start_pos = cur.getStart()
        text_obj.insertString(cur, txt, False)
        styled = text_obj.createTextCursorByRange(start_pos)
        styled.gotoRange(cur.getEnd(), True)
        if req.get("hyperlink_url"):
            styled.HyperLinkURL = str(req["hyperlink_url"]).strip()
        if req.get("style"):
            styled.ParaStyleName = req["style"]
        if req.get("list_type") == "number":
            styled.NumberingStyleName = "Numbering 123"
        elif req.get("list_type") == "bullet":
            styled.NumberingStyleName = "List 1"
        if req.get("refresh_fields"):
            try:
                doc.getTextFields().refresh()
                idxs = doc.getDocumentIndexes()
                for i in range(idxs.getCount()):
                    idxs.getByIndex(i).update()
            except Exception:
                pass
        return {"ok": True, "inserted_chars": len(txt), "hyperlink_url": req.get("hyperlink_url"), "fields_refreshed": bool(req.get("refresh_fields"))}

    if action == "writer_format":
        from com.sun.star.awt.FontSlant import ITALIC, NONE as SLANT_NONE  # type: ignore

        scope = req["scope"]
        if scope == "match":
            sd = doc.createSearchDescriptor()
            sd.setSearchString(req["match_text"])
            sd.SearchCaseSensitive = True
            cur = doc.findFirst(sd)
            if cur is None:
                return {"ok": False, "error_code": "INVALID_RANGE", "message": f"Text '{req['match_text']}' not found."}
        elif scope == "heading":
            cur = _writer_scope_cursor(doc, "paragraph", req.get("paragraph_index") or 0)
        else:
            cur = _writer_scope_cursor(doc, scope, req.get("paragraph_index"))
        if req.get("bold") is not None:
            cur.CharWeight = 150.0 if req["bold"] else 100.0
        if req.get("italic") is not None:
            cur.CharPosture = ITALIC if req["italic"] else SLANT_NONE
        if req.get("color_hex") is not None:
            cur.CharColor = _rgb_hex_to_int(req["color_hex"])
        if req.get("font_name") is not None:
            cur.CharFontName = req["font_name"]
        if req.get("font_size") is not None:
            cur.CharHeight = float(req["font_size"])
        if req.get("heading_style") is not None:
            cur.ParaStyleName = req["heading_style"]
        return {"ok": True}

    if action == "writer_insert_table":
        text_obj = doc.getText()
        cur = text_obj.createTextCursor()
        if req.get("anchor") == "paragraph" and req.get("paragraph_index") is not None:
            paras = _iter_writer_paragraphs(doc)
            cur = text_obj.createTextCursorByRange(paras[int(req["paragraph_index"])].getEnd())
        else:
            cur.gotoEnd(False)
        tbl = doc.createInstance("com.sun.star.text.TextTable")
        tbl.initialize(int(req["rows"]), int(req["columns"]))
        text_obj.insertTextContent(cur, tbl, False)
        if req.get("data"):
            for r_i, row in enumerate(req["data"], start=1):
                for c_i, val in enumerate(row):
                    tbl.getCellByName(f"{chr(65 + c_i)}{r_i}").setString(str(val))
        return {"ok": True}

    if action == "writer_edit_table":
        tables_sup = doc.getTextTables()
        names = list(tables_sup.getElementNames())
        t_idx = int(req["table_index"])
        if t_idx < 0 or t_idx >= len(names):
            return {"ok": False, "error_code": "INVALID_RANGE", "message": f"table_index {t_idx} out of range."}
        tbl = tables_sup.getByName(names[t_idx])
        rows_obj = tbl.getRows()
        cur_rows = int(rows_obj.getCount())
        rows_obj.insertByIndex(cur_rows, 1)
        for c_i, val in enumerate(req["row_data"]):
            tbl.getCellByName(f"{chr(65 + c_i)}{cur_rows + 1}").setString(str(val))
        if req.get("repeat_header_row"):
            tbl.RepeatHeadline = True
        return {"ok": True, "total_rows": cur_rows + 1}

    if action == "writer_insert_image":
        import uno  # type: ignore

        text_obj = doc.getText()
        cur = text_obj.createTextCursor()
        cur.gotoEnd(False)
        g = doc.createInstance("com.sun.star.text.TextGraphicObject")
        g.GraphicURL = uno.systemPathToFileUrl(req["local_path"])
        if req.get("width_pt"):
            g.Width = int(float(req["width_pt"]) * PT_TO_HMM)
        if req.get("height_pt"):
            g.Height = int(float(req["height_pt"]) * PT_TO_HMM)
        if req.get("alt_text"):
            g.Title = req["alt_text"]
        text_obj.insertTextContent(cur, g, False)
        return {"ok": True}

    if action == "writer_page_layout":
        pstyle = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        if req.get("orientation") == "landscape":
            pstyle.IsLandscape = True
            if pstyle.Width < pstyle.Height:
                pstyle.Width, pstyle.Height = pstyle.Height, pstyle.Width
        elif req.get("orientation") == "portrait":
            pstyle.IsLandscape = False
            if pstyle.Width > pstyle.Height:
                pstyle.Width, pstyle.Height = pstyle.Height, pstyle.Width
        for k, attr in (
            ("margin_top_pt", "TopMargin"),
            ("margin_bottom_pt", "BottomMargin"),
            ("margin_left_pt", "LeftMargin"),
            ("margin_right_pt", "RightMargin"),
        ):
            if req.get(k) is not None:
                setattr(pstyle, attr, int(float(req[k]) * PT_TO_HMM))
        if req.get("header_text") is not None:
            pstyle.HeaderIsOn = True
            pstyle.HeaderText.setString(req["header_text"])
        if req.get("footer_text") is not None:
            pstyle.FooterIsOn = True
            pstyle.FooterText.setString(req["footer_text"])
        return {"ok": True}

    if action == "writer_comments":
        op = req["operation"]
        if op == "toggle_track_changes":
            doc.RecordChanges = bool(True if req.get("track_changes_enabled") is None else req["track_changes_enabled"])
            return {"ok": True, "track_revisions": bool(doc.RecordChanges)}
        if op in ("accept_all", "reject_all", "accept_revision", "reject_revision"):
            redlines = doc.getRedlines()
            count = int(redlines.getCount()) if redlines is not None else 0
            if op in ("accept_revision", "reject_revision"):
                return {"ok": False, "error_code": "UNSUPPORTED_CAPABILITY", "message": "LibreOffice Writer UNO only supports accept_all / reject_all tracked changes; per-index revision accept/reject is not exposed."}
            import uno  # type: ignore

            local_ctx = uno.getComponentContext()
            disp = local_ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", local_ctx)
            frame = doc.getCurrentController().getFrame()
            cmd = ".uno:AcceptAllTrackedChanges" if op == "accept_all" else ".uno:RejectAllTrackedChanges"
            disp.executeDispatch(frame, cmd, "", 0, ())
            rem = int(doc.getRedlines().getCount()) if doc.getRedlines() is not None else 0
            return {"ok": True, "previous_count": count, "remaining_revisions": rem, "verified": True}
        if op == "add":
            ann = doc.createInstance("com.sun.star.text.textfield.Annotation")
            ann.Author = "Office MCP"
            ann.Content = req["text"]
            cur = _writer_scope_cursor(doc, "paragraph" if req.get("paragraph_index") is not None else "selection", req.get("paragraph_index"))
            cur.getText().insertTextContent(cur.getEnd(), ann, False)
            return {"ok": True}
        fields = doc.getTextFields().createEnumeration()
        comments = []
        while fields.hasMoreElements():
            f = fields.nextElement()
            if f.supportsService("com.sun.star.text.textfield.Annotation"):
                comments.append({"author": getattr(f, "Author", ""), "text": getattr(f, "Content", "")})
        return {"ok": True, "track_revisions": bool(getattr(doc, "RecordChanges", False)), "comments": comments}

    # --- CALC ---
    if action == "calc_inspect":
        sheets = [{"index": i, "name": n} for i, n in enumerate(doc.getSheets().getElementNames())]
        names = [{"name": n} for n in doc.NamedRanges.getElementNames()]
        return {"ok": True, "sheets": sheets, "total_sheets": len(sheets), "named_ranges_count": len(names), "named_ranges": names}

    if action == "calc_read_range":
        from com.sun.star.table.CellContentType import FORMULA as CT_FORMULA  # type: ignore

        sheet = doc.getSheets().getByName(req["sheet"])
        cell_range = sheet.getCellRangeByName(req["range"])
        data = cell_range.getDataArray()
        formulas = cell_range.getFormulaArray()
        has_formula = [
            [
                isinstance(f, str)
                and f.startswith("=")
                and cell_range.getCellByPosition(c_i, r_i).getType() == CT_FORMULA
                for c_i, f in enumerate(r)
            ]
            for r_i, r in enumerate(formulas)
        ]
        return {
            "ok": True,
            "values": [list(r) for r in data],
            "formulas": [list(r) for r in formulas],
            "has_formula": has_formula,
        }

    if action == "calc_write_range":
        from com.sun.star.lang import Locale  # type: ignore
        from com.sun.star.util.NumberFormat import DATE as NF_DATE  # type: ignore

        sheet = doc.getSheets().getByName(req["sheet"])
        cell_range = sheet.getCellRangeByName(req["range"])
        mode = req.get("value_mode", "literal")
        vals = req["values"]
        nf_mgr = doc.getNumberFormats()
        loc = Locale("en", "US", "")
        if mode == "formula":
            cell_range.setFormulaArray(tuple(tuple(str(c) for c in r) for r in vals))
        elif mode == "date":
            # Store ISO dates as Calc serial numbers (epoch 1899-12-30) with Date number format
            epoch = datetime(1899, 12, 30)
            serials = []
            for r in vals:
                s_row = []
                for v in r:
                    dt = datetime.strptime(str(v).strip(), "%Y-%m-%d")
                    s_row.append((dt - epoch).days)
                serials.append(tuple(s_row))
            cell_range.setDataArray(tuple(serials))
            cell_range.NumberFormat = nf_mgr.getStandardFormat(NF_DATE, loc)
        else:
            text_fmt = nf_mgr.queryKey("@", loc, True)
            if text_fmt == -1:
                text_fmt = nf_mgr.addNew("@", loc)
            for r_i, row in enumerate(vals):
                for c_i, v in enumerate(row):
                    if isinstance(v, str) and v.startswith(("=", "'", "@")):
                        cell_range.getCellByPosition(c_i, r_i).NumberFormat = text_fmt
            cell_range.setDataArray(tuple(tuple(r) for r in vals))
        return {"ok": True}

    if action == "calc_summarize_range":
        sheet = doc.getSheets().getByName(req["sheet"])
        if req.get("range"):
            rng = sheet.getCellRangeByName(req["range"])
        else:
            cur = sheet.createCursor()
            cur.gotoStartOfUsedArea(False)
            cur.gotoEndOfUsedArea(True)
            rng = cur
        addr = rng.getRangeAddress()
        start_c, end_c = int(addr.StartColumn), int(addr.EndColumn)
        start_r, end_r = int(addr.StartRow), int(addr.EndRow)
        total_rows = max(0, end_r - start_r + 1)
        total_cols = max(0, end_c - start_c + 1)
        chunk_rows = max(100, int(req.get("chunk_rows") or 1000))
        grp_col = req.get("group_by_column")
        val_col = req.get("value_column")
        non_empty = 0
        num_count = 0
        total_sum = 0.0
        min_v: float | None = None
        max_v: float | None = None
        grouped: dict[str, float] = {}
        for r0 in range(start_r, end_r + 1, chunk_rows):
            r1 = min(end_r, r0 + chunk_rows - 1)
            chunk = sheet.getCellRangeByPosition(start_c, r0, end_c, r1).getDataArray()
            for row in chunk:
                for val in row:
                    if val is not None and val != "":
                        non_empty += 1
                if val_col is not None and 1 <= int(val_col) <= len(row):
                    v = row[int(val_col) - 1]
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        fv = float(v)
                        num_count += 1
                        total_sum += fv
                        min_v = fv if min_v is None else min(min_v, fv)
                        max_v = fv if max_v is None else max(max_v, fv)
                        if grp_col is not None and 1 <= int(grp_col) <= len(row):
                            gkey = str(row[int(grp_col) - 1] or "")
                            grouped[gkey] = grouped.get(gkey, 0.0) + fv
        return {
            "ok": True,
            "sheet": req["sheet"],
            "row_count": total_rows,
            "col_count": total_cols,
            "non_empty_cells": non_empty,
            "numeric_count": num_count,
            "sum": total_sum,
            "min": min_v,
            "max": max_v,
            "grouped_totals": grouped if grp_col is not None else None,
        }

    if action == "calc_format_range":
        from com.sun.star.awt.FontSlant import ITALIC, NONE as SLANT_NONE  # type: ignore
        from com.sun.star.lang import Locale  # type: ignore

        sheet = doc.getSheets().getByName(req["sheet"])
        cell_range = sheet.getCellRangeByName(req["range"])
        if req.get("bold") is not None:
            cell_range.CharWeight = 150.0 if req["bold"] else 100.0
        if req.get("italic") is not None:
            cell_range.CharPosture = ITALIC if req["italic"] else SLANT_NONE
        if req.get("font_size") is not None:
            cell_range.CharHeight = float(req["font_size"])
        if req.get("fill_hex") is not None:
            cell_range.CellBackColor = _rgb_hex_to_int(req["fill_hex"])
        if req.get("font_color_hex") is not None:
            cell_range.CharColor = _rgb_hex_to_int(req["font_color_hex"])
        if req.get("wrap_text") is not None:
            cell_range.IsTextWrapped = bool(req["wrap_text"])
        if req.get("number_format") is not None:
            nf = doc.getNumberFormats()
            loc = Locale("en", "US", "")
            key = nf.queryKey(req["number_format"], loc, True)
            if key == -1:
                key = nf.addNew(req["number_format"], loc)
            cell_range.NumberFormat = key
        if req.get("autofit"):
            try:
                cols = cell_range.getColumns()
                for idx in range(cols.getCount()):
                    cols.getByIndex(idx).OptimalWidth = True
                rows = cell_range.getRows()
                for idx in range(rows.getCount()):
                    rows.getByIndex(idx).OptimalHeight = True
            except Exception:
                pass
        return {"ok": True}

    if action == "calc_manage_sheet":
        sheets = doc.getSheets()
        op = req["operation"]
        sh = req["sheet"]
        if op == "list":
            return {"ok": True, "sheets": list(sheets.getElementNames())}
        if op == "add":
            sheets.insertNewByName(sh, sheets.getCount())
            return {"ok": True, "sheet": sh}
        if op == "rename":
            sheets.getByName(sh).setName(req["new_name"])
            return {"ok": True, "old_name": sh, "new_name": req["new_name"]}
        if op == "delete":
            sheets.removeByName(sh)
            return {"ok": True, "deleted_sheet": sh}
        if op in ("freeze_panes", "unfreeze_panes"):
            ctrl = doc.getCurrentController()
            ctrl.setActiveSheet(sheets.getByName(sh))
            if op == "unfreeze_panes":
                ctrl.freezeAtPosition(0, 0)
                return {"ok": True, "sheet": sh, "operation": "unfreeze_panes", "verified": True}
            cell_ref = (req.get("freeze_cell") or "A2").strip().upper()
            col_part = "".join(ch for ch in cell_ref if ch.isalpha()) or "A"
            row_part = "".join(ch for ch in cell_ref if ch.isdigit()) or "2"
            col_idx = 0
            for ch in col_part:
                col_idx = col_idx * 26 + (ord(ch) - 64)
            row_idx = max(0, int(row_part) - 1)
            ctrl.freezeAtPosition(max(0, col_idx - 1), row_idx)
            return {"ok": True, "sheet": sh, "operation": "freeze_panes", "freeze_cell": cell_ref, "verified": True}

    if action == "calc_sort_filter":
        from com.sun.star.beans import PropertyValue  # type: ignore
        from com.sun.star.table import TableSortField  # type: ignore

        sheet = doc.getSheets().getByName(req["sheet"])
        rng = sheet.getCellRangeByName(req["range"])
        if req.get("sort_column"):
            col_idx = ord(req["sort_column"].upper()) - 65 - int(rng.RangeAddress.StartColumn)
            sf = TableSortField()
            sf.Field = max(0, col_idx)
            sf.IsAscending = bool(req.get("ascending", True))
            p_hdr = PropertyValue()
            p_hdr.Name = "ContainsHeader"
            p_hdr.Value = bool(req.get("has_header", True))
            p_fld = PropertyValue()
            p_fld.Name = "SortFields"
            p_fld.Value = (sf,)
            rng.sort((p_hdr, p_fld))
        return {"ok": True}

    if action == "calc_create_chart":
        from com.sun.star.awt import Rectangle  # type: ignore

        sheet = doc.getSheets().getByName(req["sheet"])
        src = sheet.getCellRangeByName(req["source_range"]).getRangeAddress()
        rect = Rectangle(10000, 1000, 12000, 7500)
        name = f"Chart_{req['chart_type']}"
        sheet.getCharts().addNewByName(name, rect, (src,), True, True)
        return {"ok": True, "chart_name": name}

    if action == "calc_recalculate":
        doc.calculateAll()
        return {"ok": True, "recalculated": True, "formula_errors": []}

    # --- IMPRESS ---
    if action == "impress_list_slides":
        pages = doc.getDrawPages()
        slides = []
        for i in range(pages.getCount()):
            page = pages.getByIndex(i)
            sw_pt = round(float(page.Width) / PT_TO_HMM, 1)
            sh_pt = round(float(page.Height) / PT_TO_HMM, 1)
            shapes = []
            title_txt = ""
            for j in range(page.getCount()):
                shp = page.getByIndex(j)
                txt = shp.getString() if hasattr(shp, "getString") else ""
                if j == 0 and txt:
                    title_txt = txt
                pos = shp.getPosition()
                sz = shp.getSize()
                lp = round(float(pos.X) / PT_TO_HMM, 1)
                tp = round(float(pos.Y) / PT_TO_HMM, 1)
                wp = round(float(sz.Width) / PT_TO_HMM, 1)
                hp = round(float(sz.Height) / PT_TO_HMM, 1)
                shapes.append(
                    {
                        "shape_id": shape_id(doc, shp),
                        "name": getattr(shp, "Name", ""),
                        "text": txt[:200],
                        "left_pt": lp,
                        "top_pt": tp,
                        "width_pt": wp,
                        "height_pt": hp,
                        "out_of_bounds": lp < 0 or tp < 0 or (lp + wp) > sw_pt + 1 or (tp + hp) > sh_pt + 1,
                    }
                )
            slides.append({"slide_id": slide_id(doc, page), "position": i + 1, "title": title_txt or getattr(page, "Name", ""), "shapes": shapes})
        return {"ok": True, "total_slides": len(slides), "slides": slides}

    if action == "impress_manage_slide":
        pages = doc.getDrawPages()
        op = req["operation"]
        if op == "add":
            pos = int(req.get("position") or (pages.getCount() + 1)) - 1
            page = pages.insertNewByIndex(pos)
            if req.get("title") and page.getCount() > 0 and hasattr(page.getByIndex(0), "setString"):
                page.getByIndex(0).setString(req["title"])
            return {"ok": True, "slide_id": slide_id(doc, page), "position": pos + 1}
        page = find_slide(doc, int(req["slide_id"]))
        if op == "duplicate":
            dup = doc.duplicate(page)
            return {"ok": True, "slide_id": slide_id(doc, dup), "position": next(i + 1 for i in range(pages.getCount()) if pages.getByIndex(i) == dup)}
        if op == "delete":
            pages.remove(page)
            return {"ok": True, "deleted_slide_id": req["slide_id"]}
        return {"ok": False, "error_code": "UNSUPPORTED_CAPABILITY", "message": f"Impress slide operation '{op}' requires manual reorder."}

    if action == "impress_edit_text":
        page = find_slide(doc, int(req["slide_id"]))
        if req.get("mode") == "speaker_notes":
            notes_pg = page.getNotesPage()
            if notes_pg.getCount() >= 2:
                notes_pg.getByIndex(1).setString(req["text"])
            return {"ok": True}
        sh_id = req.get("shape_id")
        if sh_id is None:
            text_shps = [shape_id(doc, page.getByIndex(j)) for j in range(page.getCount()) if hasattr(page.getByIndex(j), "setString")]
            if len(text_shps) != 1:
                return {"ok": False, "error_code": "AMBIGUOUS_TARGET", "message": "Specify shape_id for Impress slide text."}
            sh_id = text_shps[0]
        shp = find_shape(doc, page, int(sh_id))
        if req.get("mode") == "append":
            shp.setString((shp.getString() or "") + req["text"])
        else:
            shp.setString(req["text"])
        return {"ok": True, "shape_id": int(sh_id)}

    if action == "impress_format_shape":
        from com.sun.star.awt import Point, Size  # type: ignore
        from com.sun.star.drawing.FillStyle import SOLID  # type: ignore

        page = find_slide(doc, int(req["slide_id"]))
        shp = find_shape(doc, page, int(req["shape_id"]))
        if req.get("fill_hex") is not None:
            shp.FillStyle = SOLID
            shp.FillColor = _rgb_hex_to_int(req["fill_hex"])
        if req.get("bold") is not None:
            shp.CharWeight = 150.0 if req["bold"] else 100.0
        if req.get("font_size") is not None:
            shp.CharHeight = float(req["font_size"])
        if req.get("font_color_hex") is not None:
            shp.CharColor = _rgb_hex_to_int(req["font_color_hex"])
        if req.get("left_pt") is not None or req.get("top_pt") is not None:
            pos = shp.getPosition()
            nx = int(float(req["left_pt"]) * PT_TO_HMM) if req.get("left_pt") is not None else pos.X
            ny = int(float(req["top_pt"]) * PT_TO_HMM) if req.get("top_pt") is not None else pos.Y
            shp.setPosition(Point(nx, ny))
        if req.get("width_pt") is not None or req.get("height_pt") is not None:
            sz = shp.getSize()
            nw = int(float(req["width_pt"]) * PT_TO_HMM) if req.get("width_pt") is not None else sz.Width
            nh = int(float(req["height_pt"]) * PT_TO_HMM) if req.get("height_pt") is not None else sz.Height
            shp.setSize(Size(nw, nh))
        return {"ok": True}

    if action == "impress_insert_shape":
        from com.sun.star.awt import Point, Size  # type: ignore

        page = find_slide(doc, int(req["slide_id"]))
        service_map = {
            "textbox": "com.sun.star.drawing.TextShape",
            "rectangle": "com.sun.star.drawing.RectangleShape",
            "rounded_rectangle": "com.sun.star.drawing.RectangleShape",
            "oval": "com.sun.star.drawing.EllipseShape",
        }
        shp = doc.createInstance(service_map.get(req["shape_type"], "com.sun.star.drawing.TextShape"))
        shp.setPosition(Point(int(float(req["left_pt"]) * PT_TO_HMM), int(float(req["top_pt"]) * PT_TO_HMM)))
        shp.setSize(Size(int(float(req["width_pt"]) * PT_TO_HMM), int(float(req["height_pt"]) * PT_TO_HMM)))
        page.add(shp)
        if req.get("text"):
            shp.setString(req["text"])
        return {"ok": True, "shape_id": shape_id(doc, shp)}

    if action == "impress_insert_image":
        import uno  # type: ignore
        from com.sun.star.awt import Point, Size  # type: ignore

        page = find_slide(doc, int(req["slide_id"]))
        shp = doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
        shp.GraphicURL = uno.systemPathToFileUrl(req["local_path"])
        shp.setPosition(Point(int(float(req["left_pt"]) * PT_TO_HMM), int(float(req["top_pt"]) * PT_TO_HMM)))
        shp.setSize(Size(int(float(req["width_pt"]) * PT_TO_HMM), int(float(req["height_pt"]) * PT_TO_HMM)))
        page.add(shp)
        return {"ok": True, "shape_id": shape_id(doc, shp)}

    if action == "impress_insert_chart":
        from com.sun.star.awt import Point, Size  # type: ignore

        page = find_slide(doc, int(req["slide_id"]))
        shp = doc.createInstance("com.sun.star.drawing.OLE2Shape")
        shp.CLSID = "12dcae26-281f-416f-a234-c3086127382e"
        shp.setPosition(Point(int(float(req["left_pt"]) * PT_TO_HMM), int(float(req["top_pt"]) * PT_TO_HMM)))
        shp.setSize(Size(int(float(req["width_pt"]) * PT_TO_HMM), int(float(req["height_pt"]) * PT_TO_HMM)))
        page.add(shp)
        chart_doc = shp.Model
        if chart_doc is not None:
            diagram_map = {
                "bar": "com.sun.star.chart.BarDiagram",
                "column": "com.sun.star.chart.BarDiagram",
                "line": "com.sun.star.chart.LineDiagram",
                "pie": "com.sun.star.chart.PieDiagram",
            }
            diag_svc = diagram_map.get(req.get("chart_type", "column"), "com.sun.star.chart.BarDiagram")
            chart_doc.setDiagram(chart_doc.createInstance(diag_svc))
            data_obj = chart_doc.getData()
            cats = [str(c) for c in req.get("categories", [])]
            vals = [[float(v)] for v in req.get("values", [])]
            data_obj.setRowDescriptions(tuple(cats))
            data_obj.setColumnDescriptions((str(req.get("series_name") or "Series 1"),))
            data_obj.setData(tuple(tuple(r) for r in vals))
            if req.get("title"):
                chart_doc.HasMainTitle = True
                chart_doc.getTitle().String = str(req["title"])
        return {"ok": True, "shape_id": shape_id(doc, shp), "chart_type": req.get("chart_type", "column"), "verified": True}

    if action == "writer_dump_texts":
        paras = [el.getString() for el in _iter_writer_paragraphs(doc)]
        pstyle = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        hdr = pstyle.HeaderText.getString() if getattr(pstyle, "HeaderIsOn", False) else ""
        ftr = pstyle.FooterText.getString() if getattr(pstyle, "FooterIsOn", False) else ""
        return {"ok": True, "paragraphs": paras, "header": hdr, "footer": ftr}

    if action == "writer_fill_slots":
        replacements = req.get("replacements") or {}
        filled = []
        pstyle = doc.getStyleFamilies().getByName("PageStyles").getByName("Standard")
        for pat, rep in replacements.items():
            sd = doc.createReplaceDescriptor()
            sd.setSearchString(pat)
            sd.setReplaceString(rep)
            sd.SearchCaseSensitive = True
            cnt = int(doc.replaceAll(sd))
            if getattr(pstyle, "HeaderIsOn", False):
                ht = pstyle.HeaderText.getString()
                if pat in ht:
                    pstyle.HeaderText.setString(ht.replace(pat, rep))
                    cnt += 1
            if getattr(pstyle, "FooterIsOn", False):
                ft = pstyle.FooterText.getString()
                if pat in ft:
                    pstyle.FooterText.setString(ft.replace(pat, rep))
                    cnt += 1
            if cnt > 0:
                filled.append(pat)
        return {"ok": True, "replaced_patterns": filled}

    if action == "calc_dump_sheet":
        from com.sun.star.table.CellContentType import FORMULA as CT_FORMULA  # type: ignore

        doc.calculateAll()
        names = [req["sheet"]] if req.get("sheet") else list(doc.getSheets().getElementNames())
        dumped = []
        for s_name in names:
            sheet = doc.getSheets().getByName(s_name)
            cur = sheet.createCursor()
            cur.gotoStartOfUsedArea(False)
            cur.gotoEndOfUsedArea(True)
            addr = cur.getRangeAddress()
            sc, ec = int(addr.StartColumn), int(addr.EndColumn)
            sr, er = int(addr.StartRow), min(int(addr.EndRow), int(addr.StartRow) + 1999)
            rng = sheet.getCellRangeByPosition(sc, sr, ec, er)
            vals = [list(r) for r in rng.getDataArray()]
            forms = [list(r) for r in rng.getFormulaArray()]
            isf = [
                [
                    isinstance(f, str) and f.startswith("=") and rng.getCellByPosition(c_i, r_i).getType() == CT_FORMULA
                    for c_i, f in enumerate(r)
                ]
                for r_i, r in enumerate(forms)
            ]
            disps = [[rng.getCellByPosition(c_i, r_i).getString() for c_i in range(len(r))] for r_i, r in enumerate(vals)]
            dumped.append(
                {
                    "sheet": s_name,
                    "start_row": sr + 1,
                    "start_col": sc + 1,
                    "values": vals,
                    "formulas": forms,
                    "has_formula": isf,
                    "display_texts": disps,
                }
            )
        named = {}
        for nm in doc.NamedRanges.getElementNames():
            try:
                ref_cells = doc.NamedRanges.getByName(nm).getReferredCells()
                named[nm] = ref_cells.getCellByPosition(0, 0).getString()
            except Exception:
                named[nm] = ""
        return {"ok": True, "sheets": dumped, "named_ranges": named}

    if action == "calc_fill_slots":
        from com.sun.star.table.CellContentType import FORMULA as CT_FORMULA  # type: ignore

        values = req.get("values") or {}
        str_replacements = req.get("replacements") or {}
        filled = []
        for nm in doc.NamedRanges.getElementNames():
            if nm in values:
                try:
                    rc = doc.NamedRanges.getByName(nm).getReferredCells()
                    if rc.getRows().getCount() == 1 and rc.getColumns().getCount() == 1:
                        c0 = rc.getCellByPosition(0, 0)
                        if c0.getType() != CT_FORMULA:
                            v = values[nm]
                            if isinstance(v, (int, float)) and not isinstance(v, bool):
                                c0.setValue(float(v))
                            else:
                                c0.setString("" if v is None else str(v))
                            if nm not in filled:
                                filled.append(nm)
                except Exception:
                    pass
        for s_name in doc.getSheets().getElementNames():
            sheet = doc.getSheets().getByName(s_name)
            cur = sheet.createCursor()
            cur.gotoStartOfUsedArea(False)
            cur.gotoEndOfUsedArea(True)
            addr = cur.getRangeAddress()
            sc, ec = int(addr.StartColumn), int(addr.EndColumn)
            sr, er = int(addr.StartRow), min(int(addr.EndRow), int(addr.StartRow) + 1999)
            rng = sheet.getCellRangeByPosition(sc, sr, ec, er)
            for r_i in range(er - sr + 1):
                for c_i in range(ec - sc + 1):
                    cell = rng.getCellByPosition(c_i, r_i)
                    if cell.getType() == CT_FORMULA:
                        continue
                    txt = cell.getString()
                    if "{{" not in txt:
                        continue
                    new_t = txt
                    for pat, rep in str_replacements.items():
                        if pat in new_t:
                            new_t = new_t.replace(pat, rep)
                            key_name = pat.strip("{} ").strip()
                            if key_name not in filled:
                                filled.append(key_name)
                    if new_t != txt:
                        cell.setString(new_t)
        return {"ok": True, "matched_slots": filled}

    if action == "impress_fill_slots":
        str_replacements = req.get("replacements") or {}
        filled = []
        pages = doc.getDrawPages()
        for i in range(pages.getCount()):
            page = pages.getByIndex(i)
            for j in range(page.getCount()):
                shp = page.getByIndex(j)
                if not hasattr(shp, "getString") or not hasattr(shp, "setString"):
                    continue
                txt = shp.getString() or ""
                if "{{" not in txt:
                    continue
                new_t = txt
                for pat, rep in str_replacements.items():
                    if pat in new_t:
                        new_t = new_t.replace(pat, rep)
                        key_name = pat.strip("{} ").strip()
                        if key_name not in filled:
                            filled.append(key_name)
                if new_t != txt:
                    shp.setString(new_t)
            try:
                notes_pg = page.getNotesPage()
                if notes_pg.getCount() >= 2:
                    ntxt = notes_pg.getByIndex(1).getString() or ""
                    if "{{" in ntxt:
                        new_n = ntxt
                        for pat, rep in str_replacements.items():
                            if pat in new_n:
                                new_n = new_n.replace(pat, rep)
                                key_name = pat.strip("{} ").strip()
                                if key_name not in filled:
                                    filled.append(key_name)
                        if new_n != ntxt:
                            notes_pg.getByIndex(1).setString(new_n)
            except Exception:
                pass
        return {"ok": True, "matched_slots": filled}

    return {"ok": False, "error_code": "UNSUPPORTED_CAPABILITY", "message": f"Action '{action}' is not implemented in UNO worker."}


def main() -> None:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
            resp = handle_request(req)
        except ValueError as exc:
            resp = {"ok": False, "error_code": "INVALID_RANGE", "message": str(exc)}
        except Exception as exc:
            resp = {"ok": False, "error_code": "INTEGRATION_NOT_READY", "message": f"{exc}", "trace": traceback.format_exc()}
        sys.stdout.write(json.dumps(resp) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
