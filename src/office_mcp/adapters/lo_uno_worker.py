"""Standalone LibreOffice UNO worker executed under <LibreOffice>/program/python.exe.

Communicates over stdin/stdout JSON lines with the parent office_mcp process and connects
strictly to a local loopback UNO acceptor (127.0.0.1).
"""

from __future__ import annotations

import json
import os
import sys
import traceback
from typing import Any


def _connect_desktop(host: str = "127.0.0.1", port: int = 2002) -> Any:
    import uno  # type: ignore

    local_ctx = uno.getComponentContext()
    resolver = local_ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_ctx
    )
    url = f"uno:socket,host={host},port={port};urp;StarOffice.ComponentContext"
    ctx = resolver.resolve(url)
    smgr = ctx.ServiceManager
    return smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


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


def _find_doc(desktop: Any, doc_key: str) -> Any:
    enum = desktop.getComponents().createEnumeration()
    while enum.hasMoreElements():
        comp = enum.nextElement()
        app_type = _classify_doc(comp)
        if not app_type:
            continue
        url = getattr(comp, "URL", "") or ""
        title = getattr(comp, "Title", "Untitled") or "Untitled"
        key = f"{app_type}:{url or title}"
        if key == doc_key:
            return comp
    raise KeyError(f"LibreOffice document '{doc_key}' is no longer open.")


def handle_request(req: dict[str, Any]) -> dict[str, Any]:
    action = req["action"]
    host = req.get("host", "127.0.0.1")
    port = int(req.get("port", 2002))
    desktop = _connect_desktop(host=host, port=port)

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
                    "doc_key": f"{app_type}:{url or title}",
                }
            )
        return {"ok": True, "items": items}

    doc = _find_doc(desktop, req["doc_key"])

    if action == "save":
        doc.store()
        return {"ok": True}

    if action == "save_as":
        import uno  # type: ignore

        url = uno.systemPathToFileUrl(req["destination"])
        doc.storeAsURL(url, ())
        return {"ok": True}

    if action == "export_pdf":
        import uno  # type: ignore
        from com.sun.star.beans import PropertyValue  # type: ignore

        url = uno.systemPathToFileUrl(req["destination"])
        filter_map = {
            "writer": "writer_pdf_Export",
            "calc": "calc_pdf_Export",
            "impress": "impress_pdf_Export",
        }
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
        doc.close(True)
        return {"ok": True}

    if action == "writer_inspect":
        text_obj = doc.getText()
        para_enum = text_obj.createEnumeration()
        paras = []
        idx = 0
        offset = int(req.get("offset", 0))
        limit = int(req.get("limit", 20))
        while para_enum.hasMoreElements():
            el = para_enum.nextElement()
            if el.supportsService("com.sun.star.text.Paragraph"):
                if idx >= offset and len(paras) < limit:
                    paras.append({"index": idx, "style": getattr(el, "ParaStyleName", ""), "text": el.getString()})
                idx += 1
        return {"ok": True, "total_paragraphs": idx, "items": paras}

    if action == "writer_replace":
        sd = doc.createReplaceDescriptor()
        sd.setSearchString(req["find"])
        sd.setReplaceString(req["replacement"])
        sd.SearchCaseSensitive = True
        found = doc.findAll(sd)
        count = found.getCount()
        if count == 0:
            return {"ok": False, "error_code": "INVALID_RANGE", "message": f"Text '{req['find']}' not found."}
        if count > 1 and not req.get("replace_all", False):
            return {"ok": False, "error_code": "AMBIGUOUS_TARGET", "message": f"Found {count} matches; pass replace_all=true."}
        replaced = doc.replaceAll(sd)
        return {"ok": True, "replaced_count": int(replaced)}

    if action == "calc_read_range":
        sheet = doc.getSheets().getByName(req["sheet"])
        cell_range = sheet.getCellRangeByName(req["range"])
        data = cell_range.getDataArray()
        formulas = cell_range.getFormulaArray()
        return {"ok": True, "values": [list(r) for r in data], "formulas": [list(r) for r in formulas]}

    if action == "calc_write_range":
        sheet = doc.getSheets().getByName(req["sheet"])
        cell_range = sheet.getCellRangeByName(req["range"])
        values = [tuple(r) for r in req["values"]]
        if req.get("value_mode") == "formula":
            cell_range.setFormulaArray(tuple(values))
        else:
            cell_range.setDataArray(tuple(values))
        return {"ok": True}

    if action == "impress_list_slides":
        pages = doc.getDrawPages()
        slides = []
        for i in range(pages.getCount()):
            page = pages.getByIndex(i)
            shapes = []
            for j in range(page.getCount()):
                shp = page.getByIndex(j)
                txt = shp.getString() if hasattr(shp, "getString") else ""
                shapes.append({"shape_id": j, "name": getattr(shp, "Name", ""), "text": txt[:200]})
            slides.append({"slide_id": i + 1, "position": i + 1, "title": getattr(page, "Name", ""), "shapes": shapes})
        return {"ok": True, "total_slides": len(slides), "slides": slides}

    return {"ok": False, "error_code": "UNSUPPORTED_CAPABILITY", "message": f"Action '{action}' is not implemented in UNO worker."}


def main() -> None:
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
            resp = handle_request(req)
        except Exception as exc:
            resp = {"ok": False, "error_code": "INTEGRATION_NOT_READY", "message": f"{exc}", "trace": traceback.format_exc()}
        sys.stdout.write(json.dumps(resp) + "\n")
        sys.stdout.flush()


if __name__ == "__main__":
    main()
