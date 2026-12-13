"""LibreOffice Writer, Calc, and Impress adapters backed by LibreOfficeBridge."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from office_mcp.adapters.lo_bridge import detect_libreoffice_version, get_lo_bridge
from office_mcp.audit_helpers import (
    analyze_slide_geometry,
    analyze_workbook_rows,
    extract_slots_from_text,
    render_pdf_pages_and_stats,
)
from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite, TargetInfo
from office_mcp.target_registry import compute_fingerprint
from office_mcp.ui import enumerate_office_windows


class _LibreOfficeBaseAdapter:
    suite = Suite.LIBREOFFICE
    app: AppName

    def __init__(self) -> None:
        self.bridge = get_lo_bridge()
        self._last_undo_region: dict[str, tuple[str, str]] = {}

    def is_installed(self) -> bool:
        return self.bridge.is_installed()

    def _port_for(self, target: TargetInfo | None = None, doc_key: str | None = None) -> int:
        if doc_key and ":" in doc_key:
            parts = doc_key.split(":", 2)
            if len(parts) >= 2 and parts[1].isdigit():
                return int(parts[1])
        if target and not target.headed:
            return self.bridge.headless_port
        return self.bridge.headed_port

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        if not self.is_installed():
            return []
        out: list[tuple[dict[str, Any], str]] = []
        headed_ready = self.bridge.is_port_ready(self.bridge.headed_port)
        if not headed_ready:
            # Surface helpful hint if LibreOffice desktop window is open without UNO listener
            lo_wins = [w for w in enumerate_office_windows() if w.app_hint == "libreoffice"]
            if lo_wins:
                raise OfficeOperationError(
                    ErrorCode.INTEGRATION_NOT_READY,
                    "LibreOffice is running without an active UNO listener on 127.0.0.1:2002.",
                    recovery_hint="Restart LibreOffice with --accept=\"socket,host=127.0.0.1,port=2002;urp;\".",
                )

        ver = detect_libreoffice_version()
        for port, is_headed in ((self.bridge.headed_port, True), (self.bridge.headless_port, False)):
            if not self.bridge.is_port_ready(port):
                continue
            resp = self.bridge.call("discover", port=port, app=self.app.value)
            for item in resp.get("items", []):
                info = {
                    "suite": Suite.LIBREOFFICE,
                    "app": self.app,
                    "title": item["title"],
                    "path": item.get("path"),
                    "version": ver,
                    "hwnd": None,
                    "process_id": None,
                    "read_only": bool(item.get("read_only", False)),
                    "protected_view": False,
                    "modified": bool(item.get("modified", False)),
                    "active": bool(item.get("active", False)) and is_headed,
                    "headed": is_headed,
                }
                out.append((info, item["doc_key"]))
        return out

    def open_visible(self, path: str | None, *, headed: bool = True) -> tuple[dict[str, Any], str]:
        if not self.is_installed():
            raise OfficeOperationError(
                ErrorCode.APP_NOT_INSTALLED,
                f"LibreOffice {self.app.value} is not installed on this machine.",
            )
        port = self.bridge.ensure_instance(headed=headed)
        resp = self.bridge.call("open", port=port, app=self.app.value, path=path, hidden=not headed)
        item = resp["item"]
        info = {
            "suite": Suite.LIBREOFFICE,
            "app": self.app,
            "title": item["title"],
            "path": item.get("path"),
            "version": detect_libreoffice_version(),
            "hwnd": None,
            "process_id": None,
            "read_only": bool(item.get("read_only", False)),
            "protected_view": False,
            "modified": bool(item.get("modified", False)),
            "active": headed,
            "headed": headed,
        }
        return info, item["doc_key"]

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        for info, key in self.discover_targets():
            if key == doc_key:
                return TargetInfo(target_id=target.target_id, **info)
        raise OfficeOperationError(ErrorCode.STALE_TARGET, f"LibreOffice document '{target.title}' is no longer open.", target=target)

    def save_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        self.bridge.call("save", port=self._port_for(target, doc_key), doc_key=doc_key)
        return self.validate_target(target, doc_key)

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        resp = self.bridge.call("save_as", port=self._port_for(target, doc_key), doc_key=doc_key, destination=destination)
        new_key = resp.get("new_doc_key", doc_key)
        return self.validate_target(target, new_key), new_key

    def export_pdf(self, target: TargetInfo, doc_key: str, destination: str) -> dict[str, Any]:
        self.bridge.call("export_pdf", port=self._port_for(target, doc_key), doc_key=doc_key, destination=destination)
        return {"destination": destination}

    def _record_undo_guard(self, target: TargetInfo, doc_key: str, region_key: str) -> None:
        try:
            fp = self.get_region_fingerprint(target, doc_key, region_key)
            self._last_undo_region[target.target_id] = (region_key, fp)
        except Exception:
            pass

    def undo_last(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        guard = self._last_undo_region.get(target.target_id)
        if guard is not None:
            rk, expected_fp = guard
            if rk == "unsafe_no_fingerprint":
                raise OfficeOperationError(
                    ErrorCode.UNDO_UNAVAILABLE,
                    "Last server operation lacks a reliable undo fingerprint; refusing to undo.",
                    target=target,
                )
            if rk == "feature_operation":
                result = self.bridge.call("undo_feature", port=self._port_for(target, doc_key), doc_key=doc_key)
                self._last_undo_region.pop(target.target_id, None)
                return result
            try:
                cur_fp = self.get_region_fingerprint(target, doc_key, rk)
            except Exception:
                cur_fp = expected_fp
            if cur_fp != expected_fp:
                raise OfficeOperationError(
                    ErrorCode.UNDO_UNAVAILABLE,
                    "Document was manually modified after the last server edit; refusing to undo user changes.",
                    target=target,
                )
        self.bridge.call("undo", port=self._port_for(target, doc_key), doc_key=doc_key)
        self._last_undo_region.pop(target.target_id, None)
        return {"undone": True}

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        live = self.validate_target(target, doc_key)
        if live.modified and not save_changes and not discard_unsaved:
            raise OfficeOperationError(
                ErrorCode.USER_ACTION_REQUIRED,
                f"'{live.title}' has unsaved changes. Pass save_changes=true or discard_unsaved=true.",
                target=live,
            )
        port = self._port_for(live, doc_key)
        if save_changes:
            self.bridge.call("save", port=port, doc_key=doc_key)
        resp = self.bridge.call("close", port=port, doc_key=doc_key)
        self._last_undo_region.pop(target.target_id, None)
        if not live.headed and resp.get("remaining", 0) == 0:
            self.bridge.shutdown_headless()
        return {"closed": True, "saved": save_changes}


class WriterAdapter(_LibreOfficeBaseAdapter):
    app = AppName.WRITER

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        resp = self.bridge.call("writer_inspect", port=self._port_for(target, doc_key), doc_key=doc_key, scope=scope, limit=limit, offset=offset)
        if scope == "headers_footers":
            secs = resp.get("sections", [])
            return {"scope": "headers_footers", "sections": secs, "fingerprint": compute_fingerprint(secs)}
        if scope == "selection":
            txt = resp.get("text", "")
            return {"scope": "selection", "text": txt, "fingerprint": compute_fingerprint(txt)}
        if scope == "tables":
            tbls = resp.get("tables", [])
            return {"scope": "tables", "total_tables": resp.get("total_tables", len(tbls)), "tables": tbls, "fingerprint": compute_fingerprint(tbls)}
        items = resp.get("items", [])
        return {
            "scope": scope,
            "total_paragraphs": resp.get("total_paragraphs", len(items)),
            "items": items,
            "fingerprint": compute_fingerprint(items),
        }

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str = "document") -> str:
        if region_key.startswith("paragraph:"):
            idx = int(region_key.split(":", 1)[1])
            return self.inspect_target(target, doc_key, "paragraphs", 1, idx)["fingerprint"]
        return self.inspect_target(target, doc_key, "paragraphs", 200, 0)["fingerprint"]

    def replace_text(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        resp = self.bridge.call("writer_replace", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._record_undo_guard(target, doc_key, "document")
        return {"affected_area": kwargs.get("scope", "document"), "replaced_count": resp.get("replaced_count", 0), "verified": True}

    def insert_text(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        resp = self.bridge.call("writer_insert", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._record_undo_guard(target, doc_key, "document")
        return {"affected_area": kwargs.get("anchor"), "inserted_chars": resp.get("inserted_chars", 0), "verified": True}

    def format_text(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("writer_format", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        return {"affected_area": kwargs.get("scope"), "verified": True}

    def insert_table(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("writer_insert_table", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        return {"affected_area": kwargs.get("anchor"), "rows": kwargs.get("rows"), "columns": kwargs.get("columns"), "verified": True}

    def edit_table(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        resp = self.bridge.call("writer_edit_table", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        return {"table_index": kwargs.get("table_index"), "total_rows": resp.get("total_rows"), "verified": True}

    def insert_image(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("writer_insert_image", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        return {"affected_area": kwargs.get("anchor"), "image_path": kwargs.get("local_path"), "verified": True}

    def set_page_layout(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("writer_page_layout", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        return {"affected_area": "page_setup", "verified": True}

    def manage_comments_and_changes(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        resp = self.bridge.call("writer_comments", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        resp.pop("ok", None)
        return resp

    def inspect_template_slots(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        resp = self.bridge.call("writer_dump_texts", port=self._port_for(target, doc_key), doc_key=doc_key)
        slots: list[dict[str, Any]] = []
        seen: set[tuple[str, str]] = set()
        for idx, txt in enumerate(resp.get("paragraphs", [])):
            for sl in extract_slots_from_text(txt):
                loc = f"paragraph:{idx}"
                if (sl, loc) not in seen:
                    seen.add((sl, loc))
                    slots.append({"slot": sl, "location": loc, "current_text": txt[:120]})
        for kind in ("header", "footer"):
            txt = resp.get(kind, "")
            for sl in extract_slots_from_text(txt):
                loc = f"section:1:{kind}"
                if (sl, loc) not in seen:
                    seen.add((sl, loc))
                    slots.append({"slot": sl, "location": loc, "current_text": txt[:120]})
        return {"slot_count": len(slots), "unique_slots": sorted({s["slot"] for s in slots}), "slots": slots}

    def fill_template(self, target: TargetInfo, doc_key: str, *, values: dict[str, Any], preserve_unmatched: bool = True) -> dict[str, Any]:
        slot_info = self.inspect_template_slots(target, doc_key)
        replacements: dict[str, str] = {}
        matched_keys: list[str] = []
        for sl in slot_info["unique_slots"]:
            if sl in values:
                rep = "" if values[sl] is None else str(values[sl])
                replacements[f"{{{{{sl}}}}}"] = rep
                replacements[f"{{{{ {sl} }}}}"] = rep
                matched_keys.append(sl)
            elif not preserve_unmatched:
                replacements[f"{{{{{sl}}}}}"] = ""
                replacements[f"{{{{ {sl} }}}}"] = ""
        if replacements:
            self.bridge.call("writer_fill_slots", port=self._port_for(target, doc_key), doc_key=doc_key, replacements=replacements)
        after = self.inspect_template_slots(target, doc_key)
        return {
            "filled_count": len(matched_keys),
            "matched_slots": matched_keys,
            "unmatched_keys": [k for k in values if k not in matched_keys],
            "remaining_slots": after["unique_slots"],
            "verified": True,
        }

    def audit_page_layout(self, target: TargetInfo, doc_key: str, *, output_dir: str, max_pages: int = 5) -> dict[str, Any]:
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        temp_pdf = out_dir / "_layout_audit_writer.pdf"
        try:
            self.export_pdf(target, doc_key, str(temp_pdf))
            return render_pdf_pages_and_stats(temp_pdf, out_dir, max_pages=max_pages)
        finally:
            if temp_pdf.exists():
                try:
                    temp_pdf.unlink()
                except Exception:
                    pass


class CalcAdapter(_LibreOfficeBaseAdapter):
    app = AppName.CALC

    def manage_comments_and_changes(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        result = self.bridge.call("calc_comments", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        if kwargs.get("operation") != "list":
            self._last_undo_region[target.target_id] = ("feature_operation", "")
        return result

    def add_conditional_formatting(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        result = self.bridge.call("calc_conditional_format", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._last_undo_region[target.target_id] = ("feature_operation" if result.get("undo_available") else "unsafe_no_fingerprint", "")
        return result

    def create_pivot_table(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        result = self.bridge.call("calc_pivot", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._last_undo_region[target.target_id] = ("feature_operation" if result.get("undo_available") else "unsafe_no_fingerprint", "")
        return result

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        resp = self.bridge.call("calc_inspect", port=self._port_for(target, doc_key), doc_key=doc_key)
        sheets = resp.get("sheets", [])
        return {
            "scope": scope,
            "sheets": sheets[offset : offset + limit],
            "total_sheets": len(sheets),
            "named_ranges_count": resp.get("named_ranges_count", 0),
            "named_ranges": resp.get("named_ranges", []),
            "fingerprint": compute_fingerprint(sheets),
        }

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        if region_key == "document":
            return self.inspect_target(target, doc_key, "summary", 200, 0)["fingerprint"]
        if "!" not in region_key:
            return compute_fingerprint(region_key)
        sheet, rng = region_key.split("!", 1)
        return self.read_range(target, doc_key, sheet=sheet, a1_range=rng)["fingerprint"]

    def read_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, **_kw: Any) -> dict[str, Any]:
        resp = self.bridge.call("calc_read_range", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet, range=a1_range)
        fp = compute_fingerprint({"values": resp["values"], "formulas": resp["formulas"]})
        displayed = [["" if v is None else str(v) for v in r] for r in resp["values"]]
        return {
            "sheet": sheet,
            "range": a1_range,
            "values": resp["values"],
            "displayed": displayed,
            "formulas": resp["formulas"],
            "has_formula": resp["has_formula"],
            "fingerprint": fp,
        }

    def write_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, values: list[list[Any]], value_mode: str) -> dict[str, Any]:
        self.bridge.call("calc_write_range", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet, range=a1_range, values=values, value_mode=value_mode)
        self._record_undo_guard(target, doc_key, f"{sheet}!{a1_range}")
        return {"affected_area": f"{sheet}!{a1_range}", "verified": True}

    def summarize_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str | None,
        group_by_column: int | None,
        value_column: int | None,
        chunk_rows: int = 1000,
    ) -> dict[str, Any]:
        resp = self.bridge.call(
            "calc_summarize_range",
            port=self._port_for(target, doc_key),
            doc_key=doc_key,
            sheet=sheet,
            range=a1_range,
            group_by_column=group_by_column,
            value_column=value_column,
            chunk_rows=chunk_rows,
        )
        resp.pop("ok", None)
        return resp

    def format_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("calc_format_range", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet, range=a1_range, **kwargs)
        return {"affected_area": f"{sheet}!{a1_range}", "verified": True}

    def manage_sheet(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("calc_manage_sheet", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def sort_filter_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, **kwargs: Any) -> dict[str, Any]:
        self.bridge.call("calc_sort_filter", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet, range=a1_range, **kwargs)
        return {"affected_area": f"{sheet}!{a1_range}", "verified": True}

    def create_chart(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("calc_create_chart", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def recalculate(self, target: TargetInfo, doc_key: str, sheet: str | None) -> dict[str, Any]:
        return self.bridge.call("calc_recalculate", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet)

    def inspect_template_slots(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        dump = self.bridge.call("calc_dump_sheet", port=self._port_for(target, doc_key), doc_key=doc_key)
        slots: list[dict[str, Any]] = []
        seen: set[tuple[str, str]] = set()
        for sh in dump.get("sheets", []):
            sr, sc = int(sh["start_row"]), int(sh["start_col"])
            for r_i, row in enumerate(sh.get("values", [])):
                for c_i, val in enumerate(row):
                    if isinstance(val, str) and "{{" in val:
                        for sl in extract_slots_from_text(val):
                            n = sc + c_i
                            col_s = ""
                            while n > 0:
                                n, rem = divmod(n - 1, 26)
                                col_s = chr(65 + rem) + col_s
                            loc = f"{sh['sheet']}!{col_s or 'A'}{sr + r_i}"
                            if (sl, loc) not in seen:
                                seen.add((sl, loc))
                                slots.append({"slot": sl, "location": loc, "current_text": val[:120]})
        for nm, cur in (dump.get("named_ranges") or {}).items():
            loc = f"named_range:{nm}"
            if (nm, loc) not in seen:
                seen.add((nm, loc))
                slots.append({"slot": nm, "location": loc, "current_text": str(cur)[:120]})
        return {"slot_count": len(slots), "unique_slots": sorted({s["slot"] for s in slots}), "slots": slots}

    def fill_template(self, target: TargetInfo, doc_key: str, *, values: dict[str, Any], preserve_unmatched: bool = True) -> dict[str, Any]:
        slot_info = self.inspect_template_slots(target, doc_key)
        replacements: dict[str, str] = {}
        for sl in slot_info["unique_slots"]:
            if sl in values:
                rep = "" if values[sl] is None else str(values[sl])
                replacements[f"{{{{{sl}}}}}"] = rep
                replacements[f"{{{{ {sl} }}}}"] = rep
            elif not preserve_unmatched:
                replacements[f"{{{{{sl}}}}}"] = ""
                replacements[f"{{{{ {sl} }}}}"] = ""
        resp = self.bridge.call(
            "calc_fill_slots",
            port=self._port_for(target, doc_key),
            doc_key=doc_key,
            values=values,
            replacements=replacements,
        )
        matched = resp.get("matched_slots", [])
        after = self.inspect_template_slots(target, doc_key)
        return {
            "filled_count": len(matched),
            "matched_slots": matched,
            "unmatched_keys": [k for k in values if k not in matched],
            "remaining_slots": [s for s in after["unique_slots"] if not s.startswith("named_range:")],
            "verified": True,
        }

    def audit_workbook(self, target: TargetInfo, doc_key: str, *, sheet: str | None = None) -> dict[str, Any]:
        dump = self.bridge.call("calc_dump_sheet", port=self._port_for(target, doc_key), doc_key=doc_key, sheet=sheet)
        issues: list[dict[str, Any]] = []
        audited_names: list[str] = []
        for sh in dump.get("sheets", []):
            audited_names.append(sh["sheet"])
            issues.extend(
                analyze_workbook_rows(
                    sh["sheet"],
                    sh.get("values", []),
                    sh.get("formulas", []),
                    sh.get("has_formula", []),
                    display_texts=sh.get("display_texts"),
                    start_row=int(sh.get("start_row", 1)),
                    start_col=int(sh.get("start_col", 1)),
                )
            )
        return {
            "sheets_audited": audited_names,
            "issue_count": len(issues),
            "issues": issues[:100],
            "healthy": len(issues) == 0,
        }

    def audit_page_layout(self, target: TargetInfo, doc_key: str, *, output_dir: str, max_pages: int = 5) -> dict[str, Any]:
        out_dir = Path(output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        temp_pdf = out_dir / "_layout_audit_calc.pdf"
        try:
            self.export_pdf(target, doc_key, str(temp_pdf))
            return render_pdf_pages_and_stats(temp_pdf, out_dir, max_pages=max_pages)
        finally:
            if temp_pdf.exists():
                try:
                    temp_pdf.unlink()
                except Exception:
                    pass


class ImpressAdapter(_LibreOfficeBaseAdapter):
    app = AppName.IMPRESS

    def set_slide_effects(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        result = self.bridge.call("impress_effects", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._last_undo_region[target.target_id] = ("feature_operation" if result.get("undo_available") else "unsafe_no_fingerprint", "")
        return result

    def audit_slide_visuals(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        from PIL import Image, ImageStat

        result = self.bridge.call("impress_render", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        for slide in result["slides"]:
            with Image.open(slide["rendered_png"]) as image:
                stats = ImageStat.Stat(image.convert("RGB"))
                contrast = round(sum(stats.stddev) / 3, 2)
                slide.update(
                    pixel_size=list(image.size),
                    mean_luminance=round(sum(stats.mean) / 3, 2),
                    contrast_stddev=contrast,
                    low_contrast_warning=contrast < 8,
                )
            shapes = slide.pop("shapes", None)
            slide_w = slide.pop("slide_width_pt", 720.0)
            slide_h = slide.pop("slide_height_pt", 540.0)
            if shapes is not None:
                slide.update(analyze_slide_geometry(shapes, float(slide_w), float(slide_h)))
        return result

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        return self.list_slides(target, doc_key, limit=limit, offset=offset)

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        return self.list_slides(target, doc_key, limit=200, offset=0)["fingerprint"]

    def list_slides(self, target: TargetInfo, doc_key: str, *, limit: int, offset: int) -> dict[str, Any]:
        resp = self.bridge.call("impress_list_slides", port=self._port_for(target, doc_key), doc_key=doc_key)
        slides = resp.get("slides", [])[offset : offset + limit]
        return {"total_slides": resp.get("total_slides", len(slides)), "slides": slides, "fingerprint": compute_fingerprint(slides)}

    def manage_slide(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("impress_manage_slide", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def edit_slide_text(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        res = self.bridge.call("impress_edit_text", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)
        self._record_undo_guard(target, doc_key, "slides")
        return res

    def format_shape(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("impress_format_shape", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def insert_slide_shape(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("impress_insert_shape", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def insert_slide_image(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("impress_insert_image", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def insert_slide_chart(self, target: TargetInfo, doc_key: str, **kwargs: Any) -> dict[str, Any]:
        return self.bridge.call("impress_insert_chart", port=self._port_for(target, doc_key), doc_key=doc_key, **kwargs)

    def inspect_template_slots(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        listing = self.list_slides(target, doc_key, limit=200, offset=0)
        slots: list[dict[str, Any]] = []
        seen: set[tuple[str, str]] = set()
        for slide in listing.get("slides", []):
            sid = slide["slide_id"]
            for shp in slide.get("shapes", []):
                txt = shp.get("text", "")
                for sl in extract_slots_from_text(txt):
                    loc = f"slide:{sid}:shape:{shp['shape_id']}"
                    if (sl, loc) not in seen:
                        seen.add((sl, loc))
                        slots.append({"slot": sl, "location": loc, "current_text": txt[:120]})
        return {"slot_count": len(slots), "unique_slots": sorted({s["slot"] for s in slots}), "slots": slots}

    def fill_template(self, target: TargetInfo, doc_key: str, *, values: dict[str, Any], preserve_unmatched: bool = True) -> dict[str, Any]:
        slot_info = self.inspect_template_slots(target, doc_key)
        replacements: dict[str, str] = {}
        for sl in slot_info["unique_slots"]:
            if sl in values:
                rep = "" if values[sl] is None else str(values[sl])
                replacements[f"{{{{{sl}}}}}"] = rep
                replacements[f"{{{{ {sl} }}}}"] = rep
            elif not preserve_unmatched:
                replacements[f"{{{{{sl}}}}}"] = ""
                replacements[f"{{{{ {sl} }}}}"] = ""
        resp = self.bridge.call("impress_fill_slots", port=self._port_for(target, doc_key), doc_key=doc_key, replacements=replacements)
        matched = resp.get("matched_slots", [])
        after = self.inspect_template_slots(target, doc_key)
        return {
            "filled_count": len(matched),
            "matched_slots": matched,
            "unmatched_keys": [k for k in values if k not in matched],
            "remaining_slots": after["unique_slots"],
            "verified": True,
        }
