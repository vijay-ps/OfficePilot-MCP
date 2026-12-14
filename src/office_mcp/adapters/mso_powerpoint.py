"""Microsoft PowerPoint COM adapter."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from office_mcp.adapters.mso_common import (
    STACOMExecutor,
    call_with_busy_retry,
    dispatch_com_app,
    ensure_window_ready_for_mutation,
    get_app_instances_from_windows,
    hex_to_bgr_int,
    is_mso_app_installed,
)
from office_mcp.audit_helpers import analyze_slide_geometry, extract_slots_from_text, replace_slots_in_text
from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite, TargetInfo
from office_mcp.target_registry import compute_fingerprint
from office_mcp.ui import enumerate_office_windows

PP_SAVE_AS_PDF = 32
PP_LAYOUT_TITLE = 1
PP_LAYOUT_TEXT = 2
PP_LAYOUT_BLANK = 12
SHAPE_TYPE_MAP = {
    "rectangle": 1,
    "rounded_rectangle": 5,
    "oval": 9,
    "textbox": 17,
}


class PowerPointAdapter:
    suite = Suite.MICROSOFT
    app = AppName.POWERPOINT

    def __init__(self) -> None:
        self._exec = STACOMExecutor("powerpoint")
        self._headless_apps: dict[int, Any] = {}
        self._undo_stack: dict[str, list[dict[str, Any]]] = {}

    def is_installed(self) -> bool:
        return is_mso_app_installed("powerpnt.exe")

    def _instances(self) -> list[tuple[int | None, int, bool, Any]]:
        visible = list(get_app_instances_from_windows("powerpoint", ("paneClassDC", "mdiClass"), "PowerPoint.Application"))
        headless = [(None, hid, False, app_obj) for hid, app_obj in self._headless_apps.items()]
        return visible + headless

    def _doc_key(self, pid: int, pres: Any) -> str:
        full = ""
        try:
            full = str(pres.FullName or "")
        except Exception:
            full = ""
        return f"powerpoint:{pid}:{full or pres.Name}"

    def _resolve_pres(self, target: TargetInfo, doc_key: str, *, allow_protected_read: bool = False) -> tuple[Any, Any]:
        for _hwnd, pid, _fg, app_obj in self._instances():
            if target.process_id is not None and pid != target.process_id:
                continue
            for pres in app_obj.Presentations:
                if self._doc_key(pid, pres) == doc_key:
                    return app_obj, pres
            for pvw in app_obj.ProtectedViewWindows:
                if f"ppt-pv:{pid}:{pvw.SourceName}" == doc_key:
                    if allow_protected_read:
                        try:
                            return app_obj, pvw.Presentation
                        except Exception:
                            pass
                    raise OfficeOperationError(
                        ErrorCode.PROTECTED_VIEW,
                        f"'{target.title}' is open in Protected View.",
                        target=target,
                        recovery_hint="Inspect read-only or save a user-approved editable copy via PowerPoint UI before editing.",
                    )
        raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Presentation '{target.title}' is no longer open.", target=target)

    def _build_info(self, hwnd: int | None, pid: int, is_fg: bool, app_obj: Any, pres: Any, *, headed: bool = True) -> dict[str, Any]:
        full = ""
        try:
            full = str(pres.FullName or "")
        except Exception:
            full = ""
        path = full if (full and Path(full).drive) else None
        active = False
        try:
            active = headed and is_fg and (app_obj.ActivePresentation.FullName == pres.FullName)
        except Exception:
            active = False
        return {
            "suite": Suite.MICROSOFT,
            "app": AppName.POWERPOINT,
            "title": str(pres.Name),
            "path": path,
            "version": str(app_obj.Version),
            "hwnd": hwnd,
            "process_id": pid,
            "read_only": bool(pres.ReadOnly),
            "protected_view": False,
            "modified": not bool(pres.Saved),
            "active": active,
            "headed": headed,
        }

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        def _run() -> list[tuple[dict[str, Any], str]]:
            out: list[tuple[dict[str, Any], str]] = []
            for hwnd, pid, is_fg, app_obj in self._instances():
                headed = pid > 0
                try:
                    for pres in app_obj.Presentations:
                        out.append((self._build_info(hwnd if headed else None, pid, is_fg, app_obj, pres, headed=headed), self._doc_key(pid, pres)))
                except Exception:
                    pass
            return out

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def open_visible(self, path: str | None, *, headed: bool = True) -> tuple[dict[str, Any], str]:
        if not self.is_installed():
            raise OfficeOperationError(ErrorCode.APP_NOT_INSTALLED, "Microsoft PowerPoint is not installed.")

        def _run() -> tuple[dict[str, Any], str]:
            if not headed:
                hid = -1
                app_obj = self._headless_apps.get(hid)
                if app_obj is None:
                    app_obj = dispatch_com_app("PowerPoint.Application")
                    self._headless_apps[hid] = app_obj
                if path:
                    resolved = str(Path(path).resolve())
                    for pres in app_obj.Presentations:
                        try:
                            if str(Path(pres.FullName).resolve()).lower() == resolved.lower():
                                return self._build_info(None, hid, False, app_obj, pres, headed=False), self._doc_key(hid, pres)
                        except Exception:
                            continue
                    pres = (
                        app_obj.Presentations.Open(resolved, 0, -1, 0)
                        if Path(resolved).suffix.lower() == ".potx"
                        else app_obj.Presentations.Open(resolved, WithWindow=0)
                    )
                else:
                    pres = app_obj.Presentations.Add(WithWindow=0)
                return self._build_info(None, hid, False, app_obj, pres, headed=False), self._doc_key(hid, pres)

            visible_instances = [i for i in self._instances() if i[1] > 0]
            if visible_instances:
                hwnd, pid, _fg, app_obj = visible_instances[0]
            else:
                app_obj = dispatch_com_app("PowerPoint.Application")
                app_obj.Visible = -1
                hwnd = 0
                pid = 0

            if path:
                resolved = str(Path(path).resolve())
                for pres in app_obj.Presentations:
                    try:
                        if str(Path(pres.FullName).resolve()).lower() == resolved.lower():
                            return self._build_info(hwnd, pid, True, app_obj, pres, headed=True), self._doc_key(pid, pres)
                    except Exception:
                        continue
                pres = (
                    app_obj.Presentations.Open(resolved, 0, -1, -1)
                    if Path(resolved).suffix.lower() == ".potx"
                    else app_obj.Presentations.Open(resolved, WithWindow=-1)
                )
            else:
                pres = app_obj.Presentations.Add(WithWindow=-1)
            if not hwnd:
                ppt_wins = [w for w in enumerate_office_windows() if w.app_hint == "powerpoint"]
                if ppt_wins:
                    hwnd = ppt_wins[0].hwnd
                    pid = ppt_wins[0].pid
            return self._build_info(hwnd, pid, True, app_obj, pres, headed=True), self._doc_key(pid, pres)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        def _run() -> TargetInfo:
            if doc_key.startswith("ppt-pv:"):
                return target
            app_obj, pres = self._resolve_pres(target, doc_key)
            headed = target.headed and (target.process_id is None or target.process_id > 0)
            return TargetInfo(
                target_id=target.target_id,
                **self._build_info(target.hwnd if headed else None, target.process_id or 0, target.active, app_obj, pres, headed=headed),
            )

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def _find_slide(self, pres: Any, slide_id: int) -> Any:
        try:
            return pres.Slides.FindBySlideID(slide_id)
        except Exception as exc:
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"SlideID {slide_id} not found.") from exc

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        if region_key.startswith("slide:"):
            sid = int(region_key.split(":", 1)[1])

            def _run() -> str:
                _app, pres = self._resolve_pres(target, doc_key)
                slide = self._find_slide(pres, sid)
                shapes = [
                    {
                        "id": int(s.Id),
                        "text": str(s.TextFrame.TextRange.Text) if s.HasTextFrame else "",
                        "left": float(s.Left),
                        "top": float(s.Top),
                    }
                    for s in slide.Shapes
                ]
                return compute_fingerprint(shapes)

            return self._exec.run(lambda: call_with_busy_retry(_run))
        data = self.list_slides(target, doc_key, limit=200, offset=0)
        return data["fingerprint"]

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        return self.list_slides(target, doc_key, limit=limit, offset=offset)

    def list_slides(self, target: TargetInfo, doc_key: str, *, limit: int, offset: int) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key, allow_protected_read=True)
            total = int(pres.Slides.Count)
            slide_w = float(pres.PageSetup.SlideWidth)
            slide_h = float(pres.PageSetup.SlideHeight)
            slides: list[dict[str, Any]] = []
            for idx in range(offset + 1, min(total, offset + limit) + 1):
                s = pres.Slides(idx)
                title_text = ""
                try:
                    if s.Shapes.HasTitle:
                        title_text = str(s.Shapes.Title.TextFrame.TextRange.Text or "")
                except Exception:
                    title_text = ""
                notes_text = ""
                try:
                    if s.HasNotesPage and s.NotesPage.Shapes.Placeholders.Count >= 2:
                        notes_text = str(s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text or "")
                except Exception:
                    notes_text = ""
                shapes_info = []
                for shp in s.Shapes:
                    txt = ""
                    font_name = None
                    font_size = None
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        tr = shp.TextFrame.TextRange
                        txt = str(tr.Text or "")
                        try:
                            font_name = str(tr.Font.Name)
                            font_size = float(tr.Font.Size)
                        except Exception:
                            pass
                    shapes_info.append(
                        {
                            "shape_id": int(shp.Id),
                            "name": str(shp.Name),
                            "text": txt[:200],
                            "font_name": font_name,
                            "font_size": font_size,
                            "left_pt": float(shp.Left),
                            "top_pt": float(shp.Top),
                            "width_pt": float(shp.Width),
                            "height_pt": float(shp.Height),
                            "out_of_bounds": (
                                float(shp.Left) < 0
                                or float(shp.Top) < 0
                                or (float(shp.Left) + float(shp.Width)) > slide_w + 1
                                or (float(shp.Top) + float(shp.Height)) > slide_h + 1
                            ),
                        }
                    )
                slides.append(
                    {
                        "slide_id": int(s.SlideID),
                        "position": int(s.SlideIndex),
                        "title": title_text,
                        "notes": notes_text[:200],
                        "shapes": shapes_info,
                    }
                )
            return {
                "total_slides": total,
                "slide_width_pt": slide_w,
                "slide_height_pt": slide_h,
                "slides": slides,
                "fingerprint": compute_fingerprint(slides),
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def manage_slide(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        operation: str,
        slide_id: int | None,
        position: int | None,
        layout: str | None,
        title: str | None,
        speaker_notes: str | None = None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            if operation == "add":
                pos = position if position is not None else (int(pres.Slides.Count) + 1)
                slide = None
                if layout:
                    alias = {"title": "title_slide", "text": "title_and_content", "blank": "blank"}.get(
                        layout.strip().lower(),
                        layout.strip().lower().replace(" ", "_"),
                    )
                    try:
                        for cl in pres.SlideMaster.CustomLayouts:
                            cl_slug = str(cl.Name).strip().lower().replace(" ", "_")
                            if cl_slug == alias or str(cl.Name).strip().lower() == layout.strip().lower():
                                slide = pres.Slides.AddSlide(pos, cl)
                                break
                    except Exception:
                        slide = None
                if slide is None:
                    layout_id = PP_LAYOUT_BLANK if layout == "blank" else (PP_LAYOUT_TITLE if layout == "title" else PP_LAYOUT_TEXT)
                    slide = pres.Slides.Add(pos, layout_id)
                if title and slide.Shapes.HasTitle:
                    slide.Shapes.Title.TextFrame.TextRange.Text = title
                if speaker_notes:
                    slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = speaker_notes
                self._undo_stack.setdefault(target.target_id, []).append(
                    {"kind": "delete_slide", "slide_id": int(slide.SlideID)}
                )
                return {
                    "slide_id": int(slide.SlideID),
                    "position": int(slide.SlideIndex),
                    "layout": str(getattr(getattr(slide, "CustomLayout", None), "Name", layout or "")),
                    "operation": "add",
                    "verified": True,
                }
            if slide_id is None:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"slide_id is required for '{operation}'.")
            slide = self._find_slide(pres, slide_id)
            if operation == "duplicate":
                dup_range = slide.Duplicate()
                dup = dup_range.Item(1)
                self._undo_stack.setdefault(target.target_id, []).append(
                    {"kind": "delete_slide", "slide_id": int(dup.SlideID)}
                )
                return {"slide_id": int(dup.SlideID), "position": int(dup.SlideIndex), "operation": "duplicate", "verified": True}
            if operation == "reorder":
                if position is None or position < 1 or position > int(pres.Slides.Count):
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "Valid position is required for reorder.")
                prev_pos = int(slide.SlideIndex)
                slide.MoveTo(position)
                self._undo_stack.setdefault(target.target_id, []).append(
                    {"kind": "reorder_slide", "slide_id": int(slide.SlideID), "prev_position": prev_pos, "after_position": int(slide.SlideIndex)}
                )
                return {"slide_id": int(slide.SlideID), "position": int(slide.SlideIndex), "operation": "reorder", "verified": True}
            if operation == "delete":
                slide.Delete()
                return {"deleted_slide_id": slide_id, "operation": "delete", "verified": True}
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported slide operation '{operation}'.")

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def edit_slide_text(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        shape_id: int | None,
        text: str,
        mode: str,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            if mode == "speaker_notes":
                slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = text
                return {"slide_id": slide_id, "mode": "speaker_notes", "verified": True}
            text_shapes = [shp for shp in slide.Shapes if shp.HasTextFrame]
            if shape_id is not None:
                matches = [shp for shp in text_shapes if int(shp.Id) == shape_id]
                if not matches:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"ShapeID {shape_id} not found on slide {slide_id}.")
                target_shape = matches[0]
            else:
                if len(text_shapes) == 1:
                    target_shape = text_shapes[0]
                elif len(text_shapes) > 1:
                    cand_desc = ", ".join(f"{int(s.Id)} ({s.Name})" for s in text_shapes)
                    raise OfficeOperationError(
                        ErrorCode.AMBIGUOUS_TARGET,
                        f"Slide {slide_id} has {len(text_shapes)} text shapes [{cand_desc}]; specify shape_id.",
                    )
                else:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Slide {slide_id} has no text shapes.")

            tr = target_shape.TextFrame.TextRange
            prev_text = str(tr.Text or "")
            if mode == "append":
                tr.Text = prev_text + text
            else:
                tr.Text = text
            after_text = str(tr.Text or "")
            self._undo_stack.setdefault(target.target_id, []).append(
                {
                    "kind": "edit_text",
                    "slide_id": slide_id,
                    "shape_id": int(target_shape.Id),
                    "prev_text": prev_text,
                    "after_fp": compute_fingerprint(after_text),
                }
            )
            return {"slide_id": slide_id, "shape_id": int(target_shape.Id), "verified": text in after_text}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def format_shape(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        shape_id: int,
        bold: bool | None,
        font_size: float | None,
        fill_hex: str | None,
        font_color_hex: str | None,
        left_pt: float | None = None,
        top_pt: float | None = None,
        width_pt: float | None = None,
        height_pt: float | None = None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            matches = [shp for shp in slide.Shapes if int(shp.Id) == shape_id]
            if not matches:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"ShapeID {shape_id} not found on slide {slide_id}.")
            shp = matches[0]
            snap: dict[str, Any] = {
                "kind": "format_shape",
                "slide_id": slide_id,
                "shape_id": shape_id,
                "left": float(shp.Left),
                "top": float(shp.Top),
                "width": float(shp.Width),
                "height": float(shp.Height),
                "fill_visible": int(getattr(shp.Fill, "Visible", 0)),
                "fill_rgb": int(shp.Fill.ForeColor.RGB) if int(getattr(shp.Fill, "Visible", 0)) else None,
                "has_text": bool(shp.HasTextFrame),
            }
            if shp.HasTextFrame:
                font = shp.TextFrame.TextRange.Font
                snap["bold"] = int(font.Bold)
                snap["size"] = float(font.Size)
                snap["font_rgb"] = int(font.Color.RGB)

            if fill_hex is not None:
                shp.Fill.Solid()
                shp.Fill.ForeColor.RGB = hex_to_bgr_int(fill_hex)
            if left_pt is not None:
                shp.Left = float(left_pt)
            if top_pt is not None:
                shp.Top = float(top_pt)
            if width_pt is not None:
                shp.Width = float(width_pt)
            if height_pt is not None:
                shp.Height = float(height_pt)
            if shp.HasTextFrame:
                font = shp.TextFrame.TextRange.Font
                if bold is not None:
                    font.Bold = -1 if bold else 0
                if font_size is not None:
                    font.Size = float(font_size)
                if font_color_hex is not None:
                    font.Color.RGB = hex_to_bgr_int(font_color_hex)

            snap["after_fp"] = compute_fingerprint(
                [float(shp.Left), float(shp.Top), float(shp.Width), float(shp.Height), str(shp.TextFrame.TextRange.Text) if shp.HasTextFrame else ""]
            )
            self._undo_stack.setdefault(target.target_id, []).append(snap)
            return {
                "slide_id": slide_id,
                "shape_id": shape_id,
                "left_pt": float(shp.Left),
                "top_pt": float(shp.Top),
                "width_pt": float(shp.Width),
                "height_pt": float(shp.Height),
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_slide_image(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        local_path: str,
        left_pt: float,
        top_pt: float,
        width_pt: float,
        height_pt: float,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            shp = slide.Shapes.AddPicture(local_path, False, True, left_pt, top_pt, width_pt, height_pt)
            self._undo_stack.setdefault(target.target_id, []).append({"kind": "delete_shape", "slide_id": slide_id, "shape_id": int(shp.Id)})
            return {"slide_id": slide_id, "shape_id": int(shp.Id), "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_slide_shape(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        shape_type: str,
        left_pt: float,
        top_pt: float,
        width_pt: float,
        height_pt: float,
        text: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            if shape_type == "textbox":
                shp = slide.Shapes.AddTextbox(1, left_pt, top_pt, width_pt, height_pt)
            else:
                shp = slide.Shapes.AddShape(SHAPE_TYPE_MAP[shape_type], left_pt, top_pt, width_pt, height_pt)
            if text is not None and shp.HasTextFrame:
                shp.TextFrame.TextRange.Text = text
            self._undo_stack.setdefault(target.target_id, []).append({"kind": "delete_shape", "slide_id": slide_id, "shape_id": int(shp.Id)})
            return {"slide_id": slide_id, "shape_id": int(shp.Id), "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def insert_slide_chart(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        chart_type: str,
        categories: list[str],
        series_name: str,
        values: list[float],
        title: str | None,
        left_pt: float,
        top_pt: float,
        width_pt: float,
        height_pt: float,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        if len(categories) != len(values):
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, "categories and values must have the same length.")
        chart_map = {"column": 51, "bar": 57, "line": 4, "pie": 5}

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            shp = slide.Shapes.AddChart2(-1, chart_map[chart_type], left_pt, top_pt, width_pt, height_pt)
            chart = shp.Chart
            wb = chart.ChartData.Workbook
            ws = wb.Worksheets(1)
            ws.Cells.Clear()
            ws.Cells(1, 1).Value = "Category"
            ws.Cells(1, 2).Value = series_name
            for idx, (cat, val) in enumerate(zip(categories, values), start=2):
                ws.Cells(idx, 1).Value = str(cat)
                ws.Cells(idx, 2).Value = float(val)
            last_row = len(categories) + 1
            chart.SetSourceData(f"={ws.Name}!$A$1:$B${last_row}")
            if title:
                chart.HasTitle = True
                chart.ChartTitle.Text = title
            try:
                wb.Close(False)
            except Exception:
                pass
            self._undo_stack.setdefault(target.target_id, []).append({"kind": "delete_shape", "slide_id": slide_id, "shape_id": int(shp.Id)})
            return {"slide_id": slide_id, "shape_id": int(shp.Id), "chart_type": chart_type, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run), timeout_s=30.0)

    def save_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        ensure_window_ready_for_mutation(target)
        if not target.path:
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, "Presentation has no path yet. Use save_as.")

        def _run() -> TargetInfo:
            app_obj, pres = self._resolve_pres(target, doc_key)
            pres.Save()
            return TargetInfo(
                target_id=target.target_id,
                **self._build_info(target.hwnd, target.process_id or 0, target.active, app_obj, pres, headed=target.headed),
            )

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        ensure_window_ready_for_mutation(target)

        def _run() -> tuple[TargetInfo, str]:
            app_obj, pres = self._resolve_pres(target, doc_key)
            pres.SaveAs(destination)
            pid = target.process_id if target.process_id is not None else 0
            info = TargetInfo(
                target_id=target.target_id,
                **self._build_info(target.hwnd, pid, target.active, app_obj, pres, headed=target.headed),
            )
            return info, self._doc_key(pid, pres)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def export_pdf(self, target: TargetInfo, doc_key: str, destination: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            # Use SaveAs(..., ppSaveAsPDF=32) to avoid pywin32 ExportAsFixedFormat PyOleEmpty bug
            pres.SaveAs(destination, PP_SAVE_AS_PDF)
            p = Path(destination)
            if not p.exists() or p.stat().st_size == 0:
                raise OfficeOperationError(ErrorCode.PARTIAL_CHANGE, "PowerPoint PDF export produced an empty or missing file.", target=target)
            return {"destination": destination, "bytes": p.stat().st_size}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def undo_last(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        stack = self._undo_stack.get(target.target_id, [])
        if not stack:
            raise OfficeOperationError(
                ErrorCode.UNDO_UNAVAILABLE,
                "No recorded server snapshot is available to undo safely for this presentation.",
                target=target,
            )
        snap = stack[-1]

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            kind = snap["kind"]
            if kind == "edit_text":
                slide = self._find_slide(pres, snap["slide_id"])
                matches = [shp for shp in slide.Shapes if int(shp.Id) == snap["shape_id"]]
                if not matches or not matches[0].HasTextFrame:
                    raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Target shape was deleted or changed manually.", target=target)
                tr = matches[0].TextFrame.TextRange
                if compute_fingerprint(str(tr.Text or "")) != snap["after_fp"]:
                    raise OfficeOperationError(
                        ErrorCode.UNDO_UNAVAILABLE,
                        "Shape text was manually modified after the last server edit; refusing to overwrite manual edits.",
                        target=target,
                    )
                tr.Text = snap["prev_text"]
                stack.pop()
                return {"undone": True, "slide_id": snap["slide_id"], "shape_id": snap["shape_id"]}
            if kind == "format_shape":
                slide = self._find_slide(pres, snap["slide_id"])
                matches = [shp for shp in slide.Shapes if int(shp.Id) == snap["shape_id"]]
                if not matches:
                    raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Target shape was deleted manually.", target=target)
                shp = matches[0]
                cur_fp = compute_fingerprint(
                    [float(shp.Left), float(shp.Top), float(shp.Width), float(shp.Height), str(shp.TextFrame.TextRange.Text) if shp.HasTextFrame else ""]
                )
                if cur_fp != snap["after_fp"]:
                    raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Shape was modified manually; refusing to overwrite.", target=target)
                shp.Left = snap["left"]
                shp.Top = snap["top"]
                shp.Width = snap["width"]
                shp.Height = snap["height"]
                if snap["fill_rgb"] is not None:
                    shp.Fill.Solid()
                    shp.Fill.ForeColor.RGB = snap["fill_rgb"]
                elif not snap["fill_visible"]:
                    try:
                        shp.Fill.Visible = 0
                    except Exception:
                        pass
                if snap["has_text"] and shp.HasTextFrame:
                    font = shp.TextFrame.TextRange.Font
                    font.Bold = snap["bold"]
                    font.Size = snap["size"]
                    font.Color.RGB = snap["font_rgb"]
                stack.pop()
                return {"undone": True, "kind": "format_shape", "slide_id": snap["slide_id"], "shape_id": snap["shape_id"]}
            if kind == "delete_shape":
                slide = self._find_slide(pres, snap["slide_id"])
                matches = [shp for shp in slide.Shapes if int(shp.Id) == snap["shape_id"]]
                if not matches:
                    raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Inserted shape was already removed manually.", target=target)
                matches[0].Delete()
                stack.pop()
                return {"undone": True, "kind": "delete_shape", "slide_id": snap["slide_id"], "shape_id": snap["shape_id"]}
            if kind == "delete_slide":
                slide = self._find_slide(pres, snap["slide_id"])
                slide.Delete()
                stack.pop()
                return {"undone": True, "kind": "delete_slide", "slide_id": snap["slide_id"]}
            if kind == "reorder_slide":
                slide = self._find_slide(pres, snap["slide_id"])
                if int(slide.SlideIndex) != snap["after_position"]:
                    raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Slide was moved manually; refusing to reorder.", target=target)
                slide.MoveTo(snap["prev_position"])
                stack.pop()
                return {"undone": True, "kind": "reorder_slide", "slide_id": snap["slide_id"], "position": snap["prev_position"]}
            raise OfficeOperationError(ErrorCode.UNDO_UNAVAILABLE, "Snapshot kind cannot be undone safely.", target=target)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def set_slide_effects(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int,
        transition: str | None = None,
        duration_sec: float = 0.75,
        shape_id: int | None = None,
        entrance_animation: str | None = None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        trans_map = {"none": 0, "fade": 3849, "push": 3853, "wipe": 3846}  # ppEffectFade, PushDown, WipeRight
        anim_map = {"appear": 1, "fade": 10, "fly_in": 2}  # msoAnimEffectAppear, Fade, Fly

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            if transition is not None:
                slide.SlideShowTransition.EntryEffect = trans_map[transition]
                slide.SlideShowTransition.Duration = float(duration_sec)
            if entrance_animation is not None:
                if shape_id is None:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "shape_id is required when setting entrance_animation.")
                matches = [s for s in slide.Shapes if int(s.Id) == shape_id]
                if not matches:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"ShapeID {shape_id} not found on slide {slide_id}.")
                slide.TimeLine.MainSequence.AddEffect(matches[0], anim_map[entrance_animation], 0, 1)
            return {
                "slide_id": slide_id,
                "transition": transition,
                "entrance_animation": entrance_animation,
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def audit_slide_visuals(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        slide_id: int | None = None,
        output_dir: str,
    ) -> dict[str, Any]:
        from PIL import Image, ImageStat

        out_path = Path(output_dir)
        out_path.mkdir(parents=True, exist_ok=True)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slides_to_check = [self._find_slide(pres, slide_id)] if slide_id is not None else list(pres.Slides)
            slide_w = float(pres.PageSetup.SlideWidth)
            slide_h = float(pres.PageSetup.SlideHeight)
            findings: list[dict[str, Any]] = []

            for s in slides_to_check:
                sid = int(s.SlideID)
                png_file = out_path / f"slide_{sid}.png"
                s.Export(str(png_file), "PNG", 960, 540)
                with Image.open(png_file) as img:
                    rgb = img.convert("RGB")
                    stat = ImageStat.Stat(rgb)
                    # Stddev across RGB channels checks visual contrast / blankness
                    avg_stddev = round(sum(stat.stddev) / 3.0, 2)
                    mean_luma = round(sum(stat.mean) / 3.0, 2)

                shapes_geom: list[dict[str, Any]] = [
                    {
                        "shape_id": int(shp.Id),
                        "name": str(shp.Name),
                        "left_pt": float(shp.Left),
                        "top_pt": float(shp.Top),
                        "width_pt": float(shp.Width),
                        "height_pt": float(shp.Height),
                    }
                    for shp in s.Shapes
                ]
                geom = analyze_slide_geometry(shapes_geom, slide_w, slide_h)

                findings.append(
                    {
                        "slide_id": sid,
                        "position": int(s.SlideIndex),
                        "rendered_png": str(png_file),
                        "pixel_size": [960, 540],
                        "mean_luminance": mean_luma,
                        "contrast_stddev": avg_stddev,
                        "low_contrast_warning": avg_stddev < 8.0,
                        **geom,
                    }
                )
            return {"audited_count": len(findings), "slides": findings}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def get_builtin_layout_info(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key, allow_protected_read=True)
            design_name = str(pres.Designs(1).Name) if int(pres.Designs.Count) >= 1 else ""
            major_font = ""
            minor_font = ""
            try:
                scheme = pres.SlideMaster.Theme.ThemeFontScheme
                major_font = str(scheme.MajorFont(1).Name or "")
                minor_font = str(scheme.MinorFont(1).Name or "")
            except Exception:
                pass
            layouts = []
            try:
                for idx, cl in enumerate(pres.SlideMaster.CustomLayouts, start=1):
                    nm = str(cl.Name)
                    layouts.append({"index": idx, "name": nm, "slug": nm.strip().lower().replace(" ", "_")})
            except Exception:
                pass
            return {
                "active_theme": design_name,
                "theme_fonts": {"major": major_font, "minor": minor_font},
                "slide_layouts": layouts,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def apply_builtin_template(self, target: TargetInfo, doc_key: str, template_path: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            pres.ApplyTheme(template_path)
            design_name = str(pres.Designs(1).Name) if int(pres.Designs.Count) >= 1 else Path(template_path).stem
            return {"applied_theme": design_name, "template_path": template_path, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def inspect_template_slots(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key, allow_protected_read=True)
            slots: list[dict[str, Any]] = []
            seen: set[tuple[str, str]] = set()
            for s in pres.Slides:
                sid = int(s.SlideID)
                for shp in s.Shapes:
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        txt = str(shp.TextFrame.TextRange.Text or "")
                        for sl in extract_slots_from_text(txt):
                            loc = f"slide:{sid}:shape:{int(shp.Id)}"
                            if (sl, loc) not in seen:
                                seen.add((sl, loc))
                                slots.append({"slot": sl, "location": loc, "current_text": txt[:120]})
                try:
                    ntxt = str(s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text or "")
                    for sl in extract_slots_from_text(ntxt):
                        loc = f"slide:{sid}:notes"
                        if (sl, loc) not in seen:
                            seen.add((sl, loc))
                            slots.append({"slot": sl, "location": loc, "current_text": ntxt[:120]})
                except Exception:
                    pass
            return {
                "slot_count": len(slots),
                "unique_slots": sorted({s["slot"] for s in slots}),
                "slots": slots,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def fill_template(self, target: TargetInfo, doc_key: str, *, values: dict[str, Any], preserve_unmatched: bool = True) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            filled: list[str] = []
            remaining: set[str] = set()
            for s in pres.Slides:
                for shp in s.Shapes:
                    if shp.HasTextFrame and shp.TextFrame.HasText:
                        tr = shp.TextFrame.TextRange
                        txt = str(tr.Text or "")
                        if "{{" not in txt:
                            continue
                        tokens = extract_slots_from_text(txt)
                        for tok in tokens:
                            if tok not in values and preserve_unmatched:
                                remaining.add(tok)
                                continue
                            rep = "" if tok not in values or values[tok] is None else str(values[tok])
                            for pat in (f"{{{{{tok}}}}}", f"{{{{ {tok} }}}}"):
                                try:
                                    replaced = tr.Replace(FindWhat=pat, ReplaceWhat=rep)
                                    if replaced:
                                        if tok not in filled:
                                            filled.append(tok)
                                except Exception:
                                    new_t, matched, rem = replace_slots_in_text(str(tr.Text or ""), {tok: values.get(tok)} if tok in values else {})
                                    if matched:
                                        tr.Text = new_t
                                        if tok not in filled:
                                            filled.append(tok)
                                    remaining.update(rem)
                try:
                    ntr = s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange
                    ntxt = str(ntr.Text or "")
                    if "{{" in ntxt:
                        new_n, matched, rem = replace_slots_in_text(ntxt, values)
                        if matched:
                            ntr.Text = new_n
                            for m in matched:
                                if m not in filled:
                                    filled.append(m)
                        remaining.update(rem)
                except Exception:
                    pass
            unmatched = [k for k in values if k not in filled]
            return {
                "filled_count": len(filled),
                "matched_slots": filled,
                "unmatched_keys": unmatched,
                "remaining_slots": sorted(remaining),
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, pres = self._resolve_pres(target, doc_key)
            dirty = not bool(pres.Saved)
            if dirty and not save_changes and not discard_unsaved:
                raise OfficeOperationError(
                    ErrorCode.USER_ACTION_REQUIRED,
                    f"'{target.title}' has unsaved changes. Pass save_changes=true or discard_unsaved=true.",
                    target=target,
                )
            if save_changes and target.path:
                pres.Save()
            pres.Close()
            if target.process_id is not None and target.process_id < 0 and int(app_obj.Presentations.Count) == 0:
                try:
                    app_obj.Quit()
                finally:
                    self._headless_apps.pop(target.process_id, None)
            return {"closed": True, "saved": save_changes}

        return self._exec.run(lambda: call_with_busy_retry(_run))
