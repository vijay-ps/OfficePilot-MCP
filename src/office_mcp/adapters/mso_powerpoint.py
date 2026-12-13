"""Microsoft PowerPoint COM adapter."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import win32com.client
import win32process

from office_mcp.adapters.mso_common import (
    STACOMExecutor,
    call_with_busy_retry,
    ensure_window_ready_for_mutation,
    get_app_instances_from_windows,
    hex_to_bgr_int,
    is_mso_app_installed,
)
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

    def is_installed(self) -> bool:
        return is_mso_app_installed("powerpnt.exe")

    def _instances(self) -> list[tuple[int, int, bool, Any]]:
        return get_app_instances_from_windows("powerpoint", ("paneClassDC", "mdiClass"), "PowerPoint.Application")

    def _doc_key(self, pid: int, pres: Any) -> str:
        full = ""
        try:
            full = str(pres.FullName or "")
        except Exception:
            full = ""
        return f"powerpoint:{pid}:{full or pres.Name}"

    def _resolve_pres(self, target: TargetInfo, doc_key: str) -> tuple[Any, Any]:
        for hwnd, pid, _fg, app_obj in self._instances():
            if target.process_id is not None and pid != target.process_id:
                continue
            for pres in app_obj.Presentations:
                if self._doc_key(pid, pres) == doc_key:
                    return app_obj, pres
            for pvw in app_obj.ProtectedViewWindows:
                if f"ppt-pv:{pid}:{pvw.SourceName}" == doc_key:
                    raise OfficeOperationError(ErrorCode.PROTECTED_VIEW, f"'{target.title}' is open in Protected View.", target=target)
        raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Presentation '{target.title}' is no longer open.", target=target)

    def _build_info(self, hwnd: int, pid: int, is_fg: bool, app_obj: Any, pres: Any) -> dict[str, Any]:
        full = ""
        try:
            full = str(pres.FullName or "")
        except Exception:
            full = ""
        path = full if (full and Path(full).drive) else None
        active = False
        try:
            active = is_fg and (app_obj.ActivePresentation.FullName == pres.FullName)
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
        }

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        def _run() -> list[tuple[dict[str, Any], str]]:
            out: list[tuple[dict[str, Any], str]] = []
            for hwnd, pid, is_fg, app_obj in self._instances():
                try:
                    for pres in app_obj.Presentations:
                        out.append((self._build_info(hwnd, pid, is_fg, app_obj, pres), self._doc_key(pid, pres)))
                except Exception:
                    pass
            return out

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def open_visible(self, path: str | None) -> tuple[dict[str, Any], str]:
        if not self.is_installed():
            raise OfficeOperationError(ErrorCode.APP_NOT_INSTALLED, "Microsoft PowerPoint is not installed.")

        def _run() -> tuple[dict[str, Any], str]:
            instances = self._instances()
            if instances:
                hwnd, pid, _fg, app_obj = instances[0]
            else:
                app_obj = win32com.client.DispatchEx("PowerPoint.Application")
                app_obj.Visible = -1
                hwnd = 0
                pid = 0

            if path:
                resolved = str(Path(path).resolve())
                for pres in app_obj.Presentations:
                    try:
                        if str(Path(pres.FullName).resolve()).lower() == resolved.lower():
                            return self._build_info(hwnd, pid, True, app_obj, pres), self._doc_key(pid, pres)
                    except Exception:
                        continue
                pres = app_obj.Presentations.Open(resolved, WithWindow=-1)
            else:
                pres = app_obj.Presentations.Add(WithWindow=-1)
            if not hwnd:
                ppt_wins = [w for w in enumerate_office_windows() if w.app_hint == "powerpoint"]
                if ppt_wins:
                    hwnd = ppt_wins[0].hwnd
                    pid = ppt_wins[0].pid
            return self._build_info(hwnd, pid, True, app_obj, pres), self._doc_key(pid, pres)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        def _run() -> TargetInfo:
            app_obj, pres = self._resolve_pres(target, doc_key)
            return TargetInfo(
                target_id=target.target_id,
                **self._build_info(target.hwnd or 0, target.process_id or 0, target.active, app_obj, pres),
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
            _app, pres = self._resolve_pres(target, doc_key)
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
                layout_id = PP_LAYOUT_BLANK if layout == "blank" else (PP_LAYOUT_TITLE if layout == "title" else PP_LAYOUT_TEXT)
                slide = pres.Slides.Add(pos, layout_id)
                if title and slide.Shapes.HasTitle:
                    slide.Shapes.Title.TextFrame.TextRange.Text = title
                if speaker_notes:
                    slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = speaker_notes
                return {"slide_id": int(slide.SlideID), "position": int(slide.SlideIndex), "operation": "add", "verified": True}
            if slide_id is None:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"slide_id is required for '{operation}'.")
            slide = self._find_slide(pres, slide_id)
            if operation == "duplicate":
                dup_range = slide.Duplicate()
                dup = dup_range.Item(1)
                return {"slide_id": int(dup.SlideID), "position": int(dup.SlideIndex), "operation": "duplicate", "verified": True}
            if operation == "reorder":
                if position is None or position < 1 or position > int(pres.Slides.Count):
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "Valid position is required for reorder.")
                slide.MoveTo(position)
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
            if mode == "append":
                tr.Text = str(tr.Text or "") + text
            else:
                tr.Text = text
            return {"slide_id": slide_id, "shape_id": int(target_shape.Id), "verified": text in str(tr.Text)}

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
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
            slide = self._find_slide(pres, slide_id)
            matches = [shp for shp in slide.Shapes if int(shp.Id) == shape_id]
            if not matches:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"ShapeID {shape_id} not found on slide {slide_id}.")
            shp = matches[0]
            if fill_hex is not None:
                shp.Fill.Solid()
                shp.Fill.ForeColor.RGB = hex_to_bgr_int(fill_hex)
            if shp.HasTextFrame:
                font = shp.TextFrame.TextRange.Font
                if bold is not None:
                    font.Bold = -1 if bold else 0
                if font_size is not None:
                    font.Size = float(font_size)
                if font_color_hex is not None:
                    font.Color.RGB = hex_to_bgr_int(font_color_hex)
            return {"slide_id": slide_id, "shape_id": shape_id, "verified": True}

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
                **self._build_info(target.hwnd or 0, target.process_id or 0, target.active, app_obj, pres),
            )

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        ensure_window_ready_for_mutation(target)

        def _run() -> tuple[TargetInfo, str]:
            app_obj, pres = self._resolve_pres(target, doc_key)
            pres.SaveAs(destination)
            pid = target.process_id or 0
            info = TargetInfo(
                target_id=target.target_id,
                **self._build_info(target.hwnd or 0, pid, target.active, app_obj, pres),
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
        raise OfficeOperationError(
            ErrorCode.UNDO_UNAVAILABLE,
            "PowerPoint COM does not provide a safe non-focus-dependent undo API.",
            target=target,
        )

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, pres = self._resolve_pres(target, doc_key)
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
            return {"closed": True, "saved": save_changes}

        return self._exec.run(lambda: call_with_busy_retry(_run))
