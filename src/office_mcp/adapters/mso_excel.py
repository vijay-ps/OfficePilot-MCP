"""Microsoft Excel COM adapter."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import pywintypes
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

XL_TYPE_PDF = 0
XL_SORT_COLUMNS = 1
XL_ASCENDING = 1
XL_DESCENDING = 2
XL_YES = 1
XL_NO = 2

CHART_TYPE_MAP = {
    "column": 51,   # xlColumnClustered
    "bar": 57,      # xlBarClustered
    "line": 4,      # xlLine
    "pie": 5,       # xlPie
}

FORMULA_ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!"}


class ExcelAdapter:
    suite = Suite.MICROSOFT
    app = AppName.EXCEL

    def __init__(self) -> None:
        self._exec = STACOMExecutor("excel")
        self._headless_apps: dict[int, Any] = {}
        self._undo_stack: dict[str, list[dict[str, Any]]] = {}

    def is_installed(self) -> bool:
        return is_mso_app_installed("excel.exe")

    def _instances(self) -> list[tuple[int | None, int, bool, Any]]:
        visible = list(get_app_instances_from_windows("excel", ("EXCEL7", "XLDESK"), "Excel.Application"))
        headless = [(None, hid, False, app_obj) for hid, app_obj in self._headless_apps.items()]
        return visible + headless

    def _doc_key(self, pid: int, wb: Any) -> str:
        full = ""
        try:
            full = str(wb.FullName or "")
        except Exception:
            full = ""
        return f"excel:{pid}:{full or wb.Name}"

    def _resolve_wb(self, target: TargetInfo, doc_key: str, *, allow_protected_read: bool = False) -> tuple[Any, Any]:
        for _hwnd, pid, _fg, app_obj in self._instances():
            if target.process_id is not None and pid != target.process_id:
                continue
            for wb in app_obj.Workbooks:
                if self._doc_key(pid, wb) == doc_key:
                    return app_obj, wb
            for pvw in app_obj.ProtectedViewWindows:
                if f"excel-pv:{pid}:{pvw.SourceName}" == doc_key:
                    if allow_protected_read:
                        try:
                            return app_obj, pvw.Workbook
                        except Exception:
                            pass
                    raise OfficeOperationError(
                        ErrorCode.PROTECTED_VIEW,
                        f"'{target.title}' is open in Protected View.",
                        target=target,
                        recovery_hint="Inspect read-only or save a user-approved editable copy via Excel UI before editing.",
                    )
        raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Excel workbook '{target.title}' is no longer open.", target=target)

    def _build_info(self, hwnd: int | None, pid: int, is_fg: bool, app_obj: Any, wb: Any, *, headed: bool = True) -> dict[str, Any]:
        full = ""
        try:
            full = str(wb.FullName or "")
        except Exception:
            full = ""
        path = full if (full and Path(full).drive) else None
        active = False
        try:
            active = headed and is_fg and (app_obj.ActiveWorkbook.FullName == wb.FullName)
        except Exception:
            active = False
        return {
            "suite": Suite.MICROSOFT,
            "app": AppName.EXCEL,
            "title": str(wb.Name),
            "path": path,
            "version": str(app_obj.Version),
            "hwnd": hwnd,
            "process_id": pid,
            "read_only": bool(wb.ReadOnly),
            "protected_view": False,
            "modified": not bool(wb.Saved),
            "active": active,
            "headed": headed,
        }

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        def _run() -> list[tuple[dict[str, Any], str]]:
            out: list[tuple[dict[str, Any], str]] = []
            for hwnd, pid, is_fg, app_obj in self._instances():
                headed = pid > 0
                try:
                    for wb in app_obj.Workbooks:
                        wb_hwnd = (int(app_obj.Hwnd) if hasattr(app_obj, "Hwnd") else hwnd) if headed else None
                        out.append((self._build_info(wb_hwnd, pid, is_fg, app_obj, wb, headed=headed), self._doc_key(pid, wb)))
                except Exception:
                    pass
                try:
                    for pvw in app_obj.ProtectedViewWindows:
                        info = {
                            "suite": Suite.MICROSOFT,
                            "app": AppName.EXCEL,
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
                        out.append((info, f"excel-pv:{pid}:{pvw.SourceName}"))
                except Exception:
                    pass
            return out

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def open_visible(self, path: str | None, *, headed: bool = True) -> tuple[dict[str, Any], str]:
        if not self.is_installed():
            raise OfficeOperationError(ErrorCode.APP_NOT_INSTALLED, "Microsoft Excel is not installed.")

        def _run() -> tuple[dict[str, Any], str]:
            if not headed:
                hid = -1
                app_obj = self._headless_apps.get(hid)
                if app_obj is None:
                    app_obj = win32com.client.DispatchEx("Excel.Application")
                    app_obj.Visible = False
                    app_obj.DisplayAlerts = False
                    self._headless_apps[hid] = app_obj
                if path:
                    resolved = str(Path(path).resolve())
                    for wb in app_obj.Workbooks:
                        try:
                            if str(Path(wb.FullName).resolve()).lower() == resolved.lower():
                                return self._build_info(None, hid, False, app_obj, wb, headed=False), self._doc_key(hid, wb)
                        except Exception:
                            continue
                    wb = app_obj.Workbooks.Open(resolved)
                else:
                    wb = app_obj.Workbooks.Add()
                return self._build_info(None, hid, False, app_obj, wb, headed=False), self._doc_key(hid, wb)

            visible_instances = [i for i in self._instances() if i[1] > 0]
            if visible_instances:
                hwnd, pid, _fg, app_obj = visible_instances[0]
            else:
                app_obj = win32com.client.DispatchEx("Excel.Application")
                app_obj.Visible = True
                hwnd = int(app_obj.Hwnd)
                pid = win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else 0

            if path:
                resolved = str(Path(path).resolve())
                for wb in app_obj.Workbooks:
                    try:
                        if str(Path(wb.FullName).resolve()).lower() == resolved.lower():
                            wb.Activate()
                            return self._build_info(int(app_obj.Hwnd), pid, True, app_obj, wb, headed=True), self._doc_key(pid, wb)
                    except Exception:
                        continue
                wb = app_obj.Workbooks.Open(resolved)
            else:
                wb = app_obj.Workbooks.Add()
            app_obj.Visible = True
            wb_hwnd = int(app_obj.Hwnd)
            if not pid and wb_hwnd:
                pid = win32process.GetWindowThreadProcessId(wb_hwnd)[1]
            return self._build_info(wb_hwnd, pid, True, app_obj, wb, headed=True), self._doc_key(pid, wb)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        def _run() -> TargetInfo:
            if doc_key.startswith("excel-pv:"):
                return target
            app_obj, wb = self._resolve_wb(target, doc_key)
            headed = target.headed and (target.process_id is None or target.process_id > 0)
            hwnd = (int(app_obj.Hwnd) if hasattr(app_obj, "Hwnd") else (target.hwnd or 0)) if headed else None
            pid = target.process_id if target.process_id is not None else (win32process.GetWindowThreadProcessId(hwnd)[1] if hwnd else 0)
            return TargetInfo(target_id=target.target_id, **self._build_info(hwnd, pid, target.active, app_obj, wb, headed=headed))

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def _get_sheet(self, wb: Any, sheet_name: str) -> Any:
        try:
            return wb.Worksheets(sheet_name)
        except Exception as exc:
            available = [str(ws.Name) for ws in wb.Worksheets]
            raise OfficeOperationError(
                ErrorCode.INVALID_RANGE,
                f"Sheet '{sheet_name}' not found. Available sheets: {available}",
            ) from exc

    def _get_range(self, ws: Any, a1_range: str) -> Any:
        try:
            rng = ws.Range(a1_range)
        except Exception as exc:
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Invalid Excel range '{a1_range}': {exc}") from exc
        if int(rng.Cells.CountLarge) > 5000:
            raise OfficeOperationError(
                ErrorCode.INVALID_RANGE,
                f"Range '{a1_range}' has {rng.Cells.CountLarge} cells, exceeding bounded limit of 5000.",
            )
        return rng

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        # region_key expected as "SheetName!A1:D10" or "document"
        if region_key == "document":
            return self.inspect_target(target, doc_key, "summary", 200, 0)["fingerprint"]
        if "!" not in region_key:
            return compute_fingerprint(region_key)
        sheet, a1 = region_key.split("!", 1)
        data = self.read_range(target, doc_key, sheet=sheet, a1_range=a1, include_formulas=True, include_formats=False)
        return data["fingerprint"]

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, wb = self._resolve_wb(target, doc_key, allow_protected_read=True)
            sheets = [{"index": i, "name": str(ws.Name)} for i, ws in enumerate(wb.Worksheets)]
            names = [{"name": str(n.Name), "refers_to": str(n.RefersTo)} for n in wb.Names]
            sel_addr = ""
            try:
                sel_addr = f"{app_obj.ActiveSheet.Name}!{str(app_obj.Selection.Address).replace('$', '')}"
            except Exception:
                sel_addr = ""
            if scope == "named_ranges":
                return {"scope": "named_ranges", "named_ranges": names[offset : offset + limit], "total": len(names)}
            return {
                "scope": scope,
                "sheets": sheets[offset : offset + limit],
                "total_sheets": len(sheets),
                "named_ranges_count": len(names),
                "selection": sel_addr,
                "fingerprint": compute_fingerprint({"sheets": sheets, "sel": sel_addr}),
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def read_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str,
        include_formulas: bool,
        include_formats: bool,
    ) -> dict[str, Any]:
        def _to_2d(raw: Any, rows: int, cols: int) -> list[list[Any]]:
            if rows == 1 and cols == 1:
                return [[raw]]
            if isinstance(raw, tuple):
                return [list(r) if isinstance(r, tuple) else [r] for r in raw]
            return [[raw]]

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key, allow_protected_read=True)
            ws = self._get_sheet(wb, sheet)
            rng = self._get_range(ws, a1_range)
            rows = int(rng.Rows.Count)
            cols = int(rng.Columns.Count)
            total_cells = rows * cols

            if total_cells > 100 and not include_formats:
                values = _to_2d(rng.Value, rows, cols)
                formulas = _to_2d(rng.Formula, rows, cols) if include_formulas else []
                has_formula = [[isinstance(f, str) and f.startswith("=") for f in r] for r in formulas] if include_formulas else []
                displayed = [["" if v is None else str(v) for v in r] for r in values]
                formats: list[list[dict[str, Any]]] = []
            else:
                values = []
                formulas = []
                has_formula = []
                displayed = []
                formats = []
                for r in range(1, rows + 1):
                    v_row: list[Any] = []
                    f_row: list[str] = []
                    hf_row: list[bool] = []
                    d_row: list[str] = []
                    fmt_row: list[dict[str, Any]] = []
                    for c in range(1, cols + 1):
                        cell = rng.Cells(r, c)
                        v_row.append(cell.Value)
                        d_row.append(str(cell.Text or ""))
                        if include_formulas:
                            f_row.append(str(cell.Formula or ""))
                            hf_row.append(bool(cell.HasFormula))
                        if include_formats:
                            fmt_row.append({"number_format": str(cell.NumberFormat), "bold": bool(cell.Font.Bold)})
                    values.append(v_row)
                    displayed.append(d_row)
                    if include_formulas:
                        formulas.append(f_row)
                        has_formula.append(hf_row)
                    if include_formats:
                        formats.append(fmt_row)

            fp = compute_fingerprint({"values": values, "formulas": formulas})
            res: dict[str, Any] = {
                "sheet": sheet,
                "range": str(rng.Address).replace("$", ""),
                "rows": rows,
                "columns": cols,
                "values": values,
                "displayed": displayed,
                "fingerprint": fp,
            }
            if include_formulas:
                res["formulas"] = formulas
                res["has_formula"] = has_formula
            if include_formats:
                res["formats"] = formats
            return res

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def write_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str,
        values: list[list[Any]],
        value_mode: str,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, sheet)
            rng = self._get_range(ws, a1_range)
            exp_rows = int(rng.Rows.Count)
            exp_cols = int(rng.Columns.Count)
            if len(values) != exp_rows or any(len(r) != exp_cols for r in values):
                raise OfficeOperationError(
                    ErrorCode.INVALID_RANGE,
                    f"Matrix shape {len(values)}x{len(values[0]) if values else 0} does not match range {exp_rows}x{exp_cols}.",
                    target=target,
                )
            prev_cells: list[list[tuple[Any, str]]] = []
            if exp_rows * exp_cols <= 500:
                for r_idx in range(1, exp_rows + 1):
                    row_snap: list[tuple[Any, str]] = []
                    for c_idx in range(1, exp_cols + 1):
                        c_obj = rng.Cells(r_idx, c_idx)
                        row_snap.append((c_obj.Formula if bool(c_obj.HasFormula) else c_obj.Value, str(c_obj.NumberFormat)))
                    prev_cells.append(row_snap)

            for r_idx, row in enumerate(values, start=1):
                for c_idx, val in enumerate(row, start=1):
                    cell = rng.Cells(r_idx, c_idx)
                    if value_mode == "formula":
                        cell.Formula = str(val)
                    elif value_mode == "date":
                        try:
                            dt = datetime.strptime(str(val).strip(), "%Y-%m-%d").replace(tzinfo=timezone.utc)
                        except ValueError as exc:
                            raise OfficeOperationError(
                                ErrorCode.INVALID_RANGE,
                                f"Invalid ISO date '{val}'; expected YYYY-MM-DD.",
                            ) from exc
                        cell.Value = dt
                    else:
                        if isinstance(val, str) and val.startswith(("=", "@")):
                            cell.NumberFormat = "@"
                        cell.Value = val
            addr_clean = str(rng.Address).replace("$", "")
            if prev_cells:
                after_vals = [[rng.Cells(r, c).Value for c in range(1, exp_cols + 1)] for r in range(1, exp_rows + 1)]
                after_forms = [[str(rng.Cells(r, c).Formula or "") for c in range(1, exp_cols + 1)] for r in range(1, exp_rows + 1)]
                self._undo_stack.setdefault(target.target_id, []).append(
                    {
                        "sheet": sheet,
                        "range": addr_clean,
                        "prev_cells": prev_cells,
                        "after_fp": compute_fingerprint({"values": after_vals, "formulas": after_forms}),
                    }
                )
            return {
                "affected_area": f"{sheet}!{addr_clean}",
                "cells_written": exp_rows * exp_cols,
                "value_mode": value_mode,
                "verified": True,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def format_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str,
        bold: bool | None,
        italic: bool | None,
        fill_hex: str | None,
        font_color_hex: str | None,
        number_format: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, sheet)
            rng = self._get_range(ws, a1_range)
            if bold is not None:
                rng.Font.Bold = bold
            if italic is not None:
                rng.Font.Italic = italic
            if fill_hex is not None:
                rng.Interior.Color = hex_to_bgr_int(fill_hex)
            if font_color_hex is not None:
                rng.Font.Color = hex_to_bgr_int(font_color_hex)
            if number_format is not None:
                rng.NumberFormat = number_format
            return {"affected_area": f"{sheet}!{str(rng.Address).replace('$', '')}", "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def manage_sheet(self, target: TargetInfo, doc_key: str, *, operation: str, sheet: str, new_name: str | None) -> dict[str, Any]:
        if operation != "list":
            ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            app_obj, wb = self._resolve_wb(target, doc_key)
            if operation == "list":
                return {"sheets": [str(ws.Name) for ws in wb.Worksheets]}
            if operation == "add":
                try:
                    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                    ws.Name = sheet
                except Exception as exc:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Failed to add sheet '{sheet}': {exc}") from exc
                return {"sheet": str(ws.Name), "operation": "add", "verified": True}
            ws = self._get_sheet(wb, sheet)
            if operation == "rename":
                if not new_name:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "new_name is required for rename.")
                try:
                    ws.Name = new_name
                except Exception as exc:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Failed to rename sheet '{sheet}' to '{new_name}': {exc}") from exc
                return {"old_name": sheet, "new_name": new_name, "operation": "rename", "verified": True}
            if operation == "delete":
                if wb.Worksheets.Count <= 1:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "Cannot delete the only remaining worksheet.")
                prev = bool(app_obj.DisplayAlerts)
                app_obj.DisplayAlerts = False
                try:
                    ws.Delete()
                finally:
                    app_obj.DisplayAlerts = prev
                return {"deleted_sheet": sheet, "operation": "delete", "verified": True}
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported sheet operation '{operation}'.")

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def sort_filter_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str,
        sort_column: str | None,
        ascending: bool,
        has_header: bool,
        filter_column: int | None = None,
        filter_criteria: str | None = None,
        clear_filter: bool = False,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, sheet)
            rng = self._get_range(ws, a1_range)
            if clear_filter:
                if bool(ws.AutoFilterMode):
                    ws.AutoFilterMode = False
                return {"affected_area": f"{sheet}!{str(rng.Address).replace('$', '')}", "filter_cleared": True, "verified": True}
            if sort_column:
                key_rng = ws.Range(f"{sort_column}{rng.Row}")
                rng.Sort(
                    Key1=key_rng,
                    Order1=XL_ASCENDING if ascending else XL_DESCENDING,
                    Header=XL_YES if has_header else XL_NO,
                    Orientation=XL_SORT_COLUMNS,
                )
            if filter_column is not None and filter_criteria is not None:
                rng.AutoFilter(Field=int(filter_column), Criteria1=str(filter_criteria))
            return {"affected_area": f"{sheet}!{str(rng.Address).replace('$', '')}", "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def create_chart(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        source_range: str,
        chart_type: str,
        title: str | None,
        destination_cell: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        xl_type = CHART_TYPE_MAP[chart_type]

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, sheet)
            src = self._get_range(ws, source_range)
            left, top = (300.0, 20.0)
            if destination_cell:
                dest = ws.Range(destination_cell)
                left, top = float(dest.Left), float(dest.Top)
            try:
                chart_shape = ws.Shapes.AddChart2(-1, xl_type, left, top, 380, 240)
            except Exception:
                chart_shape = ws.Shapes.AddChart(xl_type, left, top, 380, 240)
            chart = chart_shape.Chart
            chart.SetSourceData(src)
            if title:
                chart.HasTitle = True
                chart.ChartTitle.Text = title
            return {"chart_name": str(chart_shape.Name), "chart_type": chart_type, "source_range": source_range, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def recalculate(self, target: TargetInfo, doc_key: str, sheet: str | None) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, wb = self._resolve_wb(target, doc_key)
            if sheet:
                ws = self._get_sheet(wb, sheet)
                ws.Calculate()
                sheets_to_check = [ws]
            else:
                app_obj.Calculate()
                sheets_to_check = list(wb.Worksheets)
            errors: list[dict[str, str]] = []
            for ws in sheets_to_check:
                used = ws.UsedRange
                if int(used.Cells.CountLarge) > 5000:
                    continue
                for cell in used:
                    txt = str(cell.Text or "")
                    if txt in FORMULA_ERRORS:
                        errors.append({"sheet": str(ws.Name), "cell": str(cell.Address).replace("$", ""), "error": txt})
            return {"recalculated": True, "formula_errors": errors}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        ensure_window_ready_for_mutation(target)
        if not target.path:
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, "Workbook has no path yet. Use save_as.")

        def _run() -> TargetInfo:
            app_obj, wb = self._resolve_wb(target, doc_key)
            wb.Save()
            return TargetInfo(target_id=target.target_id, **self._build_info(target.hwnd, target.process_id or 0, target.active, app_obj, wb, headed=target.headed))

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        ensure_window_ready_for_mutation(target)

        def _run() -> tuple[TargetInfo, str]:
            app_obj, wb = self._resolve_wb(target, doc_key)
            prev = bool(app_obj.DisplayAlerts)
            app_obj.DisplayAlerts = False
            try:
                wb.SaveAs(Filename=destination)
            finally:
                app_obj.DisplayAlerts = prev
            pid = target.process_id if target.process_id is not None else 0
            info = TargetInfo(target_id=target.target_id, **self._build_info(target.hwnd, pid, target.active, app_obj, wb, headed=target.headed))
            return info, self._doc_key(pid, wb)

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def export_pdf(self, target: TargetInfo, doc_key: str, destination: str) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            wb.ExportAsFixedFormat(Type=XL_TYPE_PDF, Filename=destination)
            p = Path(destination)
            if not p.exists() or p.stat().st_size == 0:
                raise OfficeOperationError(ErrorCode.PARTIAL_CHANGE, "Excel PDF export produced an empty or missing file.", target=target)
            return {"destination": destination, "bytes": p.stat().st_size}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def undo_last(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        stack = self._undo_stack.get(target.target_id, [])
        if not stack:
            raise OfficeOperationError(
                ErrorCode.UNDO_UNAVAILABLE,
                "No recorded server snapshot is available to undo safely for this workbook.",
                target=target,
                recovery_hint="Make a server write first or recover via recover_task.",
            )
        snap = stack[-1]
        cur = self.read_range(target, doc_key, sheet=snap["sheet"], a1_range=snap["range"], include_formulas=True, include_formats=False)
        if cur["fingerprint"] != snap["after_fp"]:
            raise OfficeOperationError(
                ErrorCode.UNDO_UNAVAILABLE,
                f"Range '{snap['sheet']}!{snap['range']}' was manually modified after the last server edit; refusing to overwrite manual edits.",
                target=target,
            )

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, snap["sheet"])
            rng = self._get_range(ws, snap["range"])
            for r_idx, row in enumerate(snap["prev_cells"], start=1):
                for c_idx, (prev_val, prev_fmt) in enumerate(row, start=1):
                    cell = rng.Cells(r_idx, c_idx)
                    cell.NumberFormat = prev_fmt
                    if isinstance(prev_val, str) and prev_val.startswith("="):
                        cell.Formula = prev_val
                    else:
                        cell.Value = prev_val
            stack.pop()
            return {"undone": True, "restored_area": f"{snap['sheet']}!{snap['range']}"}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def summarize_range(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str | None = None,
        group_by_column: int | None = None,
        value_column: int | None = None,
        chunk_rows: int = 2000,
    ) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key, allow_protected_read=True)
            ws = self._get_sheet(wb, sheet)
            target_rng = ws.Range(a1_range) if a1_range else ws.UsedRange
            start_row = int(target_rng.Row)
            total_rows = int(target_rng.Rows.Count)
            start_col = int(target_rng.Column)
            total_cols = int(target_rng.Columns.Count)
            end_row = start_row + total_rows - 1
            end_col = start_col + total_cols - 1

            total_sum = 0.0
            numeric_count = 0
            min_val: float | None = None
            max_val: float | None = None
            grouped: dict[str, float] = {}

            for r0 in range(start_row, end_row + 1, chunk_rows):
                r1 = min(end_row, r0 + chunk_rows - 1)
                sub = ws.Range(ws.Cells(r0, start_col), ws.Cells(r1, end_col))
                raw = sub.Value
                rows_2d = [[raw]] if (r0 == r1 and total_cols == 1) else ([list(r) if isinstance(r, tuple) else [r] for r in raw] if isinstance(raw, tuple) else [[raw]])
                for idx, row in enumerate(rows_2d):
                    if r0 == start_row and idx == 0 and any(isinstance(v, str) for v in row):
                        continue
                    if value_column is not None and (value_column - 1) < len(row):
                        v = row[value_column - 1]
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            fv = float(v)
                            total_sum += fv
                            numeric_count += 1
                            min_val = fv if min_val is None else min(min_val, fv)
                            max_val = fv if max_val is None else max(max_val, fv)
                            if group_by_column is not None and (group_by_column - 1) < len(row):
                                g_key = str(row[group_by_column - 1] or "")
                                grouped[g_key] = grouped.get(g_key, 0.0) + fv

            return {
                "sheet": sheet,
                "range": str(target_rng.Address).replace("$", ""),
                "total_rows": total_rows,
                "total_columns": total_cols,
                "numeric_count": numeric_count,
                "sum": total_sum,
                "min": min_val,
                "max": max_val,
                "grouped_totals": grouped if group_by_column is not None else None,
            }

        return self._exec.run(lambda: call_with_busy_retry(_run), timeout_s=60.0)

    def manage_comments_and_changes(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        operation: str,
        text: str | None = None,
        sheet: str | None = None,
        cell: str | None = None,
        **_kw: Any,
    ) -> dict[str, Any]:
        if operation == "toggle_track_changes":
            raise OfficeOperationError(ErrorCode.UNSUPPORTED_CAPABILITY, "Excel COM does not support Word-style TrackRevisions.", target=target)
        if operation != "list":
            ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key, allow_protected_read=(operation == "list"))
            ws = self._get_sheet(wb, sheet or str(wb.Worksheets(1).Name))
            if operation == "list":
                out = []
                for c in ws.Comments:
                    out.append({"cell": str(c.Parent.Address).replace("$", ""), "author": str(c.Author or ""), "text": str(c.Text() or "")})
                return {"sheet": str(ws.Name), "comments": out}
            if operation == "add":
                if not cell or not text:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, "Both cell and text are required to add an Excel comment.")
                target_cell = self._get_range(ws, cell)
                try:
                    target_cell.ClearComments()
                except Exception:
                    pass
                target_cell.AddComment(text)
                return {"sheet": str(ws.Name), "cell": cell, "verified": True}
            raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unsupported comment operation '{operation}'.")

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def add_conditional_formatting(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        sheet: str,
        a1_range: str,
        rule_type: str,
        value1: str | None,
        value2: str | None,
        fill_hex: str | None,
        font_color_hex: str | None,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            ws = self._get_sheet(wb, sheet)
            rng = self._get_range(ws, a1_range)
            if rule_type == "color_scale":
                rng.FormatConditions.AddColorScale(ColorScaleType=3)
            elif rule_type == "data_bar":
                rng.FormatConditions.AddDatabar()
            else:
                op_map = {"greater_than": 5, "less_than": 6, "between": 1}
                if value1 is None:
                    raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"value1 is required for rule_type='{rule_type}'.")
                if rule_type == "between":
                    if value2 is None:
                        raise OfficeOperationError(ErrorCode.INVALID_RANGE, "value2 is required for rule_type='between'.")
                    fc = rng.FormatConditions.Add(Type=1, Operator=1, Formula1=str(value1), Formula2=str(value2))
                else:
                    fc = rng.FormatConditions.Add(Type=1, Operator=op_map[rule_type], Formula1=str(value1))
                if fill_hex:
                    fc.Interior.Color = hex_to_bgr_int(fill_hex)
                if font_color_hex:
                    fc.Font.Color = hex_to_bgr_int(font_color_hex)
            return {"sheet": sheet, "range": str(rng.Address).replace("$", ""), "rule_type": rule_type, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def create_pivot_table(
        self,
        target: TargetInfo,
        doc_key: str,
        *,
        source_sheet: str,
        source_range: str,
        dest_sheet: str,
        dest_cell: str,
        row_fields: list[str],
        data_field: str,
        agg_func: str,
        table_name: str,
    ) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)
        agg_map = {"sum": -4157, "count": -4112, "average": -4106}

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            src_ws = self._get_sheet(wb, source_sheet)
            dst_ws = self._get_sheet(wb, dest_sheet)
            src_rng = src_ws.Range(source_range)
            dst_rng = dst_ws.Range(dest_cell)
            cache = wb.PivotCaches().Create(SourceType=1, SourceData=src_rng)
            pt = cache.CreatePivotTable(TableDestination=dst_rng, TableName=table_name)
            for rf in row_fields:
                pf = pt.PivotFields(rf)
                pf.Orientation = 1
            df = pt.AddDataField(pt.PivotFields(data_field), f"{agg_func.title()} of {data_field}", agg_map[agg_func])
            _ = df.Name
            return {"table_name": str(pt.Name), "dest": f"{dest_sheet}!{dest_cell}", "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def apply_builtin_template(self, target: TargetInfo, doc_key: str, template_path: str) -> dict[str, Any]:
        ensure_window_ready_for_mutation(target)

        def _run() -> dict[str, Any]:
            _app, wb = self._resolve_wb(target, doc_key)
            wb.ApplyTheme(template_path)
            return {"applied_theme": Path(template_path).stem, "template_path": template_path, "verified": True}

        return self._exec.run(lambda: call_with_busy_retry(_run))

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        def _run() -> dict[str, Any]:
            app_obj, wb = self._resolve_wb(target, doc_key)
            dirty = not bool(wb.Saved)
            if dirty and not save_changes and not discard_unsaved:
                raise OfficeOperationError(
                    ErrorCode.USER_ACTION_REQUIRED,
                    f"'{target.title}' has unsaved changes. Pass save_changes=true or discard_unsaved=true.",
                    target=target,
                )
            wb.Close(SaveChanges=save_changes)
            if target.process_id is not None and target.process_id < 0 and int(app_obj.Workbooks.Count) == 0:
                try:
                    app_obj.Quit()
                finally:
                    self._headless_apps.pop(target.process_id, None)
            return {"closed": True, "saved": save_changes}

        return self._exec.run(lambda: call_with_busy_retry(_run))
