"""Shared helpers for template slot extraction, slide layout auto-fix hints, workbook audits, and PDF page rendering."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

SLOT_RE = re.compile(r"\{\{\s*([a-zA-Z0-9_.\-]+)\s*\}\}")
WORKBOOK_ERROR_TOKENS = {
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#SPILL!",
}


def extract_slots_from_text(text: str) -> list[str]:
    """Return unique {{slot_name}} identifiers in first-seen order."""
    seen: set[str] = set()
    ordered: list[str] = []
    for match in SLOT_RE.finditer(text or ""):
        name = match.group(1)
        if name not in seen:
            seen.add(name)
            ordered.append(name)
    return ordered


def replace_slots_in_text(text: str, values: dict[str, Any]) -> tuple[str, list[str], list[str]]:
    """Replace {{slot}} tokens matching keys in values; return (new_text, matched, remaining)."""
    if not text:
        return text, [], []
    matched: list[str] = []
    remaining: list[str] = []

    def _sub(match: re.Match[str]) -> str:
        key = match.group(1)
        if key in values:
            if key not in matched:
                matched.append(key)
            val = values[key]
            return "" if val is None else str(val)
        if key not in remaining:
            remaining.append(key)
        return match.group(0)

    updated = SLOT_RE.sub(_sub, text)
    return updated, matched, remaining


def analyze_slide_geometry(
    shapes: list[dict[str, Any]],
    slide_w: float,
    slide_h: float,
    *,
    margin_pt: float = 18.0,
) -> dict[str, Any]:
    """Inspect slide shape bounding boxes and compute actionable format_shape fix deltas."""
    boxes: list[tuple[int, str, float, float, float, float]] = []
    oob: list[int] = []
    overlaps: list[tuple[int, int]] = []
    suggested_fixes: list[dict[str, Any]] = []
    safe_w = max(72.0, slide_w - 2.0 * margin_pt)
    safe_h = max(72.0, slide_h - 2.0 * margin_pt)

    for shp in shapes:
        sh_id = int(shp["shape_id"])
        name = str(shp.get("name", f"Shape {sh_id}"))
        l = float(shp["left_pt"])
        t = float(shp["top_pt"])
        w = float(shp["width_pt"])
        h = float(shp["height_pt"])

        is_oob = l < 0 or t < 0 or (l + w) > slide_w + 1.0 or (t + h) > slide_h + 1.0
        if is_oob:
            oob.append(sh_id)
            new_l = round(max(margin_pt, min(l, slide_w - margin_pt - min(w, safe_w))), 1)
            new_t = round(max(margin_pt, min(t, slide_h - margin_pt - min(h, safe_h))), 1)
            new_w = round(min(w, max(36.0, slide_w - new_l - margin_pt)), 1)
            new_h = round(min(h, max(24.0, slide_h - new_t - margin_pt)), 1)
            suggested_fixes.append(
                {
                    "issue": "out_of_bounds",
                    "shape_id": sh_id,
                    "shape_name": name,
                    "tool": "format_shape",
                    "suggested_args": {
                        "shape_id": sh_id,
                        "left_pt": new_l,
                        "top_pt": new_t,
                        "width_pt": new_w,
                        "height_pt": new_h,
                    },
                    "reason": "Clamped shape inside slide margins.",
                }
            )

        for prev_id, prev_name, pl, pt, pr, pb in boxes:
            ix0, iy0 = max(l, pl), max(t, pt)
            ix1, iy1 = min(l + w, pr), min(t + h, pb)
            if ix1 > ix0 and iy1 > iy0:
                overlaps.append((prev_id, sh_id))
                shift_down = round((pb - t) + 12.0, 1)
                candidate_top = round(t + shift_down, 1)
                if candidate_top + h <= slide_h - margin_pt:
                    fix_args: dict[str, Any] = {"shape_id": sh_id, "top_pt": candidate_top}
                    reason = f"Shift shape {sh_id} below shape {prev_id} ({prev_name}) with 12pt gap."
                else:
                    reduced_h = round(max(24.0, pb - pt - 8.0), 1)
                    fix_args = {"shape_id": prev_id, "height_pt": reduced_h}
                    reason = f"Shrink shape {prev_id} ({prev_name}) height above shape {sh_id}."
                suggested_fixes.append(
                    {
                        "issue": "overlap",
                        "shape_ids": [prev_id, sh_id],
                        "tool": "format_shape",
                        "suggested_args": fix_args,
                        "reason": reason,
                    }
                )
        boxes.append((sh_id, name, l, t, l + w, t + h))

    return {
        "out_of_bounds_shapes": oob,
        "overlapping_shapes": overlaps,
        "suggested_fixes": suggested_fixes,
    }


def _col_letter(col_1based: int) -> str:
    n = col_1based
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars)) or "A"


def analyze_workbook_rows(
    sheet_name: str,
    values: list[list[Any]],
    formulas: list[list[Any]],
    is_formula: list[list[bool]],
    *,
    display_texts: list[list[str]] | None = None,
    start_row: int = 1,
    start_col: int = 1,
) -> list[dict[str, Any]]:
    """Detect formula errors, ### truncation, hardcoded formula-column overrides, and missing headers."""
    issues: list[dict[str, Any]] = []
    if not values:
        return issues

    num_rows = len(values)
    num_cols = max((len(r) for r in values), default=0)

    col_formula_rows: dict[int, list[int]] = {c: [] for c in range(num_cols)}
    col_numeric_literals: dict[int, list[int]] = {c: [] for c in range(num_cols)}
    col_nonempty_data: dict[int, bool] = {c: False for c in range(num_cols)}

    for r_i in range(num_rows):
        row_vals = values[r_i] if r_i < len(values) else []
        row_forms = formulas[r_i] if r_i < len(formulas) else []
        row_isf = is_formula[r_i] if r_i < len(is_formula) else []
        row_disp = display_texts[r_i] if (display_texts and r_i < len(display_texts)) else []

        for c_i in range(num_cols):
            val = row_vals[c_i] if c_i < len(row_vals) else None
            disp = row_disp[c_i] if c_i < len(row_disp) else ("" if val is None else str(val))
            has_f = bool(row_isf[c_i]) if c_i < len(row_isf) else (isinstance(row_forms[c_i], str) and row_forms[c_i].startswith("=") if c_i < len(row_forms) else False)
            cell_ref = f"{_col_letter(start_col + c_i)}{start_row + r_i}"

            disp_s = str(disp or "").strip()
            if disp_s in WORKBOOK_ERROR_TOKENS or disp_s.startswith("Err:"):
                issues.append(
                    {
                        "sheet": sheet_name,
                        "cell": cell_ref,
                        "category": "formula_error",
                        "detail": f"Cell evaluates to error '{disp_s}'.",
                    }
                )
            elif len(disp_s) >= 3 and set(disp_s) == {"#"}:
                issues.append(
                    {
                        "sheet": sheet_name,
                        "cell": cell_ref,
                        "category": "narrow_column_clipping",
                        "detail": "Column is too narrow ('###'); run format_range(..., autofit=True).",
                    }
                )

            if r_i >= 1 and (has_f or (val is not None and val != "")):
                col_nonempty_data[c_i] = True
                if has_f:
                    col_formula_rows[c_i].append(r_i)
                elif isinstance(val, (int, float)) and not isinstance(val, bool):
                    col_numeric_literals[c_i].append(r_i)

    for c_i in range(num_cols):
        top_val = values[0][c_i] if c_i < len(values[0]) else None
        if col_nonempty_data[c_i] and (top_val is None or str(top_val).strip() == ""):
            issues.append(
                {
                    "sheet": sheet_name,
                    "cell": f"{_col_letter(start_col + c_i)}{start_row}",
                    "category": "missing_header",
                    "detail": "Populated data column has an empty header cell in the top row.",
                }
            )
        if len(col_formula_rows[c_i]) >= 2 and col_numeric_literals[c_i]:
            min_f, max_f = min(col_formula_rows[c_i]), max(col_formula_rows[c_i])
            for lit_r in col_numeric_literals[c_i]:
                if min_f <= lit_r <= max_f:
                    issues.append(
                        {
                            "sheet": sheet_name,
                            "cell": f"{_col_letter(start_col + c_i)}{start_row + lit_r}",
                            "category": "hardcoded_in_formula_column",
                            "detail": "Hardcoded numeric literal inside a column driven by formulas.",
                        }
                    )

    return issues


def render_pdf_pages_and_stats(pdf_path: Path, output_dir: Path, max_pages: int = 5) -> dict[str, Any]:
    """Render up to max_pages of a PDF to PNG files and compute visual contrast statistics."""
    import pypdfium2 as pdfium
    from PIL import ImageStat

    output_dir.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(pdf_path))
    try:
        total_pages = len(doc)
        rendered: list[dict[str, Any]] = []
        for idx in range(min(total_pages, max_pages)):
            page = doc.get_page(idx)
            try:
                bitmap = page.render(scale=1.5)
                img = bitmap.to_pil()
            finally:
                page.close()
            png_path = output_dir / f"page_{idx + 1}.png"
            img.save(str(png_path))
            stat = ImageStat.Stat(img.convert("RGB"))
            avg_stddev = round(sum(stat.stddev) / 3.0, 2)
            mean_luma = round(sum(stat.mean) / 3.0, 2)
            rendered.append(
                {
                    "page_number": idx + 1,
                    "rendered_png": str(png_path),
                    "pixel_size": [img.width, img.height],
                    "mean_luminance": mean_luma,
                    "contrast_stddev": avg_stddev,
                    "low_contrast_or_blank_warning": avg_stddev < 5.0,
                }
            )
        return {
            "total_pages": total_pages,
            "rendered_count": len(rendered),
            "pages": rendered,
        }
    finally:
        doc.close()
