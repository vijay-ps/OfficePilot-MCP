"""Cross-suite compatibility and fidelity checking engine."""

from __future__ import annotations

from typing import Any

from office_mcp.contracts import AppName, Suite, TargetInfo

EXCEL_MODERN_ONLY_FUNCS = {"XLOOKUP", "XMATCH", "FILTER", "UNIQUE", "SORTBY", "SEQUENCE", "LAMBDA", "LET"}
CALC_ONLY_FUNCS = {"REGEX", "STYLE", "CURRENT", "FORMULA"}


def evaluate_compatibility(
    *,
    source: TargetInfo,
    destination: TargetInfo,
    payload_type: str,
    payload_metadata: dict[str, Any],
) -> dict[str, Any]:
    """Classify transfer fidelity across Microsoft Office and LibreOffice."""
    cross_suite = source.suite != destination.suite
    findings: list[dict[str, str]] = []
    requires_confirmation = False

    if payload_type == "formula":
        formulas: list[str] = [str(f).upper() for f in payload_metadata.get("formulas", [])]
        unsupported_found: list[str] = []
        for f in formulas:
            if destination.suite == Suite.LIBREOFFICE:
                for fn in EXCEL_MODERN_ONLY_FUNCS:
                    if fn + "(" in f:
                        unsupported_found.append(fn)
            elif destination.suite == Suite.MICROSOFT:
                for fn in CALC_ONLY_FUNCS:
                    if fn + "(" in f:
                        unsupported_found.append(fn)
        if unsupported_found:
            findings.append(
                {
                    "aspect": "formulas",
                    "status": "unsupported",
                    "detail": f"Functions {sorted(set(unsupported_found))} may not evaluate identically in {destination.app.value}; transfer as literal values or rewrite.",
                }
            )
            requires_confirmation = True
        else:
            findings.append({"aspect": "formulas", "status": "supported", "detail": "Standard formulas supported."})

    elif payload_type == "chart":
        if destination.app in (AppName.POWERPOINT, AppName.IMPRESS) or cross_suite:
            findings.append(
                {
                    "aspect": "chart_transfer",
                    "status": "transformed",
                    "detail": "Transferring a live spreadsheet chart across apps/suites as a rendered PNG loses chart editability.",
                }
            )
            requires_confirmation = True
        else:
            findings.append({"aspect": "chart_transfer", "status": "supported", "detail": "Native chart object supported."})

    elif payload_type == "table":
        has_merged = bool(payload_metadata.get("has_merged_cells", False))
        if has_merged and cross_suite:
            findings.append(
                {
                    "aspect": "merged_cells",
                    "status": "transformed",
                    "detail": "Merged cell borders/shading may normalize when moving between Office and LibreOffice.",
                }
            )
        else:
            findings.append({"aspect": "table", "status": "supported", "detail": "Tabular values and structure supported."})

    elif payload_type == "text":
        font = payload_metadata.get("font_name")
        if font and cross_suite:
            findings.append(
                {
                    "aspect": "font_fidelity",
                    "status": "unknown",
                    "detail": f"Font '{font}' availability depends on local OS fonts; fallback metrics may differ slightly.",
                }
            )
        else:
            findings.append({"aspect": "text_styles", "status": "supported", "detail": "Text and basic paragraph formatting supported."})

    elif payload_type == "slide":
        has_animations = bool(payload_metadata.get("has_animations", False))
        if has_animations and cross_suite:
            findings.append(
                {
                    "aspect": "slide_effects",
                    "status": "unsupported",
                    "detail": "Suite-specific slide animations/SmartArt do not transfer 1:1 between PowerPoint and Impress.",
                }
            )
            requires_confirmation = True
        else:
            findings.append({"aspect": "slide_layout", "status": "supported", "detail": "Slide text, shapes, and images supported."})

    else:
        findings.append({"aspect": payload_type, "status": "supported", "detail": "Local image placement supported."})

    statuses = {f["status"] for f in findings}
    overall = (
        "unsupported"
        if "unsupported" in statuses
        else ("transformed" if "transformed" in statuses else ("unknown" if "unknown" in statuses else "supported"))
    )
    return {
        "source": {"app": source.app.value, "suite": source.suite.value, "title": source.title},
        "destination": {"app": destination.app.value, "suite": destination.suite.value, "title": destination.title},
        "payload_type": payload_type,
        "overall_status": overall,
        "requires_explicit_confirmation": requires_confirmation,
        "findings": findings,
    }
