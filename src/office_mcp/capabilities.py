"""Per-suite, per-app, and per-version capability declarations."""

from __future__ import annotations

from typing import Any

from office_mcp.contracts import AppName, Suite


def get_app_capabilities(suite: Suite, app: AppName, version: str = "") -> dict[str, Any]:
    if suite == Suite.MICROSOFT:
        if app == AppName.WORD:
            return {
                "suite": suite.value,
                "app": app.value,
                "version": version,
                "supports_headless": True,
                "supported_operations": [
                    "inspect_target",
                    "inspect_dialog",
                    "replace_text",
                    "insert_text",
                    "format_text",
                    "insert_table",
                    "edit_table",
                    "insert_image",
                    "set_page_layout",
                    "manage_comments_and_changes",
                    "apply_builtin_template",
                    "inspect_template_slots",
                    "fill_template",
                    "audit_page_layout",
                    "save_target",
                    "save_as",
                    "export_pdf",
                    "undo_last",
                    "close_target",
                    "prepare_changes",
                    "inspect_changes",
                    "apply_changes",
                    "discard_changes",
                ],
                "unsupported_operations": [],
                "notes": [
                    "Supports both headless background sessions and live visible windows.",
                    "undo_last uses Word Application.UndoRecord and blocks if user edited manually afterward.",
                ],
            }
        if app == AppName.EXCEL:
            return {
                "suite": suite.value,
                "app": app.value,
                "version": version,
                "supports_headless": True,
                "supported_operations": [
                    "inspect_target",
                    "inspect_dialog",
                    "read_range",
                    "summarize_range",
                    "write_range",
                    "format_range",
                    "manage_sheet",
                    "sort_filter_range",
                    "create_chart",
                    "recalculate",
                    "manage_comments_and_changes",
                    "add_conditional_formatting",
                    "create_pivot_table",
                    "apply_builtin_template",
                    "inspect_template_slots",
                    "fill_template",
                    "audit_workbook",
                    "audit_page_layout",
                    "save_target",
                    "save_as",
                    "export_pdf",
                    "undo_last",
                    "close_target",
                    "prepare_changes",
                    "inspect_changes",
                    "apply_changes",
                    "discard_changes",
                ],
                "unsupported_operations": [],
                "notes": [
                    "undo_last uses server-side pre-mutation cell snapshots and blocks if manual edits occurred.",
                    "summarize_range processes >5,000-cell sheets via bounded chunks.",
                ],
            }
        if app == AppName.POWERPOINT:
            return {
                "suite": suite.value,
                "app": app.value,
                "version": version,
                "supports_headless": True,
                "supported_operations": [
                    "inspect_target",
                    "inspect_dialog",
                    "list_slides",
                    "manage_slide",
                    "edit_slide_text",
                    "format_shape",
                    "insert_slide_image",
                    "insert_slide_shape",
                    "insert_slide_chart",
                    "set_slide_effects",
                    "audit_slide_visuals",
                    "apply_builtin_template",
                    "inspect_template_slots",
                    "fill_template",
                    "save_target",
                    "save_as",
                    "export_pdf",
                    "undo_last",
                    "close_target",
                    "prepare_changes",
                    "inspect_changes",
                    "apply_changes",
                    "discard_changes",
                ],
                "unsupported_operations": [],
                "notes": [
                    "Slides are addressed by stable SlideID rather than volatile SlideIndex.",
                    "audit_slide_visuals exports rendered slide PNGs and measures real contrast and shape overlap.",
                ],
            }

    # LibreOffice
    base_lo = {
        "suite": suite.value,
        "app": app.value,
        "version": version or "detected",
        "supports_headless": True,
        "requires_uno_bridge": True,
        "notes": [
            "Requires LibreOffice running with a local loopback UNO acceptor (127.0.0.1:2002 headed, 2003 headless).",
        ],
    }
    if app == AppName.WRITER:
        base_lo["supported_operations"] = [
            "inspect_target",
            "replace_text",
            "insert_text",
            "format_text",
            "insert_table",
            "edit_table",
            "insert_image",
            "set_page_layout",
            "manage_comments_and_changes",
            "inspect_template_slots",
            "fill_template",
            "audit_page_layout",
            "save_target",
            "save_as",
            "export_pdf",
            "undo_last",
            "close_target",
            "prepare_changes",
            "inspect_changes",
            "apply_changes",
            "discard_changes",
        ]
        base_lo["unsupported_operations"] = ["inspect_dialog"]
    elif app == AppName.CALC:
        base_lo["supported_operations"] = [
            "inspect_target",
            "read_range",
            "summarize_range",
            "write_range",
            "format_range",
            "manage_sheet",
            "sort_filter_range",
            "create_chart",
            "recalculate",
            "save_target",
            "save_as",
            "export_pdf",
            "undo_last",
            "close_target",
            "prepare_changes",
            "inspect_changes",
            "apply_changes",
            "discard_changes",
        ]
        base_lo["supported_operations"] += [
            "manage_comments_and_changes",
            "create_pivot_table",
            "add_conditional_formatting",
            "inspect_template_slots",
            "fill_template",
            "audit_workbook",
            "audit_page_layout",
        ]
        base_lo["unsupported_operations"] = ["inspect_dialog"]
        base_lo["notes"].append("Calc supports list/add comments, toggle_track_changes, conditional formatting, and DataPilot pivots (when Change Recording is off); undo_last uses guarded XUndoManager contexts when undoable.")
    elif app == AppName.IMPRESS:
        base_lo["supported_operations"] = [
            "inspect_target",
            "list_slides",
            "manage_slide",
            "edit_slide_text",
            "format_shape",
            "insert_slide_image",
            "insert_slide_shape",
            "insert_slide_chart",
            "save_target",
            "save_as",
            "export_pdf",
            "undo_last",
            "close_target",
            "prepare_changes",
            "inspect_changes",
            "apply_changes",
            "discard_changes",
        ]
        base_lo["supported_operations"] += [
            "set_slide_effects",
            "audit_slide_visuals",
            "inspect_template_slots",
            "fill_template",
        ]
        base_lo["unsupported_operations"] = ["inspect_dialog"]
        base_lo["notes"].append("Impress slide and shape IDs stay stable within the active UNO worker session; set_slide_effects refuses undo_last when native undo is unavailable.")
    return base_lo
