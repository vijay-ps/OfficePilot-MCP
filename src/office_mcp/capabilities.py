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
                "supported_operations": [
                    "inspect_target",
                    "replace_text",
                    "insert_text",
                    "format_text",
                    "insert_table",
                    "edit_table",
                    "insert_image",
                    "set_page_layout",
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
                    "undo_last uses Word Application.UndoRecord and is blocked if user edited manually afterward.",
                    "ProtectedViewWindows are detected and rejected with PROTECTED_VIEW.",
                ],
            }
        if app == AppName.EXCEL:
            return {
                "suite": suite.value,
                "app": app.value,
                "version": version,
                "supported_operations": [
                    "inspect_target",
                    "read_range",
                    "write_range",
                    "format_range",
                    "manage_sheet",
                    "sort_filter_range",
                    "create_chart",
                    "recalculate",
                    "save_target",
                    "save_as",
                    "export_pdf",
                    "close_target",
                    "prepare_changes",
                    "inspect_changes",
                    "apply_changes",
                    "discard_changes",
                ],
                "unsupported_operations": ["undo_last"],
                "notes": [
                    "Excel COM range writes clear the native Excel undo stack; undo_last returns UNDO_UNAVAILABLE.",
                    "Cell Edit Mode or open modal dialogs return DOCUMENT_BUSY or USER_ACTION_REQUIRED.",
                ],
            }
        if app == AppName.POWERPOINT:
            return {
                "suite": suite.value,
                "app": app.value,
                "version": version,
                "supported_operations": [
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
                    "close_target",
                    "prepare_changes",
                    "inspect_changes",
                    "apply_changes",
                    "discard_changes",
                ],
                "unsupported_operations": ["undo_last"],
                "notes": [
                    "Slides are addressed by stable SlideID rather than volatile SlideIndex.",
                    "PDF export uses SaveAs(..., ppSaveAsPDF=32) to avoid pywin32 ExportAsFixedFormat PyOleEmpty issues.",
                ],
            }

    # LibreOffice
    base_lo = {
        "suite": suite.value,
        "app": app.value,
        "version": version or "detected",
        "requires_uno_bridge": True,
        "notes": [
            "Requires LibreOffice running with a local loopback UNO acceptor (127.0.0.1:2002).",
        ],
    }
    if app == AppName.WRITER:
        base_lo["supported_operations"] = [
            "inspect_target",
            "replace_text",
            "insert_text",
            "format_text",
            "insert_table",
            "insert_image",
            "set_page_layout",
            "save_target",
            "save_as",
            "export_pdf",
            "undo_last",
            "close_target",
        ]
        base_lo["unsupported_operations"] = []
    elif app == AppName.CALC:
        base_lo["supported_operations"] = [
            "inspect_target",
            "read_range",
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
        ]
        base_lo["unsupported_operations"] = []
    elif app == AppName.IMPRESS:
        base_lo["supported_operations"] = [
            "inspect_target",
            "list_slides",
            "manage_slide",
            "edit_slide_text",
            "format_shape",
            "insert_slide_image",
            "insert_slide_shape",
            "save_target",
            "save_as",
            "export_pdf",
            "undo_last",
            "close_target",
        ]
        base_lo["unsupported_operations"] = []
    return base_lo
