"""Unit tests for v0.7 features: template slots, slide geometry auto-fix hints, workbook audit, PDF rendering, and CLI tools."""

from __future__ import annotations

from pathlib import Path

from office_mcp.audit_helpers import (
    analyze_slide_geometry,
    analyze_workbook_rows,
    extract_slots_from_text,
    render_pdf_pages_and_stats,
    replace_slots_in_text,
)
from office_mcp.cli_tools import build_client_config, collect_doctor_report


def test_template_slot_extraction_and_replacement() -> None:
    text = "Prepared for {{client_name}} on {{ report_date }} by {{owner_name}} ({{client_name}})."
    slots = extract_slots_from_text(text)
    assert slots == ["client_name", "report_date", "owner_name"]

    updated, matched, remaining = replace_slots_in_text(text, {"client_name": "Acme Corp", "report_date": "2026-12-13"})
    assert updated == "Prepared for Acme Corp on 2026-12-13 by {{owner_name}} (Acme Corp)."
    assert matched == ["client_name", "report_date"]
    assert remaining == ["owner_name"]


def test_slide_geometry_suggests_actionable_fixes() -> None:
    shapes = [
        {"shape_id": 1, "name": "Title", "left_pt": 36.0, "top_pt": 24.0, "width_pt": 640.0, "height_pt": 60.0},
        {"shape_id": 2, "name": "Body", "left_pt": 36.0, "top_pt": 60.0, "width_pt": 640.0, "height_pt": 140.0},
        {"shape_id": 3, "name": "WideBox", "left_pt": 600.0, "top_pt": 420.0, "width_pt": 200.0, "height_pt": 80.0},
        {"shape_id": 4, "name": "TooWide", "left_pt": 10.0, "top_pt": 300.0, "width_pt": 800.0, "height_pt": 40.0},
    ]
    res = analyze_slide_geometry(shapes, slide_w=720.0, slide_h=540.0)
    assert res["out_of_bounds_shapes"] == [3, 4]
    assert res["overlapping_shapes"] == [(1, 2)]
    oob_fixes = {f["shape_id"]: f for f in res["suggested_fixes"] if f["issue"] == "out_of_bounds"}
    assert oob_fixes[3]["suggested_args"]["left_pt"] + oob_fixes[3]["suggested_args"]["width_pt"] <= 720.0 - 18.0 + 0.1
    assert oob_fixes[4]["suggested_args"]["width_pt"] <= 720.0 - 36.0 + 0.1
    overlap_fix = next(f for f in res["suggested_fixes"] if f["issue"] == "overlap")
    assert overlap_fix["suggested_args"]["shape_id"] == 2
    assert overlap_fix["suggested_args"]["top_pt"] == 96.0


def test_workbook_audit_detects_errors_clipping_headers_and_hardcodes() -> None:
    values = [
        ["Region", "Q1", "", "Growth"],
        ["North", 100, 50, "=B2*1.1"],
        ["South", 200, "###", 220],  # C3 ### clipping, D3 hardcoded inside formula column!
        ["West", "#REF!", 30, "=B4*1.1"],
    ]
    formulas = [
        ["Region", "Q1", "", "Growth"],
        ["North", 100, 50, "=B2*1.1"],
        ["South", 200, "###", 220],
        ["West", "#REF!", 30, "=B4*1.1"],
    ]
    is_formula = [
        [False, False, False, False],
        [False, False, False, True],
        [False, False, False, False],
        [False, False, False, True],
    ]
    issues = analyze_workbook_rows("Summary", values, formulas, is_formula, display_texts=values)
    cats = {(i["cell"], i["category"]) for i in issues}
    assert ("B4", "formula_error") in cats
    assert ("C3", "narrow_column_clipping") in cats
    assert ("C1", "missing_header") in cats
    assert ("D3", "hardcoded_in_formula_column") in cats

    # Formula error returning None value (as LibreOffice Calc returns for #DIV/0!) still counts as formula row
    lo_vals = [["Col", "Calc"], ["A", "=B2"], ["B", 99], ["C", None]]
    lo_forms = [["Col", "Calc"], ["A", "=1+1"], ["B", 99], ["C", "=1/0"]]
    lo_isf = [[False, False], [False, True], [False, False], [False, True]]
    lo_disp = [["Col", "Calc"], ["A", "2"], ["B", "99"], ["C", "#DIV/0!"]]
    lo_issues = analyze_workbook_rows("Sheet1", lo_vals, lo_forms, lo_isf, display_texts=lo_disp)
    assert any(i["cell"] == "B3" and i["category"] == "hardcoded_in_formula_column" for i in lo_issues)


def test_render_pdf_pages_and_stats(tmp_path: Path) -> None:
    import pypdfium2 as pdfium

    pdf_doc = pdfium.PdfDocument.new()
    pdf_doc.new_page(595, 842)
    pdf_path = tmp_path / "sample.pdf"
    pdf_doc.save(str(pdf_path))
    pdf_doc.close()

    res = render_pdf_pages_and_stats(pdf_path, tmp_path / "pages", max_pages=3)
    assert res["total_pages"] == 1
    assert res["rendered_count"] == 1
    assert Path(res["pages"][0]["rendered_png"]).exists()
    assert res["pages"][0]["low_contrast_or_blank_warning"] is True


def test_doctor_and_init_cli_helpers() -> None:
    report = collect_doctor_report()
    assert report["package"] == "officepilot-mcp"
    assert "microsoft_office" in report
    assert "libreoffice" in report
    assert isinstance(report["allowed_dirs"], list)

    for client in ("antigravity", "claude-desktop", "claude-code", "cursor", "vscode", "codex"):
        cfg = build_client_config(client, allowed_dirs=r"C:\Work")
        assert cfg["client"] == client
        if client == "claude-code":
            assert "officepilot-mcp" in cfg["command"]
        else:
            assert "officepilot-mcp" in cfg["snippet"]


def test_headless_deck_defaults_to_builtin_template_and_rejects_ai_images(tmp_path: Path, monkeypatch) -> None:
    import pytest
    from office_mcp import builtin_assets
    from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, OpenDocumentInput, Suite
    from office_mcp.safety import PathPolicy
    from office_mcp.server import OfficeMCPService

    fake_thmx = tmp_path / "Ion Boardroom.thmx"
    fake_thmx.write_bytes(b"theme")
    monkeypatch.setattr(
        builtin_assets,
        "discover_builtin_templates",
        lambda suite=None, app=None: [
            {"name": "Office Theme", "suite": "microsoft", "kind": "theme", "extension": ".thmx", "path": str(tmp_path / "Office.thmx")},
            {"name": "Ion Boardroom", "suite": "microsoft", "kind": "theme", "extension": ".thmx", "path": str(fake_thmx)},
        ]
        if suite in (None, Suite.MICROSOFT)
        else [],
    )
    picked = builtin_assets.select_default_builtin_template(Suite.MICROSOFT, AppName.POWERPOINT)
    assert picked is not None and picked["name"] == "Ion Boardroom"
    assert builtin_assets.select_default_builtin_template(Suite.MICROSOFT, AppName.WORD) is None

    svc = OfficeMCPService(PathPolicy([tmp_path]))
    ai_img = tmp_path / "ai_generated_slide_bg.png"
    ai_img.write_bytes(b"png")
    with pytest.raises(OfficeOperationError) as exc:
        svc._validate_user_image_path(str(ai_img))
    assert exc.value.code == ErrorCode.UNSUPPORTED_CAPABILITY

    real_logo = tmp_path / "company_logo.png"
    real_logo.write_bytes(b"png")
    assert svc._validate_user_image_path(str(real_logo)) == str(real_logo.resolve())

    # Stub PowerPoint adapter to verify headless open_document applies default built-in template and returns layouts
    calls: list[tuple[str, Any]] = []

    class _FakePpt:
        suite = Suite.MICROSOFT
        app = AppName.POWERPOINT

        def open_visible(self, path, headed=True):
            calls.append(("open_visible", headed))
            return (
                {"suite": Suite.MICROSOFT, "app": AppName.POWERPOINT, "title": "Pres1", "version": "16.0", "headed": headed},
                "powerpoint:-1:Pres1",
            )

        def apply_builtin_template(self, target, doc_key, template_path):
            calls.append(("apply_builtin_template", Path(template_path).name))
            return {"applied_theme": "Ion Boardroom", "template_path": template_path, "verified": True}

        def get_builtin_layout_info(self, target, doc_key):
            return {"active_theme": "Ion Boardroom", "slide_layouts": [{"index": 1, "name": "Title Slide", "slug": "title_slide"}]}

    svc.adapters[AppName.POWERPOINT] = _FakePpt()
    res = svc.open_document(OpenDocumentInput(suite=Suite.MICROSOFT, app=AppName.POWERPOINT))
    assert res["ok"] is True
    assert res["data"]["headed"] is False
    assert res["data"]["builtin_template"] == "Ion Boardroom"
    assert res["data"]["target_layouts_and_theme"]["slide_layouts"][0]["slug"] == "title_slide"
    assert ("apply_builtin_template", "Ion Boardroom.thmx") in calls

    res_blank = svc.open_document(OpenDocumentInput(suite=Suite.MICROSOFT, app=AppName.POWERPOINT, builtin_template="none"))
    assert res_blank["data"]["builtin_template"] is None
