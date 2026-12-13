"""Unit tests for contracts, path allowlist, mutation queue, and MCP tool registration."""

from __future__ import annotations

from pathlib import Path
import threading
import time

import pytest
from pydantic import ValidationError

from office_mcp.capabilities import get_app_capabilities
from office_mcp.contracts import (
    AppName,
    ErrorCode,
    OfficeOperationError,
    OpenDocumentInput,
    OpenVisibleInput,
    ReplaceTextInput,
    Suite,
    SummarizeRangeInput,
    err_response,
    ok_response,
)
from office_mcp.safety import MutationQueueManager, PathPolicy
from office_mcp.server import mcp


def test_path_policy_allows_and_blocks(tmp_path: Path) -> None:
    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = tmp_path / "outside"
    outside.mkdir()
    existing = allowed / "existing.docx"
    existing.write_bytes(b"test")

    policy = PathPolicy([allowed])
    assert policy.validate_local_path(str(allowed / "new.docx")) == (allowed / "new.docx").resolve()

    with pytest.raises(OfficeOperationError) as exc:
        policy.validate_local_path(str(outside / "evil.docx"))
    assert exc.value.code == ErrorCode.PATH_NOT_ALLOWED

    for bad in (
        "https://example.com/a.docx",
        r"\\server\share\a.docx",
        str(allowed / ".." / "outside" / "a.docx"),
        str(allowed / "a.docx:ads_stream"),
        str(allowed / "CON.docx"),
        str(allowed),
    ):
        with pytest.raises(OfficeOperationError) as exc2:
            policy.validate_local_path(bad)
        assert exc2.value.code == ErrorCode.PATH_NOT_ALLOWED

    with pytest.raises(OfficeOperationError) as exc3:
        policy.validate_local_path(str(existing), check_overwrite=True, overwrite=False)
    assert exc3.value.code == ErrorCode.FILE_EXISTS

    assert policy.validate_local_path(str(existing), check_overwrite=True, overwrite=True) == existing.resolve()


def test_strict_input_forbids_extra_fields() -> None:
    with pytest.raises(ValidationError):
        ReplaceTextInput(target_id="w_1", find="a", replacement="b", unexpected="nope")


def test_response_envelopes() -> None:
    ok = ok_response(data={"x": 1})
    assert ok["ok"] is True
    assert ok["data"] == {"x": 1}

    err = err_response(ErrorCode.AMBIGUOUS_TARGET, "two docs")
    assert err["ok"] is False
    assert err["error"]["code"] == "AMBIGUOUS_TARGET"


def test_mutation_queue_serializes_and_times_out() -> None:
    qm = MutationQueueManager(default_timeout_s=0.15)
    entered = threading.Event()
    release = threading.Event()

    def holder() -> None:
        with qm.serialize("microsoft:word"):
            entered.set()
            release.wait(timeout=1.0)

    t = threading.Thread(target=holder)
    t.start()
    entered.wait(timeout=1.0)
    try:
        with pytest.raises(OfficeOperationError) as exc:
            with qm.serialize("microsoft:word", timeout_s=0.1):
                pass
        assert exc.value.code == ErrorCode.TIMEOUT
    finally:
        release.set()
        t.join(timeout=1.0)


def test_fastmcp_registers_all_tools() -> None:
    tools = mcp._tool_manager.list_tools()
    names = {t.name for t in tools}
    for required in (
        "list_targets",
        "list_builtin_templates",
        "apply_builtin_template",
        "get_capabilities",
        "attach_target",
        "open_document",
        "open_visible",
        "inspect_dialog",
        "inspect_target",
        "save_target",
        "save_as",
        "export_pdf",
        "undo_last",
        "close_target",
        "replace_text",
        "edit_table",
        "read_range",
        "summarize_range",
        "write_range",
        "manage_comments_and_changes",
        "add_conditional_formatting",
        "create_pivot_table",
        "list_slides",
        "manage_slide",
        "insert_slide_chart",
        "set_slide_effects",
        "audit_slide_visuals",
        "inspect_template_slots",
        "fill_template",
        "audit_workbook",
        "audit_page_layout",
        "prepare_changes",
        "inspect_changes",
        "apply_changes",
        "discard_changes",
        "check_compatibility",
        "run_workflow_plan",
        "list_task_history",
        "recover_task",
    ):
        assert required in names
    assert len(names) == 53
    assert len(mcp._prompt_manager.list_prompts()) == 5
    assert len(mcp._resource_manager.list_resources()) == 2


def test_v2_headless_defaults_and_capabilities() -> None:
    doc_default = OpenDocumentInput(suite=Suite.MICROSOFT, app=AppName.EXCEL)
    assert doc_default.headed is False
    assert doc_default.builtin_template is None
    vis_default = OpenVisibleInput(suite=Suite.MICROSOFT, app=AppName.EXCEL, builtin_template="Ion Boardroom")
    assert vis_default.headed is True
    assert vis_default.builtin_template == "Ion Boardroom"
    assert "inbuilt" in (mcp.instructions or "").lower()
    sr = SummarizeRangeInput(target_id="x1", sheet="Sheet1")
    assert sr.chunk_rows == 2000

    for suite in (Suite.MICROSOFT, Suite.LIBREOFFICE):
        for app in (
            (AppName.WORD, AppName.EXCEL, AppName.POWERPOINT)
            if suite == Suite.MICROSOFT
            else (AppName.WRITER, AppName.CALC, AppName.IMPRESS)
        ):
            cap = get_app_capabilities(suite, app)
            assert cap["supports_headless"] is True
            assert "undo_last" in cap["supported_operations"]


def test_builtin_templates_discovery_and_resolution(monkeypatch: pytest.MonkeyPatch) -> None:
    from office_mcp import builtin_assets

    tpls = builtin_assets.discover_builtin_templates()
    assert isinstance(tpls, list)
    monkeypatch.setattr(
        builtin_assets,
        "discover_builtin_templates",
        lambda suite=None, app=None: [
            {"name": "Ion Boardroom", "suite": "microsoft", "kind": "theme", "extension": ".thmx", "path": "C:/Program Files/Microsoft Office/root/Document Themes 16/Ion Boardroom.thmx"}
        ],
    )
    resolved = builtin_assets.resolve_builtin_template("ion boardroom")
    assert resolved["name"] == "Ion Boardroom"
    with pytest.raises(OfficeOperationError) as exc:
        builtin_assets.resolve_builtin_template("nonexistent_ai_theme")
    assert exc.value.code == ErrorCode.INVALID_RANGE


def test_server_imports_and_introspects_without_win32() -> None:
    import json
    import subprocess
    import sys

    probe = (
        "import json, sys; "
        "import mcp.server.mcpserver; "
        "sys.platform = 'linux'; "
        "sys.modules.update({m: None for m in ("
        "    'winreg', 'pythoncom', 'pywintypes', 'win32com', 'win32com.client', "
        "    'win32gui', 'win32process', 'win32api', 'pywinauto'"
        ")}); "
        "from office_mcp.contracts import ListBuiltinTemplatesInput, ListTargetsInput, OpenDocumentInput, AppName, Suite; "
        "from office_mcp.server import OfficeMCPService, mcp; "
        "svc = OfficeMCPService(); "
        "targets = svc.list_targets(ListTargetsInput()); "
        "templates = svc.list_builtin_templates(ListBuiltinTemplatesInput()); "
        "open_err = svc.open_document(OpenDocumentInput(suite=Suite.MICROSOFT, app=AppName.WORD)); "
        "print(json.dumps({"
        "    'tools': len(mcp._tool_manager.list_tools()), "
        "    'targets_ok': targets['ok'], "
        "    'templates_ok': templates['ok'], "
        "    'open_err': open_err['error']['code'], "
        "}))"
    )
    res = subprocess.run([sys.executable, "-c", probe], capture_output=True, text=True, check=True)
    payload = json.loads(res.stdout.strip())
    assert payload == {
        "tools": 53,
        "targets_ok": True,
        "templates_ok": True,
        "open_err": "APP_NOT_INSTALLED",
    }
