"""Unit tests for contracts, path allowlist, mutation queue, and MCP tool registration."""

from __future__ import annotations

from pathlib import Path
import threading
import time

import pytest
from pydantic import ValidationError

from office_mcp.contracts import ErrorCode, OfficeOperationError, ReplaceTextInput, err_response, ok_response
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
        "get_capabilities",
        "attach_target",
        "open_visible",
        "inspect_target",
        "save_target",
        "save_as",
        "export_pdf",
        "undo_last",
        "close_target",
        "replace_text",
        "read_range",
        "write_range",
        "list_slides",
        "manage_slide",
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
