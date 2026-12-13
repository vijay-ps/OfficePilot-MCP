"""Unit tests for TargetRegistry, PreviewManager, WorkflowEngine, TaskHistory, and Fidelity."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from office_mcp.contracts import (
    AppName,
    ErrorCode,
    OfficeOperationError,
    PreparedOpSpec,
    Suite,
    TargetInfo,
    WorkflowStepSpec,
    err_response,
    ok_response,
)
from office_mcp.fidelity import evaluate_compatibility
from office_mcp.preview_manager import PreviewManager
from office_mcp.target_registry import TargetRegistry
from office_mcp.task_history import OperationRecord, TaskHistoryStore
from office_mcp.workflow_engine import WorkflowEngine


class _DummyAdapter:
    def __init__(self) -> None:
        self.fp = "fp_initial"

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        return target

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        return self.fp


def test_registry_and_preview_conflict_detection() -> None:
    reg = TargetRegistry()
    info = reg.register_or_update(
        {
            "suite": Suite.MICROSOFT,
            "app": AppName.WORD,
            "title": "demo.docx",
            "path": "C:/Users/User/Documents/demo.docx",
            "version": "16.0",
            "hwnd": 101,
            "process_id": 202,
            "read_only": False,
            "protected_view": False,
            "modified": False,
            "active": True,
        },
        doc_key="word:202:demo.docx",
    )
    pm = PreviewManager(reg)
    adapter = _DummyAdapter()

    cs = pm.prepare(
        target=info,
        doc_key="word:202:demo.docx",
        adapter=adapter,
        operations=[PreparedOpSpec(tool="replace_text", args={"find": "old", "replacement": "new"})],
        include_visual_preview=True,
    )
    assert cs.preview_kind == "semantic"
    assert cs.visual_preview_note is not None

    # Simulate manual edit changing fingerprint before apply_changes
    adapter.fp = "fp_manual_edit"
    with pytest.raises(OfficeOperationError) as exc:
        pm.apply(cs.change_set_id, adapter=adapter, executor=lambda t, a: ok_response())
    assert exc.value.code == ErrorCode.TARGET_CHANGED

    # Discard cleans up
    assert pm.discard(cs.change_set_id)["discarded"] is True

    # update_bound keeps doc_key synchronized (regression test for save_as)
    updated_info = info.model_copy(update={"title": "renamed.docx", "path": "C:/Users/User/Documents/renamed.docx"})
    reg.update_bound(info.target_id, updated_info, "word:202:renamed.docx")
    assert reg.get(info.target_id).doc_key == "word:202:renamed.docx"

    # Step 0 failure preserves underlying error code instead of PARTIAL_CHANGE
    cs2 = pm.prepare(
        target=updated_info,
        doc_key="word:202:renamed.docx",
        adapter=adapter,
        operations=[PreparedOpSpec(tool="replace_text", args={"find": "missing", "replacement": "x"})],
        include_visual_preview=False,
    )
    with pytest.raises(OfficeOperationError) as exc2:
        pm.apply(cs2.change_set_id, adapter=adapter, executor=lambda t, a: err_response(ErrorCode.INVALID_RANGE, "not found"))
    assert exc2.value.code == ErrorCode.INVALID_RANGE


def test_workflow_history_and_safe_recovery(tmp_path: Path) -> None:
    reg = TargetRegistry()
    history = TaskHistoryStore(persist_path=tmp_path / "history.jsonl")
    wf = WorkflowEngine(reg, history)

    # Cycle detection
    with pytest.raises(OfficeOperationError) as exc:
        wf.run(
            name="cycle",
            steps=[
                WorkflowStepSpec(step_id="a", depends_on=["b"], tool="inspect_target", args={}),
                WorkflowStepSpec(step_id="b", depends_on=["a"], tool="inspect_target", args={}),
            ],
            confirm_lossy_conversions=False,
            executor=lambda t, a: ok_response(),
            fingerprint_fn=lambda tid, reg: "fp1",
        )
    assert exc.value.code == ErrorCode.INVALID_RANGE

    # Lossy rendered_image requires confirmation
    with pytest.raises(OfficeOperationError) as exc2:
        wf.run(
            name="lossy",
            steps=[
                WorkflowStepSpec(step_id="s1", tool="insert_slide_image", args={}, transfer_mode="rendered_image"),
            ],
            confirm_lossy_conversions=False,
            executor=lambda t, a: ok_response(),
            fingerprint_fn=lambda tid, reg: "fp1",
        )
    assert exc2.value.code == ErrorCode.USER_ACTION_REQUIRED

    # Partial failure records history & recovers safely without overwriting manual edits
    task = history.start_task("partial-test")
    history.add_operation(
        task.task_id,
        OperationRecord(
            operation_id="op1",
            tool="write_range",
            target_id="excel_1",
            app="excel",
            target_title="book.xlsx",
            affected_area="Sheet1!A1",
            before_state=[[10]],
            after_state=[[99]],
            after_fingerprint="fp_after_99",
            outcome="completed",
            verification_status="verified",
            recovery_method="inverse_operation",
            inverse_tool="write_range",
            inverse_args={"target_id": "excel_1", "sheet": "Sheet1", "range": "A1", "values": [[10]], "value_mode": "literal"},
        ),
    )
    history.finish_task(task.task_id, "partial_failure")

    # If user manually edited cell (fingerprint changed), recovery skips to preserve manual edit!
    res_skip = history.recover(
        task.task_id,
        operation_ids=None,
        fingerprint_fn=lambda tid, area: "fp_user_edited",
        executor=lambda t, a: ok_response(),
    )
    assert len(res_skip["recovered"]) == 0
    assert len(res_skip["skipped_or_manual"]) == 1

    # If fingerprint still matches server's after_state, inverse operation runs!
    res_ok = history.recover(
        task.task_id,
        operation_ids=None,
        fingerprint_fn=lambda tid, area: "fp_after_99",
        executor=lambda t, a: ok_response(),
    )
    assert len(res_ok["recovered"]) == 1


def test_fidelity_check_flags_xlookup_and_chart_lossiness() -> None:
    excel = TargetInfo(target_id="x1", suite=Suite.MICROSOFT, app=AppName.EXCEL, title="sales.xlsx")
    calc = TargetInfo(target_id="c1", suite=Suite.LIBREOFFICE, app=AppName.CALC, title="sales.ods")
    ppt = TargetInfo(target_id="p1", suite=Suite.MICROSOFT, app=AppName.POWERPOINT, title="deck.pptx")

    rep1 = evaluate_compatibility(
        source=excel,
        destination=calc,
        payload_type="formula",
        payload_metadata={"formulas": ["=XLOOKUP(A1,B:B,C:C)"]},
    )
    assert rep1["overall_status"] == "unsupported"
    assert rep1["requires_explicit_confirmation"] is True

    rep2 = evaluate_compatibility(
        source=excel,
        destination=ppt,
        payload_type="chart",
        payload_metadata={},
    )
    assert rep2["overall_status"] == "transformed"
    assert rep2["requires_explicit_confirmation"] is True
