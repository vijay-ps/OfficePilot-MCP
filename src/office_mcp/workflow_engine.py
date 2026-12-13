"""Multi-app / cross-suite workflow execution engine."""

from __future__ import annotations

from typing import Any, Callable

from office_mcp.contracts import ErrorCode, OfficeOperationError, WorkflowStepSpec
from office_mcp.target_registry import TargetRegistry
from office_mcp.task_history import OperationRecord, TaskHistoryStore


class WorkflowEngine:
    """Executes ordered multi-document workflows with provenance and freshness checks."""

    def __init__(self, registry: TargetRegistry, history: TaskHistoryStore) -> None:
        self.registry = registry
        self.history = history

    def _topological_order(self, steps: list[WorkflowStepSpec]) -> list[WorkflowStepSpec]:
        by_id = {s.step_id: s for s in steps}
        visited: dict[str, int] = {}
        ordered: list[WorkflowStepSpec] = []

        def dfs(sid: str) -> None:
            state = visited.get(sid, 0)
            if state == 1:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Workflow dependency cycle at step '{sid}'.")
            if state == 2:
                return
            if sid not in by_id:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"Unknown dependency step_id '{sid}'.")
            visited[sid] = 1
            for dep in by_id[sid].depends_on:
                dfs(dep)
            visited[sid] = 2
            ordered.append(by_id[sid])

        for s in steps:
            dfs(s.step_id)
        return ordered

    def run(
        self,
        *,
        name: str,
        steps: list[WorkflowStepSpec],
        confirm_lossy_conversions: bool,
        executor: Callable[[str, dict[str, Any]], dict[str, Any]],
        fingerprint_fn: Callable[[str, str], str | None],
    ) -> dict[str, Any]:
        ordered = self._topological_order(steps)

        # Check explicit lossy confirmation upfront
        for step in ordered:
            if step.transfer_mode == "rendered_image" and not confirm_lossy_conversions:
                raise OfficeOperationError(
                    ErrorCode.USER_ACTION_REQUIRED,
                    f"Step '{step.step_id}' transfers content as a rendered_image (loss of editability). Pass confirm_lossy_conversions=true to proceed.",
                )

        task = self.history.start_task(name)
        step_results: dict[str, dict[str, Any]] = {}
        source_fingerprints: dict[tuple[str, str], str] = {}

        for step in ordered:
            # Verify source freshness if step depends on a previously read source region
            if step.source_target_id and step.source_region:
                key = (step.source_target_id, step.source_region)
                current_src_fp = fingerprint_fn(step.source_target_id, step.source_region)
                prev_src_fp = source_fingerprints.get(key)
                if prev_src_fp and current_src_fp and current_src_fp != prev_src_fp:
                    self.history.finish_task(task.task_id, "partial_failure")
                    raise OfficeOperationError(
                        ErrorCode.TARGET_CHANGED,
                        f"Source '{step.source_region}' on '{step.source_target_id}' changed before dependent step '{step.step_id}'.",
                        partial_changes=[{"step_id": k, "result": v} for k, v in step_results.items()],
                    )

            # Capture safe before_state and inverse metadata for mutating steps
            before_state: Any = None
            inverse_tool: str | None = None
            inverse_args: dict[str, Any] | None = None
            target_id = str(step.args.get("target_id", ""))
            affected_key = step.source_region or step.tool

            if step.tool == "write_range" and target_id:
                sheet = step.args.get("sheet", "")
                a1 = step.args.get("range", "")
                affected_key = f"{sheet}!{a1}"
                pre = executor("read_range", {"target_id": target_id, "sheet": sheet, "range": a1, "include_formulas": True})
                if pre.get("ok"):
                    pre_data = pre.get("data", {})
                    before_vals = pre_data.get("formulas") or pre_data.get("values")
                    before_state = before_vals
                    if before_vals is not None:
                        inverse_tool = "write_range"
                        inverse_args = {
                            "target_id": target_id,
                            "sheet": sheet,
                            "range": a1,
                            "values": before_vals,
                            "value_mode": "formula" if any(str(c).startswith("=") for row in before_vals for c in row) else "literal",
                        }
            elif step.tool == "replace_text" and target_id:
                inverse_tool = "replace_text"
                inverse_args = {
                    "target_id": target_id,
                    "find": step.args.get("replacement", ""),
                    "replacement": step.args.get("find", ""),
                    "scope": step.args.get("scope", "document"),
                    "paragraph_index": step.args.get("paragraph_index"),
                    "replace_all": step.args.get("replace_all", False),
                }

            res = executor(step.tool, dict(step.args))
            target_info = res.get("target") or {}
            data = res.get("data") or {}

            if not res.get("ok"):
                err = res.get("error") or {}
                self.history.add_operation(
                    task.task_id,
                    OperationRecord(
                        operation_id=step.step_id,
                        tool=step.tool,
                        target_id=target_id,
                        app=str(target_info.get("app", "unknown")),
                        target_title=str(target_info.get("title", "")),
                        affected_area=str(data.get("affected_area", affected_key)),
                        before_state=before_state,
                        after_state=None,
                        after_fingerprint=None,
                        outcome="timeout_ambiguous" if err.get("code") == "TIMEOUT" else "failed",
                        verification_status="failed",
                        recovery_method="none",
                    ),
                )
                self.history.finish_task(task.task_id, "partial_failure")
                return {
                    "ok": False,
                    "data": {"task_id": task.task_id, "completed_steps": step_results, "failed_step": step.step_id},
                    "error": err,
                }

            # Capture source fingerprint on read steps
            if step.tool in ("read_range", "inspect_target", "list_slides") and "fingerprint" in data:
                region = step.source_region or (
                    f"{step.args.get('sheet')}!{step.args.get('range')}" if step.tool == "read_range" else "document"
                )
                source_fingerprints[(target_id, region)] = data["fingerprint"]

            after_fp = data.get("fingerprint")
            if after_fp is None and target_id and step.tool in ("write_range", "replace_text"):
                try:
                    after_fp = fingerprint_fn(target_id, affected_key)
                except Exception:
                    after_fp = None

            rec_method = (
                "inverse_operation"
                if inverse_tool
                else (
                    "undo_record"
                    if target_info.get("app") == "word"
                    or (
                        target_info.get("app") in ("excel", "powerpoint", "writer", "calc", "impress")
                        and step.tool in ("insert_text", "replace_text", "write_range", "edit_slide_text")
                    )
                    else "user_action_required"
                )
            )

            step_results[step.step_id] = data
            self.history.add_operation(
                task.task_id,
                OperationRecord(
                    operation_id=step.step_id,
                    tool=step.tool,
                    target_id=target_id,
                    app=str(target_info.get("app", "unknown")),
                    target_title=str(target_info.get("title", "")),
                    affected_area=str(data.get("affected_area", affected_key)),
                    before_state=before_state,
                    after_state=data,
                    after_fingerprint=after_fp,
                    outcome="completed",
                    verification_status="verified" if data.get("verified", True) else "unverified",
                    recovery_method=rec_method,
                    inverse_tool=inverse_tool,
                    inverse_args=inverse_args,
                ),
            )

        self.history.finish_task(task.task_id, "completed")
        return {
            "ok": True,
            "data": {
                "task_id": task.task_id,
                "name": name,
                "steps_completed": len(step_results),
                "results": step_results,
            },
        }
