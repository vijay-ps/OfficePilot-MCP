"""Logical task history and safe per-operation recovery."""

from __future__ import annotations

import json
import threading
import uuid
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable

from office_mcp.contracts import ErrorCode, OfficeOperationError


@dataclass
class OperationRecord:
    operation_id: str
    tool: str
    target_id: str
    app: str
    target_title: str
    affected_area: str
    before_state: Any
    after_state: Any
    after_fingerprint: str | None
    outcome: str  # completed | failed | timeout_ambiguous | recovered
    verification_status: str  # verified | partially_verified | failed | unverified
    recovery_method: str  # inverse_operation | undo_record | user_action_required | none
    inverse_tool: str | None = None
    inverse_args: dict[str, Any] | None = None


@dataclass
class TaskRecord:
    task_id: str
    name: str
    created_at: str
    status: str  # running | completed | partial_failure | recovered
    operations: list[OperationRecord] = field(default_factory=list)


class TaskHistoryStore:
    """Maintains logical multi-app tasks and executes safe, non-destructive recovery."""

    def __init__(self, persist_path: Path | None = None) -> None:
        self._lock = threading.Lock()
        self._tasks: dict[str, TaskRecord] = {}
        self.persist_path = persist_path or (Path.cwd() / "logs" / "task_history.jsonl")

    def start_task(self, name: str) -> TaskRecord:
        task = TaskRecord(
            task_id=f"task_{uuid.uuid4().hex[:8]}",
            name=name,
            created_at=datetime.now(timezone.utc).isoformat(),
            status="running",
        )
        with self._lock:
            self._tasks[task.task_id] = task
        return task

    def add_operation(self, task_id: str, op: OperationRecord) -> None:
        with self._lock:
            self._tasks[task_id].operations.append(op)

    def finish_task(self, task_id: str, status: str) -> TaskRecord:
        with self._lock:
            task = self._tasks[task_id]
            task.status = status
            self.persist_path.parent.mkdir(parents=True, exist_ok=True)
            with self.persist_path.open("a", encoding="utf-8") as fh:
                fh.write(json.dumps(asdict(task), ensure_ascii=False, default=str) + "\n")
            return task

    def list_tasks(self, task_id: str | None = None, limit: int = 20) -> list[dict[str, Any]]:
        with self._lock:
            if task_id:
                if task_id not in self._tasks:
                    raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Task '{task_id}' not found.")
                return [asdict(self._tasks[task_id])]
            items = list(self._tasks.values())[-limit:]
            return [asdict(t) for t in reversed(items)]

    def recover(
        self,
        task_id: str,
        *,
        operation_ids: list[str] | None,
        fingerprint_fn: Callable[[str, str], str | None],
        executor: Callable[[str, dict[str, Any]], dict[str, Any]],
    ) -> dict[str, Any]:
        with self._lock:
            if task_id not in self._tasks:
                raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Task '{task_id}' not found.")
            task = self._tasks[task_id]
            ops = list(reversed(task.operations))

        if operation_ids is not None:
            wanted = set(operation_ids)
            ops = [o for o in ops if o.operation_id in wanted]

        recovered: list[dict[str, Any]] = []
        skipped: list[dict[str, Any]] = []

        for op in ops:
            if op.outcome != "completed":
                skipped.append({"operation_id": op.operation_id, "reason": f"Outcome was '{op.outcome}', nothing to revert."})
                continue

            if op.recovery_method == "inverse_operation" and op.inverse_tool and op.inverse_args:
                if op.after_fingerprint:
                    cur_fp = fingerprint_fn(op.target_id, op.affected_area)
                    if cur_fp is not None and cur_fp != op.after_fingerprint:
                        skipped.append(
                            {
                                "operation_id": op.operation_id,
                                "reason": "Region was manually modified after this operation; skipping to preserve manual edits.",
                            }
                        )
                        continue
                res = executor(op.inverse_tool, op.inverse_args)
                if res.get("ok"):
                    op.outcome = "recovered"
                    recovered.append({"operation_id": op.operation_id, "method": "inverse_operation", "target": op.target_title})
                else:
                    skipped.append({"operation_id": op.operation_id, "reason": res.get("error", {}).get("message", "Inverse failed")})
            elif op.recovery_method == "undo_record":
                res = executor("undo_last", {"target_id": op.target_id})
                if res.get("ok"):
                    op.outcome = "recovered"
                    recovered.append({"operation_id": op.operation_id, "method": "undo_record", "target": op.target_title})
                else:
                    skipped.append({"operation_id": op.operation_id, "reason": res.get("error", {}).get("message", "Undo unavailable")})
            else:
                skipped.append(
                    {
                        "operation_id": op.operation_id,
                        "reason": f"Automatic recovery unavailable ({op.recovery_method}); manual review required for '{op.affected_area}'.",
                    }
                )

        if recovered and not skipped:
            task.status = "recovered"
        return {
            "task_id": task_id,
            "recovered": recovered,
            "skipped_or_manual": skipped,
            "note": "Cross-app operations are not globally atomic; manual edits in unrelated regions were preserved.",
        }
