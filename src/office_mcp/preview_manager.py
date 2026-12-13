"""Change preview and post-apply verification manager."""

from __future__ import annotations

import threading
import uuid
from dataclasses import dataclass, field
from typing import Any, Callable

from office_mcp.contracts import ErrorCode, OfficeOperationError, PreparedOpSpec, TargetInfo
from office_mcp.target_registry import TargetRegistry


@dataclass
class PreparedChangeSet:
    change_set_id: str
    target_id: str
    doc_key: str
    region_key: str
    baseline_fingerprint: str
    operations: list[PreparedOpSpec]
    diff_summary: list[dict[str, Any]]
    preview_kind: str = "semantic"
    visual_preview_note: str | None = None
    applied: bool = False


class PreviewManager:
    """Manages state-bound prepared change sets and readback verification."""

    def __init__(self, registry: TargetRegistry) -> None:
        self._lock = threading.Lock()
        self._sets: dict[str, PreparedChangeSet] = {}
        self.registry = registry

    def _infer_region_key(self, op: PreparedOpSpec) -> str:
        args = op.args
        if op.tool in ("write_range", "format_range"):
            sheet = args.get("sheet", "Sheet1")
            rng = args.get("range", "A1")
            return f"{sheet}!{rng}"
        if op.tool in ("edit_slide_text", "format_shape", "insert_slide_image", "insert_slide_shape"):
            return f"slide:{args.get('slide_id', 0)}"
        if op.tool in ("replace_text", "format_text") and args.get("paragraph_index") is not None:
            return f"paragraph:{args['paragraph_index']}"
        return "document"

    def prepare(
        self,
        *,
        target: TargetInfo,
        doc_key: str,
        adapter: Any,
        operations: list[PreparedOpSpec],
        include_visual_preview: bool,
    ) -> PreparedChangeSet:
        region_key = self._infer_region_key(operations[0])
        baseline_fp = adapter.get_region_fingerprint(target, doc_key, region_key)
        self.registry.set_fingerprint(target.target_id, region_key, baseline_fp)

        diff_summary: list[dict[str, Any]] = []
        for idx, op in enumerate(operations):
            before_val: Any = None
            proposed_val: Any = op.args
            kind = "edit"
            if op.tool == "replace_text":
                kind = "replacement"
                before_val = op.args.get("find")
                proposed_val = op.args.get("replacement")
            elif op.tool == "insert_text":
                kind = "insertion"
                proposed_val = op.args.get("text")
            elif op.tool == "write_range":
                kind = "cell_update"
                if hasattr(adapter, "read_range"):
                    cur = adapter.read_range(
                        target,
                        doc_key,
                        sheet=op.args["sheet"],
                        a1_range=op.args["range"],
                        include_formulas=True,
                        include_formats=False,
                    )
                    before_val = cur.get("formulas") or cur.get("values")
                proposed_val = op.args.get("values")
            elif op.tool in ("format_text", "format_range", "format_shape"):
                kind = "formatting"
            elif op.tool == "manage_slide":
                kind = f"slide_{op.args.get('operation', 'edit')}"

            diff_summary.append(
                {
                    "index": idx,
                    "tool": op.tool,
                    "change_kind": kind,
                    "region": self._infer_region_key(op),
                    "before": before_val,
                    "proposed": proposed_val,
                }
            )

        cs_id = f"chg_{uuid.uuid4().hex[:8]}"
        visual_note = (
            "Visual pixel-exact preview is not available without exporting a disposable copy; semantic diff is exact."
            if include_visual_preview
            else None
        )
        cs = PreparedChangeSet(
            change_set_id=cs_id,
            target_id=target.target_id,
            doc_key=doc_key,
            region_key=region_key,
            baseline_fingerprint=baseline_fp,
            operations=operations,
            diff_summary=diff_summary,
            preview_kind="semantic",
            visual_preview_note=visual_note,
        )
        with self._lock:
            self._sets[cs_id] = cs
        return cs

    def get(self, change_set_id: str) -> PreparedChangeSet:
        with self._lock:
            if change_set_id not in self._sets:
                raise OfficeOperationError(
                    ErrorCode.STALE_TARGET,
                    f"Prepared change set '{change_set_id}' not found or already discarded.",
                )
            return self._sets[change_set_id]

    def discard(self, change_set_id: str) -> dict[str, Any]:
        with self._lock:
            cs = self._sets.pop(change_set_id, None)
            if cs is None:
                raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Prepared change set '{change_set_id}' not found.")
        return {"change_set_id": change_set_id, "discarded": True}

    def apply(
        self,
        change_set_id: str,
        *,
        adapter: Any,
        executor: Callable[[str, dict[str, Any]], dict[str, Any]],
    ) -> dict[str, Any]:
        cs = self.get(change_set_id)
        if cs.applied:
            raise OfficeOperationError(ErrorCode.STALE_TARGET, f"Change set '{change_set_id}' was already applied.")
        bound = self.registry.get(cs.target_id)
        refreshed = adapter.validate_target(bound.info, bound.doc_key)
        current_fp = adapter.get_region_fingerprint(refreshed, bound.doc_key, cs.region_key)
        if current_fp != cs.baseline_fingerprint:
            raise OfficeOperationError(
                ErrorCode.TARGET_CHANGED,
                f"Target '{refreshed.title}' changed since preview '{change_set_id}' was prepared.",
                target=refreshed,
                recovery_hint="Inspect the current document and call prepare_changes again.",
            )

        completed: list[dict[str, Any]] = []
        for idx, op in enumerate(cs.operations):
            args = {"target_id": cs.target_id, **op.args}
            res = executor(op.tool, args)
            if not res.get("ok"):
                err = res.get("error") or {}
                if not completed and err.get("code"):
                    raise OfficeOperationError(
                        ErrorCode(err["code"]),
                        err.get("message", f"Operation 0 ({op.tool}) failed."),
                        target=refreshed,
                        recovery_hint=err.get("recovery_hint"),
                    )
                raise OfficeOperationError(
                    ErrorCode.PARTIAL_CHANGE,
                    f"Operation {idx} ({op.tool}) failed while applying '{change_set_id}'.",
                    target=refreshed,
                    partial_changes=completed,
                    recovery_hint="Review partial_changes and inspect the target before retrying.",
                )
            completed.append({"index": idx, "tool": op.tool, "data": res.get("data", {})})

        cs.applied = True
        after_fp = adapter.get_region_fingerprint(refreshed, bound.doc_key, cs.region_key)
        self.registry.set_fingerprint(cs.target_id, cs.region_key, after_fp)
        all_verified = all(item["data"].get("verified", True) for item in completed)
        return {
            "change_set_id": change_set_id,
            "applied_count": len(completed),
            "verification_status": "verified" if all_verified else "partially_verified",
            "after_fingerprint": after_fp,
            "operations": completed,
        }
