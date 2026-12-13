"""Session-scoped document target registry and region-fingerprint conflict tracking."""

from __future__ import annotations

import hashlib
import json
import threading
import uuid
from dataclasses import dataclass, field
from typing import Any

from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite, TargetInfo


def compute_fingerprint(payload: Any) -> str:
    """Compute a deterministic SHA-256 fingerprint for a bounded document region."""
    serialized = json.dumps(payload, sort_keys=True, ensure_ascii=False, default=str)
    return hashlib.sha256(serialized.encode("utf-8")).hexdigest()[:16]


@dataclass
class BoundTarget:
    target_id: str
    info: TargetInfo
    doc_key: str  # Stable adapter-level key: e.g. canonical path or object id / window hwnd
    region_fingerprints: dict[str, str] = field(default_factory=dict)
    last_server_edit_id: str | None = None


class TargetRegistry:
    """Maintains opaque session-local target IDs and region state fingerprints."""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._by_id: dict[str, BoundTarget] = {}
        self._by_doc_key: dict[str, str] = {}

    def register_or_update(self, info_without_id: dict[str, Any], doc_key: str) -> TargetInfo:
        with self._lock:
            existing_id = self._by_doc_key.get(doc_key)
            if existing_id and existing_id in self._by_id:
                target_id = existing_id
                bound = self._by_id[target_id]
                info = TargetInfo(target_id=target_id, **info_without_id)
                bound.info = info
                return info

            app_prefix = str(info_without_id["app"].value if isinstance(info_without_id["app"], AppName) else info_without_id["app"])
            target_id = f"{app_prefix}_{uuid.uuid4().hex[:8]}"
            info = TargetInfo(target_id=target_id, **info_without_id)
            self._by_id[target_id] = BoundTarget(target_id=target_id, info=info, doc_key=doc_key)
            self._by_doc_key[doc_key] = target_id
            return info

    def get(self, target_id: str) -> BoundTarget:
        with self._lock:
            if target_id not in self._by_id:
                raise OfficeOperationError(
                    ErrorCode.STALE_TARGET,
                    f"Unknown or expired target_id '{target_id}'. Call list_targets to discover open documents.",
                    recovery_hint="Run list_targets and attach_target again.",
                )
            return self._by_id[target_id]

    def set_fingerprint(self, target_id: str, region_key: str, fp: str) -> None:
        with self._lock:
            bound = self.get(target_id)
            bound.region_fingerprints[region_key] = fp

    def get_fingerprint(self, target_id: str, region_key: str) -> str | None:
        with self._lock:
            bound = self.get(target_id)
            return bound.region_fingerprints.get(region_key)

    def update_bound(self, target_id: str, info: TargetInfo, new_doc_key: str | None = None) -> None:
        with self._lock:
            bound = self.get(target_id)
            bound.info = info
            if new_doc_key and new_doc_key != bound.doc_key:
                self._by_doc_key.pop(bound.doc_key, None)
                bound.doc_key = new_doc_key
                self._by_doc_key[new_doc_key] = target_id

    def remove(self, target_id: str) -> None:
        with self._lock:
            bound = self._by_id.pop(target_id, None)
            if bound:
                self._by_doc_key.pop(bound.doc_key, None)

    def list_all(self, suite: Suite | None = None, app: AppName | None = None) -> list[TargetInfo]:
        with self._lock:
            items = [b.info for b in self._by_id.values()]
            if suite is not None:
                items = [i for i in items if i.suite == suite]
            if app is not None:
                items = [i for i in items if i.app == app]
            return items
