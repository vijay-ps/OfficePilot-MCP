"""Safety primitives: path allowlist, per-app mutation serialization, and audit logging."""

from __future__ import annotations

import json
import logging
import os
import re
import sys
import threading
import time
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator

from office_mcp.contracts import ErrorCode, OfficeOperationError

_URL_SCHEME_RE = re.compile(r"^[a-zA-Z][a-zA-Z0-9+.-]{1,}:")


def configure_stderr_logging() -> logging.Logger:
    """Configure logger strictly to stderr so stdout remains clean for MCP JSON-RPC."""
    logger = logging.getLogger("office_mcp")
    if not logger.handlers:
        handler = logging.StreamHandler(sys.stderr)
        handler.setFormatter(logging.Formatter("[%(asctime)s] %(levelname)s %(name)s: %(message)s"))
        logger.addHandler(handler)
        logger.setLevel(logging.INFO)
        logger.propagate = False
    return logger


_RESERVED_WIN_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def default_allowed_dirs() -> list[Path]:
    env_dirs = os.environ.get("OFFICE_MCP_ALLOWED_DIRS", "").strip()
    if env_dirs:
        return [Path(p.strip()).resolve() for p in env_dirs.split(";") if p.strip()]
    dirs = [(Path.home() / "Documents").resolve()]
    test_docs = (Path.cwd() / "test_docs").resolve()
    if test_docs.is_dir():
        dirs.append(test_docs)
    return dirs


class PathPolicy:
    """Canonical path validator enforcing user-selected local folders."""

    def __init__(self, allowed_dirs: list[Path] | None = None) -> None:
        self.allowed_dirs: list[Path] = [p.resolve() for p in (allowed_dirs or default_allowed_dirs())]

    def validate_local_path(self, raw_path: str, *, must_exist: bool = False, check_overwrite: bool = False, overwrite: bool = False) -> Path:
        if not raw_path or not raw_path.strip():
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, "Path cannot be empty.")

        cleaned = raw_path.strip()
        if cleaned.startswith("\\\\") or cleaned.startswith("//"):
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"UNC/network paths are not permitted: {raw_path}")

        # Reject URL schemes like http://, https://, file:// while allowing Windows drive letters like C:\
        if _URL_SCHEME_RE.match(cleaned) and not (len(cleaned) >= 2 and cleaned[1] == ":"):
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"URL schemes are not permitted: {raw_path}")

        # Reject alternate data streams (colons beyond Windows drive prefix like C:\)
        tail = cleaned[2:] if (len(cleaned) >= 2 and cleaned[1] == ":") else cleaned
        if ":" in tail:
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"Alternate data streams or colons are not permitted: {raw_path}")

        if ".." in Path(cleaned).parts:
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"Parent traversal ('..') is not permitted: {raw_path}")

        if Path(cleaned).stem.upper() in _RESERVED_WIN_NAMES:
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"Reserved device name is not permitted: {raw_path}")

        resolved = Path(cleaned).resolve()
        if not any(resolved != base and resolved.is_relative_to(base) for base in self.allowed_dirs):
            allowed_str = "; ".join(str(d) for d in self.allowed_dirs)
            raise OfficeOperationError(
                ErrorCode.PATH_NOT_ALLOWED,
                f"Path '{resolved}' must be a file inside permitted folders ({allowed_str}).",
                recovery_hint="Move the file into Documents or configure OFFICE_MCP_ALLOWED_DIRS.",
            )

        if resolved.is_dir():
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"Expected a file path, got directory: {resolved}")

        if must_exist and not resolved.exists():
            raise OfficeOperationError(ErrorCode.PATH_NOT_ALLOWED, f"File does not exist: {resolved}")

        if check_overwrite and resolved.exists() and not overwrite:
            raise OfficeOperationError(
                ErrorCode.FILE_EXISTS,
                f"Destination already exists: {resolved}. Pass overwrite=true to replace it.",
            )
        return resolved


class MutationQueueManager:
    """Per-application-instance serialized mutation lock with bounded timeout."""

    def __init__(self, default_timeout_s: float = 15.0) -> None:
        self._guard = threading.Lock()
        self._locks: dict[str, threading.RLock] = {}
        self.default_timeout_s = default_timeout_s

    def _get_lock(self, key: str) -> threading.RLock:
        with self._guard:
            if key not in self._locks:
                self._locks[key] = threading.RLock()
            return self._locks[key]

    @contextmanager
    def serialize(self, key: str, timeout_s: float | None = None) -> Iterator[None]:
        lock = self._get_lock(key)
        deadline = time.monotonic() + (timeout_s if timeout_s is not None else self.default_timeout_s)
        acquired = False
        while time.monotonic() < deadline:
            if lock.acquire(blocking=False):
                acquired = True
                break
            time.sleep(0.05)
        if not acquired:
            raise OfficeOperationError(
                ErrorCode.TIMEOUT,
                f"Timed out waiting for serialized access to '{key}'.",
                recovery_hint="Check if another operation or modal dialog is blocking the application.",
            )
        try:
            yield
        finally:
            lock.release()


class AuditLogger:
    """Structured JSONL audit log (metadata only, no full document text by default)."""

    def __init__(self, log_path: Path | None = None) -> None:
        self.log_path = log_path or (Path.cwd() / "logs" / "audit.jsonl")
        self._lock = threading.Lock()

    def record(
        self,
        *,
        tool: str,
        app: str | None,
        target_title: str | None,
        affected_area: str | None,
        status: str,
        duration_ms: float,
        task_id: str | None = None,
        operation_id: str | None = None,
        verification: str | None = None,
        error_code: str | None = None,
    ) -> None:
        entry: dict[str, Any] = {
            "ts": datetime.now(timezone.utc).isoformat(),
            "tool": tool,
            "app": app,
            "target_title": target_title,
            "affected_area": affected_area,
            "status": status,
            "duration_ms": round(duration_ms, 2),
        }
        if task_id:
            entry["task_id"] = task_id
        if operation_id:
            entry["operation_id"] = operation_id
        if verification:
            entry["verification"] = verification
        if error_code:
            entry["error_code"] = error_code

        with self._lock:
            self.log_path.parent.mkdir(parents=True, exist_ok=True)
            with self.log_path.open("a", encoding="utf-8") as fh:
                fh.write(json.dumps(entry, ensure_ascii=False) + "\n")
