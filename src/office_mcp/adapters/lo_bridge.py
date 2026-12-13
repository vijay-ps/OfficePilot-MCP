"""LibreOffice out-of-process UNO bridge manager."""

from __future__ import annotations

import json
import os
import subprocess
import threading
import winreg
from pathlib import Path
from typing import Any

from office_mcp.contracts import ErrorCode, OfficeOperationError


def find_libreoffice_install() -> tuple[Path, Path] | None:
    """Return (soffice_exe, lo_python_exe) if LibreOffice is installed on Windows."""
    candidates: list[Path] = []
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey in (
            r"SOFTWARE\LibreOffice\UNO\InstallPath",
            r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath",
        ):
            try:
                with winreg.OpenKey(root, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    candidates.append(Path(val))
            except OSError:
                continue

    for base in (
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice" / "program",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "LibreOffice" / "program",
    ):
        candidates.append(base)

    for prog_dir in candidates:
        soffice = prog_dir / "soffice.exe"
        lo_py = prog_dir / "python.exe"
        if soffice.exists() and lo_py.exists():
            return soffice, lo_py
    return None


class LibreOfficeBridge:
    """Manages a private stdio JSON-RPC subprocess running under LibreOffice's Python."""

    def __init__(self, host: str = "127.0.0.1", port: int = 2002) -> None:
        self.host = host
        self.port = port
        self._lock = threading.Lock()
        self._proc: subprocess.Popen[str] | None = None

    def is_installed(self) -> bool:
        return find_libreoffice_install() is not None

    def _ensure_worker(self) -> subprocess.Popen[str]:
        install = find_libreoffice_install()
        if install is None:
            raise OfficeOperationError(
                ErrorCode.APP_NOT_INSTALLED,
                "LibreOffice is not installed on this machine.",
                recovery_hint="Install LibreOffice (64-bit) and configure a loopback UNO acceptor on 127.0.0.1:2002.",
            )
        _soffice, lo_py = install
        if self._proc is None or self._proc.poll() is not None:
            worker_path = Path(__file__).with_name("lo_uno_worker.py")
            self._proc = subprocess.Popen(
                [str(lo_py), str(worker_path)],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
            )
        return self._proc

    def call(self, action: str, **kwargs: Any) -> dict[str, Any]:
        with self._lock:
            proc = self._ensure_worker()
            assert proc.stdin is not None and proc.stdout is not None
            payload = {"action": action, "host": self.host, "port": self.port, **kwargs}
            proc.stdin.write(json.dumps(payload) + "\n")
            proc.stdin.flush()
            line = proc.stdout.readline()
            if not line:
                raise OfficeOperationError(
                    ErrorCode.INTEGRATION_NOT_READY,
                    "LibreOffice UNO worker closed unexpectedly.",
                )
            resp = json.loads(line)
            if not resp.get("ok"):
                code_str = resp.get("error_code", "INTEGRATION_NOT_READY")
                try:
                    code = ErrorCode(code_str)
                except ValueError:
                    code = ErrorCode.INTEGRATION_NOT_READY
                raise OfficeOperationError(
                    code,
                    resp.get("message", "LibreOffice UNO bridge error."),
                    recovery_hint="Ensure LibreOffice is running with --accept=\"socket,host=127.0.0.1,port=2002;urp;\" or Setup.xcu configured.",
                )
            return resp


_SHARED_BRIDGE = LibreOfficeBridge()


def get_lo_bridge() -> LibreOfficeBridge:
    return _SHARED_BRIDGE
