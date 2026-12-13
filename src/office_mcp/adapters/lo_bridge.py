"""LibreOffice out-of-process UNO bridge supporting headed (2002) and headless (2003) ports."""

from __future__ import annotations

import json
import os
import socket
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from typing import Any

from office_mcp.contracts import ErrorCode, OfficeOperationError


def find_libreoffice_install() -> tuple[Path, Path] | None:
    """Return (soffice_exe, lo_python_exe) if LibreOffice is installed on Windows."""
    if sys.platform != "win32":
        return None
    try:
        import winreg
    except ImportError:
        winreg = None  # type: ignore[assignment]

    candidates: list[Path] = []
    if winreg is not None:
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


def detect_libreoffice_version() -> str:
    """Return installed LibreOffice version string from soffice.exe PE metadata when available."""
    install = find_libreoffice_install()
    if install is None:
        return "not-installed"
    soffice, _ = install
    try:
        import win32api  # type: ignore

        info = win32api.GetFileVersionInfo(str(soffice), "\\")
        ms = int(info["FileVersionMS"])
        ls = int(info["FileVersionLS"])
        return f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:
        pass
    version_ini = soffice.parent / "version.ini"
    if version_ini.exists():
        try:
            text = version_ini.read_text(encoding="utf-8", errors="ignore")
            kv: dict[str, str] = {}
            for line in text.splitlines():
                if "=" in line:
                    k, v = line.split("=", 1)
                    kv[k.strip()] = v.strip()
            for key in ("UpdateID", "ProductKey", "ProductVersion"):
                if kv.get(key):
                    return kv[key]
        except Exception:
            pass
    return "libreoffice-uno"


class LibreOfficeBridge:
    """Manages private stdio JSON-RPC worker subprocess running under LibreOffice's Python."""

    def __init__(self, host: str = "127.0.0.1", headed_port: int = 2002, headless_port: int = 2003) -> None:
        self.host = host
        self.headed_port = headed_port
        self.headless_port = headless_port
        self._lock = threading.Lock()
        self._proc: subprocess.Popen[str] | None = None
        self._headless_proc: subprocess.Popen[bytes] | None = None

    def is_installed(self) -> bool:
        return find_libreoffice_install() is not None

    def _ensure_worker(self) -> subprocess.Popen[str]:
        install = find_libreoffice_install()
        if install is None:
            raise OfficeOperationError(
                ErrorCode.APP_NOT_INSTALLED,
                "LibreOffice is not installed on this machine.",
                recovery_hint="Install LibreOffice (64-bit) to enable Writer, Calc, and Impress automation.",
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

    def is_port_ready(self, port: int) -> bool:
        try:
            with socket.create_connection((self.host, port), timeout=0.05):
                pass
        except OSError:
            return False
        try:
            self.call("ping", port=port)
            return True
        except OfficeOperationError:
            return False

    def ensure_instance(self, *, headed: bool) -> int:
        install = find_libreoffice_install()
        if install is None:
            raise OfficeOperationError(ErrorCode.APP_NOT_INSTALLED, "LibreOffice is not installed on this machine.")
        soffice, _lo_py = install
        port = self.headed_port if headed else self.headless_port
        if self.is_port_ready(port):
            return port

        if headed:
            cmd = [
                str(soffice),
                f"--accept=socket,host={self.host},port={port};urp;",
                "--norestore",
                "--nodefault",
            ]
            subprocess.Popen(cmd)
        else:
            profile_dir = Path(tempfile.gettempdir()) / "office_mcp_lo_headless"
            profile_dir.mkdir(parents=True, exist_ok=True)
            profile_url = profile_dir.as_uri()
            cmd = [
                str(soffice),
                "--headless",
                "--norestore",
                "--nodefault",
                f"-env:UserInstallation={profile_url}",
                f"--accept=socket,host={self.host},port={port};urp;",
            ]
            self._headless_proc = subprocess.Popen(cmd)

        deadline = time.monotonic() + 30.0
        while time.monotonic() < deadline:
            if self.is_port_ready(port):
                return port
            time.sleep(0.3)
        raise OfficeOperationError(
            ErrorCode.INTEGRATION_NOT_READY,
            f"LibreOffice UNO bridge on {self.host}:{port} did not become ready in time.",
        )

    def shutdown_headless(self) -> None:
        if self.is_port_ready(self.headless_port):
            try:
                self.call("terminate", port=self.headless_port)
            except Exception:
                pass
        if self._headless_proc is not None:
            try:
                self._headless_proc.wait(timeout=3.0)
            except Exception:
                if self._headless_proc.poll() is None:
                    subprocess.run(
                        ["taskkill", "/F", "/T", "/PID", str(self._headless_proc.pid)],
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        check=False,
                    )
            self._headless_proc = None

    def call(self, action: str, *, port: int | None = None, **kwargs: Any) -> dict[str, Any]:
        target_port = port if port is not None else self.headed_port
        with self._lock:
            proc = self._ensure_worker()
            assert proc.stdin is not None and proc.stdout is not None
            payload = {"action": action, "host": self.host, "port": target_port, **kwargs}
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
                    recovery_hint="Ensure LibreOffice is running with --accept=\"socket,host=127.0.0.1,port=2002;urp;\".",
                )
            return resp


_SHARED_BRIDGE = LibreOfficeBridge()


def get_lo_bridge() -> LibreOfficeBridge:
    return _SHARED_BRIDGE
