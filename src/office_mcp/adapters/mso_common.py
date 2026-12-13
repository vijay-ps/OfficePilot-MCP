"""Shared Microsoft Office COM infrastructure: STA threads, HWND/NativeOM binding, and busy retries."""

from __future__ import annotations

import ctypes
import queue
import sys
import threading
import time
from concurrent.futures import Future
from typing import Any, Callable, TypeVar

try:
    import pythoncom
    import pywintypes
    import win32com.client
    import win32process
    import winreg

    HAS_WIN32_COM = True
except ImportError:
    pythoncom = None  # type: ignore[assignment]
    pywintypes = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]
    win32process = None  # type: ignore[assignment]
    winreg = None  # type: ignore[assignment]
    HAS_WIN32_COM = False

from office_mcp.contracts import ErrorCode, OfficeOperationError, TargetInfo
from office_mcp.ui import (
    enumerate_office_windows,
    find_blocking_dialog_for_pid,
    find_child_windows,
    inspect_blocking_dialog_details,
    is_window_enabled,
    is_window_valid,
)

T = TypeVar("T")

OBJID_NATIVEOM = -16
RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846


def require_win32_com(app_name: str = "Microsoft Office") -> None:
    """Raise APP_NOT_INSTALLED when running without Windows COM support."""
    if sys.platform != "win32" or not HAS_WIN32_COM or pythoncom is None or win32com is None:
        raise OfficeOperationError(
            ErrorCode.APP_NOT_INSTALLED,
            f"{app_name} COM automation requires Windows with Microsoft Office and pywin32 installed.",
        )


def dispatch_com_app(prog_id: str) -> Any:
    """Create a fresh out-of-process COM application instance."""
    require_win32_com(prog_id.split(".")[0])
    return win32com.client.DispatchEx(prog_id)


def get_window_pid(hwnd: int | None) -> int:
    """Resolve the owning process ID for a Windows HWND, or 0 when unavailable."""
    if not hwnd or sys.platform != "win32" or win32process is None:
        return 0
    return int(win32process.GetWindowThreadProcessId(hwnd)[1])


def is_mso_app_installed(exe_name: str) -> bool:
    if sys.platform != "win32" or winreg is None:
        return False
    subkey = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe_name}"
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(root, subkey):
                return True
        except OSError:
            continue
    return False


def hex_to_bgr_int(hex_color: str) -> int:
    """Convert #RRGGBB to Office COM BGR integer."""
    clean = hex_color.lstrip("#")
    r = int(clean[0:2], 16)
    g = int(clean[2:4], 16)
    b = int(clean[4:6], 16)
    return (b << 16) | (g << 8) | r


class STACOMExecutor:
    """Runs all COM calls for one Office app on a dedicated STA thread."""

    def __init__(self, app_name: str) -> None:
        self.app_name = app_name
        self._queue: queue.Queue[tuple[Callable[[], Any], Future[Any]]] = queue.Queue()
        self._start_lock = threading.Lock()
        self._thread: threading.Thread | None = None

    def _ensure_started(self) -> threading.Thread:
        require_win32_com(self.app_name)
        with self._start_lock:
            if self._thread is None or not self._thread.is_alive():
                self._thread = threading.Thread(target=self._worker, name=f"com-sta-{self.app_name}", daemon=True)
                self._thread.start()
            return self._thread

    def _worker(self) -> None:
        assert pythoncom is not None
        pythoncom.CoInitialize()
        try:
            while True:
                fn, fut = self._queue.get()
                try:
                    result = fn()
                    if not fut.done():
                        fut.set_result(result)
                except Exception as exc:
                    if not fut.done():
                        fut.set_exception(exc)
        finally:
            pythoncom.CoUninitialize()

    def run(self, fn: Callable[[], T], timeout_s: float = 20.0) -> T:
        thread = self._ensure_started()
        if threading.current_thread() is thread:
            return fn()
        fut: Future[T] = Future()
        self._queue.put((fn, fut))
        try:
            return fut.result(timeout=timeout_s)
        except TimeoutError as exc:
            raise OfficeOperationError(
                ErrorCode.TIMEOUT,
                f"{self.app_name} COM call timed out after {timeout_s:.0f}s. Inspect state before retrying.",
                recovery_hint="Check if a modal prompt or busy operation is open in the desktop app.",
            ) from exc


def call_with_busy_retry(fn: Callable[[], T], *, retries: int = 4, delay_s: float = 0.25) -> T:
    """Retry transient COM RPC_E_CALL_REJECTED errors before raising DOCUMENT_BUSY."""
    com_error = pywintypes.com_error if pywintypes is not None else ()
    last_exc: Exception | None = None
    for attempt in range(retries):
        try:
            return fn()
        except com_error as exc:
            hresult = exc.hresult if hasattr(exc, "hresult") else (exc.args[0] if exc.args else None)
            if hresult in (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER):
                last_exc = exc
                time.sleep(delay_s * (attempt + 1))
                continue
            raise
    raise OfficeOperationError(
        ErrorCode.DOCUMENT_BUSY,
        "The Office application is busy (for example, active cell edit mode or an open dialog).",
        recovery_hint="Finish typing or close any open dialog in the Office window and retry.",
    ) from last_exc


class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", ctypes.c_ulong),
        ("Data2", ctypes.c_ushort),
        ("Data3", ctypes.c_ushort),
        ("Data4", ctypes.c_ubyte * 8),
    ]


_IID_IDISPATCH = _GUID(
    0x00020400,
    0x0000,
    0x0000,
    (ctypes.c_ubyte * 8)(0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46),
)


def accessible_native_om(hwnd: int) -> Any | None:
    """Retrieve IDispatch via oleacc.AccessibleObjectFromWindow(OBJID_NATIVEOM)."""
    if sys.platform != "win32" or not HAS_WIN32_COM or pythoncom is None or win32com is None:
        return None
    oleacc = ctypes.windll.oleacc
    ptr = ctypes.c_void_p()
    res = oleacc.AccessibleObjectFromWindow(
        ctypes.c_void_p(hwnd),
        ctypes.c_uint(OBJID_NATIVEOM),
        ctypes.byref(_IID_IDISPATCH),
        ctypes.byref(ptr),
    )
    if res != 0 or not ptr.value:
        return None
    dispatch = pythoncom.ObjectFromAddress(ptr.value, pythoncom.IID_IDispatch)
    return win32com.client.Dispatch(dispatch)


def get_app_instances_from_windows(
    app_hint: str,
    child_classes: tuple[str, ...],
    prog_id: str,
) -> list[tuple[int, int, bool, Any]]:
    """Return list of (hwnd, pid, is_foreground, com_app) for every visible instance."""
    if sys.platform != "win32" or not HAS_WIN32_COM or win32com is None:
        return []
    windows = [w for w in enumerate_office_windows() if w.app_hint == app_hint]
    if not windows:
        return []

    seen_pids: set[int] = set()
    instances: list[tuple[int, int, bool, Any]] = []
    for win in windows:
        if win.pid in seen_pids:
            continue
        app_obj = None
        for child_hwnd in find_child_windows(win.hwnd, child_classes):
            native = accessible_native_om(child_hwnd)
            if native is not None:
                try:
                    app_obj = native.Application
                    break
                except Exception:
                    continue
        if app_obj is None:
            try:
                app_obj = win32com.client.GetActiveObject(prog_id)
            except Exception:
                app_obj = None
        if app_obj is not None:
            seen_pids.add(win.pid)
            instances.append((win.hwnd, win.pid, win.is_foreground, app_obj))
    return instances


def ensure_window_ready_for_mutation(target: TargetInfo) -> None:
    """Verify target state, UI window validity (if headed), and modal dialog absence."""
    if target.headed:
        if target.hwnd is not None and not is_window_valid(target.hwnd):
            raise OfficeOperationError(
                ErrorCode.STALE_TARGET,
                f"Target window for '{target.title}' no longer exists (app or document may have been closed).",
                target=target,
                recovery_hint="Run list_targets and attach_target again.",
            )
        if target.process_id is not None:
            dialog_info = inspect_blocking_dialog_details(target.process_id)
            if dialog_info:
                prompts = "; ".join(dialog_info.get("prompt_texts", [])[:3])
                btns = ", ".join(dialog_info.get("buttons", [])[:5])
                hint = f"Dialog prompt: {prompts}. Available buttons: [{btns}]." if (prompts or btns) else "Dismiss or complete the dialog in the Office window before retrying."
                raise OfficeOperationError(
                    ErrorCode.USER_ACTION_REQUIRED,
                    f"A modal dialog ('{dialog_info['title']}') is blocking '{target.title}'.",
                    target=target,
                    recovery_hint=hint,
                )
        if target.hwnd is not None and not is_window_enabled(target.hwnd):
            raise OfficeOperationError(
                ErrorCode.USER_ACTION_REQUIRED,
                f"Window for '{target.title}' is disabled (likely waiting on a dialog or prompt).",
                target=target,
                recovery_hint="Check the Office window for an open prompt or dialog.",
            )
    if target.protected_view:
        raise OfficeOperationError(
            ErrorCode.PROTECTED_VIEW,
            f"'{target.title}' is open in Protected View and cannot be edited.",
            target=target,
        )
    if target.read_only:
        raise OfficeOperationError(
            ErrorCode.READ_ONLY,
            f"'{target.title}' is read-only and cannot be mutated.",
            target=target,
        )
