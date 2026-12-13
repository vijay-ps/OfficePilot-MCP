"""Windows UI / HWND discovery and read-only UIA modal dialog inspection."""

from __future__ import annotations

import ctypes
import sys
import warnings
from dataclasses import dataclass
from typing import Any

try:
    import win32gui
    import win32process

    _HAS_WIN32_UI = True
except ImportError:
    win32gui = None  # type: ignore[assignment]
    win32process = None  # type: ignore[assignment]
    _HAS_WIN32_UI = False


def _win32_ui_available() -> bool:
    return sys.platform == "win32" and _HAS_WIN32_UI and win32gui is not None and win32process is not None

warnings.filterwarnings("ignore", category=SyntaxWarning, module="pywinauto")


APP_WINDOW_CLASSES: dict[str, str] = {
    "OpusApp": "word",
    "XLMAIN": "excel",
    "PPTFrameClass": "powerpoint",
    "SALFRAME": "libreoffice",
}


@dataclass
class WindowInfo:
    hwnd: int
    class_name: str
    title: str
    pid: int
    app_hint: str
    is_enabled: bool
    is_foreground: bool


def enumerate_office_windows() -> list[WindowInfo]:
    """Enumerate visible top-level Office and LibreOffice windows."""
    if not _win32_ui_available():
        return []
    fg_hwnd = win32gui.GetForegroundWindow()
    results: list[WindowInfo] = []

    def _cb(hwnd: int, _extra: object) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        cls = win32gui.GetClassName(hwnd)
        if cls not in APP_WINDOW_CLASSES:
            return True
        title = win32gui.GetWindowText(hwnd) or ""
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        enabled = bool(ctypes.windll.user32.IsWindowEnabled(hwnd))
        results.append(
            WindowInfo(
                hwnd=hwnd,
                class_name=cls,
                title=title,
                pid=pid,
                app_hint=APP_WINDOW_CLASSES[cls],
                is_enabled=enabled,
                is_foreground=(hwnd == fg_hwnd),
            )
        )
        return True

    win32gui.EnumWindows(_cb, None)
    return results


def find_blocking_dialog_for_pid(pid: int) -> str | None:
    """Detect visible modal dialog (#32770 or Office dialog class) for a process."""
    if not _win32_ui_available():
        return None
    found: list[str] = []

    def _cb(hwnd: int, _extra: object) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        _, win_pid = win32process.GetWindowThreadProcessId(hwnd)
        if win_pid != pid:
            return True
        cls = win32gui.GetClassName(hwnd)
        if cls in ("#32770", "NUIDialog", "bosa_sdm_msword", "bosa_sdm_XL9", "bosa_sdm_Mso96"):
            title = win32gui.GetWindowText(hwnd) or cls
            found.append(title)
            return False
        return True

    win32gui.EnumWindows(_cb, None)
    return found[0] if found else None


def inspect_blocking_dialog_details(pid: int) -> dict[str, Any] | None:
    """Read modal dialog title, prompt text, and button labels via UIA without clicking anything."""
    if not _win32_ui_available():
        return None
    dialog_hwnds: list[int] = []

    def _cb(hwnd: int, _extra: object) -> bool:
        if not win32gui.IsWindowVisible(hwnd):
            return True
        _, win_pid = win32process.GetWindowThreadProcessId(hwnd)
        if win_pid != pid:
            return True
        cls = win32gui.GetClassName(hwnd)
        if cls in ("#32770", "NUIDialog", "bosa_sdm_msword", "bosa_sdm_XL9", "bosa_sdm_Mso96"):
            dialog_hwnds.append(hwnd)
            return False
        return True

    win32gui.EnumWindows(_cb, None)
    if not dialog_hwnds:
        return None

    hwnd = dialog_hwnds[0]
    title = win32gui.GetWindowText(hwnd) or win32gui.GetClassName(hwnd)
    texts: list[str] = []
    buttons: list[str] = []
    try:
        from pywinauto import Desktop  # type: ignore

        win = Desktop(backend="uia").window(handle=hwnd)
        for ctrl in win.descendants():
            try:
                ctype = ctrl.element_info.control_type
                name = (ctrl.window_text() or "").strip()
                if not name:
                    continue
                if ctype == "Button" and name not in buttons:
                    buttons.append(name)
                elif ctype in ("Text", "Edit") and name not in texts:
                    texts.append(name[:200])
            except Exception:
                continue
    except Exception:
        pass

    return {
        "hwnd": hwnd,
        "title": title,
        "prompt_texts": texts[:10],
        "buttons": buttons[:10],
    }


def is_window_valid(hwnd: int | None) -> bool:
    if not hwnd or not _win32_ui_available():
        return False
    return bool(win32gui.IsWindow(hwnd))


def is_window_enabled(hwnd: int | None) -> bool:
    if not is_window_valid(hwnd):
        return False
    return bool(ctypes.windll.user32.IsWindowEnabled(hwnd))


def find_child_windows(parent_hwnd: int, target_classes: tuple[str, ...]) -> list[int]:
    if not _win32_ui_available():
        return []
    matches: list[int] = []

    def _cb(hwnd: int, _extra: object) -> bool:
        cls = win32gui.GetClassName(hwnd)
        if cls in target_classes:
            matches.append(hwnd)
        return True

    if is_window_valid(parent_hwnd):
        win32gui.EnumChildWindows(parent_hwnd, _cb, None)
    return matches
