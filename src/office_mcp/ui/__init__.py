"""Windows UI / HWND discovery and modal dialog / focus guards."""

from __future__ import annotations

import ctypes
import warnings
from dataclasses import dataclass
from typing import Callable

import win32gui
import win32process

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
    """Detect visible modal dialog (#32770 or owned disabled-owner popup) for a process."""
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


def is_window_valid(hwnd: int | None) -> bool:
    if not hwnd:
        return False
    return bool(win32gui.IsWindow(hwnd))


def is_window_enabled(hwnd: int | None) -> bool:
    if not is_window_valid(hwnd):
        return False
    return bool(ctypes.windll.user32.IsWindowEnabled(hwnd))


def find_child_windows(parent_hwnd: int, target_classes: tuple[str, ...]) -> list[int]:
    matches: list[int] = []

    def _cb(hwnd: int, _extra: object) -> bool:
        cls = win32gui.GetClassName(hwnd)
        if cls in target_classes:
            matches.append(hwnd)
        return True

    if is_window_valid(parent_hwnd):
        win32gui.EnumChildWindows(parent_hwnd, _cb, None)
    return matches
