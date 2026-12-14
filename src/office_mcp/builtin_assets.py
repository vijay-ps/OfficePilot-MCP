"""Read-only discovery and safe resolution for inbuilt Office & LibreOffice templates, themes, and fonts."""

from __future__ import annotations

import os
import sys
from pathlib import Path
from typing import Any

from office_mcp.adapters.lo_bridge import find_libreoffice_install
from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite


def _mso_theme_roots() -> list[Path]:
    if sys.platform != "win32":
        return []
    roots: list[Path] = []
    pf = Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
    pf86 = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"))
    appdata = Path(os.environ.get("APPDATA", str(Path.home() / "AppData" / "Roaming")))
    docs = Path.home() / "Documents"

    for base in (pf, pf86):
        for rel in (
            r"Microsoft Office\root\Document Themes 16",
            r"Microsoft Office\Document Themes 16",
            r"Microsoft Office\Document Themes 15",
            r"Microsoft Office\root\Templates\1033",
        ):
            p = base / rel
            if p.is_dir():
                roots.append(p.resolve())

    for rel in (
        r"Microsoft\Templates\LiveContent\16\User\Document Themes\1033",
        r"Microsoft\Templates\LiveContent\16\Managed\Document Themes\1033",
        r"Microsoft\Templates",
    ):
        p = appdata / rel
        if p.is_dir():
            roots.append(p.resolve())

    custom_tpl = docs / "Custom Office Templates"
    if custom_tpl.is_dir():
        roots.append(custom_tpl.resolve())
    return roots


def _lo_template_roots() -> list[tuple[Path, str]]:
    install = find_libreoffice_install()
    if install is None:
        return []
    soffice, _ = install
    share_tpl = soffice.parent.parent / "share" / "template" / "common"
    out: list[tuple[Path, str]] = []
    for sub, kind in (("presnt", "impress"), ("styles", "calc"), ("wizard", "writer")):
        p = share_tpl / sub
        if p.is_dir():
            out.append((p.resolve(), kind))
    return out


def discover_builtin_templates(suite: Suite | None = None, app: AppName | None = None) -> list[dict[str, Any]]:
    """Return built-in Microsoft Office themes/templates and LibreOffice templates found on this machine."""
    items: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str]] = set()

    if suite in (None, Suite.MICROSOFT):
        exts = {".thmx", ".potx", ".dotx", ".xltx"}
        for root in _mso_theme_roots():
            for file in sorted(root.rglob("*")):
                if not file.is_file() or file.suffix.lower() not in exts:
                    continue
                ext = file.suffix.lower()
                if app == AppName.WORD and ext not in (".thmx", ".dotx"):
                    continue
                if app == AppName.EXCEL and ext not in (".thmx", ".xltx"):
                    continue
                if app == AppName.POWERPOINT and ext not in (".thmx", ".potx"):
                    continue
                # Clean friendly display name (strip LiveContent TMxxxx[[fn=...]] wrapper when present)
                stem = file.stem
                if "[[fn=" in stem and stem.endswith("]]"):
                    stem = stem.split("[[fn=", 1)[1][:-2]
                key = ("microsoft", stem.lower())
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                items.append(
                    {
                        "name": stem,
                        "suite": Suite.MICROSOFT.value,
                        "kind": "theme" if ext == ".thmx" else "template",
                        "extension": ext,
                        "path": str(file.resolve()),
                    }
                )

    if suite in (None, Suite.LIBREOFFICE):
        ext_map = {AppName.IMPRESS: ".otp", AppName.CALC: ".ots", AppName.WRITER: ".ott"}
        wanted_ext = ext_map.get(app) if app in ext_map else None
        for root, default_app in _lo_template_roots():
            for file in sorted(root.rglob("*")):
                if not file.is_file() or file.suffix.lower() not in (".otp", ".ots", ".ott"):
                    continue
                ext = file.suffix.lower()
                if wanted_ext and ext != wanted_ext:
                    continue
                stem = file.stem.replace("_", " ")
                key = ("libreoffice", f"{ext}:{stem.lower()}")
                if key in seen_keys:
                    continue
                seen_keys.add(key)
                items.append(
                    {
                        "name": stem,
                        "suite": Suite.LIBREOFFICE.value,
                        "app_hint": default_app,
                        "kind": "template",
                        "extension": ext,
                        "path": str(file.resolve()),
                    }
                )

    return items


def resolve_builtin_template(
    name_or_path: str,
    *,
    suite: Suite | None = None,
    app: AppName | None = None,
) -> dict[str, Any]:
    """Resolve an inbuilt template/theme strictly within discovered system template directories."""
    query = name_or_path.strip()
    if not query:
        raise OfficeOperationError(ErrorCode.INVALID_RANGE, "template_name cannot be empty.")

    candidates = discover_builtin_templates(suite=suite, app=app)
    q_low = query.lower()
    for item in candidates:
        if item["name"].lower() == q_low or Path(item["path"]).stem.lower() == q_low or item["path"].lower() == q_low:
            return item

    # Partial unique match convenience (e.g., "Ion Boardroom" vs "Ion")
    partial = [c for c in candidates if q_low in c["name"].lower()]
    if len(partial) == 1:
        return partial[0]

    sample = ", ".join(c["name"] for c in candidates[:12])
    raise OfficeOperationError(
        ErrorCode.INVALID_RANGE,
        f"Inbuilt template/theme '{name_or_path}' was not found. Available examples: {sample}",
        recovery_hint="Call list_builtin_templates to inspect installed Office/LibreOffice themes and templates.",
    )


_PREFERRED_DEFAULT_TEMPLATES: dict[tuple[Suite, AppName], tuple[str, ...]] = {
    (Suite.MICROSOFT, AppName.POWERPOINT): (
        "Ion Boardroom",
        "Facet",
        "Integral",
        "Gallery",
        "Ion",
        "Slice",
        "Wisp",
        "Organic",
        "Pitchbook",
    ),
    (Suite.LIBREOFFICE, AppName.IMPRESS): (
        "Blue Curve",
        "Focus",
        "Grey Elegant",
        "Blueprint Plans",
        "Metropolis",
        "Midnightblue",
    ),
}


def select_default_builtin_template(suite: Suite, app: AppName) -> dict[str, Any] | None:
    """Pick a clean non-blank built-in template/theme for new decks when none was specified."""
    if app not in (AppName.POWERPOINT, AppName.IMPRESS):
        return None
    candidates = discover_builtin_templates(suite=suite, app=app)
    if not candidates:
        return None
    by_name = {item["name"].lower(): item for item in candidates}
    for pref in _PREFERRED_DEFAULT_TEMPLATES.get((suite, app), ()):
        hit = by_name.get(pref.lower())
        if hit is not None:
            return hit
    for item in candidates:
        if item["name"].lower() != "office theme":
            return item
    return candidates[0]


def discover_installed_fonts(limit: int = 80) -> list[str]:
    """Return installed Windows font family names from the system font registry."""
    if sys.platform != "win32":
        return []
    try:
        import winreg
    except ImportError:
        return []
    fonts: set[str] = set()
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts") as key:
            count = winreg.QueryInfoKey(key)[1]
            for idx in range(count):
                name, _val, _typ = winreg.EnumValue(key, idx)
                clean = name.split("(")[0].strip()
                if clean:
                    fonts.add(clean)
    except OSError:
        pass
    return sorted(fonts)[:limit]
