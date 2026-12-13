"""LibreOffice Writer, Calc, and Impress adapters backed by LibreOfficeBridge."""

from __future__ import annotations

import subprocess
from typing import Any

from office_mcp.adapters.lo_bridge import find_libreoffice_install, get_lo_bridge
from office_mcp.contracts import AppName, ErrorCode, OfficeOperationError, Suite, TargetInfo
from office_mcp.target_registry import compute_fingerprint


class _LibreOfficeBaseAdapter:
    suite = Suite.LIBREOFFICE
    app: AppName

    def __init__(self) -> None:
        self.bridge = get_lo_bridge()

    def is_installed(self) -> bool:
        return self.bridge.is_installed()

    def discover_targets(self) -> list[tuple[dict[str, Any], str]]:
        if not self.is_installed():
            return []
        resp = self.bridge.call("discover", app=self.app.value)
        out: list[tuple[dict[str, Any], str]] = []
        for item in resp.get("items", []):
            info = {
                "suite": Suite.LIBREOFFICE,
                "app": self.app,
                "title": item["title"],
                "path": item.get("path"),
                "version": "libreoffice-uno",
                "hwnd": None,
                "process_id": None,
                "read_only": bool(item.get("read_only", False)),
                "protected_view": False,
                "modified": bool(item.get("modified", False)),
                "active": bool(item.get("active", False)),
            }
            out.append((info, item["doc_key"]))
        return out

    def open_visible(self, path: str | None) -> tuple[dict[str, Any], str]:
        install = find_libreoffice_install()
        if install is None:
            raise OfficeOperationError(
                ErrorCode.APP_NOT_INSTALLED,
                f"LibreOffice {self.app.value} is not installed on this machine.",
            )
        soffice, _lo_py = install
        app_flag = {"writer": "--writer", "calc": "--calc", "impress": "--impress"}[self.app.value]
        cmd = [str(soffice), f"--accept=socket,host={self.bridge.host},port={self.bridge.port};urp;", app_flag]
        if path:
            cmd.append(path)
        subprocess.Popen(cmd)
        raise OfficeOperationError(
            ErrorCode.INTEGRATION_NOT_READY,
            "Launched LibreOffice visibly; call list_targets once the window finishes loading.",
        )

    def validate_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        for info, key in self.discover_targets():
            if key == doc_key:
                return TargetInfo(target_id=target.target_id, **info)
        raise OfficeOperationError(ErrorCode.STALE_TARGET, f"LibreOffice document '{target.title}' is no longer open.", target=target)

    def save_target(self, target: TargetInfo, doc_key: str) -> TargetInfo:
        self.bridge.call("save", doc_key=doc_key)
        return self.validate_target(target, doc_key)

    def save_as(self, target: TargetInfo, doc_key: str, destination: str) -> tuple[TargetInfo, str]:
        self.bridge.call("save_as", doc_key=doc_key, destination=destination)
        for info, key in self.discover_targets():
            if info.get("path") and str(info["path"]).lower() == str(destination).lower():
                return TargetInfo(target_id=target.target_id, **info), key
        return self.validate_target(target, doc_key), doc_key

    def export_pdf(self, target: TargetInfo, doc_key: str, destination: str) -> dict[str, Any]:
        self.bridge.call("export_pdf", doc_key=doc_key, destination=destination)
        return {"destination": destination}

    def undo_last(self, target: TargetInfo, doc_key: str) -> dict[str, Any]:
        self.bridge.call("undo", doc_key=doc_key)
        return {"undone": True}

    def close_target(self, target: TargetInfo, doc_key: str, save_changes: bool, discard_unsaved: bool) -> dict[str, Any]:
        if target.modified and not save_changes and not discard_unsaved:
            raise OfficeOperationError(
                ErrorCode.USER_ACTION_REQUIRED,
                f"'{target.title}' has unsaved changes. Pass save_changes=true or discard_unsaved=true.",
                target=target,
            )
        if save_changes:
            self.bridge.call("save", doc_key=doc_key)
        self.bridge.call("close", doc_key=doc_key)
        return {"closed": True, "saved": save_changes}


class WriterAdapter(_LibreOfficeBaseAdapter):
    app = AppName.WRITER

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        resp = self.bridge.call("writer_inspect", doc_key=doc_key, limit=limit, offset=offset)
        items = resp.get("items", [])
        return {
            "scope": scope,
            "total_paragraphs": resp.get("total_paragraphs", len(items)),
            "items": items,
            "fingerprint": compute_fingerprint(items),
        }

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str = "document") -> str:
        return self.inspect_target(target, doc_key, "paragraphs", 200, 0)["fingerprint"]

    def replace_text(self, target: TargetInfo, doc_key: str, *, find: str, replacement: str, replace_all: bool, **_kw: Any) -> dict[str, Any]:
        resp = self.bridge.call("writer_replace", doc_key=doc_key, find=find, replacement=replacement, replace_all=replace_all)
        return {"affected_area": "document", "replaced_count": resp.get("replaced_count", 0), "verified": True}


class CalcAdapter(_LibreOfficeBaseAdapter):
    app = AppName.CALC

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        raise OfficeOperationError(ErrorCode.UNSUPPORTED_CAPABILITY, "Use read_range for LibreOffice Calc inspection.")

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        if "!" not in region_key:
            return compute_fingerprint(region_key)
        sheet, rng = region_key.split("!", 1)
        return self.read_range(target, doc_key, sheet=sheet, a1_range=rng)["fingerprint"]

    def read_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, **_kw: Any) -> dict[str, Any]:
        resp = self.bridge.call("calc_read_range", doc_key=doc_key, sheet=sheet, range=a1_range)
        fp = compute_fingerprint({"values": resp["values"], "formulas": resp["formulas"]})
        return {"sheet": sheet, "range": a1_range, "values": resp["values"], "formulas": resp["formulas"], "fingerprint": fp}

    def write_range(self, target: TargetInfo, doc_key: str, *, sheet: str, a1_range: str, values: list[list[Any]], value_mode: str) -> dict[str, Any]:
        self.bridge.call("calc_write_range", doc_key=doc_key, sheet=sheet, range=a1_range, values=values, value_mode=value_mode)
        return {"affected_area": f"{sheet}!{a1_range}", "verified": True}


class ImpressAdapter(_LibreOfficeBaseAdapter):
    app = AppName.IMPRESS

    def inspect_target(self, target: TargetInfo, doc_key: str, scope: str, limit: int, offset: int) -> dict[str, Any]:
        return self.list_slides(target, doc_key, limit=limit, offset=offset)

    def get_region_fingerprint(self, target: TargetInfo, doc_key: str, region_key: str) -> str:
        return self.list_slides(target, doc_key, limit=200, offset=0)["fingerprint"]

    def list_slides(self, target: TargetInfo, doc_key: str, *, limit: int, offset: int) -> dict[str, Any]:
        resp = self.bridge.call("impress_list_slides", doc_key=doc_key)
        slides = resp.get("slides", [])[offset : offset + limit]
        return {"total_slides": resp.get("total_slides", len(slides)), "slides": slides, "fingerprint": compute_fingerprint(slides)}
