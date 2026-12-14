"""Local stdio MCP server for OfficePilot MCP."""

from __future__ import annotations

import argparse
import json
import os
import sys
import time
from pathlib import Path
from typing import Any

from office_mcp import __version__

from mcp.server.mcpserver import MCPServer

from office_mcp.adapters.lo_adapters import CalcAdapter, ImpressAdapter, WriterAdapter
from office_mcp.adapters.lo_bridge import get_lo_bridge
from office_mcp.adapters.mso_excel import ExcelAdapter
from office_mcp.adapters.mso_powerpoint import PowerPointAdapter
from office_mcp.adapters.mso_word import WordAdapter
from office_mcp.builtin_assets import (
    discover_builtin_templates,
    discover_installed_fonts,
    resolve_builtin_template,
    select_default_builtin_template,
)
from office_mcp.capabilities import get_app_capabilities
from office_mcp.cli_tools import build_client_config, collect_doctor_report
from office_mcp.contracts import (
    AppName,
    ApplyBuiltinTemplateInput,
    AuditPageLayoutInput,
    AuditSlideVisualsInput,
    AuditWorkbookInput,
    ChangeSetIdInput,
    CheckCompatibilityInput,
    CloseTargetInput,
    ConditionalFormatInput,
    CreateChartInput,
    CreatePivotTableInput,
    EditSlideTextInput,
    EditTableInput,
    ErrorCode,
    FillTemplateInput,
    FormatRangeInput,
    FormatShapeInput,
    FormatTextInput,
    InsertImageInput,
    InsertSlideChartInput,
    InsertSlideImageInput,
    InsertSlideShapeInput,
    InsertTableInput,
    InsertTextInput,
    InspectTargetInput,
    InspectTemplateSlotsInput,
    ListBuiltinTemplatesInput,
    ListSlidesInput,
    ListTargetsInput,
    ListTaskHistoryInput,
    ManageCommentsInput,
    ManageSheetInput,
    ManageSlideInput,
    OfficeOperationError,
    OpenDocumentInput,
    OpenVisibleInput,
    PrepareChangesInput,
    ReadRangeInput,
    RecalculateInput,
    RecoverTaskInput,
    ReplaceTextInput,
    RunWorkflowPlanInput,
    SavePathInput,
    SetPageLayoutInput,
    SlideEffectsInput,
    SortFilterRangeInput,
    Suite,
    SummarizeRangeInput,
    TargetInfo,
    TargetOnlyInput,
    WriteRangeInput,
    err_response,
    ok_response,
)
from office_mcp.fidelity import evaluate_compatibility
from office_mcp.preview_manager import PreviewManager
from office_mcp.safety import AuditLogger, MutationQueueManager, PathPolicy, configure_stderr_logging
from office_mcp.target_registry import TargetRegistry
from office_mcp.task_history import TaskHistoryStore
from office_mcp.ui import inspect_blocking_dialog_details
from office_mcp.workflow_engine import WorkflowEngine

logger = configure_stderr_logging()


class OfficeMCPService:
    """Core service coordinating adapters, targeting, safety, preview, workflows, and history."""

    def __init__(self, path_policy: PathPolicy | None = None) -> None:
        self.path_policy = path_policy or PathPolicy()
        self.queues = MutationQueueManager()
        self.audit = AuditLogger()
        self.registry = TargetRegistry()
        self.preview = PreviewManager(self.registry)
        self.history = TaskHistoryStore()
        self.workflows = WorkflowEngine(self.registry, self.history)
        self.adapters: dict[AppName, Any] = {
            AppName.WORD: WordAdapter(),
            AppName.EXCEL: ExcelAdapter(),
            AppName.POWERPOINT: PowerPointAdapter(),
            AppName.WRITER: WriterAdapter(),
            AppName.CALC: CalcAdapter(),
            AppName.IMPRESS: ImpressAdapter(),
        }

    def _adapter_for(self, app: AppName) -> Any:
        return self.adapters[app]

    def _resolve_bound(self, target_id: str) -> tuple[Any, TargetInfo, str]:
        bound = self.registry.get(target_id)
        adapter = self._adapter_for(bound.info.app)
        refreshed = adapter.validate_target(bound.info, bound.doc_key)
        bound.info = refreshed
        return adapter, refreshed, bound.doc_key

    def _check_fingerprint(self, adapter: Any, target: TargetInfo, doc_key: str, region_key: str, expected: str | None) -> None:
        if expected is None:
            return
        actual = adapter.get_region_fingerprint(target, doc_key, region_key)
        if actual != expected:
            raise OfficeOperationError(
                ErrorCode.TARGET_CHANGED,
                f"Region '{region_key}' in '{target.title}' changed since last inspection.",
                target=target,
                recovery_hint="Re-inspect the target to obtain a fresh fingerprint before retrying.",
            )

    def _run_guarded(
        self,
        tool_name: str,
        fn: Any,
        *,
        target_id: str | None = None,
        affected_area: str | None = None,
    ) -> dict[str, Any]:
        start = time.monotonic()
        app_label: str | None = None
        title_label: str | None = None
        try:
            res = fn()
            t = res.get("target") if isinstance(res, dict) else None
            if isinstance(t, dict):
                app_label = t.get("app")
                title_label = t.get("title")
            self.audit.record(
                tool=tool_name,
                app=app_label,
                target_title=title_label,
                affected_area=affected_area or (res.get("data", {}).get("affected_area") if isinstance(res, dict) else None),
                status="ok" if res.get("ok") else "error",
                duration_ms=(time.monotonic() - start) * 1000.0,
            )
            return res
        except OfficeOperationError as exc:
            if exc.target:
                app_label = exc.target.app.value
                title_label = exc.target.title
            self.audit.record(
                tool=tool_name,
                app=app_label,
                target_title=title_label,
                affected_area=affected_area,
                status="error",
                error_code=exc.code.value,
                duration_ms=(time.monotonic() - start) * 1000.0,
            )
            return exc.to_envelope()
        except Exception as exc:
            logger.exception("Unhandled error in %s", tool_name)
            self.audit.record(
                tool=tool_name,
                app=app_label,
                target_title=title_label,
                affected_area=affected_area,
                status="error",
                error_code=ErrorCode.PARTIAL_CHANGE.value,
                duration_ms=(time.monotonic() - start) * 1000.0,
            )
            return err_response(ErrorCode.PARTIAL_CHANGE, f"Unexpected {type(exc).__name__}: {exc}")

    # --- Tool Implementations ---

    def list_targets(self, params: ListTargetsInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            discovered: list[dict[str, Any]] = []
            warnings: list[str] = []
            for app_name, adapter in self.adapters.items():
                if params.app is not None and app_name != params.app:
                    continue
                if params.suite is not None and adapter.suite != params.suite:
                    continue
                if not adapter.is_installed():
                    continue
                try:
                    for info_dict, doc_key in adapter.discover_targets():
                        t_info = self.registry.register_or_update(info_dict, doc_key)
                        discovered.append(t_info.model_dump())
                except OfficeOperationError as exc:
                    warnings.append(f"{app_name.value}: {exc.code.value} — {exc.message}")
            return ok_response(data={"targets": discovered, "count": len(discovered)}, warnings=warnings)

        return self._run_guarded("list_targets", _do)

    def get_capabilities(self, params: TargetOnlyInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            _adapter, target, _key = self._resolve_bound(params.target_id)
            caps = get_app_capabilities(target.suite, target.app, target.version)
            return ok_response(target=target, data=caps)

        return self._run_guarded("get_capabilities", _do, target_id=params.target_id)

    def attach_target(self, params: TargetOnlyInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            fp = adapter.get_region_fingerprint(target, doc_key, "document")
            self.registry.set_fingerprint(target.target_id, "document", fp)
            return ok_response(target=target, data={"attached": True, "fingerprint": fp})

        return self._run_guarded("attach_target", _do, target_id=params.target_id)

    def open_document(self, params: OpenDocumentInput) -> dict[str, Any]:
        return self._open_impl(params.suite, params.app, params.path, params.headed, params.builtin_template, "open_document")

    def open_visible(self, params: OpenVisibleInput) -> dict[str, Any]:
        return self._open_impl(params.suite, params.app, params.path, params.headed, params.builtin_template, "open_visible")

    def _open_impl(
        self,
        suite: Suite,
        app: AppName,
        path: str | None,
        headed: bool,
        builtin_template: str | None,
        op_name: str,
    ) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter = self._adapter_for(app)
            if adapter.suite != suite:
                raise OfficeOperationError(ErrorCode.INVALID_RANGE, f"App '{app.value}' does not belong to suite '{suite.value}'.")
            resolved_path: str | None = None
            if path:
                resolved_path = str(self.path_policy.validate_local_path(path, must_exist=True))
            tpl_meta: dict[str, Any] | None = None
            raw_tpl = builtin_template.strip().lower() if builtin_template else ""
            if raw_tpl in ("none", "blank"):
                tpl_meta = None
            elif builtin_template:
                tpl_meta = resolve_builtin_template(builtin_template, suite=suite, app=app)
            elif resolved_path is None and app in (AppName.POWERPOINT, AppName.IMPRESS):
                tpl_meta = select_default_builtin_template(suite, app)
            if tpl_meta and resolved_path is None and (
                suite == Suite.LIBREOFFICE or tpl_meta.get("extension") in (".potx", ".dotx", ".xltx")
            ):
                resolved_path = tpl_meta["path"]
            with self.queues.serialize(f"{suite.value}:{app.value}"):
                info_dict, doc_key = adapter.open_visible(resolved_path, headed=headed)
            t_info = self.registry.register_or_update(info_dict, doc_key)
            applied_tpl: str | None = None
            if tpl_meta and suite == Suite.MICROSOFT and tpl_meta.get("extension") == ".thmx":
                with self.queues.serialize(f"{suite.value}:{app.value}"):
                    res = adapter.apply_builtin_template(t_info, doc_key, tpl_meta["path"])
                applied_tpl = res.get("applied_theme", tpl_meta["name"])
            resp_data: dict[str, Any] = {
                "opened": True,
                "headed": headed,
                "builtin_template": applied_tpl or (tpl_meta["name"] if tpl_meta else None),
            }
            if hasattr(adapter, "get_builtin_layout_info"):
                try:
                    resp_data["target_layouts_and_theme"] = adapter.get_builtin_layout_info(t_info, doc_key)
                except Exception:
                    pass
            return ok_response(target=t_info, data=resp_data)

        return self._run_guarded(op_name, _do)

    def list_builtin_templates(self, params: ListBuiltinTemplatesInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            items = discover_builtin_templates(suite=params.suite, app=params.app)[: params.limit]
            data: dict[str, Any] = {"templates": items, "total_listed": len(items)}
            if params.include_fonts:
                data["installed_fonts"] = discover_installed_fonts(limit=params.limit)
            target_info: TargetInfo | None = None
            if params.target_id:
                adapter, target_info, doc_key = self._resolve_bound(params.target_id)
                if hasattr(adapter, "get_builtin_layout_info"):
                    data["target_layouts_and_theme"] = adapter.get_builtin_layout_info(target_info, doc_key)
            return ok_response(target=target_info, data=data)

        return self._run_guarded("list_builtin_templates", _do, target_id=params.target_id)

    def apply_builtin_template(self, params: ApplyBuiltinTemplateInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            if not hasattr(adapter, "apply_builtin_template"):
                raise OfficeOperationError(
                    ErrorCode.UNSUPPORTED_CAPABILITY,
                    f"apply_builtin_template is not supported on {target.suite.value} {target.app.value}; pass builtin_template to open_document instead.",
                    target=target,
                )
            tpl = resolve_builtin_template(params.template_name, suite=target.suite, app=target.app)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                data = adapter.apply_builtin_template(target, doc_key, tpl["path"])
            return ok_response(target=target, data=data)

        return self._run_guarded("apply_builtin_template", _do, target_id=params.target_id)

    def inspect_dialog(self, params: TargetOnlyInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            bound = self.registry.get(params.target_id)
            target = bound.info
            if not target.headed or not target.process_id:
                return ok_response(target=target, data={"blocking_dialog": None, "note": "Headless session has no desktop UI dialogs."})
            dlg = inspect_blocking_dialog_details(target.process_id)
            return ok_response(target=target, data={"blocking_dialog": dlg})

        return self._run_guarded("inspect_dialog", _do, target_id=params.target_id)

    def inspect_target(self, params: InspectTargetInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            data = adapter.inspect_target(target, doc_key, params.scope, params.limit, params.offset)
            if "fingerprint" in data:
                self.registry.set_fingerprint(target.target_id, params.scope, data["fingerprint"])
            return ok_response(target=target, data=data)

        return self._run_guarded("inspect_target", _do, target_id=params.target_id, affected_area=params.scope)

    def save_target(self, params: TargetOnlyInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                updated = adapter.save_target(target, doc_key)
            self.registry.get(params.target_id).info = updated
            return ok_response(target=updated, data={"saved": True})

        return self._run_guarded("save_target", _do, target_id=params.target_id)

    def save_as(self, params: SavePathInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            dest = str(self.path_policy.validate_local_path(params.destination, check_overwrite=True, overwrite=params.overwrite))
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                updated, new_doc_key = adapter.save_as(target, doc_key, dest)
            self.registry.update_bound(params.target_id, updated, new_doc_key)
            return ok_response(target=updated, data={"saved_as": dest})

        return self._run_guarded("save_as", _do, target_id=params.target_id)

    def export_pdf(self, params: SavePathInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            dest = str(self.path_policy.validate_local_path(params.destination, check_overwrite=True, overwrite=params.overwrite))
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                data = adapter.export_pdf(target, doc_key, dest)
            return ok_response(target=target, data=data)

        return self._run_guarded("export_pdf", _do, target_id=params.target_id)

    def undo_last(self, params: TargetOnlyInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                data = adapter.undo_last(target, doc_key)
            return ok_response(target=target, data=data)

        return self._run_guarded("undo_last", _do, target_id=params.target_id)

    def close_target(self, params: CloseTargetInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(params.target_id)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                data = adapter.close_target(target, doc_key, params.save_changes, params.discard_unsaved)
            self.registry.remove(params.target_id)
            return ok_response(target=target, data=data)

        return self._run_guarded("close_target", _do, target_id=params.target_id)

    # --- Word / Writer ---

    def _call_app_method(self, tool_name: str, target_id: str, allowed_apps: tuple[AppName, ...], method: str, region_key: str, expected_fp: str | None = None, **kwargs: Any) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(target_id)
            if target.app not in allowed_apps:
                raise OfficeOperationError(ErrorCode.UNSUPPORTED_CAPABILITY, f"Tool '{tool_name}' is not supported for '{target.app.value}'.", target=target)
            if not hasattr(adapter, method):
                raise OfficeOperationError(ErrorCode.UNSUPPORTED_CAPABILITY, f"'{tool_name}' is not implemented for '{target.app.value}'.", target=target)
            self._check_fingerprint(adapter, target, doc_key, region_key, expected_fp)
            with self.queues.serialize(f"{target.suite.value}:{target.app.value}"):
                data = getattr(adapter, method)(target, doc_key, **kwargs)
            refreshed = adapter.validate_target(target, doc_key)
            self.registry.get(target_id).info = refreshed
            return ok_response(target=refreshed, data=data)

        return self._run_guarded(tool_name, _do, target_id=target_id, affected_area=region_key)

    def replace_text(self, p: ReplaceTextInput) -> dict[str, Any]:
        rk = f"paragraph:{p.paragraph_index}" if p.paragraph_index is not None else p.scope
        return self._call_app_method(
            "replace_text",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "replace_text",
            rk,
            p.expected_fingerprint,
            find=p.find,
            replacement=p.replacement,
            scope=p.scope,
            paragraph_index=p.paragraph_index,
            expected_matches=p.expected_matches,
            replace_all=p.replace_all,
        )

    def insert_text(self, p: InsertTextInput) -> dict[str, Any]:
        return self._call_app_method(
            "insert_text",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "insert_text",
            p.anchor,
            p.expected_fingerprint,
            anchor=p.anchor,
            text=p.text,
            paragraph_index=p.paragraph_index,
            heading_text=p.heading_text,
            style=p.style,
            list_type=p.list_type,
            page_break_before=p.page_break_before,
            hyperlink_url=p.hyperlink_url,
            refresh_fields=p.refresh_fields,
        )

    def format_text(self, p: FormatTextInput) -> dict[str, Any]:
        rk = f"paragraph:{p.paragraph_index}" if p.paragraph_index is not None else p.scope
        return self._call_app_method(
            "format_text",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "format_text",
            rk,
            p.expected_fingerprint,
            scope=p.scope,
            paragraph_index=p.paragraph_index,
            match_text=p.match_text,
            bold=p.bold,
            italic=p.italic,
            color_hex=p.color_hex,
            font_name=p.font_name,
            font_size=p.font_size,
            heading_style=p.heading_style,
        )

    def insert_table(self, p: InsertTableInput) -> dict[str, Any]:
        return self._call_app_method(
            "insert_table",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "insert_table",
            p.anchor,
            p.expected_fingerprint,
            anchor=p.anchor,
            paragraph_index=p.paragraph_index,
            rows=p.rows,
            columns=p.columns,
            data=p.data,
        )

    def edit_table(self, p: EditTableInput) -> dict[str, Any]:
        return self._call_app_method(
            "edit_table",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "edit_table",
            f"table:{p.table_index}",
            None,
            table_index=p.table_index,
            operation=p.operation,
            row_data=p.row_data,
            repeat_header_row=p.repeat_header_row,
        )

    _SYNTHETIC_IMAGE_MARKERS = ("ai_generated", "dalle", "midjourney", "imagen", "nano_banana")

    def _validate_user_image_path(self, local_path: str) -> str:
        resolved = self.path_policy.validate_local_path(local_path, must_exist=True)
        stem_low = resolved.stem.lower()
        if any(marker in stem_low for marker in self._SYNTHETIC_IMAGE_MARKERS):
            raise OfficeOperationError(
                ErrorCode.UNSUPPORTED_CAPABILITY,
                f"Refusing synthetic/AI-generated image '{resolved.name}'.",
                recovery_hint="Use inbuilt PowerPoint/Impress templates (list_builtin_templates, manage_slide layout=...) and native charts (insert_slide_chart / create_chart) instead.",
            )
        return str(resolved)

    def insert_image(self, p: InsertImageInput) -> dict[str, Any]:
        resolved = self._validate_user_image_path(p.local_path)
        return self._call_app_method(
            "insert_image",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "insert_image",
            p.anchor,
            None,
            anchor=p.anchor,
            paragraph_index=p.paragraph_index,
            local_path=resolved,
            width_pt=p.width_pt,
            height_pt=p.height_pt,
            alt_text=p.alt_text,
        )

    def set_page_layout(self, p: SetPageLayoutInput) -> dict[str, Any]:
        return self._call_app_method(
            "set_page_layout",
            p.target_id,
            (AppName.WORD, AppName.WRITER),
            "set_page_layout",
            "page_setup",
            None,
            orientation=p.orientation,
            margin_top_pt=p.margin_top_pt,
            margin_bottom_pt=p.margin_bottom_pt,
            margin_left_pt=p.margin_left_pt,
            margin_right_pt=p.margin_right_pt,
            header_text=p.header_text,
            footer_text=p.footer_text,
        )

    # --- Excel / Calc ---

    def read_range(self, p: ReadRangeInput) -> dict[str, Any]:
        rk = f"{p.sheet}!{p.range}"
        res = self._call_app_method(
            "read_range",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "read_range",
            rk,
            None,
            sheet=p.sheet,
            a1_range=p.range,
            include_formulas=p.include_formulas,
            include_formats=p.include_formats,
        )
        if res.get("ok") and "fingerprint" in res.get("data", {}):
            self.registry.set_fingerprint(p.target_id, rk, res["data"]["fingerprint"])
        return res

    def write_range(self, p: WriteRangeInput) -> dict[str, Any]:
        rk = f"{p.sheet}!{p.range}"
        return self._call_app_method(
            "write_range",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "write_range",
            rk,
            p.expected_fingerprint,
            sheet=p.sheet,
            a1_range=p.range,
            values=p.values,
            value_mode=p.value_mode,
        )

    def format_range(self, p: FormatRangeInput) -> dict[str, Any]:
        rk = f"{p.sheet}!{p.range}"
        return self._call_app_method(
            "format_range",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "format_range",
            rk,
            None,
            sheet=p.sheet,
            a1_range=p.range,
            bold=p.bold,
            italic=p.italic,
            font_size=p.font_size,
            fill_hex=p.fill_hex,
            font_color_hex=p.font_color_hex,
            number_format=p.number_format,
            wrap_text=p.wrap_text,
            autofit=p.autofit,
        )

    def manage_sheet(self, p: ManageSheetInput) -> dict[str, Any]:
        return self._call_app_method(
            "manage_sheet",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "manage_sheet",
            p.sheet,
            None,
            operation=p.operation,
            sheet=p.sheet,
            new_name=p.new_name,
            freeze_cell=p.freeze_cell,
        )

    def sort_filter_range(self, p: SortFilterRangeInput) -> dict[str, Any]:
        rk = f"{p.sheet}!{p.range}"
        return self._call_app_method(
            "sort_filter_range",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "sort_filter_range",
            rk,
            None,
            sheet=p.sheet,
            a1_range=p.range,
            sort_column=p.sort_column,
            ascending=p.ascending,
            has_header=p.has_header,
            filter_column=p.filter_column,
            filter_criteria=p.filter_criteria,
            clear_filter=p.clear_filter,
        )

    def create_chart(self, p: CreateChartInput) -> dict[str, Any]:
        return self._call_app_method(
            "create_chart",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "create_chart",
            f"{p.sheet}!{p.source_range}",
            None,
            sheet=p.sheet,
            source_range=p.source_range,
            chart_type=p.chart_type,
            title=p.title,
            destination_cell=p.destination_cell,
        )

    def recalculate(self, p: RecalculateInput) -> dict[str, Any]:
        return self._call_app_method(
            "recalculate",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "recalculate",
            p.sheet or "workbook",
            None,
            sheet=p.sheet,
        )

    # --- PowerPoint / Impress ---

    def list_slides(self, p: ListSlidesInput) -> dict[str, Any]:
        return self._call_app_method(
            "list_slides",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "list_slides",
            "slides",
            None,
            limit=p.limit,
            offset=p.offset,
        )

    def manage_slide(self, p: ManageSlideInput) -> dict[str, Any]:
        return self._call_app_method(
            "manage_slide",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "manage_slide",
            "slides",
            None,
            operation=p.operation,
            slide_id=p.slide_id,
            position=p.position,
            layout=p.layout,
            title=p.title,
            speaker_notes=p.speaker_notes,
        )

    def edit_slide_text(self, p: EditSlideTextInput) -> dict[str, Any]:
        return self._call_app_method(
            "edit_slide_text",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "edit_slide_text",
            f"slide:{p.slide_id}",
            p.expected_fingerprint,
            slide_id=p.slide_id,
            shape_id=p.shape_id,
            text=p.text,
            mode=p.mode,
        )

    def format_shape(self, p: FormatShapeInput) -> dict[str, Any]:
        return self._call_app_method(
            "format_shape",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "format_shape",
            f"slide:{p.slide_id}",
            None,
            slide_id=p.slide_id,
            shape_id=p.shape_id,
            bold=p.bold,
            font_size=p.font_size,
            fill_hex=p.fill_hex,
            font_color_hex=p.font_color_hex,
            left_pt=p.left_pt,
            top_pt=p.top_pt,
            width_pt=p.width_pt,
            height_pt=p.height_pt,
        )

    def insert_slide_image(self, p: InsertSlideImageInput) -> dict[str, Any]:
        resolved = self._validate_user_image_path(p.local_path)
        return self._call_app_method(
            "insert_slide_image",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "insert_slide_image",
            f"slide:{p.slide_id}",
            None,
            slide_id=p.slide_id,
            local_path=resolved,
            left_pt=p.left_pt,
            top_pt=p.top_pt,
            width_pt=p.width_pt,
            height_pt=p.height_pt,
        )

    def insert_slide_shape(self, p: InsertSlideShapeInput) -> dict[str, Any]:
        return self._call_app_method(
            "insert_slide_shape",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "insert_slide_shape",
            f"slide:{p.slide_id}",
            None,
            slide_id=p.slide_id,
            shape_type=p.shape_type,
            left_pt=p.left_pt,
            top_pt=p.top_pt,
            width_pt=p.width_pt,
            height_pt=p.height_pt,
            text=p.text,
        )

    def insert_slide_chart(self, p: InsertSlideChartInput) -> dict[str, Any]:
        return self._call_app_method(
            "insert_slide_chart",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "insert_slide_chart",
            f"slide:{p.slide_id}",
            None,
            slide_id=p.slide_id,
            chart_type=p.chart_type,
            categories=p.categories,
            series_name=p.series_name,
            values=p.values,
            title=p.title,
            left_pt=p.left_pt,
            top_pt=p.top_pt,
            width_pt=p.width_pt,
            height_pt=p.height_pt,
        )

    def summarize_range(self, p: SummarizeRangeInput) -> dict[str, Any]:
        return self._call_app_method(
            "summarize_range",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "summarize_range",
            f"{p.sheet}!{p.range or 'UsedRange'}",
            None,
            sheet=p.sheet,
            a1_range=p.range,
            group_by_column=p.group_by_column,
            value_column=p.value_column,
            chunk_rows=p.chunk_rows,
        )

    def manage_comments_and_changes(self, p: ManageCommentsInput) -> dict[str, Any]:
        return self._call_app_method(
            "manage_comments_and_changes",
            p.target_id,
            (AppName.WORD, AppName.WRITER, AppName.EXCEL, AppName.CALC),
            "manage_comments_and_changes",
            p.sheet or (f"paragraph:{p.paragraph_index}" if p.paragraph_index is not None else "document"),
            None,
            operation=p.operation,
            text=p.text,
            paragraph_index=p.paragraph_index,
            revision_index=p.revision_index,
            sheet=p.sheet,
            cell=p.cell,
            track_changes_enabled=p.track_changes_enabled,
        )

    def add_conditional_formatting(self, p: ConditionalFormatInput) -> dict[str, Any]:
        return self._call_app_method(
            "add_conditional_formatting",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "add_conditional_formatting",
            f"{p.sheet}!{p.range}",
            None,
            sheet=p.sheet,
            a1_range=p.range,
            rule_type=p.rule_type,
            value1=p.value1,
            value2=p.value2,
            fill_hex=p.fill_hex,
            font_color_hex=p.font_color_hex,
        )

    def create_pivot_table(self, p: CreatePivotTableInput) -> dict[str, Any]:
        return self._call_app_method(
            "create_pivot_table",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "create_pivot_table",
            f"{p.dest_sheet}!{p.dest_cell}",
            None,
            source_sheet=p.source_sheet,
            source_range=p.source_range,
            dest_sheet=p.dest_sheet,
            dest_cell=p.dest_cell,
            row_fields=p.row_fields,
            data_field=p.data_field,
            agg_func=p.agg_func,
            table_name=p.table_name,
        )

    def set_slide_effects(self, p: SlideEffectsInput) -> dict[str, Any]:
        return self._call_app_method(
            "set_slide_effects",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "set_slide_effects",
            f"slide:{p.slide_id}",
            None,
            slide_id=p.slide_id,
            transition=p.transition,
            duration_sec=p.duration_sec,
            shape_id=p.shape_id,
            entrance_animation=p.entrance_animation,
        )

    def audit_slide_visuals(self, p: AuditSlideVisualsInput) -> dict[str, Any]:
        # Validate output_dir by checking a synthetic child inside it against PathPolicy
        probe = self.path_policy.validate_local_path(str(Path(p.output_dir) / "probe.png"))
        return self._call_app_method(
            "audit_slide_visuals",
            p.target_id,
            (AppName.POWERPOINT, AppName.IMPRESS),
            "audit_slide_visuals",
            f"slide:{p.slide_id}" if p.slide_id is not None else "slides",
            None,
            slide_id=p.slide_id,
            output_dir=str(probe.parent),
        )

    def inspect_template_slots(self, p: InspectTemplateSlotsInput) -> dict[str, Any]:
        return self._call_app_method(
            "inspect_template_slots",
            p.target_id,
            (AppName.WORD, AppName.EXCEL, AppName.POWERPOINT, AppName.WRITER, AppName.CALC, AppName.IMPRESS),
            "inspect_template_slots",
            "template_slots",
            None,
        )

    def fill_template(self, p: FillTemplateInput) -> dict[str, Any]:
        return self._call_app_method(
            "fill_template",
            p.target_id,
            (AppName.WORD, AppName.EXCEL, AppName.POWERPOINT, AppName.WRITER, AppName.CALC, AppName.IMPRESS),
            "fill_template",
            "document",
            p.expected_fingerprint,
            values=p.values,
            preserve_unmatched=p.preserve_unmatched,
        )

    def audit_workbook(self, p: AuditWorkbookInput) -> dict[str, Any]:
        return self._call_app_method(
            "audit_workbook",
            p.target_id,
            (AppName.EXCEL, AppName.CALC),
            "audit_workbook",
            p.sheet or "workbook",
            None,
            sheet=p.sheet,
        )

    def audit_page_layout(self, p: AuditPageLayoutInput) -> dict[str, Any]:
        probe = self.path_policy.validate_local_path(str(Path(p.output_dir) / "probe.png"))
        return self._call_app_method(
            "audit_page_layout",
            p.target_id,
            (AppName.WORD, AppName.WRITER, AppName.EXCEL, AppName.CALC),
            "audit_page_layout",
            "page_layout",
            None,
            output_dir=str(probe.parent),
            max_pages=p.max_pages,
        )

    # --- Preview, Compatibility, Workflows & History ---

    def _dispatch_by_name(self, tool_name: str, raw_args: dict[str, Any]) -> dict[str, Any]:
        dispatch_map = {
            "inspect_target": (InspectTargetInput, self.inspect_target),
            "replace_text": (ReplaceTextInput, self.replace_text),
            "insert_text": (InsertTextInput, self.insert_text),
            "format_text": (FormatTextInput, self.format_text),
            "insert_table": (InsertTableInput, self.insert_table),
            "edit_table": (EditTableInput, self.edit_table),
            "insert_image": (InsertImageInput, self.insert_image),
            "set_page_layout": (SetPageLayoutInput, self.set_page_layout),
            "read_range": (ReadRangeInput, self.read_range),
            "write_range": (WriteRangeInput, self.write_range),
            "format_range": (FormatRangeInput, self.format_range),
            "manage_sheet": (ManageSheetInput, self.manage_sheet),
            "sort_filter_range": (SortFilterRangeInput, self.sort_filter_range),
            "create_chart": (CreateChartInput, self.create_chart),
            "recalculate": (RecalculateInput, self.recalculate),
            "list_slides": (ListSlidesInput, self.list_slides),
            "manage_slide": (ManageSlideInput, self.manage_slide),
            "edit_slide_text": (EditSlideTextInput, self.edit_slide_text),
            "format_shape": (FormatShapeInput, self.format_shape),
            "insert_slide_image": (InsertSlideImageInput, self.insert_slide_image),
            "insert_slide_shape": (InsertSlideShapeInput, self.insert_slide_shape),
            "insert_slide_chart": (InsertSlideChartInput, self.insert_slide_chart),
            "summarize_range": (SummarizeRangeInput, self.summarize_range),
            "manage_comments_and_changes": (ManageCommentsInput, self.manage_comments_and_changes),
            "add_conditional_formatting": (ConditionalFormatInput, self.add_conditional_formatting),
            "create_pivot_table": (CreatePivotTableInput, self.create_pivot_table),
            "set_slide_effects": (SlideEffectsInput, self.set_slide_effects),
            "audit_slide_visuals": (AuditSlideVisualsInput, self.audit_slide_visuals),
            "inspect_template_slots": (InspectTemplateSlotsInput, self.inspect_template_slots),
            "fill_template": (FillTemplateInput, self.fill_template),
            "audit_workbook": (AuditWorkbookInput, self.audit_workbook),
            "audit_page_layout": (AuditPageLayoutInput, self.audit_page_layout),
            "save_target": (TargetOnlyInput, self.save_target),
            "undo_last": (TargetOnlyInput, self.undo_last),
        }
        if tool_name not in dispatch_map:
            return err_response(ErrorCode.UNSUPPORTED_CAPABILITY, f"Tool '{tool_name}' cannot be invoked dynamically.")
        model_cls, handler = dispatch_map[tool_name]
        validated = model_cls(**raw_args)
        return handler(validated)

    def prepare_changes(self, p: PrepareChangesInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            adapter, target, doc_key = self._resolve_bound(p.target_id)
            cs = self.preview.prepare(
                target=target,
                doc_key=doc_key,
                adapter=adapter,
                operations=p.operations,
                include_visual_preview=p.include_visual_preview,
            )
            return ok_response(
                target=target,
                data={
                    "change_set_id": cs.change_set_id,
                    "preview_kind": cs.preview_kind,
                    "baseline_fingerprint": cs.baseline_fingerprint,
                    "diff_summary": cs.diff_summary,
                    "visual_preview_note": cs.visual_preview_note,
                },
            )

        return self._run_guarded("prepare_changes", _do, target_id=p.target_id)

    def inspect_changes(self, p: ChangeSetIdInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            cs = self.preview.get(p.change_set_id)
            return ok_response(
                data={
                    "change_set_id": cs.change_set_id,
                    "target_id": cs.target_id,
                    "applied": cs.applied,
                    "preview_kind": cs.preview_kind,
                    "baseline_fingerprint": cs.baseline_fingerprint,
                    "diff_summary": cs.diff_summary,
                }
            )

        return self._run_guarded("inspect_changes", _do)

    def apply_changes(self, p: ChangeSetIdInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            cs = self.preview.get(p.change_set_id)
            adapter, _target, _doc_key = self._resolve_bound(cs.target_id)
            res = self.preview.apply(p.change_set_id, adapter=adapter, executor=self._dispatch_by_name)
            refreshed = self.registry.get(cs.target_id).info
            return ok_response(target=refreshed, data=res)

        return self._run_guarded("apply_changes", _do)

    def discard_changes(self, p: ChangeSetIdInput) -> dict[str, Any]:
        return self._run_guarded("discard_changes", lambda: ok_response(data=self.preview.discard(p.change_set_id)))

    def check_compatibility(self, p: CheckCompatibilityInput) -> dict[str, Any]:
        def _do() -> dict[str, Any]:
            _sa, src, _sk = self._resolve_bound(p.source_target_id)
            _da, dst, _dk = self._resolve_bound(p.destination_target_id)
            report = evaluate_compatibility(
                source=src,
                destination=dst,
                payload_type=p.payload_type,
                payload_metadata=p.payload_metadata,
            )
            return ok_response(data=report)

        return self._run_guarded("check_compatibility", _do)

    def run_workflow_plan(self, p: RunWorkflowPlanInput) -> dict[str, Any]:
        def _fp(tid: str, region: str) -> str | None:
            adapter, target, doc_key = self._resolve_bound(tid)
            return adapter.get_region_fingerprint(target, doc_key, region)

        return self._run_guarded(
            "run_workflow_plan",
            lambda: self.workflows.run(
                name=p.name,
                steps=p.steps,
                confirm_lossy_conversions=p.confirm_lossy_conversions,
                executor=self._dispatch_by_name,
                fingerprint_fn=_fp,
            ),
        )

    def list_task_history(self, p: ListTaskHistoryInput) -> dict[str, Any]:
        return self._run_guarded(
            "list_task_history",
            lambda: ok_response(data={"tasks": self.history.list_tasks(task_id=p.task_id, limit=p.limit)}),
        )

    def recover_task(self, p: RecoverTaskInput) -> dict[str, Any]:
        def _fp(tid: str, region: str) -> str | None:
            try:
                adapter, target, doc_key = self._resolve_bound(tid)
                return adapter.get_region_fingerprint(target, doc_key, region)
            except Exception:
                return None

        return self._run_guarded(
            "recover_task",
            lambda: ok_response(
                data=self.history.recover(
                    p.task_id,
                    operation_ids=p.operation_ids,
                    fingerprint_fn=_fp,
                    executor=self._dispatch_by_name,
                )
            ),
        )


_NATIVE_ASSET_INSTRUCTIONS = (
    "Always build documents, spreadsheets, and presentations using Microsoft Office and LibreOffice inbuilt "
    "templates/themes (call list_builtin_templates and apply_builtin_template or pass builtin_template to open_document), "
    "built-in slide master layouts (such as title_slide, title_and_content, two_content, section_header, 3_column), "
    "installed system/theme fonts, and native editable Office charts (create_chart, insert_slide_chart). "
    "NEVER generate AI images, hand-drawn fake shape banners pretending to be slide templates, fake text charts, "
    "or invented fonts. Only insert real local image files provided or approved by the user (insert_image, insert_slide_image). "
    "NEVER write tool/AI attribution or watermarks (such as 'Built with ...' or MCP branding) inside generated files."
)

mcp = MCPServer("officepilot_mcp", instructions=_NATIVE_ASSET_INSTRUCTIONS)
_service = OfficeMCPService()


def _json(data: dict[str, Any]) -> str:
    return json.dumps(data, ensure_ascii=False, default=str)


@mcp.tool(name="list_targets", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def list_targets(params: ListTargetsInput) -> str:
    """List running supported visible Office/LibreOffice applications and open documents."""
    return _json(_service.list_targets(params))


@mcp.tool(name="list_builtin_templates", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def list_builtin_templates(params: ListBuiltinTemplatesInput) -> str:
    """List inbuilt Office/LibreOffice templates, themes, slide master layouts, and installed Windows fonts."""
    return _json(_service.list_builtin_templates(params))


@mcp.tool(name="apply_builtin_template", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def apply_builtin_template(params: ApplyBuiltinTemplateInput) -> str:
    """Apply an inbuilt Office theme/template (.thmx/.potx) natively to an open presentation, document, or workbook."""
    return _json(_service.apply_builtin_template(params))


@mcp.tool(name="get_capabilities", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def get_capabilities(params: TargetOnlyInput) -> str:
    """Return exact supported and unsupported operations for a bound target_id."""
    return _json(_service.get_capabilities(params))


@mcp.tool(name="attach_target", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def attach_target(params: TargetOnlyInput) -> str:
    """Bind to a visible document target_id and compute its baseline fingerprint."""
    return _json(_service.attach_target(params))


@mcp.tool(name="open_document", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def open_document(params: OpenDocumentInput) -> str:
    """Open a local file or create a new document headless by default (pass headed=true for visible desktop). New decks automatically load an inbuilt PowerPoint/Impress template and return its slide layouts."""
    return _json(_service.open_document(params))


@mcp.tool(name="open_visible", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def open_visible(params: OpenVisibleInput) -> str:
    """Open an allowed local file or new document visibly (or pass headed=false for headless). New decks automatically load an inbuilt PowerPoint/Impress template and return its slide layouts."""
    return _json(_service.open_visible(params))


@mcp.tool(name="inspect_dialog", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def inspect_dialog(params: TargetOnlyInput) -> str:
    """Inspect any blocking modal dialog title, prompt text, and buttons via UIA without clicking anything."""
    return _json(_service.inspect_dialog(params))


@mcp.tool(name="inspect_target", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def inspect_target(params: InspectTargetInput) -> str:
    """Read bounded structured content and selection context from a bound target."""
    return _json(_service.inspect_target(params))


@mcp.tool(name="save_target", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def save_target(params: TargetOnlyInput) -> str:
    """Save the bound document in place."""
    return _json(_service.save_target(params))


@mcp.tool(name="save_as", annotations={"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": False})
def save_as(params: SavePathInput) -> str:
    """Save the bound document to a permitted local destination path (requires overwrite=true to replace)."""
    return _json(_service.save_as(params))


@mcp.tool(name="export_pdf", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def export_pdf(params: SavePathInput) -> str:
    """Export the bound document to a permitted local PDF path without replacing the editable document."""
    return _json(_service.export_pdf(params))


@mcp.tool(name="undo_last", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def undo_last(params: TargetOnlyInput) -> str:
    """Best-effort undo of the last server edit when safely supported; otherwise returns UNDO_UNAVAILABLE."""
    return _json(_service.undo_last(params))


@mcp.tool(name="close_target", annotations={"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": False})
def close_target(params: CloseTargetInput) -> str:
    """Close a bound document safely (refuses dirty close without save_changes or discard_unsaved)."""
    return _json(_service.close_target(params))


@mcp.tool(name="replace_text", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def replace_text(params: ReplaceTextInput) -> str:
    """Replace exact text in a Word or Writer document with match-count and fingerprint guards."""
    return _json(_service.replace_text(params))


@mcp.tool(name="insert_text", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_text(params: InsertTextInput) -> str:
    """Insert text (and optional hyperlinks or TOC/field refreshes) at an explicit anchor in Word or Writer."""
    return _json(_service.insert_text(params))


@mcp.tool(name="format_text", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def format_text(params: FormatTextInput) -> str:
    """Format text or apply heading styles in a bounded Word or Writer range."""
    return _json(_service.format_text(params))


@mcp.tool(name="insert_table", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_table(params: InsertTableInput) -> str:
    """Insert a table at an explicit anchor in Word or Writer."""
    return _json(_service.insert_table(params))


@mcp.tool(name="insert_image", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_image(params: InsertImageInput) -> str:
    """Insert an existing user-provided local photo/logo into Word or Writer (never use for AI-generated charts or graphics)."""
    return _json(_service.insert_image(params))


@mcp.tool(name="set_page_layout", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def set_page_layout(params: SetPageLayoutInput) -> str:
    """Set page orientation, margins, and primary header/footer text in Word or Writer."""
    return _json(_service.set_page_layout(params))


@mcp.tool(name="read_range", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def read_range(params: ReadRangeInput) -> str:
    """Read bounded cell values, displayed text, formulas, and formats from Excel or Calc."""
    return _json(_service.read_range(params))


@mcp.tool(name="write_range", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def write_range(params: WriteRangeInput) -> str:
    """Write literal values or formulas to a bounded Excel or Calc range."""
    return _json(_service.write_range(params))


@mcp.tool(name="format_range", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def format_range(params: FormatRangeInput) -> str:
    """Apply number formatting, font styles, fills, wrapping, or AutoFit to an Excel or Calc range (with snapshot undo on Excel)."""
    return _json(_service.format_range(params))


@mcp.tool(name="manage_sheet", annotations={"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": False})
def manage_sheet(params: ManageSheetInput) -> str:
    """List, add, rename, delete, or freeze/unfreeze panes on worksheets in Excel or Calc."""
    return _json(_service.manage_sheet(params))


@mcp.tool(name="sort_filter_range", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def sort_filter_range(params: SortFilterRangeInput) -> str:
    """Sort a bounded Excel or Calc range while preserving headers."""
    return _json(_service.sort_filter_range(params))


@mcp.tool(name="create_chart", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def create_chart(params: CreateChartInput) -> str:
    """Create a typed chart in Excel or Calc from a source range."""
    return _json(_service.create_chart(params))


@mcp.tool(name="recalculate", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def recalculate(params: RecalculateInput) -> str:
    """Recalculate formulas in Excel or Calc and report formula errors."""
    return _json(_service.recalculate(params))


@mcp.tool(name="list_slides", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def list_slides(params: ListSlidesInput) -> str:
    """List slides with stable slide_id, position, titles, and shapes in PowerPoint or Impress."""
    return _json(_service.list_slides(params))


@mcp.tool(name="manage_slide", annotations={"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": False})
def manage_slide(params: ManageSlideInput) -> str:
    """Add (using inbuilt template CustomLayouts via layout='title_slide'|'title_and_content'|'two_content'|...), duplicate, reorder, or delete slides by stable slide_id."""
    return _json(_service.manage_slide(params))


@mcp.tool(name="edit_slide_text", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def edit_slide_text(params: EditSlideTextInput) -> str:
    """Replace or append text in a specific slide shape."""
    return _json(_service.edit_slide_text(params))


@mcp.tool(name="format_shape", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def format_shape(params: FormatShapeInput) -> str:
    """Format fill, text properties, or bounding-box coordinates/size of a specific slide shape."""
    return _json(_service.format_shape(params))


@mcp.tool(name="insert_slide_image", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_slide_image(params: InsertSlideImageInput) -> str:
    """Insert an existing user-provided local photo/logo onto a slide (never insert AI-generated images, fake slide backgrounds, or matplotlib/Pillow charts—use inbuilt templates and insert_slide_chart)."""
    return _json(_service.insert_slide_image(params))


@mcp.tool(name="insert_slide_shape", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_slide_shape(params: InsertSlideShapeInput) -> str:
    """Insert a typed shape or textbox onto a slide (prefer editing inbuilt template layout placeholders via manage_slide + edit_slide_text rather than hand-drawing slide backgrounds)."""
    return _json(_service.insert_slide_shape(params))


@mcp.tool(name="edit_table", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def edit_table(params: EditTableInput) -> str:
    """Add a row to an existing Word or Writer table while preserving table styles and optional repeat headers."""
    return _json(_service.edit_table(params))


@mcp.tool(name="insert_slide_chart", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def insert_slide_chart(params: InsertSlideChartInput) -> str:
    """Insert an editable native chart onto a PowerPoint slide."""
    return _json(_service.insert_slide_chart(params))


@mcp.tool(name="summarize_range", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def summarize_range(params: SummarizeRangeInput) -> str:
    """Summarize large Excel or Calc sheets (>5,000 cells) via automatic bounded chunked reads."""
    return _json(_service.summarize_range(params))


@mcp.tool(name="manage_comments_and_changes", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def manage_comments_and_changes(params: ManageCommentsInput) -> str:
    """List/add comments, toggle Track Changes, or accept/reject revisions in Word, Writer, Excel, or Calc."""
    return _json(_service.manage_comments_and_changes(params))


@mcp.tool(name="add_conditional_formatting", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def add_conditional_formatting(params: ConditionalFormatInput) -> str:
    """Add conditional formatting rules (greater_than, less_than, between, color_scale, data_bar) in Excel or Calc."""
    return _json(_service.add_conditional_formatting(params))


@mcp.tool(name="create_pivot_table", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def create_pivot_table(params: CreatePivotTableInput) -> str:
    """Create a PivotTable in Excel from a bounded source range."""
    return _json(_service.create_pivot_table(params))


@mcp.tool(name="set_slide_effects", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def set_slide_effects(params: SlideEffectsInput) -> str:
    """Configure slide transitions and shape entrance animations in PowerPoint."""
    return _json(_service.set_slide_effects(params))


@mcp.tool(name="audit_slide_visuals", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def audit_slide_visuals(params: AuditSlideVisualsInput) -> str:
    """Export rendered slide PNGs into a permitted folder and inspect contrast, clipping, overlaps, and auto-fix coordinates."""
    return _json(_service.audit_slide_visuals(params))


@mcp.tool(name="inspect_template_slots", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def inspect_template_slots(params: InspectTemplateSlotsInput) -> str:
    """Discover {{slot}} placeholders, Word ContentControls, and Excel/Calc NamedRanges in an open document."""
    return _json(_service.inspect_template_slots(params))


@mcp.tool(name="fill_template", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def fill_template(params: FillTemplateInput) -> str:
    """Fill {{slot}} placeholders, ContentControls, and scalar NamedRanges while preserving template styling and formulas."""
    return _json(_service.fill_template(params))


@mcp.tool(name="audit_workbook", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def audit_workbook(params: AuditWorkbookInput) -> str:
    """Audit Excel or Calc sheets for formula errors, narrow ### clipping, missing headers, and hardcoded formula-column overrides."""
    return _json(_service.audit_workbook(params))


@mcp.tool(name="audit_page_layout", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def audit_page_layout(params: AuditPageLayoutInput) -> str:
    """Export rendered PDF pages to PNGs and detect overflowing Word tables, Excel page splits, or blank/low-contrast pages."""
    return _json(_service.audit_page_layout(params))


@mcp.tool(name="prepare_changes", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def prepare_changes(params: PrepareChangesInput) -> str:
    """Preview proposed mutations without modifying the open document; returns a state-bound change_set_id."""
    return _json(_service.prepare_changes(params))


@mcp.tool(name="inspect_changes", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def inspect_changes(params: ChangeSetIdInput) -> str:
    """Inspect a previously prepared change_set_id."""
    return _json(_service.inspect_changes(params))


@mcp.tool(name="apply_changes", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def apply_changes(params: ChangeSetIdInput) -> str:
    """Apply a prepared change set after revalidating document state, then read back to verify."""
    return _json(_service.apply_changes(params))


@mcp.tool(name="discard_changes", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def discard_changes(params: ChangeSetIdInput) -> str:
    """Discard a prepared change set without touching the document."""
    return _json(_service.discard_changes(params))


@mcp.tool(name="check_compatibility", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def check_compatibility(params: CheckCompatibilityInput) -> str:
    """Check cross-suite transfer fidelity and flag unsupported or lossy transformations before editing."""
    return _json(_service.check_compatibility(params))


@mcp.tool(name="run_workflow_plan", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def run_workflow_plan(params: RunWorkflowPlanInput) -> str:
    """Execute a multi-step cross-app or cross-suite workflow with freshness checks and task history."""
    return _json(_service.run_workflow_plan(params))


@mcp.tool(name="list_task_history", annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def list_task_history(params: ListTaskHistoryInput) -> str:
    """List recorded logical multi-app tasks, operations, verification statuses, and recovery options."""
    return _json(_service.list_task_history(params))


@mcp.tool(name="recover_task", annotations={"readOnlyHint": False, "destructiveHint": False, "idempotentHint": False, "openWorldHint": False})
def recover_task(params: RecoverTaskInput) -> str:
    """Safely recover supported earlier operations of a task without overwriting manual edits."""
    return _json(_service.recover_task(params))


@mcp.prompt(
    name="exec_weekly_report",
    description="Create a coordinated weekly status memo and executive slide deck from an open Excel or Calc workbook.",
)
def prompt_exec_weekly_report(workbook_path: str, output_dir: str = "") -> str:
    preview_dir = output_dir or r"Documents\previews"
    return (
        f"1. Inspect or open '{workbook_path}' (headless by default unless visible editing is requested) and run summarize_range + audit_workbook.\n"
        "2. Draft a concise Word/Writer summary using list_builtin_templates / inbuilt styles, populate metrics with run_workflow_plan, and run audit_page_layout.\n"
        f"3. Build a presentation using inbuilt .thmx themes and native charts (insert_slide_chart), then run audit_slide_visuals into '{preview_dir}' and fix any suggested_fixes via format_shape."
    )


@mcp.prompt(
    name="financial_model_audit",
    description="Audit an open Excel or Calc financial model for broken formulas, hardcoded overrides, and ### column truncation.",
)
def prompt_financial_model_audit(target_id: str) -> str:
    return (
        f"Run audit_workbook(target_id='{target_id}') and inspect every issue:\n"
        "- Report formula_error, hardcoded_in_formula_column, missing_header, and narrow_column_clipping items.\n"
        "- Run format_range(..., autofit=True) cleanly on affected ranges and freeze_panes on header rows if requested."
    )


@mcp.prompt(
    name="fill_company_template",
    description="Inspect {{slots}}, Word ContentControls, or NamedRanges in a branded template and fill them without disturbing layout.",
)
def prompt_fill_company_template(target_id: str) -> str:
    return (
        f"1. Call inspect_template_slots(target_id='{target_id}') to list all slots and current values.\n"
        "2. Confirm any missing fields with the user, then apply fill_template with preserve_unmatched=True.\n"
        "3. Run audit_page_layout (Word/Writer/Excel/Calc) or audit_slide_visuals (PowerPoint/Impress) to verify zero overflow or clipping."
    )


@mcp.prompt(
    name="deck_restyler_and_audit",
    description="Apply a built-in Office theme (.thmx) to a presentation and automatically fix out-of-bounds or overlapping shapes.",
)
def prompt_deck_restyler_and_audit(target_id: str, theme_name: str = "Ion Boardroom") -> str:
    return (
        f"1. Call list_builtin_templates(target_id='{target_id}') and apply_builtin_template(target_id='{target_id}', template_name='{theme_name}').\n"
        "2. Run audit_slide_visuals on all slides.\n"
        "3. For every item in suggested_fixes, apply format_shape with the recommended left_pt/top_pt/width_pt/height_pt coordinates and re-run audit_slide_visuals to verify clean layout."
    )


@mcp.prompt(
    name="cross_suite_transfer",
    description="Transfer live tables, summaries, and charts across Microsoft Office and LibreOffice with compatibility and recovery guards.",
)
def prompt_cross_suite_transfer() -> str:
    return (
        "1. Call list_targets() to bind source and destination documents.\n"
        "2. Call check_compatibility before copying formulas, tables, or charts across Microsoft and LibreOffice.\n"
        "3. Execute dependent steps via run_workflow_plan with source_region freshness verification, and inspect recover_task if any step fails."
    )


@mcp.resource(
    "officepilot://capabilities",
    mime_type="application/json",
    description="Full capability matrix across Word, Excel, PowerPoint, Writer, Calc, and Impress.",
)
def resource_capabilities() -> str:
    matrix = {
        suite.value: {
            app.value: get_app_capabilities(suite, app)
            for app in (
                (AppName.WORD, AppName.EXCEL, AppName.POWERPOINT)
                if suite == Suite.MICROSOFT
                else (AppName.WRITER, AppName.CALC, AppName.IMPRESS)
            )
        }
        for suite in (Suite.MICROSOFT, Suite.LIBREOFFICE)
    }
    return json.dumps(matrix, indent=2)


@mcp.resource(
    "officepilot://safety-policy",
    mime_type="application/json",
    description="Summary of OfficePilot MCP path allowlists, target binding, undo safeguards, and local privacy boundaries.",
)
def resource_safety_policy() -> str:
    return json.dumps(
        {
            "transport": "local stdio only (LibreOffice UNO restricted to 127.0.0.1 loopback)",
            "allowed_dirs": [str(p) for p in _service.path_policy.allowed_dirs],
            "protected_view_policy": "Read-only; mutations fail with PROTECTED_VIEW until saved as an editable copy via save_as.",
            "dialog_policy": "Read-only modal inspection via inspect_dialog; never auto-clicks security or warning dialogs.",
            "undo_policy": "Uses native UndoRecord/XUndoManager or pre-mutation snapshots and refuses rollback with UNDO_UNAVAILABLE if user edits intervened.",
        },
        indent=2,
    )


def main() -> None:
    subcmd = sys.argv[1] if len(sys.argv) > 1 and sys.argv[1] in ("doctor", "init") else None
    if subcmd == "doctor":
        p_doc = argparse.ArgumentParser(prog="officepilot-mcp doctor", description="Inspect installed Office suites, LibreOffice UNO status, and allowed folders.")
        p_doc.parse_args(sys.argv[2:])
        print(json.dumps(collect_doctor_report(), indent=2))
        return
    if subcmd == "init":
        p_init = argparse.ArgumentParser(prog="officepilot-mcp init", description="Generate client MCP configuration snippet.")
        p_init.add_argument(
            "--client",
            choices=("antigravity", "claude-desktop", "claude-code", "cursor", "vscode", "codex"),
            default="antigravity",
        )
        p_init.add_argument("--allowed-dirs", default=None)
        init_args = p_init.parse_args(sys.argv[2:])
        print(json.dumps(build_client_config(init_args.client, allowed_dirs=init_args.allowed_dirs), indent=2))
        return

    parser = argparse.ArgumentParser(
        description="OfficePilot MCP local stdio server for Windows.",
        epilog="Subcommands: `officepilot-mcp doctor` (environment diagnostics), `officepilot-mcp init --client <name>` (client config generator).",
    )
    parser.add_argument("--version", action="version", version=f"officepilot-mcp {__version__}")
    parser.add_argument(
        "--allowed-dirs",
        help="Semicolon-separated permitted local folders (overrides OFFICE_MCP_ALLOWED_DIRS).",
    )
    args = parser.parse_args()
    if args.allowed_dirs:
        os.environ["OFFICE_MCP_ALLOWED_DIRS"] = args.allowed_dirs
        _service.path_policy = PathPolicy([Path(p.strip()).resolve() for p in args.allowed_dirs.split(";") if p.strip()])
    try:
        mcp.run()
    finally:
        get_lo_bridge().shutdown_headless()


if __name__ == "__main__":
    main()
