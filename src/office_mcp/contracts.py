"""Typed contracts, error codes, and Pydantic models for OfficePilot MCP."""

from __future__ import annotations

from enum import Enum
from typing import Any, Literal
from pydantic import BaseModel, ConfigDict, Field


class Suite(str, Enum):
    MICROSOFT = "microsoft"
    LIBREOFFICE = "libreoffice"


class AppName(str, Enum):
    WORD = "word"
    EXCEL = "excel"
    POWERPOINT = "powerpoint"
    WRITER = "writer"
    CALC = "calc"
    IMPRESS = "impress"


class ErrorCode(str, Enum):
    APP_NOT_INSTALLED = "APP_NOT_INSTALLED"
    APP_NOT_RUNNING = "APP_NOT_RUNNING"
    AMBIGUOUS_TARGET = "AMBIGUOUS_TARGET"
    STALE_TARGET = "STALE_TARGET"
    TARGET_CHANGED = "TARGET_CHANGED"
    READ_ONLY = "READ_ONLY"
    PROTECTED_VIEW = "PROTECTED_VIEW"
    DOCUMENT_BUSY = "DOCUMENT_BUSY"
    UNSUPPORTED_CAPABILITY = "UNSUPPORTED_CAPABILITY"
    UNDO_UNAVAILABLE = "UNDO_UNAVAILABLE"
    INVALID_RANGE = "INVALID_RANGE"
    PATH_NOT_ALLOWED = "PATH_NOT_ALLOWED"
    FILE_EXISTS = "FILE_EXISTS"
    USER_ACTION_REQUIRED = "USER_ACTION_REQUIRED"
    PARTIAL_CHANGE = "PARTIAL_CHANGE"
    TIMEOUT = "TIMEOUT"
    INTEGRATION_NOT_READY = "INTEGRATION_NOT_READY"


class StrictInput(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)


class TargetInfo(BaseModel):
    target_id: str
    suite: Suite
    app: AppName
    title: str
    path: str | None = None
    version: str = ""
    hwnd: int | None = None
    process_id: int | None = None
    read_only: bool = False
    protected_view: bool = False
    modified: bool = False
    active: bool = False
    headed: bool = True


class ErrorDetail(BaseModel):
    code: ErrorCode
    message: str
    candidates: list[TargetInfo] | None = None
    partial_changes: list[dict[str, Any]] | None = None
    recovery_hint: str | None = None


class ResponseEnvelope(BaseModel):
    ok: bool
    target: TargetInfo | None = None
    data: dict[str, Any] | None = None
    warnings: list[str] = Field(default_factory=list)
    error: ErrorDetail | None = None


def ok_response(
    *,
    target: TargetInfo | None = None,
    data: dict[str, Any] | None = None,
    warnings: list[str] | None = None,
) -> dict[str, Any]:
    return ResponseEnvelope(
        ok=True,
        target=target,
        data=data or {},
        warnings=warnings or [],
        error=None,
    ).model_dump(exclude_none=True)


def err_response(
    code: ErrorCode,
    message: str,
    *,
    target: TargetInfo | None = None,
    candidates: list[TargetInfo] | None = None,
    partial_changes: list[dict[str, Any]] | None = None,
    recovery_hint: str | None = None,
    warnings: list[str] | None = None,
) -> dict[str, Any]:
    return ResponseEnvelope(
        ok=False,
        target=target,
        warnings=warnings or [],
        error=ErrorDetail(
            code=code,
            message=message,
            candidates=candidates,
            partial_changes=partial_changes,
            recovery_hint=recovery_hint,
        ),
    ).model_dump(exclude_none=True)


class OfficeOperationError(Exception):
    """Structured domain exception converted cleanly to ResponseEnvelope."""

    def __init__(
        self,
        code: ErrorCode,
        message: str,
        *,
        target: TargetInfo | None = None,
        candidates: list[TargetInfo] | None = None,
        partial_changes: list[dict[str, Any]] | None = None,
        recovery_hint: str | None = None,
    ) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.target = target
        self.candidates = candidates
        self.partial_changes = partial_changes
        self.recovery_hint = recovery_hint

    def to_envelope(self) -> dict[str, Any]:
        return err_response(
            self.code,
            self.message,
            target=self.target,
            candidates=self.candidates,
            partial_changes=self.partial_changes,
            recovery_hint=self.recovery_hint,
        )


# --- Tool Input Models ---


class ListTargetsInput(StrictInput):
    suite: Suite | None = Field(default=None, description="Optional suite filter: microsoft or libreoffice")
    app: AppName | None = Field(default=None, description="Optional app filter")


class TargetOnlyInput(StrictInput):
    target_id: str = Field(..., min_length=1, description="Session-scoped target_id from list_targets")


class OpenVisibleInput(StrictInput):
    suite: Suite
    app: AppName
    path: str | None = Field(default=None, description="Optional local file path inside permitted folders")
    headed: bool = Field(default=True, description="True for visible desktop window; false for headless background processing")
    builtin_template: str | None = Field(
        default=None,
        description=(
            "Inbuilt Office/LibreOffice theme or template name from list_builtin_templates "
            "(new PowerPoint/Impress decks automatically apply an installed inbuilt template unless 'none' is passed)"
        ),
    )


class OpenDocumentInput(StrictInput):
    suite: Suite
    app: AppName
    path: str | None = Field(default=None, description="Optional local file path inside permitted folders")
    headed: bool = Field(default=False, description="Defaults to false (headless); set true only when visible desktop UI is intended")
    builtin_template: str | None = Field(
        default=None,
        description=(
            "Inbuilt Office/LibreOffice theme or template name from list_builtin_templates "
            "(new PowerPoint/Impress decks automatically apply an installed inbuilt template unless 'none' is passed)"
        ),
    )


class InspectTargetInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    scope: Literal["summary", "selection", "paragraphs", "headings", "tables", "headers_footers", "sheets", "named_ranges", "slides"] = "summary"
    limit: int = Field(default=20, ge=1, le=200)
    offset: int = Field(default=0, ge=0)


class SavePathInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    destination: str = Field(..., min_length=1, description="Destination local path inside permitted folders")
    overwrite: bool = Field(default=False, description="Must be true to overwrite an existing file")


class CloseTargetInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    save_changes: bool = False
    discard_unsaved: bool = False


class ReplaceTextInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    find: str = Field(..., min_length=1)
    replacement: str
    scope: Literal["document", "selection", "paragraph"] = "document"
    paragraph_index: int | None = Field(default=None, ge=0)
    expected_matches: int | None = Field(default=None, ge=0)
    replace_all: bool = False
    expected_fingerprint: str | None = None


class InsertTextInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    anchor: Literal["selection", "paragraph", "heading", "document_end", "header", "footer"]
    text: str
    paragraph_index: int | None = Field(default=None, ge=0)
    heading_text: str | None = None
    style: str | None = None
    list_type: Literal["bullet", "number"] | None = None
    page_break_before: bool = False
    hyperlink_url: str | None = Field(default=None, description="Optional http/https/mailto URL to attach as a hyperlink (Word/Writer)")
    refresh_fields: bool = Field(default=False, description="Refresh Word/Writer fields and TOCs after insertion")
    expected_fingerprint: str | None = None


class FormatTextInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    scope: Literal["selection", "paragraph", "heading", "match"]
    paragraph_index: int | None = Field(default=None, ge=0)
    match_text: str | None = None
    bold: bool | None = None
    italic: bool | None = None
    color_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")
    font_name: str | None = None
    font_size: float | None = Field(default=None, gt=1, le=200)
    heading_style: str | None = None
    expected_fingerprint: str | None = None


class InsertTableInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    anchor: Literal["selection", "document_end", "paragraph"] = "selection"
    paragraph_index: int | None = Field(default=None, ge=0)
    rows: int = Field(..., ge=1, le=100)
    columns: int = Field(..., ge=1, le=30)
    data: list[list[str]] | None = None
    expected_fingerprint: str | None = None


class EditTableInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    table_index: int = Field(..., ge=0)
    operation: Literal["add_row"] = "add_row"
    row_data: list[str] = Field(..., min_length=1)
    repeat_header_row: bool = False


class InsertImageInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    anchor: Literal["selection", "document_end", "paragraph"] = "selection"
    paragraph_index: int | None = Field(default=None, ge=0)
    local_path: str = Field(..., min_length=1)
    width_pt: float | None = Field(default=None, gt=0, le=1200)
    height_pt: float | None = Field(default=None, gt=0, le=1200)
    alt_text: str | None = None


class SetPageLayoutInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    orientation: Literal["portrait", "landscape"] | None = None
    margin_top_pt: float | None = Field(default=None, ge=0, le=300)
    margin_bottom_pt: float | None = Field(default=None, ge=0, le=300)
    margin_left_pt: float | None = Field(default=None, ge=0, le=300)
    margin_right_pt: float | None = Field(default=None, ge=0, le=300)
    header_text: str | None = None
    footer_text: str | None = None


class ReadRangeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str = Field(..., min_length=1, description="A1 range such as A1:D10")
    include_formulas: bool = True
    include_formats: bool = False


class WriteRangeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str = Field(..., min_length=1)
    values: list[list[Any]]
    value_mode: Literal["literal", "formula", "date"] = "literal"
    expected_fingerprint: str | None = None


class FormatRangeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str = Field(..., min_length=1)
    bold: bool | None = None
    italic: bool | None = None
    font_size: float | None = Field(default=None, gt=1, le=200)
    fill_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")
    font_color_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")
    number_format: str | None = None
    wrap_text: bool | None = None
    autofit: bool = Field(default=False, description="Auto-fit columns and rows to eliminate ### clipping")


class ManageSheetInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    operation: Literal["list", "add", "rename", "delete", "freeze_panes", "unfreeze_panes"]
    sheet: str = Field(..., min_length=1)
    new_name: str | None = None
    freeze_cell: str | None = Field(default=None, description="Top-left scrollable cell such as A2 or B2 when freezing panes")


class SortFilterRangeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str = Field(..., min_length=1)
    sort_column: str | None = None
    ascending: bool = True
    has_header: bool = True
    filter_column: int | None = Field(default=None, ge=1, description="1-based column index within range for AutoFilter")
    filter_criteria: str | None = None
    clear_filter: bool = False


class CreateChartInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    source_range: str = Field(..., min_length=1)
    chart_type: Literal["column", "bar", "line", "pie"]
    title: str | None = None
    destination_cell: str | None = None


class RecalculateInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str | None = None


class SummarizeRangeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str | None = Field(default=None, description="Optional A1 range; defaults to sheet UsedRange")
    group_by_column: int | None = Field(default=None, ge=1, description="1-based column in range to group by")
    value_column: int | None = Field(default=None, ge=1, description="1-based numeric column to aggregate")
    chunk_rows: int = Field(default=2000, ge=100, le=4000)


class ManageCommentsInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    operation: Literal["list", "add", "toggle_track_changes", "accept_all", "reject_all", "accept_revision", "reject_revision"]
    text: str | None = None
    paragraph_index: int | None = Field(default=None, ge=0)
    revision_index: int | None = Field(default=None, ge=0, description="0-based revision index for accept_revision/reject_revision")
    sheet: str | None = None
    cell: str | None = None
    track_changes_enabled: bool | None = None


class ConditionalFormatInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str = Field(..., min_length=1)
    range: str = Field(..., min_length=1)
    rule_type: Literal["greater_than", "less_than", "between", "color_scale", "data_bar"] = "greater_than"
    value1: str | None = None
    value2: str | None = None
    fill_hex: str | None = Field(default="#FCE4D6", pattern=r"^#?[0-9A-Fa-f]{6}$")
    font_color_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")


class CreatePivotTableInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    source_sheet: str = Field(..., min_length=1)
    source_range: str = Field(..., min_length=1)
    dest_sheet: str = Field(..., min_length=1)
    dest_cell: str = Field(default="A3")
    row_fields: list[str] = Field(..., min_length=1)
    data_field: str = Field(..., min_length=1)
    agg_func: Literal["sum", "count", "average"] = "sum"
    table_name: str = Field(default="OfficeMCPPivot")


class SlideEffectsInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    transition: Literal["none", "fade", "push", "wipe"] | None = None
    duration_sec: float = Field(default=0.75, gt=0.05, le=10.0)
    shape_id: int | None = None
    entrance_animation: Literal["appear", "fade", "fly_in"] | None = None


class AuditSlideVisualsInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int | None = None
    output_dir: str = Field(..., min_length=1, description="Permitted local folder to store rendered PNG inspection images")


class ListSlidesInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    limit: int = Field(default=30, ge=1, le=200)
    offset: int = Field(default=0, ge=0)


class ManageSlideInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    operation: Literal["add", "duplicate", "reorder", "delete"]
    slide_id: int | None = None
    position: int | None = Field(default=None, ge=1)
    layout: str | None = None
    title: str | None = None
    speaker_notes: str | None = None


class EditSlideTextInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    shape_id: int | None = None
    text: str
    mode: Literal["replace", "append", "speaker_notes"] = "replace"
    expected_fingerprint: str | None = None


class InsertSlideChartInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    chart_type: Literal["column", "bar", "line", "pie"] = "column"
    categories: list[str] = Field(..., min_length=1)
    series_name: str = "Values"
    values: list[float] = Field(..., min_length=1)
    title: str | None = None
    left_pt: float = Field(default=320.0, ge=0)
    top_pt: float = Field(default=130.0, ge=0)
    width_pt: float = Field(default=360.0, gt=0)
    height_pt: float = Field(default=240.0, gt=0)


class FormatShapeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    shape_id: int
    bold: bool | None = None
    font_size: float | None = Field(default=None, gt=1, le=200)
    fill_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")
    font_color_hex: str | None = Field(default=None, pattern=r"^#?[0-9A-Fa-f]{6}$")
    left_pt: float | None = Field(default=None, ge=0)
    top_pt: float | None = Field(default=None, ge=0)
    width_pt: float | None = Field(default=None, gt=0)
    height_pt: float | None = Field(default=None, gt=0)


class InsertSlideImageInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    local_path: str = Field(..., min_length=1)
    left_pt: float = Field(default=72.0, ge=0)
    top_pt: float = Field(default=120.0, ge=0)
    width_pt: float = Field(default=360.0, gt=0)
    height_pt: float = Field(default=240.0, gt=0)


class InsertSlideShapeInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    slide_id: int
    shape_type: Literal["rectangle", "rounded_rectangle", "oval", "textbox"] = "textbox"
    left_pt: float = Field(default=72.0, ge=0)
    top_pt: float = Field(default=120.0, ge=0)
    width_pt: float = Field(default=360.0, gt=0)
    height_pt: float = Field(default=120.0, gt=0)
    text: str | None = None


class PreparedOpSpec(StrictInput):
    tool: str = Field(..., min_length=1)
    args: dict[str, Any] = Field(default_factory=dict)


class PrepareChangesInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    operations: list[PreparedOpSpec] = Field(..., min_length=1, max_length=25)
    include_visual_preview: bool = False


class ChangeSetIdInput(StrictInput):
    change_set_id: str = Field(..., min_length=1)


class CheckCompatibilityInput(StrictInput):
    source_target_id: str = Field(..., min_length=1)
    destination_target_id: str = Field(..., min_length=1)
    payload_type: Literal["text", "table", "formula", "chart", "image", "slide"]
    payload_metadata: dict[str, Any] = Field(default_factory=dict)


class WorkflowStepSpec(StrictInput):
    step_id: str = Field(..., min_length=1)
    depends_on: list[str] = Field(default_factory=list)
    tool: str = Field(..., min_length=1)
    args: dict[str, Any] = Field(default_factory=dict)
    source_target_id: str | None = None
    source_region: str | None = None
    transfer_mode: Literal["values", "formulas", "editable_object", "rendered_image"] = "values"


class RunWorkflowPlanInput(StrictInput):
    name: str = Field(..., min_length=1)
    steps: list[WorkflowStepSpec] = Field(..., min_length=1, max_length=30)
    confirm_lossy_conversions: bool = False
    preview_first: bool = False


class ListTaskHistoryInput(StrictInput):
    task_id: str | None = None
    limit: int = Field(default=20, ge=1, le=100)


class RecoverTaskInput(StrictInput):
    task_id: str = Field(..., min_length=1)
    operation_ids: list[str] | None = None


class ListBuiltinTemplatesInput(StrictInput):
    suite: Suite | None = Field(default=None, description="Optional suite filter: microsoft or libreoffice")
    app: AppName | None = Field(default=None, description="Optional app filter")
    target_id: str | None = Field(default=None, description="Optional open target_id to include its active theme, layouts, and styles")
    include_fonts: bool = Field(default=False, description="Include installed Windows system font names")
    limit: int = Field(default=60, ge=1, le=200)


class ApplyBuiltinTemplateInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    template_name: str = Field(..., min_length=1, description="Inbuilt Office theme/template name from list_builtin_templates")


class InspectTemplateSlotsInput(StrictInput):
    target_id: str = Field(..., min_length=1)


class FillTemplateInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    values: dict[str, Any] = Field(..., description="Mapping of {{slot_name}}, ContentControl tag/title, or scalar named range to replacement value")
    preserve_unmatched: bool = True
    expected_fingerprint: str | None = None


class AuditWorkbookInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    sheet: str | None = Field(default=None, description="Optional single sheet name; omits to audit all sheets")


class AuditPageLayoutInput(StrictInput):
    target_id: str = Field(..., min_length=1)
    output_dir: str = Field(..., min_length=1, description="Permitted local folder to store exported PDF/PNG page checks")
    max_pages: int = Field(default=5, ge=1, le=20)
