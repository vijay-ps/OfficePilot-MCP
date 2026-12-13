# Tool reference

All **53 tools**, **5 MCP prompts**, and **2 MCP resources** in **OfficePilot MCP** (`officepilot-mcp`), grouped by workflow stage.

Back to the [main README](../README.md).

## Response shape

Every tool returns JSON in a unified `ResponseEnvelope`:

- **Success:** `{"ok": true, "target": {...}, "data": {...}, "warnings": [...]}`
- **Failure:** `{"ok": false, "target": {...}, "data": {...}, "error": {"code": "...", "message": "...", "candidates": [...], "partial_changes": [...], "recovery_hint": "..."}}`

See [Errors and gotchas](GOTCHAS.md) for all `error.code` values and recovery behavior.

---

## Discovery, lifecycle, templates, and dialogs (`14`)

| Tool | Signature & defaults | What it does |
|---|---|---|
| `list_targets` | `(suite=None, app=None)` | Lists running supported apps and open documents (both live desktop windows and active headless sessions). Assigns session-scoped `target_id` values. |
| `list_builtin_templates` | `(suite=None, app=None, target_id=None, include_fonts=False, limit=60)` | Lists inbuilt Office/LibreOffice `.thmx`/`.potx`/`.otp` templates & themes, installed Windows fonts, and (when `target_id` is passed) live SlideMaster `CustomLayouts` and theme fonts. |
| `apply_builtin_template` | `(target_id, template_name)` | Applies an inbuilt Microsoft Office `.thmx`/`.potx` theme natively to an open presentation, document, or workbook. |
| `get_capabilities` | `(target_id)` | Returns supported/unsupported operations, suite/app version, and notes for a bound `target_id`. |
| `attach_target` | `(target_id)` | Binds `target_id` as the active target and validates its live identity. |
| `open_document` | `(suite, app, path=None, headed=False, builtin_template=None)` | Opens a file (or creates a new blank document with optional inbuilt template/theme) **headless by default**. Set `headed=True` to open a visible desktop window. |
| `open_visible` | `(suite, app, path=None, headed=True, builtin_template=None)` | Opens a file (or creates a new blank document with optional inbuilt template/theme) **visibly by default**. Pass `headed=False` for headless execution. |
| `inspect_dialog` | `(target_id)` | Inspects blocking modal dialogs (title, prompt text, button labels) via Windows UI Automation without clicking anything. *(Microsoft Office)* |
| `inspect_target` | `(target_id, scope="summary", limit=20, offset=0)` | Reads bounded content and current selection (`scope`: `"summary"`, `"selection"`, `"paragraphs"`, `"headings"`, `"tables"`, `"sheets"`, `"named_ranges"`, `"slides"`). |
| `save_target` | `(target_id)` | Saves an already-saved document in place. |
| `save_as` | `(target_id, destination, overwrite=False)` | Saves to a permitted local path and updates the bound target identity; refuses existing files unless `overwrite=True`. |
| `export_pdf` | `(target_id, destination, overwrite=False)` | Exports a PDF copy without altering the bound live document. |
| `undo_last` | `(target_id)` | Reverts the last server mutation when safe (native UndoRecord in Word/LibreOffice, snapshot undo in Excel/PowerPoint); refuses with `UNDO_UNAVAILABLE` if manual user edits intervened. |
| `close_target` | `(target_id, save_changes=False, discard_unsaved=False)` | Closes a bound target safely; refuses dirty close unless `save_changes=True` or `discard_unsaved=True`. |

---

## Word and Writer (`8`) + Cross-Suite Templates & Page Audits (`3`)

All document suites support Word and LibreOffice Writer unless noted.

| Tool | Signature & defaults | What it does |
|---|---|---|
| `replace_text` | `(target_id, find, replacement, scope="document", paragraph_index=None, expected_matches=None, replace_all=False, expected_fingerprint=None)` | Exact text replacement across `"document"`, `"selection"`, or `"paragraph"`, guarded by match counts and optional `expected_fingerprint`. |
| `insert_text` | `(target_id, anchor, text, paragraph_index=None, heading_text=None, style=None, list_type=None, page_break_before=False, hyperlink_url=None, refresh_fields=False, expected_fingerprint=None)` | Inserts text at `"selection"`, `"paragraph"`, `"heading"`, `"document_end"`, `"header"`, or `"footer"`; supports styles, lists, page breaks, hyperlinks, and TOC/field refresh. |
| `format_text` | `(target_id, scope, paragraph_index=None, match_text=None, bold=None, italic=None, color_hex=None, font_name=None, font_size=None, heading_style=None, expected_fingerprint=None)` | Formats a `"selection"`, `"paragraph"`, `"heading"`, or exact `"match"`. `color_hex` uses `#RRGGBB`. |
| `insert_table` | `(target_id, rows, columns, anchor="selection", paragraph_index=None, data=None, expected_fingerprint=None)` | Inserts a bounded table (`1..100` rows, `1..30` columns) optionally prefilled with 2D string rows. |
| `edit_table` | `(target_id, table_index, operation="add_row", row_data=[...], repeat_header_row=False)` | Appends a row to an existing table by 0-based `table_index` and optionally repeats the header row. |
| `insert_image` | `(target_id, local_path, anchor="selection", paragraph_index=None, width_pt=None, height_pt=None, alt_text=None)` | Embeds a local image from an allowed folder with optional dimensions (`pt`) and alt text. |
| `set_page_layout` | `(target_id, orientation=None, margin_top_pt=None, margin_bottom_pt=None, margin_left_pt=None, margin_right_pt=None, header_text=None, footer_text=None)` | Configures `"portrait"`/`"landscape"` orientation, page margins (`0..300 pt`), and primary header/footer text. |
| `manage_comments_and_changes` | `(target_id, operation, text=None, paragraph_index=None, revision_index=None, sheet=None, cell=None, track_changes_enabled=None)` | Lists or adds comments, toggles Track Changes, and runs `"accept_all"` / `"reject_all"` / `"accept_revision"` / `"reject_revision"` on Word/Writer. *(Excel/Calc support comments & Calc `RecordChanges`.)* |
| `inspect_template_slots` | `(target_id)` | Discovers `{{slot}}` placeholders, Word `ContentControls`, and Excel/Calc `NamedRanges` across all 6 apps. |
| `fill_template` | `(target_id, values, preserve_unmatched=True, expected_fingerprint=None)` | Populates matching `{{slot}}` tokens, Word `ContentControls`, and scalar non-formula `NamedRanges` while preserving formatting and formulas. |
| `audit_page_layout` | `(target_id, output_dir, max_pages=5)` | Exports temporary PDF pages to PNGs via `pypdfium2` + Pillow and detects overflowing Word tables, Excel page splits, narrow `###` clipping, or blank pages. *(Word, Writer, Excel, Calc)* |

---

## Excel and Calc (`11`)

Cell limits: direct reads (`read_range`) and writes (`write_range`) are bounded to keep responses responsive; use `summarize_range` for large sheets (`>5,000` cells).

| Tool | Signature & defaults | What it does |
|---|---|---|
| `read_range` | `(target_id, sheet, range, include_formulas=True, include_formats=False)` | Reads cell values, displayed text, formulas, `has_formula` booleans, and optional number/font formats, returning a region fingerprint. |
| `summarize_range` | `(target_id, sheet, range=None, group_by_column=None, value_column=None, chunk_rows=2000)` | Reads a large sheet or range in bounded chunks (`100..4000` rows/chunk) and computes `row_count`, `col_count`, `non_empty_cells`, `numeric_count`, `sum`, `min`, `max`, and optional `grouped_totals`. |
| `write_range` | `(target_id, sheet, range, values, value_mode="literal", expected_fingerprint=None)` | Writes 2D data in `"literal"` (guards leading `=`/`@`/`+`/`-` against formula evaluation), `"formula"`, or `"date"` (`YYYY-MM-DD`) mode. |
| `format_range` | `(target_id, sheet, range, bold=None, italic=None, font_size=None, fill_hex=None, font_color_hex=None, number_format=None, wrap_text=None, autofit=False)` | Applies font size/weight, italic, fill, color, wrapping, number formats, and `AutoFit` (with snapshot undo on Excel). |
| `manage_sheet` | `(target_id, operation, sheet, new_name=None, freeze_cell=None)` | Lists, adds, renames, deletes, freezes (`"freeze_panes"` at `freeze_cell`), or unfreezes worksheets. |
| `sort_filter_range` | `(target_id, sheet, range, sort_column=None, ascending=True, has_header=True, filter_column=None, filter_criteria=None, clear_filter=False)` | Sorts by column letter/name and applies/clears AutoFilter criteria. |
| `create_chart` | `(target_id, sheet, source_range, chart_type, title=None, destination_cell=None)` | Creates an embedded `"column"`, `"bar"`, `"line"`, or `"pie"` chart on the worksheet. |
| `recalculate` | `(target_id, sheet=None)` | Triggers recalculation on a sheet or entire workbook and reports formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`). |
| `audit_workbook` | `(target_id, sheet=None)` | Recalculates and audits sheets for formula errors, narrow `###` clipping, empty top-row column headers, and hardcoded numeric literals inside formula columns. |
| `add_conditional_formatting` | `(target_id, sheet, range, rule_type="greater_than", value1=None, value2=None, fill_hex="#FCE4D6", font_color_hex=None)` | Adds `"greater_than"`, `"less_than"`, `"between"`, `"color_scale"`, or `"data_bar"` conditional rules. *(Excel and Calc)* |
| `create_pivot_table` | `(target_id, source_sheet, source_range, dest_sheet, dest_cell="A3", row_fields=[...], data_field, agg_func="sum", table_name="OfficeMCPPivot")` | Builds a native PivotTable from a bounded source range (`agg_func`: `"sum"`, `"count"`, `"average"`). *(Excel and Calc)* |

---

## PowerPoint and Impress (`9`)

PowerPoint slides are addressed by persistent `slide_id` (derived from `SlideID` so reorders or insertions elsewhere do not shift targets). Positions and dimensions are in points (`pt`).

| Tool | Signature & defaults | What it does |
|---|---|---|
| `list_slides` | `(target_id, limit=30, offset=0)` | Lists slides with stable `slide_id`, 1-based `position`, title, shapes (`shape_id`, geometry, `out_of_bounds` flag), and a deck fingerprint. |
| `manage_slide` | `(target_id, operation, slide_id=None, position=None, layout=None, title=None, speaker_notes=None)` | Adds, duplicates, reorders, or deletes slides (`operation`: `"add"`, `"duplicate"`, `"reorder"`, `"delete"`); matches any inbuilt SlideMaster `CustomLayout` name (`"title"`, `"text"`, `"two_content"`, `"section_header"`, `"title_only"`, `"3_column"`, `"blank"`, etc.). |
| `edit_slide_text` | `(target_id, slide_id, text, shape_id=None, mode="replace", expected_fingerprint=None)` | Replaces/appends shape text (`shape_id=None` auto-selects when unambiguous) or updates `"speaker_notes"`. |
| `format_shape` | `(target_id, slide_id, shape_id, bold=None, font_size=None, fill_hex=None, font_color_hex=None, left_pt=None, top_pt=None, width_pt=None, height_pt=None)` | Styles shape fill color (`#RRGGBB`), text font properties, or repositions/resizes `left_pt`/`top_pt`/`width_pt`/`height_pt` (with snapshot undo on PowerPoint). |
| `insert_slide_image` | `(target_id, slide_id, local_path, left_pt=72.0, top_pt=120.0, width_pt=360.0, height_pt=240.0)` | Places an allowed local image at exact point coordinates. |
| `insert_slide_shape` | `(target_id, slide_id, shape_type="textbox", left_pt=72.0, top_pt=120.0, width_pt=360.0, height_pt=120.0, text=None)` | Inserts a `"textbox"`, `"rectangle"`, `"rounded_rectangle"`, or `"oval"` with optional text. |
| `insert_slide_chart` | `(target_id, slide_id, categories, values, chart_type="column", series_name="Values", title=None, left_pt=320.0, top_pt=130.0, width_pt=360.0, height_pt=240.0)` | Inserts a native editable `"column"`, `"bar"`, `"line"`, or `"pie"` chart (`Shapes.AddChart2` in PowerPoint; UNO OLE2 Chart in Impress). |
| `set_slide_effects` | `(target_id, slide_id, transition=None, duration_sec=0.75, shape_id=None, entrance_animation=None)` | Configures slide transition (`"none"`, `"fade"`, `"push"`, `"wipe"`) and/or shape entrance animation (`"appear"`, `"fade"`, `"fly_in"`). *(PowerPoint and Impress)* |
| `audit_slide_visuals` | `(target_id, output_dir, slide_id=None)` | Exports rendered slide PNGs into a permitted folder and checks Pillow contrast standard deviation, shape overlap pairs, out-of-bounds shapes, and actionable `suggested_fixes` coordinates. *(PowerPoint and Impress)* |

---

## Preview and verification (`4`)

| Tool | Signature & defaults | What it does |
|---|---|---|
| `prepare_changes` | `(target_id, operations, include_visual_preview=False)` | Stages `1..25` operations (`[{"tool": "...", "args": {...}}]`) without mutating the document; binds `change_set_id` to current region fingerprints. |
| `inspect_changes` | `(change_set_id)` | Inspects staged diffs, baseline fingerprint, and status for a prepared `change_set_id`. |
| `apply_changes` | `(change_set_id)` | Re-validates the live document fingerprint, refuses stale previews with `TARGET_CHANGED`, applies operations sequentially, and reads back affected state. |
| `discard_changes` | `(change_set_id)` | Discards a staged preview without touching the document. |

---

## Workflows, compatibility, and recovery (`4`)

| Tool | Signature & defaults | What it does |
|---|---|---|
| `check_compatibility` | `(source_target_id, destination_target_id, payload_type, payload_metadata={})` | Checks `"text"`, `"table"`, `"formula"`, `"chart"`, `"image"`, or `"slide"` transfer compatibility across apps/suites and flags `unsupported`, `transformed`, or `unknown` properties (such as `XLOOKUP` or chart rasterization). |
| `run_workflow_plan` | `(name, steps, confirm_lossy_conversions=False, preview_first=False)` | Executes a DAG of `1..30` `WorkflowStepSpec` steps (`depends_on`, `source_target_id`, `source_region`, `transfer_mode`), checking source freshness before dependent writes and recording task history. |
| `list_task_history` | `(task_id=None, limit=20)` | Lists logical multi-app tasks with per-operation outcomes, before/after state, verification status, and available recovery method. |
| `recover_task` | `(task_id, operation_ids=None)` | Safely reverses supported completed steps (`inverse_operation` or `undo_record`) when target fingerprints match, skipping manually edited regions to preserve user changes. |

### MCP Prompts (`5`) & Resources (`2`)

- **Prompts (`prompts/list`):** `exec_weekly_report`, `financial_model_audit`, `fill_company_template`, `deck_restyler_and_audit`, `cross_suite_transfer`.
- **Resources (`resources/list`):** `officepilot://capabilities`, `officepilot://safety-policy`.

### LibreOffice feature details

Calc supports comments (`list`, `add`), `toggle_track_changes` (via `RecordChanges` when unlocked), conditional formatting, DataPilot pivots, `AutoFit`, and `freeze_panes`/`unfreeze_panes`. Impress keeps slide and shape IDs stable within the active UNO worker session (`audit_slide_visuals` reports geometry `suggested_fixes` identically to PowerPoint). `undo_last` returns `UNDO_UNAVAILABLE` if UNO cannot provide a guarded top undo context or region fingerprint.
