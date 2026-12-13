# Recipes

Practical patterns for everyday automation with **OfficePilot MCP** (`officepilot-mcp`).

Back to the [main README](../README.md).

---

## 1. Choose headless background vs. live desktop windows

- **Headless by default (`open_document`):** Ideal for batch edits, document generation, PDF exports, or multi-step pipelines where you do not want Office windows stealing focus.
  - `open_document(suite="microsoft", app="excel", path=".../Sales.xlsx")` -> edits silently and cleans up its hidden COM host when `close_target` runs.
- **Visible windows (`open_visible` / `list_targets`):** Ideal when an Office file is already open side-by-side or you want to watch edits happen live.
  - Existing desktop windows discovered via `list_targets()` always keep `headed=true`.
  - Pass `headed=True` to `open_document` (or call `open_visible`) when creating/opening a file for interactive viewing.

---

## 2. Preview-first edit loop (safe multi-edit staging)

Instead of mutating right away on risky replacements, stage edits and bind them to the document's live fingerprint:

```text
1. list_targets() or inspect_target(target_id, scope="paragraphs")
2. prepare_changes(
     target_id=wid,
     operations=[
       {"tool": "replace_text", "args": {"target_id": wid, "find": "Q3 Revenue", "replacement": "Q4 Revenue"}},
       {"tool": "format_text", "args": {"target_id": wid, "scope": "match", "match_text": "Q4 Revenue", "bold": true}}
     ]
   )
3. inspect_changes(change_set_id)      # Review staged diff & baseline fingerprint
4. apply_changes(change_set_id)        # Refuses with TARGET_CHANGED if you manually edited in between
   # or discard_changes(change_set_id)
```

---

## 3. Summarize >5,000-cell sheets without flooding context

Direct `read_range` reads are bounded so a single spreadsheet never overwhelms the model context window. For large tables:

```text
1. inspect_target(target_id, scope="sheets")
2. summarize_range(
     target_id=xid,
     sheet="Transactions",
     group_by_column=2,     # e.g., Region column
     value_column=5,        # e.g., Amount column
     chunk_rows=2000
   )
```

In Microsoft Excel, you can follow up with conditional highlights or a native PivotTable:

```text
3. add_conditional_formatting(target_id=xid, sheet="Transactions", range="E2:E10000", rule_type="data_bar")
4. create_pivot_table(
     target_id=xid,
     source_sheet="Transactions", source_range="A1:F10000",
     dest_sheet="Summary", dest_cell="A3",
     row_fields=["Region"], data_field="Amount", agg_func="sum"
   )
```

---

## 4. Style a presentation once, animate, and visually audit slides

PowerPoint slides track stable `slide_id` values, so inserting or reordering slides does not break subsequent calls.

```text
1. manage_slide(target_id=pid, operation="add", layout="text", title="Q4 Executive Summary")
2. edit_slide_text(target_id=pid, slide_id=sid, shape_id=body_id, text="Revenue up 24% YoY")
3. insert_slide_chart(
     target_id=pid, slide_id=sid, chart_type="column",
     categories=["Q1", "Q2", "Q3", "Q4"], series_name="Revenue ($k)", values=[110, 128, 142, 176],
     title="Quarterly Trend"
   )
4. set_slide_effects(target_id=pid, slide_id=sid, transition="fade", duration_sec=0.5, shape_id=body_id, entrance_animation="fly_in")
5. audit_slide_visuals(target_id=pid, slide_id=sid, output_dir="C:\\Users\\You\\Documents\\slide_previews")
```

Inspect `audit_slide_visuals` output:
- `rendered_png`: inspect visually for layout polish
- `contrast_stddev`: flags low-contrast / nearly blank slides (`< 12.0`)
- `overlap_pairs` and `out_of_bounds_shapes`: catch colliding shapes or clipped text boxes

---

## 5. Cross-suite pipeline with compatibility check and recovery

Transferring values from LibreOffice Calc -> Microsoft Word -> LibreOffice Impress (or Excel -> Writer -> PowerPoint):

```text
1. check_compatibility(
     source_target_id=calc_id,
     destination_target_id=word_id,
     payload_type="table",
     payload_metadata={"has_merged_cells": false}
   )
2. run_workflow_plan(
     name="calc_to_word_to_impress",
     steps=[
       {"step_id": "read_sales", "tool": "read_range", "args": {"target_id": calc_id, "sheet": "Sheet1", "range": "A1:B4"}},
       {
         "step_id": "update_word", "depends_on": ["read_sales"],
         "source_target_id": calc_id, "source_region": "Sheet1!A1:B4",
         "tool": "replace_text",
         "args": {"target_id": word_id, "find": "PENDING_SUMMARY", "replacement": "Total Q4 Sales: $55,000"}
       },
       {
         "step_id": "chart_impress", "depends_on": ["update_word"],
         "source_target_id": calc_id, "source_region": "Sheet1!A1:B4",
         "tool": "insert_slide_chart", "transfer_mode": "editable_object",
         "args": {"target_id": impress_id, "slide_id": 2, "chart_type": "column", "categories": ["Aster", "Birch"], "values": [24000, 31000], "title": "Q4 Sales"}
       }
     ]
   )
3. If step 3 fails mid-way, run:
   list_task_history(task_id=...)
   recover_task(task_id=...)
```

`run_workflow_plan` re-checks the Calc source fingerprint before each dependent write (`TARGET_CHANGED` if the source spreadsheet changed mid-run), and `recover_task` only reverts operations whose destination fingerprint still matches—leaving any unrelated manual user edits untouched.

---

## 6. Inspect Protected View or blocking dialogs safely

OfficePilot MCP never clicks security prompts or bypasses encryption:

- When a downloaded workbook/document opens in **Protected View** (`protected_view: true`), read-only inspection (`inspect_target`, `read_range`, `list_slides`) still works safely, while write tools stop with `PROTECTED_VIEW` and suggest saving a clean local copy first via `save_as`.
- When a modal dialog blocks a desktop Office app (`USER_ACTION_REQUIRED`), call `inspect_dialog(target_id)` to see the exact dialog title, prompt text, and button labels so you can tell the user how to dismiss it cleanly.
