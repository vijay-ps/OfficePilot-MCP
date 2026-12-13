# Example prompts

End-to-end prompts you can paste directly into Antigravity, Claude, Cursor, or Codex once **OfficePilot MCP** (`officepilot-mcp`) is connected.

Back to the [main README](../README.md).

---

## Headless batch tasks (default — no windows popping up)

**Generate and review a Word memo in background**
> Create a new Word document in the background, add a "Q4 Operations Summary" heading, insert a 3-row regional status table (`North`, `South`, `West`), turn on Track Changes, add a review comment on paragraph 1 asking Finance to confirm totals, save it to my `Documents\Q4_Memo.docx`, and export a PDF copy.

Covers: `open_document`, `insert_text`, `insert_table`, `manage_comments_and_changes`, `save_as`, `export_pdf`, `close_target`.

**Summarize a huge Excel sheet & add a PivotTable cleanly**
> Open `Documents\Sales_Transactions.xlsx` in the background, summarize the entire `Transactions` sheet grouped by Region (column 2) summing Amount (column 5) without dumping every raw row, apply a data bar conditional format on the Amount column, add a PivotTable summary on a new `PivotSummary` sheet, save, and close.

Covers: `open_document`, `summarize_range`, `add_conditional_formatting`, `create_pivot_table`, `manage_sheet`, `save_target`, `close_target`.

---

## Live side-by-side desktop editing (`open_visible` / already-open windows)

**Preview-first edits while you watch Word**
> Inspect my currently open Word report. Prepare a preview replacing "preliminary FY25" with "audited FY26" and bolding "audited FY26". Show me the staged changes first—do not apply until I confirm. If I edited that paragraph before you apply, stop and warn me instead of overwriting.

Covers: `list_targets`, `inspect_target`, `prepare_changes`, `inspect_changes`, `apply_changes` / `discard_changes`.

**Excel formulas, sorting, dates, and literal text safety**
> Look at my open Excel workbook. In `Sheet1`, write `2026-03-04` and `2026-04-03` as proper Excel dates in `D2:D3`, store `"=1+1"` literally as text in `C2`, write `=SUM(B2:B4)` in `E2`, recalculate to confirm zero formula errors, and format the header row in bold navy fill `#1F4E78` with white text.

Covers: `write_range` (`literal`, `date`, `formula`), `recalculate`, `read_range` (`has_formula`), `format_range`.

**PowerPoint slide deck build + transition + visual PNG audit**
> Open `Documents\Board_Deck.pptx` visibly, add a new slide titled "Quarterly Performance", insert a column chart for `Q1..Q4` revenue, add a fade slide transition and fly-in animation on the main body shape, and export rendered slide PNGs into `Documents\previews` so you can check contrast, clipping, and overlapping shapes.

Covers: `open_visible`, `manage_slide`, `insert_slide_chart`, `set_slide_effects`, `audit_slide_visuals`, `list_slides`.

---

## LibreOffice Writer, Calc & Impress

**Writer, Calc & Impress full workflow**
> Create a new LibreOffice Calc sheet in the background with regional revenue numbers and a `=SUM(...)` total formula, summarize a large data tab with `summarize_range`, export a PDF of the sheet, then open a headless Impress deck and insert an editable column chart with those regional figures.

Covers: `open_document`, `write_range`, `recalculate`, `summarize_range`, `export_pdf`, `insert_slide_chart`, `save_as`.

---

## Cross-suite workflows & safe recovery

**Calc -> Word -> Impress cross-suite pipeline**
> Check compatibility first, then read the sales table `Sheet1!A1:B4` from my open LibreOffice Calc sheet, update the summary placeholder in my open Microsoft Word report, and insert an editable revenue chart onto slide 2 of my open LibreOffice Impress deck. Show me the task history afterward.

Covers: `check_compatibility`, `run_workflow_plan`, `list_task_history`.

**Excel -> Writer -> PowerPoint with partial-failure recovery**
> Transfer regional totals from my open Excel workbook into my open LibreOffice Writer document and add a chart slide in PowerPoint. If the final step fails or times out, inspect the recorded task history and safely recover the Writer edit only if I haven't edited that text manually since.

Covers: `run_workflow_plan`, `list_task_history`, `recover_task`.

**Protected View & blocking modal safety check**
> Check if my open Excel file is in Protected View or blocked by a modal dialog. Inspect any blocking prompt without clicking buttons, read the visible cell range safely, and save an editable copy to `Documents\Editable_Copy.xlsx`.

Covers: `inspect_target`, `inspect_dialog`, `read_range`, `save_as`.
