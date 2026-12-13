# Errors and gotchas

Structured error codes and real Microsoft Office / LibreOffice behaviors worth knowing before scripting workflows.

Back to the [main README](../README.md).

---

## Error codes

All failures return `{"ok": false, "error": {"code": "...", "message": "..."}}` with optional `candidates`, `partial_changes`, and `recovery_hint`:

| `error.code` | Meaning & typical cause |
|---|---|
| `APP_NOT_INSTALLED` | Requested application (e.g., LibreOffice) is not installed on Windows. |
| `APP_NOT_RUNNING` | Attach or discovery requested when no matching live instance is available. |
| `AMBIGUOUS_TARGET` | Multiple open documents or shapes matched an underspecified request; check `error.candidates` and target explicitly. |
| `STALE_TARGET` | Bound document was closed or its host process exited/restarted after binding. |
| `TARGET_CHANGED` | Document or watched source region changed manually after preview or workflow read (`expected_fingerprint` mismatch). |
| `READ_ONLY` | Document or workbook is read-only (`save_as` to a new copy instead). |
| `PROTECTED_VIEW` | Word/Excel/PowerPoint opened the file in Protected View; reads work safely, mutations require saving an editable copy (`save_as`). |
| `DOCUMENT_BUSY` | COM returned `RPC_E_CALL_REJECTED` repeatedly (e.g., cell actively in edit mode in Excel). |
| `UNSUPPORTED_CAPABILITY` | Tool or operation is unsupported on that suite/app (e.g., `create_pivot_table` or `add_conditional_formatting` on Calc, `audit_slide_visuals` on Impress). |
| `UNDO_UNAVAILABLE` | No server edit to undo, or manual user edits intervened after the last server mutation. |
| `INVALID_RANGE` | Missing sheet, invalid A1 range, out-of-range paragraph/table/slide index, or non-existent search text. |
| `PATH_NOT_ALLOWED` | Destination or source path is outside allowed folders, uses UNC/`..`/URLs/ADS/reserved names, or missing source file. |
| `FILE_EXISTS` | `save_as` or `export_pdf` targeted an existing file with `overwrite=False`. |
| `USER_ACTION_REQUIRED` | Modal dialog blocking Office UI (`inspect_dialog`), unsaved changes on `close_target`, or unconfirmed lossy chart rasterization in workflows (`confirm_lossy_conversions=True`). |
| `PARTIAL_CHANGE` | Multi-step preview or batch operation failed partway through; `partial_changes` reports completed work. |
| `TIMEOUT` | Serialized app lock (`15s`) or COM operation timed out; inspect target state before retrying to avoid duplicates. |
| `INTEGRATION_NOT_READY` | LibreOffice is open without an active `--accept` UNO listener on `127.0.0.1:2002`, or UNO bridge failed to connect. |

---

## Real Office & LibreOffice gotchas

### 1. Large spreadsheets (>5,000 cells)
- `read_range` and `recalculate` formula-error scanning enforce a **5,000-cell ceiling** so COM/UNO does not serialize tens of thousands of individual cell properties into JSON.
- Always use `summarize_range` on large worksheets; it reads in bounded chunks (`100..4000` rows) cleanly on both Excel and Calc.

### 2. Leading `=`, `@`, `+`, `-` in literal cell writes
- By default (`value_mode="literal"`), `write_range` applies `'@'` Text formatting before writing strings starting with `=`, `@`, `+`, or `-`.
- In LibreOffice Calc, UNO `getFormulaArray()` still echoes the raw string `"=1+1"` even on Text cells, so OfficePilot MCP explicitly verifies `CellContentType.FORMULA` to keep `has_formula` `False` for literal strings. Always pass `value_mode="formula"` when you intend actual formula evaluation.

### 3. PowerPoint `SlideID` vs. `SlideIndex`
- PowerPoint renumbers `SlideIndex` whenever slides are added before, deleted, or dragged. OfficePilot MCP always identifies slides by immutable **`slide_id`** (`SlideID`)—never assume position equals `slide_id`.

### 4. Snapshot undo rules (Excel & PowerPoint vs. Word/LibreOffice)
- Word exposes `UndoRecord`; LibreOffice exposes `XUndoManager`.
- Excel and PowerPoint COM do not provide a reliable scriptable single-step undo API for arbitrary COM edits, so OfficePilot MCP records pre-mutation snapshots for `write_range` and `edit_slide_text`.
- Across **all six apps**, if you type manually into the mutated region after a server edit, `undo_last` refuses with `UNDO_UNAVAILABLE` rather than destroying your manual edit.

### 5. Protected View & blocking dialogs
- Downloaded `.docx` / `.xlsx` / `.pptx` files often open inside Word/Excel/PowerPoint **Protected View** (`protected_view: true`). You can inspect their content, read ranges, or list slides cleanly, but mutations are blocked (`PROTECTED_VIEW`) until you use `save_as` to save an editable local copy in a permitted folder (or explicitly dismiss Protected View in the desktop UI).
- If an external prompt (license dialog, save prompt, password prompt) blocks Office, call `inspect_dialog(target_id)` to view the prompt and ask the user how to proceed; OfficePilot MCP intentionally never auto-clicks dialogs.

### 6. LibreOffice already open in GUI without UNO listener
- Launching `soffice.exe` normally from the Start Menu does not open a UNO automation socket. If you want OfficePilot MCP to attach to windows you opened yourself, start LibreOffice with:
  ```powershell
  & "C:\Program Files\LibreOffice\program\soffice.exe" --accept="socket,host=127.0.0.1,port=2002;urp;"
  ```
- Otherwise, calling `open_document` (headless on `127.0.0.1:2003`) or `open_visible` (headed on `127.0.0.1:2002`) automatically launches an automation-ready LibreOffice instance.

### 7. Folder allowlists (`PATH_NOT_ALLOWED`)
- By default, file operations (`open_document`, `open_visible`, `save_as`, `export_pdf`, `insert_image`, `insert_slide_image`, `audit_slide_visuals`) only access `%USERPROFILE%\Documents` (and `.\test_docs` if present).
- Configure `OFFICE_MCP_ALLOWED_DIRS="C:\Work;D:\Reports"` or pass `--allowed-dirs` if your files live outside `Documents`.
