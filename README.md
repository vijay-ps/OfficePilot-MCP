# Office Suite MCP

A local Windows [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server for controlling Microsoft Office (**Word**, **Excel**, **PowerPoint**) and LibreOffice (**Writer**, **Calc**, **Impress**) documents — running **headless in the background by default**, or **visibly in place** on your open desktop windows whenever requested.

---

## Highlights

- **Headless Default + Live Desktop Editing:** Opens new or saved files silently in background (`open_document`) to avoid clutter, or launches visibly (`open_visible` / `headed=true`) and attaches directly to already-open desktop windows (`attach_target` / `list_targets`).
- **Unified Interface Across All 6 Apps:** Consistent discovery, inspection, editing, preview, workflow, and lifecycle tools across **Word**, **Excel**, **PowerPoint**, **Writer**, **Calc**, and **Impress** (`Office 2019+` and `LibreOffice 26.8+` verified).
- **Target Isolation & Safe Dialog Handling:** Binds explicitly by window/process identity and verifies content fingerprints so focus changes or manual edits never corrupt the wrong file. Read-only **Protected View** files can be inspected safely; `inspect_dialog` reads blocking prompts via UI Automation without bypassing security or clicking dialogs.
- **Preview, Verification & Snapshot Undo:** Preview diffs before writing (`prepare_changes` / `inspect_changes` / `apply_changes` / `discard_changes`), read back native state after mutations, and safely roll back supported changes via `undo_last` (including snapshot-based undo for Excel and PowerPoint that stops if manual edits intervened).
- **Cross-Suite Workflows, Analytics & Visual Audits:** Chain multi-app tasks (`Calc -> Word -> Impress`, `Excel -> Writer -> PowerPoint`) via `run_workflow_plan`, summarize `>5,000`-cell spreadsheets with `summarize_range`, manage comments/Track Changes/conditional formatting/PivotTables/transitions, and run rendered PNG visual audits via `audit_slide_visuals`.
- **Local & Typed:** Runs strictly over local `stdio` with **47** narrowly typed Pydantic tools and canonicalized folder allowlists.

---

## Requirements

- **OS:** Windows 10 or Windows 11 (`64-bit`, interactive desktop session)
- **Python:** `3.11+` (`64-bit`) and [`uv`](https://docs.astral.sh/uv/)
- **Desktop Suite:** Microsoft Office `2019+` (Word, Excel, PowerPoint) and/or 64-bit LibreOffice (`26.8+` tested for Writer, Calc, Impress)

---

## Quick Start

### Option 1: Run directly with `uvx` (No manual clone needed)

```powershell
uvx --from git+https://github.com/vijay-ps/Office-Suite-MCP office-mcp --help
```

### Option 2: Clone and run locally with `uv`

```powershell
git clone https://github.com/vijay-ps/Office-Suite-MCP.git
cd Office-Suite-MCP
uv sync
uv run office-mcp --help
```

---

## Client Configuration

### Google Antigravity (`~/.gemini/antigravity/mcp_config.json`)

Using `uvx`:

```json
{
  "mcpServers": {
    "office_mcp": {
      "command": "uvx",
      "args": ["--from", "git+https://github.com/vijay-ps/Office-Suite-MCP", "office-mcp"],
      "disabled": false
    }
  }
}
```

Or using a local clone:

```json
{
  "mcpServers": {
    "office_mcp": {
      "command": "<PATH_TO_REPO>\\.venv\\Scripts\\python.exe",
      "args": ["-m", "office_mcp"],
      "disabled": false,
      "env": {
        "OFFICE_MCP_ALLOWED_DIRS": "C:\\Users\\YourName\\Documents"
      }
    }
  }
}
```

### Claude Desktop (`%APPDATA%\Claude\claude_desktop_config.json`)

```json
{
  "mcpServers": {
    "office_mcp": {
      "command": "uvx",
      "args": ["--from", "git+https://github.com/vijay-ps/Office-Suite-MCP", "office-mcp"]
    }
  }
}
```

### Claude Code

```powershell
claude mcp add office_mcp -- uvx --from git+https://github.com/vijay-ps/Office-Suite-MCP office-mcp
```

### Cursor / VS Code / Codex CLI / Other `stdio` Clients
Configure a standard `stdio` MCP server using:
- **Command:** `uvx`
- **Args:** `["--from", "git+https://github.com/vijay-ps/Office-Suite-MCP", "office-mcp"]`

*(Or point `command` to `<PATH_TO_REPO>\.venv\Scripts\python.exe` and `args` to `["-m", "office_mcp"]`.)*

---

## Documentation

| Page | What is in it |
| --- | --- |
| [Tool reference](docs/TOOLS.md) | All 47 tools, grouped by workflow stage with defaults and limits |
| [Recipes](docs/RECIPES.md) | Headless vs. live workflows, preview loops, >5k summarization, visual audits |
| [How it works](docs/ARCHITECTURE.md) | Architecture, COM STA & UNO isolation, security boundaries, layout |
| [Errors and gotchas](docs/GOTCHAS.md) | All 17 `error.code` types and Office/LibreOffice behaviors worth knowing |
| [Example prompts](examples/example_prompts.md) | Ready-to-run prompts across Word, Excel, PowerPoint, Writer, Calc, and Impress |

---

## Example Prompts

- *"Open `Quarterly_Report.docx` in the background, turn on Track Changes, add a review comment on paragraph 2, and save as `Quarterly_Reviewed.docx`."*
- *"Show me my open Excel workbook visibly, summarize all rows in the `Sales` sheet grouped by Region, and add a `data_bar` conditional format + PivotTable summary."*
- *"Preview replacing 'Q3 revenue' with 'Q4 revenue' in the Results paragraph of my open Word document, show me the diff, and apply after I confirm."*
- *"Audit the rendered slide visuals for slide 3 in my open PowerPoint deck and report any contrast or overlap warnings."*
- *"Read the revenue table from my open Calc sheet, update the summary in my open Word document, and insert a column chart into my open Impress presentation."*

---

## LibreOffice Support

LibreOffice uses an out-of-process loopback UNO bridge (`127.0.0.1`, port `2003` with isolated user profile for headless background documents, and port `2002` for visible desktop windows):

- **Automatic launch:** Calling `open_document` (headless) or `open_visible` (headed) starts LibreOffice automatically when 64-bit LibreOffice (`C:\Program Files\LibreOffice\program\soffice.exe`) is installed.
- **Attaching to already-open desktop windows:** Launch LibreOffice with a local UNO acceptor:
  ```powershell
  & "C:\Program Files\LibreOffice\program\soffice.exe" --accept="socket,host=127.0.0.1,port=2002;urp;"
  ```

---

## Available Tools (`47`)

| Category | Tools |
| --- | --- |
| **Discovery, Lifecycle & Dialogs (`12`)** | `list_targets`, `get_capabilities`, `attach_target`, `open_document`, `open_visible`, `inspect_dialog`, `inspect_target`, `save_target`, `save_as`, `export_pdf`, `undo_last`, `close_target` |
| **Word / Writer (`8`)** | `replace_text`, `insert_text`, `format_text`, `insert_table`, `edit_table`, `insert_image`, `set_page_layout`, `manage_comments_and_changes` *(comments also support Excel)* |
| **Excel / Calc (`10`)** | `read_range`, `summarize_range`, `write_range`, `format_range`, `manage_sheet`, `sort_filter_range`, `create_chart`, `recalculate`, `add_conditional_formatting`, `create_pivot_table` |
| **PowerPoint / Impress (`9`)** | `list_slides`, `manage_slide`, `edit_slide_text`, `format_shape`, `insert_slide_image`, `insert_slide_shape`, `insert_slide_chart`, `set_slide_effects`, `audit_slide_visuals` |
| **Preview & Verification (`4`)** | `prepare_changes`, `inspect_changes`, `apply_changes`, `discard_changes` |
| **Workflows, History & Fidelity (`4`)** | `check_compatibility`, `run_workflow_plan`, `list_task_history`, `recover_task` |

---

## Configuration & Security

- **Allowed Folders:** File operations (`open_document`, `open_visible`, `save_as`, `export_pdf`, image insertion, visual audit exports) canonicalize paths, block `..` traversal, UNC paths, alternate data streams, reserved device names, and remote URLs, and default to `%USERPROFILE%\Documents` and `<cwd>\test_docs`. Override with:
  - Environment variable: `OFFICE_MCP_ALLOWED_DIRS="C:\Path\One;D:\Path\Two"`
  - CLI flag: `office-mcp --allowed-dirs "C:\Path\One;D:\Path\Two"`
- **No Dialog Bypass:** Protected View documents remain read-only until you explicitly save an editable copy (`save_as`); blocking prompts are inspected read-only via `inspect_dialog` rather than clicked automatically.
- **Local Transport:** Runs over local `stdio` only (with loopback-only `127.0.0.1` UNO IPC for LibreOffice). Any document content returned in tool responses is sent to your configured AI client's model provider.

---

## Running Unit Tests

```powershell
uv run pytest -v
```

## License

[MIT](LICENSE)
