# Office Suite MCP

A local Windows [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server for controlling **already-open, visible desktop documents** in Microsoft Office (**Word**, **Excel**, **PowerPoint**) and LibreOffice (**Writer**, **Calc**, **Impress**) directly from your AI assistant while you watch and keep editing.

---

## Highlights

- **Live In-Place Editing:** Connects to your open desktop windows instead of rewriting closed files offline.
- **Target Isolation & Conflict Detection:** Binds explicitly to document windows and verifies region fingerprints so background focus changes or concurrent manual edits never modify the wrong file.
- **Preview & Verification:** Preview diffs before applying (`prepare_changes` / `inspect_changes` / `apply_changes` / `discard_changes`) and read back native state after edits.
- **Multi-App Workflows & Safe Recovery:** Chain reads and updates across documents (`run_workflow_plan`), inspect compatibility before cross-suite transfers (`check_compatibility`), and safely roll back supported steps (`recover_task`) without overwriting manual work.
- **Local & Typed:** Runs strictly over local `stdio` with 39 narrowly typed tools and configurable folder allowlists.

---

## Requirements

- **OS:** Windows 10 or Windows 11 (`64-bit`, interactive desktop session)
- **Python:** `3.11+` (`64-bit`) and [`uv`](https://docs.astral.sh/uv/)
- **Desktop Suite:** Microsoft Office `2019+` (Word, Excel, PowerPoint) and/or LibreOffice (Writer, Calc, Impress)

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

## Example Prompts

- *"List all my open Office documents and summarize the active Word report."*
- *"Preview replacing 'Q3 revenue' with 'Q4 revenue' in the Results paragraph of my open Word document, show me the diff, and apply after I confirm."*
- *"In my open Excel workbook, add a Profit column in `G2:G7` as `=E2-F2`, recalculate, and add a bar chart on the Summary sheet."*
- *"Update the Recommendations text box on slide 3 of my open PowerPoint deck and export a PDF copy to Documents."*
- *"Read the revenue summary from my open Excel sheet and insert it under the Summary heading in my open Word document."*

---

## LibreOffice Setup (Optional)

LibreOffice does not enable an external automation listener by default. To control already-open Writer, Calc, or Impress windows:

1. Install 64-bit LibreOffice (`C:\Program Files\LibreOffice\program\soffice.exe`).
2. Start LibreOffice with a local loopback UNO acceptor:
   ```powershell
   & "C:\Program Files\LibreOffice\program\soffice.exe" --accept="socket,host=127.0.0.1,port=2002;urp;"
   ```
3. Open your document visibly and ask your MCP client to list open targets.

---

## Available Tools (`39`)

| Category | Tools |
| --- | --- |
| **Discovery & Lifecycle** | `list_targets`, `get_capabilities`, `attach_target`, `open_visible`, `inspect_target`, `save_target`, `save_as`, `export_pdf`, `undo_last`, `close_target` |
| **Word / Writer** | `replace_text`, `insert_text`, `format_text`, `insert_table`, `edit_table`, `insert_image`, `set_page_layout` |
| **Excel / Calc** | `read_range`, `write_range`, `format_range`, `manage_sheet`, `sort_filter_range`, `create_chart`, `recalculate` |
| **PowerPoint / Impress** | `list_slides`, `manage_slide`, `edit_slide_text`, `format_shape`, `insert_slide_shape`, `insert_slide_image`, `insert_slide_chart` |
| **Preview & Verification** | `prepare_changes`, `inspect_changes`, `apply_changes`, `discard_changes` |
| **Workflows, History & Fidelity** | `check_compatibility`, `run_workflow_plan`, `list_task_history`, `recover_task` |

---

## Configuration & Security

- **Allowed Folders:** File operations (`open_visible`, `save_as`, `export_pdf`, image insertion) canonicalize paths, block `..` traversal, UNC paths, and remote URLs, and default to `%USERPROFILE%\Documents` and `<cwd>\test_docs`. Override with:
  - Environment variable: `OFFICE_MCP_ALLOWED_DIRS="C:\Path\One;D:\Path\Two"`
  - CLI flag: `office-mcp --allowed-dirs "C:\Path\One;D:\Path\Two"`
- **Local Transport:** Runs over local `stdio` only (no open network ports or remote servers). Any document content returned in tool responses is sent to your configured AI client's model provider.

---

## Running Unit Tests

```powershell
uv run pytest -v
```

## License

[MIT](LICENSE)
