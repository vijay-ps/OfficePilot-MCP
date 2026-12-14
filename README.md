# OfficePilot MCP

[![PyPI](https://img.shields.io/pypi/v/officepilot-mcp)](https://pypi.org/project/officepilot-mcp/)
[![Glama MCP Server](https://glama.ai/mcp/servers/vijay-ps/OfficePilot-MCP/badges/score.svg)](https://glama.ai/mcp/servers/vijay-ps/OfficePilot-MCP)
[![Windows CI](https://github.com/vijay-ps/OfficePilot-MCP/actions/workflows/ci.yml/badge.svg)](https://github.com/vijay-ps/OfficePilot-MCP/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/vijay-ps/OfficePilot-MCP)](https://github.com/vijay-ps/OfficePilot-MCP/releases)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](https://www.python.org/downloads/)
[![Platform Windows](https://img.shields.io/badge/platform-Windows%2010%2F11%20x64-0078D6.svg)](#requirements)
[![MCP Tools](https://img.shields.io/badge/MCP%20tools-53-6E56CF.svg)](docs/TOOLS.md)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

**OfficePilot MCP** controls **Microsoft Office** (**Word**, **Excel**, **PowerPoint**) and **LibreOffice** (**Writer**, **Calc**, **Impress**) locally on Windows over the [Model Context Protocol (MCP)](https://modelcontextprotocol.io/). Runs **headless in the background by default** to avoid window clutter, or attaches **visibly in place** to the documents you already have open side by side.

```text
> Read Q4 revenue from Calc, fill & hyperlink our Writer brief (with preview diff),
> then add an Impress chart & run a visual audit before saving.
```

![OfficePilot MCP live side-by-side Calc, Writer, and Impress demo](docs/assets/demo.gif)

<details>
<summary>Microsoft PowerPoint live showcase (built-in theme + native chart)</summary>

![OfficePilot MCP live PowerPoint presentation showcase](docs/assets/slide_showcase.png)

</details>

---

## Supported Applications & Parity

| Capability | Microsoft Office (`2019+`) | LibreOffice (`26.8+`) |
| --- | --- | --- |
| **Applications covered** | Word, Excel, PowerPoint | Writer, Calc, Impress |
| **Headless background mode (`open_document`)** | Word, Excel, PowerPoint | Writer, Calc, Impress |
| **Live visible window attach (`list_targets`, `open_visible`)** | Word, Excel, PowerPoint | Writer, Calc, Impress (`--accept` port `2002`) |
| **Preview-before-apply (`prepare_changes` / `apply_changes`)** | Yes (fingerprint-guarded) | Yes (fingerprint-guarded) |
| **Template slot filling (`inspect_template_slots`, `fill_template`)** | Word (`{{slot}}` & `ContentControls`), Excel (`NamedRanges`), PowerPoint | Writer, Calc (`NamedRanges`), Impress |
| **Workbook model audit (`audit_workbook`) & page PNG audit (`audit_page_layout`)** | Excel model audit; Word & Excel PDF->PNG overflow audit | Calc model audit; Writer & Calc PDF->PNG audit |
| **Safe undo (`undo_last`)** | Word `UndoRecord`; Excel writes/formats & PowerPoint shapes/slides snapshots | Writer, Calc, Impress (`XUndoManager` + guards) |
| **>5,000-cell spreadsheet summary (`summarize_range`) & `AutoFit` / Freeze Panes** | Excel (chunked, `autofit`, `freeze_panes`) | Calc (chunked, `autofit`, `freeze_panes`) |
| **Comments & Track Changes (`manage_comments_and_changes`)** | Word & Excel comments; Word Track Changes + accept/reject | Writer comments, Record Changes & accept/reject all; Calc cell comments |
| **Conditional formatting & PivotTables** | Excel (`add_conditional_formatting`, `create_pivot_table`) | Calc (comparison rules, color scales, data bars, DataPilot pivots) |
| **Slide transitions, animations, auto-fix & PNG visual audit** | PowerPoint (`set_slide_effects`, `audit_slide_visuals` `suggested_fixes`) | Impress transitions, entrance animations, native charts & PNG auto-fix audit |
| **Read-only Protected View & UIA `inspect_dialog`** | Yes (no prompt/security bypass) | N/A |

---

## Why OfficePilot MCP

- **Headless Default + Live Desktop Editing:** Opens new or existing documents silently in the background (`open_document`) without stealing focus, or switches to visible windows (`open_visible` / `headed=true`) and attaches directly to open desktop documents (`list_targets` / `attach_target`).
- **Never Edits the Wrong Window:** Binds explicitly by process/window identity and region SHA-256 fingerprints—changing window focus or editing manually never gets overwritten (`TARGET_CHANGED`, `AMBIGUOUS_TARGET`).
- **Preview & Snapshot Recovery:** Stage multi-step diffs cleanly with `prepare_changes` -> `inspect_changes` -> `apply_changes`, track multi-app runs in `list_task_history`, and undo supported changes via `undo_last` or `recover_task` (automatically refusing if you edited manually afterward).
- **Large Sheet & Visual Safety:** Bounded reads keep context lean; `summarize_range` aggregates `>5,000`-cell tables in chunks, and `audit_slide_visuals` renders slide PNGs to catch low contrast, overlapping shapes, or clipped text.
- **Strictly Local & Native:** Runs locally over `stdio` with **53** Pydantic-validated tools, **5** workflow MCP prompts, **2** documentation resources, built-in `.thmx`/`.potx`/`.otp` template & `{{slot}}` filling, literal formula-injection protection, and folder allowlists (`OFFICE_MCP_ALLOWED_DIRS`).

---

## Requirements

- **OS:** Windows 10 or Windows 11 (`64-bit`, interactive desktop session)
- **Python:** `3.11+` (`64-bit`) and [`uv`](https://docs.astral.sh/uv/)
- **Desktop Suite:** Microsoft Office `2019+` (`Word`, `Excel`, `PowerPoint`) and/or 64-bit LibreOffice (`26.8+` verified for `Writer`, `Calc`, `Impress`)

---

## Quick Start

### Option 1: Run zero-install from PyPI with `uvx`

```powershell
uvx officepilot-mcp doctor
uvx officepilot-mcp init --client antigravity
uvx officepilot-mcp --help
```

*(Check installed suites via `doctor`, print a ready-to-paste client config via `init`, or install permanently with `pip install officepilot-mcp`.)*

### Option 2: Clone and run locally with `uv`

```powershell
git clone https://github.com/vijay-ps/OfficePilot-MCP.git
cd OfficePilot-MCP
uv sync
uv run officepilot-mcp --help
```

---

## Connect to Your AI Client

### Google Antigravity (`~/.gemini/antigravity/mcp_config.json`)

```json
{
  "mcpServers": {
    "officepilot": {
      "command": "uvx",
      "args": ["officepilot-mcp"],
      "disabled": false
    }
  }
}
```

Or using a local clone with explicit allowed folders:

```json
{
  "mcpServers": {
    "officepilot": {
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
    "officepilot": {
      "command": "uvx",
      "args": ["officepilot-mcp"]
    }
  }
}
```

### Claude Code

```powershell
claude mcp add officepilot -- uvx officepilot-mcp
```

### Cursor / Windsurf / VS Code / Codex CLI / Other `stdio` Clients
Configure a standard `stdio` MCP server using:
- **Command:** `uvx`
- **Args:** `["officepilot-mcp"]`

*(Or set `command` to `<PATH_TO_REPO>\.venv\Scripts\python.exe` and `args` to `["-m", "office_mcp"]`.)*

---

## Documentation

| Page | What is in it |
| --- | --- |
| [Tool reference](docs/TOOLS.md) | All 53 tools, grouped by workflow stage with defaults and limits |
| [Recipes](docs/RECIPES.md) | Headless vs. live workflows, preview loops, >5k summarization, visual audits |
| [How it works](docs/ARCHITECTURE.md) | Architecture, COM STA & UNO isolation, security boundaries, layout |
| [Errors and gotchas](docs/GOTCHAS.md) | All 17 `error.code` types and Office/LibreOffice behaviors worth knowing |
| [Example prompts](examples/example_prompts.md) | Ready-to-run prompts across Word, Excel, PowerPoint, Writer, Calc, and Impress |
| [Changelog](CHANGELOG.md) | Release notes (`0.1.0` – `0.7.2`) |

---

## LibreOffice Setup

LibreOffice runs via a local loopback (`127.0.0.1`) UNO bridge (port `2003` with an isolated temp profile for headless calls, and port `2002` for visible desktop windows):

- **Automatic launch:** Calling `open_document` (headless) or `open_visible` (headed) launches LibreOffice automatically when 64-bit LibreOffice (`C:\Program Files\LibreOffice\program\soffice.exe`) is installed.
- **Attaching to already-open desktop windows:** Start LibreOffice with a local UNO acceptor:
  ```powershell
  & "C:\Program Files\LibreOffice\program\soffice.exe" --accept="socket,host=127.0.0.1,port=2002;urp;"
  ```

---

## Configuration & Security

- **Allowed Folders:** File operations (`open_document`, `open_visible`, `save_as`, `export_pdf`, image insertion, visual audit exports) canonicalize paths, reject `..` traversal, UNC shares, alternate data streams, reserved Windows device names, and remote URLs, and default to `%USERPROFILE%\Documents` and `<cwd>\test_docs`. Override with:
  - Environment variable: `OFFICE_MCP_ALLOWED_DIRS="C:\Path\One;D:\Path\Two"`
  - CLI flag: `officepilot-mcp --allowed-dirs "C:\Path\One;D:\Path\Two"`
- **No Dialog or Security Bypass:** Protected View documents stay read-only (`PROTECTED_VIEW` on writes) until saved as an editable copy via `save_as`; blocking modal dialogs are inspected read-only via `inspect_dialog` and never clicked automatically.
- **Local Transport & Privacy:** Runs over local `stdio` only (no open remote ports). Any document content returned in tool responses is passed to your MCP host's configured AI model provider.

---

## Glama MCP Listing

Browse the indexed server card, inspect all 53 tools and quality score, or test tool schemas online via [MCP Inspector](https://glama.ai/mcp/inspector) on the [OfficePilot MCP Glama listing](https://glama.ai/mcp/servers/vijay-ps/OfficePilot-MCP):

<a href="https://glama.ai/mcp/servers/vijay-ps/OfficePilot-MCP">
  <img width="380" height="200" src="https://glama.ai/mcp/servers/vijay-ps/OfficePilot-MCP/badge" alt="OfficePilot MCP server" />
</a>

---

## Running Unit Tests & Contributing

```powershell
uv run pytest -v
```

See [CONTRIBUTING.md](CONTRIBUTING.md) and [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE)

<!-- mcp-name: io.github.vijay-ps/officepilot-mcp -->
