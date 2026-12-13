# How it works

Architecture, runtime isolation, state management, safety boundaries, and project layout for **OfficePilot MCP** (`officepilot-mcp`).

Back to the [main README](../README.md).

---

## System overview

```text
Antigravity / Claude / Cursor / Codex
        |  (local stdio, MCP JSON-RPC)
        v
+----------------------------------------------------+
|  MCP Server & Service Core (server.py)             |
|  - 53 typed Pydantic tools (contracts.py)          |
|  - TargetRegistry / PreviewManager / Fidelity      |
|  - WorkflowEngine / TaskHistoryStore / PathPolicy  |
+------------------+---------------------------------+
                   |
       +-----------+-------------------------+
       | (pywin32 COM STA threads)           | (stdio JSON-RPC -> loopback UNO TCP)
       v                                     v
+-------------------------------+   +-----------------------------------------+
| Microsoft Office Adapters     |   | LibreOffice UNO Bridge (lo_bridge.py)   |
| - Word / Excel / PowerPoint   |   | -> lo_uno_worker.py under LO Python     |
| - Live HWND windows OR        |   | -> 127.0.0.1:2002 (headed desktop GUI)  |
|   isolated headless hosts     |   | -> 127.0.0.1:2003 (headless temp prof.) |
+-------------------------------+   +-----------------------------------------+
```

---

## Key design choices

### 1. Explicit target binding and identity validation
Every open document receives a session-scoped `target_id` inside `TargetRegistry` bound to its suite, application, underlying `doc_key`, HWND, PID, and `headed` state.
Before every mutation:
- The adapter re-validates that the exact bound document still exists (`STALE_TARGET` if closed or restarted).
- Focus switches in Windows never silently redirect edits to another open window or similarly named file (`AMBIGUOUS_TARGET` / explicit target isolation).
- If an `expected_fingerprint` or prepared preview fingerprint no longer matches live content, the server rejects the edit with `TARGET_CHANGED`.

### 2. Dedicated COM STA threads and mutation serialization
- **COM Apartment Isolation:** Each Microsoft Office adapter (`WordAdapter`, `ExcelAdapter`, `PowerPointAdapter`) runs its own dedicated single-threaded apartment (`STACOMExecutor`) initialized via `pythoncom.CoInitialize()`, preventing cross-thread marshaling faults and isolating slow Word operations from Excel or PowerPoint.
- **Per-Application Serialization:** `MutationQueueManager` serializes writes per application key with a bounded `15.0s` lock timeout (`TIMEOUT` on contention) and retries transient `RPC_E_CALL_REJECTED` COM busy states in [mso_common.py](file:///F:/Vijay/Office-MCP/src/office_mcp/adapters/mso_common.py).

### 3. Headless default vs. live desktop windows
- `open_document(..., headed=False)` spawns an isolated invisible COM instance (`Visible=False` for Word/Excel, `WithWindow=0` for PowerPoint) or a dedicated headless LibreOffice instance on loopback `127.0.0.1:2003` with a temporary user profile (`%TEMP%/office_mcp_lo_headless`) so background work does not disrupt open user windows.
- `open_visible` and `attach_target` operate directly on visible desktop windows (`headed=True`), validating that the window is enabled and unblocked by modal dialogs via Windows UIA before mutating.
- When all headless documents in an isolated instance close (`close_target`) or the MCP server shuts down cleanly, the headless host exits automatically.

### 4. Out-of-process LibreOffice UNO worker
Python environments managed by `uv` typically do not bundle LibreOffice's C++ `uno` extension compiled for the exact system LibreOffice runtime. `LibreOfficeBridge` resolves the installed 64-bit LibreOffice directory (`find_libreoffice_install` via Windows Registry / `Program Files`), reads PE version metadata via `win32api.GetFileVersionInfo`, and launches `lo_uno_worker.py` under LibreOffice's own `python.exe` over private `stdin`/`stdout` JSON-RPC, keeping UNO desktop connections cached and probing loopback ports via TCP before issuing UNO calls.

---

## Security & privacy boundaries

- **Path canonicalization (`PathPolicy`):** File operations canonicalize paths and block UNC paths (`\\server\share`), URL schemes (`http://`, `file://`), parent traversal (`..`), alternate data streams (`:stream`), and Windows device names (`CON`, `PRN`, `AUX`, `NUL`, `COM1..9`, `LPT1..9`). Default allowlist is `%USERPROFILE%\Documents` (plus `.\test_docs` if present), configurable via `OFFICE_MCP_ALLOWED_DIRS` or `--allowed-dirs`.
- **Formula injection protection:** `write_range(..., value_mode="literal")` treats leading `=`, `@`, `+`, `-`, or `'` characters as literal text (`'@'` NumberFormat), preventing accidental formula execution during data transfers.
- **No security bypasses:** Protected View files are read-only (`PROTECTED_VIEW` on writes); password prompts, macro prompts, and modal dialogs are never clicked or bypassed automatically (`inspect_dialog` inspects prompts read-only).
- **Privacy boundary:** All Office/LibreOffice automation runs locally over `stdio` (plus `127.0.0.1` loopback for LibreOffice UNO). Any document text, cell values, or PNG slide exports returned in tool results are transmitted by your MCP host to your configured AI model provider.

---

## Project layout

```text
src/office_mcp/
  __init__.py          Package version (0.7.0)
  __main__.py          `python -m office_mcp` entrypoint
  server.py            FastMCP tool/prompt/resource registrations (53 tools) & OfficeMCPService
  audit_helpers.py     Template slots, slide auto-fix geometry, workbook audits, PDF->PNG stats
  cli_tools.py         `doctor` diagnostics and `init` client config generators
  contracts.py         Pydantic input models, ResponseEnvelope, ErrorCode enum
  capabilities.py      Per-suite & per-app capability declarations
  target_registry.py   Session-scoped target bindings & SHA-256 fingerprints
  preview_manager.py   Staged semantic change sets (prepare/inspect/apply/discard)
  workflow_engine.py   Multi-document DAG execution & source freshness checks
  task_history.py      Logical task records & fingerprint-guarded recovery
  fidelity.py          Cross-suite formula/chart/table/slide compatibility checks
  safety.py            PathPolicy, MutationQueueManager, AuditLogger, stderr logging
  ui/__init__.py       Win32 window enumeration & read-only UIA dialog inspection
  adapters/
    mso_common.py      COM STA executor, busy retries, window readiness checks
    mso_word.py        Word COM adapter (headed & headless + comments/Track Changes)
    mso_excel.py       Excel COM adapter (snapshot undo, CF, PivotTables, summaries)
    mso_powerpoint.py  PowerPoint COM adapter (SlideID, snapshot undo, transitions, Pillow audit)
    lo_bridge.py       LibreOffice install/version detection & UNO worker manager
    lo_adapters.py     Writer, Calc, and Impress unified adapters
    lo_uno_worker.py   Subprocess UNO handler running under LibreOffice Python
tests/unit/            Unit tests runnable anywhere (`uv run pytest -v`)
```

---

## Running tests

```powershell
uv run pytest -v
```
