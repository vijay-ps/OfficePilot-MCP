# Changelog

## `0.6.1`

- **Cross-Platform Introspection Safety:** Guarded Windows-only imports (`winreg`, `pywin32`, `pythoncom`, `pywintypes`, `win32gui`) and made `STACOMExecutor` thread startup lazy so `officepilot-mcp` / `office-mcp` starts cleanly over `stdio` for tool-schema introspection in Linux containers (including Glama Dockerfile builds) while returning `APP_NOT_INSTALLED` if Windows desktop automation is invoked outside Windows.

## `0.6.0`

- **Rebranded to OfficePilot MCP:** Renamed the public distribution, CLI entrypoint, GitHub repository, Official MCP Registry server ID (`io.github.vijay-ps/officepilot-mcp`), and Glama listing to **OfficePilot MCP** (`officepilot-mcp` / `vijay-ps/OfficePilot-MCP`) to give the project a unique, easily searchable identity while keeping the `office-mcp` CLI alias and `office_mcp` Python module intact.

## `0.5.0`

- **Official MCP Registry Support (`server.json`):** Added `server.json` (`io.github.vijay-ps/office-suite-mcp`), `.github/workflows/publish-mcp.yml`, and the PyPI ownership verification marker in `README.md`.
- **LibreOffice Parity & Diagnostics:** Added explicit `USER_ACTION_REQUIRED` guard when attempting `create_pivot_table` while Calc `RecordChanges` is active, removed duplicate service handlers in `server.py`, and updated Calc/Impress `capabilities.py` notes to match verified UNO behavior (`RecordChanges`, guarded `XUndoManager`, session-stable IDs).
- **Live Slide Showcase (`docs/assets/slide_showcase.png`):** Added visual showcase in `README.md` rendered directly from live PowerPoint exports.

## `0.4.1`

- Aligned PyPI distribution metadata to `office-suite-mcp` (`office-suite-mcp` and `office-mcp` CLI entrypoints) with matching trusted-publishing release workflow checks.

## `0.4.0`

- **Inbuilt Templates, Themes, Layouts & Installed Fonts (`49` Tools):** Added `list_builtin_templates` and `apply_builtin_template`, optional `builtin_template` parameter on `open_document` and `open_visible`, full `SlideMaster.CustomLayouts` support in `manage_slide` (`two_content`, `section_header`, `title_only`, `3_column`, etc.), and Windows font registry lookup.
- **Native-Asset MCP Instructions:** Configured `MCPServer` instructions enforcing inbuilt Office/LibreOffice templates, themes, installed fonts, and native editable charts without AI-generated images, fake shape templates, or tool-attribution watermarks.
- **LibreOffice Feature Stability:** Guarded stub/missing shape enumeration in `find_shape` and ensured `undo_last` blocks safely with `UNDO_UNAVAILABLE` when a LibreOffice feature operation lacks a reliable undo fingerprint.

## `0.3.0`

- Added Calc cell comments, comparison/color-scale/data-bar conditional formatting, and native DataPilot pivots with sum, count, and average aggregation.
- Added Impress transitions, entrance animations, and PNG visual audits with aspect-ratio-preserving rendering.
- Reported unsupported safe undo for these new mutations and documented positional Impress identifiers.
- Added Windows CI for Python 3.11, 3.12, and 3.13, plus regression tests.
- Restricted source distributions to explicitly selected package files, unit tests, and public project metadata.

## `0.2.0`

- **Headless Default (`open_document`) + Explicit Headed Option:** New and opened files default to background headless automation (`headed=false`) across all six applications while preserving `open_visible` (`headed=true`) and attachment to open desktop windows.
- **Full LibreOffice UNO Parity:** Tested end-to-end on LibreOffice `26.8.3.1` with Writer formatting/tables/comments/Track Changes, Calc formula-injection safety, `summarize_range` (`>5,000`-cell sheets), native Impress charts (`insert_slide_chart`), PE version detection, cached UNO connections, and dual loopback ports (`2002` headed / `2003` headless).
- **Excel & PowerPoint Snapshot Undo:** Added fingerprint-guarded pre-mutation snapshots so `undo_last` works across Excel and PowerPoint without clobbering manual user edits (`UNDO_UNAVAILABLE` if modified).
- **Safe Dialog Inspection & Protected View Reads:** Added `inspect_dialog` (read-only Windows UI Automation prompt/button inspection) and read-only Protected View document access without bypassing security prompts.
- **Advanced Features & Rendered Visual Audit:** Added `summarize_range`, `manage_comments_and_changes`, `add_conditional_formatting`, `create_pivot_table`, `set_slide_effects`, and PNG-based `audit_slide_visuals` (powered by Pillow).
- **Documentation & Tool Count (`47` Tools):** Added [Tool reference](docs/TOOLS.md), [Recipes](docs/RECIPES.md), [How it works](docs/ARCHITECTURE.md), [Errors and gotchas](docs/GOTCHAS.md), and [Example prompts](examples/example_prompts.md).

## `0.1.0`

- Initial release supporting Microsoft Office (`Word`, `Excel`, `PowerPoint`) and LibreOffice (`Writer`, `Calc`, `Impress`) with explicit target binding, semantic previews (`prepare_changes`/`apply_changes`), cross-suite workflows (`run_workflow_plan`), compatibility checks, task history recovery, and canonical Windows path allowlists.
