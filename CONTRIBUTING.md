# Contributing

Contributions are welcome.

## Local setup

```powershell
git clone https://github.com/vijay-ps/Office-Suite-MCP.git
cd Office-Suite-MCP
uv sync
uv run pytest -v
```

## Guidelines

- Keep all automated writes strictly guarded by target validation, region fingerprints, and `PathPolicy`.
- Do not add features that bypass Office security prompts, Protected View warnings, encryption, or blocking modal dialogs.
- Add or update unit tests under `tests/unit/` for contract, safety, preview, workflow, or capability changes.
- Keep tool schemas strictly typed in `src/office_mcp/contracts.py` (`StrictInput`, bounded reads, explicit error codes).
