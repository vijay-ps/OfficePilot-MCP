"""CLI diagnostics (`doctor`) and client onboarding (`init`) helpers for OfficePilot MCP."""

from __future__ import annotations

import json
import platform
import sys
from pathlib import Path
from typing import Any

from office_mcp import __version__
from office_mcp.adapters.lo_bridge import detect_libreoffice_version, find_libreoffice_install, get_lo_bridge
from office_mcp.adapters.mso_common import is_mso_app_installed
from office_mcp.builtin_assets import discover_builtin_templates
from office_mcp.safety import default_allowed_dirs


def collect_doctor_report() -> dict[str, Any]:
    """Inspect installed Office suites, UNO readiness, Python version, and allowed folders."""
    lo_install = find_libreoffice_install()
    bridge = get_lo_bridge()
    allowed = [str(p) for p in default_allowed_dirs()]
    templates = discover_builtin_templates()
    return {
        "package": "officepilot-mcp",
        "version": __version__,
        "platform": sys.platform,
        "os": platform.platform(),
        "python": sys.version.split()[0],
        "microsoft_office": {
            "word": is_mso_app_installed("winword.exe"),
            "excel": is_mso_app_installed("excel.exe"),
            "powerpoint": is_mso_app_installed("powerpnt.exe"),
        },
        "libreoffice": {
            "installed": lo_install is not None,
            "version": detect_libreoffice_version(),
            "soffice_path": str(lo_install[0]) if lo_install else None,
            "headed_port_2002_ready": bridge.is_port_ready(bridge.headed_port) if lo_install else False,
            "headless_port_2003_ready": bridge.is_port_ready(bridge.headless_port) if lo_install else False,
        },
        "allowed_dirs": allowed,
        "builtin_templates_count": len(templates),
    }


def build_client_config(client: str, allowed_dirs: str | None = None) -> dict[str, Any]:
    """Return ready-to-paste client configuration JSON or CLI command."""
    env_block = {"OFFICE_MCP_ALLOWED_DIRS": allowed_dirs} if allowed_dirs else None
    server_entry: dict[str, Any] = {"command": "uvx", "args": ["officepilot-mcp"]}
    if client == "antigravity":
        server_entry["disabled"] = False
    if env_block:
        server_entry["env"] = env_block

    if client == "claude-code":
        cmd = "claude mcp add officepilot -- uvx officepilot-mcp"
        if allowed_dirs:
            cmd = f'claude mcp add -e OFFICE_MCP_ALLOWED_DIRS="{allowed_dirs}" officepilot -- uvx officepilot-mcp'
        return {"client": client, "command": cmd, "config_path": "Claude Code CLI"}

    paths = {
        "antigravity": str(Path.home() / ".gemini" / "antigravity" / "mcp_config.json"),
        "claude-desktop": r"%APPDATA%\Claude\claude_desktop_config.json",
        "cursor": str(Path.home() / ".cursor" / "mcp.json"),
        "vscode": ".vscode/mcp.json",
        "codex": str(Path.home() / ".codex" / "config.toml"),
    }
    if client == "codex":
        toml_lines = ["[mcp_servers.officepilot]", 'command = "uvx"', 'args = ["officepilot-mcp"]']
        if allowed_dirs:
            toml_lines.append(f'env = {{ OFFICE_MCP_ALLOWED_DIRS = "{allowed_dirs}" }}')
        return {"client": client, "config_path": paths[client], "snippet": "\n".join(toml_lines)}

    root_key = "servers" if client == "vscode" else "mcpServers"
    return {
        "client": client,
        "config_path": paths.get(client, "mcp_config.json"),
        "snippet": json.dumps({root_key: {"officepilot": server_entry}}, indent=2),
    }
