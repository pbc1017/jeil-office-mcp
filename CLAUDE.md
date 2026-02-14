# jeil-office-mcp

Claude Code Plugin Marketplace for construction company (제일환경) office automation.

## Project Structure

- `plugins/jeil-office/servers/` — Python MCP servers (FastMCP + uv)
- `plugins/jeil-office/commands/` — Slash commands (markdown)
- `plugins/jeil-office/skills/` — Agent skills (markdown)
- `plugins/jeil-office/agents/` — Sub-agents (markdown)

## Conventions

- Python 3.11+, FastMCP for all MCP servers
- `from __future__ import annotations` in all Python files
- Type hints everywhere, Pydantic for validation
- All tools return `dict` with `success: bool` and `message: str`
- Platform-specific code guarded by `sys.platform == "win32"` checks

## MCP Servers

- **jeil-excel**: Excel automation (openpyxl) — 28 tools
- **jeil-cad**: AutoCAD/DXF (ezdxf + pywin32 COM) — 18 tools
- **jeil-pdf**: PDF manipulation (pypdf) — 10 tools

## Development

```bash
cd plugins/jeil-office/servers
uv sync
uv run pytest ../../tests/
```
