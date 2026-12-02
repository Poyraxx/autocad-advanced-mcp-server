# AutoCAD MCP Server

An MCP server that lets AI agents (Claude Code, Codex, Cursor, ...) control a running **AutoCAD on Windows** through AutoCAD's COM/ActiveX automation API.

It works with any AutoCAD that exposes COM (`AutoCAD.Application`), including AutoCAD 2027. No AutoCAD plug-in is needed: start AutoCAD, open a drawing, connect the client.

## Tools

| Area | Tools |
| --- | --- |
| Session | `autocad_status`, `new_document`, `open_document`, `activate_document`, `save_document`, `close_document` |
| Drawing | `draw_line`, `draw_polyline`, `draw_rectangle`, `draw_circle`, `draw_arc`, `draw_text`, `add_dimension`, `insert_block` |
| Query and edit | `list_entities`, `get_entity`, `set_entity_properties`, `transform_entity`, `delete_entities` |
| Layers, blocks, variables | `list_layers`, `set_layer`, `list_blocks`, `get_variables`, `set_variables` |
| View and output | `zoom`, `capture_view` (screenshot returned as an image), `export_pdf` |
| Full access | `run_command` (any command line input), `eval_lisp` (AutoLISP / Visual LISP with the result returned), `execute_python` (Python against the whole ActiveX object model) |

The three full-access tools mean nothing in AutoCAD is out of reach: anything you can type, script in AutoLISP or do through ActiveX is available to the agent.

## How it works

- All COM calls run on one dedicated STA thread that owns the AutoCAD connection.
- Calls that AutoCAD rejects while busy (`RPC_E_CALL_REJECTED`) are retried automatically.
- `eval_lisp` sends the expression through `SendCommand`, catches errors with `vl-catch-all-apply`, and returns the printed result through a temporary file.
- `capture_view` uses `PrintWindow`, so the screenshot works even when AutoCAD is behind other windows.

## Install

Requires Windows, Python 3.10+, and AutoCAD running as the same Windows user.

```powershell
git clone <this repository>
cd autocad-advanced-mcp-server
python -m venv .venv
.venv\Scripts\python -m pip install -e .
```

## Connect a client

Claude Code:

```powershell
claude mcp add --scope user autocad -- "C:\path\to\autocad-advanced-mcp-server\.venv\Scripts\python.exe" -m autocad_mcp
```

Codex (`~/.codex/config.toml`):

```toml
[mcp_servers.autocad]
command = 'C:\path\to\autocad-advanced-mcp-server\.venv\Scripts\python.exe'
args = ["-m", "autocad_mcp"]
```

The default transport is stdio. For HTTP clients:

```powershell
.venv\Scripts\python -m autocad_mcp --transport streamable-http --port 3001
```

## Configuration

| Variable | Default | Purpose |
| --- | --- | --- |
| `AUTOCAD_PROGID` | `AutoCAD.Application.26,AutoCAD.Application` | COM ProgIDs to try, comma separated |
| `AUTOCAD_MCP_TIMEOUT` | `120` | Seconds to wait for AutoCAD before a call times out |

## Notes

- If a call times out, AutoCAD is usually showing a dialog or running a command; finish or cancel it in AutoCAD.
- `run_command` sends text exactly like typing. Use `_.` prefixed command names (`_.LINE`, `_.ZOOM`) so they work in every AutoCAD language.
- `execute_python` and `eval_lisp` run arbitrary code inside your AutoCAD session. Only connect agents you trust.
- AutoCAD 2027 also ships Autodesk's own MCP server (`AutoCAD-MCP-Server-2027.bundle`). It serves the built-in Autodesk Assistant. This project is independent of it.

## Contributing

Bug reports, ideas and pull requests are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md) and the [Code of Conduct](CODE_OF_CONDUCT.md). Report security issues privately as described in [SECURITY.md](SECURITY.md). Changes are listed in [CHANGELOG.md](CHANGELOG.md).

## License

[MIT](LICENSE) © 2026 Poyraxx
