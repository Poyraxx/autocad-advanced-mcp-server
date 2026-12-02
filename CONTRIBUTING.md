# Contributing to AutoCAD MCP Server

Thanks for taking the time to contribute! Bug reports, ideas and pull requests are all welcome.

## Ways to help

- **Report a bug.** Open an [issue](https://github.com/Poyraxx/autocad-advanced-mcp-server/issues/new/choose) with the *Bug report* form. Include your AutoCAD version, MCP client and the tool call that failed.
- **Suggest a feature.** Use the *Feature request* form. Describe what you want to do in AutoCAD, not only what to build.
- **Send code.** See below.

## Development setup

1. Use Windows with AutoCAD installed, and Python 3.10+.
2. Clone the repository and install it in a virtual environment:
   ```powershell
   python -m venv .venv
   .venv\Scripts\python -m pip install -e .
   ```
3. Start AutoCAD, open a drawing, and connect your MCP client (see the README), or start the server over HTTP for manual testing:
   ```powershell
   .venv\Scripts\python -m autocad_mcp --transport streamable-http --port 3001
   ```

## Project structure

| Path | Purpose |
|---|---|
| `autocad_mcp/server.py` | COM worker thread, helpers and all MCP tools |
| `autocad_mcp/__main__.py` | `python -m autocad_mcp` entry point |
| `pyproject.toml` | Package metadata and dependencies |

## Pull request guidelines

- **One topic per pull request.** Smaller PRs get reviewed faster.
- **Use the COM thread.** Every AutoCAD call must run inside `on_com(...)`. COM objects cannot be shared between threads.
- **Use variants for points.** Pass coordinates with `pt(x, y, z)` and arrays with `doubles(...)`.
- **Prefer language-independent commands.** Use `_.` prefixes (`_.LINE`, `_.ZOOM`) in `run_command` and AutoLISP.
- **Test against a running AutoCAD.** Mention the AutoCAD version you tested with, and check the result with `capture_view`.
- **Style.** Follow the existing Python style (4-space indent, type hints on tool arguments, a clear docstring for every tool: agents read it).

## Commit messages

Start with a short summary line of 72 characters or fewer, written as a command, e.g. `Add hatch tool`. If more detail is needed, add a blank line and then the details.

## Code of conduct

By taking part in this project, you agree to follow the [Code of Conduct](CODE_OF_CONDUCT.md).
