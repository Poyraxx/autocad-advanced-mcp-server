# Changelog

All notable changes to AutoCAD MCP Server are documented here. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/).

## [0.1.0] — 2026-12-02

### Added
- First public release: MCP server that controls a running AutoCAD on Windows through COM automation.
- Session tools: `autocad_status`, `new_document`, `open_document`, `activate_document`, `save_document`, `close_document`.
- Drawing tools: lines, polylines, rectangles, circles, arcs, text and MText, dimensions and block inserts.
- Query and edit tools: list and inspect entities, set properties, move / rotate / scale / mirror, delete.
- Layers, blocks and system variables.
- `zoom`, `capture_view` (screenshot returned as an image) and `export_pdf`.
- Full-access tools: `run_command`, `eval_lisp` (AutoLISP / Visual LISP with results and errors returned) and `execute_python` (whole ActiveX object model).
- stdio, Streamable HTTP and SSE transports.

[0.1.0]: https://github.com/Poyraxx/autocad-advanced-mcp-server/releases/tag/v0.1.0
