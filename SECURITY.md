# Security Policy

## Supported versions

Only the latest version on the `main` branch receives security fixes.

## What this server can do

The server connects to the AutoCAD instance running under your Windows user through COM. Tools such as `execute_python`, `eval_lisp` and `run_command` run arbitrary Python, AutoLISP and commands inside your AutoCAD session, and AutoLISP and Python can read and write files on your computer.

Keep these points in mind:

- **Only connect MCP clients and agents you trust.** Any client connected to the server can change, save, overwrite and delete drawings and files that your Windows user can access.
- **Keep the server local.** The default stdio transport is not reachable over the network. If you use `--transport streamable-http` or `sse`, keep `--host 127.0.0.1` (the default) and do not expose the port.
- **Review what agents run.** Your MCP client can show you each tool call before it runs. Keep that confirmation on for `execute_python`, `eval_lisp` and `run_command`.

## Reporting a vulnerability

Please **do not open a public issue** for security problems.

Report it privately on GitHub instead: open the repository's **Security** tab and choose **Report a vulnerability**. Include:

- a description of the issue and its impact,
- steps to reproduce or a proof of concept,
- the affected commit or version.

You can expect a first response within a week. When a fix is released, you will be credited in the changelog, unless you prefer not to be.
