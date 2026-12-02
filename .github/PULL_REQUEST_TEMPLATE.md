## What does this change?

<!-- A short description. Link the issue it fixes, for example "Fixes #12". -->

## How was it tested?

- [ ] `pip install -e .` and `python -c "import autocad_mcp.server"` work
- [ ] Called the changed tools against a running AutoCAD (which version?)
- [ ] Checked the result with `capture_view` or in AutoCAD

## Checklist

- [ ] All COM calls go through `on_com(...)` (never from another thread)
- [ ] Points are passed as `pt(...)` / `doubles(...)` variants
- [ ] Tool docstrings explain units and arguments
- [ ] README updated if tools changed
