# Session handoff

Read this first in every new session; rewrite it at the end of a session when asked for a handoff.

Last updated: 2026-12-06

## Goal right now

Keep MenuVisualizer's local 3-stage POS menu audit and visualizer pipeline healthy on `main` while supporting cross-agent session handoffs.
Standing constraints: keep processing 100% local, keep audit rules only in `src/menu_visualizer/core/audit_engine.py` (never in parsers), keep UI decoupled from parsers via `exports/<system>_tree.json`, and never commit merchant data in `imports/` or generated files in `exports/`.
See [AGENTS.md](AGENTS.md) for architecture rules and [docs/TODO.md](docs/TODO.md) for the project roadmap.

## Where things stand

- Branch: `main`, starting from a single initial-release commit tagged `v1.0.0` (2026-12-13); app version 1.0.0. `feature/menu-tree-editor` (WIP visual editor prototype, one commit on top of `main`) exists on the personal repo only.
- Done: Cross-agent session handoff support is in [AGENTS.md](AGENTS.md) and `HANDOFF.md`.
- Checks: `.venv\Scripts\python.exe tests\run_all.py` passed all 11 suites (Schema, Column Detector, Vendor Detector, Clover Parser, Clover Sort Order, KwickPOS Parser, Tree Converter, Audit Engine, Excel Exporter, Flask Web App, Cleanup Engine).

## Next steps

1. Pick the next feature or fix from [docs/TODO.md](docs/TODO.md) (or check `feature/menu-tree-editor` if continuing editor work).
2. Run `.venv\Scripts\python.exe tests\run_all.py` after any code changes before committing.

## Open questions

None.

## Gotchas

- Always run Python commands and tests using `.venv\Scripts\python.exe` on Windows rather than global `python`.
- KwickPOS exports can contain double/triple-encoded HTML entities and full-price modifiers (not deltas); Clover exports use row-spanning items/modifier groups requiring forward-fill. See [AGENTS.md](AGENTS.md).
