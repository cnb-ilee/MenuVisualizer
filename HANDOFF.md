# Session handoff

Read this first in every new session; rewrite it at the end of a session when asked for a handoff.

Last updated: 2026-12-13

## Goal right now

Keep MenuVisualizer's local 3-stage POS menu audit and visualizer pipeline healthy on `main` while supporting cross-agent session handoffs.
Standing constraints: keep processing 100% local, keep audit rules only in `src/menu_visualizer/core/audit_engine.py` (never in parsers), keep UI decoupled from parsers via `exports/<system>_tree.json`, and never commit merchant data in `imports/` or generated files in `exports/`.
See [AGENTS.md](AGENTS.md) for architecture rules and [docs/TODO.md](docs/TODO.md) for the project roadmap.

## Where things stand

- Branch: `main`, app version 1.0.1 (tag `v1.0.1`, personal repo only; company repo is still at v1.0.0). `feature/menu-tree-editor` (WIP visual editor prototype, old pre-`src/` layout) exists on the personal repo only.
- 1.0.1: `reference/*.xlsx` are empty vendor templates (tracked again); tests and `--samples` use the made-up menus in `tests/fixtures/` (built by `build_test_menus.py`); fixed parser bugs ('None' text, leading zeros, blank Clover IDs) and blank-ID export.
- After 1.0.1: the AI menu converter skill and its docs moved out to CompanyAISkills (`skills/menu-ai-converter`). MenuVisualizer keeps only the JSON upload, documented in [docs/JSON_IMPORT_FORMAT.md](docs/JSON_IMPORT_FORMAT.md).
- Checks: `.venv\Scripts\python.exe tests\run_all.py` passed all 11 suites (Schema, Column Detector, Vendor Detector, Clover Parser, Clover Sort Order, KwickPOS Parser, Tree Converter, Audit Engine, Excel Exporter, Flask Web App, Cleanup Engine).

## Next steps

1. Pick the next feature or fix from [docs/TODO.md](docs/TODO.md) (or check `feature/menu-tree-editor` if continuing editor work).
2. Run `.venv\Scripts\python.exe tests\run_all.py` after any code changes before committing.

## Open questions

- Promoting 1.0.1 to the company repo is blocked: the release check rejects `.xlsx`, and the 2 templates plus 2 test menus are now tracked. The user has not yet decided on a reviewed exception for these 4 files.

## Gotchas

- Test runs rewrite the `updated_at` timestamp in `configs/*_column_map.json`; run `git checkout -- configs/` before committing.
- Always run Python commands and tests using `.venv\Scripts\python.exe` on Windows rather than global `python`.
- KwickPOS exports can contain double/triple-encoded HTML entities and full-price modifiers (not deltas); Clover exports use row-spanning items/modifier groups requiring forward-fill. See [AGENTS.md](AGENTS.md).
