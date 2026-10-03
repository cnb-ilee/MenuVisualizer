# TODO List

## `core/schema.py` — Unified Schema (Start Here)
- [ ] Define `NodeType` string constants or `Enum` for `category`, `item`, `modifier_group`, `modifier`.
- [ ] Write `build_node(id, name, node_type, alt_name=None, details=None, children=None)` factory function.
- [ ] Document the full intermediate dictionary format that all parsers must output.

## `parsers/base_parser.py` — Abstract Base Class
- [ ] Define `BasePOSParser` with a single abstract method: `parse(file_path: str) -> dict`.
- [ ] All parser classes (`CloverParser`, `KwickPOSParser`, `ToastParser`) must extend this class.

## `parsers/clover_parser.py` — Clover Extractor
- [ ] Read sheets: `Items`, `Modifier Groups`, `Categories`.
- [ ] Handle **row-spanning**: items with multiple modifier groups span multiple rows — use `forward-fill` (`ffill()`) on `Clover ID` and `Name` columns.
- [ ] Build modifier group lookup dict keyed by `Modifier Group Name`.
- [ ] Resolve item → modifier group links via the `Modifier Groups` column in the `Items` sheet.
- [ ] Output the standard intermediate dictionary (`system`, `categories`, `items`, `modifier_groups`).

## `parsers/kwick_parser.py` — KwickPOS Extractor
- [ ] Read sheets: `Category`, `Items`, `Global Modifiers`.
- [ ] Write `clean_kwick_text(s: str) -> str` utility:
  - Strip HTML entities (`&amp;`, `&amp;amp;`, etc.) using `html.unescape()` applied repeatedly until stable.
  - Strip leading/trailing whitespace and internal newline characters.
- [ ] Handle bilingual name format (e.g., `세트 Set`) — store full string in `name`, do not split.
- [ ] Build modifier group lookup keyed by `Group Name`.
- [ ] Output the standard intermediate dictionary.

## `core/tree_converter.py` — POS-Agnostic Tree Builder
- [ ] Accept any intermediate dict (from any parser) and output the unified JSON tree.
- [ ] Traversal order: Root → Category → Item → Modifier Group → Modifier.
- [ ] Use `build_node()` from `schema.py` for every node to enforce consistency.
- [ ] Write the finished tree to `exports/<system>_tree.json` automatically.

## `core/audit_engine.py` — Validation Rule Engine
- [ ] **Rule 1 – Language Safety:** Detect Korean Unicode range (`\uAC00`–`\uD7A3`) and flag if present.
- [ ] **Rule 2 – Price Outlier:** Calculate category average price; flag items where `price > avg * 2.5` → append `POTENTIAL_PRICE_ANOMALY` to `details.errors`.
- [ ] **Rule 3 – Missing Printer Routing:** Flag items with empty/null `printers` → `MISSING_PRINTER_ROUTING`.
- [ ] **Rule 4 – Missing Modifiers:** Flag items whose names contain keywords (`Combo`, `Choice`, `Size`, `Set`) but have zero children → `POSSIBLE_MISSING_MODIFIERS`.
- [ ] ⚠️ Audit rules MUST run after the tree is built — NOT inside parsers.

## `app/` — Flask Web Visualizer (Phase 3)
- [ ] `app/app.py`: Serve the converted tree JSON via a `/tree` endpoint.
- [ ] `app/templates/index.html`: Dual-pane layout — left collapsible tree, right metadata inspector.
- [ ] `app/static/css/styles.css`: Use CSS Variables; load `Noto Sans KR` for Korean font safety; enforce `word-break: break-word` to prevent text truncation.
- [ ] `app/static/js/tree.js`: Click handler to populate right pane from left-pane node selection.
- [ ] Add red highlight / error badge for nodes that have entries in `details.errors`.

## Infrastructure
- [ ] Add `exports/` and `imports/` to `.gitignore`.
- [ ] Keep `requirements.txt` updated via `.venv/Scripts/pip freeze > requirements.txt` after any new install.
- [ ] Retain `tree_viewer.py` and `main.py` as Tkinter smoke-test tools — do NOT extend them for Phase 2+ features.