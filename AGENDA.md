# Project Agenda: POS Menu Auditor

## Phase 1: Foundation & Data Normalization ✅ COMPLETE

### 1a. Schema Definition (Do First — Everything Depends on This)
- [x] Create `core/schema.py` as the **single source of truth** for the unified JSON tree structure.
- [x] Define `NodeType` enum: `category`, `item`, `modifier_group`, `modifier`.
- [x] Define the `build_node()` factory function to create standard node dicts.

### 1b. Parser Infrastructure
- [x] Create `parsers/base_parser.py` — `BasePOSParser` abstract class with a single required method: `parse(file_path) -> dict`.
- [x] Write `parsers/clover_parser.py` — Clover-specific extractor:
  - Reads sheets: `Items`, `Modifier Groups`, `Categories`.
  - Handles **row-spanning** using `ffill()` on `Clover ID` and `Name` columns.
- [x] Write `parsers/kwick_parser.py` — KwickPOS-specific extractor:
  - Reads sheets: `Category`, `Items`, `Global Modifiers`.
  - Includes `clean_kwick_text(s)` — iterative `html.unescape()` + whitespace normalization.
  - Preserves bilingual names (e.g., `세트 Set`) in `name`; Korean-only in `alt_name`.

### 1b+. Dynamic Detection & Future-Proofing ✅ COMPLETE
- [x] Create `parsers/column_detector.py` — generic keyword-scoring engine for dynamic column and sheet name detection.
- [x] Add auto-detection & fallback resolution to `CloverParser` and `KwickPOSParser`.
- [x] Add config persistence (`configs/<system>_column_map.json`) to cache resolved mappings and allow manual overrides.
- [x] Capture unmatched columns in `details.extra_fields` to prevent data loss when new columns appear.
- [x] Build comprehensive test suite in `tests/test_column_detector.py` (22 tests, all passing; total test suite 113/113 passing).


### 1c. Intermediate Dictionary Format
Each parser outputs a structured dictionary. **Parsers do NOT apply audit rules — that happens in Stage 2.**
```json
{
  "system": "KwickPOS",
  "categories": [{ "id": 1, "name": "세트 Set", "alt_name": null }],
  "modifier_groups": [
    {
      "name": "5 Gimbap Roll Set",
      "modifiers": [{ "name": "Egg Gimbap", "alt_name": "계란 김밥", "price": 19.24 }]
    }
  ],
  "items": [
    {
      "id": 5, "category": "세트 Set", "name": "5줄 세트 (5 Rolls Set)",
      "alt_name": "5줄 세트", "price": 0.0, "modifier_groups": ["5 Gimbap Roll Set"]
    }
  ]
}
```

---

## Phase 2: Tree Converter & Audit Engine

- [ ] Create `core/tree_converter.py` — converts any POS intermediate dict into the unified JSON tree.
  - Traversal order: Root → Category → Item → Modifier Group → Modifier.
  - POS-agnostic: works with any dict that follows the Stage 1 contract.
- [ ] Create `core/audit_engine.py` — applies all audit rules **after** tree is built:
  - **Rule 1 – Language Safety:** Flag if text contains Korean chars but font override not set.
  - **Rule 2 – Price Outlier:** Flag item if `price > category_avg * 2.5` → `POTENTIAL_PRICE_ANOMALY`.
  - **Rule 3 – Missing Printer Routing:** Flag item if `printers` is null/empty → `MISSING_PRINTER_ROUTING`.
  - **Rule 4 – Missing Modifiers:** Flag item if name contains "Combo/Choice/Size" but no modifier groups → `POSSIBLE_MISSING_MODIFIERS`.
- [ ] Add a **JSON export step**: converter writes the final tree to `exports/<system>_tree.json` before the UI reads it.

> **Architecture Decision:** Audit rules must live in `audit_engine.py` — NOT inside the parsers. Parsers extract data only. This keeps parsers simple and makes the audit engine reusable for all POS systems.

---

## Phase 3: User Interface & Visual Tree Engine

- [ ] Build `app/app.py` — Flask routes to serve the tree JSON to the UI.
- [ ] Build `app/templates/index.html` — Dual-pane layout:
  - **Left pane:** Collapsible tree using native `<details>` / `<summary>` HTML elements (no JS framework needed).
  - **Right pane:** Dynamic metadata inspector — populates on node click.
- [ ] Create `app/static/css/styles.css` using CSS Variables (`--main-font-size`, `--tree-width`, `--error-color`).
  - Must load `Malgun Gothic` / `Noto Sans KR` font for Korean text safety.
  - Must guarantee zero text truncation — use `white-space: normal; word-break: break-word`.
- [ ] Implement `app/static/js/tree.js` — click handler to bind left-pane node selection to the right-pane inspector.
- [ ] Add visual error indicators (red highlight / badge) for nodes with audit flags in `details.errors`.

> **Technology Decision:** Flask + HTML/CSS/JS is the **primary visualizer**. `tree_viewer.py` (Tkinter) is retained as a legacy smoke-test tool only and will NOT be extended.

---

## Phase 4: Business Logic & Financial Projections

- [ ] Implement calculation hooks for pricing vectors (applied to `base_price`):
  - Cash Discount: `base * 0.96`
  - Online Ordering: `base * 1.10`
  - Third-Party Delivery: `base * 1.25`
- [ ] Write threshold verification: flag if child modifier price exceeds parent item base price.
- [ ] Build a dual-pricing schema display toggle in the UI (show Credit vs. Cash price).

---

## Phase 5: Scaling & Expansion

- [ ] Author `parsers/toast_parser.py` for Toast POS exports.
- [ ] Optimize tree rendering for menus with 500+ nodes.
- [ ] Add a batch mode: process multiple Excel files in one run → one combined tree output.