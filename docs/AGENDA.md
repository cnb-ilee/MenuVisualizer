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

## Phase 2: Tree Converter & Audit Engine (Tree Converter ✅ COMPLETE)

- [x] Create `core/tree_converter.py` — converts any POS intermediate dict into the unified JSON tree.
  - Traversal order: Root → Category → Item → Modifier Group → Modifier.
  - POS-agnostic: works with any dict that follows the Stage 1 contract.
  - Preserves extra fields from parsers in `details.extra_fields`.
  - Automatic fallback placement for orphan/uncategorized items.
- [x] Add a **JSON export step**: converter writes the final tree to `exports/<system>_tree.json` before the UI reads it.
- [x] Create `core/audit_engine.py` — placeholder pass-through created; detailed audit rules deferred to a future phase per user preference.
- [x] Build comprehensive test suite in `tests/test_tree_converter.py` (43 tests, all passing; total test suite 156/156 passing).

> **Architecture Decision:** Tree Converter is decoupled from the UI. The web visualizer in Phase 3 reads directly from `exports/<system>_tree.json`.


---

## Phase 3: User Interface & Visual Tree Engine ✅ COMPLETE

- [x] Build `app/app.py` — Flask routes to serve the tree JSON to the UI.
- [x] Build `app/templates/index.html` — Dual-pane layout:
  - **Left pane:** Collapsible tree using native `<details>` / `<summary>` HTML elements (no JS framework needed).
  - **Right pane:** Dynamic metadata inspector — populates on node click.
- [x] Create `app/static/css/styles.css` using CSS Variables (`--font-family`, `--border-color`, `--bg-selected`).
  - Loads `Malgun Gothic` / `Noto Sans KR` / `Pretendard` font for Korean text safety.
  - Guarantees zero text truncation — uses `overflow-wrap: break-word; word-break: keep-all`.
- [x] Implement `app/static/js/tree.js` — click handler to bind left-pane node selection to the right-pane inspector, real-time live search, and on-demand Excel re-parsing.
- [x] Build comprehensive test suite in `tests/test_app.py` (23 tests, all passing; total test suite 179/179 passing).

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