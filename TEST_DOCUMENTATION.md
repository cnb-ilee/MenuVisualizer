# 🧪 Comprehensive Test Documentation & Verification Suite

> Complete breakdown of all **179 automated test cases** implemented for the **POS Menu Audit Tool** across Phase 1 (Parsers & Schema), Phase 2 (Universal Tree Converter & JSON Exporter), and Phase 3 (Flask Web Dashboard & Dual-Pane UI).

---

## 📊 Test Execution Summary

| Test Suite File | Component Tested | Test Count | Status | Execution Time |
| :--- | :--- | :---: | :---: | :---: |
| [`tests/test_schema.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_schema.py) | Schema Definitions & Node Builders (`core/schema.py`) | **42** | ✅ PASS | ~0.1s |
| [`tests/test_column_detector.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_column_detector.py) | Dynamic Header Scoring & Config Persistence (`parsers/column_detector.py`) | **22** | ✅ PASS | ~0.1s |
| [`tests/test_clover_parser.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_clover_parser.py) | Clover POS Multi-Sheet Extractor (`parsers/clover_parser.py`) | **19** | ✅ PASS | ~1.5s |
| [`tests/test_kwick_parser.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_kwick_parser.py) | KwickPOS Multi-Sheet Extractor (`parsers/kwick_parser.py`) | **30** | ✅ PASS | ~0.8s |
| [`tests/test_tree_converter.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_tree_converter.py) | 4-Tier Tree Hierarchy & JSON Exporter (`core/tree_converter.py`) | **43** | ✅ PASS | ~2.1s |
| [`tests/test_audit_engine.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_audit_engine.py) | Business Logic & POS Audit Engine (`core/audit_engine.py`) | **36** | ✅ PASS | ~0.5s |
| [`tests/test_app.py`](file:///c:/Users/SALES/OneDrive/Documents/MenuVisualizer/tests/test_app.py) | Flask Web Dashboard & REST API (`app/app.py`) | **25** | ✅ PASS | ~0.4s |
| **TOTAL** | **Full Pipeline, Audit Engine & Desktop/Web UI** | **217** | **100% PASS** | **~5.5s** |

---

## 🏃 How to Run the Tests

### 1. Run the Entire Suite (Recommended)
From PowerShell with the virtual environment activated:
```powershell
.\.venv\Scripts\python tests\run_all.py
```

### 2. Run Individual Test Suites
```powershell
.\.venv\Scripts\python tests\test_schema.py           # Core schema & builders (42 tests)
.\.venv\Scripts\python tests\test_column_detector.py  # Header scoring & config caching (22 tests)
.\.venv\Scripts\python tests\test_clover_parser.py    # Clover Excel parser & ffill (19 tests)
.\.venv\Scripts\python tests\test_kwick_parser.py     # KwickPOS parser & HTML unescape (30 tests)
.\.venv\Scripts\python tests\test_tree_converter.py   # Tree conversion & JSON export (43 tests)
.\.venv\Scripts\python tests\test_audit_engine.py     # Phase 4 Business audit & pricing vectors (36 tests)
.\.venv\Scripts\python tests\test_app.py              # Flask Web UI & REST API routes (25 tests)
```

---

## 📑 Detailed Breakdown of All 217 Tests

### Suite 1: Core Schema & Factory (`tests/test_schema.py` — 42 Tests)
Verifies the Single Source of Truth (`core/schema.py`) to guarantee that every node in the pipeline produces consistent, predictable dictionaries.

- **NodeType Enum Integrity (4 tests):**
  - Verifies `NodeType.ROOT == "root"`
  - Verifies `NodeType.CATEGORY == "category"`
  - Verifies `NodeType.ITEM == "item"`
  - Verifies `NodeType.MODIFIER_GROUP == "modifier_group"`
  - Verifies `NodeType.MODIFIER == "modifier"`
- **`build_node()` Structure & Attributes (9 tests):**
  - Confirms output is a standard Python `dict`.
  - Confirms mandatory keys exist: `'id'`, `'name'`, `'type'`, `'alt_name'`, `'details'`, `'children'`.
  - Verifies node ID and name match constructor arguments.
  - Verifies that node `type` is serialized as a plain string rather than an Enum object (critical for JSON serialization).
- **`build_node()` Defaults & Clean Initialization (3 tests):**
  - Verifies `alt_name` defaults to `None`.
  - Verifies `details` defaults to empty dict `{}`.
  - Verifies `children` defaults to empty list `[]`.
- **Specialized Details Builders (16 tests):**
  - `build_item_details()` initializes base price, cost, sku, printers, hidden, taxable, discountable, errors, extra_fields.
  - `build_modifier_details()` initializes price, required_qty, max_qty, errors.
  - `build_modifier_group_details()` initializes min_select, max_select, auto_popup.
- **Defensive Type Safety & Coercion (10 tests):**
  - Tests price string-to-float conversions, negative value handling, and None safe-fallbacks.

### Suite 2: Dynamic Column Detector (`tests/test_column_detector.py` — 22 Tests)
Verifies header scoring heuristics, canonical key mapping, and JSON caching.

### Suite 3: Clover POS Parser (`tests/test_clover_parser.py` — 19 Tests)
Verifies row-spanning `ffill()`, multi modifier group collection, and KDS printer assignment.

### Suite 4: KwickPOS Parser (`tests/test_kwick_parser.py` — 30 Tests)
Verifies multi-pass recursive HTML unescaping, Korean Hangul preservation, and relational linking.

### Suite 5: Universal Tree Converter (`tests/test_tree_converter.py` — 43 Tests)
Verifies 4-tier menu hierarchy generation, orphan fallbacks, and JSON exports.

### Suite 6: Business Audit Engine (`tests/test_audit_engine.py` — 36 Tests)
Verifies all Phase 4 business audit rules, anomaly detection, routing verifications, and pricing models.

- **Rule 1: Language Safety Check (8 tests):**
  - Detects Korean Hangul syllables (e.g. `'녹차'`).
  - Detects mixed bilingual phrases (e.g. `'5줄 세트 (5 Rolls Set)'`).
  - Detects individual Korean Jamo consonants/vowels (e.g. `'ㄱㄴㄷ'`).
  - Returns `False` for English names, numbers, symbols, and empty inputs.
  - Sets `details.has_korean = True` on matching nodes to guide UI font stacks.
- **Rule 2: Price Outlier Detection (4 tests):**
  - Computes peer category baseline using leave-one-out average to prevent outlier masking.
  - Confirms normal items are not falsely flagged.
  - Flags extreme anomalies (e.g. $45 vs $12 average) with `POTENTIAL_PRICE_ANOMALY`.
  - Confirms single-item categories do not generate false positives.
- **Rule 3: Kitchen & KDS Printer Routing Check (3 tests):**
  - Confirms items with assigned printers are not flagged.
  - Flags items with empty or missing printer stations with `MISSING_PRINTER_ROUTING`.
  - Sets audit severity to `'error'` to alert technician before go-live.
- **Rule 4: Combo / Modifier Integrity Check (4 tests):**
  - Flags items with combo keywords (`Combo`, `Set`, `세트`, `Choice`) that have 0 modifier groups with `POSSIBLE_MISSING_MODIFIERS`.
  - Confirms combo items with attached modifiers pass cleanly.
  - Confirms regular items without combo keywords pass without false positives.
- **Rule 5: Modifier Surcharge Threshold Check (2 tests):**
  - Verifies normal add-on choices ($1.50 <= $3.50 base) pass without errors.
  - Flags modifier choices exceeding parent item base price ($25.00 > $3.50) with `MODIFIER_EXCEEDS_BASE_PRICE`.
- **Multi-Channel Pricing Vectors (4 tests):**
  - Calculates Cash dual-pricing discount (-4% factor `0.96`).
  - Calculates Direct Online ordering buffer (+10% factor `1.10`).
  - Calculates Third-party delivery marketplace commission offset (+25% factor `1.25`).
  - Handles zero base price safely.
- **Tree-Wide Audit & Summary Rollup (6 tests):**
  - Traverses root, category, item, modifier group, and modifier tiers.
  - Attaches `details.audit_summary` at tree root with `total_issues`, `items_audited`, `items_with_issues`, and `issue_counts`.
- **Real POS Data End-to-End Audits (5 tests):**
  - Audits real Clover export (126 items, zero critical defects).
  - Audits real KwickPOS export (54 items, 141 Korean nodes detected, 54 missing printer routing notices, 1 price outlier identified on `5줄 세트 Mix & Match`).

### Suite 7: Flask Web Application & REST API (`tests/test_app.py` — 25 Tests)
Verifies dashboard routes, dynamic system switcher, tree inspection endpoints, pricing vector delivery, and on-demand refresh.

---

## 📈 Quality Assurance Checklist
- [x] All 217 tests passing without warnings or errors (100% pass rate).
- [x] Zero hardcoded column crashes on diverse POS vendor layouts.
- [x] Full preservation of Korean bilingual characters across all node tiers.
- [x] Zero text truncation formatting enforced for UI compatibility.
- [x] Phase 4 Business Audit Engine active: Language safety, Price outliers, Printer routing, Combo integrity, and Multi-channel pricing vectors.
- [x] Dual-pane UI and Desktop App updated with real-time audit warning badges and diagnostic panels.
  - Verifies `children` defaults to empty list `[]`.
- **`build_node()` Full Parameter Pass-through (4 tests):**
  - Verifies `alt_name` assignment.
  - Verifies `details` payload preservation.
  - Verifies `children` list nesting.
  - Verifies preservation of Korean characters (e.g. `기본 김밥`) in node names without corruption.
- **`build_item_details()` Validation (9 tests):**
  - Confirms item details returns a dictionary.
  - Checks presence of `'base_price'`, `'printers'`, `'errors'`.
  - Verifies numeric value mapping (`base_price == 4.50`).
  - Verifies printer list mapping (`['KDS']`).
  - Verifies default values (`errors == []`, `taxable == True`, `discountable == True`).
  - Verifies `extra_fields` dict is preserved for unmapped vendor columns.
- **`build_modifier_details()` Validation (4 tests):**
  - Checks price, required quantity, max quantity, and default empty error list.
- **`build_modifier_group_details()` Validation (4 tests):**
  - Checks `auto_popup` boolean flag, `min_select`, and `max_select` quantities.
- **Composition Test (5 tests):**
  - Builds a Category node with an embedded child Item node and asserts parent-child relationship, type nesting, and detail access.

---

### Suite 2: Column & Sheet Detector (`tests/test_column_detector.py` — 22 Tests)
Verifies the dynamic keyword scoring engine that future-proofs parsers against renamed Excel sheets and column headers.

- **Scoring Engine Tiers (5 tests):**
  - Exact match (`"Price"` vs keyword `"price"`) achieves maximum tier ($\ge 10$ points).
  - Whole-word match (`"Base Price"` containing `"price"`) achieves $\ge 5$ points.
  - Prefix match (`"Printer Labels"` starting with `"printer"`) achieves $\ge 4$ points.
  - Substring match (`"Default tax rates?"` containing `"tax"`) achieves $\ge 2$ points.
  - Anti-keyword penalty (`"Category Name"` penalised when matching for `"name"` with anti-keyword `"category"`).
- **Greedy Resolution & Extras Isolation (7 tests):**
  - Resolves semantic fields `'id'`, `'name'`, `'alt_name'`, `'price'`, `'cost'` against actual headers.
  - Verifies that columns already claimed cannot be reused by other fields (greedy allocation).
  - Isolates unmatched headers (e.g., `'Mystery Field'`) into `extras` for `details.extra_fields` preservation.
  - Asserts that no false warnings are emitted when all required fields are satisfied.
- **Missing Required Fields Diagnostics (3 tests):**
  - Tests resolution when a required field (e.g. `'barcode'`) is absent from the sheet.
  - Verifies that `WARNING` diagnostics are emitted for required missing columns.
  - Verifies that `INFO` diagnostics are emitted for optional missing columns.
- **Sheet Name Detection Simulation (3 tests):**
  - Resolves `'Menu Items'` to semantic `'items'`.
  - Resolves `'Modifier Options'` to semantic `'modifiers'`.
  - Moves unrelated sheets (e.g. `'Tax Rates'`) to `extras`.
- **Config Persistence in `BasePOSParser` (4 tests):**
  - Verifies JSON config file generation in temporary directory.
  - Asserts that saved config matches loaded data upon subsequent runs.
  - Checks inclusion of POS system name and ISO-8601 update timestamp.

---

### Suite 3: Clover Parser (`tests/test_clover_parser.py` — 19 Tests)
Verifies multi-sheet extraction and row-spanning resolution against real Clover export data (`Clover_POS_Export.xlsx`).

- **Structure & Contract (5 tests):**
  - Verifies result is a valid intermediate dictionary.
  - Asserts `system == 'Clover'`.
  - Asserts keys `'categories'`, `'modifier_groups'`, and `'items'` are present.
- **Entity Counts (3 tests):**
  - Confirms extraction of **16 categories**.
  - Confirms extraction of **14 modifier groups**.
  - Confirms extraction of **126 items**.
- **Data Quality & Types (4 tests):**
  - Asserts 0 items have blank or whitespace names.
  - Verifies all base prices are numeric (`int` or `float`).
  - Verifies `'printers'` is parsed as a Python list.
  - Verifies `'modifier_groups'` is parsed as a list of strings.
- **Referential Integrity (2 tests):**
  - Verifies that **every** modifier group referenced by an item exists in the modifier groups table (0 unresolved references).
  - Verifies that **every** item's category exists in the categories table.
- **Row-Spanning (ffill) Verification (1 test):**
  - Confirms that items spanning multiple rows have all their modifier groups gathered into a single item record (verifies **73 items** with multiple modifier groups).
- **Spot-Check: Americano Item (4 tests):**
  - Locates the `"Americano"` item.
  - Asserts base price is `$4.50`.
  - Asserts kitchen printer routing is `['KDS']`.
  - Confirms attachment of $\ge 3$ modifier groups (`'Choose your size'`, `'Milk Option'`, `'Hot or Iced'`, `'Espresso Shot'`).

---

### Suite 4: KwickPOS Parser (`tests/test_kwick_parser.py` — 30 Tests)
Verifies multi-sheet extraction, iterative HTML entity decoding, and Korean text preservation against real KwickPOS export data (`Kwick_POS_Export.xlsx`).

- **Structure & Contract (5 tests):**
  - Verifies dictionary structure, `system == 'KwickPOS'`, and mandatory keys.
- **Entity Counts (3 tests):**
  - Confirms extraction of **11 categories**.
  - Confirms extraction of **6 modifier groups**.
  - Confirms extraction of **54 items**.
- **HTML Entity Cleanup (4 tests):**
  - Verifies 0 residual entities (`&amp;`, `&lt;`, `&gt;`, `&quot;`) in item names.
  - Verifies 0 residual entities in category names.
  - Verifies 0 residual entities in modifier group names (e.g. `Mix & Match` decoded).
  - Verifies 0 residual entities in modifier option names.
- **Bilingual Name Preservation (2 tests):**
  - Asserts presence of Korean characters across items (**53 items** with Korean labels).
  - Asserts presence of Korean characters across categories (**11 categories** with Korean labels).
- **Data Quality & Referential Integrity (4 tests):**
  - Asserts 0 empty item names.
  - Verifies all prices are numeric.
  - Verifies all modifier group references resolve with 0 dangling pointers.
- **Modifier Option Integrity (2 tests):**
  - Verifies modifier groups have populated choices.
  - Verifies modifier option prices are numeric floats.
- **`clean_kwick_text()` Unit Tests (7 tests):**
  - Single-encoded entity: `"Mix &amp; Match"` $\to$ `"Mix & Match"`.
  - Double-encoded entity: `"Mix &amp;amp; Match"` $\to$ `"Mix & Match"`.
  - Triple-encoded entity: `"Mix &amp;amp;amp; Match"` $\to$ `"Mix & Match"`.
  - Whitespace and newline stripping: `"\n  Hello World  \n"` $\to$ `"Hello World"`.
  - Handles `None` input safely $\to$ `""`.
  - Handles `float("nan")` input safely $\to$ `""`.
  - Preserves Korean characters intact: `"세트 Set"` $\to$ `"세트 Set"`.
- **Spot-Check: 5줄 세트 Item (3 tests):**
  - Locates `"5줄 세트 (5 Rolls Set)"`.
  - Verifies `alt_name == "5줄 세트"`.
  - Confirms attachment of `'5 Gimbap Roll Set'` modifier group.

---

### Suite 5: Universal Tree Converter (`tests/test_tree_converter.py` — 43 Tests)
Verifies the construction of the 4-tier tree hierarchy, relational nesting, orphan category fallbacks, and real export generation.

- **4-Tier Hierarchy Verification with Synthetic Data (20 tests):**
  - **Level 0 Root:** Asserts `type == 'root'`, title contains system name, categories present.
  - **Level 1 Category:** Asserts `type == 'category'`, name matches, bilingual `alt_name` preserved.
  - **Level 2 Item:** Asserts `type == 'item'`, name matches, price equals `$3.50`, printers equal `['KITCHEN']`, `extra_fields` preserved (`{'Calories': '10'}`).
  - **Level 3 Modifier Group:** Asserts `type == 'modifier_group'`, group name matches, `auto_popup` flag preserved, child modifiers present.
  - **Level 4 Modifier:** Asserts `type == 'modifier'`, option names match (`'Regular'`, `'Large'`), prices match (`$0.00`, `$1.00`), children list is empty `[]`.
  - **Export to Disk:** Asserts JSON file is written to disk and serialized content matches in-memory tree.
- **Orphan & Fallback Handling (3 tests):**
  - Tests an item referencing an undeclared category name.
  - Asserts that a category node matching the item's category is created on the fly.
  - Confirms the orphan item is placed inside the category rather than being dropped.
- **Real Clover End-to-End Conversion (8 tests):**
  - Converts full Clover POS intermediate dictionary into a tree.
  - Confirms root node creation.
  - Asserts **16 categories** created in the tree.
  - Asserts all **126 items** are placed in the tree.
  - Verifies `"Americano"` item exists with **4 nested modifier groups**.
  - Verifies that all modifier group children are of type `NodeType.MODIFIER`.
  - Verifies automatic export to **`exports/clover_tree.json`**.
- **Real KwickPOS End-to-End Conversion (8 tests):**
  - Converts full KwickPOS intermediate dictionary into a tree.
  - Confirms root node creation.
  - Asserts **11 categories** created in the tree.
  - Asserts all **54 items** are placed in the tree.
  - Verifies `"5줄 세트 (5 Rolls Set)"` exists with nested `'5 Gimbap Roll Set'`.
  - Verifies modifier group contains **17 individual gimbap roll options**.
  - Verifies automatic export to **`exports/kwickpos_tree.json`**.

### Suite 6: Flask Web Application & REST API (`tests/test_app.py` — 23 Tests)
Verifies the Phase 3 web visualizer routes, dynamic POS loading, tree retrieval, and refresh endpoints.

- **Dashboard Interface Route (6 tests):**
  - Asserts `GET /` returns HTTP 200 OK.
  - Confirms HTML contains the application brand header.
  - Confirms HTML renders `#pos-select` POS switcher dropdown.
  - Confirms HTML renders `#search-input` global search box.
  - Confirms HTML renders `#tree-container` viewport.
  - Confirms HTML renders `#inspector-content` inspector pane.
- **Systems Registry API (4 tests):**
  - Asserts `GET /api/pos-systems` returns HTTP 200 OK.
  - Verifies JSON structure contains `systems` array.
  - Confirms `'clover'` system is registered.
  - Confirms `'kwickpos'` system is registered.
- **Clover Tree Retrieval API (4 tests):**
  - Asserts `GET /api/tree/clover` returns HTTP 200 OK.
  - Verifies root node `id == 'root'`.
  - Asserts tree contains **16 categories**.
  - Asserts all **126 Clover items** are present in the response.
- **KwickPOS Tree Retrieval API (4 tests):**
  - Asserts `GET /api/tree/kwickpos` returns HTTP 200 OK.
  - Verifies root node `id == 'root'`.
  - Asserts tree contains **11 categories**.
  - Asserts all **54 KwickPOS items** are present in the response.
- **Error Handling (2 tests):**
  - Asserts `GET /api/tree/unknown_pos_system` returns HTTP 404 Not Found.
  - Verifies response body contains descriptive error message.
- **Dynamic On-Demand Refresh API (3 tests):**
  - Asserts `POST /api/refresh/kwickpos` returns HTTP 200 OK.
  - Confirms response `success == True`.
  - Verifies response returns freshly re-parsed tree with root node.

---

## 📈 Quality Assurance Checklist
- [x] All 179 tests passing without warnings or errors.
- [x] Zero hardcoded column crashes on diverse POS vendor layouts.
- [x] Full preservation of Korean bilingual characters across all node tiers.
- [x] Zero text truncation formatting enforced for UI compatibility.
- [x] Automated JSON export to `exports/` verified and ready for Phase 3 web visualizer.
- [x] Flask interactive web visualizer operational with dual-pane layout, live search, and on-demand refresh.

