# 📋 MenuVisualizer — Manual & Automated Testing Guide

This guide provides a comprehensive checklist and step-by-step instructions for testing all recent features, UI behaviors, and ingestion pipelines in **MenuVisualizer**.

---

## 🚀 Quick Start: Launching the Application

1. **Start the Web Dashboard**:
   - Double-click **`MenuVisualizer.bat`** (Windows Explorer), **OR**
   - Run in PowerShell:
     ```powershell
     .\.venv\Scripts\python.exe run.py
     ```
2. **Access the Web Dashboard**:
   - Open your browser to: [http://localhost:5000](http://localhost:5000)

---

## 🧪 Testing Checklist Matrix

| # | Test Area | Feature / Capability | Status |
| :---: | :--- | :--- | :---: |
| **1** | **JSON Ingestion** | Direct `.json` menu tree upload via **📂 Import** | [ ] |
| **2** | **JSON Ingestion** | Invalid/corrupted `.json` file rejection & error toast | [ ] |
| **3** | **Auto-Discovery** | Detection of `*_tree.json` files in `exports/` | [ ] |
| **4** | **Live Refresh** | Disk reload & re-audit via **↻** button | [ ] |
| **5** | **DaOn Kitchen Menu** | 6 categories, 37 items, and scoped modifier groups | [ ] |
| **6** | **Tree Display (TODO-8)** | Visual strikethrough & `[INACTIVE]` badge on hidden items | [ ] |
| **7** | **Tree Display (TODO-8)** | `[EMPTY]` badge on childless categories or modifier groups | [ ] |
| **8** | **Inspector (TODO-8)** | Amber warning banner on inactive items | [ ] |
| **9** | **Search UX (TODO-7)** | Search query filtering with parent category context lifting | [ ] |
| **10** | **Search UX (TODO-7)** | Selection persistence and center-scroll on `Esc` or `×` clear | [ ] |
| **11** | **Excel Ingestion** | Clover POS (`.xlsx`) drag & drop and auto-detection | [ ] |
| **12** | **Excel Ingestion** | KwickPOS (`.xlsx`) drag & drop and auto-detection | [ ] |
| **13** | **Export Engine** | Dual Pricing price sheet Excel download | [ ] |
| **14** | **Storage Maintenance** | Auto-cleanup of imports/exports older than 7 days at start and exit | [ ] |
| **15** | **Automated Suite** | Full 11-suite automated test pass (`tests/run_all.py`) | [ ] |

---

## 📝 Step-by-Step Test Scenarios

### Test 1: Direct `.json` Menu Tree Upload
* **Objective:** Verify that native `.json` files can be directly uploaded and visualized without converting through Excel first.
* **Steps:**
  1. Open [http://localhost:5000](http://localhost:5000).
  2. Click the **📂 Import** button in the header (or drag-and-drop a `.json` file into the tree pane).
  3. Browse to and select: `MenuSamples/daon_kitchen_tree.json`.
* **Expected Results:**
  - A green toast message appears: `Successfully loaded JSON menu "DaOn Kitchen"!`
  - The vendor banner updates to: `📄 DaOn Kitchen`.
  - The tree populates with 6 categories: `Starters`, `Signature Tacos`, `Kimbap`, `Rice Bowls`, `Noodles`, `Grills & Specials`.
  - The Stats Bar displays 37 items and 0 audit errors.

---

### Test 2: Invalid JSON Rejection
* **Objective:** Ensure corrupted or non-tree JSON files show clear error feedback instead of crashing.
* **Steps:**
  1. Click **📂 Import**.
  2. Select an arbitrary non-menu `.json` file (e.g., `package.json` or create a temporary file with `{ "hello": "world" }`).
* **Expected Results:**
  - A red error toast is displayed: `Invalid Menu Tree JSON: root object must be a dictionary with a 'children' array.`
  - The existing loaded menu remains intact and uncorrupted.

---

### Test 3: Standalone JSON Auto-Discovery in `exports/`
* **Objective:** Verify that any `*_tree.json` located in the `exports/` directory appears in the POS system dropdown.
* **Steps:**
  1. Ensure `exports/daon_kitchen_tree.json` is present.
  2. Refresh the browser page (`F5`) or click the **↻** button.
  3. Open the top-left **POS System** dropdown.
* **Expected Results:**
  - The dropdown includes: `📄 DaOn Kitchen (daon_kitchen_tree.json)`.
  - Selecting it immediately loads the menu tree without needing to re-upload.

---

### Test 4: Live Disk Refresh (`↻`)
* **Objective:** Verify that changes made to a JSON file on disk can be reloaded on the fly.
* **Steps:**
  1. Open `exports/daon_kitchen_tree.json` in a text editor.
  2. Modify the price of `"CRISPY CHICKEN"` from `12.5` to `13.50`.
  3. Save the file.
  4. In the web dashboard, click the **↻** button next to the system dropdown.
* **Expected Results:**
  - Green toast: `Successfully reloaded DaOn Kitchen JSON tree.`
  - Click on `Starters` ➔ `CRISPY CHICKEN` in the tree.
  - The Inspector panel reflects the updated price: `$13.50`.
  *(Remember to revert the test price back to `12.50` after testing).*

---

### Test 5: Inactive Items & Visual Strikethrough (TODO-8)
* **Objective:** Verify that items marked as hidden/inactive on POS display strikethrough styling, dimmed color, and badges.
* **Steps:**
  1. In the system selector, choose **Clover POS** (or import `Clover_POS_Export.xlsx`).
  2. Locate an item where Clover sheet has `Hidden = Yes` or `Show on POS = No` (or temporarily set `"hidden": true` in a test item in `exports/daon_kitchen_tree.json`).
* **Expected Results:**
  - In the Tree pane:
    - Item name text has a strikethrough line (`line-through`).
    - Opacity is dimmed (55% opacity).
    - An orange/amber pill badge **`[INACTIVE]`** is visible next to the item name.
  - In the Inspector pane (click the item):
    - An amber callout banner is displayed: *"Hidden on POS / Inactive"*.

---

### Test 6: Empty Categories & Groups (TODO-8)
* **Objective:** Verify that categories or modifier groups without child items are clearly flagged.
* **Steps:**
  1. Inspect any category or modifier group that has `children: []`.
* **Expected Results:**
  - The node text is styled in muted italic font.
  - A gray badge **`[EMPTY]`** is rendered next to the node label.

---

### Test 7: Search Usability & Focus Persistence (TODO-7)
* **Objective:** Verify that searching preserves the selected item and re-centers it upon clearing.
* **Steps:**
  1. In **DaOn Kitchen**, expand `Rice Bowls` and click on **`Eggplant`**.
  2. Verify the Inspector panel displays the details for `Eggplant` ($16.50).
  3. In the top **Search** box, type: `Taco`.
  4. Notice the tree filters down to show only the `Signature Tacos` category and its items.
  5. Press **`Esc`** on your keyboard (or click the **`×`** clear icon in the search box).
* **Expected Results:**
  - The search query is cleared and the full tree view is restored.
  - **`Eggplant`** under `Rice Bowls` remains selected and highlighted in blue.
  - The tree automatically scrolls smoothly to place **`Eggplant`** in the center of the viewport.
  - The Inspector panel still displays **`Eggplant`** without losing state.

---

### Test 8: Clover & KwickPOS Real Excel Ingestion
* **Objective:** Verify dynamic vendor detection and multi-sheet parsing for standard POS exports.
* **Steps:**
  1. Click **📂 Import** and upload `Clover_POS_Export.xlsx`.
     - Confirm vendor detected as `Clover POS`.
     - Confirm 126 items loaded across all categories.
  2. Click **📂 Import** and upload `Kwick_POS_Export.xlsx`.
     - Confirm vendor detected as `KwickPOS`.
     - Confirm 54 items loaded with modifier groups and auto-popup rules.

---

### Test 9: Dual Pricing & POS Export
* **Objective:** Test dual pricing price calculations and Excel export.
* **Steps:**
  1. Open the **Dual Pricing** settings modal or toggle.
  2. Set Cash Discount / Card Markup to `4.0%`.
  3. Click **⬇ Export** ➔ Choose **Price Sheet (Dual Pricing)** ➔ Click **Download**.
* **Expected Results:**
  - An Excel file (`*_Price_Sheet.xlsx`) downloads immediately.
  - Open the file in Excel:
    - Sheet name: `Price Sheet`.
    - Columns: `Category`, `Item Name`, `Base / Cash Price`, `Card Price`, `Price Delta`, `Status`.
    - Formulas calculate the 4.0% differential accurately.

---

### Test 10: Automatic Storage Maintenance (7-Day File Purge)
* **Objective:** Verify that old uploaded import files and generated export files older than 7 days (or `--keep-days` / `MENU_VISUALIZER_KEEP_DAYS`) are automatically deleted when the application starts and when it exits.
* **Steps:**
  1. Inspect `imports/` and `exports/`.
  2. Any file with a modification time older than 7 days is purged when the app starts, and again when the desktop window is closed.
  3. Recent files (younger than 7 days) are safely preserved.
  4. Start with `--keep-days 3` (or set `MENU_VISUALIZER_KEEP_DAYS=3`): files older than 3 days are purged at start.
* **Verification Command:**
  ```powershell
  .\.venv\Scripts\python.exe tests/test_cleanup.py
  ```

---

### Test 11: Running the Full Automated Test Suite
* **Objective:** Validate that no code regressions exist across any parsers, schemas, UI endpoints, or maintenance utilities.
* **Command:**
  ```powershell
  .\.venv\Scripts\python.exe tests/run_all.py
  ```
* **Expected Output:**
  ```text
  ============================================================
    OVERALL SUMMARY
  ============================================================
    [PASS]  Schema           (core/schema.py)
    [PASS]  Column Detector  (parsers/column_detector.py)
    [PASS]  Vendor Detector  (parsers/vendor_detector.py)
    [PASS]  Clover Parser    (parsers/clover_parser.py)
    [PASS]  Clover Sort Order(Categories sheet order)
    [PASS]  KwickPOS Parser  (parsers/kwick_parser.py)
    [PASS]  Tree Converter   (core/tree_converter.py)
    [PASS]  Audit Engine     (core/audit_engine.py)
    [PASS]  Excel Exporter   (core/excel_exporter.py)
    [PASS]  Flask Web App    (app/app.py)
    [PASS]  Cleanup Engine   (core/cleanup.py)
  ============================================================
    ALL SUITES PASSED -- System is healthy, hierarchical & UI operational!
  ============================================================
  ```
    ALL SUITES PASSED -- System is healthy, hierarchical & UI operational!
  ============================================================
  ```

---

## 📌 Sample Files for Testing

| File Path | Description |
| :--- | :--- |
| `MenuSamples/daon_kitchen_tree.json` | Ready-to-import canonical 4-tier JSON tree |
| `MenuSamples/Daon_Kitchen_Page1.jpg` | High-resolution image scan of DaOn Kitchen Page 1 |
| `MenuSamples/Daon_Kitchen_Page2.jpg` | High-resolution image scan of DaOn Kitchen Page 2 |
| [`tests/fixtures/Clover_Test_Menu.xlsx`](../tests/fixtures/Clover_Test_Menu.xlsx) | Made-up Clover menu covering the import edge cases |
| [`tests/fixtures/Kwick_Test_Menu.xlsx`](../tests/fixtures/Kwick_Test_Menu.xlsx) | Made-up KwickPOS menu covering the import edge cases |
| [`docs/JSON_IMPORT_FORMAT.md`](JSON_IMPORT_FORMAT.md) | Menu tree JSON format accepted by Upload |
