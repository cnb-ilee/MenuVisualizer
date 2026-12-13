# 📋 Project Roadmap & Action Items (TODO)

## 📌 Overview
This document outlines upcoming feature enhancements and architectural standards for the **POS Menu Visualizer & Audit Tool**. These items prioritize merchant technician workflow efficiency, strict modular compartmentalization, dynamic file processing, streamlined menu navigation, clear modifier pricing calculations, hardware printing integrity, and a bi-directional visual menu authoring pipeline.

---

## 1. Dynamic File Input & Automatic POS Vendor Detection
> **Goal:** Remove reliance on hardcoded Excel sample files (`Clover_POS_Export.xlsx`, `Kwick_POS_Export.xlsx`). Allow end users to import/upload any arbitrary `.xlsx` file, automatically detect whether it is Clover or KwickPOS, and parse accordingly.

### Requirements:
- **File Input Interface:**
  - Add an **"Import Menu File"** button / drag-and-drop file upload zone in the desktop and web UI.
  - Native Windows file selection dialog integration (via `pywebview` / file picker) as well as web-based file upload (`<input type="file" accept=".xlsx">`).
- **Automatic Format Detection Engine:**
  - Build a signature detection module (e.g., `parsers/vendor_detector.py`) that inspects the uploaded workbook *before* full parsing:
    - **Clover Signature:**
      - Sheet names: `Items`, `Modifier Groups`, `Modifiers`, `Categories`, `Tax Rates`.
      - Key column patterns: `Item Name`, `Price`, `Price Type`, `Tax Rates`, `Printer Mac`.
    - **KwickPOS Signature:**
      - Sheet names: `Category`, `Item`, `Modifier Group`, `Modifier`.
      - Key column patterns: `Category Name`, `Item Name`, `Alt Name`, `English Name`, `Sort Order`.
    - **Unknown/Future Vendors:**
      - Graceful error messaging if an unrecognized workbook schema is uploaded, with guidance on supported formats.
- **Dynamic In-Memory Pipeline Dispatch:**
  - Feed the detected file directly through:
    `Uploaded Excel ➔ Vendor Detection ➔ Specific Parser ➔ Tree Converter ➔ Audit Engine ➔ UI Render`
  - Instantly refresh the visual tree without requiring app restarts or command-line execution.

---

## 2. Category Filter & Quick Navigation Bar
> **Goal:** Clover menu exports do not group items cleanly in a single sheet and can be overwhelming to browse (e.g., 16+ categories with 126+ items). Provide a dedicated category filter to isolate and inspect one category at a time.

### Requirements:
- **Category Filter UI Controls:**
  - Add a **Category Filter Dropdown** and/or interactive **Category Filter Chips (Pill Bar)** directly above the menu tree.
  - Default state: **"All Categories"** (shows the complete menu tree).
- **Filtering Logic & Tree Isolation:**
  - Selecting a category (e.g. `Beverages`, `Appetizers`, `Rolls`) hides all other categories from view.
  - Automatically expands the selected category to reveal its items and modifier groups.
  - Keeps live search compatible with category filtering (e.g., searching while a category is active searches within that category).
- **Technician Navigation Benefits:**
  - Enables technicians to audit one kitchen department or station at a time (e.g., Bar vs. Kitchen vs. Sushi Bar) without scrolling through hundreds of unrelated rows.

---

## 3. Dual Pricing for Modifiers (Choice Surcharge + Final Composite Price)
> **Goal:** When reviewing modifiers, technicians need to see both the modifier add-on price and the resulting final customer price to catch pricing configuration errors before publishing to registers.

### Requirements:
- **Dual Price Representation:**
  - For every modifier choice, display two distinct price figures:
    1. **Modifier Surcharge / Option Price:** The standalone price delta (e.g., `+$1.50`, `$0.00`).
    2. **Final Composite Price:** The total customer charge:
       $$\text{Final Price} = \text{Item Base Price} + \text{Modifier Surcharge}$$
       *(Example: Base Item "Americano" \$$4.50 + Modifier "Extra Espresso Shot" \$$1.00 = \$$5.50 Final Price).*
- **UI Tree Rendering:**
  - Update leaf node pills in the tree hierarchy to display both values cleanly:
    - *Example:* `[+$1.00] ($5.50 Final)` or similar non-intrusive badge.
- **Inspector Pane Card:**
  - In the right-hand Inspector pane under **💰 Pricing & Financials**, render a clear breakdown:
    - **Parent Item Base Price:** `$X.XX`
    - **Modifier Add-on Price:** `+$Y.YY`
    - **Final Item Total:** `$Z.ZZ`
  - For zero-dollar modifiers (e.g., "No Ice", "Regular Size"): clearly display `$0.00` surcharge with `Final: $X.XX` (unchanged).

---

## 4. Kitchen Printer Routing Verification & Visual Highlighting
> **Goal:** In restaurants, virtually every prepared item must print somewhere (kitchen prep printer, bar ticket printer, KDS expeditor station). If an item is missing a printer, it must be visually highlighted so technicians instantly spot unrouted items.

### Requirements:
- **Visual Highlight on Missing Printer Items:**
  - Any item without an assigned printer station should have a distinct, eye-catching visual highlight in the tree:
    - Amber/Red border or background tint on the item row (`.item-missing-printer`).
    - Prominent warning badge: `⚠️ NO PRINTER` or `🖨️ Missing Route`.
- **Vendor-Aware Printer Auditing:**
  - **Clover:** Clover exports explicitly contain printer routing columns (`Printer`, `Printer Mac`). If an item has an empty printer field, it is a critical omission that will cause lost orders $\to$ enforce prominent highlighting.
  - **KwickPOS:** KwickPOS Excel exports do *not* include printer station assignments in their raw menu sheet.
    - Suppress false-positive visual alerts for KwickPOS (or POS exports that lack printer columns) so technicians aren't distracted by noise.
    - Instead, display an informational note: *"POS vendor export does not include hardware routing stations."*

---

## 5. Bi-Directional Menu Creator & Excel Exporter (Future Vision)
> **Goal:** Evolve the tool from a read-only visualizer into an intuitive **Menu Creator & Authoring Studio**. Restaurant owners and technicians can build, modify, or rearrange menus visually in the intuitive 4-tier tree, then export the completed tree into native Clover or KwickPOS Excel formats ready for direct cloud import.

### Requirements:
- **Visual Menu Authoring & Editing:**
  - Allow adding new Categories, Items, Modifier Groups, and Modifier choices directly within the visual interface.
  - In-place editing of names, Korean alternative names, base prices, modifier prices, and printer tags.
  - Drag-and-drop or reordering of categories, items, and modifier choices.
- **Reverse Tree-to-Excel Exporters:**
  - **Tree ➔ Clover Excel Exporter (`exporters/clover_exporter.py`):**
    - Generates multi-sheet workbook matching Clover's native template: `Items`, `Modifier Groups`, `Modifiers`, `Categories`.
    - Automatically reconstructs row-spanning relational tables with exact Clover column naming conventions.
  - **Tree ➔ KwickPOS Excel Exporter (`exporters/kwick_exporter.py`):**
    - Generates multi-sheet workbook matching KwickPOS template: `Category`, `Item`, `Modifier Group`, `Modifier`.
    - Handles HTML entity formatting, bilingual column mappings, and sequential ID references.
- **Validation Before Export:**
  - Run the Audit Engine as a pre-export sanity check: warn the user if any items are missing prices, printers, or required modifiers before generating the Excel file.

---

## 6. Strict Architectural Compartmentalization (6-Stage Modular Pipeline)
> **Goal:** Maintain total separation of concerns by isolating each responsibility into an independent, decoupled module. This prevents vendor-specific quirks from polluting core logic and makes each stage 100% testable in isolation.

```
┌─────────────────────────────────────────────────────────────────────────────────┐
│                 6-STAGE COMPARTMENTALIZED PIPELINE ARCHITECTURE                 │
└─────────────────────────────────────────────────────────────────────────────────┘

 [ Stage 1: Ingestion ]       Vendor Excel (.xlsx) ──▶ Raw Intermediate JSON
        │
 [ Stage 2: Hierarchy ]       Raw JSON ──▶ Unified 4-Tier Tree Structure
        │
 [ Stage 3: Display ]         4-Tier Tree ──▶ Interactive UI / Desktop Viewer
        │
 [ Stage 4: Authoring ]       Interactive UI ──▶ Update / Create Nodes (Items, Modifiers)
        │
 [ Stage 5: Serialization ]   Modified Tree ──▶ Standardized Canonical JSON
        │
 [ Stage 6: Reverse Export ]  Canonical JSON ──▶ Native Vendor Excel (.xlsx for Clover/Kwick)
```

### Stage-by-Stage Breakdown & Current Status:

1. **Stage 1: Reading Excel Files & Raw JSON Generation (`parsers/`)**
   - **Responsibility:** Ingest raw vendor Excel sheets (`clover.xlsx`, `kwickpos.xlsx`), handle row-spanning (`ffill`), clean HTML entities, and output a normalized intermediate dictionary. Does NOT apply business logic or build hierarchical trees.
   - **Status:** ✅ **DONE** (Implemented in `CloverParser` & `KwickPOSParser`).

2. **Stage 2: Reading Raw JSON & Creating 4-Tier Tree Structure (`core/tree_converter.py`)**
   - **Responsibility:** Ingest intermediate dictionary and assemble the universal 4-tier tree (`Root ➔ Category ➔ Item ➔ Modifier Group ➔ Modifier`) using `build_node()` from `core/schema.py`. Resolves relational modifier links and orphan fallbacks.
   - **Status:** ✅ **DONE** (Implemented in `tree_converter.py`).

3. **Stage 3: Tree Structure Display & User Interface (`app/`, `tree.js`, `styles.css`)**
   - **Responsibility:** Visual presentation layer. Renders the interactive dual-pane tree, handles zero text truncation, Korean font fallback, live search filtering, branch expansion toggles, and rich node inspection.
   - **Status:** ✅ **DONE** (Operational across Flask Web App & `pywebview` Desktop launcher).

4. **Stage 4: Tree Visualization Manipulation & Node Authoring (`core/tree_editor.py`, UI Forms)**
   - **Responsibility:** Enable users to directly update existing items/modifiers (names, prices, printers) or create new nodes visually in the tree.
   - **Status:** 🟡 **SEMI-FINISHED** (Inspector displays all node metadata; mutation forms and "Add Item / Add Modifier" action modals are pending).

5. **Stage 5: Exporting the Tree to Standardized JSON (`core/schema.py`, `exports/`)**
   - **Responsibility:** Validates the in-memory tree against the schema contract and serializes it to disk as a clean, standardized JSON document (`exports/<system>_tree.json`).
   - **Status:** ✅ **DONE** (Auto-exports initial trees; will re-serialize updated trees upon Stage 4 edits).

6. **Stage 6: Translating Exported JSON to POS-Importable Excel Files (`exporters/`)**
   - **Responsibility:** Reverse compiler that reads the canonical tree JSON and reconstructs native, multi-sheet Excel files formatted specifically for Clover or KwickPOS cloud upload.
   - **Status:** ⏳ **PENDING** (Scheduled for implementation alongside Stage 4 authoring).

---

## 7. Usability & UI Interaction Polish (Search Focus Retention & Inactive Strikethroughs)
> **Goal:** Enhance technician speed and eliminate friction when searching, inspecting, and navigating menu items, while providing instant visual cues for inactive or empty menu structures.

### Requirements:
- **Search Filtering & Tree Context Navigation:**
  - When filtering via the search bar, only matching nodes and their ancestor branches are displayed.
  - When the user clicks on a filtered node or into the tree pane to inspect and work with that item:
    - Retain focus and selection on the clicked node in the Inspector.
    - Lift / clear the isolation filter so the technician can navigate and select sibling/surrounding nodes in their natural context.
    - When the user focuses back into the search bar and types new query terms, seamlessly re-apply the filter across the tree.
- **Search Clearance & Node Selection Persistence:**
  - When the user deletes or clears search keywords:
    - The tree restores its full, unfiltered hierarchy.
    - **Selection Retention:** Do NOT drop or lose the active selection. The previously selected node must remain highlighted in the tree and active in the Inspector pane.
    - Automatically expand all parent ancestor branches and scroll the active node smoothly into view (`scrollIntoView({ behavior: 'smooth', block: 'center' })`).
- **Visual Strikethrough for Inactive & Empty Entities (Clover & General):**
  - **Clover "Show on POS" Inactive Items:**
    - If an item has `Show on POS` set to `NO`, `false`, or off, render its label with a distinct horizontal strikethrough (`text-decoration: line-through`) and subtle opacity dimming, clearly indicating it is disabled or hidden from registers.
  - **Empty Categories & Empty Modifier Groups:**
    - If a Category contains zero items, or a Modifier Group contains zero modifier choices, apply a similar visual cue (e.g., strikethrough label or muted italicized `(Empty)` pill) so technicians can immediately audit and prune dead nodes.

---

## 🛠️ Implementation Plan & Status Tracking

| Task ID | Pipeline Stage | Feature | Target Component(s) | Status |
| :---: | :---: | :--- | :--- | :---: |
| **TODO-1** | Stage 1 | Automatic POS format detection & dynamic Excel file input | `parsers/vendor_detector.py`, `app/app.py`, `index.html` | ✅ Complete |
| **TODO-2** | Stage 3 | Category filter dropdown and quick filter chips | `app/static/js/tree.js`, `styles.css`, `index.html` | ⏳ Pending |
| **TODO-3** | Stage 2 / 3 | Dual modifier pricing (Choice delta + Final item composite price) | `core/tree_converter.py`, `tree.js`, `styles.css` | ⏳ Pending |
| **TODO-4** | Stage 2 / 3 | Printer routing check with visual item highlighting (vendor-aware) | `core/audit_engine.py`, `tree.js`, `styles.css` | ⏳ Pending |
| **TODO-5** | Stage 4 | Visual tree editing & node creation (Add/Edit items & modifiers) | `core/tree_editor.py`, `tree.js`, modal UI | 🟡 Semi-Finished |
| **TODO-6** | Stage 6 | Reverse Excel exporters (Tree JSON ➔ Clover/KwickPOS Excel) | `src/menu_visualizer/core/excel_exporter.py` | ✅ Complete |
| **TODO-7** | Stage 3 | Search filter focus retention & selection persistence across search resets | `src/menu_visualizer/app/static/js/tree.js`, `styles.css` | ✅ Complete |
| **TODO-8** | Stage 2 / 3 | Visual strikethrough for inactive items ("Show on POS: No") and empty nodes | `src/menu_visualizer/core/tree_converter.py`, `tree.js`, `styles.css` | ✅ Complete |
| **TODO-9** | Packaging | Standard `src/menu_visualizer/` layout, `pyproject.toml` CLI, `menu-ai-converter` skill | `pyproject.toml`, `.agents/skills/menu-ai-converter/SKILL.md` | ✅ Complete |
