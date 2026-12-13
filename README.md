# 🍽️ POS Menu Audit Tool

> A free, local, modular tool that transforms messy POS Excel exports into a clean, auditable, visual menu tree — built for ISO (Independent Sales Organization) setup agents who need to review, validate, and present restaurant menu data clearly and quickly.

---

## 📋 Table of Contents

- [Purpose](#-purpose)
- [Who Is This For](#-who-is-this-for)
- [Supported POS Systems](#-supported-pos-systems)
- [Features](#-features)
- [How It Works](#-how-it-works)
- [Project Structure](#-project-structure)
- [Quick Start: Standalone Executable (.exe)](#-quick-start-standalone-executable-exe)
- [Prerequisites (Source Code Mode)](#-prerequisites-source-code-mode)
- [Installation (Source Code Mode)](#-installation-source-code-mode)
- [How to Use](#-how-to-use)
- [Understanding the Output](#-understanding-the-output)
- [Audit Flags Explained](#-audit-flags-explained)
- [Unified Node Schema](#-unified-node-schema)
- [Development Roadmap](#-development-roadmap)
- [Contributing](#-contributing)

---

## 🎯 Purpose

When an ISO agent onboards a new restaurant merchant, they typically receive a raw Excel menu export from the restaurant's existing POS (Point of Sale) system. These exports differ dramatically between POS vendors — column names change, sheets are structured differently, some use row-spanning, some embed HTML entities in text, and Korean/English bilingual menus add another layer of complexity.

**This tool solves that problem by:**

1. **Parsing** POS-specific Excel exports (Clover, KwickPOS, and future systems) into a clean, standardized Python dictionary.
2. **Converting** that dictionary into a unified JSON tree structure organized as: `Category → Item → Modifier Group → Modifier`.
3. **Auditing** every node against a set of business rules to catch common setup errors automatically (missing printer routing, price anomalies, incomplete modifier groups).
4. **Visualizing** the result as an interactive dual-pane web interface where agents can browse the full menu hierarchy and inspect each item's details at a glance.

The result is a tool that replaces hours of manual spreadsheet review with a fast, automated, browser-based menu audit.

---

## 👤 Who Is This For

| Role | Use Case |
| :--- | :--- |
| **ISO Setup Agents** | Reviewing merchant menu exports before programming a new POS terminal. |
| **POS Technicians** | Validating that modifier groups, printer routing, and pricing are correctly configured. |
| **Restaurant Managers** | Spot-checking that all items, categories, and modifiers exported from their system are accurate. |

---

## 🖥️ Supported POS Systems

| System | Status | Notes |
| :--- | :--- | :--- |
| **Clover** | ✅ Implemented | Multi-sheet workbook; handles row-spanning modifier groups |
| **KwickPOS** | ✅ Implemented | Multi-sheet workbook; handles bilingual Korean/English names and HTML-encoded text |
| **Toast** | 🔜 Planned | Phase 5 |

---

## ✨ Features

- **100% Free & Local** — No cloud services, no subscriptions. Runs entirely on your Windows machine using Python and a browser.
- **Multi-POS Support** — Each POS system has its own dedicated parser. Adding a new POS system only requires writing a new parser class; nothing else changes.
- **Future-Proof Dynamic Detection** — Rather than relying on hardcoded sheet or column names, the system dynamically introspects the incoming Excel workbook using keyword scoring. If a POS vendor renames a column or adds new fields, the parser automatically adapts, caches the mapping in `configs/`, and captures unexpected columns into `details.extra_fields` without data loss.
- **Bilingual Support** — Korean and English text is preserved exactly as exported. The visualizer uses `Noto Sans KR` / `Malgun Gothic` to ensure Korean characters render correctly and never get clipped or truncated.
- **Zero-Truncation Tree** — Every node label wraps naturally. No text is ever cut off regardless of how long the name is.
- **Automated Audit Engine** — After parsing, the system automatically checks every item for common setup errors and attaches error flags directly to the affected nodes.
- **Decoupled Pipeline** — Each stage (parsing → converting → visualizing) is independently testable. The converter always writes a JSON file to `exports/` so you can inspect the raw output before loading the UI.
- **Dual-Pane Viewer** — Left pane shows the collapsible menu tree. Clicking any node instantly populates the right pane with full metadata (price, printer routing, modifiers, audit flags).

---

## ⚙️ How It Works

The tool runs as a 3-stage pipeline. Each stage is a separate, independently testable Python module.

```
┌─────────────────────┐     ┌──────────────────────────┐     ┌──────────────────────────┐     ┌──────────────────┐
│  Raw Excel Export   │ ──▶ │  Stage 1: POS Parser     │ ──▶ │  Stage 2: Tree Converter │ ──▶ │  Stage 3: Web UI │
│                     │     │                          │     │  + Audit Engine          │     │                  │
│  Clover_POS.xlsx    │     │  parsers/clover_parser   │     │  core/tree_converter.py  │     │  app/app.py      │
│  Kwick_POS.xlsx     │     │  parsers/kwick_parser    │     │  core/audit_engine.py    │     │  (Flask server)  │
└─────────────────────┘     └──────────────────────────┘     └──────────────────────────┘     └──────────────────┘
                                       │                                   │
                              Intermediate Dict               exports/<system>_tree.json
                              (Python dict in memory)         (written to disk before UI reads it)
```

### Stage 1 — POS Parser
Each POS system has a dedicated parser class (e.g., `CloverParser`, `KwickPOSParser`) that reads the multi-sheet Excel workbook and outputs a standardized Python dictionary. Parsers handle all the system-specific quirks:

- **Clover:** Items with multiple modifier groups span multiple rows. The parser uses forward-fill (`ffill()`) to propagate the item identity (ID, name, price) down to every continuation row before grouping.
- **KwickPOS:** Text fields contain HTML-encoded characters (`&amp;amp;` → `&`). The parser applies `html.unescape()` iteratively until the string is fully decoded. Bilingual names like `세트 Set` are preserved as-is.

### Stage 2 — Tree Converter & Audit Engine
The `tree_converter.py` module takes the standardized dictionary from any parser and builds the unified JSON tree (`Category → Item → Modifier Group → Modifier`). It uses the `build_node()` factory from `core/schema.py` for every node to guarantee consistent structure.

After the tree is built, `audit_engine.py` walks every node and applies the business rules (see [Audit Flags](#-audit-flags-explained)). Flags are appended to each node's `details.errors` list.

The final tree is saved to `exports/<system>_tree.json`.

### Stage 3 — Web Visualizer (Coming in Phase 3)
A local Flask web application reads the JSON from `exports/` and renders the dual-pane UI. The left pane is a collapsible tree built with native HTML `<details>` / `<summary>` elements (no JavaScript framework required). Clicking any node populates the right inspection panel with all metadata and highlights any audit flags in red.

---

## 📁 Project Structure

```
MenuVisualizer/
│
├── configs/                        # Auto-detected column & sheet mappings (JSON)
│   ├── clover_column_map.json      # Cached Clover column/sheet mappings & extras
│   └── kwickpos_column_map.json    # Cached KwickPOS column/sheet mappings & extras
│
├── src/                            # Application source code (`src/` layout)
│   └── menu_visualizer/            # Installable Python package
│       ├── __init__.py             # Package metadata & version export
│       ├── __main__.py             # `python -m menu_visualizer` & CLI entrypoint
│       ├── main.py                 # Desktop/browser/server launcher
│       ├── parsers/                # Stage 1: POS-specific Excel parsers
│       │   ├── __init__.py
│       │   ├── base_parser.py      # Abstract base class with config & detection helpers
│       │   ├── column_detector.py  # Keyword-scoring engine for dynamic column/sheet detection
│       │   ├── clover_parser.py    # Clover POS parser (dynamic detection + row-spanning)
│       │   ├── kwick_parser.py     # KwickPOS parser (dynamic detection + bilingual/HTML unescape)
│       │   └── vendor_detector.py  # Automatic POS vendor signature detection
│       ├── core/                   # Stage 2: Tree conversion, audit, and export logic
│       │   ├── __init__.py
│       │   ├── schema.py           # NodeType enum, build_node() factory, schema contract
│       │   ├── tree_converter.py   # Converts intermediate dict → unified JSON tree
│       │   ├── audit_engine.py     # Audit rules engine — runs after tree is built
│       │   ├── excel_exporter.py   # Bi-directional Clover/KwickPOS/Price Sheet/CSV exporters
│       │   ├── cleanup.py          # Automatic 30-day imports/exports retention cleanup
│       │   └── version.py          # Single source of truth for application version
│       └── app/                    # Stage 3: Flask web visualizer
│           ├── __init__.py
│           ├── app.py              # Flask routes & API endpoints
│           ├── templates/
│           │   └── index.html      # Dual-pane tree UI
│           └── static/
│               ├── css/styles.css  # CSS Variables, Korean font safety, layout
│               ├── img/            # Application icons
│               └── js/tree.js      # Interactive tree & inspector UI logic
│
├── tests/                          # Automated test suites
│   ├── __init__.py
│   ├── run_all.py                  # Master test runner
│   ├── test_app.py                 # Tests for Flask routes & JS syntax/logic
│   ├── test_audit_engine.py        # Tests for core/audit_engine.py
│   ├── test_cleanup.py             # Tests for core/cleanup.py
│   ├── test_clover_parser.py       # Tests for CloverParser
│   ├── test_clover_sort_order.py   # Tests for Clover category item sort order
│   ├── test_column_detector.py     # Tests for column_detector & config persistence
│   ├── test_excel_exporter.py      # Tests for bi-directional Excel/CSV exporters
│   ├── test_kwick_parser.py        # Tests for KwickPOSParser
│   ├── test_schema.py              # Tests for core/schema.py
│   ├── test_tree_converter.py      # Tests for core/tree_converter.py
│   └── test_vendor_detector.py     # Tests for vendor_detector.py
│
├── reference/                      # POS reference Excel exports (local only, git-ignored)
│   ├── Clover_POS_Export.xlsx
│   └── Kwick_POS_Export.xlsx
├── exports/                        # Auto-generated JSON trees (git-ignored)
├── imports/                        # Place your Excel exports here (git-ignored)
│
├── MenuVisualizer.spec             # PyInstaller standalone .exe build spec
│
├── .agents/                        # Workspace-level agent rules and skills
│   ├── rules/
│   └── skills/
│       └── menu-ai-converter/      # Standalone Antigravity skill for AI menu digitization
│           └── SKILL.md
├── docs/                           # Architecture notes, specs, guides, and ADRs
│   ├── AGENDA.md
│   ├── MANUAL_TESTING_GUIDE.md
│   ├── MENU_AI_CONVERTER_GUIDE.md
│   ├── TEST_DOCUMENTATION.md
│   ├── TODO.md
│   └── VISION_MENU_INGESTION.md
├── .env.example                    # Optional environment variable template
├── .gitignore
├── pyproject.toml                  # Package metadata, dependencies & CLI entrypoints
├── README.md
└── AGENTS.md                       # AI agent instructions, workflow blueprint, and audit rule spec

```

---

## 📦 Quick Start: Standalone Executable (.exe)

For end users or ISO setup agents who do not have Python installed and want a ready-to-run desktop tool, a pre-compiled standalone Windows executable (`MenuVisualizer.exe`) is available.

### 1. Download
Download `MenuVisualizer.zip` or `MenuVisualizer.exe` from the [GitHub Releases](https://github.com/cnb-ilee/MenuVisualizer/releases) page.

### 2. User Permissions & Folder Placement (Important)

> [!IMPORTANT]
> **File Permissions & Folder Requirements:**
> - `MenuVisualizer.exe` automatically creates and manages three subfolders in the exact directory where the `.exe` resides:
>   - `exports/` — stores exported Excel spreadsheets and menu tree JSON files.
>   - `imports/` — temporarily holds uploaded POS workbooks during parsing.
>   - `configs/` — stores cached column and sheet mapping configurations.
> - **You must run `MenuVisualizer.exe` as a user account with standard file creation, write, and delete permissions in that folder.**
> - **Recommended locations:**
>   - `C:\Users\<YourUsername>\Documents\MenuVisualizer\`
>   - `Desktop\MenuVisualizer\`
>   - Any dedicated user directory or portable drive (e.g., `D:\POS_Tools\`).
> - **DO NOT place or run the executable in write-protected Windows system folders** (such as `C:\Program Files\`, `C:\Program Files (x86)\`, or `C:\Windows\System32\`), as Windows file system protections will prevent the application from creating its necessary working directories unless explicitly elevated as Administrator.

### 3. Launching
Simply double-click `MenuVisualizer.exe`. The native desktop application window (powered by Microsoft Edge WebView2) will open immediately.

### 4. Windows SmartScreen ("Untrusted Source / Protected Your PC") Notice

Because `MenuVisualizer.exe` is a custom-built tool without a paid commercial enterprise code-signing certificate, Windows Defender SmartScreen may display an alert on your first launch after downloading from the web:

> *"Windows protected your PC: Microsoft Defender SmartScreen prevented an unrecognized app from starting."*

**This is normal for newly downloaded executables. To run the app:**
- **Method 1 (Direct from popup):** Click **More info** on the SmartScreen dialog, then click the **Run anyway** button that appears.
- **Method 2 (File Properties):** Right-click `MenuVisualizer.exe` (or the downloaded `.zip` before extracting) → Select **Properties** → Under the **General** tab at the bottom, check the **Unblock** box → Click **Apply** and **OK**.

---

## 🔧 Prerequisites (Source Code Mode)

Before you begin, make sure the following are installed on your Windows 11 machine:

### 1. Python 3.11 or later
Download from [python.org](https://www.python.org/downloads/). During installation, **check the box that says "Add Python to PATH"**.

To verify your installation, open PowerShell and run:
```powershell
python --version
```
Expected output example: `Python 3.14.7`

### 2. Git (optional, for cloning)
Download from [git-scm.com](https://git-scm.com/). Required only if you are cloning the repository instead of downloading the ZIP.

### 3. A web browser
Any modern browser (Chrome, Edge, Firefox) works. The visualizer opens at `http://localhost:5000`.

### 4. Your POS Excel Export file
You need the Excel (`.xlsx`) export from the merchant's POS system. Place it in the `imports/` folder.

| POS System | How to Export |
| :--- | :--- |
| **Clover** | Dashboard → Inventory → Export → Download Excel |
| **KwickPOS** | Back Office → Menu → Export Template → Download |

---

## 🚀 Installation (Source Code Mode)

Follow these steps exactly. All commands are run in **PowerShell** from the project folder.

### Step 1 — Clone or Download the Repository

**Option A: Clone with Git**
```powershell
git clone https://github.com/cnb-ilee/MenuVisualizer.git
cd MenuVisualizer
```

**Option B: Download ZIP**
1. Click the green **Code** button on GitHub → **Download ZIP**
2. Extract the ZIP to a folder of your choice
3. Open PowerShell and navigate to that folder:
   ```powershell
   cd C:\path\to\MenuVisualizer
   ```

### Step 2 — Create a Virtual Environment

A virtual environment keeps the project's Python packages isolated from the rest of your system. This is important — do not skip this step.

```powershell
python -m venv .venv
```

This creates a `.venv` folder inside the project directory.

### Step 3 — Activate the Virtual Environment

```powershell
.\.venv\Scripts\Activate.ps1
```

Your prompt should change to show `(.venv)` at the beginning, confirming the environment is active:
```
(.venv) PS C:\...\MenuVisualizer>
```

> **Troubleshooting:** If you see an error about execution policy, run this first:
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```
> Then try activating again.

### Step 4 — Install Package & Dependencies

```powershell
pip install -e .
```

This installs `menu-visualizer` in editable mode along with all required packages (`Flask`, `pandas`, `openpyxl`, `numpy`, `pywebview`) and registers the `menu-visualizer` CLI command. For running tests or building the `.exe`, install optional extras:

```powershell
pip install -e ".[dev,build]"
```

Optional environment variables can be configured by copying `.env.example` to `.env`.

To verify everything installed correctly:
```powershell
menu-visualizer --help
```

### Step 5 — Create the Required Directories

The `imports/` and `exports/` folders are excluded from the repository (they may contain business data). Create them manually:

```powershell
mkdir imports
mkdir exports
```

---

## 📖 How to Use

### Launching the Application

Once installed with `pip install -e .`, launch MenuVisualizer from anywhere in your active virtual environment:

```powershell
# Desktop window mode (default)
menu-visualizer

# Auto-open in your default web browser (or preload bundled samples with --samples)
menu-visualizer --browser --samples

# Headless HTTP server mode
menu-visualizer --server
```

You can also invoke the module directly:
```powershell
.\.venv\Scripts\python.exe -m menu_visualizer --browser
```

Then open your browser and go to: **http://127.0.0.1:5000**

### Running the Parsers & Pipeline Programmatically

#### Parsing a Clover Export

```python
from menu_visualizer.parsers.clover_parser import CloverParser

parser = CloverParser()
result = parser.parse("imports/Clover_POS_Export.xlsx")

print(f"System: {result['system']}")
print(f"Categories: {len(result['categories'])}")
print(f"Items: {len(result['items'])}")
print(f"Modifier Groups: {len(result['modifier_groups'])}")
```

#### Parsing a KwickPOS Export

```python
from menu_visualizer.parsers.kwick_parser import KwickPOSParser

parser = KwickPOSParser()
result = parser.parse("imports/Kwick_POS_Export.xlsx")

for group in result['modifier_groups']:
    print(f"  Group: {group['name']} — {len(group['modifiers'])} modifiers")
```

#### Running the Full Pipeline

```python
from menu_visualizer.parsers.clover_parser import CloverParser
from menu_visualizer.core.tree_converter import convert_to_tree
from menu_visualizer.core.audit_engine import run_audit

# Step 1: Parse the Excel
pos_dict = CloverParser().parse("imports/Clover_POS_Export.xlsx")

# Step 2: Convert to unified tree + run audit (writes exports/clover_tree.json)
tree = convert_to_tree(pos_dict)
tree = run_audit(tree)
```

### AI Menu Digitization Skill (`menu-ai-converter`)

The AI menu digitization workflow from [`docs/MENU_AI_CONVERTER_GUIDE.md`](docs/MENU_AI_CONVERTER_GUIDE.md) is packaged as a standalone Antigravity skill at [`.agents/skills/menu-ai-converter/SKILL.md`](.agents/skills/menu-ai-converter/SKILL.md) (and linked globally at `%USERPROFILE%\.agents\skills\menu-ai-converter`). Use it to convert unstructured menu PDFs or photos into MenuVisualizer's 4-tier JSON format.

---

## 📊 Understanding the Output

### Intermediate Dictionary (Stage 1 Output)

After parsing, the result is a Python dictionary with this structure:

```json
{
  "system": "KwickPOS",
  "categories": [
    { "id": "1", "name": "세트 Set", "alt_name": null }
  ],
  "modifier_groups": [
    {
      "id": "1",
      "name": "5 Gimbap Roll Set",
      "modifiers": [
        { "name": "크레미와사마요 김밥 Crab Wasabi Mayo Gimbap", "alt_name": "크레미와사마요 김밥", "price": 18.20 },
        { "name": "계란 (지단 듬뿍) 김밥 Egg Gimbap", "alt_name": "계란 (지단 듬뿍) 김밥", "price": 19.24 }
      ]
    }
  ],
  "items": [
    {
      "id": "5",
      "category": "세트 Set",
      "name": "5줄 세트 (5 Rolls Set)",
      "alt_name": "5줄 세트",
      "base_price": 0.0,
      "printers": [],
      "modifier_groups": ["5 Gimbap Roll Set"]
    }
  ]
}
```

### Unified JSON Tree (Stage 2 Output)

After conversion, the tree is a fully nested structure written to `exports/<system>_tree.json`:

```json
{
  "id": "root",
  "name": "Menu Tree",
  "type": "root",
  "children": [
    {
      "id": "cat_1",
      "name": "세트 Set",
      "type": "category",
      "children": [
        {
          "id": "item_5",
          "name": "5줄 세트 (5 Rolls Set)",
          "alt_name": "5줄 세트",
          "type": "item",
          "details": {
            "base_price": 0.0,
            "printers": [],
            "errors": ["MISSING_PRINTER_ROUTING"]
          },
          "children": [
            {
              "id": "modgrp_5_gimbap",
              "name": "5 Gimbap Roll Set",
              "type": "modifier_group",
              "children": [
                {
                  "id": "mod_crab_wasabi",
                  "name": "크레미와사마요 김밥 Crab Wasabi Mayo Gimbap",
                  "type": "modifier",
                  "details": { "price": 18.20 }
                }
              ]
            }
          ]
        }
      ]
    }
  ]
}
```

---

## 🚩 Audit Flags Explained

The audit engine (Phase 2) automatically checks every item and appends flags to `details.errors` when it finds a problem. These flags appear as red indicators in the visualizer.

| Flag | Meaning | How to Fix |
| :--- | :--- | :--- |
| `MISSING_PRINTER_ROUTING` | The item has no printer/KDS label assigned. Orders for this item will not route to the kitchen. | Assign a printer label (e.g., `KDS`, `BAR`, `KITCHEN`) in the POS back office. |
| `POTENTIAL_PRICE_ANOMALY` | This item's price is more than 2.5× the average price of its parent category. Likely a data entry error. | Verify the price against the physical menu. |
| `POSSIBLE_MISSING_MODIFIERS` | The item name contains words like "Combo", "Set", "Choice", or "Size" but has zero modifier groups attached. The item probably requires choices that were not configured. | Add the appropriate modifier group in the POS back office. |

---

## 🗂️ Unified Node Schema

Every node in the output tree — whether a category, item, modifier group, or individual modifier — shares this standard structure. The full authoritative definition lives in [`src/menu_visualizer/core/schema.py`](src/menu_visualizer/core/schema.py).

| Field | Type | Description |
| :--- | :--- | :--- |
| `id` | `string` | Unique identifier for this node |
| `name` | `string` | Primary display label — supports full Korean/English mixed text |
| `alt_name` | `string \| null` | Secondary language label (e.g. Korean-only portion for KwickPOS items) |
| `type` | `string` | One of: `category`, `item`, `modifier_group`, `modifier` |
| `details` | `object` | Node-specific metadata: price, cost, SKU, printer labels, audit error flags |
| `children` | `array` | Ordered list of child nodes (empty array `[]` for leaf nodes) |

---

## 🗺️ Development Roadmap

| Phase | Status | Description |
| :--- | :--- | :--- |
| **Phase 1** | ✅ Complete | Schema, base parser class, CloverParser, KwickPOSParser |
| **Phase 2** | 🔄 Next | Tree Converter (`core/tree_converter.py`) + Audit Engine (`core/audit_engine.py`) |
| **Phase 3** | 🔜 Planned | Flask web visualizer — dual-pane collapsible tree UI with inspection panel |
| **Phase 4** | 🔜 Planned | Financial projection hooks (cash discount, online, delivery pricing) |
| **Phase 5** | 🔜 Planned | Toast POS parser, batch processing mode, performance optimization |

---

## 🤝 Contributing

This project follows a modular, contract-based architecture. To add a new POS system:

1. Create a new parser file: `src/menu_visualizer/parsers/<systemname>_parser.py`
2. Extend `BasePOSParser` from `menu_visualizer.parsers.base_parser`
3. Implement the `parse(file_path) -> dict` method
4. Return a dictionary that matches the intermediate contract documented in `src/menu_visualizer/core/schema.py`
5. **Do not** add audit logic inside the parser — that belongs exclusively in `src/menu_visualizer/core/audit_engine.py`

---

*Built for ISO agents. Runs locally. Costs nothing.*