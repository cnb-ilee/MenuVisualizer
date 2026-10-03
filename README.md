# POS Menu Audit Tool

A modular, local web application designed to run seamlessly on Windows 11. It transforms complex, convoluted POS menu exports into an intuitive, auto-wrapping visual tree structure for easy review by ISO agents.

## Features
- **100% Free & Local:** Built entirely with open-source technologies (Python, Flask, native HTML/CSS/JS).
- **Zero Truncation Tree:** The tree nodes utilize structural wrapping CSS rules ensuring Korean and long English labels never clip.
- **Modular Pipeline:** Decoupled parsers transform system-specific exports (KwickPOS, Clover, Toast) into a unified internal JSON structure.
- **Dynamic Inspection:** Dual-pane layout instantly populates the right panel with comprehensive metadata upon selecting a node.
- **Audit Flags:** Automated validation rules detect missing printer routing, price anomalies, and incomplete modifier groups.

## 3-Stage Processing Pipeline

```
[Raw Excel Export]  ➔  [Stage 1: POS Dict Extractor]  ➔  [Stage 2: Tree Converter + Audit]  ➔  [Stage 3: Visualizer]
(Clover / KwickPOS)    (parser/clover_parser.py, etc.)    (core/tree_converter.py +              (Flask web app)
                                                            core/audit_engine.py)
```

Each stage is independently testable. The converter writes a JSON file to `exports/` before the visualizer reads it, so the parsing and display steps are fully decoupled.

## Quick Start
1. Place your exported POS file into the `imports/` directory.
2. Run the Flask web app:
   ```bash
   .venv/Scripts/python app/app.py
   ```
3. Open your browser and navigate to `http://localhost:5000` to review the layout.

> **Tkinter Quick-Viewer:** `tree_viewer.py` and `main.py` are retained as a lightweight desktop smoke-test tool during Phase 1 development. The Flask web app is the primary target for Phase 2+.

## Recommended Directory Structure

```
MenuVisualizer/
├── parsers/
│   ├── base_parser.py          # BasePOSParser abstract base class (contract for all parsers)
│   ├── clover_parser.py        # Clover multi-sheet extractor (handles row-spanning / forward-fill)
│   └── kwick_parser.py         # KwickPOS extractor (handles bilingual text + HTML entity cleanup)
├── core/
│   ├── tree_converter.py       # Converts any POS intermediate dict → unified JSON tree
│   ├── audit_engine.py         # Applies audit rules (price anomaly, missing printer, etc.)
│   └── schema.py               # Single authoritative definition of the unified JSON schema
├── app/                        # Flask web application (Phase 2)
│   ├── app.py                  # Flask routes
│   ├── templates/index.html    # Dual-pane tree UI
│   └── static/
│       ├── css/styles.css      # CSS Variables for global font/color control
│       └── js/tree.js          # <details>/<summary> collapsible tree logic
├── exports/                    # Converted JSON tree outputs (auto-generated, gitignored)
├── imports/                    # Raw Excel exports go here
├── tree_viewer.py              # (Legacy) Tkinter quick-viewer — keep for smoke testing only
├── main.py                     # Tkinter entry point
├── excel_parsers.py            # (Legacy) Flat parsers — superseded by parsers/ module
└── requirements.txt
```

## Unified Node Schema
Every node in the output tree (category, item, modifier group, modifier) shares this structure.
The full definition lives in `core/schema.py` as the single source of truth.

| Field | Type | Description |
| :--- | :--- | :--- |
| `id` | String | Unique identifier |
| `name` | String | Display string — supports multi-line wrapped Korean/English |
| `alt_name` | String \| null | Secondary language name (bilingual support) |
| `type` | String | `category` \| `item` \| `modifier_group` \| `modifier` |
| `details` | Object | Price, printer labels, flags, and audit errors |
| `children` | Array | Nested child nodes |