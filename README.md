# POS Menu Audit Tool

A modular, local web application designed to run seamlessly on Windows 11. It transforms complex, convoluted POS menu exports into an intuitive, auto-wrapping visual tree structure for easy review by ISO agents. 

## Features
- **100% Free & Local:** Built entirely with open-source technologies (Python, Flask, native HTML/CSS/JS).
- **Zero Truncation Tree:** The tree nodes utilize structural wrapping CSS rules ensuring Korean and long English labels never clip.
- **Modular Pipeline:** Decoupled parsers transform system-specific exports (KwickPOS, Clover, Toast) into a unified internal JSON structure.
- **Dynamic Inspection:** Dual-pane layout instantly populates the right panel with comprehensive metadata upon selecting a node.

## Quick Start
1. Place your exported POS file into the `imports/` directory.
2. Run the ingestion driver:
   ```bash
   python app.py
   ```
3. Open your browser and navigate to `http://localhost:5000` to review the layout.

## Modular Schema Structure
POS parsers must map source spreadsheets to this structure:
- `id` (String): Unique identifier
- `name` (String): Display string (Supports multi-line, fully-wrapped Korean/English text)
- `type` (String): `category` | `item` | `modifier`
- `details` (Object): System parameters (prices, printing tracks, flags)
- `children` (Array): Nested sub-nodes