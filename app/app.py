"""
app/app.py
==========
Flask Web Application for the POS Menu Visualizer & Audit Tool.

This module powers Phase 3: serving the interactive, dual-pane web dashboard
that visualizes the 4-tier menu hierarchy (Root -> Category -> Item -> Modifier Group -> Modifier).

KEY ROUTES:
-----------
  GET  /                     : Main dual-pane dashboard interface.
  GET  /api/pos-systems      : Returns list of available exported POS trees.
  GET  /api/tree/<system>    : Returns the full JSON tree for the requested POS system.
  POST /api/refresh/<system> : Re-parses the source Excel export and updates the tree JSON.

RUNNING THE APP:
----------------
  .\\.venv\\Scripts\\python app/app.py
  Then open http://localhost:5000 in your browser.
"""

from __future__ import annotations

import json
import os
import sys
from typing import Any

# Ensure project root is in sys.path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from flask import Flask, jsonify, render_template, request, Response

from core.tree_converter import convert_to_tree
from parsers.clover_parser import CloverParser
from parsers.kwick_parser import KwickPOSParser

app = Flask(__name__)

# Base directory paths
BASE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
EXPORTS_DIR = os.path.join(BASE_DIR, "exports")
IMPORTS_DIR = os.path.join(BASE_DIR, "imports")

# Registered POS parsers and their typical source Excel filenames
SYSTEM_REGISTRY = {
    "clover": {
        "name": "Clover POS",
        "parser_class": CloverParser,
        "default_filename": "Clover_POS_Export.xlsx",
        "tree_filename": "clover_tree.json",
    },
    "kwickpos": {
        "name": "KwickPOS",
        "parser_class": KwickPOSParser,
        "default_filename": "Kwick_POS_Export.xlsx",
        "tree_filename": "kwickpos_tree.json",
    },
}


def _find_excel_file(filename: str) -> str | None:
    """Look for the Excel file in imports/ first, then the project root."""
    paths_to_check = [
        os.path.join(IMPORTS_DIR, filename),
        os.path.join(BASE_DIR, filename),
    ]
    for path in paths_to_check:
        if os.path.exists(path):
            return path
    return None


@app.route("/")
def index():
    """Render the primary dual-pane visualizer dashboard."""
    return render_template("index.html")


@app.route("/api/pos-systems", methods=["GET"])
def get_pos_systems():
    """
    List all available POS systems.
    Returns metadata including name, whether exported JSON exists, and file size.
    """
    systems_data = []

    for sys_id, info in SYSTEM_REGISTRY.items():
        tree_path = os.path.join(EXPORTS_DIR, info["tree_filename"])
        excel_path = _find_excel_file(info["default_filename"])
        has_tree = os.path.exists(tree_path)
        stats = {}

        if has_tree:
            try:
                with open(tree_path, "r", encoding="utf-8") as f:
                    tree_data = json.load(f)
                    stats = tree_data.get("details", {})
            except Exception:
                pass

        systems_data.append({
            "id": sys_id,
            "name": info["name"],
            "has_tree": has_tree,
            "has_excel": excel_path is not None,
            "stats": stats,
        })

    return jsonify({"systems": systems_data})


@app.route("/api/tree/<system_id>", methods=["GET"])
def get_tree(system_id: str):
    """
    Retrieve the 4-tier JSON tree for a specific POS system.
    If the tree JSON does not exist yet but the source Excel does,
    it automatically triggers the converter to generate it.
    """
    sys_key = system_id.lower().strip()
    if sys_key not in SYSTEM_REGISTRY:
        return jsonify({"error": f"Unknown POS system '{system_id}'"}), 404

    sys_info = SYSTEM_REGISTRY[sys_key]
    tree_path = os.path.join(EXPORTS_DIR, sys_info["tree_filename"])

    # Auto-generate if JSON is missing but Excel is available
    if not os.path.exists(tree_path):
        excel_path = _find_excel_file(sys_info["default_filename"])
        if excel_path:
            try:
                parser = sys_info["parser_class"]()
                pos_dict = parser.parse(excel_path)
                convert_to_tree(pos_dict, export_path=tree_path)
            except Exception as exc:
                return jsonify({"error": f"Failed to generate tree: {exc}"}), 500
        else:
            return jsonify({
                "error": f"No exported tree found for '{sys_info['name']}'. Place '{sys_info['default_filename']}' in imports/ and refresh."
            }), 404

    try:
        with open(tree_path, "r", encoding="utf-8") as f:
            tree_data = json.load(f)
        return jsonify(tree_data)
    except Exception as exc:
        return jsonify({"error": f"Failed to read tree file: {exc}"}), 500


@app.route("/api/refresh/<system_id>", methods=["POST"])
def refresh_tree(system_id: str):
    """
    Re-parse the Excel workbook and re-generate the JSON tree on demand.
    """
    sys_key = system_id.lower().strip()
    if sys_key not in SYSTEM_REGISTRY:
        return jsonify({"error": f"Unknown POS system '{system_id}'"}), 404

    sys_info = SYSTEM_REGISTRY[sys_key]
    excel_path = _find_excel_file(sys_info["default_filename"])

    if not excel_path:
        return jsonify({
            "error": f"Cannot refresh: '{sys_info['default_filename']}' was not found in imports/ or project root."
        }), 404

    try:
        # Force re-detection to pick up any new sheets or columns
        parser = sys_info["parser_class"]()
        pos_dict = parser.parse(excel_path, force_detect=True)
        tree_path = os.path.join(EXPORTS_DIR, sys_info["tree_filename"])
        tree_data = convert_to_tree(pos_dict, export_path=tree_path)
        return jsonify({
            "success": True,
            "message": f"Successfully refreshed {sys_info['name']} tree.",
            "tree": tree_data,
        })
    except Exception as exc:
        return jsonify({"error": f"Refresh failed: {exc}"}), 500


if __name__ == "__main__":
    # Ensure export directory exists
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    os.makedirs(IMPORTS_DIR, exist_ok=True)
    print("=" * 60)
    print("POS MENU VISUALIZER & AUDIT TOOL")
    print("Running locally at: http://127.0.0.1:5000")
    print("=" * 60)
    app.run(host="127.0.0.1", port=5000, debug=True)
