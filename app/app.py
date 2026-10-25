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
  POST /api/upload           : Accepts arbitrary Excel upload, auto-detects vendor,
                               parses, converts to tree, audits, and returns the tree.

RUNNING THE APP:
----------------
  .\\.venv\\Scripts\\python app/app.py
  Then open http://localhost:5000 in your browser.
"""

from __future__ import annotations

import json
import os
import sys
from datetime import datetime
from typing import Any

from werkzeug.utils import secure_filename

# Ensure project root is in sys.path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from flask import Flask, jsonify, render_template, request, Response, send_file

from core.tree_converter import convert_to_tree
from core.excel_exporter import export_tree_to_excel
from parsers.clover_parser import CloverParser
from parsers.kwick_parser import KwickPOSParser
from parsers.vendor_detector import detect_vendor

# Base directory paths
if getattr(sys, "frozen", False):
    BUNDLE_DIR = getattr(sys, "_MEIPASS", os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))
    DATA_DIR = os.path.dirname(sys.executable)
else:
    BUNDLE_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    DATA_DIR = BUNDLE_DIR

BASE_DIR = BUNDLE_DIR
EXPORTS_DIR = os.path.join(DATA_DIR, "exports")
IMPORTS_DIR = os.path.join(DATA_DIR, "imports")

app = Flask(
    __name__,
    template_folder=os.path.join(BUNDLE_DIR, "app", "templates"),
    static_folder=os.path.join(BUNDLE_DIR, "app", "static"),
)

# Registered sample POS files (loaded only for testing & development)
SAMPLE_SYSTEM_REGISTRY: dict[str, dict[str, Any]] = {
    "clover": {
        "name": "Clover POS",
        "parser_class": CloverParser,
        "default_filename": "Clover_POS_Export.xlsx",
        "tree_filename": "clover_tree.json",
        "vendor": "clover",
        "display_name": "Clover POS",
        "is_uploaded": False,
        "is_sample": True,
        "original_filename": "Clover_POS_Export.xlsx",
    },
    "kwickpos": {
        "name": "KwickPOS",
        "parser_class": KwickPOSParser,
        "default_filename": "Kwick_POS_Export.xlsx",
        "tree_filename": "kwickpos_tree.json",
        "vendor": "kwickpos",
        "display_name": "KwickPOS",
        "is_uploaded": False,
        "is_sample": True,
        "original_filename": "Kwick_POS_Export.xlsx",
    },
}

# Dynamic registry for user-uploaded POS systems
SYSTEM_REGISTRY: dict[str, dict[str, Any]] = {}


def should_load_samples() -> bool:
    """
    Determine whether to load test/sample POS systems (Clover, KwickPOS).
    Only enabled during development and testing phases, or when explicitly requested via:
      - CLI flags: --samples, --dev, --test, --demo
      - Environment variable: LOAD_SAMPLES=1 or MENU_VISUALIZER_DEV=1
      - Flask config: app.config['LOAD_SAMPLES'] = True
      - Flask testing mode: app.config['TESTING'] = True
    """
    if "LOAD_SAMPLES" in app.config:
        return bool(app.config["LOAD_SAMPLES"])

    if app.config.get("TESTING"):
        return True

    env_val = os.environ.get("LOAD_SAMPLES", "").lower()
    if env_val in ("1", "true", "yes", "on"):
        return True
    if env_val in ("0", "false", "no", "off"):
        return False

    if os.environ.get("MENU_VISUALIZER_DEV", "").lower() in ("1", "true", "yes", "on"):
        return True

    if os.environ.get("FLASK_ENV") == "development":
        return True

    for arg in sys.argv:
        if arg.lower() in ("--samples", "--dev", "--test", "--demo", "-d", "-s"):
            return True

    # Test runner detection
    if any(m in sys.modules for m in ("unittest", "pytest")):
        return True
    if len(sys.argv) > 0 and "test" in os.path.basename(sys.argv[0]).lower():
        return True

    return False


def get_active_registry() -> dict[str, dict[str, Any]]:
    """
    Returns the effective POS registry:
    - User-uploaded systems are always included.
    - Sample test systems (Clover, KwickPOS) are included only in development/testing mode.
    """
    registry: dict[str, dict[str, Any]] = {}
    if should_load_samples():
        registry.update(SAMPLE_SYSTEM_REGISTRY)
    registry.update(SYSTEM_REGISTRY)
    return registry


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
    Returns metadata including name, whether exported JSON exists, vendor type, and stats.
    """
    systems_data = []

    for sys_id, info in get_active_registry().items():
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
            "vendor": info.get("vendor", sys_id),
            "display_name": info.get("display_name", info["name"]),
            "has_tree": has_tree,
            "has_excel": excel_path is not None,
            "is_uploaded": info.get("is_uploaded", False),
            "is_sample": info.get("is_sample", False),
            "original_filename": info.get("original_filename", info["default_filename"]),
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
    registry = get_active_registry()
    if sys_key not in registry:
        return jsonify({"error": f"Unknown POS system '{system_id}'"}), 404

    sys_info = registry[sys_key]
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
    registry = get_active_registry()
    if sys_key not in registry:
        return jsonify({"error": f"Unknown POS system '{system_id}'"}), 404

    sys_info = registry[sys_key]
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


@app.route("/api/upload", methods=["POST"])
def upload_file():
    """
    Handle user uploading an arbitrary POS Excel export file (.xlsx, .xls).
    Automatically inspects and detects whether the workbook is Clover or KwickPOS,
    parses the menu hierarchy, converts to the 4-tier tree, runs the audit engine,
    and returns the resulting tree data.
    """
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded in request form ('file' field required)."}), 400

    uploaded_file = request.files["file"]
    if not uploaded_file or not uploaded_file.filename:
        return jsonify({"error": "No file selected for upload."}), 400

    original_filename = uploaded_file.filename
    ext = os.path.splitext(original_filename)[1].lower()
    if ext not in [".xlsx", ".xls"]:
        return jsonify({
            "error": f"Invalid file format '{ext}'. Please upload an Excel workbook (.xlsx or .xls)."
        }), 400

    os.makedirs(IMPORTS_DIR, exist_ok=True)
    os.makedirs(EXPORTS_DIR, exist_ok=True)

    safe_name = secure_filename(original_filename)
    if not safe_name:
        safe_name = f"uploaded_menu{ext}"

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stored_filename = f"{timestamp}_{safe_name}"
    save_path = os.path.join(IMPORTS_DIR, stored_filename)
    uploaded_file.save(save_path)

    # 1. Automatic format detection
    detection = detect_vendor(save_path)
    vendor = detection.get("vendor", "unknown")

    if vendor == "unknown":
        return jsonify({
            "error": "Unrecognized POS Format",
            "message": detection.get(
                "message",
                "The uploaded file could not be identified as Clover or KwickPOS."
            ),
            "detection": detection,
        }), 400

    # 2. Select appropriate parser
    parser_class = CloverParser if vendor == "clover" else KwickPOSParser
    try:
        parser = parser_class()
        pos_dict = parser.parse(save_path, force_detect=True)
    except Exception as exc:
        return jsonify({
            "error": f"Failed to parse {detection['display_name']} workbook: {exc}",
            "detection": detection,
        }), 500

    # 3. Convert to unified 4-tier tree & run audit engine
    sys_id = f"uploaded_{vendor}_{timestamp}"
    tree_filename = f"{sys_id}_tree.json"
    tree_export_path = os.path.join(EXPORTS_DIR, tree_filename)

    try:
        tree_data = convert_to_tree(
            pos_dict,
            export_path=tree_export_path,
            run_audits=True,
            auto_export=True,
        )
    except Exception as exc:
        return jsonify({
            "error": f"Failed to build menu tree: {exc}",
            "detection": detection,
        }), 500

    # 4. Register in SYSTEM_REGISTRY so switching & refreshing work seamlessly
    display_title = f"{detection['display_name']} ({original_filename})"
    SYSTEM_REGISTRY[sys_id] = {
        "name": display_title,
        "parser_class": parser_class,
        "default_filename": stored_filename,
        "tree_filename": tree_filename,
        "vendor": vendor,
        "display_name": detection["display_name"],
        "original_filename": original_filename,
        "is_uploaded": True,
    }

    return jsonify({
        "success": True,
        "system_id": sys_id,
        "vendor": vendor,
        "vendor_name": detection["display_name"],
        "confidence": detection["confidence"],
        "filename": original_filename,
        "detection": detection,
        "tree": tree_data,
    })


@app.route("/api/export/excel", methods=["GET", "POST"])
def export_excel():
    """
    Export a menu tree to an authentic Clover or KwickPOS Excel workbook (.xlsx).
    Handles both JSON POST and GET query parameters.
    """
    if request.method == "POST":
        req_data = request.get_json(silent=True) or request.form.to_dict() or {}
    else:
        req_data = request.args.to_dict()

    system_id = req_data.get("system_id", "clover").lower().strip()
    target_format = (req_data.get("format") or req_data.get("vendor") or "").lower().strip()
    export_type = (req_data.get("export_type") or req_data.get("purpose") or req_data.get("type") or "").lower().strip()
    user_filename = (req_data.get("filename") or "").strip()

    try:
        cash_discount_pct = float(req_data.get("cash_discount_pct", req_data.get("pct", 4.0)) or 4.0)
    except (ValueError, TypeError):
        cash_discount_pct = 4.0

    cash_discount_mode = (req_data.get("cash_discount_mode") or req_data.get("mode") or "multiply").lower().strip()
    price_basis = (req_data.get("price_basis") or "original").lower().strip()
    if price_basis not in ("original", "card"):
        price_basis = "original"

    is_price_sheet = (
        export_type in ("price_sheet", "dual_pricing", "cash_discount", "prices")
        or target_format in ("price_sheet", "dual_pricing", "cash_discount", "prices")
    )

    # 1. Resolve tree data
    tree_data = req_data.get("tree")
    if not tree_data:
        registry = get_active_registry()
        sys_key = system_id
        if sys_key not in registry:
            sys_key = next((k for k in registry if k in sys_key), "clover" if "clover" in registry else (next(iter(registry)) if registry else "clover"))

        sys_info = registry.get(sys_key) or SAMPLE_SYSTEM_REGISTRY.get("clover")
        tree_path = os.path.join(EXPORTS_DIR, sys_info["tree_filename"])
        if not os.path.exists(tree_path):
            excel_path = _find_excel_file(sys_info["default_filename"])
            if excel_path:
                try:
                    parser = sys_info["parser_class"]()
                    pos_dict = parser.parse(excel_path)
                    tree_data = convert_to_tree(pos_dict, export_path=tree_path)
                except Exception as exc:
                    return jsonify({"error": f"Failed to generate tree for export: {exc}"}), 500
            else:
                return jsonify({"error": f"Menu tree file for '{sys_info['name']}' not found."}), 404
        else:
            try:
                with open(tree_path, "r", encoding="utf-8") as f:
                    tree_data = json.load(f)
            except Exception as exc:
                return jsonify({"error": f"Failed to load tree: {exc}"}), 500

    # 2. Determine target vendor format if not explicitly provided
    if not is_price_sheet and not target_format:
        tree_system = (tree_data.get("details", {}).get("system") or "").lower()
        if "kwick" in tree_system or "kwick" in system_id:
            target_format = "kwickpos"
        else:
            target_format = "clover"

    # 3. Format and sanitize output filename
    today_str = datetime.now().strftime("%Y%m%d")
    if is_price_sheet:
        default_name = f"Menu_Dual_Pricing_Price_Sheet_{today_str}.xlsx"
    else:
        default_vendor_label = "KwickPOS" if "kwick" in target_format else "Clover"
        default_name = f"{default_vendor_label}_Menu_Export_{today_str}.xlsx"

    if not user_filename:
        user_filename = default_name
    else:
        # Enforce .xlsx extension
        if not (user_filename.lower().endswith(".xlsx") or user_filename.lower().endswith(".xls")):
            user_filename = f"{user_filename}.xlsx"

    # Sanitize for safe filesystem handling while keeping download filename clean
    safe_download_name = secure_filename(user_filename)
    if not safe_download_name or not safe_download_name.endswith(".xlsx"):
        safe_download_name = default_name

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    server_filename = f"export_{timestamp}_{safe_download_name}"
    server_file_path = os.path.join(EXPORTS_DIR, server_filename)

    try:
        if is_price_sheet:
            export_tree_to_excel(
                tree_data,
                server_file_path,
                vendor=target_format,
                cash_discount_pct=cash_discount_pct,
                mode=cash_discount_mode,
                export_type="price_sheet",
            )
        else:
            export_tree_to_excel(
                tree_data,
                server_file_path,
                vendor=target_format,
                price_basis=price_basis,
                cash_discount_pct=cash_discount_pct,
                mode=cash_discount_mode,
            )

        return send_file(
            server_file_path,
            as_attachment=True,
            download_name=safe_download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as exc:
        return jsonify({"error": f"Excel export failed: {exc}"}), 500


if __name__ == "__main__":
    import argparse
    cli_parser = argparse.ArgumentParser(description="POS Menu Visualizer Web App")
    cli_parser.add_argument(
        "--samples",
        "--dev",
        "--test",
        "--demo",
        action="store_true",
        dest="load_samples",
        help="Preload test/sample POS systems (Clover, KwickPOS) for development and testing",
    )
    cli_parser.add_argument("--port", type=int, default=5000, help="Server port (default 5000)")
    cli_args, _ = cli_parser.parse_known_args()

    if cli_args.load_samples:
        app.config["LOAD_SAMPLES"] = True
        os.environ["LOAD_SAMPLES"] = "1"
    else:
        app.config["LOAD_SAMPLES"] = False
        os.environ["LOAD_SAMPLES"] = "0"

    # Ensure export directory exists
    os.makedirs(EXPORTS_DIR, exist_ok=True)
    os.makedirs(IMPORTS_DIR, exist_ok=True)
    print("=" * 60)
    print("POS MENU VISUALIZER & AUDIT TOOL")
    if should_load_samples():
        print("Mode: Development / Testing (Sample files preloaded)")
    else:
        print("Mode: Production (Clean state — ready for menu file import)")
    print(f"Running locally at: http://127.0.0.1:{cli_args.port}")
    print("=" * 60)
    app.run(host="127.0.0.1", port=cli_args.port, debug=False)
