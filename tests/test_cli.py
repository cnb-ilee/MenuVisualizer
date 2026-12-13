"""
tests/test_cli.py
=================
Unit tests for package metadata, CLI entrypoint (--help), and tree normalization.
"""

import os
import subprocess
import sys

_SRC_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src"))
if _SRC_DIR not in sys.path:
    sys.path.insert(0, _SRC_DIR)

from menu_visualizer import __version__
from menu_visualizer.app.app import normalize_menu_tree


def test_package_version_present():
    assert isinstance(__version__, str) and len(__version__) > 0


def test_cli_module_help():
    proc = subprocess.run(
        [sys.executable, "-m", "menu_visualizer", "--help"],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0
    assert "--server" in proc.stdout
    assert "--browser" in proc.stdout
    assert "--samples" in proc.stdout


def test_normalize_menu_tree_fills_defaults():
    minimal = {
        "name": "Test Bistro",
        "children": [
            {
                "name": "Appetizers",
                "children": [
                    {
                        "name": "Gyoza",
                        "details": {"base_price": 7.95, "description": "Pan-fried"},
                        "children": [
                            {
                                "name": "Style",
                                "children": [
                                    {"name": "Steamed", "details": {"price": 0.0}},
                                ],
                            }
                        ],
                    }
                ],
            }
        ],
    }
    norm = normalize_menu_tree(minimal)
    assert norm["id"] == "root"
    assert norm["type"] == "root"
    cat = norm["children"][0]
    assert cat["type"] == "category"
    item = cat["children"][0]
    assert item["type"] == "item"
    assert item["details"]["extra_fields"]["Description"] == "Pan-fried"
    assert item["details"]["printers"] == []
    mg = item["children"][0]
    assert mg["type"] == "modifier_group"
    mod = mg["children"][0]
    assert mod["type"] == "modifier"
    assert mod["details"]["price"] == 0.0
