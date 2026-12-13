"""
tests/test_column_detector.py
==============================
Tests for parsers/column_detector.py and config persistence in BasePOSParser.

HOW TO RUN:
    .venv\\Scripts\\python tests\\test_column_detector.py
"""

import os
import sys
import tempfile

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from menu_visualizer.parsers.column_detector import ColumnDetector
from menu_visualizer.parsers.base_parser import BasePOSParser

PASS = "  [PASS]"
FAIL = "  [FAIL]"


def check(label: str, condition: bool, detail: str = ""):
    status = PASS if condition else FAIL
    msg = f"{status} {label}"
    if detail:
        msg += f"\n         {detail}"
    print(msg)
    return condition


def run():
    print("=" * 60)
    print("COLUMN DETECTOR & CONFIG — Test Suite")
    print("=" * 60)

    detector = ColumnDetector()
    results = []

    # ── 1. Scoring Logic ─────────────────────────────────────────────
    print("\n-- Scoring Logic --")

    score_exact = detector._score_candidate("Price", ["price"], [])
    results.append(check("Exact match gets score >= 10", score_exact >= 10, f"got {score_exact}"))

    score_word = detector._score_candidate("Base Price", ["price"], [])
    results.append(check("Whole-word match gets score >= 5", score_word >= 5, f"got {score_word}"))

    score_prefix = detector._score_candidate("Printer Labels", ["printer"], [])
    results.append(check("Prefix match gets score >= 4", score_prefix >= 4, f"got {score_prefix}"))

    score_substr = detector._score_candidate("Default tax rates?", ["tax"], [])
    results.append(check("Substring match gets score >= 2", score_substr >= 2, f"got {score_substr}"))

    score_anti = detector._score_candidate("Category Name", ["name"], ["category"])
    results.append(check("Anti-keyword applies penalty", score_anti < 10, f"got {score_anti}"))

    # ── 2. Greedy Resolution & Extras ────────────────────────────────
    print("\n-- Resolution & Extras --")

    candidates = ["Clover ID", "Name", "Alternate Name", "Price", "Cost", "Mystery Field"]
    specs = {
        "id": {"keywords": ["clover id", "id"], "required": True},
        "name": {"keywords": ["name"], "anti_keywords": ["alt"], "required": True},
        "alt_name": {"keywords": ["alternate name", "alt"], "required": False},
        "price": {"keywords": ["price"], "required": True},
        "cost": {"keywords": ["cost"], "required": False},
    }

    resolved, extras, warns = detector.resolve(candidates, specs)
    results.append(check("id maps to 'Clover ID'", resolved.get("id") == "Clover ID"))
    results.append(check("name maps to 'Name'", resolved.get("name") == "Name"))
    results.append(check("alt_name maps to 'Alternate Name'", resolved.get("alt_name") == "Alternate Name"))
    results.append(check("price maps to 'Price'", resolved.get("price") == "Price"))
    results.append(check("cost maps to 'Cost'", resolved.get("cost") == "Cost"))
    results.append(check("Unmatched column 'Mystery Field' in extras", "Mystery Field" in extras))
    results.append(check("No warnings for matched required fields", len(warns) == 0))

    # ── 3. Unmatched Required Field Warning ──────────────────────────
    print("\n-- Missing Required Fields --")

    specs_missing = {
        "barcode": {"keywords": ["barcode", "upc"], "required": True},
        "optional_notes": {"keywords": ["notes"], "required": False},
    }
    resolved_m, _, warns_m = detector.resolve(["Name", "Price"], specs_missing)
    results.append(check("barcode is None", resolved_m.get("barcode") is None))
    results.append(check("Emits WARNING for required missing barcode", any("WARNING" in w for w in warns_m)))
    results.append(check("Emits INFO for optional missing notes", any("INFO" in w for w in warns_m)))

    # ── 4. Sheet Detection Simulation ────────────────────────────────
    print("\n-- Sheet Detection --")

    sheet_names = ["Instructions & Notes", "Menu Items", "Modifier Options", "Tax Rates"]
    sheet_specs = {
        "items": {"keywords": ["items", "menu items"], "required": True},
        "modifiers": {"keywords": ["modifier options", "modifiers"], "required": True},
    }
    resolved_sheets, extras_sheets, _ = detector.resolve(sheet_names, sheet_specs)
    results.append(check("Maps 'Menu Items' to items", resolved_sheets.get("items") == "Menu Items"))
    results.append(check("Maps 'Modifier Options' to modifiers", resolved_sheets.get("modifiers") == "Modifier Options"))
    results.append(check("'Tax Rates' in extras", "Tax Rates" in extras_sheets))

    # ── 5. Config Persistence in BasePOSParser ────────────────────────
    print("\n-- Config Persistence --")

    class DummyParser(BasePOSParser):
        def parse(self, file_path: str, force_detect: bool = False) -> dict:
            return {}

    with tempfile.TemporaryDirectory() as tmp_dir:
        dummy = DummyParser(config_dir=tmp_dir)
        test_config = {
            "sheets": {"items": "MyItems"},
            "columns": {"items": {"id": "MyID"}},
        }
        saved_path = dummy.save_config("Dummy", test_config)
        results.append(check("Config file created", os.path.exists(saved_path)))

        loaded_config = dummy.load_config("Dummy")
        results.append(check("Loaded config matches saved data", loaded_config is not None and loaded_config.get("sheets", {}).get("items") == "MyItems"))
        results.append(check("Config contains system name", loaded_config.get("system") == "Dummy"))
        results.append(check("Config contains timestamp", "updated_at" in loaded_config))

    # ── Summary ──────────────────────────────────────────────────────
    passed = sum(results)
    total = len(results)
    print()
    print("=" * 60)
    if passed == total:
        print(f"  ALL {total} TESTS PASSED ✓")
    else:
        print(f"  {passed}/{total} PASSED — {total - passed} FAILED ✗")
    print("=" * 60)

    return passed == total


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
