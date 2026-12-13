"""
tests/test_clover_parser.py
============================
Phase 1 tests for CloverParser.

HOW TO RUN:
    .\.venv\Scripts\python tests\test_clover_parser.py

What this tests:
  - Parser returns the correct system name
  - Expected counts for categories, modifier groups, and items
  - No items have empty names
  - Every modifier group referenced by an item exists in the modifier_groups list
  - Every item's category exists in the categories list
  - Items have their modifier groups correctly collected (multi-row spanning resolved)
  - Printer labels are parsed into a list
  - Prices are returned as floats
"""

import sys
import os
import warnings

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# Allow running from the project root
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.parsers.clover_parser import CloverParser

EXCEL_FILE = os.path.join("reference", "Clover_POS_Export.xlsx")

# ── Helpers ──────────────────────────────────────────────────────────────────

PASS = "  [PASS]"
FAIL = "  [FAIL]"

def check(label: str, condition: bool, detail: str = ""):
    status = PASS if condition else FAIL
    msg = f"{status} {label}"
    if detail:
        msg += f"\n         {detail}"
    print(msg)
    return condition


# ── Run tests ────────────────────────────────────────────────────────────────

def run():
    print("=" * 60)
    print("CLOVER PARSER — Phase 1 Test Suite")
    print("=" * 60)

    if not os.path.exists(EXCEL_FILE):
        print(f"\n  [ERROR] File not found: {EXCEL_FILE}")
        print("  Place the Clover export in the project root and re-run.")
        sys.exit(1)

    parser = CloverParser()
    result = parser.parse(EXCEL_FILE)

    results = []

    # ── Basic structure ──────────────────────────────────────────────────────

    print("\n-- Basic Structure --")
    results.append(check("Result is a dict",              isinstance(result, dict)))
    results.append(check("system == 'Clover'",            result.get("system") == "Clover"))
    results.append(check("'categories' key present",      "categories" in result))
    results.append(check("'modifier_groups' key present", "modifier_groups" in result))
    results.append(check("'items' key present",           "items" in result))

    # ── Counts ───────────────────────────────────────────────────────────────

    print("\n-- Counts --")
    n_cats  = len(result["categories"])
    n_mgs   = len(result["modifier_groups"])
    n_items = len(result["items"])

    results.append(check(f"Categories >= 1  (got {n_cats})",        n_cats >= 1))
    results.append(check(f"Modifier groups >= 1  (got {n_mgs})",    n_mgs >= 1))
    results.append(check(f"Items >= 1  (got {n_items})",            n_items >= 1))

    # ── Item data quality ────────────────────────────────────────────────────

    print("\n-- Item Data Quality --")
    empty_names = [i for i in result["items"] if not i.get("name", "").strip()]
    results.append(check(
        f"No items have empty names  (found {len(empty_names)})",
        len(empty_names) == 0,
        detail=str(empty_names[:3]) if empty_names else ""
    ))

    non_float_prices = [
        i["name"] for i in result["items"]
        if not isinstance(i.get("base_price"), (int, float))
    ]
    results.append(check(
        f"All item prices are numeric  (bad: {len(non_float_prices)})",
        len(non_float_prices) == 0,
        detail=str(non_float_prices[:3]) if non_float_prices else ""
    ))

    non_list_printers = [
        i["name"] for i in result["items"]
        if not isinstance(i.get("printers"), list)
    ]
    results.append(check(
        f"All items have 'printers' as a list  (bad: {len(non_list_printers)})",
        len(non_list_printers) == 0,
        detail=str(non_list_printers[:3]) if non_list_printers else ""
    ))

    non_list_mgs = [
        i["name"] for i in result["items"]
        if not isinstance(i.get("modifier_groups"), list)
    ]
    results.append(check(
        f"All items have 'modifier_groups' as a list  (bad: {len(non_list_mgs)})",
        len(non_list_mgs) == 0
    ))

    # ── Referential integrity ────────────────────────────────────────────────

    print("\n-- Referential Integrity --")
    all_mg_names  = {g["name"] for g in result["modifier_groups"]}
    all_cat_names = {c["name"] for c in result["categories"]}

    unresolved_mgs = [
        (i["name"], mg)
        for i in result["items"]
        for mg in i.get("modifier_groups", [])
        if mg not in all_mg_names
    ]
    results.append(check(
        f"All item modifier group refs resolve  (unresolved: {len(unresolved_mgs)})",
        len(unresolved_mgs) == 0,
        detail=str(unresolved_mgs[:3]) if unresolved_mgs else ""
    ))

    unknown_cats = [
        (i["name"], i["category"])
        for i in result["items"]
        if i.get("category") and i.get("category") != "Uncategorized" and i.get("category") not in all_cat_names
    ]
    results.append(check(
        f"All item categories exist in categories list  (unknown: {len(unknown_cats)})",
        len(unknown_cats) == 0,
        detail=str(unknown_cats[:3]) if unknown_cats else ""
    ))

    # ── Multi-modifier-group collection (row-spanning) ───────────────────────

    print("\n-- Row-Spanning: Multi Modifier Group Collection --")
    multi_mg_items = [i for i in result["items"] if len(i.get("modifier_groups", [])) > 1]
    results.append(check(
        f"At least one item has multiple modifier groups  (found {len(multi_mg_items)})",
        len(multi_mg_items) > 0,
        detail="If 0, row-spanning (ffill) is broken"
    ))

    # ── Sample spot-check ────────────────────────────────────────────────────

    print("\n-- Spot Check: Americano --")
    americano = next((i for i in result["items"] if i["name"] == "Americano"), None)
    results.append(check("Americano item found",            americano is not None))
    if americano:
        results.append(check(
            f"Americano price == 4.5  (got {americano['base_price']})",
            americano["base_price"] == 4.5
        ))
        results.append(check(
            f"Americano printers == ['KDS']  (got {americano['printers']})",
            americano["printers"] == ["KDS"]
        ))
        results.append(check(
            f"Americano has >= 3 modifier groups  (got {len(americano['modifier_groups'])})",
            len(americano["modifier_groups"]) >= 3
        ))

    # ── Summary ──────────────────────────────────────────────────────────────

    passed = sum(results)
    total  = len(results)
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
