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

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import CLOVER_TEST_MENU, CLOVER_EXPECTED

EXCEL_FILE = CLOVER_TEST_MENU
EXP = CLOVER_EXPECTED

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
        print("  Rebuild it with: python tests\\fixtures\\build_test_menus.py")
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

    n_tax   = len(result.get("tax_rates", []))

    results.append(check(f"Categories == {EXP['categories']}  (got {n_cats})",           n_cats == EXP["categories"]))
    results.append(check(f"Modifier groups == {EXP['modifier_groups']}  (got {n_mgs})",  n_mgs == EXP["modifier_groups"]))
    results.append(check(f"Items == {EXP['items']}  (got {n_items})",                    n_items == EXP["items"]))
    results.append(check(f"Tax rates == {EXP['tax_rates']}  (got {n_tax})",              n_tax == EXP["tax_rates"]))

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

    spot = EXP["spot_item"]
    print(f"\n-- Spot Check: {spot['name']} --")
    item = next((i for i in result["items"] if i["name"] == spot["name"]), None)
    results.append(check(f"{spot['name']} item found", item is not None))
    if item:
        results.append(check(
            f"price == {spot['price']}  (got {item['base_price']})",
            item["base_price"] == spot["price"]
        ))
        results.append(check(
            f"printers == {spot['printers']}  (got {item['printers']})",
            item["printers"] == spot["printers"]
        ))
        results.append(check(
            f"alt_name == {spot['alt_name']!r}  (got {item['alt_name']!r})",
            item["alt_name"] == spot["alt_name"]
        ))
        results.append(check(
            f"modifier groups collected from continuation rows in order  (got {item['modifier_groups']})",
            item["modifier_groups"] == spot["modifier_groups"]
        ))

    # ── Edge cases from the test menu ────────────────────────────────────────

    print("\n-- Edge Cases --")
    by_name = {i["name"]: i for i in result["items"]}
    multi = EXP["multi_printer_item"]
    results.append(check(
        f"Comma-separated printer labels split  ({multi['name']}: {by_name.get(multi['name'], {}).get('printers')})",
        by_name.get(multi["name"], {}).get("printers") == multi["printers"]
    ))
    hidden = by_name.get(EXP["hidden_item"], {})
    results.append(check(
        f"Hidden?=Yes marks item hidden and not shown on POS  ({EXP['hidden_item']})",
        hidden.get("hidden") is True and hidden.get("show_on_pos") is False
    ))
    others_visible = all(not i["hidden"] for i in result["items"] if i["name"] != EXP["hidden_item"])
    results.append(check("All other items are visible", others_visible))
    variable = by_name.get(EXP["variable_price_item"], {})
    results.append(check(
        f"Blank price with Price Type 'Variable' parses as 0.0 and keeps the type  ({EXP['variable_price_item']})",
        variable.get("base_price") == 0.0 and variable.get("extra_fields", {}).get("Price Type") == "Variable"
    ))
    default_tax = [t for t in result.get("tax_rates", []) if t.get("default")]
    results.append(check(f"Exactly one default tax rate  (got {len(default_tax)})", len(default_tax) == 1))

    # ── Regression checks for fixed parser bugs ──────────────────────────────

    print("\n-- Regression: Text Kept As Written --")
    nm = EXP["none_modifier"]
    grp = next((g for g in result["modifier_groups"] if g["name"] == nm["group"]), {})
    got_mods = [m["name"] for m in grp.get("modifiers", [])]
    results.append(check(f"Modifier named 'None' is kept  ({nm['group']}: {got_mods})", got_mods == nm["modifiers"]))
    tc = EXP["text_code"]
    got_code = by_name.get(tc["item"], {}).get("extra_fields", {}).get(tc["field"])
    results.append(check(f"{tc['field']} keeps leading zeros  (got {got_code!r})", got_code == tc["value"]))

    print("\n-- Regression: New Entries With Blank Clover IDs --")
    bi = EXP["blank_id_item"]
    new_item = by_name.get(bi["name"])
    results.append(check(f"Blank-ID item '{bi['name']}' is its own item", new_item is not None))
    if new_item:
        results.append(check(f"  its ID stays blank  (got {new_item['id']!r})", new_item["id"] == ""))
        results.append(check(f"  its category is {bi['category']!r}  (got {new_item['category']!r})", new_item["category"] == bi["category"]))
        results.append(check(
            f"  its continuation row attaches to it  (got {new_item['modifier_groups']})",
            new_item["modifier_groups"] == bi["modifier_groups"]
        ))
    prev_item = by_name.get("Tax-Free Trinket", {})
    results.append(check(
        f"  the item above it is unchanged  (Tax-Free Trinket groups: {prev_item.get('modifier_groups')})",
        prev_item.get("modifier_groups") == []
    ))
    new_cat = next((c for c in result["categories"] if c["name"] == EXP["blank_id_category"]), None)
    results.append(check(
        f"Blank-ID category keeps a blank ID  (got {new_cat['id'] if new_cat else None!r})",
        new_cat is not None and new_cat["id"] == ""
    ))
    new_grp = next((g for g in result["modifier_groups"] if g["name"] == EXP["blank_id_group"]), None)
    results.append(check(
        f"Blank-ID modifier group keeps a blank ID  (got {new_grp['id'] if new_grp else None!r})",
        new_grp is not None and new_grp["id"] == ""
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
