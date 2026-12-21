"""
tests/test_kwick_parser.py
===========================
Phase 1 tests for KwickPOSParser.

HOW TO RUN:
    .\.venv\Scripts\python tests\test_kwick_parser.py

What this tests:
  - Parser returns the correct system name
  - Expected counts for categories, modifier groups, and items
  - No items have empty names
  - HTML entities are fully decoded (no &amp; remaining in any string)
  - Bilingual names are preserved (Korean characters present)
  - Every modifier group referenced by an item exists in the modifier_groups list
  - Modifier prices are returned as floats
  - clean_kwick_text() utility handles all encoding depths
  - Multiple modifier groups for a single item (delimited by semicolon, comma, or continuation rows)
"""

import sys
import os
import warnings
import html

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.parsers.kwick_parser import KwickPOSParser

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import KWICK_TEST_MENU, KWICK_EXPECTED

EXCEL_FILE = KWICK_TEST_MENU
EXP = KWICK_EXPECTED

PASS = "  [PASS]"
FAIL = "  [FAIL]"


def check(label: str, condition: bool, detail: str = ""):
    status = PASS if condition else FAIL
    msg = f"{status} {label}"
    if detail:
        msg += f"\n         {detail}"
    print(msg)
    return condition


def has_html_entity(text: str) -> bool:
    """Returns True if text still contains an unescaped HTML entity."""
    return "&amp;" in text or "&lt;" in text or "&gt;" in text or "&quot;" in text


def has_korean(text: str) -> bool:
    """Returns True if text contains at least one Korean Unicode character."""
    return any("\uAC00" <= ch <= "\uD7A3" for ch in text)


def run():
    print("=" * 60)
    print("KWICKPOS PARSER — Phase 1 Test Suite")
    print("=" * 60)

    if not os.path.exists(EXCEL_FILE):
        print(f"\n  [ERROR] File not found: {EXCEL_FILE}")
        print("  Rebuild it with: python tests\\fixtures\\build_test_menus.py")
        sys.exit(1)

    parser = KwickPOSParser()
    result = parser.parse(EXCEL_FILE)

    results = []

    # ── Basic structure ──────────────────────────────────────────────────────

    print("\n-- Basic Structure --")
    results.append(check("Result is a dict",              isinstance(result, dict)))
    results.append(check("system == 'KwickPOS'",          result.get("system") == "KwickPOS"))
    results.append(check("'categories' key present",      "categories" in result))
    results.append(check("'modifier_groups' key present", "modifier_groups" in result))
    results.append(check("'items' key present",           "items" in result))

    # ── Counts ───────────────────────────────────────────────────────────────

    print("\n-- Counts --")
    n_cats  = len(result["categories"])
    n_mgs   = len(result["modifier_groups"])
    n_items = len(result["items"])

    results.append(check(f"Categories == {EXP['categories']}  (got {n_cats})",          n_cats == EXP["categories"]))
    results.append(check(f"Modifier groups == {EXP['modifier_groups']}  (got {n_mgs})", n_mgs == EXP["modifier_groups"]))
    results.append(check(f"Items == {EXP['items']}  (got {n_items})",                   n_items == EXP["items"]))

    # ── HTML entity cleanup ──────────────────────────────────────────────────

    print("\n-- HTML Entity Cleanup --")
    dirty_item_names = [
        i["name"] for i in result["items"] if has_html_entity(i["name"])
    ]
    dirty_cat_names = [
        c["name"] for c in result["categories"] if has_html_entity(c["name"])
    ]
    dirty_mg_names = [
        g["name"] for g in result["modifier_groups"] if has_html_entity(g["name"])
    ]
    dirty_mod_names = [
        m["name"]
        for g in result["modifier_groups"]
        for m in g["modifiers"]
        if has_html_entity(m["name"])
    ]
    results.append(check(
        f"No residual HTML entities in item names  (dirty: {len(dirty_item_names)})",
        len(dirty_item_names) == 0,
        detail=str(dirty_item_names[:3]) if dirty_item_names else ""
    ))
    results.append(check(
        f"No residual HTML entities in category names  (dirty: {len(dirty_cat_names)})",
        len(dirty_cat_names) == 0
    ))
    results.append(check(
        f"No residual HTML entities in modifier group names  (dirty: {len(dirty_mg_names)})",
        len(dirty_mg_names) == 0,
        detail=str(dirty_mg_names[:3]) if dirty_mg_names else ""
    ))
    results.append(check(
        f"No residual HTML entities in modifier names  (dirty: {len(dirty_mod_names)})",
        len(dirty_mod_names) == 0,
        detail=str(dirty_mod_names[:3]) if dirty_mod_names else ""
    ))

    # ── Bilingual / Korean text preservation ─────────────────────────────────

    print("\n-- Bilingual Korean/English Name Preservation --")
    korean_items = [i["name"] for i in result["items"] if has_korean(i["name"])]
    korean_cats  = [c["name"] for c in result["categories"] if has_korean(c["name"])]
    results.append(check(
        f"Items with Korean characters found  (found {len(korean_items)})",
        len(korean_items) > 0,
        detail="If 0, Korean text is being stripped or broken"
    ))
    results.append(check(
        f"Categories with Korean characters found  (found {len(korean_cats)})",
        len(korean_cats) > 0
    ))

    # ── Item data quality ────────────────────────────────────────────────────

    print("\n-- Item Data Quality --")
    empty_names = [i for i in result["items"] if not i.get("name", "").strip()]
    results.append(check(
        f"No items have empty names  (found {len(empty_names)})",
        len(empty_names) == 0
    ))

    non_float_prices = [
        i["name"] for i in result["items"]
        if not isinstance(i.get("base_price"), (int, float))
    ]
    results.append(check(
        f"All item prices are numeric  (bad: {len(non_float_prices)})",
        len(non_float_prices) == 0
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
    all_mg_names = {g["name"] for g in result["modifier_groups"]}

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

    # ── Modifier group data ──────────────────────────────────────────────────

    print("\n-- Modifier Group Data Quality --")
    groups_with_modifiers = [g for g in result["modifier_groups"] if len(g["modifiers"]) > 0]
    results.append(check(
        f"At least one modifier group has modifiers  (found {len(groups_with_modifiers)})",
        len(groups_with_modifiers) > 0
    ))

    non_float_mod_prices = [
        (g["name"], m["name"])
        for g in result["modifier_groups"]
        for m in g["modifiers"]
        if not isinstance(m.get("price"), (int, float))
    ]
    results.append(check(
        f"All modifier prices are numeric  (bad: {len(non_float_mod_prices)})",
        len(non_float_mod_prices) == 0
    ))

    # ── clean_kwick_text unit test ───────────────────────────────────────────

    print("\n-- clean_kwick_text() Utility --")
    clean = KwickPOSParser.clean_kwick_text

    results.append(check(
        "Decodes &amp; correctly",
        clean("Mix &amp; Match") == "Mix & Match"
    ))
    results.append(check(
        "Decodes double-encoded &amp;amp; correctly",
        clean("Mix &amp;amp; Match") == "Mix & Match"
    ))
    results.append(check(
        "Decodes triple-encoded &amp;amp;amp; correctly",
        clean("Mix &amp;amp;amp; Match") == "Mix & Match"
    ))
    results.append(check(
        "Strips surrounding whitespace and newlines",
        clean("\n  Hello World  \n") == "Hello World"
    ))
    results.append(check(
        "Returns empty string for None",
        clean(None) == ""
    ))
    results.append(check(
        "Returns empty string for NaN",
        clean(float("nan")) == ""
    ))
    results.append(check(
        "Preserves Korean characters unchanged",
        clean("세트 Set") == "세트 Set"
    ))

    # ── Spot check: Korean set item ──────────────────────────────────────────

    spot = EXP["spot_item"]
    print(f"\n-- Spot Check: '{spot['name_contains']}' --")
    set_item = next(
        (i for i in result["items"] if spot["name_contains"] in i.get("name", "")), None
    )
    results.append(check(f"{spot['name_contains']} item found", set_item is not None))
    if set_item:
        results.append(check(
            f"alt_name == {spot['alt_name']!r}  (got '{set_item.get('alt_name')}')",
            set_item.get("alt_name") == spot["alt_name"]
        ))
        results.append(check(
            f"modifier groups == {spot['modifier_groups']}  (got {set_item.get('modifier_groups')})",
            set_item.get("modifier_groups") == spot["modifier_groups"]
        ))

    # ── Modifier group reference forms (';' list, alias, bare ID, ',' list, continuation row) ──

    print("\n-- Modifier Group References in the Test Menu --")
    by_name = {i["name"]: i for i in result["items"]}
    for item_name, expected_groups in EXP["item_modifier_groups"].items():
        got = by_name.get(item_name, {}).get("modifier_groups")
        results.append(check(f"{item_name} -> {expected_groups}  (got {got})", got == expected_groups))

    # ── Encoded / messy text in the test menu ────────────────────────────────

    print("\n-- Decoded & Trimmed Names --")
    dec = EXP["decoded_names"]
    results.append(check(f"Category decoded to {dec['category']!r}", dec["category"] in {c["name"] for c in result["categories"]}))
    results.append(check(f"Item decoded to {dec['item']!r}", dec["item"] in by_name))
    results.append(check(f"Modifier group decoded to {dec['modifier_group']!r}", dec["modifier_group"] in all_mg_names))
    results.append(check(f"Whitespace/newline trimmed to {dec['trimmed_item']!r}", dec["trimmed_item"] in by_name))
    results.append(check(
        "Items in an encoded category name still land in the decoded category",
        all(i["category"] == dec["category"] for i in result["items"] if i["name"] in ("Crispy Wumbo Bits", dec["item"]))
    ))
    variable = by_name.get(EXP["variable_price_item"], {})
    results.append(check(
        f"Unit 'Ask Price' maps to Price Type 'Variable'  ({EXP['variable_price_item']})",
        variable.get("extra_fields", {}).get("Price Type") == "Variable"
    ))
    not_taxable = by_name.get("Crispy Wumbo Bits", {})
    results.append(check("Taxable 'N' parses as not taxable", not_taxable.get("taxable") is False))
    not_disc = by_name.get("Free Pickle Cup", {})
    results.append(check("Discountable 'N' parses as not discountable", not_disc.get("discountable") is False))
    topping = next((g for g in result["modifier_groups"] if g["name"] == "Topping Pile"), {})
    results.append(check("Max 0 is treated as no limit (max_select None)", topping.get("max_select") is None))
    nm = EXP["none_modifier"]
    nm_grp = next((g for g in result["modifier_groups"] if g["name"] == nm["group"]), {})
    nm_got = [m["name"] for m in nm_grp.get("modifiers", [])]
    results.append(check(f"Modifier named 'None' is kept  ({nm['group']}: {nm_got})", nm_got == nm["modifiers"]))
    tc = EXP["text_code"]
    tc_got = by_name.get(tc["item"], {}).get(tc["field"])
    results.append(check(f"Short name keeps leading zeros  (got {tc_got!r})", tc_got == tc["value"]))
    heat = next((g for g in result["modifier_groups"] if g["name"] == "Heat Level"), {})
    results.append(check(
        f"Group with name on first row only keeps all 3 options  (got {len(heat.get('modifiers', []))})",
        len(heat.get("modifiers", [])) == 3
    ))

    # ── Multiple Modifier Groups for Single Item ─────────────────────────────

    print("\n-- Multiple Modifier Groups for Single Item --")
    import pandas as pd
    from menu_visualizer.core.tree_converter import convert_to_tree

    # Synthetic DataFrame test for semicolon-separated modifier groups
    synth_df = pd.DataFrame([{
        "KwickPOS-ID": "1001",
        "Category Name": "Meals",
        "Item Name": "Family Combo",
        "Item Alt Name": "패밀리 콤보",
        "Price": 29.99,
        "Modifier Groups": "Chicken Choice; Sauce Option; Side Choice; Drink Choice"
    }])
    parsed_items = parser._parse_items(
        synth_df,
        {"id": "KwickPOS-ID", "category": "Category Name", "name": "Item Name", "alt_name": "Item Alt Name", "price": "Price", "modifier_groups": "Modifier Groups"},
        [],
        known_modifier_groups={"Chicken Choice", "Sauce Option", "Side Choice", "Drink Choice"}
    )
    results.append(check(
        "Parses 4 semicolon-delimited modifier groups for single item",
        len(parsed_items) == 1 and parsed_items[0]["modifier_groups"] == [
            "Chicken Choice", "Sauce Option", "Side Choice", "Drink Choice"
        ],
        detail=f"got {parsed_items[0]['modifier_groups'] if parsed_items else 'None'}"
    ))

    # Test HTML entity with semicolon does not falsely split
    synth_html_df = pd.DataFrame([{
        "KwickPOS-ID": "1002",
        "Category Name": "Combos",
        "Item Name": "Mix Combo",
        "Price": 15.00,
        "Modifier Groups": "Mix &amp;amp; Match Set; Drink &amp; Sides"
    }])
    parsed_html_items = parser._parse_items(
        synth_html_df,
        {"id": "KwickPOS-ID", "category": "Category Name", "name": "Item Name", "price": "Price", "modifier_groups": "Modifier Groups"},
        []
    )
    results.append(check(
        "HTML entities with internal semicolons decode cleanly before splitting",
        len(parsed_html_items) == 1 and parsed_html_items[0]["modifier_groups"] == [
            "Mix & Match Set", "Drink & Sides"
        ],
        detail=f"got {parsed_html_items[0]['modifier_groups'] if parsed_html_items else 'None'}"
    ))

    # Test comma-delimited fallback
    synth_comma_df = pd.DataFrame([{
        "KwickPOS-ID": "1003",
        "Category Name": "Sides",
        "Item Name": "Burger",
        "Price": 9.99,
        "Modifier Groups": "Cheese Option, Bun Option"
    }])
    parsed_comma_items = parser._parse_items(
        synth_comma_df,
        {"id": "KwickPOS-ID", "category": "Category Name", "name": "Item Name", "price": "Price", "modifier_groups": "Modifier Groups"},
        []
    )
    results.append(check(
        "Parses comma-delimited modifier groups when semicolon absent",
        len(parsed_comma_items) == 1 and parsed_comma_items[0]["modifier_groups"] == [
            "Cheese Option", "Bun Option"
        ],
        detail=f"got {parsed_comma_items[0]['modifier_groups'] if parsed_comma_items else 'None'}"
    ))

    # Test continuation rows merging modifier groups for same item ID
    synth_multi_row = pd.DataFrame([
        {
            "KwickPOS-ID": "1004",
            "Category Name": "Entrees",
            "Item Name": "Steak",
            "Price": 25.00,
            "Modifier Groups": "Meat Temp"
        },
        {
            "KwickPOS-ID": "1004",
            "Category Name": "Entrees",
            "Item Name": "Steak",
            "Price": 25.00,
            "Modifier Groups": "Side Choice"
        }
    ])
    parsed_multi_row = parser._parse_items(
        synth_multi_row,
        {"id": "KwickPOS-ID", "category": "Category Name", "name": "Item Name", "price": "Price", "modifier_groups": "Modifier Groups"},
        []
    )
    results.append(check(
        "Merges modifier groups across multiple continuation rows for same item ID",
        len(parsed_multi_row) == 1 and parsed_multi_row[0]["modifier_groups"] == [
            "Meat Temp", "Side Choice"
        ],
        detail=f"got items={len(parsed_multi_row)}, mgs={parsed_multi_row[0]['modifier_groups'] if parsed_multi_row else 'None'}"
    ))

    # ── Group ID and Blank Group Name continuation test ──────────────────────
    print("\n-- Group ID & Blank Group Name Continuation --")
    synth_mods_df = pd.DataFrame([
        {"Group ID": 1, "Group Name": "Chicken Style", "Min": 1, "Max": 1, "Modifier Name": "Crispy", "Price": 0.0},
        {"Group ID": 1, "Group Name": None, "Min": 1, "Max": 1, "Modifier Name": "Naked", "Price": 0.0},
        {"Group ID": 1, "Group Name": None, "Min": 1, "Max": 1, "Modifier Name": "Boneless", "Price": 0.0},
        {"Group ID": 2, "Group Name": "Chicken Flavor", "Min": 1, "Max": 1, "Modifier Name": "Fried", "Price": 0.0},
        {"Group ID": 2, "Group Name": None, "Min": 1, "Max": 1, "Modifier Name": "Sweet & Spicy", "Price": 0.0},
        {"Group ID": 3, "Group Name": "Chicken Sides", "Min": 1, "Max": 1, "Modifier Name": "Radish", "Price": 0.0},
    ])
    parsed_mgs = parser._parse_modifier_groups(
        synth_mods_df,
        {"group_id": "Group ID", "group_name": "Group Name", "min": "Min", "max": "Max", "modifier_name": "Modifier Name", "price": "Price"}
    )
    results.append(check(
        "Parses 3 groups from rows with blank continuation Group Name",
        len(parsed_mgs) == 3,
        detail=f"got {len(parsed_mgs)} groups"
    ))
    g1 = next((g for g in parsed_mgs if g.get("id") == "1"), None)
    results.append(check(
        "Group ID 1 captures all 3 options despite blank Group Name rows",
        g1 is not None and len(g1.get("modifiers", [])) == 3,
        detail=f"got {len(g1.get('modifiers', [])) if g1 else 0} modifiers"
    ))

    synth_items_df = pd.DataFrame([{
        "KwickPOS-ID": "2001",
        "Category Name": "Chicken",
        "Item Name": "Wings 6 pcs",
        "Price": 10.99,
        "Modifier Groups": "Group 1; Chicken Flavor; Group 3",
    }])
    parsed_gid_items = parser._parse_items(
        synth_items_df,
        {"id": "KwickPOS-ID", "category": "Category Name", "name": "Item Name", "price": "Price", "modifier_groups": "Modifier Groups"},
        [],
        known_modifier_groups=parsed_mgs,
    )
    results.append(check(
        "Resolves 'Group 1; Chicken Flavor; Group 3' to canonical group names",
        len(parsed_gid_items) == 1 and parsed_gid_items[0]["modifier_groups"] == [
            "Chicken Style", "Chicken Flavor", "Chicken Sides"
        ],
        detail=f"got {parsed_gid_items[0]['modifier_groups'] if parsed_gid_items else 'None'}"
    ))

    # Tree check on the test menu: every resolved group is attached as a child node
    print("\n-- Test Menu Tree: Modifier Groups Attached --")
    menu_tree = convert_to_tree(result, auto_export=False)
    tree_items = {itm.get("name"): itm for cat in menu_tree.get("children", []) for itm in cat.get("children", [])}
    for item_name, expected_groups in EXP["item_modifier_groups"].items():
        node = tree_items.get(item_name)
        got = [mg["name"] for mg in node.get("children", [])] if node else None
        results.append(check(f"Tree: {item_name} has {expected_groups}  (got {got})", got == expected_groups))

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
