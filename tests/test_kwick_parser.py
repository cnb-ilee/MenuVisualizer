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

EXCEL_FILE = os.path.join("reference", "Kwick_POS_Export.xlsx")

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
        print("  Place the KwickPOS export in the project root and re-run.")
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

    results.append(check(f"Categories >= 1  (got {n_cats})",     n_cats >= 1))
    results.append(check(f"Modifier groups >= 1  (got {n_mgs})", n_mgs >= 1))
    results.append(check(f"Items >= 1  (got {n_items})",         n_items >= 1))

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

    # ── Spot check: 5줄 세트 item ────────────────────────────────────────────

    print("\n-- Spot Check: '5줄 세트 (5 Rolls Set)' --")
    set_item = next(
        (i for i in result["items"] if "5줄 세트" in i.get("name", "")), None
    )
    results.append(check("5줄 세트 item found", set_item is not None))
    if set_item:
        results.append(check(
            f"alt_name present  (got '{set_item.get('alt_name')}')",
            bool(set_item.get("alt_name"))
        ))
        results.append(check(
            f"Has a modifier group  (got {set_item.get('modifier_groups')})",
            len(set_item.get("modifier_groups", [])) > 0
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

    # Real-world import check if test file HelloWings_KwickPOS.xlsx is present in imports
    hellowings_file = os.path.join(os.path.dirname(__file__), "..", "imports", "20261024_170708_HelloWings_KwickPOS.xlsx")
    if os.path.exists(hellowings_file):
        hw_result = parser.parse(hellowings_file, force_detect=True)
        results.append(check(
            "HelloWings import: 16 modifier groups parsed",
            len(hw_result["modifier_groups"]) == 16,
            detail=f"got {len(hw_result['modifier_groups'])}"
        ))
        hw_wings = next((i for i in hw_result["items"] if i.get("name") == "Chicken Wings 6 pcs"), None)
        results.append(check(
            "HelloWings import: 'Chicken Wings 6 pcs' resolves 'Group 1' & 'Group 3'",
            hw_wings is not None and hw_wings.get("modifier_groups") == ["Chicken Style", "Chicken Flavor", "Chicken Sides"],
            detail=f"got {hw_wings.get('modifier_groups') if hw_wings else 'None'}"
        ))
        hw_tree = convert_to_tree(hw_result, auto_export=False)
        hw_tree_wings = None
        for cat in hw_tree.get("children", []):
            for itm in cat.get("children", []):
                if itm.get("name") == "Chicken Wings 6 pcs":
                    hw_tree_wings = itm
                    break
        hw_tree_mgs = [mg["name"] for mg in hw_tree_wings.get("children", [])] if hw_tree_wings else []
        results.append(check(
            "HelloWings tree: 'Chicken Wings 6 pcs' has all 3 modifier groups attached",
            hw_tree_mgs == ["Chicken Style", "Chicken Flavor", "Chicken Sides"],
            detail=f"got {hw_tree_mgs}"
        ))

    # Real-world import check if test file kwickpos_3.xlsx is present in imports
    real_import_file = os.path.join(os.path.dirname(__file__), "..", "imports", "20261022_171249_kwickpos_3.xlsx")
    if os.path.exists(real_import_file):
        real_result = parser.parse(real_import_file)
        fam_meal = next((i for i in real_result["items"] if i.get("name") == "FAMILY MEAL FOR 2"), None)
        results.append(check(
            "Real KwickPOS import: 'FAMILY MEAL FOR 2' has 4 modifier groups",
            fam_meal is not None and len(fam_meal.get("modifier_groups", [])) == 4,
            detail=f"got {fam_meal.get('modifier_groups') if fam_meal else 'Item not found'}"
        ))

        # Check conversion to tree
        real_tree = convert_to_tree(real_result, auto_export=False)
        fam_tree_node = None
        for cat in real_tree.get("children", []):
            for itm in cat.get("children", []):
                if itm.get("name") == "FAMILY MEAL FOR 2":
                    fam_tree_node = itm
                    break
        results.append(check(
            "Real KwickPOS tree: 'FAMILY MEAL FOR 2' has 4 modifier group child nodes",
            fam_tree_node is not None and len(fam_tree_node.get("children", [])) == 4,
            detail=f"got {len(fam_tree_node.get('children', [])) if fam_tree_node else 'None'}"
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
