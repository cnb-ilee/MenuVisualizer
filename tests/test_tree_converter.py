"""
tests/test_tree_converter.py
============================
Tests for core/tree_converter.py and 4-tier menu tree generation.

HOW TO RUN:
    .venv\\Scripts\\python tests\\test_tree_converter.py
"""

import json
import os
import sys
import tempfile
import warnings

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.core.schema import NodeType
from menu_visualizer.core.tree_converter import convert_to_tree
from menu_visualizer.parsers.clover_parser import CloverParser
from menu_visualizer.parsers.kwick_parser import KwickPOSParser

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import CLOVER_TEST_MENU, KWICK_TEST_MENU, CLOVER_EXPECTED, KWICK_EXPECTED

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
    print("TREE CONVERTER — Test Suite")
    print("=" * 60)

    results = []

    # ── 1. Synthetic Data: 4-Tier Structure ──────────────────────────
    print("\n-- 4-Tier Hierarchy Verification --")

    synthetic_dict = {
        "system": "TestPOS",
        "categories": [
            {"id": "cat_1", "name": "Beverages", "alt_name": "음료"},
        ],
        "modifier_groups": [
            {
                "id": "mg_size",
                "name": "Size Option",
                "alt_name": None,
                "auto_popup": True,
                "min_select": 1,
                "max_select": 1,
                "modifiers": [
                    {"name": "Regular", "alt_name": None, "price": 0.0, "required_qty": None, "max_qty": None},
                    {"name": "Large", "alt_name": None, "price": 1.0, "required_qty": None, "max_qty": None},
                ],
            }
        ],
        "items": [
            {
                "id": "item_tea",
                "category": "Beverages",
                "name": "Green Tea",
                "alt_name": "녹차",
                "base_price": 3.50,
                "cost": 0.50,
                "sku": "GT001",
                "printers": ["KITCHEN"],
                "hidden": False,
                "taxable": True,
                "discountable": True,
                "modifier_groups": ["Size Option"],
                "extra_fields": {"Calories": "10"},
            }
        ],
    }

    with tempfile.TemporaryDirectory() as tmp_dir:
        test_export = os.path.join(tmp_dir, "test_tree.json")
        tree = convert_to_tree(synthetic_dict, export_path=test_export)

        # Level 0: Root
        results.append(check("Root type == 'root'", tree.get("type") == NodeType.ROOT))
        results.append(check("Root name contains system name", "TestPOS" in tree.get("name", "")))
        results.append(check("Root has children (categories)", len(tree.get("children", [])) == 1))

        # Level 1: Category
        cat_node = tree["children"][0]
        results.append(check("Level 1 type == 'category'", cat_node.get("type") == NodeType.CATEGORY))
        results.append(check("Category name == 'Beverages'", cat_node.get("name") == "Beverages"))
        results.append(check("Category alt_name == '음료'", cat_node.get("alt_name") == "음료"))
        results.append(check("Category has children (items)", len(cat_node.get("children", [])) == 1))

        # Level 2: Item
        item_node = cat_node["children"][0]
        results.append(check("Level 2 type == 'item'", item_node.get("type") == NodeType.ITEM))
        results.append(check("Item name == 'Green Tea'", item_node.get("name") == "Green Tea"))
        results.append(check("Item alt_name == '녹차'", item_node.get("alt_name") == "녹차"))
        results.append(check("Item price == 3.50", item_node["details"].get("base_price") == 3.50))
        results.append(check("Item printers == ['KITCHEN']", item_node["details"].get("printers") == ["KITCHEN"]))
        results.append(check("Item extra_fields preserved", item_node["details"].get("extra_fields", {}).get("Calories") == "10"))
        results.append(check("Item has children (modifier groups)", len(item_node.get("children", [])) == 1))

        # Level 3: Modifier Group
        mg_node = item_node["children"][0]
        results.append(check("Level 3 type == 'modifier_group'", mg_node.get("type") == NodeType.MODIFIER_GROUP))
        results.append(check("Modifier group name == 'Size Option'", mg_node.get("name") == "Size Option"))
        results.append(check("Modifier group auto_popup == True", mg_node["details"].get("auto_popup") is True))
        results.append(check("Modifier group has children (modifiers)", len(mg_node.get("children", [])) == 2))

        # Level 4: Modifier
        mod1 = mg_node["children"][0]
        mod2 = mg_node["children"][1]
        results.append(check("Level 4 type == 'modifier'", mod1.get("type") == NodeType.MODIFIER))
        results.append(check("Modifier 1 name == 'Regular'", mod1.get("name") == "Regular"))
        results.append(check("Modifier 1 price == 0.0", mod1["details"].get("price") == 0.0))
        results.append(check("Modifier 2 name == 'Large'", mod2.get("name") == "Large"))
        results.append(check("Modifier 2 price == 1.0", mod2["details"].get("price") == 1.0))
        results.append(check("Modifier children is empty list", mod1.get("children") == []))

        # Export file verification
        results.append(check("Export JSON file created on disk", os.path.exists(test_export)))
        with open(test_export, "r", encoding="utf-8") as f:
            disk_tree = json.load(f)
        results.append(check("Exported JSON matches in-memory tree", disk_tree["id"] == "root" and len(disk_tree["children"]) == 1))

    # ── 2. Fallbacks: Orphan Items ───────────────────────────────────
    print("\n-- Fallback & Orphan Handling --")

    orphan_dict = {
        "system": "FallbackPOS",
        "categories": [],
        "modifier_groups": [],
        "items": [
            {"id": "orphan_1", "name": "Mystery Item", "category": "NonExistentCat", "base_price": 5.0}
        ],
    }
    orphan_tree = convert_to_tree(orphan_dict, auto_export=False)
    results.append(check("Creates category for orphan item", len(orphan_tree["children"]) == 1))
    results.append(check("Category name matches item's category", orphan_tree["children"][0]["name"] == "NonExistentCat"))
    results.append(check("Orphan item placed inside category", len(orphan_tree["children"][0]["children"]) == 1))

    # ── 3. Real Clover Export Conversion ──────────────────────────────
    print("\n-- Clover Test Menu Conversion --")

    clover_ref = CLOVER_TEST_MENU
    results.append(check("Clover test menu exists", os.path.exists(clover_ref)))
    if os.path.exists(clover_ref):
        clover_dict = CloverParser().parse(clover_ref)
        clover_tree = convert_to_tree(clover_dict)
        c_exp = CLOVER_EXPECTED

        results.append(check("Clover tree root is valid", clover_tree.get("id") == "root"))
        results.append(check(f"Clover categories created == {c_exp['categories']} (got {len(clover_tree['children'])})", len(clover_tree["children"]) == c_exp["categories"]))

        total_clover_items = sum(len(cat["children"]) for cat in clover_tree["children"])
        results.append(check(f"All {c_exp['items']} Clover items placed in tree (got {total_clover_items})", total_clover_items == c_exp["items"]))

        spot_name = c_exp["spot_item"]["name"]
        spot_item = None
        for cat in clover_tree["children"]:
            for item in cat["children"]:
                if item["name"] == spot_name:
                    spot_item = item
                    break
            if spot_item:
                break

        results.append(check(f"{spot_name} found in converted tree", spot_item is not None))
        if spot_item:
            got_groups = [mg["name"] for mg in spot_item["children"]]
            results.append(check(
                f"{spot_name} has its modifier groups attached in order (got {got_groups})",
                got_groups == c_exp["spot_item"]["modifier_groups"]
            ))
            results.append(check(
                "Modifier group children are of type 'modifier'",
                all(m["type"] == NodeType.MODIFIER for mg in spot_item["children"] for m in mg["children"])
            ))

        results.append(check("exports/clover_tree.json exists", os.path.exists("exports/clover_tree.json")))

    # ── 4. KwickPOS Test Menu Conversion ──────────────────────────────
    print("\n-- KwickPOS Test Menu Conversion --")

    kwick_ref = KWICK_TEST_MENU
    results.append(check("KwickPOS test menu exists", os.path.exists(kwick_ref)))
    if os.path.exists(kwick_ref):
        kwick_dict = KwickPOSParser().parse(kwick_ref)
        kwick_tree = convert_to_tree(kwick_dict)
        k_exp = KWICK_EXPECTED

        results.append(check("KwickPOS tree root is valid", kwick_tree.get("id") == "root"))
        results.append(check(f"KwickPOS categories created == {k_exp['categories']} (got {len(kwick_tree['children'])})", len(kwick_tree["children"]) == k_exp["categories"]))

        total_kwick_items = sum(len(cat["children"]) for cat in kwick_tree["children"])
        results.append(check(f"All {k_exp['items']} KwickPOS items placed in tree (got {total_kwick_items})", total_kwick_items == k_exp["items"]))

        set_name = k_exp["spot_item"]["name_contains"]
        set_item = None
        for cat in kwick_tree["children"]:
            for item in cat["children"]:
                if set_name in item["name"]:
                    set_item = item
                    break
            if set_item:
                break

        results.append(check(f"{set_name} item found in converted tree", set_item is not None))
        if set_item:
            results.append(check(
                f"5줄 세트 has modifier group attached (got {len(set_item['children'])})",
                len(set_item["children"]) >= 1
            ))
            mg = set_item["children"][0]
            results.append(check(
                f"Modifier group has individual roll options (got {len(mg['children'])})",
                len(mg["children"]) >= 1
            ))

        results.append(check("exports/kwickpos_tree.json exists", os.path.exists("exports/kwickpos_tree.json")))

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
