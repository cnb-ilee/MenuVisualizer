"""
tests/test_schema.py
=====================
Phase 1 tests for core/schema.py.

HOW TO RUN:
    .\.venv\Scripts\python tests\test_schema.py

What this tests:
  - NodeType enum has all required values
  - build_node() returns a correctly structured dict
  - build_node() sets correct defaults for optional fields
  - build_item_details() and build_modifier_details() return correct structure
  - Node type value is stored as a plain string (not an Enum object)
"""

import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from menu_visualizer.core.schema import (
    NodeType,
    build_node,
    build_item_details,
    build_modifier_details,
    build_modifier_group_details,
)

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
    print("SCHEMA MODULE — Phase 1 Test Suite")
    print("=" * 60)

    results = []

    # ── NodeType enum ────────────────────────────────────────────────────────

    print("\n-- NodeType Enum --")
    results.append(check("NodeType.CATEGORY  == 'category'",       NodeType.CATEGORY == "category"))
    results.append(check("NodeType.ITEM      == 'item'",           NodeType.ITEM == "item"))
    results.append(check("NodeType.MODIFIER_GROUP == 'modifier_group'", NodeType.MODIFIER_GROUP == "modifier_group"))
    results.append(check("NodeType.MODIFIER  == 'modifier'",       NodeType.MODIFIER == "modifier"))

    # ── build_node() structure ───────────────────────────────────────────────

    print("\n-- build_node() Structure --")
    node = build_node("id_001", "Test Item", NodeType.ITEM)

    results.append(check("Returns a dict",              isinstance(node, dict)))
    results.append(check("'id' field present",          "id" in node))
    results.append(check("'name' field present",        "name" in node))
    results.append(check("'type' field present",        "type" in node))
    results.append(check("'alt_name' field present",    "alt_name" in node))
    results.append(check("'details' field present",     "details" in node))
    results.append(check("'children' field present",    "children" in node))

    results.append(check("id == 'id_001'",              node["id"] == "id_001"))
    results.append(check("name == 'Test Item'",         node["name"] == "Test Item"))
    results.append(check(
        "type is a plain string (not Enum object)",
        isinstance(node["type"], str) and node["type"] == "item"
    ))

    # ── build_node() defaults ────────────────────────────────────────────────

    print("\n-- build_node() Defaults --")
    results.append(check("alt_name defaults to None",       node["alt_name"] is None))
    results.append(check("details defaults to empty dict",  node["details"] == {}))
    results.append(check("children defaults to empty list", node["children"] == []))

    # ── build_node() with all args ───────────────────────────────────────────

    print("\n-- build_node() With All Arguments --")
    full_node = build_node(
        "cat_1",
        "기본 김밥 Plain Gimbap",
        NodeType.CATEGORY,
        alt_name="기본 김밥",
        details={"note": "test"},
        children=[{"id": "child_1"}],
    )
    results.append(check("alt_name set correctly",    full_node["alt_name"] == "기본 김밥"))
    results.append(check("details set correctly",     full_node["details"] == {"note": "test"}))
    results.append(check("children set correctly",    len(full_node["children"]) == 1))
    results.append(check("Korean name preserved",
        "기본 김밥" in full_node["name"]
    ))

    # ── build_item_details() ─────────────────────────────────────────────────

    print("\n-- build_item_details() --")
    details = build_item_details(base_price=4.50, printers=["KDS"])

    results.append(check("Returns a dict",              isinstance(details, dict)))
    results.append(check("'base_price' present",        "base_price" in details))
    results.append(check("'printers' present",          "printers" in details))
    results.append(check("'errors' present",            "errors" in details))
    results.append(check("base_price == 4.50",          details["base_price"] == 4.50))
    results.append(check("printers == ['KDS']",         details["printers"] == ["KDS"]))
    results.append(check("errors defaults to []",       details["errors"] == []))
    results.append(check("taxable defaults to True",    details["taxable"] is True))
    results.append(check("discountable defaults to True", details["discountable"] is True))
    results.append(check("hidden defaults to False",    details["hidden"] is False))
    results.append(check("show_on_pos defaults to True", details["show_on_pos"] is True))

    inactive_details = build_item_details(base_price=4.50, hidden=True)
    results.append(check("hidden=True sets show_on_pos=False", inactive_details["show_on_pos"] is False and inactive_details["hidden"] is True))

    no_pos_details = build_item_details(base_price=4.50, show_on_pos=False)
    results.append(check("show_on_pos=False sets hidden=True", no_pos_details["hidden"] is True and no_pos_details["show_on_pos"] is False))

    # ── build_modifier_details() ─────────────────────────────────────────────

    print("\n-- build_modifier_details() --")
    mod_details = build_modifier_details(price=1.50, max_qty=3)

    results.append(check("Returns a dict",          isinstance(mod_details, dict)))
    results.append(check("price == 1.50",           mod_details["price"] == 1.50))
    results.append(check("max_qty == 3",            mod_details["max_qty"] == 3))
    results.append(check("errors defaults to []",   mod_details["errors"] == []))

    # ── build_modifier_group_details() ───────────────────────────────────────

    print("\n-- build_modifier_group_details() --")
    mg_details = build_modifier_group_details(auto_popup=True, min_select=1, max_select=2)

    results.append(check("Returns a dict",          isinstance(mg_details, dict)))
    results.append(check("auto_popup == True",      mg_details["auto_popup"] is True))
    results.append(check("min_select == 1",         mg_details["min_select"] == 1))
    results.append(check("max_select == 2",         mg_details["max_select"] == 2))

    # ── Full node composition ────────────────────────────────────────────────

    print("\n-- Full Node Composition (category > item) --")
    child = build_node(
        "item_001", "Americano", NodeType.ITEM,
        details=build_item_details(base_price=4.50, printers=["KDS"])
    )
    parent = build_node(
        "cat_001", "Basic Coffee", NodeType.CATEGORY,
        children=[child]
    )

    results.append(check("Parent type == 'category'",        parent["type"] == "category"))
    results.append(check("Child embedded in parent",         len(parent["children"]) == 1))
    results.append(check("Child type == 'item'",             parent["children"][0]["type"] == "item"))
    results.append(check("Child price == 4.5",               parent["children"][0]["details"]["base_price"] == 4.5))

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
