"""
tests/test_audit_engine.py
===========================
Comprehensive Test Suite for core/audit_engine.py (Phase 4).

Tests:
1. Language Safety Check (Korean Hangul / Jamo detection).
2. Price Outlier Detection (2.5x category average rule).
3. Kitchen & KDS Printer Routing Check (missing routing detection).
4. Combo / Modifier Integrity Check (combo keyword with 0 modifier groups).
5. Modifier Surcharge Threshold Check (modifier price > item base price).
6. Multi-Channel Pricing Vectors (cash discount, online ordering, delivery markup).
7. Audit Summary Rollup at Tree Root level.
8. Real Clover and KwickPOS Audits.

HOW TO RUN:
    .venv\\Scripts\\python tests\\test_audit_engine.py
"""

from __future__ import annotations

import os
import sys
import warnings

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from core.schema import NodeType, build_node, build_item_details, build_modifier_details
from core.audit_engine import (
    is_korean_text,
    calculate_pricing_vectors,
    audit_node_language,
    audit_category_price_outliers,
    audit_item_node,
    run_audit,
)
from parsers.clover_parser import CloverParser
from parsers.kwick_parser import KwickPOSParser
from core.tree_converter import convert_to_tree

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
    print("AUDIT ENGINE — Phase 4 Test Suite")
    print("=" * 60)

    results = []

    # ── 1. Language Safety Check ──────────────────────────────────────
    print("\n-- Rule 1: Language Safety Check --")

    results.append(check("Detects Korean Hangul '녹차'", is_korean_text("녹차") is True))
    results.append(check("Detects Korean phrase '5줄 세트 (5 Rolls Set)'", is_korean_text("5줄 세트 (5 Rolls Set)") is True))
    results.append(check("Detects Korean Jamo 'ㄱㄴㄷ'", is_korean_text("ㄱㄴㄷ") is True))
    results.append(check("Returns False for pure English 'Americano'", is_korean_text("Americano") is False))
    results.append(check("Returns False for numbers and symbols '$12.50 #1'", is_korean_text("$12.50 #1") is False))
    results.append(check("Returns False for empty string or None", is_korean_text("") is False and is_korean_text(None) is False))

    node_kr = build_node("test_kr", "Green Tea", NodeType.ITEM, alt_name="녹차")
    audit_node_language(node_kr)
    results.append(check("Node with Korean alt_name sets has_korean=True", node_kr["details"].get("has_korean") is True))

    node_en = build_node("test_en", "Green Tea", NodeType.ITEM, alt_name="Cold Brew")
    audit_node_language(node_en)
    results.append(check("Node with English alt_name sets has_korean=False", node_kr["details"].get("has_korean") is True and node_en["details"].get("has_korean") is False))

    # ── 2. Price Outlier Detection ───────────────────────────────────
    print("\n-- Rule 2: Price Outlier Detection --")

    # Category with normal items ($10, $12, $14 -> avg $12, threshold $30) + 1 anomaly ($45)
    item_10 = build_node("i1", "Item A", NodeType.ITEM, details=build_item_details(base_price=10.0))
    item_12 = build_node("i2", "Item B", NodeType.ITEM, details=build_item_details(base_price=12.0))
    item_14 = build_node("i3", "Item C", NodeType.ITEM, details=build_item_details(base_price=14.0))
    item_outlier = build_node("i4", "Gold Steak", NodeType.ITEM, details=build_item_details(base_price=45.0))

    cat_node = build_node("cat_test", "Appetizers", NodeType.CATEGORY, children=[item_10, item_12, item_14, item_outlier])
    audit_category_price_outliers(cat_node)

    results.append(check("Normal item ($10) has no price anomaly error", "POTENTIAL_PRICE_ANOMALY" not in item_10["details"]["errors"]))
    results.append(check("Outlier item ($45 vs avg $20.25) flagged with POTENTIAL_PRICE_ANOMALY", "POTENTIAL_PRICE_ANOMALY" in item_outlier["details"]["errors"]))
    results.append(check("Outlier warning has descriptive message", any(w.get("code") == "POTENTIAL_PRICE_ANOMALY" for w in item_outlier["details"].get("audit_warnings", []))))

    # Single-item category safety (should not flag since len < 2)
    single_item = build_node("s1", "Solo", NodeType.ITEM, details=build_item_details(base_price=100.0))
    single_cat = build_node("cat_solo", "Special", NodeType.CATEGORY, children=[single_item])
    audit_category_price_outliers(single_cat)
    results.append(check("Single-item category does not flag false positive", "POTENTIAL_PRICE_ANOMALY" not in single_item["details"]["errors"]))

    # ── 3. Kitchen & KDS Printer Routing Check ────────────────────────
    print("\n-- Rule 3: Kitchen & KDS Printer Routing Check --")

    routed_item = build_node("i_routed", "Burger", NodeType.ITEM, details=build_item_details(base_price=12.0, printers=["KITCHEN", "EXPEDITOR"]))
    audit_item_node(routed_item)
    results.append(check("Item with printers is NOT flagged", "MISSING_PRINTER_ROUTING" not in routed_item["details"]["errors"]))

    unrouted_item = build_node("i_unrouted", "Fries", NodeType.ITEM, details=build_item_details(base_price=4.0, printers=[]))
    audit_item_node(unrouted_item)
    results.append(check("Item with empty printers is flagged MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" in unrouted_item["details"]["errors"]))
    results.append(check("Missing printer routing has severity 'error'", any(w.get("code") == "MISSING_PRINTER_ROUTING" and w.get("severity") == "error" for w in unrouted_item["details"].get("audit_warnings", []))))

    # Suppressed printer check (e.g. for KwickPOS where printers are not in export)
    unrouted_kwick = build_node("i_kwick_unrouted", "Ramen", NodeType.ITEM, details=build_item_details(base_price=8.0, printers=[]))
    audit_item_node(unrouted_kwick, check_printers=False)
    results.append(check("Item with check_printers=False is NOT flagged MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" not in unrouted_kwick["details"]["errors"]))

    # ── 4. Combo / Modifier Integrity Check ───────────────────────────
    print("\n-- Rule 4: Combo / Modifier Integrity Check --")

    # Item with combo keyword and NO modifier groups
    combo_no_mods = build_node("c1", "Lunch Combo Set", NodeType.ITEM, details=build_item_details(base_price=15.0, printers=["KITCHEN"]))
    audit_item_node(combo_no_mods)
    results.append(check("Combo item with 0 modifier groups is flagged POSSIBLE_MISSING_MODIFIERS", "POSSIBLE_MISSING_MODIFIERS" in combo_no_mods["details"]["errors"]))

    # Korean combo keyword '세트' with NO modifier groups
    combo_kr = build_node("c2", "김밥 세트", NodeType.ITEM, details=build_item_details(base_price=15.0, printers=["KITCHEN"]))
    audit_item_node(combo_kr)
    results.append(check("Korean '세트' with 0 modifier groups is flagged", "POSSIBLE_MISSING_MODIFIERS" in combo_kr["details"]["errors"]))

    # Item with combo keyword WITH modifier groups
    mg_node = build_node("mg1", "Side Choice", NodeType.MODIFIER_GROUP)
    combo_with_mods = build_node("c3", "Dinner Combo", NodeType.ITEM, details=build_item_details(base_price=20.0, printers=["KITCHEN"]), children=[mg_node])
    audit_item_node(combo_with_mods)
    results.append(check("Combo item WITH modifier groups is NOT flagged", "POSSIBLE_MISSING_MODIFIERS" not in combo_with_mods["details"]["errors"]))

    # Regular item without combo keyword and no modifier groups
    regular_item = build_node("r1", "Iced Latte", NodeType.ITEM, details=build_item_details(base_price=5.0, printers=["BAR"]))
    audit_item_node(regular_item)
    results.append(check("Regular item without combo keyword is NOT flagged", "POSSIBLE_MISSING_MODIFIERS" not in regular_item["details"]["errors"]))

    # ── 5. Modifier Surcharge Threshold Check ────────────────────────
    print("\n-- Rule 5: Modifier Surcharge Threshold Check --")

    mod_normal = build_node("m1", "Extra Shot", NodeType.MODIFIER, details=build_modifier_details(price=1.50))
    mod_expensive = build_node("m2", "Whole Cake Addon", NodeType.MODIFIER, details=build_modifier_details(price=25.00))
    mg_coffee = build_node("mg_coffee", "Addons", NodeType.MODIFIER_GROUP, children=[mod_normal, mod_expensive])

    coffee_item = build_node("c_item", "Espresso", NodeType.ITEM, details=build_item_details(base_price=3.50, printers=["BAR"]), children=[mg_coffee])
    audit_item_node(coffee_item)

    results.append(check("Normal modifier ($1.50 <= $3.50) NOT flagged", "MODIFIER_EXCEEDS_BASE_PRICE" not in mod_normal["details"]["errors"]))
    results.append(check("Overpriced modifier ($25.00 > $3.50) flagged MODIFIER_EXCEEDS_BASE_PRICE", "MODIFIER_EXCEEDS_BASE_PRICE" in mod_expensive["details"]["errors"]))

    # ── 6. Multi-Channel Pricing Vectors ──────────────────────────────
    print("\n-- Multi-Channel Pricing Vectors --")

    vectors = calculate_pricing_vectors(10.00)
    results.append(check("Cash discount vector (-4% = $9.60)", vectors.get("cash") == 9.60, f"got {vectors.get('cash')}"))
    results.append(check("Online ordering vector (+10% = $11.00)", vectors.get("online") == 11.00, f"got {vectors.get('online')}"))
    results.append(check("Delivery marketplace vector (+25% = $12.50)", vectors.get("delivery") == 12.50, f"got {vectors.get('delivery')}"))

    vectors_zero = calculate_pricing_vectors(0.0)
    results.append(check("Zero price produces zero vectors", vectors_zero == {"cash": 0.0, "online": 0.0, "delivery": 0.0}))

    # ── 7. Tree-Wide Audit & Summary Rollup ────────────────────────────
    print("\n-- Full Tree Audit & Summary Rollup --")

    tree = build_node(
        "root", "Test POS Menu Tree", NodeType.ROOT,
        children=[
            build_node("cat1", "Mains", NodeType.CATEGORY, children=[
                build_node("it1", "Burger Combo", NodeType.ITEM, details=build_item_details(base_price=10.0, printers=["KITCHEN"])), # missing mods
                build_node("it2", "Steak", NodeType.ITEM, details=build_item_details(base_price=20.0, printers=[])),                 # missing printers
            ])
        ]
    )

    audited_tree = run_audit(tree)
    summary = audited_tree.get("details", {}).get("audit_summary", {})

    results.append(check("Root details contains audit_summary", bool(summary)))
    results.append(check("items_audited == 2", summary.get("items_audited") == 2, f"got {summary.get('items_audited')}"))
    results.append(check("items_with_issues == 2", summary.get("items_with_issues") == 2, f"got {summary.get('items_with_issues')}"))
    results.append(check("total_issues >= 2", summary.get("total_issues", 0) >= 2, f"got {summary.get('total_issues')}"))
    results.append(check("POSSIBLE_MISSING_MODIFIERS recorded in issue_counts", "POSSIBLE_MISSING_MODIFIERS" in summary.get("issue_counts", {})))
    results.append(check("MISSING_PRINTER_ROUTING recorded in issue_counts", "MISSING_PRINTER_ROUTING" in summary.get("issue_counts", {})))

    # ── 8. Real Clover & KwickPOS Verification ────────────────────────
    print("\n-- Real POS Audit Verification --")

    clover_raw = CloverParser().parse("Clover_POS_Export.xlsx")
    clover_tree = convert_to_tree(clover_raw, auto_export=False)
    clover_summary = clover_tree.get("details", {}).get("audit_summary", {})

    results.append(check("Real Clover tree has audit_summary", bool(clover_summary)))
    results.append(check("Clover items audited == 126", clover_summary.get("items_audited") == 126, f"got {clover_summary.get('items_audited')}"))
    results.append(check("Clover export (all 126 items routed) has 0 missing printer issues", clover_summary.get("issue_counts", {}).get("MISSING_PRINTER_ROUTING", 0) == 0))
    print(f"         Clover audit findings: {clover_summary.get('issue_counts', {})}")

    # Verify that a Clover tree with an unrouted item DOES flag MISSING_PRINTER_ROUTING
    clover_unrouted_tree = build_node(
        "clover_test_root", "Clover Test Menu", NodeType.ROOT,
        details={"system": "Clover"},
        children=[
            build_node("cat1", "Beverages", NodeType.CATEGORY, children=[
                build_node("it1", "Latte", NodeType.ITEM, details=build_item_details(base_price=4.50, printers=[])),
            ])
        ]
    )
    clover_test_summary = run_audit(clover_unrouted_tree).get("details", {}).get("audit_summary", {})
    results.append(check("Clover tree flags MISSING_PRINTER_ROUTING when items lack routing", "MISSING_PRINTER_ROUTING" in clover_test_summary.get("issue_counts", {})))

    kwick_raw = KwickPOSParser().parse("Kwick_POS_Export.xlsx")
    kwick_tree = convert_to_tree(kwick_raw, auto_export=False)
    kwick_summary = kwick_tree.get("details", {}).get("audit_summary", {})

    results.append(check("Real KwickPOS tree has audit_summary", bool(kwick_summary)))
    results.append(check("KwickPOS items audited == 54", kwick_summary.get("items_audited") == 54, f"got {kwick_summary.get('items_audited')}"))
    results.append(check("KwickPOS Korean nodes detected > 40", kwick_summary.get("korean_nodes_count", 0) > 40, f"got {kwick_summary.get('korean_nodes_count')}"))
    results.append(check("KwickPOS suppresses false-positive MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" not in kwick_summary.get("issue_counts", {})))
    print(f"         KwickPOS Korean nodes: {kwick_summary.get('korean_nodes_count')}, issues: {kwick_summary.get('issue_counts', {})}")

    # Summary
    passed = sum(1 for r in results if r)
    total = len(results)
    print("\n" + "=" * 60)
    print(f"  {passed}/{total} TESTS PASSED")
    print("=" * 60)
    return passed == total


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
