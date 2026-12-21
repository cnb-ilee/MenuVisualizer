"""
tests/test_audit_engine.py
===========================
Comprehensive Test Suite for core/audit_engine.py (Phase 4 & Usability Upgrades).

Tests:
1. KR Detection Removal: Confirms `has_korean` and `korean_nodes_count` are omitted.
2. Grammar & Spelling Check: Inspects node text for English and Korean typos, punctuation,
   unbalanced brackets, duplicate words, hanging conjunctions, and broken Jamo.
3. Price Outlier Detection: Flags prices exceeding 2.5x category average.
4. Kitchen & KDS Printer Routing Check: Identifies items lacking printer routing.
5. Combo / Modifier Integrity Check: Flags combo keywords with 0 attached modifier groups.
6. Modifier Surcharge Threshold Check: Flags modifiers priced above parent item base price.
7. Multi-Channel Pricing Vectors: Validates cash discount, online ordering, and delivery markups.
8. Tree-Wide Audit & Summary Rollup: Validates root-level totals and issues aggregation.
9. Real Clover and KwickPOS Audits: Verifies end-to-end ingestion and auditing.

HOW TO RUN:
    .venv\\Scripts\\python tests\\test_audit_engine.py
"""

from __future__ import annotations

import os
import sys
import warnings

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.core.schema import NodeType, build_node, build_item_details, build_modifier_details
from menu_visualizer.core.audit_engine import (
    is_korean_text,
    calculate_pricing_vectors,
    audit_node_grammar,
    audit_category_price_outliers,
    audit_item_node,
    run_audit,
)
from menu_visualizer.parsers.clover_parser import CloverParser
from menu_visualizer.parsers.kwick_parser import KwickPOSParser
from menu_visualizer.core.tree_converter import convert_to_tree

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
    print("AUDIT ENGINE — Usability Upgrade Test Suite")
    print("=" * 60)

    results = []

    # ── 1. KR Detection Removal & Backward Compatibility ─────────────
    print("\n-- Rule 1: KR Detection Removal & Backward Compatibility --")

    # Helper function still operates without errors
    results.append(check("Helper is_korean_text('녹차') is True", is_korean_text("녹차") is True))
    results.append(check("Helper is_korean_text('Burger') is False", is_korean_text("Burger") is False))

    # Audit engine no longer sets details['has_korean']
    node_kr = build_node("test_kr", "Green Tea", NodeType.ITEM, alt_name="녹차")
    run_audit(build_node("root_kr", "Root", NodeType.ROOT, children=[build_node("cat", "Cat", NodeType.CATEGORY, children=[node_kr])]))
    results.append(check("Node details does NOT contain 'has_korean'", "has_korean" not in node_kr.get("details", {})))

    # ── 2. Grammar & Typo Detection (English & Korean) ────────────────
    print("\n-- Rule 2: Grammar & Typo Checks (English & Korean) --")

    # 2a. Unbalanced Brackets
    node_bracket = build_node("n_brk", "Chicken (Spicy", NodeType.ITEM)
    audit_node_grammar(node_bracket)
    has_bracket_warn = any("Unbalanced" in w.get("message", "") for w in node_bracket.get("details", {}).get("audit_warnings", []))
    results.append(check("Unbalanced bracket 'Chicken (Spicy' flagged", has_bracket_warn and "GRAMMAR_OR_SPELLING_WARNING" in node_bracket["details"]["errors"]))

    # 2b. English Consecutive Repeated Words
    node_dup_en = build_node("n_dup_en", "Hot hot wings", NodeType.ITEM)
    audit_node_grammar(node_dup_en)
    has_dup_en = any("Repeated consecutive word" in w.get("message", "") for w in node_dup_en.get("details", {}).get("audit_warnings", []))
    results.append(check("English repeated word 'Hot hot wings' flagged", has_dup_en))

    # 2c. Korean Consecutive Repeated Words
    node_dup_kr = build_node("n_dup_kr", "치즈 추가 추가", NodeType.ITEM)
    audit_node_grammar(node_dup_kr)
    has_dup_kr = any("Repeated consecutive Korean word" in w.get("message", "") for w in node_dup_kr.get("details", {}).get("audit_warnings", []))
    results.append(check("Korean repeated word '치즈 추가 추가' flagged", has_dup_kr))

    # 2d. Irregular Punctuation (Multiple Commas / Repeated punctuation)
    node_multi_punct = build_node("n_multi_p", "Burger,,Fries", NodeType.ITEM)
    audit_node_grammar(node_multi_punct)
    has_multi_p = any("Consecutive duplicate punctuation" in w.get("message", "") for w in node_multi_punct.get("details", {}).get("audit_warnings", []))
    results.append(check("Duplicate punctuation 'Burger,,Fries' flagged", has_multi_p))

    # 2e. Menu abbreviations and symbols (w/, BLT, 12oz, Soup / Salad) are NOT flagged as grammar errors
    menu_item_valid = build_node("n_valid_menu", "Burger w/ Fries (12oz)", NodeType.ITEM)
    audit_node_grammar(menu_item_valid)
    has_no_false_alarm = len(menu_item_valid.get("details", {}).get("audit_warnings", [])) == 0
    results.append(check("Realistic menu abbreviations 'Burger w/ Fries (12oz)' not flagged", has_no_false_alarm))

    # 2f. Standalone Uncomposed Korean Jamo
    node_jamo = build_node("n_jamo", "후라이드 치킨ㄱ", NodeType.ITEM)
    audit_node_grammar(node_jamo)
    has_jamo = any("Uncomposed standalone Korean character" in w.get("message", "") for w in node_jamo.get("details", {}).get("audit_warnings", []))
    results.append(check("Standalone Korean Jamo '치킨ㄱ' flagged", has_jamo))

    # 2g. Common Korean Restaurant Menu Typos (찌게 -> 찌개, 떡복이 -> 떡볶이)
    node_kr_typo = build_node("n_kr_typo", "김치찌게", NodeType.ITEM)
    audit_node_grammar(node_kr_typo)
    has_kr_typo = any("김치찌게" in w.get("message", "") and "찌개" in w.get("message", "") for w in node_kr_typo.get("details", {}).get("audit_warnings", []))
    results.append(check("Korean typo '김치찌게' flagged with suggestion '찌개'", has_kr_typo))

    node_kr_typo2 = build_node("n_kr_typo2", "해물 떡복이", NodeType.ITEM)
    audit_node_grammar(node_kr_typo2)
    has_kr_typo2 = any("떡복이" in w.get("message", "") and "떡볶이" in w.get("message", "") for w in node_kr_typo2.get("details", {}).get("audit_warnings", []))
    results.append(check("Korean typo '떡복이' flagged with suggestion '떡볶이'", has_kr_typo2))

    # 2h. Common English Restaurant Menu Typos (Source -> Sauce, Sandwitch -> Sandwich)
    node_en_typo = build_node("n_en_typo", "Sweet Chili Source", NodeType.ITEM)
    audit_node_grammar(node_en_typo)
    has_en_typo = any("Source" in w.get("message", "") and "Sauce" in w.get("message", "") for w in node_en_typo.get("details", {}).get("audit_warnings", []))
    results.append(check("English typo 'Sweet Chili Source' flagged with suggestion 'Sauce'", has_en_typo))

    node_en_typo2 = build_node("n_en_typo2", "Turkey Sandwitch", NodeType.ITEM)
    audit_node_grammar(node_en_typo2)
    has_en_typo2 = any("Sandwitch" in w.get("message", "") and "Sandwich" in w.get("message", "") for w in node_en_typo2.get("details", {}).get("audit_warnings", []))
    results.append(check("English typo 'Turkey Sandwitch' flagged with suggestion 'Sandwich'", has_en_typo2))

    # 2i. Gibberish, Elongation, and Quotes Detection
    node_quotes = build_node("n_quote", 'Combo "Special', NodeType.ITEM)
    audit_node_grammar(node_quotes)
    has_quote_warn = any("Unclosed double quotation mark" in w.get("message", "") for w in node_quotes.get("details", {}).get("audit_warnings", []))
    results.append(check("Unclosed quotes in 'Combo \"Special' flagged", has_quote_warn))

    node_elongated = build_node("n_elong", "Cooool Latte", NodeType.ITEM)
    audit_node_grammar(node_elongated)
    has_elong_warn = any("Excessive repeated characters" in w.get("message", "") for w in node_elongated.get("details", {}).get("audit_warnings", []))
    results.append(check("Excessive repeated characters in 'Cooool Latte' flagged", has_elong_warn))

    node_gibberish = build_node("n_gibb", "asdfghjk", NodeType.ITEM)
    audit_node_grammar(node_gibberish)
    has_gibb_warn = any("gibberish" in w.get("message", "").lower() or "keyboard" in w.get("message", "").lower() for w in node_gibberish.get("details", {}).get("audit_warnings", []))
    results.append(check("Keyboard mashing gibberish 'asdfghjk' flagged", has_gibb_warn))

    node_gibb_text = build_node("n_gibb_txt", "some gibberish", NodeType.ITEM)
    audit_node_grammar(node_gibb_text)
    has_gibb_txt = any("placeholder" in w.get("message", "").lower() or "gibberish" in w.get("message", "").lower() for w in node_gibb_text.get("details", {}).get("audit_warnings", []))
    results.append(check("Placeholder text 'some gibberish' flagged", has_gibb_txt))

    node_abbr = build_node("n_abbr", "BLT Sandwich & BBQ #1", NodeType.ITEM)
    audit_node_grammar(node_abbr)
    has_no_false_alarm_abbr = len(node_abbr.get("details", {}).get("audit_warnings", [])) == 0
    results.append(check("Common abbreviations 'BLT Sandwich & BBQ #1' not flagged", has_no_false_alarm_abbr))

    # Clean text has 0 warnings
    clean_node = build_node("clean_1", "Grilled Chicken Sandwich", NodeType.ITEM, alt_name="치킨 샌드위치")
    audit_node_grammar(clean_node)
    results.append(check("Clean node produces zero grammar warnings", len(clean_node.get("details", {}).get("audit_warnings", [])) == 0))

    # 2j. Node Edit Recheck & Manual Ignore Options
    print("\n-- Rule 2j: Node Edit Recheck & Manual Ignore Options --")
    editable_node = build_node("edit_1", "김치찌게", NodeType.ITEM)
    audit_node_grammar(editable_node)
    results.append(check("Typo present before edit", "GRAMMAR_OR_SPELLING_WARNING" in editable_node["details"]["errors"]))
    
    # 1. User fixes typo -> cleared
    editable_node["name"] = "김치찌개"
    editable_node["details"]["errors"] = []
    editable_node["details"]["audit_warnings"] = []
    audit_node_grammar(editable_node)
    results.append(check("Correcting typo to '김치찌개' clears grammar warning", len(editable_node["details"]["audit_warnings"]) == 0))

    # 2. User edits further and introduces gibberish -> recreated!
    editable_node["name"] = "asdfghjk"
    editable_node["details"]["errors"] = []
    editable_node["details"]["audit_warnings"] = []
    audit_node_grammar(editable_node)
    results.append(check("Editing further to gibberish 'asdfghjk' recreates warning", "GRAMMAR_OR_SPELLING_WARNING" in editable_node["details"]["errors"]))

    # Manually ignored warning is suppressed by specific signature
    ignored_sig = "GRAMMAR_OR_SPELLING_WARNING:Name '김치찌게': Common Korean typo '찌게' detected (suggested spelling: '찌개')."
    ignored_node = build_node("ign_1", "김치찌게", NodeType.ITEM, details={"ignored_signatures": [ignored_sig]})
    audit_node_grammar(ignored_node)
    results.append(check("Manually ignored warning signature is suppressed on re-audit", "GRAMMAR_OR_SPELLING_WARNING" not in ignored_node["details"].get("errors", [])))

    # ── 3. Price Outlier Detection ───────────────────────────────────
    print("\n-- Rule 3: Price Outlier Detection --")

    item_10 = build_node("i1", "Item A", NodeType.ITEM, details=build_item_details(base_price=10.0))
    item_12 = build_node("i2", "Item B", NodeType.ITEM, details=build_item_details(base_price=12.0))
    item_14 = build_node("i3", "Item C", NodeType.ITEM, details=build_item_details(base_price=14.0))
    item_outlier = build_node("i4", "Gold Steak", NodeType.ITEM, details=build_item_details(base_price=45.0))

    cat_node = build_node("cat_test", "Appetizers", NodeType.CATEGORY, children=[item_10, item_12, item_14, item_outlier])
    audit_category_price_outliers(cat_node)

    results.append(check("Normal item ($10) has no price anomaly error", "POTENTIAL_PRICE_ANOMALY" not in item_10["details"]["errors"]))
    results.append(check("Outlier item ($45 vs avg $20.25) flagged with POTENTIAL_PRICE_ANOMALY", "POTENTIAL_PRICE_ANOMALY" in item_outlier["details"]["errors"]))

    # ── 4. Kitchen & KDS Printer Routing Check ────────────────────────
    print("\n-- Rule 4: Kitchen & KDS Printer Routing Check --")

    routed_item = build_node("i_routed", "Burger", NodeType.ITEM, details=build_item_details(base_price=12.0, printers=["KITCHEN", "EXPEDITOR"]))
    audit_item_node(routed_item)
    results.append(check("Item with printers is NOT flagged", "MISSING_PRINTER_ROUTING" not in routed_item["details"]["errors"]))

    unrouted_item = build_node("i_unrouted", "Fries", NodeType.ITEM, details=build_item_details(base_price=4.0, printers=[]))
    audit_item_node(unrouted_item)
    results.append(check("Item with empty printers is flagged MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" in unrouted_item["details"]["errors"]))

    unrouted_kwick = build_node("i_kwick_unrouted", "Ramen", NodeType.ITEM, details=build_item_details(base_price=8.0, printers=[]))
    audit_item_node(unrouted_kwick, check_printers=False)
    results.append(check("Item with check_printers=False is NOT flagged MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" not in unrouted_kwick["details"]["errors"]))

    # ── 5. Combo / Modifier Integrity Check ───────────────────────────
    print("\n-- Rule 5: Combo / Modifier Integrity Check --")

    combo_no_mods = build_node("c1", "Lunch Combo Set", NodeType.ITEM, details=build_item_details(base_price=15.0, printers=["KITCHEN"]))
    audit_item_node(combo_no_mods)
    results.append(check("Combo item with 0 modifier groups is flagged POSSIBLE_MISSING_MODIFIERS", "POSSIBLE_MISSING_MODIFIERS" in combo_no_mods["details"]["errors"]))

    combo_kr = build_node("c2", "김밥 세트", NodeType.ITEM, details=build_item_details(base_price=15.0, printers=["KITCHEN"]))
    audit_item_node(combo_kr)
    results.append(check("Korean '세트' with 0 modifier groups is flagged", "POSSIBLE_MISSING_MODIFIERS" in combo_kr["details"]["errors"]))

    # ── 6. Modifier Surcharge Threshold Check ────────────────────────
    print("\n-- Rule 6: Modifier Surcharge Threshold Check --")

    mod_normal = build_node("m1", "Extra Shot", NodeType.MODIFIER, details=build_modifier_details(price=1.50))
    mod_expensive = build_node("m2", "Whole Cake Addon", NodeType.MODIFIER, details=build_modifier_details(price=25.00))
    mg_coffee = build_node("mg_coffee", "Addons", NodeType.MODIFIER_GROUP, children=[mod_normal, mod_expensive])

    coffee_item = build_node("c_item", "Espresso", NodeType.ITEM, details=build_item_details(base_price=3.50, printers=["BAR"]), children=[mg_coffee])
    audit_item_node(coffee_item)

    results.append(check("Normal modifier ($1.50 <= $3.50) NOT flagged", "MODIFIER_EXCEEDS_BASE_PRICE" not in mod_normal["details"]["errors"]))
    results.append(check("Overpriced modifier ($25.00 > $3.50) flagged MODIFIER_EXCEEDS_BASE_PRICE", "MODIFIER_EXCEEDS_BASE_PRICE" in mod_expensive["details"]["errors"]))

    # ── 7. Multi-Channel Pricing Vectors ──────────────────────────────
    print("\n-- Rule 7: Multi-Channel Pricing Vectors --")

    vectors = calculate_pricing_vectors(10.00)
    results.append(check("Cash discount vector (-4% = $9.60)", vectors.get("cash") == 9.60, f"got {vectors.get('cash')}"))
    results.append(check("Online ordering vector (+10% = $11.00)", vectors.get("online") == 11.00, f"got {vectors.get('online')}"))
    results.append(check("Delivery marketplace vector (+25% = $12.50)", vectors.get("delivery") == 12.50, f"got {vectors.get('delivery')}"))

    # ── 8. Tree-Wide Audit & Summary Rollup ────────────────────────────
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
    results.append(check("korean_nodes_count is removed from audit_summary", "korean_nodes_count" not in summary))
    results.append(check("items_audited == 2", summary.get("items_audited") == 2, f"got {summary.get('items_audited')}"))
    results.append(check("items_with_issues == 2", summary.get("items_with_issues") == 2, f"got {summary.get('items_with_issues')}"))
    results.append(check("total_issues >= 2", summary.get("total_issues", 0) >= 2, f"got {summary.get('total_issues')}"))

    # ── 9. Real Clover & KwickPOS Verification ────────────────────────
    print("\n-- Test Menu Audit Verification --")

    c_exp = CLOVER_EXPECTED
    clover_raw = CloverParser().parse(CLOVER_TEST_MENU)
    clover_tree = convert_to_tree(clover_raw, auto_export=False)
    clover_summary = clover_tree.get("details", {}).get("audit_summary", {})
    c_counts = clover_summary.get("issue_counts", {})

    results.append(check("Clover test menu tree has audit_summary", bool(clover_summary)))
    results.append(check(f"Clover items audited == {c_exp['items']}", clover_summary.get("items_audited") == c_exp["items"], f"got {clover_summary.get('items_audited')}"))
    results.append(check(f"Clover flags unrouted items ({c_exp['items_with_no_printer']} expected)", c_counts.get("MISSING_PRINTER_ROUTING", 0) == c_exp["items_with_no_printer"], f"got {c_counts.get('MISSING_PRINTER_ROUTING', 0)}"))
    results.append(check(f"Clover flags price outliers ({c_exp['price_anomalies']} expected)", c_counts.get("POTENTIAL_PRICE_ANOMALY", 0) == c_exp["price_anomalies"], f"got {c_counts.get('POTENTIAL_PRICE_ANOMALY', 0)}"))
    results.append(check(f"Clover flags combo without modifiers ({c_exp['possible_missing_modifiers']} expected)", c_counts.get("POSSIBLE_MISSING_MODIFIERS", 0) == c_exp["possible_missing_modifiers"], f"got {c_counts.get('POSSIBLE_MISSING_MODIFIERS', 0)}"))
    results.append(check(f"Clover flags modifiers priced above their item ({c_exp['modifier_exceeds_base_price']} expected)", c_counts.get("MODIFIER_EXCEEDS_BASE_PRICE", 0) == c_exp["modifier_exceeds_base_price"], f"got {c_counts.get('MODIFIER_EXCEEDS_BASE_PRICE', 0)}"))
    print(f"         Clover audit findings: {c_counts}")

    k_exp = KWICK_EXPECTED
    kwick_raw = KwickPOSParser().parse(KWICK_TEST_MENU)
    kwick_tree = convert_to_tree(kwick_raw, auto_export=False)
    kwick_summary = kwick_tree.get("details", {}).get("audit_summary", {})
    k_counts = kwick_summary.get("issue_counts", {})

    results.append(check("KwickPOS test menu tree has audit_summary", bool(kwick_summary)))
    results.append(check(f"KwickPOS items audited == {k_exp['items']}", kwick_summary.get("items_audited") == k_exp["items"], f"got {kwick_summary.get('items_audited')}"))
    results.append(check(f"KwickPOS flags price outliers ({k_exp['price_anomalies']} expected)", k_counts.get("POTENTIAL_PRICE_ANOMALY", 0) == k_exp["price_anomalies"], f"got {k_counts.get('POTENTIAL_PRICE_ANOMALY', 0)}"))
    results.append(check(f"KwickPOS flags set without modifiers ({k_exp['possible_missing_modifiers']} expected)", k_counts.get("POSSIBLE_MISSING_MODIFIERS", 0) == k_exp["possible_missing_modifiers"], f"got {k_counts.get('POSSIBLE_MISSING_MODIFIERS', 0)}"))
    results.append(check("KwickPOS suppresses false-positive MISSING_PRINTER_ROUTING", "MISSING_PRINTER_ROUTING" not in kwick_summary.get("issue_counts", {})))
    print(f"         KwickPOS audit findings: {kwick_summary.get('issue_counts', {})}")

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
