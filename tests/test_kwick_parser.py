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
"""

import sys
import os
import warnings
import html

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from parsers.kwick_parser import KwickPOSParser

EXCEL_FILE = "Kwick_POS_Export.xlsx"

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
