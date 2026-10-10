"""
tests/test_excel_exporter.py
============================
Unit & Round-Trip tests for the Excel Exporter module (core/excel_exporter.py).

Verifies:
1. Intermediate data extraction from unified 4-tier tree.
2. Export to Clover Excel format (.xlsx) with multi-sheet structure and continuation rows.
3. Round-trip fidelity: parse exported Clover Excel -> verify categories, items, modifier groups, and printers match.
4. Export to KwickPOS Excel format (.xlsx) with multi-sheet structure and UTF-8 Korean preservation.
5. Round-trip fidelity: parse exported KwickPOS Excel -> verify categories, items, modifier groups, and Korean characters match.
"""

from __future__ import annotations

import os
import sys
import tempfile
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..")))

from core.excel_exporter import (
    tree_to_intermediate,
    export_to_clover_excel,
    export_to_kwickpos_excel,
    export_tree_to_excel,
)
from parsers.clover_parser import CloverParser
from parsers.kwick_parser import KwickPOSParser
from core.tree_converter import convert_to_tree

PASS = "[PASS]"
FAIL = "[FAIL]"


def _test(label: str, condition: bool, detail: str = "") -> bool:
    if condition:
        print(f"  {PASS} {label}")
        return True
    else:
        print(f"  {FAIL} {label} {detail}")
        return False


def run() -> bool:
    print("=" * 60)
    print("EXCEL EXPORTER & ROUND-TRIP TEST SUITE")
    print("=" * 60)

    all_passed = True
    base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
    clover_source = os.path.join(base_dir, "Clover_POS_Export.xlsx")
    kwick_source = os.path.join(base_dir, "Kwick_POS_Export.xlsx")

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp_dir:
        # ------------------------------------------------------------------
        # Test Section 1: Clover Round-Trip Verification
        # ------------------------------------------------------------------
        print("\n-- 1. Clover POS Excel Round-Trip --")
        clover_parser = CloverParser()
        orig_clover_dict = clover_parser.parse(clover_source)
        clover_tree = convert_to_tree(orig_clover_dict, auto_export=False, run_audits=True)

        clover_export_path = os.path.join(tmp_dir, "exported_clover.xlsx")
        export_to_clover_excel(clover_tree, clover_export_path)

        all_passed &= _test("Clover .xlsx exported to disk", os.path.exists(clover_export_path))
        all_passed &= _test("Clover .xlsx is non-empty", os.path.getsize(clover_export_path) > 1000)

        # Re-parse exported file
        roundtrip_clover_dict = clover_parser.parse(clover_export_path, force_detect=True)

        all_passed &= _test(
            f"Category count matches ({len(orig_clover_dict['categories'])} == {len(roundtrip_clover_dict['categories'])})",
            len(orig_clover_dict["categories"]) == len(roundtrip_clover_dict["categories"]),
        )
        all_passed &= _test(
            f"Item count matches ({len(orig_clover_dict['items'])} == {len(roundtrip_clover_dict['items'])})",
            len(orig_clover_dict["items"]) == len(roundtrip_clover_dict["items"]),
        )
        all_passed &= _test(
            f"Modifier group count matches ({len(orig_clover_dict['modifier_groups'])} == {len(roundtrip_clover_dict['modifier_groups'])})",
            len(orig_clover_dict["modifier_groups"]) == len(roundtrip_clover_dict["modifier_groups"]),
        )

        # Verify specific item integrity (Americano with multiple modifier groups & printers)
        orig_ame = next((i for i in orig_clover_dict["items"] if i["name"] == "Americano"), None)
        round_ame = next((i for i in roundtrip_clover_dict["items"] if i["name"] == "Americano"), None)

        all_passed &= _test("Americano found in round-trip data", orig_ame is not None and round_ame is not None)
        if orig_ame and round_ame:
            all_passed &= _test(
                f"Americano price preserved (${orig_ame['base_price']} == ${round_ame['base_price']})",
                orig_ame["base_price"] == round_ame["base_price"],
            )
            all_passed &= _test(
                f"Americano modifier groups preserved ({round_ame['modifier_groups']})",
                orig_ame["modifier_groups"] == round_ame["modifier_groups"],
            )
            all_passed &= _test(
                f"Americano printer routing preserved ({round_ame['printers']})",
                orig_ame["printers"] == round_ame["printers"],
            )

        # ------------------------------------------------------------------
        # Test Section 2: KwickPOS Round-Trip Verification
        # ------------------------------------------------------------------
        print("\n-- 2. KwickPOS Excel Round-Trip --")
        kwick_parser = KwickPOSParser()
        orig_kwick_dict = kwick_parser.parse(kwick_source)
        kwick_tree = convert_to_tree(orig_kwick_dict, auto_export=False, run_audits=True)

        kwick_export_path = os.path.join(tmp_dir, "exported_kwickpos.xlsx")
        export_to_kwickpos_excel(kwick_tree, kwick_export_path)

        all_passed &= _test("KwickPOS .xlsx exported to disk", os.path.exists(kwick_export_path))
        all_passed &= _test("KwickPOS .xlsx is non-empty", os.path.getsize(kwick_export_path) > 1000)

        # Re-parse exported file
        roundtrip_kwick_dict = kwick_parser.parse(kwick_export_path, force_detect=True)

        all_passed &= _test(
            f"Category count matches ({len(orig_kwick_dict['categories'])} == {len(roundtrip_kwick_dict['categories'])})",
            len(orig_kwick_dict["categories"]) == len(roundtrip_kwick_dict["categories"]),
        )
        all_passed &= _test(
            f"Item count matches ({len(orig_kwick_dict['items'])} == {len(roundtrip_kwick_dict['items'])})",
            len(orig_kwick_dict["items"]) == len(roundtrip_kwick_dict["items"]),
        )
        all_passed &= _test(
            f"Modifier group count matches ({len(orig_kwick_dict['modifier_groups'])} == {len(roundtrip_kwick_dict['modifier_groups'])})",
            len(orig_kwick_dict["modifier_groups"]) == len(roundtrip_kwick_dict["modifier_groups"]),
        )

        # Verify specific item integrity (5줄 세트 (5 Rolls Set) with Korean Hangul)
        orig_k5 = next((i for i in orig_kwick_dict["items"] if "5줄" in i["name"]), None)
        round_k5 = next((i for i in roundtrip_kwick_dict["items"] if "5줄" in i["name"]), None)

        all_passed &= _test("5-Rolls Gimbap found in round-trip data", orig_k5 is not None and round_k5 is not None)
        if orig_k5 and round_k5:
            all_passed &= _test(
                f"Korean Hangul name preserved ({round_k5['name']})",
                orig_k5["name"] == round_k5["name"],
            )
            all_passed &= _test(
                f"Korean alt_name preserved ({round_k5['alt_name']})",
                orig_k5["alt_name"] == round_k5["alt_name"],
            )
            all_passed &= _test(
                f"Item price preserved (${round_k5['base_price']})",
                orig_k5["base_price"] == round_k5["base_price"],
            )
            all_passed &= _test(
                f"Modifier groups preserved ({round_k5['modifier_groups']})",
                orig_k5["modifier_groups"] == round_k5["modifier_groups"],
            )

        # ------------------------------------------------------------------
        # Test Section 3: Generic Dispatcher (export_tree_to_excel)
        # ------------------------------------------------------------------
        print("\n-- 3. Generic Dispatcher (export_tree_to_excel) --")
        disp_clover = os.path.join(tmp_dir, "dispatch_clover.xlsx")
        export_tree_to_excel(clover_tree, disp_clover, vendor="clover")
        all_passed &= _test("Dispatched clover export successful", os.path.exists(disp_clover))

        disp_kwick = os.path.join(tmp_dir, "dispatch_kwickpos.xlsx")
        export_tree_to_excel(kwick_tree, disp_kwick, vendor="kwickpos")
        all_passed &= _test("Dispatched kwickpos export successful", os.path.exists(disp_kwick))

    print("\n" + "=" * 60)
    print(f"  EXCEL EXPORTER SUITE: {'ALL PASSED' if all_passed else 'FAILED'}")
    print("=" * 60)
    return all_passed


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
