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
    export_price_sheet_excel,
)
import openpyxl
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

        # Verify Clover Modifier Groups min_select / max_select export
        import pandas as pd
        synth_clover_dict = {
            "system": "Clover",
            "categories": [{"id": "cat1", "name": "Drinks"}],
            "modifier_groups": [
                {
                    "id": "mg1",
                    "name": "Temperature",
                    "auto_popup": True,
                    "min_select": 1,
                    "max_select": 1,
                    "modifiers": [
                        {"name": "Hot", "price": 0.0},
                        {"name": "Iced", "price": 0.5},
                    ],
                },
                {
                    "id": "mg2",
                    "name": "Toppings",
                    "auto_popup": False,
                    "min_select": None,
                    "max_select": 2,
                    "modifiers": [
                        {"name": "Boba", "price": 0.75},
                        {"name": "Jelly", "price": 0.75},
                    ],
                },
            ],
            "items": [
                {
                    "id": "itm1",
                    "category": "Drinks",
                    "name": "Coffee",
                    "base_price": 3.0,
                    "cost": 0.5,
                    "sku": "",
                    "modifier_groups": ["Temperature", "Toppings"],
                }
            ],
        }
        synth_export_path = os.path.join(tmp_dir, "synth_clover_minmax.xlsx")
        export_to_clover_excel(synth_clover_dict, synth_export_path)
        synth_df = pd.read_excel(synth_export_path, sheet_name="Modifier Groups")
        all_passed &= _test(
            "Clover export sets Required Quantity (min=1) on group header row",
            synth_df.loc[synth_df["Modifier"] == "Hot", "Required Quantity"].iloc[0] == 1,
        )
        all_passed &= _test(
            "Clover export sets Max Quantity (max=1) on group header row",
            synth_df.loc[synth_df["Modifier"] == "Hot", "Max Quantity"].iloc[0] == 1,
        )
        all_passed &= _test(
            "Clover export leaves Required/Max Quantity blank on continuation row",
            pd.isna(synth_df.loc[synth_df["Modifier"] == "Iced", "Required Quantity"].iloc[0])
            and pd.isna(synth_df.loc[synth_df["Modifier"] == "Iced", "Max Quantity"].iloc[0]),
        )
        all_passed &= _test(
            "Clover export leaves Required Quantity blank for optional group (min=None)",
            pd.isna(synth_df.loc[synth_df["Modifier"] == "Boba", "Required Quantity"].iloc[0]),
        )
        all_passed &= _test(
            "Clover export sets Max Quantity (max=2) for optional group on header row",
            synth_df.loc[synth_df["Modifier"] == "Boba", "Max Quantity"].iloc[0] == 2,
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

        # ------------------------------------------------------------------
        # Test Section 4: Dual Pricing / Cash Discount Price Sheet Export
        # ------------------------------------------------------------------
        print("\n-- 4. Dual Pricing Price Sheet Export --")
        price_sheet_path = os.path.join(tmp_dir, "price_sheet_test.xlsx")
        export_price_sheet_excel(clover_tree, price_sheet_path, cash_discount_pct=4.0, mode="multiply")
        all_passed &= _test("Price sheet .xlsx created on disk", os.path.exists(price_sheet_path))

        wb = openpyxl.load_workbook(price_sheet_path)
        all_passed &= _test("Workbook contains 'Price Sheet' worksheet", "Price Sheet" in wb.sheetnames)
        ws = wb["Price Sheet"]

        expected_headers = [
            "Category",
            "Item",
            "Modifier Group",
            "Choice",
            "Original Price",
            "Card Discount Price",
        ]
        actual_headers = [ws.cell(row=1, column=i).value for i in range(1, 7)]
        all_passed &= _test(f"Header columns match expected 6 columns", actual_headers == expected_headers)
        all_passed &= _test(f"Row count > 10 (got {ws.max_row})", ws.max_row > 10)

        # Verify prices & higher card price rule across rows
        prices_valid = True
        card_higher_or_equal = True
        has_item_row = False
        has_mod_row = False
        no_zero_zero_rows = True

        for r_idx in range(2, ws.max_row + 1):
            cat_val = ws.cell(row=r_idx, column=1).value
            item_val = ws.cell(row=r_idx, column=2).value
            group_val = ws.cell(row=r_idx, column=3).value
            choice_val = ws.cell(row=r_idx, column=4).value
            orig_p = ws.cell(row=r_idx, column=5).value
            card_p = ws.cell(row=r_idx, column=6).value

            if not group_val and not choice_val:
                has_item_row = True
            if group_val and choice_val:
                has_mod_row = True

            if orig_p == 0 and card_p == 0:
                no_zero_zero_rows = False

            if orig_p is not None and card_p is not None:
                if isinstance(orig_p, (int, float)) and isinstance(card_p, (int, float)):
                    if card_p < orig_p:
                        card_higher_or_equal = False
                else:
                    prices_valid = False

        all_passed &= _test("Items and modifiers both represented", has_item_row and has_mod_row)
        all_passed &= _test("Prices are valid numeric floats", prices_valid)
        all_passed &= _test("Card Discount Price is always >= Original Price", card_higher_or_equal)
        all_passed &= _test("Rows with both prices $0.00 are excluded", no_zero_zero_rows)

        # Test divide mode via generic dispatcher
        disp_sheet_path = os.path.join(tmp_dir, "dispatch_price_sheet.xlsx")
        export_tree_to_excel(
            kwick_tree,
            disp_sheet_path,
            export_type="price_sheet",
            cash_discount_pct=4.0,
            mode="divide",
        )
        all_passed &= _test("Generic dispatcher exports price sheet (divide mode)", os.path.exists(disp_sheet_path))
        wb_div = openpyxl.load_workbook(disp_sheet_path)
        ws_div = wb_div["Price Sheet"]
        all_passed &= _test("Divide mode price sheet has matching headers", [ws_div.cell(row=1, column=i).value for i in range(1, 7)] == expected_headers)

        # Verify Clover uses margin formula: Card = Orig / (1 - pct) = Orig / 0.96
        clover_margin_checked = False
        for r_idx in range(2, ws.max_row + 1):
            o_val = ws.cell(row=r_idx, column=5).value
            c_val = ws.cell(row=r_idx, column=6).value
            if isinstance(o_val, (int, float)) and o_val > 0:
                expected_clover_card = round(o_val / 0.96, 2)
                clover_margin_checked = (c_val == expected_clover_card)
                break
        all_passed &= _test("Clover price sheet uses margin formula [Card = Orig / (1 - pct)]", clover_margin_checked)

        # Verify KwickPOS uses simple markup formula in divide mode: Orig = Card / (1 + pct) = Card / 1.04
        kwick_markup_checked = False
        for r_idx in range(2, ws_div.max_row + 1):
            o_val = ws_div.cell(row=r_idx, column=5).value
            c_val = ws_div.cell(row=r_idx, column=6).value
            if isinstance(c_val, (int, float)) and c_val > 0:
                expected_kwick_orig = round(c_val / 1.04, 2)
                kwick_markup_checked = (o_val == expected_kwick_orig)
                break
        all_passed &= _test("KwickPOS price sheet uses simple markup formula [Orig = Card / (1 + pct)]", kwick_markup_checked)

        # Verify explicit vendor='kwickpos' applies KwickPOS markup even to a Clover source tree
        kwick_from_clover_path = os.path.join(tmp_dir, "kwick_price_sheet_from_clover.xlsx")
        export_tree_to_excel(
            clover_tree,
            kwick_from_clover_path,
            export_type="price_sheet",
            vendor="kwickpos",
            cash_discount_pct=4.0,
            mode="multiply",
        )
        wb_kc = openpyxl.load_workbook(kwick_from_clover_path)
        ws_kc = wb_kc["Price Sheet"]
        kwick_explicit_vendor_checked = False
        for r_idx in range(2, ws_kc.max_row + 1):
            o_val = ws_kc.cell(row=r_idx, column=5).value
            c_val = ws_kc.cell(row=r_idx, column=6).value
            if isinstance(o_val, (int, float)) and o_val > 0:
                expected_kwick_card = round(o_val * 1.04, 2)
                kwick_explicit_vendor_checked = (c_val == expected_kwick_card)
                break
        all_passed &= _test("Explicit vendor='kwickpos' applies KwickPOS markup [Card = Orig * 1.04] to price sheet", kwick_explicit_vendor_checked)

        # -------------------------------------------------------------
        # Part 4: POS Export with price_basis ("original" vs "card")
        # -------------------------------------------------------------
        print("\n-- Part 4: POS Export Pricing Options (Original vs Card Price) --")

        # 1. Clover Card Price Export
        clover_card_path = os.path.join(tmp_dir, "clover_card_export.xlsx")
        export_tree_to_excel(
            clover_tree,
            clover_card_path,
            vendor="clover",
            price_basis="card",
            cash_discount_pct=4.0,
            mode="multiply",
        )
        all_passed &= _test("Clover exports with price_basis='card'", os.path.exists(clover_card_path))
        wb_clover_card = openpyxl.load_workbook(clover_card_path)
        ws_clover_items = wb_clover_card["Items"]
        ws_clover_mods = wb_clover_card["Modifier Groups"]

        # Verify an item with base price > 0 has card price = orig / 0.96
        sample_item = next(it for it in clover_tree["children"][0]["children"] if it.get("details", {}).get("base_price", 0) > 0)
        orig_item_price = sample_item["details"]["base_price"]
        expected_item_card = round(orig_item_price / 0.96, 2)

        found_item_card = False
        for r in range(2, ws_clover_items.max_row + 1):
            if ws_clover_items.cell(row=r, column=2).value == sample_item["name"]:
                card_val = ws_clover_items.cell(row=r, column=5).value
                if card_val == expected_item_card:
                    found_item_card = True
                break
        all_passed &= _test(f"Clover item '{sample_item['name']}' exported with Card price (${expected_item_card:.2f} vs ${orig_item_price:.2f})", found_item_card)

        # Verify a modifier with price > 0 has card price = orig / 0.96
        sample_mod = None
        for cat in clover_tree["children"]:
            for it in cat["children"]:
                for mg in it.get("children", []):
                    for m in mg.get("children", []):
                        if m.get("details", {}).get("price", 0) > 0:
                            sample_mod = m
                            break
                    if sample_mod: break
                if sample_mod: break
            if sample_mod: break

        if sample_mod:
            orig_mod_price = sample_mod["details"]["price"]
            expected_mod_card = round(orig_mod_price / 0.96, 2)
            found_mod_card = False
            for r in range(2, ws_clover_mods.max_row + 1):
                if ws_clover_mods.cell(row=r, column=4).value == sample_mod["name"]:
                    mod_p_val = ws_clover_mods.cell(row=r, column=5).value
                    if mod_p_val == expected_mod_card:
                        found_mod_card = True
                    break
            all_passed &= _test(f"Clover modifier '{sample_mod['name']}' exported with Card price (${expected_mod_card:.2f} vs ${orig_mod_price:.2f})", found_mod_card)

        # 2. KwickPOS Card Price Export
        kwick_card_path = os.path.join(tmp_dir, "kwick_card_export.xlsx")
        export_tree_to_excel(
            kwick_tree,
            kwick_card_path,
            vendor="kwickpos",
            price_basis="card",
            cash_discount_pct=4.0,
            mode="multiply",
        )
        all_passed &= _test("KwickPOS exports with price_basis='card'", os.path.exists(kwick_card_path))
        wb_kwick_card = openpyxl.load_workbook(kwick_card_path)
        ws_kwick_items = wb_kwick_card["Items"]
        ws_kwick_mods = wb_kwick_card["Global Modifiers"]

        # KwickPOS uses markup formula: Card = Orig * 1.04
        sample_kwick_item = next(it for it in kwick_tree["children"][0]["children"] if it.get("details", {}).get("base_price", 0) > 0)
        orig_kwick_item_p = sample_kwick_item["details"]["base_price"]
        expected_kwick_item_card = f"{round(orig_kwick_item_p * 1.04, 2):.2f}"

        found_kwick_item_card = False
        for r in range(2, ws_kwick_items.max_row + 1):
            if ws_kwick_items.cell(row=r, column=3).value == sample_kwick_item["name"]:
                card_str = str(ws_kwick_items.cell(row=r, column=7).value)
                if card_str == expected_kwick_item_card:
                    found_kwick_item_card = True
                break
        all_passed &= _test(f"KwickPOS item '{sample_kwick_item['name']}' exported with Card price (${expected_kwick_item_card} vs ${orig_kwick_item_p:.2f})", found_kwick_item_card)

        # Verify a KwickPOS modifier with price > 0 has card price = orig * 1.04
        sample_kwick_mod = None
        for cat in kwick_tree["children"]:
            for it in cat["children"]:
                for mg in it.get("children", []):
                    for m in mg.get("children", []):
                        if m.get("details", {}).get("price", 0) > 0:
                            sample_kwick_mod = m
                            break
                    if sample_kwick_mod: break
                if sample_kwick_mod: break
            if sample_kwick_mod: break

        if sample_kwick_mod:
            orig_kwick_mod_p = sample_kwick_mod["details"]["price"]
            expected_kwick_mod_card = round(orig_kwick_mod_p * 1.04, 2)
            found_kwick_mod_card = False
            for r in range(2, ws_kwick_mods.max_row + 1):
                if ws_kwick_mods.cell(row=r, column=7).value == sample_kwick_mod["name"]:
                    kmod_p_val = float(ws_kwick_mods.cell(row=r, column=9).value)
                    if kmod_p_val == expected_kwick_mod_card:
                        found_kwick_mod_card = True
                    break
            all_passed &= _test(f"KwickPOS modifier '{sample_kwick_mod['name']}' exported with Card price (${expected_kwick_mod_card:.2f} vs ${orig_kwick_mod_p:.2f})", found_kwick_mod_card)

    print("\n" + "=" * 60)
    print(f"  EXCEL EXPORTER SUITE: {'ALL PASSED' if all_passed else 'FAILED'}")
    print("=" * 60)
    return all_passed


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
