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

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from menu_visualizer.core.excel_exporter import (
    tree_to_intermediate,
    export_to_clover_excel,
    export_to_kwickpos_excel,
    export_tree_to_excel,
    export_price_sheet_excel,
    compute_card_price,
    round_up_price,
)
import openpyxl
from menu_visualizer.parsers.clover_parser import CloverParser
from menu_visualizer.parsers.kwick_parser import KwickPOSParser
from menu_visualizer.core.tree_converter import convert_to_tree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import CLOVER_TEST_MENU, KWICK_TEST_MENU, CLOVER_EXPECTED, KWICK_EXPECTED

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
    clover_source = CLOVER_TEST_MENU
    kwick_source = KWICK_TEST_MENU
    clover_spot = CLOVER_EXPECTED["spot_item"]["name"]
    kwick_spot = KWICK_EXPECTED["spot_item"]["name_contains"]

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

        all_passed &= _test(
            f"Tax rate count matches ({len(orig_clover_dict.get('tax_rates', []))} == {len(roundtrip_clover_dict.get('tax_rates', []))})",
            len(orig_clover_dict.get("tax_rates", [])) == len(roundtrip_clover_dict.get("tax_rates", [])),
        )

        # Verify specific item integrity (item with multiple modifier groups & printers)
        orig_ame = next((i for i in orig_clover_dict["items"] if i["name"] == clover_spot), None)
        round_ame = next((i for i in roundtrip_clover_dict["items"] if i["name"] == clover_spot), None)

        all_passed &= _test(f"{clover_spot} found in round-trip data", orig_ame is not None and round_ame is not None)
        if orig_ame and round_ame:
            all_passed &= _test(
                f"{clover_spot} price preserved (${orig_ame['base_price']} == ${round_ame['base_price']})",
                orig_ame["base_price"] == round_ame["base_price"],
            )
            all_passed &= _test(
                f"{clover_spot} modifier groups preserved ({round_ame['modifier_groups']})",
                orig_ame["modifier_groups"] == round_ame["modifier_groups"],
            )
            all_passed &= _test(
                f"{clover_spot} printer routing preserved ({round_ame['printers']})",
                orig_ame["printers"] == round_ame["printers"],
            )

        # Every item keeps its name, category, price, printers, hidden flag and groups
        orig_by_name = {i["name"]: i for i in orig_clover_dict["items"]}
        round_by_name = {i["name"]: i for i in roundtrip_clover_dict["items"]}
        mismatched = [
            n for n, o in orig_by_name.items()
            if n not in round_by_name
            or any(o.get(k) != round_by_name[n].get(k) for k in ("category", "base_price", "printers", "hidden", "modifier_groups"))
        ]
        all_passed &= _test(
            f"Every Clover item round-trips name, category, price, printers, hidden and groups (mismatched: {mismatched})",
            not mismatched,
        )
        tc = CLOVER_EXPECTED["text_code"]
        rt_code = round_by_name.get(tc["item"], {}).get("extra_fields", {}).get(tc["field"])
        all_passed &= _test(f"Clover {tc['field']} keeps leading zeros after export (got {rt_code!r})", rt_code == tc["value"])
        bi = CLOVER_EXPECTED["blank_id_item"]["name"]
        all_passed &= _test(
            f"Blank-ID item '{bi}' round-trips with a blank ID",
            round_by_name.get(bi, {}).get("id") == "",
        )
        rt_cat = next((c for c in roundtrip_clover_dict["categories"] if c["name"] == CLOVER_EXPECTED["blank_id_category"]), {})
        all_passed &= _test(f"Blank-ID category round-trips with a blank ID (got {rt_cat.get('id')!r})", rt_cat.get("id") == "")
        rt_bgrp = next((g for g in roundtrip_clover_dict["modifier_groups"] if g["name"] == CLOVER_EXPECTED["blank_id_group"]), {})
        all_passed &= _test(f"Blank-ID modifier group round-trips with a blank ID (got {rt_bgrp.get('id')!r})", rt_bgrp.get("id") == "")
        real_ids_kept = all(
            round_by_name[n]["id"] == o["id"] for n, o in orig_by_name.items() if o["id"] and n in round_by_name
        )
        all_passed &= _test("Existing Clover IDs are written back unchanged", real_ids_kept)
        nm = CLOVER_EXPECTED["none_modifier"]
        rt_grp =next((g for g in roundtrip_clover_dict["modifier_groups"] if g["name"] == nm["group"]), {})
        all_passed &= _test(
            f"Modifier 'None' survives export ({[m['name'] for m in rt_grp.get('modifiers', [])]})",
            [m["name"] for m in rt_grp.get("modifiers", [])] == nm["modifiers"],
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

        # Verify KwickPOS-ID starts at 1, is unique across Items & Global Modifiers, and Group ID groups choices
        wb_kwick_rt = openpyxl.load_workbook(kwick_export_path)
        rt_cat_ids = [
            wb_kwick_rt["Category"].cell(r, 1).value
            for r in range(2, wb_kwick_rt["Category"].max_row + 1)
        ]
        all_passed &= _test(
            "KwickPOS Category KwickPOS-ID assigned sequentially from 1",
            rt_cat_ids == list(range(1, len(rt_cat_ids) + 1)),
        )
        rt_item_ids = [
            wb_kwick_rt["Items"].cell(r, 1).value
            for r in range(2, wb_kwick_rt["Items"].max_row + 1)
            if wb_kwick_rt["Items"].cell(r, 1).value not in (None, "")
        ]
        rt_mod_ids = [
            wb_kwick_rt["Global Modifiers"].cell(r, 1).value
            for r in range(2, wb_kwick_rt["Global Modifiers"].max_row + 1)
            if wb_kwick_rt["Global Modifiers"].cell(r, 1).value not in (None, "")
        ]
        rt_all_ids = rt_item_ids + rt_mod_ids
        all_passed &= _test(
            "KwickPOS-IDs across Items and Global Modifiers are positive integers (>= 1)",
            len(rt_all_ids) > 0 and all(isinstance(i, int) and i >= 1 for i in rt_all_ids),
        )
        all_passed &= _test(
            "KwickPOS-ID has zero duplicates across Items and Global Modifiers",
            len(set(rt_all_ids)) == len(rt_all_ids) and set(rt_item_ids).isdisjoint(set(rt_mod_ids)),
        )
        rt_group_ids_by_name: dict[str, set[Any]] = {}
        for r in range(2, wb_kwick_rt["Global Modifiers"].max_row + 1):
            gid_val = wb_kwick_rt["Global Modifiers"].cell(r, 2).value
            gname_val = wb_kwick_rt["Global Modifiers"].cell(r, 3).value
            rt_group_ids_by_name.setdefault(str(gname_val), set()).add(gid_val)
        all_passed &= _test(
            "Every modifier group has a single consistent Group ID across all its choices",
            all(len(gids) == 1 for gids in rt_group_ids_by_name.values()),
        )
        wb_kwick_rt.close()

        import zipfile as _zf
        with _zf.ZipFile(kwick_export_path, "r") as z_rt:
            rels_xml = z_rt.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        all_passed &= _test(
            "KwickPOS xl/_rels/workbook.xml.rels uses relative worksheet targets (no '/xl/' prefix)",
            'Target="worksheets/' in rels_xml and 'Target="/xl/' not in rels_xml,
        )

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

        # Verify specific item integrity (Korean set item)
        orig_k5 = next((i for i in orig_kwick_dict["items"] if kwick_spot in i["name"]), None)
        round_k5 = next((i for i in roundtrip_kwick_dict["items"] if kwick_spot in i["name"]), None)

        all_passed &= _test(f"{kwick_spot} found in round-trip data", orig_k5 is not None and round_k5 is not None)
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

        k_orig_by_name = {i["name"]: i for i in orig_kwick_dict["items"]}
        k_round_by_name = {i["name"]: i for i in roundtrip_kwick_dict["items"]}
        k_mismatched = [
            n for n, o in k_orig_by_name.items()
            if n not in k_round_by_name
            or any(o.get(k) != k_round_by_name[n].get(k) for k in ("category", "base_price", "alt_name", "sku", "taxable", "discountable", "modifier_groups"))
        ]
        all_passed &= _test(
            f"Every KwickPOS item round-trips name, category, price, alt name, tax/discount flags and groups (mismatched: {k_mismatched})",
            not k_mismatched,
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

        # Verify Clover uses margin formula: Card = Orig / (1 - pct) = Orig / 0.96 (rounded up)
        clover_margin_checked = False
        for r_idx in range(2, ws.max_row + 1):
            o_val = ws.cell(row=r_idx, column=5).value
            c_val = ws.cell(row=r_idx, column=6).value
            if isinstance(o_val, (int, float)) and o_val > 0:
                expected_clover_card = round_up_price(o_val / 0.96)
                clover_margin_checked = (c_val == expected_clover_card)
                break
        all_passed &= _test("Clover price sheet uses margin formula [Card = Orig / (1 - pct)] (rounded up)", clover_margin_checked)

        # Verify KwickPOS uses simple markup formula in divide mode: Orig = Card / (1 + pct) = Card / 1.04 (rounded up)
        kwick_markup_checked = False
        for r_idx in range(2, ws_div.max_row + 1):
            o_val = ws_div.cell(row=r_idx, column=5).value
            c_val = ws_div.cell(row=r_idx, column=6).value
            if isinstance(c_val, (int, float)) and c_val > 0:
                expected_kwick_orig = round_up_price(c_val / 1.04)
                kwick_markup_checked = (o_val == expected_kwick_orig)
                break
        all_passed &= _test("KwickPOS price sheet uses simple markup formula in divide mode [Orig = Card / (1 + pct)] (rounded up)", kwick_markup_checked)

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
                expected_kwick_card = round_up_price(o_val * 1.04)
                kwick_explicit_vendor_checked = (c_val == expected_kwick_card)
                break
        all_passed &= _test("Explicit vendor='kwickpos' applies KwickPOS markup [Card = Orig * 1.04] (rounded up) to price sheet", kwick_explicit_vendor_checked)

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
        expected_item_card = round_up_price(orig_item_price / 0.96)

        found_item_card = False
        for r in range(2, ws_clover_items.max_row + 1):
            if ws_clover_items.cell(row=r, column=2).value == sample_item["name"]:
                card_val = ws_clover_items.cell(row=r, column=5).value
                if card_val == expected_item_card:
                    found_item_card = True
                break
        all_passed &= _test(f"Clover item '{sample_item['name']}' exported with Card price (${expected_item_card:.2f} vs ${orig_item_price:.2f})", found_item_card)

        # Verify a modifier with price > 0 has card price = orig / 0.96 (rounded up)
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
            expected_mod_card = round_up_price(orig_mod_price / 0.96)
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

        # KwickPOS uses markup formula: Card = Orig * 1.04 (rounded up)
        sample_kwick_item = next(it for it in kwick_tree["children"][0]["children"] if it.get("details", {}).get("base_price", 0) > 0)
        orig_kwick_item_p = sample_kwick_item["details"]["base_price"]
        expected_kwick_item_card = f"{round_up_price(orig_kwick_item_p * 1.04):.2f}"

        found_kwick_item_card = False
        for r in range(2, ws_kwick_items.max_row + 1):
            if ws_kwick_items.cell(row=r, column=3).value == sample_kwick_item["name"]:
                card_str = str(ws_kwick_items.cell(row=r, column=7).value)
                if card_str == expected_kwick_item_card:
                    found_kwick_item_card = True
                break
        all_passed &= _test(f"KwickPOS item '{sample_kwick_item['name']}' exported with Card price (${expected_kwick_item_card} vs ${orig_kwick_item_p:.2f})", found_kwick_item_card)

        # Verify a KwickPOS modifier with price > 0 has card price = orig * 1.04 (rounded up)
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
            expected_kwick_mod_card = round_up_price(orig_kwick_mod_p * 1.04)
            found_kwick_mod_card = False
            for r in range(2, ws_kwick_mods.max_row + 1):
                if ws_kwick_mods.cell(row=r, column=7).value == sample_kwick_mod["name"]:
                    kmod_p_val = float(ws_kwick_mods.cell(row=r, column=9).value)
                    if kmod_p_val == expected_kwick_mod_card:
                        found_kwick_mod_card = True
                    break
            all_passed &= _test(f"KwickPOS modifier '{sample_kwick_mod['name']}' exported with Card price (${expected_kwick_mod_card:.2f} vs ${orig_kwick_mod_p:.2f})", found_kwick_mod_card)

        # -------------------------------------------------------------
        # Part 5: Round-Up Unit Precision Tests for Dual Pricing
        # -------------------------------------------------------------
        print("\n-- Part 5: Price Calculation Round-Up Precision Verification --")
        all_passed &= _test("round_up_price(0) == 0.0", round_up_price(0) == 0.0)
        all_passed &= _test("round_up_price(10.00) == 10.00", round_up_price(10.00) == 10.00)
        # 3.85 * 1.04 = 4.004 -> normal round gives 4.00, round_up gives 4.01
        all_passed &= _test("round_up_price(3.85 * 1.04) == 4.01 (rounds up beyond 4.00)", round_up_price(3.85 * 1.04) == 4.01)
        # 2.81 * 1.04 = 2.9224 -> normal round gives 2.92, round_up gives 2.93
        all_passed &= _test("round_up_price(2.81 * 1.04) == 2.93 (rounds up beyond 2.92)", round_up_price(2.81 * 1.04) == 2.93)
        # 1.05 / 0.96 = 1.09375 -> normal round gives 1.09, round_up gives 1.10
        all_passed &= _test("round_up_price(1.05 / 0.96) == 1.10 (rounds up beyond 1.09)", round_up_price(1.05 / 0.96) == 1.10)
        # 10.49 * 0.96 = 10.0704 -> normal round gives 10.07, round_up gives 10.08
        all_passed &= _test("round_up_price(10.49 * 0.96) == 10.08 (rounds up beyond 10.07)", round_up_price(10.49 * 0.96) == 10.08)
        # 2.75 * 1.04 = 2.8600000000000003 -> verifies float precision guard
        all_passed &= _test("round_up_price(2.75 * 1.04) == 2.86 (float precision guarded)", round_up_price(2.75 * 1.04) == 2.86)

        # Verify compute_card_price honors round up
        all_passed &= _test("compute_card_price(1.05, 4.0, is_clover=True) == 1.10", compute_card_price(1.05, 4.0, is_clover=True) == 1.10)
        all_passed &= _test("compute_card_price(3.85, 4.0, is_clover=False) == 4.01", compute_card_price(3.85, 4.0, is_clover=False) == 4.01)
        all_passed &= _test("compute_card_price(10.0, 4.0, is_clover=True) == 10.42", compute_card_price(10.0, 4.0, is_clover=True) == 10.42)
        all_passed &= _test("compute_card_price(10.0, 4.0, is_clover=False) == 10.40", compute_card_price(10.0, 4.0, is_clover=False) == 10.40)

        # -------------------------------------------------------------
        # Part 6: Clover Item Field Editing & Excel Export Synchronization
        # -------------------------------------------------------------
        print("\n-- Part 6: Clover Item Field Editing & Excel Export Verification --")
        clover_parser2 = CloverParser()
        clover_data2 = clover_parser2.parse(clover_source)
        clover_tree2 = convert_to_tree(clover_data2)

        # Select the first item in the tree and edit its fields (simulating Node Inspector edits)
        target_item = None
        for cat in clover_tree2.get("children", []):
            if cat.get("children"):
                target_item = cat["children"][0]
                break

        if target_item:
            target_item["name"] = "Edited Americano Special"
            target_item["alt_name"] = "스페셜 아메리카노"
            t_details = target_item.setdefault("details", {})
            t_details["clover_id"] = "CUSTOM_CLOVER_ID_999"
            t_details["base_price"] = 4.75
            t_details["cost"] = 1.25
            t_details["sku"] = "SKU-AMER-SP"
            t_details["printers"] = ["Barista", "Kitchen"]
            t_details["description"] = "Artisan roasted house special"
            t_details["price_type"] = "Fixed"
            t_details["price_unit"] = "cup"
            t_details["product_code"] = "UPC987654321"
            t_details["quantity"] = "75"
            t_details["taxable"] = False
            t_details["non_revenue_item"] = True
            t_details["tax_rates"] = "Special Tax (5%)"

            # Export modified tree to Clover Excel
            edited_clover_out = os.path.join(tmp_dir, "Clover_Edited_Export.xlsx")
            export_to_clover_excel(clover_tree2, edited_clover_out)
            all_passed &= _test("Exported edited Clover tree to Excel successfully", os.path.exists(edited_clover_out))

            # Inspect exported Excel rows directly via openpyxl
            wb_edited = openpyxl.load_workbook(edited_clover_out, data_only=True)
            ws_items_edited = wb_edited["Items"]

            found_edited_row = None
            for row in ws_items_edited.iter_rows(min_row=2, values_only=True):
                if row[1] == "Edited Americano Special":
                    found_edited_row = row
                    break

            all_passed &= _test("Found edited item in exported Items sheet", found_edited_row is not None)
            if found_edited_row:
                all_passed &= _test("Clover ID matches 'CUSTOM_CLOVER_ID_999'", found_edited_row[0] == "CUSTOM_CLOVER_ID_999")
                all_passed &= _test("Name matches 'Edited Americano Special'", found_edited_row[1] == "Edited Americano Special")
                all_passed &= _test("Alternate Name matches '스페셜 아메리카노'", found_edited_row[2] == "스페셜 아메리카노")
                all_passed &= _test("Description matches 'Artisan roasted house special'", found_edited_row[3] == "Artisan roasted house special")
                all_passed &= _test("Price matches 4.75", found_edited_row[4] == 4.75)
                all_passed &= _test("Price Type matches 'Fixed'", found_edited_row[5] == "Fixed")
                all_passed &= _test("Price Unit matches 'cup'", found_edited_row[6] == "cup")
                all_passed &= _test("Cost matches 1.25", found_edited_row[7] == 1.25)
                all_passed &= _test("Product Code matches 'UPC987654321'", found_edited_row[8] == "UPC987654321")
                all_passed &= _test("SKU matches 'SKU-AMER-SP'", found_edited_row[9] == "SKU-AMER-SP")
                all_passed &= _test("Quantity matches '75'", str(found_edited_row[10]) == "75")
                all_passed &= _test("Default tax rates? matches 'No'", found_edited_row[12] == "No")
                all_passed &= _test("Non-revenue item? matches 'Yes'", found_edited_row[13] == "Yes")
                all_passed &= _test("Printer Labels matches 'Barista, Kitchen'", found_edited_row[14] == "Barista, Kitchen")
                all_passed &= _test("Tax Rates matches 'Special Tax (5%)'", found_edited_row[17] == "Special Tax (5%)")

            # Re-parse exported workbook with CloverParser to confirm round-trip integrity
            re_parsed = clover_parser2.parse(edited_clover_out)
            re_item = next((it for it in re_parsed["items"] if it.get("name") == "Edited Americano Special"), None)
            all_passed &= _test("Re-parsed edited item present in CloverParser output", re_item is not None)
            if re_item:
                all_passed &= _test("Re-parsed item ID is 'CUSTOM_CLOVER_ID_999'", re_item.get("id") == "CUSTOM_CLOVER_ID_999")
                all_passed &= _test("Re-parsed base price is 4.75", re_item.get("base_price") == 4.75)
                all_passed &= _test("Re-parsed printers is ['Barista', 'Kitchen']", re_item.get("printers") == ["Barista", "Kitchen"])
                all_passed &= _test("Re-parsed extra_fields contains Description", re_item.get("extra_fields", {}).get("Description") == "Artisan roasted house special")
                all_passed &= _test("Re-parsed extra_fields contains Product Code", re_item.get("extra_fields", {}).get("Product Code") == "UPC987654321")

            # ------------------------------------------------------------------
            # Part 7: Missing ID Export Verification (Empty String Not 'None')
            # ------------------------------------------------------------------
            print("\n-- Part 7: Missing ID Export Verification (Empty String Not 'None') --")
            no_id_tree = {
                "name": "Test Missing IDs Menu",
                "type": "root",
                "children": [
                    {
                        "name": "Appetizers",
                        "type": "category",
                        "id": None,
                        "details": {"id": None},
                        "children": [
                            {
                                "name": "Spring Rolls",
                                "type": "item",
                                "id": None,
                                "details": {
                                    "base_price": 5.99,
                                    "clover_id": None,
                                    "id": None,
                                    "description": "Crispy vegetable spring rolls",
                                },
                                "children": [
                                    {
                                        "name": "Dipping Sauce",
                                        "type": "modifier_group",
                                        "id": None,
                                        "details": {"id": None, "min_select": 1, "max_select": 1},
                                        "children": [
                                            {
                                                "name": "Sweet Chili",
                                                "type": "modifier",
                                                "id": None,
                                                "details": {"price": 0.50},
                                            },
                                            {
                                                "name": "Peanut Sauce",
                                                "type": "modifier",
                                                "id": None,
                                                "details": {"price": 0.75},
                                            },
                                        ],
                                    },
                                    {
                                        "name": "Spice Level",
                                        "type": "modifier_group",
                                        "id": None,
                                        "details": {"id": None, "min_select": 1, "max_select": 1},
                                        "children": [
                                            {
                                                "name": "Mild",
                                                "type": "modifier",
                                                "id": None,
                                                "details": {"price": 0.00},
                                            }
                                        ],
                                    },
                                ],
                            }
                        ],
                    }
                ],
            }

            # Export to Clover Excel
            clover_no_id_path = os.path.join(tmp_dir, "clover_no_ids.xlsx")
            export_to_clover_excel(no_id_tree, clover_no_id_path)
            all_passed &= _test("Exported Clover tree with missing IDs successfully", os.path.exists(clover_no_id_path))

            wb_clover_no_id = openpyxl.load_workbook(clover_no_id_path)
            clover_none_found = False
            for sname in ["Items", "Modifier Groups", "Categories"]:
                if sname in wb_clover_no_id.sheetnames:
                    ws = wb_clover_no_id[sname]
                    for r in range(1, ws.max_row + 1):
                        for c in range(1, ws.max_column + 1):
                            if ws.cell(r, c).value == "None":
                                clover_none_found = True

            all_passed &= _test("Clover export does not contain literal 'None' in any ID or cell", not clover_none_found)

            # Check specific ID cells in Clover
            ws_cl_items = wb_clover_no_id["Items"]
            item_id_val = ws_cl_items.cell(2, 1).value
            all_passed &= _test(
                f"Clover ID cell is empty/blank (got {item_id_val!r})",
                item_id_val in (None, "") and item_id_val != "None",
            )

            ws_cl_mods = wb_clover_no_id["Modifier Groups"]
            mod_grp_id_val = ws_cl_mods.cell(2, 1).value
            all_passed &= _test(
                f"Clover Modifier Group ID cell is empty/blank (got {mod_grp_id_val!r})",
                mod_grp_id_val in (None, "") and mod_grp_id_val != "None",
            )

            ws_cl_cats = wb_clover_no_id["Categories"]
            cat_id_val = ws_cl_cats.cell(2, 1).value
            all_passed &= _test(
                f"Clover Category ID cell is empty/blank (got {cat_id_val!r})",
                cat_id_val in (None, "") and cat_id_val != "None",
            )

            # Export to KwickPOS Excel
            kwick_no_id_path = os.path.join(tmp_dir, "kwick_no_ids.xlsx")
            export_to_kwickpos_excel(no_id_tree, kwick_no_id_path)
            all_passed &= _test("Exported KwickPOS tree with missing IDs successfully", os.path.exists(kwick_no_id_path))

            wb_kwick_no_id = openpyxl.load_workbook(kwick_no_id_path)
            kwick_none_found = False
            for sname in ["Category", "Items", "Global Modifiers"]:
                if sname in wb_kwick_no_id.sheetnames:
                    ws = wb_kwick_no_id[sname]
                    for r in range(1, ws.max_row + 1):
                        for c in range(1, ws.max_column + 1):
                            if ws.cell(r, c).value == "None":
                                kwick_none_found = True

            all_passed &= _test("KwickPOS export does not contain literal 'None' in any ID or cell", not kwick_none_found)

            ws_kw_items = wb_kwick_no_id["Items"]
            kw_item_id_val = ws_kw_items.cell(2, 1).value
            all_passed &= _test(
                f"KwickPOS item KwickPOS-ID cell is empty/blank when not loaded (got {kw_item_id_val!r})",
                kw_item_id_val in (None, "") and kw_item_id_val != "None",
            )

            ws_kw_cats = wb_kwick_no_id["Category"]
            kw_cat_id_val = ws_kw_cats.cell(2, 1).value
            all_passed &= _test(
                f"KwickPOS category KwickPOS-ID cell is empty/blank when not loaded (got {kw_cat_id_val!r})",
                kw_cat_id_val in (None, "") and kw_cat_id_val != "None",
            )

            ws_kw_mods = wb_kwick_no_id["Global Modifiers"]
            kw_mod_ids = [ws_kw_mods.cell(r, 1).value for r in range(2, ws_kw_mods.max_row + 1)]
            kw_grp_ids = [ws_kw_mods.cell(r, 2).value for r in range(2, ws_kw_mods.max_row + 1)]
            all_passed &= _test(
                f"KwickPOS Global Modifiers KwickPOS-ID cells are empty/blank when not loaded (got {kw_mod_ids!r})",
                all(v in (None, "") for v in kw_mod_ids),
            )
            all_passed &= _test(
                f"KwickPOS Global Modifiers Group IDs match for same modifier group and differ across groups (got {kw_grp_ids!r})",
                kw_grp_ids[0] is not None and kw_grp_ids[0] == kw_grp_ids[1] and kw_grp_ids[2] != kw_grp_ids[0],
            )

            # Test preserving existing KwickPOS IDs, leaving missing/Clover/duplicate KwickPOS-IDs blank, and deduplicating Group IDs
            mixed_id_data = {
                "categories": [
                    {"id": "10", "name": "Cat Existing"},
                    {"id": None, "name": "Cat Missing"},
                    {"id": "10", "name": "Cat Dup"},
                ],
                "items": [
                    {"id": "20", "category": "Cat Existing", "name": "Item Keep 20", "base_price": 5.0, "modifier_groups": ["Grp A", "Grp B"]},
                    {"id": None, "category": "Cat Missing", "name": "Item Missing", "base_price": 6.0, "modifier_groups": []},
                    {"id": "20", "category": "Cat Dup", "name": "Item Dup 20", "base_price": 7.0, "modifier_groups": []},
                    {"id": "6J7P2C9X1A", "category": "Cat Missing", "name": "Item Clover ID", "base_price": 8.0, "modifier_groups": []},
                ],
                "modifier_groups": [
                    {
                        "id": "40",
                        "name": "Grp A",
                        "min_select": 1,
                        "max_select": 1,
                        "modifiers": [
                            {"id": "30", "name": "Opt Keep 30", "price": 1.0},
                            {"id": "20", "name": "Opt Collide With Item 20", "price": 2.0},
                        ],
                    },
                    {
                        "id": "40",
                        "name": "Grp B",
                        "min_select": 0,
                        "max_select": 1,
                        "modifiers": [
                            {"id": None, "name": "Opt Missing", "price": 0.5},
                        ],
                    },
                ],
            }
            mixed_id_path = os.path.join(tmp_dir, "kwick_mixed_ids.xlsx")
            export_to_kwickpos_excel(mixed_id_data, mixed_id_path)
            wb_mixed = openpyxl.load_workbook(mixed_id_path)

            m_cat_ids = [wb_mixed["Category"].cell(r, 1).value for r in range(2, 5)]
            all_passed &= _test(
                f"KwickPOS Category preserves existing ID 10 and leaves missing/duplicate blank (got {m_cat_ids!r})",
                m_cat_ids[0] == 10 and m_cat_ids[1] in (None, "") and m_cat_ids[2] in (None, ""),
            )

            m_item_ids = [wb_mixed["Items"].cell(r, 1).value for r in range(2, 6)]
            m_mod_ids = [wb_mixed["Global Modifiers"].cell(r, 1).value for r in range(2, 5)]
            m_grp_ids = [wb_mixed["Global Modifiers"].cell(r, 2).value for r in range(2, 5)]
            m_nonblank_ids = [v for v in (m_item_ids + m_mod_ids) if v not in (None, "")]
            all_passed &= _test(
                f"KwickPOS preserves existing Item/Modifier IDs (20, 30), leaves missing/Clover/duplicates blank with zero collisions (got items={m_item_ids!r}, mods={m_mod_ids!r})",
                m_item_ids[0] == 20
                and m_item_ids[1] in (None, "")
                and m_item_ids[2] in (None, "")
                and m_item_ids[3] in (None, "")
                and m_mod_ids[0] == 30
                and m_mod_ids[1] in (None, "")
                and m_mod_ids[2] in (None, "")
                and len(set(m_nonblank_ids)) == len(m_nonblank_ids),
            )
            all_passed &= _test(
                f"KwickPOS preserves Group ID 40 for first group and deduplicates colliding Group ID (got {m_grp_ids!r})",
                m_grp_ids[0] == 40 and m_grp_ids[1] == 40 and m_grp_ids[2] != 40 and m_grp_ids[2] >= 1,
            )
            wb_mixed.close()

    print("\n" + "=" * 60)
    print(f"  EXCEL EXPORTER SUITE: {'ALL PASSED' if all_passed else 'FAILED'}")
    print("=" * 60)
    return all_passed


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
