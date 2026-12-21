"""
tests/fixtures/build_test_menus.py
==================================
Builds the made-up test menus used by the test suite:

    tests/fixtures/Clover_Test_Menu.xlsx
    tests/fixtures/Kwick_Test_Menu.xlsx
    tests/fixtures/expected_counts.json

Each workbook starts from the empty vendor template in reference/ (so the sheets,
headers and instructions match a real Clover / KwickPOS import file) and is filled
with invented names and prices. Nothing here comes from a real merchant menu:
keep it that way when adding cases. IDs are obviously fake (TST..., 1xx, 2xx).

HOW TO RUN (after changing the data below):
    .venv\\Scripts\\python tests\\fixtures\\build_test_menus.py

Then run tests\\run_all.py and commit the regenerated .xlsx and .json files.

The EXPECTED dicts are written by hand from the data below (not by running the
parsers), so the tests check the parsers against an independent answer.
"""

from __future__ import annotations

import json
import os
from typing import Any

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.abspath(os.path.join(HERE, "..", ".."))
REFERENCE = os.path.join(ROOT, "reference")

CLOVER_TEMPLATE = os.path.join(REFERENCE, "Clover_POS_Export.xlsx")
KWICK_TEMPLATE = os.path.join(REFERENCE, "Kwick_POS_Export.xlsx")
CLOVER_OUT = os.path.join(HERE, "Clover_Test_Menu.xlsx")
KWICK_OUT = os.path.join(HERE, "Kwick_Test_Menu.xlsx")
EXPECTED_OUT = os.path.join(HERE, "expected_counts.json")


# =============================================================================
# Clover test menu
# =============================================================================
# Items sheet columns (template order):
CLOVER_ITEM_COLS = [
    "Clover ID", "Name", "Alternate Name", "Description", "Price", "Price Type",
    "Price Unit", "Cost", "Product Code", "SKU", "Quantity", "Hidden?",
    "Default tax rates?", "Non-revenue item?", "Printer Labels", "Modifier Groups",
    "Categories", "Tax Rates", "Variant Attribute", "Variant Option",
]

# Each item: fields for its first row, plus "mod_groups" (one per row; extra
# groups become Clover continuation rows with only Modifier Groups filled).
# Rows are deliberately NOT in the Categories sort order, to test re-sorting.
CLOVER_ITEMS: list[dict[str, Any]] = [
    # --- Fizzwater Drinks -----------------------------------------------------
    {"Clover ID": "TSTITEM000004", "Name": "Snorf Shake", "Price": 6.25, "Price Type": "Fixed",
     "Printer Labels": "BAR", "Categories": "Fizzwater Drinks", "Default tax rates?": "Yes",
     "Variant Attribute": "Cup Size", "Variant Option": "Tall",            # extra_fields case
     "mod_groups": ["Glop Toppings"]},
    {"Clover ID": "TSTITEM000003", "Name": "Mumble Juice", "Price": 5.75, "Price Type": "Fixed",
     "Printer Labels": "BAR, KITCHEN",                                        # two printer labels
     "Categories": "Fizzwater Drinks", "Default tax rates?": "Yes", "mod_groups": []},
    {"Clover ID": "TSTITEM000001", "Name": "Glorp Soda", "Price": 3.25, "Price Type": "Fixed",
     "Cost": 0.40, "SKU": "TST-SKU-0001", "Product Code": "000000000001", "Quantity": 48,
     "Printer Labels": "BAR", "Categories": "Fizzwater Drinks", "Default tax rates?": "Yes",
     "mod_groups": ["Single Pick"]},                                          # group with one modifier
    {"Clover ID": "TSTITEM000002", "Name": "Blip Tea", "Alternate Name": "블립 차",
     "Description": "Made-up tea for tests", "Price": 4.50, "Price Type": "Fixed",
     "Printer Labels": "BAR", "Categories": "Fizzwater Drinks", "Default tax rates?": "Yes",
     "mod_groups": ["Fizz Level", "Sweetness Dial", "Glop Toppings"]},       # 3 rows (row-spanning)
    # --- Wobble Bowls ---------------------------------------------------------
    {"Clover ID": "TSTITEM000005", "Name": "Plonk Bowl", "Price": 11.00, "Price Type": "Fixed",
     "Printer Labels": "KITCHEN", "Categories": "Wobble Bowls", "Default tax rates?": "Yes",
     "mod_groups": ["Base Pick", "Sauce Splash"]},
    {"Clover ID": "TSTITEM000006", "Name": "Zest Bowl", "Price": 10.50, "Price Type": "Fixed",
     "Printer Labels": "KITCHEN", "Categories": "Wobble Bowls", "Default tax rates?": "Yes",
     "mod_groups": ["Base Pick"]},
    {"Clover ID": "TSTITEM000007", "Name": "Grumble Bowl Deluxe", "Price": 79.00,  # price outlier
     "Price Type": "Fixed", "Printer Labels": "KITCHEN", "Categories": "Wobble Bowls",
     "Default tax rates?": "Yes", "mod_groups": ["Base Pick"]},
    {"Clover ID": "TSTITEM000008", "Name": "Wobble Combo", "Price": 14.00,        # combo, no modifiers
     "Price Type": "Fixed", "Printer Labels": "KITCHEN", "Categories": "Wobble Bowls",
     "Default tax rates?": "Yes", "mod_groups": []},
    # --- 냠냠 Snacks (Korean category name) -------------------------------------
    {"Clover ID": "TSTITEM000009", "Name": "바삭 Crunch Stick", "Alternate Name": "바삭 스틱",
     "Price": 2.50, "Price Type": "Fixed", "Categories": "냠냠 Snacks",       # no printer label
     "Default tax rates?": "Yes", "mod_groups": []},
    {"Clover ID": "TSTITEM000010", "Name": "Quibble Chips", "Price": 1.75, "Price Type": "Fixed",
     "Hidden?": "Yes", "Categories": "냠냠 Snacks", "Default tax rates?": "Yes",  # hidden item
     "mod_groups": []},
    {"Clover ID": "TSTITEM000011", "Name": "Doodle Dip", "Price": 0, "Price Type": "Fixed",
     "Categories": "냠냠 Snacks", "Default tax rates?": "Yes", "mod_groups": []},  # $0 item
    # --- Odd Ones -------------------------------------------------------------
    {"Clover ID": "TSTITEM000012", "Name": "Mystery Scoop", "Price": None, "Price Type": "Variable",
     "Categories": "Odd Ones", "Default tax rates?": "Yes", "mod_groups": []},  # variable price
    {"Clover ID": "TSTITEM000013", "Name": "Bulk Glim Beans", "Price": 12.00, "Price Type": "Per Unit",
     "Price Unit": "lb", "Categories": "Odd Ones", "Default tax rates?": "Yes",  # per-unit price
     "mod_groups": []},
    {"Clover ID": "TSTITEM000014", "Name": "Paper Cup", "Price": 0.10, "Price Type": "Fixed",
     "Non-revenue item?": "Yes", "Categories": "Odd Ones", "Default tax rates?": "Yes",
     "mod_groups": []},                                                       # non-revenue item
    {"Clover ID": "TSTITEM000015", "Name": "Zed's Fish & Chips",                # apostrophe, ampersand
     "Description": 'Invented dish with "quotes", a comma, and\na second line',
     "Price": 12.95, "Price Type": "Fixed", "Printer Labels": "KITCHEN",
     "Categories": "Odd Ones", "Default tax rates?": "Yes", "mod_groups": ["Sauce Splash"]},
    {"Clover ID": "TSTITEM000016", "Name": "Tax-Free Trinket", "Price": 4.00, "Price Type": "Fixed",
     "Default tax rates?": "No", "Tax Rates": "Zero Tax",                     # non-default tax
     "Categories": "Odd Ones", "mod_groups": []},
    # --- Fresh Shelf: new entries with blank Clover IDs ---------------------------
    # Clover's template says to leave Clover ID blank for new items. This one also
    # spans two rows, so its continuation row must attach to it, not to the item above.
    {"Clover ID": None, "Name": "Blank-ID Gizmo", "Price": 5.00, "Price Type": "Fixed",
     "Printer Labels": "KITCHEN", "Categories": "Fresh Shelf", "Default tax rates?": "Yes",
     "mod_groups": ["Single Pick", "Blank-ID Extras"]},
]

# Categories sheet: one row per item in POS sort order; ID/Name only on the first row.
CLOVER_CATEGORIES = [
    {"Category ID": "TSTCAT0000001", "Category Name": "Fizzwater Drinks",
     "items": ["Glorp Soda", "Blip Tea", "Mumble Juice", "Snorf Shake"]},
    {"Category ID": "TSTCAT0000002", "Category Name": "Wobble Bowls",
     "items": ["Plonk Bowl", "Zest Bowl", "Grumble Bowl Deluxe", "Wobble Combo"]},
    {"Category ID": "TSTCAT0000003", "Category Name": "냠냠 Snacks", "Subcategory Name": "Crunchy Bits",
     "items": ["바삭 Crunch Stick", "Quibble Chips", "Doodle Dip"]},
    {"Category ID": "TSTCAT0000004", "Category Name": "Odd Ones",
     "items": ["Mystery Scoop", "Bulk Glim Beans", "Paper Cup", "Zed's Fish & Chips", "Tax-Free Trinket"]},
    # New category with a blank ID: must not inherit TSTCAT0000004
    {"Category ID": None, "Category Name": "Fresh Shelf", "items": ["Blank-ID Gizmo"]},
]

# Modifier Groups sheet: group ID/name/popup/quantities on the first row only.
CLOVER_MOD_GROUPS = [
    {"id": "TSTMODGRP0001", "name": "Fizz Level", "popup": "Yes", "req": 1, "max": 1,
     "mods": [("Flat", 0), ("Bubbly", 0), ("Extra Fizzy", 0.25)]},
    {"id": "TSTMODGRP0002", "name": "Sweetness Dial", "popup": "Yes", "req": 1, "max": 1,
     # A modifier literally named "None" must not be read as an empty cell
     "mods": [("None", 0), ("Half", 0), ("Full", 0)]},
    {"id": "TSTMODGRP0003", "name": "Glop Toppings", "popup": "No", "req": None, "max": 3,
     "mods": [("Star Jelly", 0.75), ("Moon Pearls", 0.75), ("Cloud Foam", 0.50), ("Sprinkle Dust", 0.30)]},
    {"id": "TSTMODGRP0004", "name": "Base Pick", "popup": "Yes", "req": 1, "max": 1,
     "mods": [("Grain Mix", 0), ("Leafy Pile", 0), ("Noodle Nest", 1.00)]},
    {"id": "TSTMODGRP0005", "name": "Sauce Splash", "popup": "No", "req": None, "max": None,
     # Gold Flake Drizzle costs more than the items it is attached to (audit case)
     "mods": [("Tang Drizzle", 0.50), ("Zing Sauce", 0.50), ("Gold Flake Drizzle", 25.00)]},
    {"id": "TSTMODGRP0006", "name": "Single Pick", "popup": "No", "req": None, "max": 1,
     "mods": [("Only Thing", 0)]},
    # New group not yet in Clover: blank ID must not inherit TSTMODGRP0006
    {"id": None, "name": "Blank-ID Extras", "popup": "No", "req": None, "max": 2,
     "mods": [("Extra Wiggle", 0.25), ("Extra Wobble", 0.50)]},
]

CLOVER_TAX_RATES = [
    {"Tax Rate ID": "TSTTAX0000001", "Name": "Bogus State Tax", "Tax Rate": 8.5, "Default?": "Yes"},
    {"Tax Rate ID": "TSTTAX0000002", "Name": "Zero Tax", "Tax Rate": 0, "Default?": "No"},
]

CLOVER_EXPECTED = {
    "categories": 5,
    "items": 17,
    "modifier_groups": 7,
    "tax_rates": 2,
    "items_with_no_printer": 7,   # Crunch Stick, Quibble Chips, Doodle Dip, Mystery Scoop,
                                  # Bulk Glim Beans, Paper Cup, Tax-Free Trinket
    "price_anomalies": 1,          # Grumble Bowl Deluxe
    "possible_missing_modifiers": 1,  # Wobble Combo
    "modifier_exceeds_base_price": 2,  # Gold Flake Drizzle under Plonk Bowl and Zed's Fish & Chips
    "spot_item": {"name": "Blip Tea", "price": 4.50, "printers": ["BAR"],
                  "alt_name": "블립 차",
                  "modifier_groups": ["Fizz Level", "Sweetness Dial", "Glop Toppings"]},
    "hidden_item": "Quibble Chips",
    "variable_price_item": "Mystery Scoop",
    "multi_printer_item": {"name": "Mumble Juice", "printers": ["BAR", "KITCHEN"]},
    "sort_orders": {c["Category Name"]: c["items"] for c in CLOVER_CATEGORIES},
    "none_modifier": {"group": "Sweetness Dial", "modifiers": ["None", "Half", "Full"]},
    "text_code": {"item": "Glorp Soda", "field": "Product Code", "value": "000000000001"},
    "blank_id_item": {"name": "Blank-ID Gizmo", "category": "Fresh Shelf",
                      "modifier_groups": ["Single Pick", "Blank-ID Extras"]},
    "blank_id_category": "Fresh Shelf",
    "blank_id_group": "Blank-ID Extras",
}


# =============================================================================
# KwickPOS test menu
# =============================================================================
KWICK_CATEGORY_COLS = ["KwickPOS-ID", "Category Name", "Category Alt Name", "Menu Name", "Menu Alt Name"]
KWICK_CATEGORIES = [
    [1, "냠 Rice Bowls", "냠 밥", "Lunch;Dinner", "점심;저녁"],   # one category on two menus
    [2, "Zibble Noodles", "지블 면", "Dinner", "저녁"],
    [3, "Sides &amp;amp; Bits", None, "Lunch", None],          # double-encoded HTML entity
    [4, "Drinkies", None, "All Day", None],
    [5, "세트 Sets", "세트", "Lunch;Dinner", None],             # Korean "set" keyword in category
]

KWICK_ITEM_COLS = [
    "KwickPOS-ID", "Category Name", "Item Name", "Short Name", "Item Alt Name", "Description",
    "Price", "Cost", "Quantity", "Vendor Name", "Unit", "Taxable", "Discountable", "Modifier Groups",
]
KWICK_ITEMS = [
    # Modifier group references use every form the parser supports:
    [101, "냠 Rice Bowls", "Flim Rice Bowl (플림 덮밥)", "FRB", "플림 덮밥", "Invented bowl",
     12.50, 4.00, None, None, None, "Y", "Y", "Heat Level; Topping Pile"],          # ';' list
    [102, "냠 Rice Bowls", "Blorp Bowl", "BB", "블롭 볼", None,
     11.75, 3.50, None, None, None, "Y", "Y", "Heat Level"],                         # one name
    [103, "냠 Rice Bowls", "Mega Gloop Bowl", "MGB", None, None,
     59.00, 9.00, None, None, None, "Y", "Y", "Group 1"],                            # 'Group <id>' alias; price outlier
    [104, "Zibble Noodles", "Zibble Noodle Soup (지블 국수)", "ZNS", "지블 국수", None,
     13.00, 4.00, None, None, None, "Y", "Y", "2"],                                  # bare group id
    [105, "Zibble Noodles", "Cold Zibble Noodles", "CZN", None, None,
     13.50, 4.25, None, None, None, "Y", "Y", "Heat Level, Broth Pick"],             # ',' list
    [105, "Zibble Noodles", "Cold Zibble Noodles", "CZN", None, None,                # continuation row, same ID
     13.50, 4.25, None, None, None, "Y", "Y", "Noodle &amp;amp; Extras"],
    [106, "Zibble Noodles", "Plain Noodle Thing", "PNT", None, None,
     9.00, 2.00, None, None, None, "Y", "Y", None],                                  # no modifiers
    [107, "Sides &amp; Bits", "Crispy Wumbo Bits", "CWB", None, None,
     4.50, 1.00, None, None, None, "N", "Y", None],                                  # not taxable
    [108, "Sides &amp; Bits", "Mystery Side", "MS", None, None,
     0, None, None, None, "Ask Price", "Y", "Y", None],                              # Ask Price -> Variable
    [109, "Sides &amp; Bits", "Free Pickle Cup", "FPC", None, None,
     0, None, None, None, None, "Y", "N", None],                                     # not discountable
    [110, "Drinkies", "Fizzy Zap", "0042", None, None,                               # short name with leading zeros
     2.50, 0.60, 48, "Acme Test Supply", "can", "Y", "Y", None],                     # vendor, qty, unit
    [111, "Drinkies", "Zap Tea (잽 차)", "ZT", "잽 차", None,
     3.25, 0.50, None, None, None, "Y", "Y", "Ice Level"],
    [112, "세트 Sets", "3줄 세트 (3 Roll Set)", "3RS", "3줄 세트", "Pick three rolls",
     0, None, None, None, None, "Y", "Y", "Roll Picks"],                             # priced by its modifiers
    [113, "세트 Sets", "Party Set", "PS", None, None,
     25.00, None, None, None, None, "Y", "Y", None],                                 # 'Set' with no modifiers
    [114, "Sides &amp; Bits", "Mac &amp;amp; Glop", "MAG", None, None,
     6.00, 1.50, None, None, None, "Y", "Y", None],                                  # encoded item name
    [115, "Zibble Noodles", "  Wiggle Dumplings \n", "WD", None, None,
     8.00, 2.00, None, None, None, "Y", "Y", None],                                  # stray whitespace/newline
]

KWICK_MOD_COLS = ["KwickPOS-ID", "Group ID", "Group Name", "Group Alt Name", "Min", "Max",
                  "Modifier Name", "Modifier Alt Name", "Price", "Quantity"]
KWICK_MODIFIERS = [
    # Group 1: name only on the first row (blank continuation rows)
    [201, 1, "Heat Level", "맵기", 1, 1, "Mild", "순한맛", 0, None],
    [202, 1, None, None, 1, 1, "Medium", "중간맛", 0, None],
    [203, 1, None, None, 1, 1, "Spicy", "매운맛", 0.50, None],
    # Group 2: name repeated on every row; Max 0 means no limit
    [204, 2, "Topping Pile", "토핑", 0, 0, "Egg Blob", None, 1.00, None],
    [205, 2, "Topping Pile", "토핑", 0, 0, "Cheese Cloud", None, 1.50, None],
    [206, 2, "Topping Pile", "토핑", 0, 0, "Crunch Flakes", None, 0.75, None],
    [207, 3, "Broth Pick", None, 1, 1, "Clear Broth", None, 0, None],
    [208, 3, "Broth Pick", None, 1, 1, "Red Broth", None, 0.50, None],
    # Group 4: double-encoded '&' in the group name
    [209, 4, "Noodle &amp;amp; Extras", None, 0, 2, "Extra Noodles", None, 2.00, None],
    [210, 4, "Noodle &amp;amp; Extras", None, 0, 2, "Extra Broth", None, 1.00, None],
    [211, 5, "Ice Level", None, 1, 1, "No Ice", None, 0, None],
    [212, 5, "Ice Level", None, 1, 1, "Light Ice", None, 0, None],
    [213, 5, "Ice Level", None, 1, 1, "Full Ice", None, 0, None],
    [217, 5, "Ice Level", None, 1, 1, "None", None, 0, None],          # the word "None" is a real choice
    # Group 6: set choices carry the full price (KwickPOS quirk), with a Quantity
    [214, 6, "Roll Picks", "롤 선택", 3, 3, "Veggie Roll", "야채 롤", 7.50, 1],
    [215, 6, "Roll Picks", "롤 선택", 3, 3, "Tuna-ish Roll", None, 8.00, 1],
    [216, 6, "Roll Picks", "롤 선택", 3, 3, "Bulgo-not Roll", None, 8.50, 1],
]

KWICK_SPECIAL_REQUEST_COLS = ["KwickPOS-ID", "Group Name", "Group Alt Name", "Name", "Alt Name", "Price"]
KWICK_SPECIAL_REQUESTS = [
    [301, "Requests", None, "Extra Napkins", None, 0],
    [302, "Requests", None, "No Onion", None, 0],
]

KWICK_VENDOR_COLS = ["KwickPOS-ID", "Vendor Name", "Phone", "Address", "Contact", "Web", "Email", "Note"]
KWICK_VENDORS = [
    # Fictional: 555-01xx numbers and example.com are reserved for examples.
    [401, "Acme Test Supply", "555-0100", "1 Example Way, Testville", "Test Contact",
     "https://example.com", "orders@example.com", "Fictional vendor for tests"],
]

KWICK_EXPECTED = {
    "categories": 5,
    "items": 15,                   # 16 rows, item 105 has a continuation row
    "modifier_groups": 6,
    "price_anomalies": 1,          # Mega Gloop Bowl
    "possible_missing_modifiers": 1,  # Party Set
    "spot_item": {"name_contains": "3줄 세트", "alt_name": "3줄 세트", "modifier_groups": ["Roll Picks"]},
    "item_modifier_groups": {
        "Flim Rice Bowl (플림 덮밥)": ["Heat Level", "Topping Pile"],
        "Mega Gloop Bowl": ["Heat Level"],
        "Zibble Noodle Soup (지블 국수)": ["Topping Pile"],
        "Cold Zibble Noodles": ["Heat Level", "Broth Pick", "Noodle & Extras"],
    },
    "decoded_names": {"category": "Sides & Bits", "item": "Mac & Glop",
                      "modifier_group": "Noodle & Extras", "trimmed_item": "Wiggle Dumplings"},
    "variable_price_item": "Mystery Side",
    "none_modifier": {"group": "Ice Level", "modifiers": ["No Ice", "Light Ice", "Full Ice", "None"]},
    "text_code": {"item": "Fizzy Zap", "field": "sku", "value": "0042"},
}


# =============================================================================
# Builders
# =============================================================================

def _write_rows(ws, columns: list[str], rows: list[list[Any]]) -> None:
    header = [c.value for c in ws[1]]
    if header[: len(columns)] != columns:
        raise SystemExit(f"Template sheet '{ws.title}' headers changed: {header}")
    for r_idx, row in enumerate(rows, start=2):
        for c_idx, value in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=value)


def _check_empty(wb) -> None:
    for ws in wb.worksheets:
        if ws.title.lower().startswith("instruction"):
            continue
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(v not in (None, "") for v in row):
                raise SystemExit(f"Template sheet '{ws.title}' is not empty; refusing to build on it.")


def _set_props(wb, title: str) -> None:
    wb.properties.title = title
    wb.properties.creator = "MenuVisualizer tests"
    wb.properties.lastModifiedBy = "MenuVisualizer tests"


def build_clover() -> None:
    wb = load_workbook(CLOVER_TEMPLATE)
    _check_empty(wb)

    item_rows: list[list[Any]] = []
    for item in CLOVER_ITEMS:
        groups = item.get("mod_groups") or [None]
        first = [item.get(col) for col in CLOVER_ITEM_COLS]
        first[CLOVER_ITEM_COLS.index("Modifier Groups")] = groups[0]
        item_rows.append(first)
        for extra in groups[1:]:
            row = [None] * len(CLOVER_ITEM_COLS)
            row[CLOVER_ITEM_COLS.index("Modifier Groups")] = extra
            item_rows.append(row)
    _write_rows(wb["Items"], CLOVER_ITEM_COLS, item_rows)

    mod_rows: list[list[Any]] = []
    for g in CLOVER_MOD_GROUPS:
        for i, (mod_name, price) in enumerate(g["mods"]):
            if i == 0:
                mod_rows.append([g["id"], g["name"], g["popup"], mod_name, price, g["req"], g["max"]])
            else:
                mod_rows.append([None, None, None, mod_name, price, None, None])
    _write_rows(wb["Modifier Groups"],
                ["Modifier Group ID", "Modifier Group Name", "Pop up Automatically?", "Modifier",
                 "Price", "Required Quantity", "Max Quantity"], mod_rows)

    cat_rows: list[list[Any]] = []
    for c in CLOVER_CATEGORIES:
        for i, item_name in enumerate(c["items"]):
            if i == 0:
                cat_rows.append([c["Category ID"], c["Category Name"], c.get("Subcategory Name"), item_name])
            else:
                cat_rows.append([None, None, None, item_name])
    _write_rows(wb["Categories"], ["Category ID", "Category Name", "Subcategory Name", "Item Sort Order"], cat_rows)

    _write_rows(wb["Tax Rates"], ["Tax Rate ID", "Name", "Tax Rate", "Tax Amount", "Default?"],
                [[t["Tax Rate ID"], t["Name"], t["Tax Rate"], None, t["Default?"]] for t in CLOVER_TAX_RATES])

    _set_props(wb, "Clover test menu (made-up data)")
    wb.save(CLOVER_OUT)


def build_kwick() -> None:
    wb = load_workbook(KWICK_TEMPLATE)
    _check_empty(wb)
    _write_rows(wb["Category"], KWICK_CATEGORY_COLS, KWICK_CATEGORIES)
    _write_rows(wb["Items"], KWICK_ITEM_COLS, KWICK_ITEMS)
    _write_rows(wb["Global Modifiers"], KWICK_MOD_COLS, KWICK_MODIFIERS)
    _write_rows(wb["Special Requests"], KWICK_SPECIAL_REQUEST_COLS, KWICK_SPECIAL_REQUESTS)
    _write_rows(wb["Vendors"], KWICK_VENDOR_COLS, KWICK_VENDORS)
    _set_props(wb, "KwickPOS test menu (made-up data)")
    wb.save(KWICK_OUT)


def main() -> None:
    build_clover()
    build_kwick()
    with open(EXPECTED_OUT, "w", encoding="utf-8", newline="\n") as f:
        json.dump({"clover": CLOVER_EXPECTED, "kwickpos": KWICK_EXPECTED}, f, ensure_ascii=False, indent=2)
        f.write("\n")
    for path in (CLOVER_OUT, KWICK_OUT, EXPECTED_OUT):
        print("wrote", os.path.relpath(path, ROOT))


if __name__ == "__main__":
    main()
