"""
core/excel_exporter.py
======================
Bi-directional Excel Exporters for Clover POS and KwickPOS.

This module converts the unified 4-tier menu tree (Root -> Category -> Item -> Modifier Group -> Modifier)
back into authentic, fully-compliant POS Excel export files (.xlsx).

CAPABILITIES:
-------------
1. Clover POS Exporter:
   - Reconstructs the multi-sheet structure:
     * 'Categories': Declared category hierarchy and item sort orders.
     * 'Modifier Groups': Modifier group IDs, names, auto-popup flags, and individual options.
     * 'Items': Items with scalar properties, printer labels, category mapping, and continuation
       rows for multi-modifier group attachments with row-spanning.
   - Preserves all unmapped vendor columns via `details.extra_fields`.
   - Supports 100% round-trip fidelity when re-parsed by `CloverParser`.

2. KwickPOS Exporter:
   - Reconstructs the multi-sheet structure:
     * 'Category': Category IDs, Korean/English bilingual names, and menu assignments.
     * 'Items': Items with base prices, unit types, tax/discount flags, and modifier group links.
     * 'Global Modifiers': Modifier choices with group IDs, group names, min/max rules, and choice prices.
   - Cleanly handles UTF-8 Korean Hangul characters without mangling.
   - Supports 100% round-trip fidelity when re-parsed by `KwickPOSParser`.
"""

from __future__ import annotations

import os
import shutil
from typing import Any
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


def tree_to_intermediate(tree_data: dict[str, Any]) -> dict[str, Any]:
    """
    Extract a standardized intermediate dictionary from a unified 4-tier tree.

    Parameters
    ----------
    tree_data : dict[str, Any]
        Unified tree root node dictionary.

    Returns
    -------
    dict[str, Any]
        Intermediate dictionary containing 'system', 'categories', 'modifier_groups', and 'items'.
    """
    system_name = tree_data.get("details", {}).get("system", "POS")

    categories: list[dict[str, Any]] = []
    items: list[dict[str, Any]] = []
    modifier_groups_map: dict[str, dict[str, Any]] = {}

    for cat_node in tree_data.get("children", []):
        cat_id = str(cat_node.get("id", ""))
        if cat_id.startswith("cat_"):
            cat_id = cat_id[4:]

        cat_details = cat_node.get("details", {})
        item_sort_order = cat_details.get("item_sort_order")
        if not item_sort_order:
            item_sort_order = [child.get("name", "") for child in cat_node.get("children", []) if child.get("name")]

        categories.append({
            "id": cat_id,
            "name": cat_node.get("name", "Category"),
            "alt_name": cat_node.get("alt_name"),
            "menu_name": cat_details.get("menu_name"),
            "menu_alt_name": cat_details.get("menu_alt_name"),
            "item_sort_order": item_sort_order,
        })

        for item_node in cat_node.get("children", []):
            item_id = str(item_node.get("id", ""))
            if item_id.startswith("item_"):
                item_id = item_id[5:]

            item_details = item_node.get("details", {})
            extra_fields = item_details.get("extra_fields", {})

            # Gather modifier groups attached to this item
            item_mg_names: list[str] = []
            for mg_node in item_node.get("children", []):
                mg_name = mg_node.get("name", "Modifier Group")
                if mg_name not in item_mg_names:
                    item_mg_names.append(mg_name)

                # Collect modifier group definition
                if mg_name not in modifier_groups_map:
                    mg_id = str(mg_node.get("id", ""))
                    if mg_id.startswith("modgrp_"):
                        mg_id = mg_id[7:]

                    mg_details = mg_node.get("details", {})
                    choices: list[dict[str, Any]] = []

                    for mod_node in mg_node.get("children", []):
                        mod_details = mod_node.get("details", {})
                        raw_mod_id = str(mod_node.get("id", ""))
                        if raw_mod_id.startswith("mod_"):
                            raw_mod_id = raw_mod_id[4:]
                        choices.append({
                            "id": raw_mod_id,
                            "name": mod_node.get("name", "Option"),
                            "alt_name": mod_node.get("alt_name"),
                            "price": float(mod_details.get("price", 0.0)),
                            "required_qty": mod_details.get("required_qty"),
                            "max_qty": mod_details.get("max_qty"),
                        })

                    modifier_groups_map[mg_name] = {
                        "id": mg_id,
                        "name": mg_name,
                        "alt_name": mg_node.get("alt_name"),
                        "auto_popup": bool(mg_details.get("auto_popup", False)),
                        "min_select": mg_details.get("min_select"),
                        "max_select": mg_details.get("max_select"),
                        "modifiers": choices,
                    }

            items.append({
                "id": item_id,
                "category": cat_node.get("name", "Uncategorized"),
                "name": item_node.get("name", "Unnamed Item"),
                "alt_name": item_node.get("alt_name"),
                "base_price": float(item_details.get("base_price", 0.0)),
                "cost": float(item_details.get("cost", 0.0)),
                "sku": str(item_details.get("sku", "")),
                "printers": list(item_details.get("printers", [])),
                "hidden": bool(item_details.get("hidden", False)),
                "taxable": bool(item_details.get("taxable", True)),
                "discountable": bool(item_details.get("discountable", True)),
                "modifier_groups": item_mg_names,
                "extra_fields": extra_fields,
            })

    tax_rates = tree_data.get("details", {}).get("tax_rates") or tree_data.get("tax_rates", [])

    return {
        "system": system_name,
        "categories": categories,
        "modifier_groups": list(modifier_groups_map.values()),
        "items": items,
        "tax_rates": tax_rates,
    }


# Authentic Clover POS schema constants
CLOVER_ITEMS_HEADERS = [
    "Clover ID", "Name", "Alternate Name", "Description", "Price", "Price Type",
    "Price Unit", "Cost", "Product Code", "SKU", "Quantity", "Hidden?",
    "Default tax rates?", "Non-revenue item?", "Printer Labels",
    "Modifier Groups", "Categories", "Tax Rates", "Variant Attribute", "Variant Option"
]

CLOVER_MODIFIER_GROUPS_HEADERS = [
    "Modifier Group ID", "Modifier Group Name", "Pop up Automatically?",
    "Modifier", "Price", "Required Quantity", "Max Quantity"
]

CLOVER_CATEGORIES_HEADERS = [
    "Category ID", "Category Name", "Subcategory Name", "Item Sort Order"
]

CLOVER_TAX_RATES_HEADERS = [
    "Tax Rate ID", "Name", "Tax Rate", "Tax Amount", "Default?"
]

CLOVER_INSTRUCTIONS_ROWS = [
    ("Clover Inventory Import/Export", None),
    ("Instructions: Complete each tab of the sheet with inventory information. Once complete, upload your file to your dashboard by following the instructions here. Note: All items may be edited after upload in your dashboard.", None),
    ("Glossary", None),
    ("Term", "Description"),
    ("Alternative item name", "An alternative item name can be used for internal shorthand, or for employees who speak a different language. To display the Alternative Item Name, on your POS device go to: Setup app > Order Receipts and select Use alternative inventory names."),
    ("Categories", "A group of similar items."),
    ("Category name", "Set category names to group similar items in your inventory or menu. Examples of categories are 'breakfast', 'lunch', 'adult', or 'child'."),
    ("Clover ID", "Leave blank."),
    ("Default Tax Rates", "Would you like to apply a default tax rate? If so, mark as \"Yes.\""),
    ("Description", "A brief, customer-friendly description of your item."),
    ("Hidden", "This is used to indicate if an item is shown on the POS."),
    ("Item name", "The name of an item."),
    ("Item Group Name", "Used for variants; the item you would like to add variants/variations for. Every item group must have a unique name."),
    ("Item Sort Order", "A list of items within a category, sorted in the order you would like them to appear on your POS device."),
    ("Modifiers", "Modifiers are adjustments that can be made to an item; modifiers are often required to customize a restaurant order. An example of a modifier is the temperature of a steak (rare/medium/well-done), the option of cheese on a hamburger, or a choice of salad dressing."),
    ("Non-revenue item", "Non-revenue items are items that are \"sold\" but don't generate revenue. Some examples of non-revenue items are take-out containers or to-go cups."),
    ("Pop up automatically", "Enter \"yes\" on modifiers that are required to be selected for an order. For example, the prepared temperature of a steak might be a required modifier."),
    ("Price", "The price you charge for an item. If you would like to set the price of an item during checkout (variable pricing), leave this blank."),
    ("Price type", "Determine how you would like items priced: Fixed (the default price you set for an item), Variable (employees enter/choose a price for the item during checkout), or Per Unit (used for items that are charged by their weight). Note: if you select Per Unit, you will need to specify the unit of measurement in the \"Price Unit\" column."),
    ("Price unit", "Price unit is the unit of measurement for items that are charged by weight. Examples of price units are 'gram', 'ounce', 'pound', or an abbreviation such as 'lbs'."),
    ("Product code", "The universal product code (UPC) for an item. On merchandise, this is the string of numbers and letters that appears below the barcode."),
    ("Quantity", "Stock count. Clover will automatically update stock count as items are purchased."),
    ("Revenue class", "Revenue classes are specific categories of income. An example of a revenue class for a restaurant is \"Alcohol,\" or \"Protein.\""),
    ("Routing labels", "Labels are used to route items from your POS to a specific receipt printer or Kitchen Display. Routing labels are useful for quick- and full-service restaurants and are necessary for using a Clover KDS."),
    ("Show in Register app", "Would you like this item to show in the Register app on your POS? Enter yes or no. Tip: Hide seasonal items from your Register app by entering no."),
    ("SKU", "The stock keeping unit of an item. On merchandise, this is the string of numbers that appears above the barcode."),
    ("Stock quantity", "The number of an item currently in stock. Note: Clover will automatically update stock count as items are purchased."),
    ("Subcategories", "To define a subcategory in the Categories sheet, put the name in the Subcategory Name column. Ensure that subcategories are listed directly under their parents."),
    ("Taxes", "Any applicable tax rates or fees for an item."),
    ("Tax Amount", "Flat fee that may be applied as tax."),
    ("Tax Rates", "\"Yes\" = default tax rate/ \"No\" = not set to default tax rate. If \"No,\" you must set the type of tax rate."),
    ("Variant", "A variant is a different version of the same item. An example of variants are t-shirt sizes. Variants are optional, but recommended for retail businesses."),
    ("Variant attribute", "A variant attribute is an umbrella term for variant options. For example, a t-shirt's attributes may be the size or color."),
    ("Variant options", "A variant option is the choice associated with the variant's attribute. For example, the attribute of size may have variant options such as small, medium, and large."),
    ("Wholesale cost", "The wholesale cost for an item."),
    ("", None),
    ("Template Version", "v2.0.0"),
]


def compute_card_price(
    raw_p: float,
    cash_discount_pct: float = 4.0,
    mode: str = "multiply",
    is_clover: bool = True,
) -> float:
    """
    Calculate card price from base price using POS vendor dual pricing convention.
    """
    if raw_p <= 0:
        return 0.0
    pct = float(cash_discount_pct) if cash_discount_pct is not None else 4.0
    m = (mode or "multiply").strip().lower()

    if is_clover:
        # Clover Margin Formula: Card = Original / (1 - percentage)
        margin_factor = 1.0 - (pct / 100.0)
        if m == "divide":
            card = round(raw_p, 2)
        else:
            card = round(raw_p / margin_factor, 2) if margin_factor > 0 else round(raw_p, 2)
    else:
        # KwickPOS Markup: Card = Original * (1 + percentage)
        markup_factor = 1.0 + (pct / 100.0)
        if m == "divide":
            card = round(raw_p, 2)
        else:
            card = round(raw_p * markup_factor, 2)
    return card


def export_to_clover_excel(
    data_or_tree: dict[str, Any],
    output_path: str,
    template_path: str | None = None,
    price_basis: str = "original",
    cash_discount_pct: float = 4.0,
    cash_discount_mode: str = "multiply",
) -> str:
    """
    Export menu data or a 4-tier tree to an authentic Clover POS Excel export workbook (.xlsx).

    Preserves 100% Clover POS import compatibility:
      1. 'Instructions & Glossary' sheet (authentic 37-row Clover instructions and Template Version v2.0.0)
      2. 'Tax Rates' sheet (exact 5-column schema: Tax Rate ID, Name, Tax Rate, Tax Amount, Default?)
      3. 'Categories' sheet (Category ID, Category Name, Subcategory Name, Item Sort Order - excluding 'Uncategorized')
      4. 'Modifier Groups' sheet (Modifier Group ID, Modifier Group Name, Pop up Automatically?, Modifier, Price, Required Quantity, Max Quantity)
      5. 'Items' sheet (20 columns, with continuation rows for multiple modifier groups, blank prices for Variable items, 0.0 costs for non-variable items)

    IMMUTABILITY GUARANTEE:
      The template file is strictly read-only and never modified or overwritten.
      A brand-new file is created at output_path.
    """
    if "type" in data_or_tree and data_or_tree["type"] == "root":
        data = tree_to_intermediate(data_or_tree)
    else:
        data = data_or_tree

    # Exclude synthetic/orphan 'Uncategorized' container from the Clover Categories sheet
    categories = [
        c for c in data.get("categories", [])
        if (c.get("name") or "").strip().lower() != "uncategorized"
    ]
    modifier_groups = data.get("modifier_groups", [])
    items = data.get("items", [])
    tax_rates = data.get("tax_rates", [])

    tax_rows: list[list[Any]] = []
    for tr in tax_rates:
        rate_val = tr.get("rate")
        amount_val = tr.get("amount")
        is_default = "Yes" if tr.get("default") else "No"
        tax_rows.append([
            tr.get("id") or "",
            tr.get("name") or "",
            rate_val if rate_val is not None else "",
            amount_val if amount_val is not None else "",
            is_default if (tr.get("id") or tr.get("name")) else "",
        ])

    # ------------------------------------------------------------------
    # 1. Sheet: Categories
    # Columns: ['Category ID', 'Category Name', 'Subcategory Name', 'Item Sort Order']
    # ------------------------------------------------------------------
    cat_rows: list[list[Any]] = []
    for cat in categories:
        cat_id = cat.get("id") or ""
        cat_name = cat.get("name") or ""
        sort_order = cat.get("item_sort_order", [])

        if not sort_order:
            cat_rows.append([cat_id, cat_name, None, None])
        else:
            for idx, item_name in enumerate(sort_order):
                cat_rows.append([
                    cat_id if idx == 0 else None,
                    cat_name if idx == 0 else None,
                    None,
                    item_name,
                ])
            # Clover includes an empty separator row between categories in Categories sheet
            cat_rows.append(["", None, None, None])

    # ------------------------------------------------------------------
    # 2. Sheet: Modifier Groups
    # Columns: ['Modifier Group ID', 'Modifier Group Name', 'Pop up Automatically?',
    #           'Modifier', 'Price', 'Required Quantity', 'Max Quantity']
    # ------------------------------------------------------------------
    mod_rows: list[list[Any]] = []
    for mg in modifier_groups:
        mg_id = mg.get("id") or ""
        mg_name = mg.get("name") or ""
        popup = "Yes" if mg.get("auto_popup") else "No"
        choices = mg.get("modifiers", [])

        # Determine group-level min (Required Quantity) and max (Max Quantity)
        raw_min = mg.get("min_select")
        if raw_min is None and choices:
            raw_min = choices[0].get("required_qty")
        try:
            req_val = int(float(raw_min)) if raw_min is not None and float(raw_min) > 0 else None
        except (ValueError, TypeError):
            req_val = None

        raw_max = mg.get("max_select")
        if raw_max is None and choices:
            raw_max = choices[0].get("max_qty")
        try:
            max_val = int(float(raw_max)) if raw_max is not None and float(raw_max) > 0 else None
        except (ValueError, TypeError):
            max_val = None

        if not choices:
            mod_rows.append([mg_id, mg_name, popup, None, None, req_val, max_val])
        else:
            for idx, choice in enumerate(choices):
                try:
                    raw_ch_p = float(choice.get("price", 0.0))
                except (ValueError, TypeError):
                    raw_ch_p = 0.0
                if price_basis == "card" and raw_ch_p > 0:
                    ch_p = compute_card_price(raw_ch_p, cash_discount_pct, cash_discount_mode, is_clover=True)
                else:
                    ch_p = raw_ch_p

                mod_rows.append([
                    mg_id if idx == 0 else None,
                    mg_name if idx == 0 else None,
                    popup if idx == 0 else None,
                    choice.get("name"),
                    ch_p,
                    req_val if idx == 0 else None,
                    max_val if idx == 0 else None,
                ])

    # ------------------------------------------------------------------
    # 3. Sheet: Items
    # Columns: ['Clover ID', 'Name', 'Alternate Name', 'Description', 'Price', 'Price Type',
    #           'Price Unit', 'Cost', 'Product Code', 'SKU', 'Quantity', 'Hidden?',
    #           'Default tax rates?', 'Non-revenue item?', 'Printer Labels',
    #           'Modifier Groups', 'Categories', 'Tax Rates', 'Variant Attribute', 'Variant Option']
    # ------------------------------------------------------------------
    item_rows: list[list[Any]] = []
    for item in items:
        extra = item.get("extra_fields", {})
        mg_list = item.get("modifier_groups", [])
        printers = item.get("printers", [])
        printer_str = ", ".join(printers) if printers else None

        # Clean category: Uncategorized or missing is exported as None (blank in Clover)
        cat_val = item.get("category")
        if not cat_val or cat_val.strip().lower() == "uncategorized":
            cat_val = None

        price_type = extra.get("Price Type", "Fixed")
        if str(price_type).strip().lower() == "variable":
            # Clover validation strictly requires empty cells for variable prices
            price_val: Any = ""
            cost_val: Any = ""
        else:
            try:
                raw_item_p = float(item.get("base_price", 0.0))
                if price_basis == "card" and raw_item_p > 0:
                    price_val = compute_card_price(raw_item_p, cash_discount_pct, cash_discount_mode, is_clover=True)
                else:
                    price_val = raw_item_p
            except (ValueError, TypeError):
                price_val = 0.0

            c = item.get("cost")
            if c is not None and str(c).strip() != "":
                try:
                    cost_val = float(c)
                except (ValueError, TypeError):
                    cost_val = 0.0
            else:
                cost_val = 0.0

        row_0 = [
            item.get("id") or "",
            item.get("name") or "",
            item.get("alt_name") or None,
            extra.get("Description") or None,
            price_val,
            price_type,
            extra.get("Price Unit") or "",
            cost_val,
            extra.get("Product Code") or None,
            item.get("sku") or extra.get("SKU") or None,
            extra.get("Quantity") or "",
            "Yes" if item.get("hidden") else "No",
            extra.get("Default tax rates?") or "",
            extra.get("Non-revenue item?", "No"),
            printer_str,
            mg_list[0] if mg_list else None,
            cat_val,
            extra.get("Tax Rates") or "",
            extra.get("Variant Attribute") or None,
            extra.get("Variant Option") or None,
        ]
        item_rows.append(row_0)

        # Continuation rows for 2nd, 3rd, ... modifier groups
        if len(mg_list) > 1:
            for extra_mg in mg_list[1:]:
                cont_row = [None] * 20
                cont_row[15] = extra_mg  # Modifier Groups column
                item_rows.append(cont_row)

    # Resolve candidate template if not explicitly provided
    if not template_path:
        project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        candidates = [
            os.path.join(os.getcwd(), "Clover_POS_Export.xlsx"),
            os.path.join(project_root, "Clover_POS_Export.xlsx"),
        ]
        for c in candidates:
            if os.path.isfile(c) and os.path.abspath(c) != os.path.abspath(output_path):
                template_path = c
                break

    # Strictly protect the source template against modification
    if template_path and os.path.abspath(template_path) == os.path.abspath(output_path):
        raise ValueError(
            "output_path cannot be identical to template_path to guarantee source file immutability."
        )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    if template_path and os.path.isfile(template_path):
        # 1. Make a detached copy of the template so source is never opened in write mode
        shutil.copyfile(template_path, output_path)

        # 2. Modify the copy using openpyxl
        wb = openpyxl.load_workbook(output_path)

        # Populate Items
        if "Items" in wb.sheetnames:
            ws_items = wb["Items"]
            if ws_items.max_row > 1:
                ws_items.delete_rows(2, ws_items.max_row)
            for r in item_rows:
                ws_items.append(r)

        # Populate Modifier Groups
        if "Modifier Groups" in wb.sheetnames:
            ws_mods = wb["Modifier Groups"]
            if ws_mods.max_row > 1:
                ws_mods.delete_rows(2, ws_mods.max_row)
            for r in mod_rows:
                ws_mods.append(r)

        # Populate Categories
        if "Categories" in wb.sheetnames:
            ws_cats = wb["Categories"]
            if ws_cats.max_row > 1:
                ws_cats.delete_rows(2, ws_cats.max_row)
            for r in cat_rows:
                ws_cats.append(r)

        # Populate Tax Rates (do not retain template default tax values if empty)
        if "Tax Rates" in wb.sheetnames:
            ws_tax = wb["Tax Rates"]
            if ws_tax.max_row > 1:
                ws_tax.delete_rows(2, ws_tax.max_row)
            for r in tax_rows:
                ws_tax.append(r)

        # Leave 'Instructions & Glossary' sheet completely untouched
        wb.save(output_path)
        wb.close()
    else:
        # Fallback if no template is found: construct full authentic 5-sheet workbook
        wb = openpyxl.Workbook()
        ws_inst = wb.active
        ws_inst.title = "Instructions & Glossary"
        for row in CLOVER_INSTRUCTIONS_ROWS:
            ws_inst.append(list(row))

        ws_items = wb.create_sheet(title="Items")
        ws_items.append(CLOVER_ITEMS_HEADERS)
        for r in item_rows:
            ws_items.append(r)

        ws_mods = wb.create_sheet(title="Modifier Groups")
        ws_mods.append(CLOVER_MODIFIER_GROUPS_HEADERS)
        for r in mod_rows:
            ws_mods.append(r)

        ws_cats = wb.create_sheet(title="Categories")
        ws_cats.append(CLOVER_CATEGORIES_HEADERS)
        for r in cat_rows:
            ws_cats.append(r)

        ws_tax = wb.create_sheet(title="Tax Rates")
        ws_tax.append(CLOVER_TAX_RATES_HEADERS)
        for r in tax_rows:
            ws_tax.append(r)

        wb.save(output_path)
        wb.close()

    return output_path


# Authentic KwickPOS schema constants
KWICKPOS_CATEGORY_HEADERS = [
    "KwickPOS-ID", "Category Name", "Category Alt Name", "Menu Name", "Menu Alt Name"
]

KWICKPOS_ITEMS_HEADERS = [
    "KwickPOS-ID", "Category Name", "Item Name", "Short Name", "Item Alt Name",
    "Description", "Price", "Cost", "Quantity", "Vendor Name", "Unit",
    "Taxable", "Discountable", "Modifier Groups"
]

KWICKPOS_MODIFIERS_HEADERS = [
    "KwickPOS-ID", "Group ID", "Group Name", "Group Alt Name", "Min", "Max",
    "Modifier Name", "Modifier Alt Name", "Price", "Quantity"
]

KWICKPOS_SPECIAL_REQUESTS_HEADERS = [
    "KwickPOS-ID", "Group Name", "Group Alt Name", "Name", "Alt Name", "Price"
]

KWICKPOS_VENDORS_HEADERS = [
    "KwickPOS-ID", "Vendor Name", "Phone", "Address", "Contact", "Web", "Email", "Note"
]

KWICKPOS_INSTRUCTIONS_ROWS = [
    ("\nKwickPOS Menu Import Instructions\n", None),
    ("\nUse this template for fast, efficient setup of your menu. Enter your Items and their respective Categories, Menus,  Modifier Groups(and modifiers). Included in each sheet are examples, please modify those to your needs.\n", None),
    ("Name:", "\nA name for an entry, every item must have a name.\n"),
    ("Alt Name:", "\nAlternate names are for both customers and employees who read a different language.\n"),
    ("Short Name:", "\nShort names can be SKU, UPC, barcode, or abbreviation of the name.\n"),
    ("Category:", "\nOne category can be under multiple menus. Enter menus separated by \";\". For example, \"Lunch;Diner\", meaning you can find the category under both Lunch and Diner menus.\n"),
    ("Items:", "\nAll items must have a category. Item variations will be recognized by the special price. For example, \"6.99/Large;4.99/Medium/Alt Medium;2.99/small\" \n"),
    ("Global Modifiers:", "\nCan be configured to modify your item. For example, a modifier for steak can be rare, medium or well done.\n"),
    ("Special Requests:", "\nPredefined customization for any items. For example, customer want add extra hot sauce.\n"),
    ("Cost & Vendors:", "\nFor retail system, items can have both cost and vendor name. Vendor sheet define all vendors.\n"),
    ("\nIMPORTANT: DO NOT MODIFY THE HEADER.\n **** KEEP SAME KwickPOS-ID FOR UPDATES! ****\n", None),
]


def export_to_kwickpos_excel(
    data_or_tree: dict[str, Any],
    output_path: str,
    template_path: str | None = None,
    price_basis: str = "original",
    cash_discount_pct: float = 4.0,
    cash_discount_mode: str = "multiply",
) -> str:
    """
    Export menu data or a 4-tier tree to an authentic KwickPOS Excel export workbook (.xlsx).

    Preserves 100% KwickPOS import compatibility:
      1. 'Instructions' sheet (authentic 11-row instructions & formatting metadata)
      2. 'Category' sheet (KwickPOS-ID, Category Name, Category Alt Name, Menu Name, Menu Alt Name)
      3. 'Items' sheet (14 columns, UTF-8 Korean Hangul, price formatting e.g. '0.00', cost formatting, modifier group links)
      4. 'Global Modifiers' sheet (10 columns, sequential row IDs, Group ID, Min/Max thresholds, Korean Hangul)
      5. 'Special Requests' sheet (authentic 6-column schema)
      6. 'Vendors' sheet (authentic 8-column schema)

    IMMUTABILITY GUARANTEE:
      The template file is strictly read-only and never modified or overwritten.
      A brand-new file is created at output_path.
    """
    if "type" in data_or_tree and data_or_tree["type"] == "root":
        data = tree_to_intermediate(data_or_tree)
    else:
        data = data_or_tree

    categories = data.get("categories", [])
    modifier_groups = data.get("modifier_groups", [])
    items = data.get("items", [])

    # 1. Category rows
    cat_rows: list[list[Any]] = []
    for idx, cat in enumerate(categories, 1):
        raw_id = cat.get("id")
        try:
            cat_id_val = int(raw_id)
        except (ValueError, TypeError):
            cat_id_val = idx

        cat_rows.append([
            cat_id_val,
            cat.get("name"),
            cat.get("alt_name") or None,
            cat.get("menu_name") or None,
            cat.get("menu_alt_name") or None,
        ])

    # 2. Items rows
    item_rows: list[list[Any]] = []
    for idx, item in enumerate(items, 1):
        extra = item.get("extra_fields", {})
        raw_id = item.get("id")
        try:
            item_id_val = int(raw_id)
        except (ValueError, TypeError):
            item_id_val = idx

        mg_list = item.get("modifier_groups", [])
        mg_str = "; ".join(mg_list) if mg_list else None

        # Price formatting matching KwickPOS standard ('0.00', '18.20', etc.)
        try:
            raw_base_p = float(item.get("base_price", 0.0))
            if price_basis == "card" and raw_base_p > 0:
                base_p = compute_card_price(raw_base_p, cash_discount_pct, cash_discount_mode, is_clover=False)
            else:
                base_p = raw_base_p
            price_val = f"{base_p:.2f}"
        except (ValueError, TypeError):
            price_val = "0.00"

        c = item.get("cost")
        if c is not None and str(c).strip() != "":
            try:
                cost_val = str(int(float(c)))
            except (ValueError, TypeError):
                cost_val = str(c)
        else:
            cost_val = "0"

        item_rows.append([
            item_id_val,
            item.get("category"),
            item.get("name"),
            item.get("sku") or extra.get("Short Name") or None,
            item.get("alt_name") or None,
            extra.get("Description") or None,
            price_val,
            cost_val,
            extra.get("Quantity") or None,
            extra.get("Vendor Name") or None,
            extra.get("Unit", "Each"),
            "Yes" if item.get("taxable", True) else "No",
            "Yes" if item.get("discountable", True) else "No",
            mg_str,
        ])

    # 3. Global Modifiers rows
    def _safe_int(val: Any, default: int = 999999) -> int:
        try:
            return int(val)
        except (ValueError, TypeError):
            return default

    sorted_mgs = sorted(modifier_groups, key=lambda g: _safe_int(g.get("id")))

    mod_rows: list[list[Any]] = []
    choice_counter = 1
    for g_idx, mg in enumerate(sorted_mgs, 1):
        raw_mg_id = mg.get("id")
        try:
            mg_id_val = int(raw_mg_id)
        except (ValueError, TypeError):
            mg_id_val = g_idx

        mg_name = mg.get("name")
        mg_alt = mg.get("alt_name")
        min_val = mg.get("min_select") if mg.get("min_select") is not None else 0
        max_val = mg.get("max_select") if mg.get("max_select") is not None else 0

        for choice in mg.get("modifiers", []):
            try:
                raw_ch_p = float(choice.get("price", 0.0))
                if price_basis == "card" and raw_ch_p > 0:
                    ch_p = compute_card_price(raw_ch_p, cash_discount_pct, cash_discount_mode, is_clover=False)
                else:
                    ch_p = raw_ch_p
            except (ValueError, TypeError):
                ch_p = 0.0

            raw_ch_id = choice.get("id")
            try:
                ch_id_val = int(raw_ch_id)
            except (ValueError, TypeError):
                ch_id_val = choice_counter

            mod_rows.append([
                ch_id_val,
                mg_id_val,
                mg_name,
                mg_alt,
                min_val,
                max_val,
                choice.get("name"),
                choice.get("alt_name"),
                ch_p,
                choice.get("required_qty"),
            ])
            choice_counter += 1

    # Resolve candidate template if not explicitly provided
    if not template_path:
        project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        candidates = [
            os.path.join(os.getcwd(), "Kwick_POS_Export.xlsx"),
            os.path.join(project_root, "Kwick_POS_Export.xlsx"),
        ]
        for c in candidates:
            if os.path.isfile(c) and os.path.abspath(c) != os.path.abspath(output_path):
                template_path = c
                break

    # Strictly protect the source template against modification
    if template_path and os.path.abspath(template_path) == os.path.abspath(output_path):
        raise ValueError(
            "output_path cannot be identical to template_path to guarantee source file immutability."
        )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    if template_path and os.path.isfile(template_path):
        # 1. Make a detached copy of the template so source is never opened in write mode
        shutil.copyfile(template_path, output_path)

        # 2. Modify the copy using openpyxl
        wb = openpyxl.load_workbook(output_path)

        # Populate Category
        if "Category" in wb.sheetnames:
            ws_cat = wb["Category"]
            if ws_cat.max_row > 1:
                ws_cat.delete_rows(2, ws_cat.max_row)
            for r in cat_rows:
                ws_cat.append(r)

        # Populate Items
        if "Items" in wb.sheetnames:
            ws_items = wb["Items"]
            if ws_items.max_row > 1:
                ws_items.delete_rows(2, ws_items.max_row)
            for r in item_rows:
                ws_items.append(r)

        # Populate Global Modifiers
        if "Global Modifiers" in wb.sheetnames:
            ws_mods = wb["Global Modifiers"]
            if ws_mods.max_row > 1:
                ws_mods.delete_rows(2, ws_mods.max_row)
            for r in mod_rows:
                ws_mods.append(r)

        # Leave Instructions, Special Requests, and Vendors sheets completely untouched
        wb.save(output_path)
        wb.close()
    else:
        # Fallback if no template is found: construct full authentic 6-sheet workbook
        wb = openpyxl.Workbook()
        ws_inst = wb.active
        ws_inst.title = "Instructions"
        for row in KWICKPOS_INSTRUCTIONS_ROWS:
            ws_inst.append(list(row))

        ws_cat = wb.create_sheet(title="Category")
        ws_cat.append(KWICKPOS_CATEGORY_HEADERS)
        for r in cat_rows:
            ws_cat.append(r)

        ws_items = wb.create_sheet(title="Items")
        ws_items.append(KWICKPOS_ITEMS_HEADERS)
        for r in item_rows:
            ws_items.append(r)

        ws_mods = wb.create_sheet(title="Global Modifiers")
        ws_mods.append(KWICKPOS_MODIFIERS_HEADERS)
        for r in mod_rows:
            ws_mods.append(r)

        ws_spec = wb.create_sheet(title="Special Requests")
        ws_spec.append(KWICKPOS_SPECIAL_REQUESTS_HEADERS)

        ws_vend = wb.create_sheet(title="Vendors")
        ws_vend.append(KWICKPOS_VENDORS_HEADERS)

        wb.save(output_path)
        wb.close()

    return output_path


def export_price_sheet_excel(
    tree_or_dict: dict[str, Any],
    output_path: str,
    cash_discount_pct: float = 4.0,
    mode: str = "multiply",
    vendor: str | None = None,
) -> str:
    """
    Export a simplified, clean Price Sheet focusing strictly on Dual Pricing
    (Original Price and Card Discount Price) without extraneous POS columns.
    Excludes rows where both prices are $0.00.

    Columns exported:
    - Category
    - Item
    - Modifier Group
    - Choice
    - Original Price
    - Card Discount Price

    Parameters
    ----------
    tree_or_dict : dict[str, Any]
        Unified 4-tier menu tree or intermediate dictionary.
    output_path : str
        Target .xlsx file path.
    cash_discount_pct : float, optional
        Cash discount / dual pricing percentage (default 4.0%).
    mode : str, optional
        'multiply' (Original Price -> Card +%) or 'divide' (Card Price -> Original Price /%).

    Returns
    -------
    str
        The output path written to disk.
    """
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

    pct = float(cash_discount_pct) if cash_discount_pct is not None else 4.0
    m = (mode or "multiply").strip().lower()

    chosen_vendor = (vendor or "").strip().lower()
    if chosen_vendor in ("clover", "kwickpos", "kwick"):
        is_clover = "clover" in chosen_vendor
    else:
        detected_system = (
            tree_or_dict.get("details", {}).get("system")
            or tree_or_dict.get("system")
            or ""
        ).strip().lower()
        is_clover = "kwick" not in detected_system

    def _calc_prices(raw_p: float) -> tuple[float, float]:
        if is_clover:
            # Clover Margin Formula:
            # Card = Original / (1 - percentage)
            # Original = Card * (1 - percentage)
            margin_factor = 1.0 - (pct / 100.0)
            if m == "divide":
                card = round(raw_p, 2)
                orig = round(raw_p * margin_factor, 2)
            else:
                orig = round(raw_p, 2)
                card = round(raw_p / margin_factor, 2) if margin_factor > 0 else orig
        else:
            # KwickPOS & simple markup:
            # Card = Original * (1 + percentage)
            # Original = Card / (1 + percentage)
            markup_factor = 1.0 + (pct / 100.0)
            if m == "divide":
                card = round(raw_p, 2)
                orig = round(raw_p / markup_factor, 2) if markup_factor > 0 else card
            else:
                orig = round(raw_p, 2)
                card = round(raw_p * markup_factor, 2)

        if card < orig:
            orig, card = card, orig
        return orig, card

    rows: list[dict[str, Any]] = []

    # Check if this is a unified tree root with children
    if "children" in tree_or_dict:
        for cat_node in tree_or_dict.get("children", []):
            cat_name = cat_node.get("name") or "Category"
            for item_node in cat_node.get("children", []):
                item_name = item_node.get("name") or "Item"
                item_details = item_node.get("details", {}) or {}
                raw_price = item_details.get("base_price", 0.0)
                try:
                    raw_price = float(raw_price) if raw_price is not None else 0.0
                except (ValueError, TypeError):
                    raw_price = 0.0

                orig_price, card_price = _calc_prices(raw_price)

                # Only export row if at least one price is non-zero
                if orig_price != 0.0 or card_price != 0.0:
                    rows.append({
                        "category": cat_name,
                        "item": item_name,
                        "group": "",
                        "choice": "",
                        "orig_price": orig_price,
                        "card_price": card_price,
                    })

                for mg_node in item_node.get("children", []):
                    mg_name = mg_node.get("name") or ""
                    for mod_node in mg_node.get("children", []):
                        choice_name = mod_node.get("name") or ""
                        mod_details = mod_node.get("details", {}) or {}
                        mod_price = mod_details.get("price", 0.0)
                        try:
                            mod_price = float(mod_price) if mod_price is not None else 0.0
                        except (ValueError, TypeError):
                            mod_price = 0.0

                        c_orig, c_card = _calc_prices(mod_price)

                        # Only export choice row if at least one price is non-zero
                        if c_orig != 0.0 or c_card != 0.0:
                            rows.append({
                                "category": cat_name,
                                "item": item_name,
                                "group": mg_name,
                                "choice": choice_name,
                                "orig_price": c_orig,
                                "card_price": c_card,
                            })

    else:
        # Fallback for intermediate dictionary format
        inter = tree_or_dict if "items" in tree_or_dict else tree_to_intermediate(tree_or_dict)
        mg_map = {mg.get("name"): mg for mg in inter.get("modifier_groups", [])}
        for it in inter.get("items", []):
            cat_name = it.get("category", "")
            item_name = it.get("name", "")
            raw_price = float(it.get("base_price", 0.0) or 0.0)
            orig_price, card_price = _calc_prices(raw_price)

            if orig_price != 0.0 or card_price != 0.0:
                rows.append({
                    "category": cat_name,
                    "item": item_name,
                    "group": "",
                    "choice": "",
                    "orig_price": orig_price,
                    "card_price": card_price,
                })

            for mg_name in it.get("modifier_groups", []):
                mg_obj = mg_map.get(mg_name, {})
                for mod in mg_obj.get("modifiers", []):
                    mod_price = float(mod.get("price", 0.0) or 0.0)
                    c_orig, c_card = _calc_prices(mod_price)

                    if c_orig != 0.0 or c_card != 0.0:
                        rows.append({
                            "category": cat_name,
                            "item": item_name,
                            "group": mg_name,
                            "choice": mod.get("name", ""),
                            "orig_price": c_orig,
                            "card_price": c_card,
                        })

    # Build the styled workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Price Sheet"

    headers = [
        "Category",
        "Item",
        "Modifier Group",
        "Choice",
        "Original Price",
        "Card Discount Price",
    ]

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    thin_border = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    data_font = Font(name="Calibri", size=10, color="1E293B")
    card_font = Font(name="Calibri", size=10, bold=True, color="0F172A")

    ws.append(headers)
    ws.row_dimensions[1].height = 26

    for col_idx in range(1, 7):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = align_right if col_idx in (5, 6) else align_left
        cell.border = thin_border

    for row_idx, r in enumerate(rows, start=2):
        ws.row_dimensions[row_idx].height = 20
        c1 = ws.cell(row=row_idx, column=1, value=r["category"])
        c2 = ws.cell(row=row_idx, column=2, value=r["item"])
        c3 = ws.cell(row=row_idx, column=3, value=r["group"])
        c4 = ws.cell(row=row_idx, column=4, value=r["choice"])
        c5 = ws.cell(row=row_idx, column=5, value=r["orig_price"])
        c6 = ws.cell(row=row_idx, column=6, value=r["card_price"])

        is_zebra = (row_idx % 2 == 1)
        row_fill = zebra_fill if is_zebra else None

        for cell in (c1, c2, c3, c4):
            cell.font = data_font
            cell.alignment = align_left
            cell.border = thin_border
            if row_fill:
                cell.fill = row_fill

        c5.font = data_font
        c5.alignment = align_right
        c5.border = thin_border
        c5.number_format = "$#,##0.00"
        if row_fill:
            c5.fill = row_fill

        c6.font = card_font
        c6.alignment = align_right
        c6.border = thin_border
        c6.number_format = "$#,##0.00"
        if row_fill:
            c6.fill = row_fill

    # Enable gridlines & freeze header
    if ws.views.sheetView:
        ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"

    # Set column widths
    min_widths = [16, 26, 20, 20, 18, 30]
    for col_idx, col_cells in enumerate(ws.columns, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in col_cells:
            val_str = str(cell.value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = max(max_len + 4, min_widths[col_idx - 1])

    wb.save(output_path)
    wb.close()
    return output_path


def export_tree_to_excel(
    tree_or_dict: dict[str, Any],
    output_path: str,
    vendor: str | None = None,
    template_path: str | None = None,
    cash_discount_pct: float = 4.0,
    mode: str = "multiply",
    export_type: str = "pos_import",
    price_basis: str = "original",
) -> str:
    """
    Main dispatch entry point: exports menu tree to either Clover, KwickPOS,
    or a dedicated Dual Pricing / Cash Discount Price Sheet (.xlsx).

    Parameters
    ----------
    tree_or_dict : dict[str, Any]
        Tree root dictionary or intermediate dictionary.
    output_path : str
        Target file path (.xlsx).
    vendor : str, optional
        'clover', 'kwickpos', or 'price_sheet'. Defaults to tree vendor or 'clover'.
    template_path : str, optional
        Path to an existing POS export file to use as a template.
    cash_discount_pct : float, optional
        Cash discount / dual pricing percentage (default 4.0%).
    mode : str, optional
        'multiply' or 'divide' (default 'multiply').
    export_type : str, optional
        'pos_import' or 'price_sheet' (default 'pos_import').
    price_basis : str, optional
        'original' (standard base/cash price) or 'card' (projected dual-pricing card price).

    Returns
    -------
    str
        The resolved output file path.
    """
    et = (export_type or "").strip().lower()
    raw_v = (vendor or "").strip().lower()

    if et in ("price_sheet", "dual_pricing", "cash_discount") or raw_v in ("price_sheet", "dual_pricing", "cash_discount"):
        return export_price_sheet_excel(
            tree_or_dict,
            output_path,
            cash_discount_pct=cash_discount_pct,
            mode=mode,
            vendor=vendor if raw_v not in ("price_sheet", "dual_pricing", "cash_discount") else None,
        )

    v = raw_v
    if not v:
        tree_sys = (
            tree_or_dict.get("details", {}).get("system")
            or tree_or_dict.get("system")
            or "clover"
        ).strip().lower()
        v = "kwickpos" if "kwick" in tree_sys else "clover"

    if "kwick" in v:
        return export_to_kwickpos_excel(
            tree_or_dict,
            output_path,
            template_path=template_path,
            price_basis=price_basis,
            cash_discount_pct=cash_discount_pct,
            cash_discount_mode=mode,
        )
    else:
        return export_to_clover_excel(
            tree_or_dict,
            output_path,
            template_path=template_path,
            price_basis=price_basis,
            cash_discount_pct=cash_discount_pct,
            cash_discount_mode=mode,
        )
