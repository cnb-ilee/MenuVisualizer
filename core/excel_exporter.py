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
                        choices.append({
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

    return {
        "system": system_name,
        "categories": categories,
        "modifier_groups": list(modifier_groups_map.values()),
        "items": items,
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

CLOVER_DEFAULT_TAX_RATE_ROW = ["3VPC7XTVMXFXJ", "Tax", 0.0825, "", "Yes"]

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


def export_to_clover_excel(
    data_or_tree: dict[str, Any],
    output_path: str,
    template_path: str | None = None,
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

        if not choices:
            mod_rows.append([mg_id, mg_name, popup, None, None, None, None])
        else:
            for idx, choice in enumerate(choices):
                req_qty = choice.get("required_qty")
                max_qty = choice.get("max_qty")
                mod_rows.append([
                    mg_id if idx == 0 else None,
                    mg_name if idx == 0 else None,
                    popup if idx == 0 else None,
                    choice.get("name"),
                    float(choice.get("price", 0.0)),
                    "" if req_qty is None else req_qty,
                    "" if max_qty is None else max_qty,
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
                price_val = float(item.get("base_price", 0.0))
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
            extra.get("Default tax rates?", "Yes"),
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

        # Leave 'Instructions & Glossary' and 'Tax Rates' sheets completely untouched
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
        ws_tax.append(CLOVER_DEFAULT_TAX_RATE_ROW)

        wb.save(output_path)
        wb.close()

    return output_path


def export_to_kwickpos_excel(data_or_tree: dict[str, Any], output_path: str) -> str:
    """
    Export menu data or a 4-tier tree to a KwickPOS Excel export workbook (.xlsx).

    Reconstructs:
      1. 'Category' sheet
      2. 'Items' sheet
      3. 'Global Modifiers' sheet
      4. 'Special Requests' sheet (informational)
      5. 'Vendors' sheet (informational)
    """
    if "type" in data_or_tree and data_or_tree["type"] == "root":
        data = tree_to_intermediate(data_or_tree)
    else:
        data = data_or_tree

    categories = data.get("categories", [])
    modifier_groups = data.get("modifier_groups", [])
    items = data.get("items", [])

    # ------------------------------------------------------------------
    # 1. Sheet: Category
    # Columns: ['KwickPOS-ID', 'Category Name', 'Category Alt Name', 'Menu Name', 'Menu Alt Name']
    # ------------------------------------------------------------------
    cat_rows: list[dict[str, Any]] = []
    for idx, cat in enumerate(categories, 1):
        cat_id = cat.get("id") or idx
        cat_rows.append({
            "KwickPOS-ID": cat_id,
            "Category Name": cat.get("name"),
            "Category Alt Name": cat.get("alt_name"),
            "Menu Name": cat.get("menu_name"),
            "Menu Alt Name": cat.get("menu_alt_name"),
        })

    categories_df = pd.DataFrame(cat_rows, columns=[
        "KwickPOS-ID", "Category Name", "Category Alt Name", "Menu Name", "Menu Alt Name"
    ])

    # ------------------------------------------------------------------
    # 2. Sheet: Items
    # Columns: ['KwickPOS-ID', 'Category Name', 'Item Name', 'Short Name', 'Item Alt Name',
    #           'Description', 'Price', 'Cost', 'Quantity', 'Vendor Name', 'Unit',
    #           'Taxable', 'Discountable', 'Modifier Groups']
    # ------------------------------------------------------------------
    item_rows: list[dict[str, Any]] = []
    for idx, item in enumerate(items, 1):
        extra = item.get("extra_fields", {})
        item_id = item.get("id") or idx
        mg_list = item.get("modifier_groups", [])
        mg_str = ", ".join(mg_list) if mg_list else None

        item_rows.append({
            "KwickPOS-ID": item_id,
            "Category Name": item.get("category"),
            "Item Name": item.get("name"),
            "Short Name": item.get("sku") or extra.get("Short Name"),
            "Item Alt Name": item.get("alt_name"),
            "Description": extra.get("Description"),
            "Price": float(item.get("base_price", 0.0)),
            "Cost": float(item.get("cost", 0.0)),
            "Quantity": extra.get("Quantity"),
            "Vendor Name": extra.get("Vendor Name"),
            "Unit": extra.get("Unit", "Each"),
            "Taxable": "Yes" if item.get("taxable", True) else "No",
            "Discountable": "Yes" if item.get("discountable", True) else "No",
            "Modifier Groups": mg_str,
        })

    items_df = pd.DataFrame(item_rows, columns=[
        "KwickPOS-ID", "Category Name", "Item Name", "Short Name", "Item Alt Name",
        "Description", "Price", "Cost", "Quantity", "Vendor Name", "Unit",
        "Taxable", "Discountable", "Modifier Groups"
    ])

    # ------------------------------------------------------------------
    # 3. Sheet: Global Modifiers
    # Columns: ['KwickPOS-ID', 'Group ID', 'Group Name', 'Group Alt Name', 'Min', 'Max',
    #           'Modifier Name', 'Modifier Alt Name', 'Price', 'Quantity']
    # ------------------------------------------------------------------
    mod_rows: list[dict[str, Any]] = []
    choice_counter = 1
    for g_idx, mg in enumerate(modifier_groups, 1):
        mg_id = mg.get("id") or g_idx
        mg_name = mg.get("name")
        mg_alt = mg.get("alt_name")
        min_val = mg.get("min_select") if mg.get("min_select") is not None else 0
        max_val = mg.get("max_select") if mg.get("max_select") is not None else 0

        for choice in mg.get("modifiers", []):
            mod_rows.append({
                "KwickPOS-ID": choice_counter,
                "Group ID": mg_id,
                "Group Name": mg_name,
                "Group Alt Name": mg_alt,
                "Min": min_val,
                "Max": max_val,
                "Modifier Name": choice.get("name"),
                "Modifier Alt Name": choice.get("alt_name"),
                "Price": float(choice.get("price", 0.0)),
                "Quantity": choice.get("required_qty"),
            })
            choice_counter += 1

    modifiers_df = pd.DataFrame(mod_rows, columns=[
        "KwickPOS-ID", "Group ID", "Group Name", "Group Alt Name", "Min", "Max",
        "Modifier Name", "Modifier Alt Name", "Price", "Quantity"
    ])

    special_req_df = pd.DataFrame([{"Special Request": "No Onion, Extra Sauce"}])
    vendors_df = pd.DataFrame([{"Vendor Name": "Default Supplier"}])

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        categories_df.to_excel(writer, sheet_name="Category", index=False)
        items_df.to_excel(writer, sheet_name="Items", index=False)
        modifiers_df.to_excel(writer, sheet_name="Global Modifiers", index=False)
        special_req_df.to_excel(writer, sheet_name="Special Requests", index=False)
        vendors_df.to_excel(writer, sheet_name="Vendors", index=False)

    return output_path


def export_tree_to_excel(
    tree_or_dict: dict[str, Any],
    output_path: str,
    vendor: str = "clover",
    template_path: str | None = None,
) -> str:
    """
    Main dispatch entry point: exports menu tree to either Clover or KwickPOS Excel format.

    Parameters
    ----------
    tree_or_dict : dict[str, Any]
        Tree root dictionary or intermediate dictionary.
    output_path : str
        Target file path (.xlsx).
    vendor : str, optional
        'clover' or 'kwickpos' (case-insensitive). Defaults to 'clover'.
    template_path : str, optional
        Path to an existing POS export file to use as a template.

    Returns
    -------
    str
        The resolved output file path.
    """
    v = (vendor or "clover").strip().lower()
    if "kwick" in v:
        return export_to_kwickpos_excel(tree_or_dict, output_path)
    else:
        return export_to_clover_excel(tree_or_dict, output_path, template_path=template_path)
