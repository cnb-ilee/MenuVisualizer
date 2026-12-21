"""
parsers/clover_parser.py
========================
Clover POS Excel export parser with dynamic sheet & column auto-detection.

CLOVER EXPORT CHARACTERISTICS:
------------------------------
Clover exports are multi-sheet Excel workbooks (`.xlsx`) structured as follows:
  1. 'Items':
     One row per menu item. However, when an item has multiple modifier groups,
     Clover uses merged cells in Excel. In pandas, this reads as continuation rows
     where only the 'Modifier Groups' column is populated; 'Clover ID', 'Name',
     'Price', etc. are NaN. We resolve this by forward-filling (`ffill()`) the
     item identity down through all continuation rows.
  2. 'Modifier Groups':
     Lists modifier groups and their individual modifier options. Group headers
     occupy the first row, and subsequent modifier choices occupy continuation rows.
     Forward-fill is similarly used here to associate modifiers with their group.
  3. 'Categories':
     Maps category IDs and category names to item sort orders.

FUTURE-PROOFING FEATURES:
-------------------------
- Dynamic Introspection: Uses `ColumnDetector` to inspect real sheet names and
  column headers using keyword scoring instead of hardcoding exact string literals.
- Config Caching: Saves resolved mappings to `configs/clover_column_map.json`
  for fast subsequent loads and manual inspection.
- Zero Data Loss: Any unknown or newly added Clover columns (e.g. 'Tax Rates',
  'Variant Attribute', 'Price Type') are stored in `details.extra_fields`.
"""

from __future__ import annotations

import pandas as pd
from typing import Any
from menu_visualizer.parsers.base_parser import BasePOSParser


class CloverParser(BasePOSParser):
    """
    Parser for Clover POS Excel workbooks.

    Inherits from `BasePOSParser` and implements the `parse()` contract.
    """

    # ------------------------------------------------------------------
    # Semantic specifications for sheets and columns
    # ------------------------------------------------------------------
    SHEET_SPECS = {
        "items": {
            "keywords": ["items", "item", "products", "inventory"],
            "required": True,
        },
        "modifiers": {
            "keywords": ["modifier groups", "modifiers", "modifier", "options"],
            "required": True,
        },
        "categories": {
            "keywords": ["categories", "category", "departments"],
            "required": True,
        },
    }

    ITEMS_COL_SPECS = {
        "id": {
            "keywords": ["clover id", "item id", "product id", "id", "product code"],
            "required": True,
        },
        "name": {
            "keywords": ["name", "item name", "product name"],
            "anti_keywords": ["alt", "group", "modifier", "tax"],
            "required": True,
        },
        "alt_name": {
            "keywords": ["alternate name", "alt name", "secondary name"],
            "required": False,
        },
        "price": {
            "keywords": ["price", "base price"],
            "anti_keywords": ["type", "unit", "tax", "cost"],
            "required": True,
        },
        "cost": {
            "keywords": ["cost"],
            "required": False,
        },
        "sku": {
            "keywords": ["sku", "barcode", "upc"],
            "required": False,
        },
        "hidden": {
            "keywords": ["hidden", "hidden?", "is hidden"],
            "required": False,
        },
        "show_on_pos": {
            "keywords": ["show on pos", "show in pos", "show on register", "show in register", "visible on pos", "pos visible"],
            "required": False,
        },
        "printers": {
            "keywords": ["printer labels", "printers", "kitchen labels", "kds", "label"],
            "required": False,
        },
        "modifier_groups": {
            "keywords": ["modifier groups", "modifier group", "modifiers"],
            "required": False,
        },
        "category": {
            "keywords": ["categories", "category", "dept"],
            "required": False,
        },
    }

    MODIFIERS_COL_SPECS = {
        "group_id": {
            "keywords": ["modifier group id", "group id"],
            "required": True,
        },
        "group_name": {
            "keywords": ["modifier group name", "group name"],
            "required": True,
        },
        "auto_popup": {
            "keywords": ["pop up automatically", "pop up automatically?", "auto popup", "popup"],
            "required": False,
        },
        "modifier_name": {
            "keywords": ["modifier", "modifier name", "option name"],
            "anti_keywords": ["group", "id"],
            "required": True,
        },
        "price": {
            "keywords": ["price"],
            "required": False,
        },
        "required_qty": {
            "keywords": ["required quantity", "min quantity", "min"],
            "required": False,
        },
        "max_qty": {
            "keywords": ["max quantity", "maximum quantity", "max"],
            "required": False,
        },
    }

    CATEGORIES_COL_SPECS = {
        "category_id": {
            "keywords": ["category id", "id"],
            "required": True,
        },
        "category_name": {
            "keywords": ["category name", "name"],
            "anti_keywords": ["subcategory", "item"],
            "required": True,
        },
        "subcategory_name": {
            "keywords": ["subcategory name", "subcategory"],
            "required": False,
        },
        "item_sort_order": {
            "keywords": ["item sort order", "sort order", "item"],
            "required": False,
        },
    }

    def parse(self, file_path: str, force_detect: bool = False) -> dict[str, Any]:
        """
        Parse a Clover Excel export into the intermediate dictionary format.

        Workflow:
        ---------
        1. Open Excel workbook and read sheet names.
        2. Resolve sheet names dynamically or load from cached config.
        3. Load DataFrames for Items, Modifier Groups, and Categories sheets.
        4. Detect columns dynamically for each sheet.
        5. Save resolved mapping to `configs/clover_column_map.json`.
        6. Extract and forward-fill data across row-spanning boundaries.
        7. Group modifier groups by item and return standardized dictionary.

        Parameters
        ----------
        file_path : str
            Path to the Clover export `.xlsx` file.
        force_detect : bool, optional
            Whether to bypass cached config and re-detect columns (default False).

        Returns
        -------
        dict[str, Any]
            Intermediate dictionary conforming to `core/schema.py` contract.
        """
        try:
            excel_file = pd.ExcelFile(file_path)
            available_sheets = excel_file.sheet_names
        except Exception as exc:
            raise ValueError(f"Clover: failed to read Excel workbook — {exc}") from exc

        # Resolve sheets from config or run dynamic detection
        config = None if force_detect else self.load_config("Clover")
        resolved_sheets: dict[str, str | None] = {}

        if config and "sheets" in config:
            # Verify configured sheets exist in this specific workbook
            if all(s in available_sheets for s in config["sheets"].values() if s):
                resolved_sheets = config["sheets"]

        if not resolved_sheets:
            sheet_map, _, sheet_warn = self.detect_sheets(available_sheets, self.SHEET_SPECS)
            resolved_sheets = sheet_map

        items_sheet = resolved_sheets.get("items") or "Items"
        mods_sheet = resolved_sheets.get("modifiers") or "Modifier Groups"
        cats_sheet = resolved_sheets.get("categories") or "Categories"

        try:
            items_df = self.read_sheet(file_path, items_sheet)
            mods_df = self.read_sheet(file_path, mods_sheet)
            cats_df = self.read_sheet(file_path, cats_sheet)
        except Exception as exc:
            raise ValueError(f"Clover: failed to read sheets ({items_sheet}, {mods_sheet}, {cats_sheet}) — {exc}") from exc

        # Dynamically resolve column headers for each sheet
        items_cols, items_extra, items_warn = self.detect_columns(items_df.columns.tolist(), self.ITEMS_COL_SPECS)
        mods_cols, mods_extra, mods_warn = self.detect_columns(mods_df.columns.tolist(), self.MODIFIERS_COL_SPECS)
        cats_cols, cats_extra, cats_warn = self.detect_columns(cats_df.columns.tolist(), self.CATEGORIES_COL_SPECS)

        # Cache resolved mapping to configs/clover_column_map.json
        self.save_config("Clover", {
            "sheets": resolved_sheets,
            "columns": {
                "items": items_cols,
                "modifiers": mods_cols,
                "categories": cats_cols,
            },
            "unmatched_columns": {
                "items": items_extra,
                "modifiers": mods_extra,
                "categories": cats_extra,
            },
            "warnings": items_warn + mods_warn + cats_warn,
        })

        # Process each sheet into standardized structures
        categories = self._parse_categories(cats_df, cats_cols)
        modifier_groups = self._parse_modifier_groups(mods_df, mods_cols)
        items = self._parse_items(items_df, items_cols, items_extra)

        # Parse Tax Rates sheet if present
        tax_rates: list[dict[str, Any]] = []
        tax_sheet = next((s for s in available_sheets if "tax" in s.lower()), None)
        if tax_sheet:
            try:
                tax_df = self.read_sheet(file_path, tax_sheet)
                tax_rates = self._parse_tax_rates(tax_df)
            except Exception:
                pass

        result: dict[str, Any] = {
            "system": "Clover",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }
        if tax_rates:
            result["tax_rates"] = tax_rates

        return result

    def _parse_tax_rates(self, df: pd.DataFrame) -> list[dict[str, Any]]:
        """Parse rows from the Clover Tax Rates sheet."""
        tax_rates: list[dict[str, Any]] = []
        for _, row in df.iterrows():
            tid = self.safe_str(row.get("Tax Rate ID") if "Tax Rate ID" in df.columns else row.get("ID"))
            name = self.safe_str(row.get("Name"))
            rate = row.get("Tax Rate") if "Tax Rate" in df.columns else None
            amount = row.get("Tax Amount") if "Tax Amount" in df.columns else None
            default_val = self.safe_str(row.get("Default?")) if "Default?" in df.columns else ""
            if tid or name or pd.notna(rate) or pd.notna(amount):
                tax_rates.append({
                    "id": tid,
                    "name": name,
                    "rate": float(rate) if (pd.notna(rate) and rate != "") else None,
                    "amount": float(amount) if (pd.notna(amount) and amount != "") else None,
                    "default": default_val.strip().lower() in ("yes", "true", "1"),
                })
        return tax_rates

    # ------------------------------------------------------------------
    # Sheet Parsers with Forward-Fill (ffill) Logic
    # ------------------------------------------------------------------

    def _parse_categories(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict[str, Any]]:
        """
        Extract unique categories from the Categories sheet, including declared item sort order.

        Clover categories span multiple rows (one per sorted item).
        Forward-fill propagates Category ID and Category Name down all rows.
        The sequence of rows in 'Item Sort Order' defines the screen layout order on POS.
        """
        id_col = col_map.get("category_id") or "Category ID"
        name_col = col_map.get("category_name") or "Category Name"
        item_col = col_map.get("item_sort_order") or "Item Sort Order"

        # A row with a Category Name starts a new category; rows below it with a
        # blank name continue it. The ID is read from that first row only, so a new
        # category with a blank ID (as Clover's template asks for new entries) does
        # not inherit the previous category's ID.
        starts = df[name_col].map(lambda v: bool(self.safe_str(v))) if name_col in df.columns else pd.Series(False, index=df.index)
        block = starts.cumsum()

        categories: list[dict[str, Any]] = []
        by_key: dict[tuple[str, str], dict[str, Any]] = {}

        for block_no, group in df.groupby(block, sort=False):
            if block_no == 0:
                continue  # rows before the first category name
            first = group.iloc[0]
            cat_id_str = self.safe_str(first.get(id_col))
            cat_name_str = self.safe_str(first.get(name_col))

            key = (cat_id_str, cat_name_str)
            cat = by_key.get(key)
            if cat is None:
                cat = {
                    "id": cat_id_str,
                    "name": cat_name_str,
                    "alt_name": None,
                    "item_sort_order": [],
                }
                by_key[key] = cat
                categories.append(cat)

            if item_col in group.columns:
                for val in group[item_col]:
                    item_name = self.safe_str(val)
                    if item_name and item_name not in cat["item_sort_order"]:
                        cat["item_sort_order"].append(item_name)

        return categories

    def _parse_modifier_groups(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict[str, Any]]:
        """
        Extract modifier groups and their modifier choices from Modifier Groups sheet.

        Row-spanning pattern:
          Row 1: Group ID, Group Name, Pop up Automatically, First Modifier, Price
          Row 2..N: (Group ID and Name are blank/NaN), Next Modifier, Price
        Forward-fill on Group ID and Group Name resolves this.
        """
        gid_col = col_map.get("group_id") or "Modifier Group ID"
        gname_col = col_map.get("group_name") or "Modifier Group Name"
        popup_col = col_map.get("auto_popup") or "Pop up Automatically?"
        mod_col = col_map.get("modifier_name") or "Modifier"
        price_col = col_map.get("price") or "Price"
        req_col = col_map.get("required_qty") or "Required Quantity"
        max_col = col_map.get("max_qty") or "Max Quantity"

        # Only the name is carried down to continuation rows. The group ID is taken
        # from the group's first row, so a new group with a blank ID does not
        # inherit the ID of the group above it.
        df[gname_col] = df[gname_col].ffill()
        if popup_col in df.columns:
            df[popup_col] = df[popup_col].ffill()

        groups: dict[str, dict[str, Any]] = {}

        for _, row in df.iterrows():
            group_id = self.safe_str(row.get(gid_col))
            group_name = self.safe_str(row.get(gname_col))
            if not group_name:
                continue

            if group_name not in groups:
                auto_popup = self.safe_bool(row.get(popup_col)) if popup_col in df.columns else False
                groups[group_name] = {
                    "id": group_id,
                    "name": group_name,
                    "alt_name": None,
                    "auto_popup": auto_popup,
                    "min_select": self._parse_max_qty(row.get(req_col)),
                    "max_select": self._parse_max_qty(row.get(max_col)),
                    "modifiers": [],
                }
            else:
                if groups[group_name].get("min_select") is None:
                    groups[group_name]["min_select"] = self._parse_max_qty(row.get(req_col))
                if groups[group_name].get("max_select") is None:
                    groups[group_name]["max_select"] = self._parse_max_qty(row.get(max_col))

            modifier_name = self.safe_str(row.get(mod_col))
            if modifier_name:
                groups[group_name]["modifiers"].append({
                    "name": modifier_name,
                    "alt_name": None,
                    "price": self.safe_float(row.get(price_col)),
                    "required_qty": self._parse_max_qty(row.get(req_col)),
                    "max_qty": self._parse_max_qty(row.get(max_col)),
                })

        return list(groups.values())

    def _parse_items(
        self,
        df: pd.DataFrame,
        col_map: dict[str, str | None],
        extra_cols: list[str],
    ) -> list[dict[str, Any]]:
        """
        Extract items and associate all their modifier groups.

        Row-spanning pattern:
          An item with N modifier groups spans N rows in the Clover export.
          Row 1: ID, Name, Price, Cost, Categories, Modifier Group 1
          Row 2: (ID, Name, Price are NaN), Modifier Group 2
          Row 3: (ID, Name, Price are NaN), Modifier Group 3

        Resolution:
          1. Rows with no ID and no Name continue the item above; a row with a Name
             but a blank ID is a new item (not yet created in Clover).
          2. Group rows by item.
          3. Collect all unique non-empty Modifier Groups for that item.
          4. Split comma-separated Printer Labels into list.
          5. Collect all unmapped extra columns into `extra_fields`.
        """
        id_col = col_map.get("id") or "Clover ID"
        name_col = col_map.get("name") or "Name"
        cat_col = col_map.get("category") or "Categories"
        alt_col = col_map.get("alt_name")
        price_col = col_map.get("price")
        cost_col = col_map.get("cost")
        sku_col = col_map.get("sku")
        hidden_col = col_map.get("hidden")
        show_on_pos_col = col_map.get("show_on_pos")
        printers_col = col_map.get("printers")
        mg_col = col_map.get("modifier_groups")

        # Build a row-grouping key:
        #   - a row with a Clover ID belongs to that ID;
        #   - a row with a Name but no Clover ID is a NEW item (Clover's template says
        #     to leave Clover ID blank for new items), so it gets its own key;
        #   - a row with neither is a continuation row of the item above it.
        def _has(v: Any) -> bool:
            return bool(self.safe_str(v))

        has_id = df[id_col].map(_has)
        has_name = df[name_col].map(_has) if name_col in df.columns else pd.Series(False, index=df.index)
        item_key = df[id_col].map(self.safe_str).where(has_id)
        new_rows = ~has_id & has_name
        item_key[new_rows] = [f"__new_item_row_{i}" for i in df.index[new_rows]]
        item_key = item_key.ffill()

        items: list[dict[str, Any]] = []
        seen_keys: set[str] = set()

        for key, group in df.groupby(item_key, sort=False):
            if key in seen_keys:
                continue
            seen_keys.add(key)

            first = group.iloc[0]
            clover_id_str = self.safe_str(first.get(id_col))

            # Collect modifier group names across all continuation rows
            mod_group_names: list[str] = []
            if mg_col and mg_col in df.columns:
                for _, row in group.iterrows():
                    mg = self.safe_str(row.get(mg_col))
                    if mg and mg not in mod_group_names:
                        mod_group_names.append(mg)

            # Parse printer labels (comma-separated string e.g. "KDS, BAR" -> ['KDS', 'BAR'])
            printer_str = self.safe_str(first.get(printers_col)) if printers_col else ""
            printers = [p.strip() for p in printer_str.split(",") if p.strip()] if printer_str else []

            # Capture extra fields for zero data loss
            extra_fields: dict[str, Any] = {}
            for col in extra_cols:
                val = first.get(col)
                if pd.notna(val):
                    extra_fields[col] = val

            # Parse hidden / show_on_pos flags
            if show_on_pos_col and show_on_pos_col in first and pd.notna(first.get(show_on_pos_col)):
                show_on_pos = self.safe_bool(first.get(show_on_pos_col), default=True)
                hidden = not show_on_pos
            elif hidden_col and hidden_col in first and pd.notna(first.get(hidden_col)):
                hidden = self.safe_bool(first.get(hidden_col), default=False)
                show_on_pos = not hidden
            else:
                hidden = False
                show_on_pos = True

            item_dict: dict[str, Any] = {
                "id": clover_id_str,
                "category": self.safe_str(first.get(cat_col), "Uncategorized") if cat_col else "Uncategorized",
                "name": self.safe_str(first.get(name_col), "Unnamed Item"),
                "alt_name": self.safe_str(first.get(alt_col)) if alt_col else None,
                "base_price": self.safe_float(first.get(price_col)) if price_col else 0.0,
                "cost": self.safe_float(first.get(cost_col)) if cost_col else 0.0,
                "sku": self.safe_str(first.get(sku_col)) if sku_col else "",
                "printers": printers,
                "hidden": hidden,
                "show_on_pos": show_on_pos,
                "taxable": True,
                "discountable": True,
                "modifier_groups": mod_group_names,
            }
            if extra_fields:
                item_dict["extra_fields"] = extra_fields

            items.append(item_dict)

        return items

    @staticmethod
    def _parse_max_qty(value: Any) -> int | None:
        """Parse quantity strings/floats safely into positive integers."""
        try:
            v = int(float(value))
            return v if v > 0 else None
        except (TypeError, ValueError):
            return None
