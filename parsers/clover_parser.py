"""
parsers/clover_parser.py
========================
Clover POS Excel export parser with dynamic sheet & column auto-detection.

Clover exports are multi-sheet workbooks containing:
  - Items         : One row per item, with continuation rows for multiple modifier groups.
  - Modifier Groups: Modifier options grouped by modifier group.
  - Categories    : Maps categories to item order.

Features:
  - Introspects actual workbook sheet names and column names using ColumnDetector.
  - Persists resolved mappings to configs/clover_column_map.json for review,
    manual overrides, and fast subsequent runs.
  - Passes unmatched columns through into details.extra_fields to prevent data loss.
  - Handles row-spanning (ffill) across continuation rows.
"""

from __future__ import annotations

import pandas as pd
from parsers.base_parser import BasePOSParser


class CloverParser(BasePOSParser):
    """Parser for Clover POS Excel exports with dynamic column detection."""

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

    def parse(self, file_path: str, force_detect: bool = False) -> dict:
        """
        Parse a Clover Excel export into the intermediate dictionary format.
        """
        try:
            excel_file = pd.ExcelFile(file_path)
            available_sheets = excel_file.sheet_names
        except Exception as exc:
            raise ValueError(f"Clover: failed to read Excel workbook — {exc}") from exc

        # Resolve sheets (from config or detector)
        config = None if force_detect else self.load_config("Clover")
        resolved_sheets = {}

        if config and "sheets" in config:
            # Validate configured sheets exist in this file
            if all(s in available_sheets for s in config["sheets"].values() if s):
                resolved_sheets = config["sheets"]

        if not resolved_sheets:
            sheet_map, _, sheet_warn = self.detect_sheets(available_sheets, self.SHEET_SPECS)
            resolved_sheets = sheet_map

        items_sheet = resolved_sheets.get("items") or "Items"
        mods_sheet = resolved_sheets.get("modifiers") or "Modifier Groups"
        cats_sheet = resolved_sheets.get("categories") or "Categories"

        try:
            items_df = pd.read_excel(file_path, sheet_name=items_sheet)
            mods_df = pd.read_excel(file_path, sheet_name=mods_sheet)
            cats_df = pd.read_excel(file_path, sheet_name=cats_sheet)
        except Exception as exc:
            raise ValueError(f"Clover: failed to read sheets ({items_sheet}, {mods_sheet}, {cats_sheet}) — {exc}") from exc

        # Resolve columns for each sheet
        items_cols, items_extra, items_warn = self.detect_columns(items_df.columns.tolist(), self.ITEMS_COL_SPECS)
        mods_cols, mods_extra, mods_warn = self.detect_columns(mods_df.columns.tolist(), self.MODIFIERS_COL_SPECS)
        cats_cols, cats_extra, cats_warn = self.detect_columns(cats_df.columns.tolist(), self.CATEGORIES_COL_SPECS)

        # Save configuration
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

        categories = self._parse_categories(cats_df, cats_cols)
        modifier_groups = self._parse_modifier_groups(mods_df, mods_cols)
        items = self._parse_items(items_df, items_cols, items_extra)

        return {
            "system": "Clover",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }

    # ------------------------------------------------------------------
    # Parsers with dynamic mapping
    # ------------------------------------------------------------------

    def _parse_categories(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict]:
        id_col = col_map.get("category_id") or "Category ID"
        name_col = col_map.get("category_name") or "Category Name"

        df[id_col] = df[id_col].ffill()
        df[name_col] = df[name_col].ffill()

        seen: set[str] = set()
        categories: list[dict] = []

        for _, row in df.iterrows():
            cat_name = self.safe_str(row.get(name_col))
            cat_id = self.safe_str(row.get(id_col))
            if not cat_name or cat_name in seen:
                continue
            seen.add(cat_name)
            categories.append({
                "id": cat_id,
                "name": cat_name,
                "alt_name": None,
            })

        return categories

    def _parse_modifier_groups(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict]:
        gid_col = col_map.get("group_id") or "Modifier Group ID"
        gname_col = col_map.get("group_name") or "Modifier Group Name"
        popup_col = col_map.get("auto_popup") or "Pop up Automatically?"
        mod_col = col_map.get("modifier_name") or "Modifier"
        price_col = col_map.get("price") or "Price"
        req_col = col_map.get("required_qty") or "Required Quantity"
        max_col = col_map.get("max_qty") or "Max Quantity"

        df[gid_col] = df[gid_col].ffill()
        df[gname_col] = df[gname_col].ffill()
        if popup_col in df.columns:
            df[popup_col] = df[popup_col].ffill()

        groups: dict[str, dict] = {}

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
                    "min_select": None,
                    "max_select": self._parse_max_qty(row.get(max_col)),
                    "modifiers": [],
                }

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
    ) -> list[dict]:
        id_col = col_map.get("id") or "Clover ID"
        name_col = col_map.get("name") or "Name"
        cat_col = col_map.get("category") or "Categories"
        alt_col = col_map.get("alt_name")
        price_col = col_map.get("price")
        cost_col = col_map.get("cost")
        sku_col = col_map.get("sku")
        hidden_col = col_map.get("hidden")
        printers_col = col_map.get("printers")
        mg_col = col_map.get("modifier_groups")

        df[id_col] = df[id_col].ffill()
        df[name_col] = df[name_col].ffill()
        if cat_col in df.columns:
            df[cat_col] = df[cat_col].ffill()

        # Forward-fill other non-modifier fields so group has consistent values
        for c in [alt_col, price_col, cost_col, sku_col, hidden_col, printers_col]:
            if c and c in df.columns:
                df[c] = df[c].ffill()

        # Also forward-fill extra columns
        for c in extra_cols:
            if c in df.columns:
                df[c] = df[c].ffill()

        items: list[dict] = []
        seen_ids: set[str] = set()

        for clover_id, group in df.groupby(id_col, sort=False):
            clover_id_str = self.safe_str(clover_id)
            if not clover_id_str or clover_id_str in seen_ids:
                continue
            seen_ids.add(clover_id_str)

            first = group.iloc[0]

            # Collect modifier group names across rows
            mod_group_names: list[str] = []
            if mg_col and mg_col in df.columns:
                for _, row in group.iterrows():
                    mg = self.safe_str(row.get(mg_col))
                    if mg and mg not in mod_group_names:
                        mod_group_names.append(mg)

            # Printers
            printer_str = self.safe_str(first.get(printers_col)) if printers_col else ""
            printers = [p.strip() for p in printer_str.split(",") if p.strip()] if printer_str else []

            # Extra fields from unmatched columns
            extra_fields = {}
            for col in extra_cols:
                val = first.get(col)
                if pd.notna(val):
                    extra_fields[col] = val

            item_dict = {
                "id": clover_id_str,
                "category": self.safe_str(first.get(cat_col), "Uncategorized") if cat_col else "Uncategorized",
                "name": self.safe_str(first.get(name_col), "Unnamed Item"),
                "alt_name": self.safe_str(first.get(alt_col)) if alt_col else None,
                "base_price": self.safe_float(first.get(price_col)) if price_col else 0.0,
                "cost": self.safe_float(first.get(cost_col)) if cost_col else 0.0,
                "sku": self.safe_str(first.get(sku_col)) if sku_col else "",
                "printers": printers,
                "hidden": self.safe_bool(first.get(hidden_col)) if hidden_col else False,
                "taxable": True,
                "discountable": True,
                "modifier_groups": mod_group_names,
            }
            if extra_fields:
                item_dict["extra_fields"] = extra_fields

            items.append(item_dict)

        return items

    @staticmethod
    def _parse_max_qty(value) -> int | None:
        try:
            v = int(float(value))
            return v if v > 0 else None
        except (TypeError, ValueError):
            return None
