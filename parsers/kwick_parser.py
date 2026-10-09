"""
parsers/kwick_parser.py
=======================
KwickPOS Excel export parser with dynamic sheet & column auto-detection.

KwickPOS exports are multi-sheet workbooks containing:
  - Category        : Category list with bilingual names and menu assignment.
  - Items           : Items with category, price, and modifier group references.
  - Global Modifiers: Modifier groups with their individual modifier options.

Features:
  - Introspects actual workbook sheet names and column names using ColumnDetector.
  - Persists resolved mappings to configs/kwick_column_map.json for review,
    manual overrides, and fast subsequent runs.
  - Passes unmatched columns through into details.extra_fields to prevent data loss.
  - Handles HTML entity unescaping (iterative) and bilingual Korean/English names.
"""

from __future__ import annotations

import html
import pandas as pd
from parsers.base_parser import BasePOSParser


class KwickPOSParser(BasePOSParser):
    """Parser for KwickPOS Excel exports with dynamic column detection."""

    # ------------------------------------------------------------------
    # Semantic specifications for sheets and columns
    # ------------------------------------------------------------------
    SHEET_SPECS = {
        "categories": {
            "keywords": ["category", "categories", "departments", "dept"],
            "required": True,
        },
        "items": {
            "keywords": ["items", "item", "products", "inventory"],
            "required": True,
        },
        "modifiers": {
            "keywords": ["global modifiers", "modifiers", "modifier", "options"],
            "required": True,
        },
    }

    CATEGORIES_COL_SPECS = {
        "id": {
            "keywords": ["kwickpos-id", "category id", "id"],
            "required": True,
        },
        "name": {
            "keywords": ["category name", "name"],
            "anti_keywords": ["alt", "menu"],
            "required": True,
        },
        "alt_name": {
            "keywords": ["category alt name", "alt name"],
            "required": False,
        },
        "menu_name": {
            "keywords": ["menu name"],
            "anti_keywords": ["alt"],
            "required": False,
        },
        "menu_alt_name": {
            "keywords": ["menu alt name"],
            "required": False,
        },
    }

    ITEMS_COL_SPECS = {
        "id": {
            "keywords": ["kwickpos-id", "item id", "id"],
            "required": True,
        },
        "category": {
            "keywords": ["category name", "category"],
            "required": True,
        },
        "name": {
            "keywords": ["item name", "name"],
            "anti_keywords": ["alt", "short", "category"],
            "required": True,
        },
        "alt_name": {
            "keywords": ["item alt name", "alt name"],
            "required": False,
        },
        "sku": {
            "keywords": ["short name", "sku", "code"],
            "required": False,
        },
        "description": {
            "keywords": ["description", "desc"],
            "required": False,
        },
        "price": {
            "keywords": ["price"],
            "anti_keywords": ["cost"],
            "required": True,
        },
        "cost": {
            "keywords": ["cost"],
            "required": False,
        },
        "quantity": {
            "keywords": ["quantity", "qty"],
            "required": False,
        },
        "taxable": {
            "keywords": ["taxable", "tax"],
            "required": False,
        },
        "discountable": {
            "keywords": ["discountable", "discount"],
            "required": False,
        },
        "modifier_groups": {
            "keywords": ["modifier groups", "modifiers"],
            "required": False,
        },
    }

    MODIFIERS_COL_SPECS = {
        "id": {
            "keywords": ["kwickpos-id", "id"],
            "anti_keywords": ["group"],
            "required": False,
        },
        "group_id": {
            "keywords": ["group id"],
            "required": True,
        },
        "group_name": {
            "keywords": ["group name"],
            "anti_keywords": ["alt"],
            "required": True,
        },
        "group_alt_name": {
            "keywords": ["group alt name"],
            "required": False,
        },
        "min": {
            "keywords": ["min", "minimum"],
            "required": False,
        },
        "max": {
            "keywords": ["max", "maximum"],
            "required": False,
        },
        "modifier_name": {
            "keywords": ["modifier name", "name"],
            "anti_keywords": ["group", "alt"],
            "required": True,
        },
        "modifier_alt_name": {
            "keywords": ["modifier alt name", "alt name"],
            "required": False,
        },
        "price": {
            "keywords": ["price"],
            "required": False,
        },
        "quantity": {
            "keywords": ["quantity", "qty"],
            "required": False,
        },
    }

    def parse(self, file_path: str, force_detect: bool = False) -> dict:
        """
        Parse a KwickPOS Excel export into the intermediate dictionary format.
        """
        try:
            excel_file = pd.ExcelFile(file_path)
            available_sheets = excel_file.sheet_names
        except Exception as exc:
            raise ValueError(f"KwickPOS: failed to read Excel workbook — {exc}") from exc

        # Resolve sheets (from config or detector)
        config = None if force_detect else self.load_config("KwickPOS")
        resolved_sheets = {}

        if config and "sheets" in config:
            if all(s in available_sheets for s in config["sheets"].values() if s):
                resolved_sheets = config["sheets"]

        if not resolved_sheets:
            sheet_map, _, sheet_warn = self.detect_sheets(available_sheets, self.SHEET_SPECS)
            resolved_sheets = sheet_map

        cats_sheet = resolved_sheets.get("categories") or "Category"
        items_sheet = resolved_sheets.get("items") or "Items"
        mods_sheet = resolved_sheets.get("modifiers") or "Global Modifiers"

        try:
            cats_df = pd.read_excel(file_path, sheet_name=cats_sheet)
            items_df = pd.read_excel(file_path, sheet_name=items_sheet)
            mods_df = pd.read_excel(file_path, sheet_name=mods_sheet)
        except Exception as exc:
            raise ValueError(f"KwickPOS: failed to read sheets ({cats_sheet}, {items_sheet}, {mods_sheet}) — {exc}") from exc

        # Resolve columns for each sheet
        cats_cols, cats_extra, cats_warn = self.detect_columns(cats_df.columns.tolist(), self.CATEGORIES_COL_SPECS)
        items_cols, items_extra, items_warn = self.detect_columns(items_df.columns.tolist(), self.ITEMS_COL_SPECS)
        mods_cols, mods_extra, mods_warn = self.detect_columns(mods_df.columns.tolist(), self.MODIFIERS_COL_SPECS)

        # Save configuration
        self.save_config("KwickPOS", {
            "sheets": resolved_sheets,
            "columns": {
                "categories": cats_cols,
                "items": items_cols,
                "modifiers": mods_cols,
            },
            "unmatched_columns": {
                "categories": cats_extra,
                "items": items_extra,
                "modifiers": mods_extra,
            },
            "warnings": cats_warn + items_warn + mods_warn,
        })

        categories = self._parse_categories(cats_df, cats_cols)
        modifier_groups = self._parse_modifier_groups(mods_df, mods_cols)
        items = self._parse_items(items_df, items_cols, items_extra)

        return {
            "system": "KwickPOS",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }

    # ------------------------------------------------------------------
    # String cleaning utility
    # ------------------------------------------------------------------

    @staticmethod
    def clean_kwick_text(value) -> str:
        """
        Clean a raw KwickPOS string field:
          1. Strip whitespace/newlines.
          2. Run html.unescape() repeatedly until stable.
          3. Strip again.
        """
        import math
        if value is None:
            return ""
        if isinstance(value, float) and math.isnan(value):
            return ""

        text = str(value).strip().strip("\n").strip("\r")

        for _ in range(5):
            decoded = html.unescape(text)
            if decoded == text:
                break
            text = decoded

        return text.strip()

    # ------------------------------------------------------------------
    # Parsers with dynamic mapping
    # ------------------------------------------------------------------

    def _parse_categories(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict]:
        id_col = col_map.get("id") or "KwickPOS-ID"
        name_col = col_map.get("name") or "Category Name"
        alt_col = col_map.get("alt_name")
        menu_col = col_map.get("menu_name")

        categories: list[dict] = []
        for _, row in df.iterrows():
            cat_name = self.clean_kwick_text(row.get(name_col))
            if not cat_name:
                continue

            cat_id = row.get(id_col)
            cat_alt = self.clean_kwick_text(row.get(alt_col)) if alt_col else None
            menu_name = self.clean_kwick_text(row.get(menu_col)) if menu_col else None

            categories.append({
                "id": self.safe_str(cat_id) if pd.notna(cat_id) else None,
                "name": cat_name,
                "alt_name": cat_alt or None,
                "menu_name": menu_name or None,
            })

        return categories

    def _parse_modifier_groups(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict]:
        gid_col = col_map.get("group_id") or "Group ID"
        gname_col = col_map.get("group_name") or "Group Name"
        galt_col = col_map.get("group_alt_name")
        min_col = col_map.get("min")
        max_col = col_map.get("max")
        mod_col = col_map.get("modifier_name") or "Modifier Name"
        mod_alt_col = col_map.get("modifier_alt_name")
        price_col = col_map.get("price")
        qty_col = col_map.get("quantity")

        groups: dict[str, dict] = {}

        for _, row in df.iterrows():
            group_name = self.clean_kwick_text(row.get(gname_col))
            if not group_name:
                continue

            if group_name not in groups:
                group_alt = self.clean_kwick_text(row.get(galt_col)) if galt_col else None
                min_sel = self._to_int_or_none(row.get(min_col)) if min_col else None
                max_sel = self._to_int_or_none(row.get(max_col)) if max_col else None

                groups[group_name] = {
                    "id": self.safe_str(row.get(gid_col)),
                    "name": group_name,
                    "alt_name": group_alt or None,
                    "auto_popup": False,
                    "min_select": min_sel,
                    "max_select": max_sel if (max_sel and max_sel > 0) else None,
                    "modifiers": [],
                }

            mod_name = self.clean_kwick_text(row.get(mod_col))
            if mod_name:
                mod_alt = self.clean_kwick_text(row.get(mod_alt_col)) if mod_alt_col else None
                groups[group_name]["modifiers"].append({
                    "name": mod_name,
                    "alt_name": mod_alt or None,
                    "price": self.safe_float(row.get(price_col)) if price_col else 0.0,
                    "required_qty": self._to_int_or_none(row.get(qty_col)) if qty_col else None,
                    "max_qty": None,
                })

        return list(groups.values())

    def _parse_items(
        self,
        df: pd.DataFrame,
        col_map: dict[str, str | None],
        extra_cols: list[str],
    ) -> list[dict]:
        id_col = col_map.get("id") or "KwickPOS-ID"
        cat_col = col_map.get("category") or "Category Name"
        name_col = col_map.get("name") or "Item Name"
        alt_col = col_map.get("alt_name")
        sku_col = col_map.get("sku")
        price_col = col_map.get("price")
        cost_col = col_map.get("cost")
        tax_col = col_map.get("taxable")
        disc_col = col_map.get("discountable")
        mg_col = col_map.get("modifier_groups")

        items: list[dict] = []

        for _, row in df.iterrows():
            item_name = self.clean_kwick_text(row.get(name_col))
            if not item_name:
                continue

            item_id = row.get(id_col)
            mg_raw = self.clean_kwick_text(row.get(mg_col)) if mg_col else ""
            modifier_groups = [mg_raw] if mg_raw else []

            # Extra fields from unmatched columns
            extra_fields = {}
            for col in extra_cols:
                val = row.get(col)
                if pd.notna(val):
                    extra_fields[col] = val

            item_dict = {
                "id": self.safe_str(item_id) if pd.notna(item_id) else item_name,
                "category": self.clean_kwick_text(row.get(cat_col)) or "Uncategorized",
                "name": item_name,
                "alt_name": self.clean_kwick_text(row.get(alt_col)) if alt_col else None,
                "base_price": self.safe_float(row.get(price_col)) if price_col else 0.0,
                "cost": self.safe_float(row.get(cost_col)) if cost_col else 0.0,
                "sku": self.clean_kwick_text(row.get(sku_col)) if sku_col else "",
                "printers": [],
                "hidden": False,
                "taxable": self.safe_bool(row.get(tax_col), default=True) if tax_col else True,
                "discountable": self.safe_bool(row.get(disc_col), default=True) if disc_col else True,
                "modifier_groups": modifier_groups,
            }
            if extra_fields:
                item_dict["extra_fields"] = extra_fields

            items.append(item_dict)

        return items

    @staticmethod
    def _to_int_or_none(value) -> int | None:
        try:
            v = int(float(value))
            return v if v >= 0 else None
        except (TypeError, ValueError):
            return None
