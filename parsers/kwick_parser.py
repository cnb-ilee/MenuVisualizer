"""
parsers/kwick_parser.py
=======================
KwickPOS Excel export parser with dynamic sheet & column auto-detection.

KWICKPOS EXPORT CHARACTERISTICS:
--------------------------------
KwickPOS exports are multi-sheet Excel workbooks (`.xlsx`) containing:
  1. 'Category':
     List of categories with Korean and English bilingual names and menu assignments.
  2. 'Items':
     List of items with category name, base price, cost, quantity, and modifier group link.
     Unlike Clover, KwickPOS does NOT use row-spanning in the Items sheet. Each row is
     a standalone item record.
  3. 'Global Modifiers':
     Contains modifier choices linked to their parent group name. Each row is a modifier option.
     Important note on pricing: the 'Price' column represents the full item price when chosen
     as an option in a combo set, NOT an additional surcharge delta.

PARSING & CLEANING CHALLENGES:
------------------------------
1. Multi-Pass HTML Unescaping:
   Text fields often contain multiply-encoded HTML entities (e.g. `&amp;amp;` which decodes
   to `&amp;` on pass 1, then to `&` on pass 2). `clean_kwick_text()` applies `html.unescape()`
   in an iterative loop until the string stabilizes.
2. Bilingual Name Preservation:
   KwickPOS embeds both Korean and English in the primary name (e.g. '세트 Set').
   We keep the complete combined string in `name`, and place the Korean-only portion
   from the 'Item Alt Name' column into `alt_name`.
3. Dynamic Detection:
   Uses `ColumnDetector` to introspect sheets and headers, caching the result in
   `configs/kwickpos_column_map.json`.
"""

from __future__ import annotations

import html
import pandas as pd
from typing import Any
from parsers.base_parser import BasePOSParser


class KwickPOSParser(BasePOSParser):
    """
    Parser for KwickPOS Excel workbooks.

    Inherits from `BasePOSParser` and implements the `parse()` contract.
    """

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

    def parse(self, file_path: str, force_detect: bool = False) -> dict[str, Any]:
        """
        Parse a KwickPOS Excel export into the intermediate dictionary format.

        Workflow:
        ---------
        1. Open Excel workbook and inspect available sheet names.
        2. Resolve Category, Items, and Global Modifiers sheets dynamically.
        3. Load DataFrames for each sheet.
        4. Detect columns dynamically using keyword scoring.
        5. Save resolved mapping to `configs/kwickpos_column_map.json`.
        6. Clean all text through iterative HTML unescaping (`clean_kwick_text`).
        7. Extract categories, modifier groups, and items into the contract format.

        Parameters
        ----------
        file_path : str
            Path to the KwickPOS export `.xlsx` file.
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
            raise ValueError(f"KwickPOS: failed to read Excel workbook — {exc}") from exc

        # Check for saved configuration or run dynamic sheet detection
        config = None if force_detect else self.load_config("KwickPOS")
        resolved_sheets: dict[str, str | None] = {}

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

        # Dynamically resolve columns for each sheet
        cats_cols, cats_extra, cats_warn = self.detect_columns(cats_df.columns.tolist(), self.CATEGORIES_COL_SPECS)
        items_cols, items_extra, items_warn = self.detect_columns(items_df.columns.tolist(), self.ITEMS_COL_SPECS)
        mods_cols, mods_extra, mods_warn = self.detect_columns(mods_df.columns.tolist(), self.MODIFIERS_COL_SPECS)

        # Cache resolved mapping to configs/kwickpos_column_map.json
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

        # Process each sheet into standardized structures
        categories = self._parse_categories(cats_df, cats_cols)
        modifier_groups = self._parse_modifier_groups(mods_df, mods_cols)
        known_mg_names = {
            g["name"].strip() for g in modifier_groups if g.get("name")
        }
        items = self._parse_items(items_df, items_cols, items_extra, known_modifier_groups=known_mg_names)

        return {
            "system": "KwickPOS",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }

    # ------------------------------------------------------------------
    # Text Normalization & Multi-Pass HTML Unescape
    # ------------------------------------------------------------------

    @staticmethod
    def clean_kwick_text(value: Any) -> str:
        """
        Thoroughly clean and normalize a raw KwickPOS string field.

        Cleaning Procedure:
        -------------------
        1. Convert value to string and strip surrounding whitespaces and newlines.
        2. Execute `html.unescape()` in a loop (up to 5 passes) until the string
           stops changing. This handles nested entities like `&amp;amp;` -> `&`.
        3. Strip whitespace again after decoding.
        4. Return empty string `""` for nulls, None, or NaNs.

        Parameters
        ----------
        value : Any
            Raw cell value from pandas.

        Returns
        -------
        str
            Sanitized, decoded string.
        """
        import math
        if value is None:
            return ""
        if isinstance(value, float) and math.isnan(value):
            return ""

        text = str(value).strip().strip("\n").strip("\r")

        # Iteratively unescape until no more HTML entities exist
        for _ in range(5):
            decoded = html.unescape(text)
            if decoded == text:
                break
            text = decoded

        return text.strip()

    # ------------------------------------------------------------------
    # Sheet Parsers
    # ------------------------------------------------------------------

    def _parse_categories(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict[str, Any]]:
        """
        Extract categories from the Category sheet.

        Columns: KwickPOS-ID | Category Name | Category Alt Name | Menu Name | Menu Alt Name
        """
        id_col = col_map.get("id") or "KwickPOS-ID"
        name_col = col_map.get("name") or "Category Name"
        alt_col = col_map.get("alt_name")
        menu_col = col_map.get("menu_name")

        categories: list[dict[str, Any]] = []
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

    def _parse_modifier_groups(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict[str, Any]]:
        """
        Extract modifier groups and their modifier choices from Global Modifiers sheet.

        In KwickPOS, rows are NOT row-spanned. Each row is a modifier option linked
        to the Group ID / Group Name on that same row.
        """
        id_col = col_map.get("id") or "KwickPOS-ID"
        gid_col = col_map.get("group_id") or "Group ID"
        gname_col = col_map.get("group_name") or "Group Name"
        galt_col = col_map.get("group_alt_name")
        min_col = col_map.get("min")
        max_col = col_map.get("max")
        mod_col = col_map.get("modifier_name") or "Modifier Name"
        mod_alt_col = col_map.get("modifier_alt_name")
        price_col = col_map.get("price")
        qty_col = col_map.get("quantity")

        groups: dict[str, dict[str, Any]] = {}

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
                    "auto_popup": False,  # KwickPOS does not export auto-popup flag
                    "min_select": min_sel,
                    "max_select": max_sel if (max_sel and max_sel > 0) else None,
                    "modifiers": [],
                }

            mod_name = self.clean_kwick_text(row.get(mod_col))
            if mod_name:
                mod_alt = self.clean_kwick_text(row.get(mod_alt_col)) if mod_alt_col else None
                choice_id = self._to_int_or_none(row.get(id_col)) if id_col in df.columns else None
                groups[group_name]["modifiers"].append({
                    "id": choice_id,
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
        known_modifier_groups: set[str] | None = None,
    ) -> list[dict[str, Any]]:
        """
        Extract items from the Items sheet.

        Each row represents a distinct menu item (or continuation row).
        The Modifier Groups column contains the modifier group(s) linked to this item.
        Multiple modifier groups are commonly delimited by semicolons (';'), commas (','),
        or newlines ('\\n').
        """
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

        known_mg_set = set(known_modifier_groups) if known_modifier_groups else set()
        known_mg_lower = {g.lower(): g for g in known_mg_set}

        items: list[dict[str, Any]] = []
        item_by_id: dict[str, dict[str, Any]] = {}

        for _, row in df.iterrows():
            item_name = self.clean_kwick_text(row.get(name_col))
            if not item_name:
                continue

            item_id = row.get(id_col)
            item_id_str = self.safe_str(item_id) if pd.notna(item_id) else item_name

            mg_raw = self.clean_kwick_text(row.get(mg_col)) if mg_col else ""
            modifier_groups: list[str] = []

            if mg_raw:
                if ";" in mg_raw:
                    raw_tokens = [t.strip() for t in mg_raw.split(";") if t.strip()]
                elif mg_raw in known_mg_set or mg_raw.lower() in known_mg_lower:
                    raw_tokens = [mg_raw]
                elif "\n" in mg_raw:
                    raw_tokens = [t.strip() for t in mg_raw.splitlines() if t.strip()]
                elif "," in mg_raw:
                    raw_tokens = [t.strip() for t in mg_raw.split(",") if t.strip()]
                else:
                    raw_tokens = [mg_raw]

                seen_mg: set[str] = set()
                for token in raw_tokens:
                    cleaned_token = self.clean_kwick_text(token)
                    if not cleaned_token:
                        continue
                    # Canonicalize casing if matched to known group
                    canonical_name = known_mg_lower.get(cleaned_token.lower(), cleaned_token)
                    if canonical_name not in seen_mg:
                        seen_mg.add(canonical_name)
                        modifier_groups.append(canonical_name)

            # If item_id is already seen and has a valid ID, merge modifier groups (handles continuation rows)
            if pd.notna(item_id) and str(item_id).strip() and item_id_str in item_by_id:
                existing_item = item_by_id[item_id_str]
                for mg in modifier_groups:
                    if mg not in existing_item["modifier_groups"]:
                        existing_item["modifier_groups"].append(mg)
                continue

            # Capture extra unmapped columns into extra_fields
            extra_fields: dict[str, Any] = {}
            for col in extra_cols:
                val = row.get(col)
                if pd.notna(val):
                    extra_fields[col] = val

            item_dict: dict[str, Any] = {
                "id": item_id_str,
                "category": self.clean_kwick_text(row.get(cat_col)) or "Uncategorized",
                "name": item_name,
                "alt_name": self.clean_kwick_text(row.get(alt_col)) if alt_col else None,
                "base_price": self.safe_float(row.get(price_col)) if price_col else 0.0,
                "cost": self.safe_float(row.get(cost_col)) if cost_col else 0.0,
                "sku": self.clean_kwick_text(row.get(sku_col)) if sku_col else "",
                "printers": [],  # KwickPOS does not export kitchen routing in this template
                "hidden": False,
                "taxable": self.safe_bool(row.get(tax_col), default=True) if tax_col else True,
                "discountable": self.safe_bool(row.get(disc_col), default=True) if disc_col else True,
                "modifier_groups": modifier_groups,
            }
            if extra_fields:
                item_dict["extra_fields"] = extra_fields

            items.append(item_dict)
            if pd.notna(item_id) and str(item_id).strip():
                item_by_id[item_id_str] = item_dict

        return items

    @staticmethod
    def _to_int_or_none(value: Any) -> int | None:
        """Parse numerical strings/floats safely into non-negative integers."""
        try:
            v = int(float(value))
            return v if v >= 0 else None
        except (TypeError, ValueError):
            return None
