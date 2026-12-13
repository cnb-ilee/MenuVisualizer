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
import math
import re
import pandas as pd
from typing import Any
from menu_visualizer.parsers.base_parser import BasePOSParser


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
        items = self._parse_items(items_df, items_cols, items_extra, known_modifier_groups=modifier_groups)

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

    @staticmethod
    def _clean_group_id(value: Any) -> str | None:
        """
        Safely normalize a Group ID value into a clean string.
        Handles ints, floats (1.0 -> '1'), strings, and NaNs/None.
        """
        if value is None:
            return None
        if isinstance(value, float) and math.isnan(value):
            return None
        s = str(value).strip()
        if not s:
            return None
        try:
            f = float(s)
            if f.is_integer():
                return str(int(f))
        except (ValueError, TypeError):
            pass
        return s

    def _parse_modifier_groups(self, df: pd.DataFrame, col_map: dict[str, str | None]) -> list[dict[str, Any]]:
        """
        Extract modifier groups and their modifier choices from Global Modifiers sheet.

        Handles:
        1. KwickPOS exports where Group Name is repeated on every row.
        2. KwickPOS exports where Group Name / metadata is only defined on the first row
           of the group and omitted (NaN) on subsequent option rows.
        3. Groups identifiable by Group ID, Group Name, or continuation order.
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

        groups: list[dict[str, Any]] = []
        groups_by_id: dict[str, dict[str, Any]] = {}
        groups_by_name: dict[str, dict[str, Any]] = {}
        active_group: dict[str, Any] | None = None

        for _, row in df.iterrows():
            gid_clean = self._clean_group_id(row.get(gid_col)) if gid_col in df.columns else None
            raw_gname = row.get(gname_col) if gname_col in df.columns else None
            gname_clean = self.clean_kwick_text(raw_gname) if pd.notna(raw_gname) else ""
            galt_clean = self.clean_kwick_text(row.get(galt_col)) if (galt_col and galt_col in df.columns and pd.notna(row.get(galt_col))) else ""
            min_sel = self._to_int_or_none(row.get(min_col)) if (min_col and min_col in df.columns) else None
            max_sel = self._to_int_or_none(row.get(max_col)) if (max_col and max_col in df.columns) else None
            mod_name = self.clean_kwick_text(row.get(mod_col)) if mod_col in df.columns else ""

            target_group: dict[str, Any] | None = None

            if gid_clean is not None:
                if gid_clean in groups_by_id:
                    target_group = groups_by_id[gid_clean]
                    # Update group name if it had a placeholder or empty name
                    if gname_clean:
                        if target_group["name"].lower().startswith("group ") and not gname_clean.lower().startswith("group "):
                            target_group["name"] = gname_clean
                            groups_by_name[gname_clean] = target_group
                        elif not target_group["name"]:
                            target_group["name"] = gname_clean
                            groups_by_name[gname_clean] = target_group
                    if galt_clean and not target_group.get("alt_name"):
                        target_group["alt_name"] = galt_clean
                    if min_sel is not None and target_group.get("min_select") is None:
                        target_group["min_select"] = min_sel
                    if max_sel is not None and target_group.get("max_select") is None:
                        target_group["max_select"] = max_sel if max_sel > 0 else None
                else:
                    group_name = gname_clean or f"Group {gid_clean}"
                    target_group = {
                        "id": gid_clean,
                        "name": group_name,
                        "alt_name": galt_clean or None,
                        "auto_popup": False,  # KwickPOS does not export auto-popup flag
                        "min_select": min_sel,
                        "max_select": max_sel if (max_sel and max_sel > 0) else None,
                        "modifiers": [],
                    }
                    groups.append(target_group)
                    groups_by_id[gid_clean] = target_group
                    if group_name:
                        groups_by_name[group_name] = target_group

                active_group = target_group

            elif gname_clean:
                if gname_clean in groups_by_name:
                    target_group = groups_by_name[gname_clean]
                else:
                    target_group = {
                        "id": None,
                        "name": gname_clean,
                        "alt_name": galt_clean or None,
                        "auto_popup": False,
                        "min_select": min_sel,
                        "max_select": max_sel if (max_sel and max_sel > 0) else None,
                        "modifiers": [],
                    }
                    groups.append(target_group)
                    groups_by_name[gname_clean] = target_group

                active_group = target_group

            elif active_group is not None:
                target_group = active_group

            else:
                continue

            # Append modifier choice to the target group if present
            if mod_name and target_group is not None:
                mod_alt = self.clean_kwick_text(row.get(mod_alt_col)) if (mod_alt_col and mod_alt_col in df.columns) else None
                choice_id = self._to_int_or_none(row.get(id_col)) if id_col in df.columns else None
                target_group["modifiers"].append({
                    "id": choice_id,
                    "name": mod_name,
                    "alt_name": mod_alt or None,
                    "price": self.safe_float(row.get(price_col)) if (price_col and price_col in df.columns) else 0.0,
                    "required_qty": self._to_int_or_none(row.get(qty_col)) if (qty_col and qty_col in df.columns) else None,
                    "max_qty": None,
                })

        return groups

    def _parse_items(
        self,
        df: pd.DataFrame,
        col_map: dict[str, str | None],
        extra_cols: list[str],
        known_modifier_groups: Any = None,
    ) -> list[dict[str, Any]]:
        """
        Extract items from the Items sheet.

        Each row represents a distinct menu item (or continuation row).
        The Modifier Groups column contains the modifier group(s) linked to this item.
        Multiple modifier groups are commonly delimited by semicolons (';'), commas (','),
        or newlines ('\\n').

        References like 'Group 1' or 'Group ID 1' are automatically resolved to the
        actual modifier group that has Group ID 1 (e.g. 'Chicken Style').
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

        name_lookup: dict[str, str] = {}
        id_to_name: dict[str, str] = {}
        group_alias_lookup: dict[str, str] = {}

        if known_modifier_groups:
            if isinstance(known_modifier_groups, (list, tuple)):
                for entry in known_modifier_groups:
                    if isinstance(entry, dict):
                        g_name = str(entry.get("name", "")).strip()
                        g_id = entry.get("id")
                        if g_name:
                            name_lookup[g_name.lower()] = g_name
                        if g_id is not None:
                            gid_clean = self._clean_group_id(g_id)
                            if gid_clean and g_name:
                                id_to_name[gid_clean] = g_name
                                group_alias_lookup[f"group {gid_clean}".lower()] = g_name
                                group_alias_lookup[f"group id {gid_clean}".lower()] = g_name
                                group_alias_lookup[f"group id: {gid_clean}".lower()] = g_name
                                group_alias_lookup[f"group#{gid_clean}".lower()] = g_name
                                group_alias_lookup[f"group #{gid_clean}".lower()] = g_name
                    elif isinstance(entry, str):
                        clean_str = entry.strip()
                        if clean_str:
                            name_lookup[clean_str.lower()] = clean_str
            elif isinstance(known_modifier_groups, (set, frozenset)):
                for name in known_modifier_groups:
                    if isinstance(name, str) and name.strip():
                        name_lookup[name.strip().lower()] = name.strip()
            elif isinstance(known_modifier_groups, dict):
                for k, v in known_modifier_groups.items():
                    if isinstance(v, str) and v.strip():
                        name_lookup[str(k).strip().lower()] = v.strip()

        def resolve_mg_token(token: str) -> str:
            cleaned = self.clean_kwick_text(token)
            if not cleaned:
                return ""
            cleaned_lower = cleaned.lower()

            # 1. Exact match on known group name (case-insensitive)
            if cleaned_lower in name_lookup:
                return name_lookup[cleaned_lower]

            # 2. Known alias (e.g. 'group 1', 'group id 1')
            if cleaned_lower in group_alias_lookup:
                return group_alias_lookup[cleaned_lower]

            # 3. Regex match for 'Group <id>', 'Group ID <id>', 'Group #<id>'
            m = re.match(r"^group\s*(?:id)?\s*[:#]?\s*(\d+)$", cleaned, re.IGNORECASE)
            if m:
                num = str(int(m.group(1)))
                if num in id_to_name:
                    return id_to_name[num]

            # 4. Pure numeric ID (e.g. '1')
            gid_clean = self._clean_group_id(cleaned)
            if gid_clean and gid_clean in id_to_name:
                return id_to_name[gid_clean]

            # 5. Fallback
            return cleaned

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
                elif mg_raw.lower() in name_lookup or mg_raw.lower() in group_alias_lookup:
                    raw_tokens = [mg_raw]
                elif "\n" in mg_raw:
                    raw_tokens = [t.strip() for t in mg_raw.splitlines() if t.strip()]
                elif "," in mg_raw:
                    raw_tokens = [t.strip() for t in mg_raw.split(",") if t.strip()]
                else:
                    raw_tokens = [mg_raw]

                seen_mg: set[str] = set()
                for token in raw_tokens:
                    resolved = resolve_mg_token(token)
                    if not resolved:
                        continue
                    if resolved not in seen_mg:
                        seen_mg.add(resolved)
                        modifier_groups.append(resolved)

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

            # Map KwickPOS Unit="Ask Price" to unified Price Type="Variable"
            unit_val = str(extra_fields.get("Unit", "") or "").strip().lower()
            if unit_val == "ask price":
                extra_fields["Price Type"] = "Variable"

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
