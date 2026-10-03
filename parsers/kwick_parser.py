"""
parsers/kwick_parser.py
=======================
KwickPOS Excel export parser.

KwickPOS exports are multi-sheet workbooks. The three relevant sheets are:
  - Category       : Category list with bilingual names and menu assignment.
  - Items          : Items with category, price, and modifier group references.
  - Global Modifiers: Modifier groups with their individual modifier options.

Key parsing challenges:

1. HTML ENTITIES — Modifier group names (and some item names) contain
   multiply-encoded HTML entities (e.g. `&amp;amp;` which decodes to `&`).
   The `clean_kwick_text()` utility runs html.unescape() in a loop until
   the string is stable, then strips surrounding whitespace.

2. BILINGUAL NAMES — Category and item names blend Korean and English in a
   single field (e.g. `세트 Set`, `5줄 세트 (5 Rolls Set)`).
   Strategy: store the full blended string in `name` and the Korean-only
   alt_name in the separate `alt_name` field (sourced from `Item Alt Name` /
   `Category Alt Name` columns). Do NOT attempt to split the blended name.

3. MODIFIER PRICES — In Global Modifiers, the `Price` column is the *full*
   price for that modifier option (i.e. "if you pick this item as a modifier
   option in a set, this is what it costs"), NOT a surcharge delta.

Output: intermediate dictionary matching core/schema.py contract.
"""

import html
import pandas as pd

from parsers.base_parser import BasePOSParser


class KwickPOSParser(BasePOSParser):
    """Parser for KwickPOS Excel exports."""

    # ------------------------------------------------------------------
    # Sheet names (as they appear in the KwickPOS workbook)
    # ------------------------------------------------------------------
    SHEET_CATEGORIES = "Category"
    SHEET_ITEMS = "Items"
    SHEET_MODIFIERS = "Global Modifiers"

    def parse(self, file_path: str) -> dict:
        """
        Parse a KwickPOS Excel export into the intermediate dictionary format.

        Parameters
        ----------
        file_path : Path to Kwick_POS_Export.xlsx

        Returns
        -------
        dict with keys: system, categories, modifier_groups, items
        """
        try:
            cats_df = pd.read_excel(file_path, sheet_name=self.SHEET_CATEGORIES)
            items_df = pd.read_excel(file_path, sheet_name=self.SHEET_ITEMS)
            mods_df = pd.read_excel(file_path, sheet_name=self.SHEET_MODIFIERS)
        except Exception as exc:
            raise ValueError(f"KwickPOS: failed to read Excel sheets — {exc}") from exc

        categories = self._parse_categories(cats_df)
        modifier_groups = self._parse_modifier_groups(mods_df)
        items = self._parse_items(items_df)

        return {
            "system": "KwickPOS",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    @staticmethod
    def clean_kwick_text(value) -> str:
        """
        Clean a raw KwickPOS string field.

        Steps applied in order:
          1. Convert to string and strip leading/trailing whitespace + newlines.
          2. Run html.unescape() repeatedly until the output is stable
             (handles double/triple-encoded entities like &amp;amp; → &amp; → &).
          3. Strip again after decoding.

        Returns an empty string for NaN/None inputs.
        """
        import math
        if value is None:
            return ""
        if isinstance(value, float) and math.isnan(value):
            return ""

        text = str(value).strip().strip("\n").strip("\r")

        # Iterative unescape until stable
        for _ in range(5):  # max 5 passes — enough for any realistic encoding depth
            decoded = html.unescape(text)
            if decoded == text:
                break
            text = decoded

        return text.strip()

    def _parse_categories(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract categories from the Category sheet.
        Columns: KwickPOS-ID | Category Name | Category Alt Name | Menu Name | Menu Alt Name
        """
        categories: list[dict] = []
        for _, row in df.iterrows():
            cat_id = row.get("KwickPOS-ID")
            cat_name = self.clean_kwick_text(row.get("Category Name"))
            cat_alt = self.clean_kwick_text(row.get("Category Alt Name")) or None
            menu_name = self.clean_kwick_text(row.get("Menu Name")) or None

            if not cat_name:
                continue

            categories.append({
                "id": self.safe_str(cat_id) if pd.notna(cat_id) else None,
                "name": cat_name,
                "alt_name": cat_alt,
                "menu_name": menu_name,  # extra KwickPOS field — passed through
            })

        return categories

    def _parse_modifier_groups(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract modifier groups and their modifiers from Global Modifiers sheet.

        Columns: KwickPOS-ID | Group ID | Group Name | Group Alt Name |
                 Min | Max | Modifier Name | Modifier Alt Name | Price | Quantity

        Rows are NOT row-spanned — every row is a complete modifier entry
        belonging to the Group Name / Group ID on that same row.
        Multiple rows sharing the same Group Name belong to the same group.
        """
        groups: dict[str, dict] = {}  # keyed by cleaned group name

        for _, row in df.iterrows():
            group_name = self.clean_kwick_text(row.get("Group Name"))
            if not group_name:
                continue

            if group_name not in groups:
                group_alt = self.clean_kwick_text(row.get("Group Alt Name")) or None
                min_sel = self._to_int_or_none(row.get("Min"))
                max_sel = self._to_int_or_none(row.get("Max"))

                groups[group_name] = {
                    "id": self.safe_str(row.get("Group ID")),
                    "name": group_name,
                    "alt_name": group_alt,
                    "auto_popup": False,  # KwickPOS doesn't export this flag
                    "min_select": min_sel,
                    "max_select": max_sel if (max_sel and max_sel > 0) else None,
                    "modifiers": [],
                }

            mod_name = self.clean_kwick_text(row.get("Modifier Name"))
            if mod_name:
                mod_alt = self.clean_kwick_text(row.get("Modifier Alt Name")) or None
                groups[group_name]["modifiers"].append({
                    "name": mod_name,
                    "alt_name": mod_alt,
                    # Price here is the full item price for this modifier option
                    "price": self.safe_float(row.get("Price")),
                    "required_qty": self._to_int_or_none(row.get("Quantity")),
                    "max_qty": None,
                })

        return list(groups.values())

    def _parse_items(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract items from the Items sheet.

        Columns: KwickPOS-ID | Category Name | Item Name | Short Name |
                 Item Alt Name | Description | Price | Cost | Quantity |
                 Vendor Name | Unit | Taxable | Discountable | Modifier Groups

        Each row is one item — no row-spanning in KwickPOS Items sheet.
        The Modifier Groups column may contain a single group name (string).
        """
        items: list[dict] = []

        for _, row in df.iterrows():
            item_id = row.get("KwickPOS-ID")
            item_name = self.clean_kwick_text(row.get("Item Name"))
            if not item_name:
                continue

            # Modifier Groups: single group name or NaN
            mg_raw = self.clean_kwick_text(row.get("Modifier Groups"))
            modifier_groups: list[str] = [mg_raw] if mg_raw else []

            items.append({
                "id": self.safe_str(item_id) if pd.notna(item_id) else item_name,
                "category": self.clean_kwick_text(row.get("Category Name")) or "Uncategorized",
                "name": item_name,
                "alt_name": self.clean_kwick_text(row.get("Item Alt Name")) or None,
                "base_price": self.safe_float(row.get("Price")),
                "cost": self.safe_float(row.get("Cost")),
                "sku": self.clean_kwick_text(row.get("Short Name")),
                # KwickPOS does not export printer routing
                "printers": [],
                "hidden": False,
                "taxable": self.safe_bool(row.get("Taxable"), default=True),
                "discountable": self.safe_bool(row.get("Discountable"), default=True),
                "modifier_groups": modifier_groups,
            })

        return items

    @staticmethod
    def _to_int_or_none(value) -> int | None:
        """Convert a value to int if valid and > 0, else None."""
        try:
            v = int(float(value))
            return v if v >= 0 else None
        except (TypeError, ValueError):
            return None
