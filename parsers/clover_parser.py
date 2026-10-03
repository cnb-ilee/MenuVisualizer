"""
parsers/clover_parser.py
========================
Clover POS Excel export parser.

Clover exports are multi-sheet workbooks. The three relevant sheets are:
  - Items         : One row per item, but items with multiple modifier groups
                    span multiple rows (only the first row has Clover ID/Name/Price).
  - Modifier Groups: One row per modifier option; group header row contains the
                    group ID and name, subsequent rows contain only the modifier.
  - Categories    : Maps Category Name to item sort order.

Key parsing challenge — ROW SPANNING:
  Clover uses a "merged cell / continuation row" pattern in Excel that reads
  as NaN in pandas. We resolve this by forward-filling (ffill) the Clover ID
  and Name columns so every continuation row inherits the parent item's identity.

Output: intermediate dictionary matching core/schema.py contract.
"""

import pandas as pd

from parsers.base_parser import BasePOSParser


class CloverParser(BasePOSParser):
    """Parser for Clover POS Excel exports."""

    # ------------------------------------------------------------------
    # Sheet names (as they appear in the Clover workbook)
    # ------------------------------------------------------------------
    SHEET_ITEMS = "Items"
    SHEET_MODIFIERS = "Modifier Groups"
    SHEET_CATEGORIES = "Categories"

    def parse(self, file_path: str) -> dict:
        """
        Parse a Clover Excel export into the intermediate dictionary format.

        Parameters
        ----------
        file_path : Path to Clover_POS_Export.xlsx

        Returns
        -------
        dict with keys: system, categories, modifier_groups, items
        """
        try:
            items_df = pd.read_excel(file_path, sheet_name=self.SHEET_ITEMS)
            mods_df = pd.read_excel(file_path, sheet_name=self.SHEET_MODIFIERS)
            cats_df = pd.read_excel(file_path, sheet_name=self.SHEET_CATEGORIES)
        except Exception as exc:
            raise ValueError(f"Clover: failed to read Excel sheets — {exc}") from exc

        categories = self._parse_categories(cats_df)
        modifier_groups = self._parse_modifier_groups(mods_df)
        items = self._parse_items(items_df)

        return {
            "system": "Clover",
            "categories": categories,
            "modifier_groups": modifier_groups,
            "items": items,
        }

    # ------------------------------------------------------------------
    # Private helpers
    # ------------------------------------------------------------------

    def _parse_categories(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract unique categories from the Categories sheet.
        Columns: Category ID | Category Name | Subcategory Name | Item Sort Order
        Category rows span multiple rows (one per item in sort order).
        """
        # Forward-fill Category ID and Name so every row has its parent's values
        df["Category ID"] = df["Category ID"].ffill()
        df["Category Name"] = df["Category Name"].ffill()

        seen: set[str] = set()
        categories: list[dict] = []

        for _, row in df.iterrows():
            cat_name = self.safe_str(row.get("Category Name"))
            cat_id = self.safe_str(row.get("Category ID"))
            if not cat_name or cat_name in seen:
                continue
            seen.add(cat_name)
            categories.append({
                "id": cat_id,
                "name": cat_name,
                "alt_name": None,  # Clover has no alternate name field
            })

        return categories

    def _parse_modifier_groups(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract modifier groups and their modifiers.

        Columns: Modifier Group ID | Modifier Group Name | Pop up Automatically?
                 | Modifier | Price | Required Quantity | Max Quantity

        Row-spanning: Only the first row of each group has Modifier Group ID and Name.
        Forward-fill resolves this.
        """
        df["Modifier Group ID"] = df["Modifier Group ID"].ffill()
        df["Modifier Group Name"] = df["Modifier Group Name"].ffill()
        df["Pop up Automatically?"] = df["Pop up Automatically?"].ffill()

        groups: dict[str, dict] = {}  # keyed by group name

        for _, row in df.iterrows():
            group_id = self.safe_str(row.get("Modifier Group ID"))
            group_name = self.safe_str(row.get("Modifier Group Name"))
            if not group_name:
                continue

            if group_name not in groups:
                groups[group_name] = {
                    "id": group_id,
                    "name": group_name,
                    "alt_name": None,
                    "auto_popup": self.safe_bool(row.get("Pop up Automatically?")),
                    "min_select": None,
                    "max_select": self._parse_max_qty(row.get("Max Quantity")),
                    "modifiers": [],
                }

            modifier_name = self.safe_str(row.get("Modifier"))
            if modifier_name:
                required_qty_raw = row.get("Required Quantity")
                max_qty_raw = row.get("Max Quantity")
                groups[group_name]["modifiers"].append({
                    "name": modifier_name,
                    "alt_name": None,
                    "price": self.safe_float(row.get("Price")),
                    "required_qty": self._parse_max_qty(required_qty_raw),
                    "max_qty": self._parse_max_qty(max_qty_raw),
                })

        return list(groups.values())

    def _parse_items(self, df: pd.DataFrame) -> list[dict]:
        """
        Extract items and their modifier group associations.

        Columns include: Clover ID | Name | Alternate Name | Price | Cost |
                         SKU | Hidden? | Printer Labels | Modifier Groups | Categories

        Row-spanning: A single item with N modifier groups occupies N rows.
        Only row 1 has Clover ID, Name, Price, etc.
        Rows 2..N have only `Modifier Groups` filled.
        Forward-fill on Clover ID and Name propagates item identity to all rows.
        Then we group by Clover ID to collect all modifier group names per item.
        """
        # Forward-fill item identity columns
        id_col = "Clover ID"
        df[id_col] = df[id_col].ffill()
        df["Name"] = df["Name"].ffill()
        df["Categories"] = df["Categories"].ffill()

        # Forward-fill non-modifier fields so groupby has consistent values
        for col in ["Alternate Name", "Price", "Cost", "SKU", "Hidden?",
                    "Printer Labels", "Default tax rates?"]:
            if col in df.columns:
                df[col] = df[col].ffill()

        items: list[dict] = []
        seen_ids: set[str] = set()

        # Group rows by Clover ID to collect all modifier groups for each item
        for clover_id, group in df.groupby(id_col, sort=False):
            clover_id_str = self.safe_str(clover_id)
            if not clover_id_str or clover_id_str in seen_ids:
                continue
            seen_ids.add(clover_id_str)

            # Use the first row for scalar fields
            first = group.iloc[0]

            # Collect all modifier group names (may span multiple rows)
            mod_group_names: list[str] = []
            for _, row in group.iterrows():
                mg = self.safe_str(row.get("Modifier Groups"))
                if mg and mg not in mod_group_names:
                    mod_group_names.append(mg)

            # Parse printer labels (comma-separated string → list)
            printer_str = self.safe_str(first.get("Printer Labels"))
            printers = [p.strip() for p in printer_str.split(",") if p.strip()] \
                if printer_str else []

            items.append({
                "id": clover_id_str,
                "category": self.safe_str(first.get("Categories"), "Uncategorized"),
                "name": self.safe_str(first.get("Name"), "Unnamed Item"),
                "alt_name": self.safe_str(first.get("Alternate Name")) or None,
                "base_price": self.safe_float(first.get("Price")),
                "cost": self.safe_float(first.get("Cost")),
                "sku": self.safe_str(first.get("SKU")),
                "printers": printers,
                "hidden": self.safe_bool(first.get("Hidden?")),
                "taxable": True,  # Clover uses "Default tax rates?" not a simple bool
                "discountable": True,
                "modifier_groups": mod_group_names,
            })

        return items

    @staticmethod
    def _parse_max_qty(value) -> int | None:
        """Return int if value is a valid positive number, else None."""
        try:
            v = int(float(value))
            return v if v > 0 else None
        except (TypeError, ValueError):
            return None
