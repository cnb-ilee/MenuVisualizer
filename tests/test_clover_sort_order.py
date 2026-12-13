"""
tests/test_clover_sort_order.py
================================
Unit tests verifying that the POS Menu Visualizer tree structure preserves and enforces
the exact 'Item Sort Order' defined in the Clover 'Categories' export sheet.

WHAT THIS TESTS:
----------------
1. CloverParser extracts 'item_sort_order' for each category from the Categories sheet.
2. The converted 4-tier tree (convert_to_tree) orders category item children according
   to the declared Item Sort Order.
3. Specific verification on real Clover POS categories:
   - 'Basic Coffee': ['Americano', 'Cold Brew', 'Decaf', 'Espresso', 'Add Shot']
   - 'Latte': ['Café Latte', 'Cappuccino', 'Korean Mix Coffee', 'Extra Shot']
   - 'Slush', 'Smoothie', 'Tea', 'Taiyaki', etc.
4. Synthetic isolated test: verifies items provided out-of-order are sorted deterministically
   to match the category's declared item_sort_order.

HOW TO RUN:
-----------
  C:\\Users\\SALES\\OneDrive\\Documents\\MenuVisualizer\\.venv\\Scripts\\python.exe tests\\test_clover_sort_order.py
"""

from __future__ import annotations

import os
import sys
import unittest
import warnings

# Ensure project root is in path
sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.parsers.clover_parser import CloverParser
from menu_visualizer.core.tree_converter import convert_to_tree
import pandas as pd

CLOVER_PATH = os.path.join("reference", "Clover_POS_Export.xlsx")


class TestCloverSortOrder(unittest.TestCase):
    """Test suite verifying Clover item sort order enforcement."""

    @classmethod
    def setUpClass(cls):
        if not os.path.exists(CLOVER_PATH):
            raise unittest.SkipTest(f"{CLOVER_PATH} not found in workspace.")

        cls.parser = CloverParser()
        cls.pos_dict = cls.parser.parse(CLOVER_PATH, force_detect=True)
        cls.tree = convert_to_tree(cls.pos_dict, auto_export=False)

        # Also read raw Categories sheet to get ground-truth sort order
        df_cats = pd.read_excel(CLOVER_PATH, sheet_name="Categories")
        df_cats["Category Name"] = df_cats["Category Name"].ffill()
        cls.ground_truth_orders = {}
        for c_name, grp in df_cats.groupby("Category Name", sort=False):
            cls.ground_truth_orders[str(c_name).strip()] = [
                str(x).strip() for x in grp["Item Sort Order"].dropna().tolist()
            ]

    def test_parser_extracts_item_sort_order(self):
        """Verify CloverParser attaches item_sort_order list to parsed categories."""
        categories = self.pos_dict.get("categories", [])
        self.assertGreater(len(categories), 0)

        basic_coffee = next((c for c in categories if c["name"] == "Basic Coffee"), None)
        self.assertIsNotNone(basic_coffee, "Basic Coffee category must exist")
        self.assertIn("item_sort_order", basic_coffee)

        expected = ["Americano", "Cold Brew", "Decaf", "Espresso", "Add Shot"]
        self.assertEqual(basic_coffee["item_sort_order"], expected)

    def test_basic_coffee_tree_item_order(self):
        """Verify Basic Coffee items in tree match declared Categories sort order."""
        basic_coffee_node = next(
            (c for c in self.tree["children"] if c["name"] == "Basic Coffee"), None
        )
        self.assertIsNotNone(basic_coffee_node)

        item_names = [i["name"] for i in basic_coffee_node["children"]]
        expected_sequence = ["Americano", "Cold Brew", "Decaf", "Espresso", "Add Shot"]

        # Verify each expected item appears in the exact relative sequence
        indices = [item_names.index(name) for name in expected_sequence if name in item_names]
        self.assertEqual(len(indices), len(expected_sequence), "All 5 expected coffee items must be present")
        self.assertEqual(indices, sorted(indices), f"Items must be in order: {expected_sequence}, got: {item_names}")

        # The first 5 items should strictly be the 5 sorted items in order
        self.assertEqual(item_names[:5], expected_sequence)

    def test_latte_tree_item_order(self):
        """Verify Latte items in tree follow Categories sheet sort order."""
        latte_node = next(
            (c for c in self.tree["children"] if c["name"] == "Latte"), None
        )
        self.assertIsNotNone(latte_node)

        item_names = [i["name"] for i in latte_node["children"]]
        # In ground truth, Latte has 4 items
        expected = self.ground_truth_orders.get("Latte", [])
        self.assertGreaterEqual(len(expected), 4)

        # Check relative ordering of items
        indices = [item_names.index(name) for name in expected if name in item_names]
        self.assertEqual(indices, sorted(indices), f"Latte items must follow order {expected}, got {item_names}")

    def test_multiple_categories_relative_sort_orders(self):
        """Verify all populated categories preserve relative sort order from Categories sheet."""
        test_categories = ["Slush", "Smoothie", "Tea", "Taiyaki", "Croffle"]

        for cat_name in test_categories:
            with self.subTest(category=cat_name):
                expected_order = self.ground_truth_orders.get(cat_name, [])
                if not expected_order:
                    continue

                cat_node = next(
                    (c for c in self.tree["children"] if c["name"] == cat_name), None
                )
                self.assertIsNotNone(cat_node, f"Category '{cat_name}' must exist in tree")

                tree_item_names = [i["name"] for i in cat_node["children"]]

                # Find positions of expected items that exist in the category
                present_expected = [name for name in expected_order if name in tree_item_names]
                actual_indices = [tree_item_names.index(name) for name in present_expected]

                self.assertEqual(
                    actual_indices,
                    sorted(actual_indices),
                    f"Category '{cat_name}' items do not follow Item Sort Order.\nExpected: {present_expected}\nActual tree: {tree_item_names}",
                )

    def test_synthetic_reordering(self):
        """Verify tree converter re-sorts intentionally scrambled items to match item_sort_order."""
        scrambled_dict = {
            "system": "TestSort",
            "categories": [
                {
                    "id": "c1",
                    "name": "Breakfast",
                    "item_sort_order": ["Pancakes", "Waffles", "Eggs", "Toast"],
                }
            ],
            "modifier_groups": [],
            "items": [
                # Items inserted in reverse order
                {"id": "i4", "category": "Breakfast", "name": "Toast", "base_price": 2.0},
                {"id": "i3", "category": "Breakfast", "name": "Eggs", "base_price": 4.0},
                {"id": "i2", "category": "Breakfast", "name": "Waffles", "base_price": 7.0},
                {"id": "i1", "category": "Breakfast", "name": "Pancakes", "base_price": 8.0},
                # Extra unlisted item
                {"id": "i5", "category": "Breakfast", "name": "Coffee", "base_price": 3.0},
            ],
        }

        tree = convert_to_tree(scrambled_dict, auto_export=False)
        cat_node = tree["children"][0]
        result_names = [i["name"] for i in cat_node["children"]]

        # First 4 must be reordered according to item_sort_order, and unlisted item follows
        self.assertEqual(result_names, ["Pancakes", "Waffles", "Eggs", "Toast", "Coffee"])


def run() -> bool:
    """Run all Clover item sort order unit tests and return True if all passed."""
    print("=" * 60)
    print("CLOVER ITEM SORT ORDER — Test Suite")
    print("=" * 60)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(TestCloverSortOrder)
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    return result.wasSuccessful()


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
