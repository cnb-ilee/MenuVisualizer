"""
tests/test_vendor_detector.py
==============================
Unit tests for parsers/vendor_detector.py.

Verifies:
1. Real workbook detection for Clover_POS_Export.xlsx (100% confidence Clover POS).
2. Real workbook detection for Kwick_POS_Export.xlsx (100% confidence KwickPOS).
3. Non-existent file handling returns 'unknown' with 0.0 confidence.
4. Sheet-only detection (synthetic test without specific column headers).
5. Column-only detection.
6. Unknown / ambiguous format fallback handling.
"""

import os
import sys
import unittest
import pandas as pd
from menu_visualizer.parsers.vendor_detector import detect_vendor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import CLOVER_TEST_MENU, KWICK_TEST_MENU


class TestVendorDetector(unittest.TestCase):
    """Test suite for POS vendor detection."""

    CLOVER_PATH = CLOVER_TEST_MENU
    KWICK_PATH = KWICK_TEST_MENU
    CLOVER_TEMPLATE = os.path.join("reference", "Clover_POS_Export.xlsx")
    KWICK_TEMPLATE = os.path.join("reference", "Kwick_POS_Export.xlsx")
    TEST_DIR = os.path.join("tests", "fixtures")

    def test_empty_templates_detected(self):
        """Verify the empty templates in reference/ are still recognized by their headers."""
        self.assertEqual(detect_vendor(self.CLOVER_TEMPLATE)["vendor"], "clover")
        self.assertEqual(detect_vendor(self.KWICK_TEMPLATE)["vendor"], "kwickpos")

    @classmethod
    def setUpClass(cls):
        os.makedirs(cls.TEST_DIR, exist_ok=True)

    def test_real_clover_export_detection(self):
        """Verify real Clover POS workbook is identified with high confidence."""
        if not os.path.exists(self.CLOVER_PATH):
            self.skipTest(f"{self.CLOVER_PATH} not found")

        result = detect_vendor(self.CLOVER_PATH)
        self.assertEqual(result["vendor"], "clover")
        self.assertEqual(result["display_name"], "Clover POS")
        self.assertGreaterEqual(result["confidence"], 0.90)
        self.assertGreater(result["clover_score"], result["kwick_score"])
        self.assertTrue(any("clover id" in s for s in result["matched_signatures"]))

    def test_real_kwickpos_export_detection(self):
        """Verify real KwickPOS workbook is identified with high confidence."""
        if not os.path.exists(self.KWICK_PATH):
            self.skipTest(f"{self.KWICK_PATH} not found")

        result = detect_vendor(self.KWICK_PATH)
        self.assertEqual(result["vendor"], "kwickpos")
        self.assertEqual(result["display_name"], "KwickPOS")
        self.assertGreaterEqual(result["confidence"], 0.90)
        self.assertGreater(result["kwick_score"], result["clover_score"])
        self.assertTrue(any("kwickpos-id" in s for s in result["matched_signatures"]))

    def test_nonexistent_file(self):
        """Verify non-existent file returns unknown gracefully without throwing."""
        result = detect_vendor("non_existent_file_xyz123.xlsx")
        self.assertEqual(result["vendor"], "unknown")
        self.assertEqual(result["confidence"], 0.0)
        self.assertIn("does not exist", result["message"])

    def test_synthetic_clover_minimal_workbook(self):
        """Verify detection works on a synthetic minimal Clover workbook."""
        temp_file = os.path.join(self.TEST_DIR, "synthetic_clover.xlsx")
        try:
            with pd.ExcelWriter(temp_file, engine="openpyxl") as writer:
                pd.DataFrame({"Clover ID": ["ABC"], "Name": ["Coffee"], "Price": [3.0]}).to_excel(
                    writer, sheet_name="Items", index=False
                )
                pd.DataFrame({"Modifier Group ID": [1], "Modifier": ["Milk"]}).to_excel(
                    writer, sheet_name="Modifier Groups", index=False
                )
                pd.DataFrame({"Tax Rate ID": [1]}).to_excel(
                    writer, sheet_name="Tax Rates", index=False
                )

            res = detect_vendor(temp_file)
            self.assertEqual(res["vendor"], "clover")
            self.assertGreaterEqual(res["confidence"], 0.80)
        finally:
            if os.path.exists(temp_file):
                os.remove(temp_file)

    def test_synthetic_kwickpos_minimal_workbook(self):
        """Verify detection works on a synthetic minimal KwickPOS workbook."""
        temp_file = os.path.join(self.TEST_DIR, "synthetic_kwick.xlsx")
        try:
            with pd.ExcelWriter(temp_file, engine="openpyxl") as writer:
                pd.DataFrame({"Category Name": ["Entrees"]}).to_excel(
                    writer, sheet_name="Category", index=False
                )
                pd.DataFrame({"KwickPOS-ID": [101], "Item Name": ["Roll"], "Item Alt Name": ["김밥"]}).to_excel(
                    writer, sheet_name="Items", index=False
                )
                pd.DataFrame({"Group Name": ["Sauces"]}).to_excel(
                    writer, sheet_name="Global Modifiers", index=False
                )

            res = detect_vendor(temp_file)
            self.assertEqual(res["vendor"], "kwickpos")
            self.assertGreaterEqual(res["confidence"], 0.80)
        finally:
            if os.path.exists(temp_file):
                os.remove(temp_file)

    def test_unknown_generic_workbook(self):
        """Verify an arbitrary non-POS workbook is flagged as unknown."""
        temp_file = os.path.join(self.TEST_DIR, "unknown_data.xlsx")
        try:
            with pd.ExcelWriter(temp_file, engine="openpyxl") as writer:
                pd.DataFrame({"Employee ID": [1, 2], "Salary": [50000, 60000]}).to_excel(
                    writer, sheet_name="Payroll", index=False
                )

            res = detect_vendor(temp_file)
            self.assertEqual(res["vendor"], "unknown")
            self.assertEqual(res["confidence"], 0.0)
            self.assertIn("Could not identify POS format", res["message"])
        finally:
            if os.path.exists(temp_file):
                os.remove(temp_file)


def run() -> bool:
    """Run all vendor detector unit tests and return True if all passed."""
    print("=" * 60)
    print("VENDOR DETECTOR — Test Suite")
    print("=" * 60)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(TestVendorDetector)
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    return result.wasSuccessful()


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
