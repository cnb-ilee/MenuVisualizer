"""
tests/fixture_menus.py
======================
Paths and expected results for the made-up test menus in tests/fixtures/.

The workbooks are built from the empty templates in reference/ by
tests/fixtures/build_test_menus.py, which also writes expected_counts.json.
They contain invented data only, so they are safe to commit and share.
"""

import json
import os

FIXTURES_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")

CLOVER_TEST_MENU = os.path.join(FIXTURES_DIR, "Clover_Test_Menu.xlsx")
KWICK_TEST_MENU = os.path.join(FIXTURES_DIR, "Kwick_Test_Menu.xlsx")

with open(os.path.join(FIXTURES_DIR, "expected_counts.json"), encoding="utf-8") as _f:
    EXPECTED = json.load(_f)

CLOVER_EXPECTED = EXPECTED["clover"]
KWICK_EXPECTED = EXPECTED["kwickpos"]
