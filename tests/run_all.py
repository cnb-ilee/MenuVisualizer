"""
tests/run_all.py
=================
Runs all test suites across Phase 1, Phase 2, and Phase 3.

HOW TO RUN:
    .venv\\Scripts\\python tests\\run_all.py

Exit code 0 = all tests passed.
Exit code 1 = one or more tests failed.
"""

import sys
import os

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))

from tests.test_schema            import run as run_schema
from tests.test_column_detector   import run as run_detector
from tests.test_vendor_detector   import run as run_vendor_detector
from tests.test_clover_parser     import run as run_clover
from tests.test_clover_sort_order import run as run_clover_sort
from tests.test_kwick_parser      import run as run_kwick
from tests.test_tree_converter    import run as run_tree
from tests.test_audit_engine      import run as run_audit
from tests.test_app               import run as run_app
from tests.test_excel_exporter    import run as run_excel_exporter
from tests.test_cleanup           import run as run_cleanup

SEP = "=" * 60


def main():
    print()
    print(SEP)
    print("  MENU VISUALIZER & AUDIT TOOL -- FULL TEST SUITE")
    print(SEP)
    print()

    suite_results = {}

    suite_results["Schema           (core/schema.py)"]              = run_schema()
    print()
    suite_results["Column Detector  (parsers/column_detector.py)"]  = run_detector()
    print()
    suite_results["Vendor Detector  (parsers/vendor_detector.py)"]  = run_vendor_detector()
    print()
    suite_results["Clover Parser    (parsers/clover_parser.py)"]    = run_clover()
    print()
    suite_results["Clover Sort Order(Categories sheet order)"]      = run_clover_sort()
    print()
    suite_results["KwickPOS Parser  (parsers/kwick_parser.py)"]     = run_kwick()
    print()
    suite_results["Tree Converter   (core/tree_converter.py)"]      = run_tree()
    print()
    suite_results["Audit Engine     (core/audit_engine.py)"]        = run_audit()
    print()
    suite_results["Excel Exporter   (core/excel_exporter.py)"]      = run_excel_exporter()
    print()
    suite_results["Flask Web App    (app/app.py)"]                  = run_app()
    print()
    suite_results["Cleanup Engine   (core/cleanup.py)"]              = run_cleanup()

    print()
    print(SEP)
    print("  OVERALL SUMMARY")
    print(SEP)
    all_passed = True
    for suite, passed in suite_results.items():
        status = "PASS" if passed else "FAIL"
        print(f"  [{status}]  {suite}")
        if not passed:
            all_passed = False
    print(SEP)
    if all_passed:
        print("  ALL SUITES PASSED -- System is healthy, hierarchical & UI operational!")
    else:
        print("  SOME SUITES FAILED -- review output above")
    print(SEP)
    print()

    sys.exit(0 if all_passed else 1)


if __name__ == "__main__":
    main()
