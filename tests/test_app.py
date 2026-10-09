"""
tests/test_app.py
=================
Tests for the Flask web application in app/app.py.

HOW TO RUN:
    .venv\\Scripts\\python tests\\test_app.py
"""

import json
import os
import sys
import warnings

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from app.app import app

PASS = "  [PASS]"
FAIL = "  [FAIL]"


def check(label: str, condition: bool, detail: str = ""):
    status = PASS if condition else FAIL
    msg = f"{status} {label}"
    if detail:
        msg += f"\n         {detail}"
    print(msg)
    return condition


def run():
    print("=" * 60)
    print("FLASK WEB APPLICATION — Test Suite")
    print("=" * 60)

    results = []
    client = app.test_client()

    # ── 1. Index Dashboard Route ──────────────────────────────────────
    print("\n-- Dashboard Route (GET /) --")
    res_index = client.get("/")
    results.append(check("GET / returns 200 OK", res_index.status_code == 200, f"got {res_index.status_code}"))
    html_text = res_index.data.decode("utf-8")
    results.append(check("HTML contains application title", "POS Menu Visualizer" in html_text))
    results.append(check("HTML contains pos-select dropdown", "id=\"pos-select\"" in html_text))
    results.append(check("HTML contains search input", "id=\"search-input\"" in html_text))
    results.append(check("HTML contains tree container", "id=\"tree-container\"" in html_text))
    results.append(check("HTML contains inspector pane", "id=\"inspector-content\"" in html_text))

    # ── 2. Systems List API ───────────────────────────────────────────
    print("\n-- Systems List API (GET /api/pos-systems) --")
    res_systems = client.get("/api/pos-systems")
    results.append(check("GET /api/pos-systems returns 200 OK", res_systems.status_code == 200))
    data_systems = json.loads(res_systems.data.decode("utf-8"))
    results.append(check("Response contains 'systems' array", "systems" in data_systems and isinstance(data_systems["systems"], list)))

    system_ids = [s["id"] for s in data_systems.get("systems", [])]
    results.append(check("Contains 'clover' system", "clover" in system_ids))
    results.append(check("Contains 'kwickpos' system", "kwickpos" in system_ids))

    # ── 3. Tree API: Clover ───────────────────────────────────────────
    print("\n-- Tree API: Clover (GET /api/tree/clover) --")
    res_clover = client.get("/api/tree/clover")
    results.append(check("GET /api/tree/clover returns 200 OK", res_clover.status_code == 200))
    clover_tree = json.loads(res_clover.data.decode("utf-8"))
    results.append(check("Clover tree has id == 'root'", clover_tree.get("id") == "root"))
    results.append(check("Clover tree has children (categories)", len(clover_tree.get("children", [])) >= 16))
    total_clover_items = sum(len(cat["children"]) for cat in clover_tree.get("children", []))
    results.append(check(f"Clover tree contains all 126 items (got {total_clover_items})", total_clover_items == 126))

    # ── 4. Tree API: KwickPOS ─────────────────────────────────────────
    print("\n-- Tree API: KwickPOS (GET /api/tree/kwickpos) --")
    res_kwick = client.get("/api/tree/kwickpos")
    results.append(check("GET /api/tree/kwickpos returns 200 OK", res_kwick.status_code == 200))
    kwick_tree = json.loads(res_kwick.data.decode("utf-8"))
    results.append(check("KwickPOS tree has id == 'root'", kwick_tree.get("id") == "root"))
    results.append(check("KwickPOS tree has children (categories)", len(kwick_tree.get("children", [])) >= 11))
    total_kwick_items = sum(len(cat["children"]) for cat in kwick_tree.get("children", []))
    results.append(check(f"KwickPOS tree contains all 54 items (got {total_kwick_items})", total_kwick_items == 54))
    results.append(check("KwickPOS tree contains audit_summary", "audit_summary" in kwick_tree.get("details", {})))
    priced_item = next(
        item for cat in kwick_tree.get("children", [])
        for item in cat.get("children", [])
        if item.get("details", {}).get("base_price", 0) > 0
    )
    results.append(check("KwickPOS priced items contain pricing_vectors", "pricing_vectors" in priced_item.get("details", {})))

    # ── 5. Tree API: Non-existent POS ─────────────────────────────────
    print("\n-- Tree API: Error Handling (GET /api/tree/invalid) --")
    res_invalid = client.get("/api/tree/unknown_pos_system")
    results.append(check("GET invalid system returns 404", res_invalid.status_code == 404))
    err_json = json.loads(res_invalid.data.decode("utf-8"))
    results.append(check("Response contains error message", "error" in err_json))

    # ── 6. Refresh Endpoint ───────────────────────────────────────────
    print("\n-- Refresh API (POST /api/refresh/kwickpos) --")
    res_refresh = client.post("/api/refresh/kwickpos")
    results.append(check("POST /api/refresh/kwickpos returns 200 OK", res_refresh.status_code == 200))
    refresh_data = json.loads(res_refresh.data.decode("utf-8"))
    results.append(check("Refresh response success == True", refresh_data.get("success") is True))
    results.append(check("Refresh response contains refreshed tree", "tree" in refresh_data and refresh_data["tree"]["id"] == "root"))

    # ── Summary ──────────────────────────────────────────────────────
    passed = sum(results)
    total = len(results)
    print()
    print("=" * 60)
    if passed == total:
        print(f"  ALL {total} TESTS PASSED ✓")
    else:
        print(f"  {passed}/{total} PASSED — {total - passed} FAILED ✗")
    print("=" * 60)

    return passed == total


if __name__ == "__main__":
    success = run()
    sys.exit(0 if success else 1)
