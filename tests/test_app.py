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
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "src"))
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

from menu_visualizer.app.app import app

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from fixture_menus import CLOVER_TEST_MENU, KWICK_TEST_MENU, CLOVER_EXPECTED, KWICK_EXPECTED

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
    results.append(check("HTML contains expand depth dropdown", "id=\"expand-depth-select\"" in html_text))
    results.append(check("HTML contains tree container", "id=\"tree-container\"" in html_text))
    results.append(check("HTML contains inspector pane", "id=\"inspector-content\"" in html_text))
    results.append(check("HTML contains collapse inspector button", "id=\"btn-collapse-inspector\"" in html_text))
    results.append(check("HTML contains show inspector button", "id=\"btn-show-inspector\"" in html_text))
    results.append(check("HTML contains cash discount toggle", "id=\"toggle-cash-discount\"" in html_text))
    results.append(check("HTML contains cash discount percentage input", "id=\"cash-discount-pct\"" in html_text))
    results.append(check("HTML contains cash discount divisor label", "id=\"cash-discount-divisor-label\"" in html_text))
    results.append(check("HTML contains cash discount stat pill", "id=\"stat-cash-discount-pill\"" in html_text))
    results.append(check("HTML has Original Price text in toggle", "Original Price" in html_text))
    results.append(check("HTML contains export purpose import radio", "id=\"purpose-radio-import\"" in html_text))
    results.append(check("HTML contains export purpose price sheet radio", "id=\"purpose-radio-prices\"" in html_text))
    results.append(check("HTML contains price basis original radio", "id=\"price-basis-radio-orig\"" in html_text))
    results.append(check("HTML contains price basis card radio", "id=\"price-basis-radio-card\"" in html_text))
    results.append(check("HTML price-basis-card-orig has active highlight class by default", "id=\"price-basis-card-orig\"" in html_text and "price-basis-card active" in html_text))
    results.append(check("HTML contains price sheet config container", "id=\"group-price-sheet-options\"" in html_text))
    results.append(check("HTML contains price sheet hint element", "id=\"price-sheet-hint\"" in html_text))
    results.append(check("HTML contains export discount percentage input", "id=\"export-discount-pct\"" in html_text))
    results.append(check("HTML contains export discount direction dropdown", "id=\"export-discount-mode\"" in html_text))
    results.append(check("HTML contains workspace resizer splitter", "id=\"workspace-resizer\"" in html_text))
    results.append(check("HTML contains hide no-show on POS toggle", "id=\"toggle-pos-only\"" in html_text))
    results.append(check("HTML contains online available only toggle", "id=\"toggle-online-only\"" in html_text))
    results.append(check("HTML contains issues severity pills", "id=\"issues-severity-pills\"" in html_text))
    results.append(check("HTML contains issues category dropdown", "id=\"issues-category-select\"" in html_text))
    results.append(check("HTML contains JK Restaurant export format radio", "id=\"format-radio-jk\"" in html_text))
    results.append(check("HTML contains JK Restaurant export format card", "id=\"format-card-jk\"" in html_text))

    # ── 2. Clean Mode vs Development/Testing Mode Check ────────────────
    print("\n-- Clean Production Mode Check (LOAD_SAMPLES=False) --")
    app.config["LOAD_SAMPLES"] = False
    res_clean_systems = client.get("/api/pos-systems")
    data_clean = json.loads(res_clean_systems.data.decode("utf-8"))
    clean_ids = [s["id"] for s in data_clean.get("systems", []) if s.get("is_sample", False)]
    results.append(check("Clean mode: sample systems NOT loaded on launch without flag", len(clean_ids) == 0, f"found sample ids: {clean_ids}"))

    res_clean_tree = client.get("/api/tree/clover")
    results.append(check("Clean mode: GET /api/tree/clover returns 404 when samples disabled", res_clean_tree.status_code == 404))

    # Re-enable samples for development/testing suite
    app.config["LOAD_SAMPLES"] = True

    # ── 2b. Systems List API in Development Mode ────────────────────────
    print("\n-- Systems List API (GET /api/pos-systems with samples enabled) --")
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
    results.append(check(f"Clover tree has {CLOVER_EXPECTED['categories']} categories", len(clover_tree.get("children", [])) == CLOVER_EXPECTED["categories"]))
    total_clover_items = sum(len(cat["children"]) for cat in clover_tree.get("children", []))
    results.append(check(f"Clover tree contains all {CLOVER_EXPECTED['items']} items (got {total_clover_items})", total_clover_items == CLOVER_EXPECTED["items"]))

    # ── 4. Tree API: KwickPOS ─────────────────────────────────────────
    print("\n-- Tree API: KwickPOS (GET /api/tree/kwickpos) --")
    res_kwick = client.get("/api/tree/kwickpos")
    results.append(check("GET /api/tree/kwickpos returns 200 OK", res_kwick.status_code == 200))
    kwick_tree = json.loads(res_kwick.data.decode("utf-8"))
    results.append(check("KwickPOS tree has id == 'root'", kwick_tree.get("id") == "root"))
    results.append(check(f"KwickPOS tree has {KWICK_EXPECTED['categories']} categories", len(kwick_tree.get("children", [])) == KWICK_EXPECTED["categories"]))
    total_kwick_items = sum(len(cat["children"]) for cat in kwick_tree.get("children", []))
    results.append(check(f"KwickPOS tree contains all {KWICK_EXPECTED['items']} items (got {total_kwick_items})", total_kwick_items == KWICK_EXPECTED["items"]))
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

    # ── 7. Dynamic File Upload & Vendor Detection ──────────────────────
    print("\n-- Dynamic File Upload API (POST /api/upload) --")
    # Empty upload
    res_empty_upload = client.post("/api/upload")
    results.append(check("POST /api/upload with no file returns 400", res_empty_upload.status_code == 400))

    # Invalid extension
    import io
    res_txt_upload = client.post(
        "/api/upload",
        data={"file": (io.BytesIO(b"not an excel file"), "test.txt")},
        content_type="multipart/form-data",
    )
    results.append(check("POST /api/upload with .txt file returns 400", res_txt_upload.status_code == 400))

    # Clover test menu upload
    clover_ref = CLOVER_TEST_MENU
    if os.path.exists(clover_ref):
        with open(clover_ref, "rb") as f:
            clover_bytes = f.read()
        res_upload_clover = client.post(
            "/api/upload",
            data={"file": (io.BytesIO(clover_bytes), "My_Uploaded_Clover.xlsx")},
            content_type="multipart/form-data",
        )
        results.append(check("Upload real Clover returns 200 OK", res_upload_clover.status_code == 200))
        clover_upload_data = json.loads(res_upload_clover.data.decode("utf-8"))
        results.append(check("Upload detects vendor as 'clover'", clover_upload_data.get("vendor") == "clover"))
        results.append(check("Upload returns display_name 'Clover POS'", clover_upload_data.get("vendor_name") == "Clover POS"))
        results.append(check("Upload returns valid tree with root ID", clover_upload_data.get("tree", {}).get("id") == "root"))

    # KwickPOS test menu upload
    kwick_ref = KWICK_TEST_MENU
    if os.path.exists(kwick_ref):
        with open(kwick_ref, "rb") as f:
            kwick_bytes = f.read()
        res_upload_kwick = client.post(
            "/api/upload",
            data={"file": (io.BytesIO(kwick_bytes), "My_Uploaded_KwickPOS.xlsx")},
            content_type="multipart/form-data",
        )
        results.append(check("Upload real KwickPOS returns 200 OK", res_upload_kwick.status_code == 200))
        kwick_upload_data = json.loads(res_upload_kwick.data.decode("utf-8"))
        results.append(check("Upload detects vendor as 'kwickpos'", kwick_upload_data.get("vendor") == "kwickpos"))
        results.append(check("Upload returns display_name 'KwickPOS'", kwick_upload_data.get("vendor_name") == "KwickPOS"))

    # JSON menu tree upload
    sample_json = {
        "id": "root",
        "name": "Test Restaurant Menu",
        "type": "root",
        "children": [
            {
                "id": "cat_1",
                "name": "Appetizers",
                "type": "category",
                "children": [
                    {
                        "id": "item_1",
                        "name": "Spring Rolls",
                        "type": "item",
                        "price": 6.50,
                        "children": []
                    }
                ]
            }
        ]
    }
    json_bytes = json.dumps(sample_json).encode("utf-8")
    res_upload_json = client.post(
        "/api/upload",
        data={"file": (io.BytesIO(json_bytes), "test_menu_tree.json")},
        content_type="multipart/form-data",
    )
    results.append(check("Upload JSON tree returns 200 OK", res_upload_json.status_code == 200))
    json_upload_data = json.loads(res_upload_json.data.decode("utf-8"))
    results.append(check("Upload detects vendor as 'json'", json_upload_data.get("vendor") == "json"))
    results.append(check("Upload returns valid tree with root ID", json_upload_data.get("tree", {}).get("id") == "root"))
    results.append(check("Upload returns system_id", bool(json_upload_data.get("system_id"))))

    # Invalid JSON upload (not a tree)
    bad_json_bytes = json.dumps({"invalid": "data"}).encode("utf-8")
    res_upload_bad_json = client.post(
        "/api/upload",
        data={"file": (io.BytesIO(bad_json_bytes), "bad_menu.json")},
        content_type="multipart/form-data",
    )
    results.append(check("Upload invalid JSON returns 400 Bad Request", res_upload_bad_json.status_code == 400))
    # ── 8. Excel Export API (GET & POST /api/export/excel) ───────────
    print("\n-- Excel Export API (/api/export/excel) --")
    # GET Clover Export
    res_exp_clover = client.get("/api/export/excel?system_id=clover&format=clover&filename=my_clover_export")
    results.append(check("GET /api/export/excel for Clover returns 200 OK", res_exp_clover.status_code == 200))
    results.append(check("Clover export sets content-disposition header", "attachment" in res_exp_clover.headers.get("Content-Disposition", "")))
    results.append(check("Clover export filename ends with .xlsx", "my_clover_export.xlsx" in res_exp_clover.headers.get("Content-Disposition", "")))
    results.append(check("Clover export binary length > 1000 bytes", len(res_exp_clover.data) > 1000))

    # POST KwickPOS Export
    res_exp_kwick = client.post(
        "/api/export/excel",
        json={"system_id": "kwickpos", "format": "kwickpos", "filename": "my_kwick_export.xlsx"},
    )
    results.append(check("POST /api/export/excel for KwickPOS returns 200 OK", res_exp_kwick.status_code == 200))
    results.append(check("KwickPOS export sets attachment with .xlsx", "my_kwick_export.xlsx" in res_exp_kwick.headers.get("Content-Disposition", "")))
    results.append(check("KwickPOS export binary length > 1000 bytes", len(res_exp_kwick.data) > 1000))

    # POST Dual Pricing Price Sheet Export
    res_exp_prices = client.post(
        "/api/export/excel",
        json={
            "system_id": "clover",
            "export_type": "price_sheet",
            "cash_discount_pct": 4.0,
            "cash_discount_mode": "multiply",
            "filename": "my_dual_price_sheet.xlsx",
        },
    )
    results.append(check("POST /api/export/excel for Dual Pricing Price Sheet returns 200 OK", res_exp_prices.status_code == 200))
    results.append(check("Price Sheet export sets attachment", "attachment" in res_exp_prices.headers.get("Content-Disposition", "")))
    results.append(check("Price Sheet export filename ends with .xlsx", "my_dual_price_sheet.xlsx" in res_exp_prices.headers.get("Content-Disposition", "")))
    results.append(check("Price Sheet export binary length > 1000 bytes", len(res_exp_prices.data) > 1000))

    import openpyxl
    wb_api = openpyxl.load_workbook(io.BytesIO(res_exp_prices.data))
    results.append(check("Exported workbook contains 'Price Sheet'", "Price Sheet" in wb_api.sheetnames))
    ws_api = wb_api["Price Sheet"]
    expected_cols = [
        "Category",
        "Item",
        "Modifier Group",
        "Choice",
        "Original Price",
        "Card Discount Price",
    ]
    actual_cols = [ws_api.cell(row=1, column=i).value for i in range(1, 7)]
    results.append(check("Price Sheet headers match required 6 columns", actual_cols == expected_cols))

    # POST Price Sheet Export with selected format = "kwickpos" on Clover tree
    res_exp_kwick_prices = client.post(
        "/api/export/excel",
        json={
            "system_id": "clover",
            "export_type": "price_sheet",
            "format": "kwickpos",
            "cash_discount_pct": 4.0,
            "cash_discount_mode": "multiply",
            "filename": "price_sheet_kwick_calc.xlsx",
        },
    )
    results.append(check("POST /api/export/excel for Price Sheet with KwickPOS format returns 200 OK", res_exp_kwick_prices.status_code == 200))
    wb_kwick_ps = openpyxl.load_workbook(io.BytesIO(res_exp_kwick_prices.data))
    ws_kwick_ps = wb_kwick_ps["Price Sheet"]
    kwick_calc_matched = False
    for r_idx in range(2, ws_kwick_ps.max_row + 1):
        o_val = ws_kwick_ps.cell(row=r_idx, column=5).value
        c_val = ws_kwick_ps.cell(row=r_idx, column=6).value
        if isinstance(o_val, (int, float)) and o_val > 0:
            kwick_calc_matched = (c_val == round(o_val * 1.04, 2))
            break
    results.append(check("Price Sheet with KwickPOS format calculates Card Price with 1.04 markup", kwick_calc_matched))

    # POST JK Restaurant CSV Export
    import csv as _csv
    res_exp_jk = client.post(
        "/api/export/excel",
        json={
            "system_id": "clover",
            "export_type": "pos_import",
            "format": "jk_restaurant",
            "filename": "jk_menu_export.csv",
        },
    )
    results.append(check("POST /api/export/excel for JK Restaurant returns 200 OK", res_exp_jk.status_code == 200))
    jk_disp = res_exp_jk.headers.get("Content-Disposition", "")
    results.append(check("JK Restaurant export sets attachment with .csv", "attachment" in jk_disp and ".csv" in jk_disp, jk_disp))
    results.append(check("JK Restaurant export Content-Type is text/csv", "text/csv" in (res_exp_jk.content_type or "")))
    jk_rows = list(_csv.reader(io.StringIO(res_exp_jk.data.decode("utf-8"))))
    results.append(check("JK Restaurant CSV header is Category, Item Name, Item Price", len(jk_rows) > 1 and jk_rows[0] == ["Category", "Item Name", "Item Price"], str(jk_rows[:2])))
    results.append(check("JK Restaurant CSV populates Category, Item Name, Item Price", len(jk_rows) > 1 and bool(jk_rows[1][0]) and bool(jk_rows[1][1]) and bool(jk_rows[1][2]), str(jk_rows[1])))
    results.append(check(f"JK Restaurant CSV contains {CLOVER_EXPECTED['items']} Clover items (no modifiers)", len(jk_rows) == CLOVER_EXPECTED["items"] + 1, f"got {len(jk_rows) - 1} items"))

    # ── 8. Static Assets & Client-Side JavaScript Integrity ───────────
    print("\n-- Client Static Assets & JavaScript Syntax Verification --")
    res_js = client.get("/static/js/tree.js")
    results.append(check("GET /static/js/tree.js returns 200 OK", res_js.status_code == 200, f"got {res_js.status_code}"))
    results.append(check("tree.js content-length > 5000 bytes", len(res_js.data) > 5000, f"got {len(res_js.data)} bytes"))

    res_css = client.get("/static/css/styles.css")
    results.append(check("GET /static/css/styles.css returns 200 OK", res_css.status_code == 200, f"got {res_css.status_code}"))

    # Node.js Syntax & Logic Verification
    import subprocess
    proc_check = subprocess.run(["node", "--check", "src/menu_visualizer/app/static/js/tree.js"], capture_output=True, text=True)
    results.append(check("tree.js passes Node.js syntax check (no SyntaxError)", proc_check.returncode == 0, proc_check.stderr.strip()))

    # Run in-depth node execution test
    node_test_code = """
const fs = require('fs');
const vm = require('vm');
const code = fs.readFileSync('src/menu_visualizer/app/static/js/tree.js', 'utf8');
const startIdx = code.indexOf('function auditTextGrammar(');
const endIdx = code.indexOf('function selectNode(');
const subCode = code.slice(startIdx, endIdx);
const sandbox = {
  state: { currentSystem: 'clover', treeData: { details: {} }, selectedNode: null },
  elements: { treeContainer: { querySelector: () => null }, inspectorContent: { querySelector: () => null } },
  escapeHtml: (s) => s,
  updateTreeNodeDOM: () => {},
  updateInspectorAuditBox: () => {},
  updateStatsBar: () => {},
  populateIssuesTab: () => {},
  showToast: () => {},
  console: console,
};
vm.createContext(sandbox);
vm.runInContext(subCode + '\\nglobalThis.exported = { auditTextGrammar, recheckNodeAudits, dismissWarningForNode, restoreIgnoredWarningsForNode };', sandbox);
const { auditTextGrammar, recheckNodeAudits, dismissWarningForNode, restoreIgnoredWarningsForNode } = sandbox.exported;
let warnings = [];
auditTextGrammar('Name', 'asdfghjk', (c, m) => warnings.push({c, m}));
if (!warnings.some(w => w.c === 'GRAMMAR_OR_SPELLING_WARNING')) process.exit(1);
const node = { id: 't1', type: 'item', name: '김치찌게', details: { printers: ['Kitchen'] } };
recheckNodeAudits(node);
if (node.details.audit_warnings.length !== 1) process.exit(2);
dismissWarningForNode(node, node.details.audit_warnings[0].code, node.details.audit_warnings[0].message);
if (node.details.dismissed_warnings.length !== 1 || node.details.audit_warnings.length !== 0) process.exit(3);
restoreIgnoredWarningsForNode(node);
if (node.details.audit_warnings.length !== 1 || node.details.dismissed_warnings.length !== 0) process.exit(4);
node.name = '김치찌개';
recheckNodeAudits(node);
if (node.details.audit_warnings.length !== 0) process.exit(5);
node.name = 'asdfghjk';
recheckNodeAudits(node);
if (node.details.audit_warnings.length < 1) process.exit(6);
process.exit(0);
"""
    proc_test = subprocess.run(["node", "-e", node_test_code], capture_output=True, text=True)
    results.append(check("tree.js audit logic (grammar, dismiss, restore, live recheck) passes in Node", proc_test.returncode == 0, proc_test.stderr.strip()))

    # Run Node execution test for export modal price basis & hint toggling
    node_export_test = """
const fs = require('fs');
const vm = require('vm');
const code = fs.readFileSync('src/menu_visualizer/app/static/js/tree.js', 'utf8');
const pStart = code.indexOf('function setExportPurpose(');
const pEnd = code.indexOf('async function doExportExcel(');
const exportCode = code.slice(pStart, pEnd);

function makeEl() {
  return {
    classList: {
      classes: new Set(),
      toggle(cls, val) { if (val) this.classes.add(cls); else this.classes.delete(cls); },
      contains(cls) { return this.classes.has(cls); }
    },
    style: {},
    checked: false,
    value: '',
    dataset: {}
  };
}

const sandbox = {
  state: { currentSystem: 'clover', treeData: { details: { system: 'clover' } } },
  elements: {
    purposeCardImport: makeEl(),
    purposeCardPrices: makeEl(),
    purposeRadioImport: makeEl(),
    purposeRadioPrices: makeEl(),
    formatCardClover: makeEl(),
    formatCardKwickpos: makeEl(),
    formatRadioClover: makeEl(),
    formatRadioKwickpos: makeEl(),
    groupTargetPos: makeEl(),
    groupPosPriceBasis: makeEl(),
    groupPriceSheetOptions: makeEl(),
    priceSheetHint: makeEl(),
    priceBasisCardOrig: makeEl(),
    priceBasisCardCard: makeEl(),
    priceBasisCardDesc: makeEl(),
    priceBasisRadioOrig: makeEl(),
    priceBasisRadioCard: makeEl(),
    exportDiscountPct: Object.assign(makeEl(), { value: '4' }),
    exportDiscountMode: Object.assign(makeEl(), { value: 'multiply' }),
    exportFormulaBanner: makeEl(),
    formulaPosBadge: makeEl(),
    formulaExample: makeEl(),
    formulaEquation: makeEl(),
    exportFilenameInput: makeEl()
  },
  document: {
    querySelector: (sel) => {
      if (sel === 'input[name="export-purpose"]:checked') return { value: sandbox.elements.purposeRadioPrices.checked ? 'price_sheet' : 'pos_import' };
      if (sel === 'input[name="export-price-basis"]:checked') return { value: sandbox.elements.priceBasisRadioCard.checked ? 'card' : 'original' };
      if (sel === 'input[name="export-format"]:checked') return { value: sandbox.elements.formatRadioKwickpos.checked ? 'kwickpos' : 'clover' };
      return null;
    }
  },
  getDefaultExportFilename: () => 'test.xlsx'
};

vm.createContext(sandbox);
vm.runInContext(exportCode + '\\nglobalThis.exp = { setExportPurpose, setExportFormat, setExportPriceBasis };', sandbox);
const { setExportPurpose, setExportFormat, setExportPriceBasis } = sandbox.exp;

// 1. Initial POS Import with Original Price
setExportPurpose('pos_import');
setExportPriceBasis('original');
if (!sandbox.elements.priceBasisCardOrig.classList.contains('active')) process.exit(1);
if (sandbox.elements.priceBasisCardCard.classList.contains('active')) process.exit(2);
if (sandbox.elements.groupPriceSheetOptions.style.display !== 'none') process.exit(3);
if (sandbox.elements.priceSheetHint.style.display !== 'none') process.exit(4);

// 2. Select Card Price under POS Import (Clover format):
// Card Price card is highlighted, dual pricing configuration is shown, priceSheetHint is HIDDEN,
// and Clover margin formula (divide by 0.96) is displayed!
setExportFormat('clover');
setExportPriceBasis('card');
if (!sandbox.elements.priceBasisCardCard.classList.contains('active')) process.exit(5);
if (sandbox.elements.priceBasisCardOrig.classList.contains('active')) process.exit(6);
if (sandbox.elements.groupPriceSheetOptions.style.display !== 'block') process.exit(7);
if (sandbox.elements.priceSheetHint.style.display !== 'none') process.exit(8);
if (!sandbox.elements.formulaEquation.innerHTML.includes('÷ 0.96')) process.exit(9);
if (!sandbox.elements.formulaPosBadge.textContent.includes('Clover')) process.exit(10);

// 3. Switch Target POS format to KwickPOS:
// Formula updates dynamically to KwickPOS markup formula (multiply by 1.04)!
setExportFormat('kwickpos');
if (!sandbox.elements.formulaEquation.innerHTML.includes('× 1.04')) process.exit(11);
if (!sandbox.elements.formulaPosBadge.textContent.includes('KwickPOS')) process.exit(12);

// 4. Switch to Price Sheet:
// Price Sheet purpose active, target POS format stays selectable (visible), dual pricing options visible, AND priceSheetHint is SHOWN!
setExportPurpose('price_sheet');
if (sandbox.elements.groupTargetPos.style.display !== 'block') process.exit(13);
if (sandbox.elements.priceSheetHint.style.display !== 'block') process.exit(14);

process.exit(0);
"""
    proc_exp_test = subprocess.run(["node", "-e", node_export_test], capture_output=True, text=True)
    results.append(check("tree.js export modal pricing basis highlights and suppresses hint for POS export", proc_exp_test.returncode == 0, f"exit code: {proc_exp_test.returncode}, stderr: {proc_exp_test.stderr.strip()}"))

    # Run Node execution test for TODO-7 search focus retention and selection persistence
    node_search_test = """
const fs = require('fs');
const vm = require('vm');
const code = fs.readFileSync('src/menu_visualizer/app/static/js/tree.js', 'utf8');

function makeEl(tagName = 'div', dataset = {}) {
  const el = {
    tagName: tagName.toUpperCase(),
    dataset: dataset,
    classList: {
      classes: new Set(),
      add(...args) { args.forEach(c => this.classes.add(c)); },
      remove(...args) { args.forEach(c => this.classes.delete(c)); },
      contains(cls) { return this.classes.has(cls); },
      toggle(cls, val) { if (val) this.classes.add(cls); else this.classes.delete(cls); }
    },
    style: {},
    children: [],
    parentElement: null,
    closest(selector) {
      if (selector === 'details' && this.tagName === 'DETAILS') return this;
      let curr = this.parentElement;
      while (curr) {
        if (selector === 'details' && curr.tagName === 'DETAILS') return curr;
        if (selector === '.tree-node' && curr.classList.contains('tree-node')) return curr;
        curr = curr.parentElement;
      }
      return null;
    },
    querySelector(selector) {
      for (const child of this.children) {
        if (selector === '.tree-leaf' && child.classList.contains('tree-leaf')) return child;
        if (selector === 'summary' && child.tagName === 'SUMMARY') return child;
        if (selector === '.tree-node:not(.search-hidden)' && child.classList.contains('tree-node') && !child.classList.contains('search-hidden')) return child;
        const res = child.querySelector ? child.querySelector(selector) : null;
        if (res) return res;
      }
      return null;
    },
    querySelectorAll(selector) {
      let matches = [];
      for (const child of this.children) {
        if (selector === '.tree-node' && child.classList.contains('tree-node')) matches.push(child);
        if (selector === 'mark' && child.tagName === 'MARK') matches.push(child);
        if (selector === '.tree-node.selected, .tree-leaf.selected') {
          if ((child.classList.contains('tree-node') || child.classList.contains('tree-leaf')) && child.classList.contains('selected')) matches.push(child);
        }
        if (child.querySelectorAll) matches = matches.concat(child.querySelectorAll(selector));
      }
      return matches;
    },
    appendChild(child) {
      child.parentElement = this;
      this.children.push(child);
      return child;
    },
    scrollIntoView(opts) {
      this.scrolled = opts || true;
    }
  };
  return el;
}

const treeContainer = makeEl('div');
treeContainer.classList.add('tree-container');

const catDetails = makeEl('details');
const catSummary = makeEl('summary');
catDetails.appendChild(catSummary);
const catNode = makeEl('div', { nodeName: 'beverages', nodeAlt: '' });
catNode.classList.add('tree-node');
catNode.id = 'treenode-1';
catNode.dataset.nodeId = 'cat_1';
catNode.appendChild(catDetails);
treeContainer.appendChild(catNode);

const itemNode1 = makeEl('div', { nodeName: 'vanilla latte', nodeAlt: '' });
itemNode1.classList.add('tree-node');
itemNode1.id = 'treenode-2';
itemNode1.dataset.nodeId = 'item_1';
const leaf1 = makeEl('div');
leaf1.classList.add('tree-leaf');
itemNode1.appendChild(leaf1);
catDetails.appendChild(itemNode1);

const itemNode2 = makeEl('div', { nodeName: 'americano', nodeAlt: '' });
itemNode2.classList.add('tree-node');
itemNode2.id = 'treenode-3';
itemNode2.dataset.nodeId = 'item_2';
const leaf2 = makeEl('div');
leaf2.classList.add('tree-leaf');
itemNode2.appendChild(leaf2);
catDetails.appendChild(itemNode2);

const sandbox = {
  state: {
    currentSystem: 'clover',
    treeData: { details: {} },
    selectedNode: null,
    searchQuery: '',
    searchFilterLifted: false
  },
  elements: {
    treeContainer: treeContainer,
    searchInput: { value: 'latte', focus() { this.focused = true; } },
    btnClearSearch: { style: {} },
    searchCount: makeEl('div'),
    searchMatches: { textContent: '0' },
    searchMatchesLabel: { textContent: 'matches' },
    inspectorContent: makeEl('div'),
    inspectorNodeType: { textContent: '' }
  },
  removeHighlights: () => {},
  renderInspector: (node) => { sandbox.inspectedNode = node; },
  document: {
    getElementById(id) {
      if (id === 'treenode-1') return catNode;
      if (id === 'treenode-2') return itemNode1;
      if (id === 'treenode-3') return itemNode2;
      return null;
    },
    querySelectorAll(selector) {
      return treeContainer.querySelectorAll(selector);
    }
  }
};

const sStart = code.indexOf('function getDOMElementForNode(');
const sEnd = code.indexOf('function removeHighlights(');
const searchSubCode = code.slice(sStart, sEnd);

const selStart = code.indexOf('function selectNode(');
const selEnd = code.indexOf('function renderInspector(');
const selectSubCode = code.slice(selStart, selEnd);

sandbox.toggleInspector = () => {};
sandbox.switchInspectorTab = () => {};

vm.createContext(sandbox);
vm.runInContext(searchSubCode + String.fromCharCode(10) + selectSubCode + String.fromCharCode(10) + 'globalThis.exported = { getDOMElementForNode, ensureNodeSelectedDOM, expandAncestorsAndScrollIntoView, refocusSelectedNode, findNodeInTree, liftSearchFilter, reapplySearchFilter, handleSearch, selectNode };', sandbox);
const { handleSearch, liftSearchFilter, reapplySearchFilter, selectNode, refocusSelectedNode, findNodeInTree } = sandbox.exported;

// 1. Search for "latte" -> items filtered
handleSearch('latte');
if (!catDetails.open) process.exit(1);
if (itemNode1.classList.contains('search-hidden')) process.exit(2);
if (!itemNode2.classList.contains('search-hidden')) process.exit(3);
if (sandbox.elements.searchMatches.textContent !== 1) process.exit(4);

// 2. Clicking a filtered node (selectNode):
// Node is selected, scrolled into view, inspector rendered, and filter STAYS in place (does not reset/refresh to top!)
selectNode({ id: 'item_1', _runtimeId: 'treenode-2', name: 'Vanilla Latte' }, leaf1);
if (!itemNode2.classList.contains('search-hidden')) process.exit(5); // filter intact!
if (!leaf1.classList.contains('selected')) process.exit(6); // selected!
if (!leaf1.scrolled && !itemNode1.scrolled) process.exit(7); // scrolled into view!
if (!sandbox.inspectedNode || sandbox.inspectedNode.id !== 'item_1') process.exit(8); // inspector active!

// 3. User manually toggles full context (liftSearchFilter):
liftSearchFilter(true);
if (!sandbox.state.searchFilterLifted) process.exit(9);
if (itemNode2.classList.contains('search-hidden')) process.exit(10); // context visible
if (!leaf1.classList.contains('selected')) process.exit(11); // selection retained!
if (!sandbox.elements.searchCount.classList.contains('filter-lifted')) process.exit(12);

// 4. Re-apply search filter
reapplySearchFilter();
if (sandbox.state.searchFilterLifted) process.exit(13);
if (!itemNode2.classList.contains('search-hidden')) process.exit(14); // re-isolated

// 5. Clear search query (handleSearch("")): full tree restored, selection retained, scrolled into view
handleSearch('');
if (sandbox.state.searchQuery !== '') process.exit(15);
if (itemNode1.classList.contains('search-hidden') || itemNode2.classList.contains('search-hidden')) process.exit(16);
if (!leaf1.classList.contains('selected')) process.exit(17);
if (!catDetails.open) process.exit(18);
if (!leaf1.scrolled && !itemNode1.scrolled) process.exit(19);

// 6. Test refocusSelectedNode across tree refresh (re-parse / price re-render):
const treeMock = { id: 'root', children: [{ id: 'cat_1', children: [{ id: 'item_1' }, { id: 'item_2' }] }] };
const found = findNodeInTree(treeMock, 'item_1');
if (!found || found.id !== 'item_1') process.exit(20);
leaf1.scrolled = false;
refocusSelectedNode(false);
if (!leaf1.scrolled && !itemNode1.scrolled) process.exit(21); // consistently centered on refresh!
if (!leaf1.classList.contains('selected')) process.exit(22); // selection persisted!

process.exit(0);
"""
    proc_search_test = subprocess.run(["node", "-e", node_search_test], capture_output=True, text=True)
    results.append(check("tree.js search focus retention, context lifting, and selection persistence (TODO-7)", proc_search_test.returncode == 0, f"exit code: {proc_search_test.returncode}, stderr: {proc_search_test.stderr.strip()}"))

    # ── Test tree.js Inactive Items & Empty Groups (TODO-8) ───────────────
    node_inactive_test = '''
const fs = require('fs');
const vm = require('vm');

const jsCode = fs.readFileSync('src/menu_visualizer/app/static/js/tree.js', 'utf8');

const helpersMatch = jsCode.match(/function isItemInactive[\\s\\S]*?function createEmptyPill[\\s\\S]*?\\n  }/);
if (!helpersMatch) process.exit(101);

const sandbox = {};
vm.createContext(sandbox);
vm.runInContext(helpersMatch[0] + '; globalThis.exported = { isItemInactive, isNodeEmpty };', sandbox);
const { isItemInactive, isNodeEmpty } = sandbox.exported;

// 1. Test isItemInactive with various flags
const activeItem = { type: 'item', details: { hidden: false, show_on_pos: true } };
if (isItemInactive(activeItem) !== false) process.exit(1);

const hiddenItem = { type: 'item', details: { hidden: true, show_on_pos: false } };
if (isItemInactive(hiddenItem) !== true) process.exit(2);

const noPosItem = { type: 'item', details: { show_on_pos: false } };
if (isItemInactive(noPosItem) !== true) process.exit(3);

const extraFieldNoItem = { type: 'item', details: { extra_fields: { 'Show on POS': 'No' } } };
if (isItemInactive(extraFieldNoItem) !== true) process.exit(4);

const categoryNode = { type: 'category', details: { hidden: true } };
if (isItemInactive(categoryNode) !== false) process.exit(5);

// 2. Test isNodeEmpty for category and modifier_group
const emptyCat = { type: 'category', children: [] };
if (isNodeEmpty(emptyCat) !== true) process.exit(6);

const fullCat = { type: 'category', children: [{ type: 'item' }] };
if (isNodeEmpty(fullCat) !== false) process.exit(7);

const emptyModGroup = { type: 'modifier_group', children: [] };
if (isNodeEmpty(emptyModGroup) !== true) process.exit(8);

const fullModGroup = { type: 'modifier_group', children: [{ type: 'modifier' }] };
if (isNodeEmpty(fullModGroup) !== false) process.exit(9);

const emptyChoice = { type: 'modifier', children: [] };
if (isNodeEmpty(emptyChoice) !== false) process.exit(10); // choices are leaves, not empty groups

process.exit(0);
'''
    proc_inactive_test = subprocess.run(["node", "-e", node_inactive_test], capture_output=True, text=True)
    results.append(check("tree.js visual strikethrough for inactive items and empty groups (TODO-8)", proc_inactive_test.returncode == 0, f"exit code: {proc_inactive_test.returncode}, stderr: {proc_inactive_test.stderr.strip()}"))

    # ── Test tree.js Online Visibility & Issues Category/Severity Filters ──
    node_usability_test = r'''
const fs = require('fs');
const vm = require('vm');
const jsCode = fs.readFileSync('src/menu_visualizer/app/static/js/tree.js', 'utf8');

function extractFn(name) {
  const start = jsCode.indexOf('function ' + name + '(');
  if (start === -1) throw new Error('Missing ' + name);
  let braceCount = 0;
  let inBody = false;
  for (let i = start; i < jsCode.length; i++) {
    if (jsCode[i] === '{') { braceCount++; inBody = true; }
    else if (jsCode[i] === '}') {
      braceCount--;
      if (inBody && braceCount === 0) return jsCode.slice(start, i + 1);
    }
  }
  throw new Error('Unclosed ' + name);
}

let lastRendered = null;
const ctx = {
  state: {
    allIssues: [],
    issuesFilter: { query: "", severity: "all", category: "all" },
  },
  elements: {
    issuesFilterCount: { textContent: "" },
    issuesCategorySelect: null,
  },
  renderIssuesList: (list) => { lastRendered = list; },
};

vm.runInNewContext(
  extractFn('isItemInactive') + '\n' +
  extractFn('isItemAvailableOnline') + '\n' +
  extractFn('getIssueCategoryInfo') + '\n' +
  extractFn('filterIssues'),
  ctx
);

// 1. Online availability checks
if (ctx.isItemAvailableOnline({ type: 'item', details: { show_online: false } }) !== false) process.exit(1);
if (ctx.isItemAvailableOnline({ type: 'item', details: { show_online: true, hidden: true } }) !== true) process.exit(2);
if (ctx.isItemAvailableOnline({ type: 'item', details: { extra_fields: { 'Show Online': 'No' } } }) !== false) process.exit(3);
if (ctx.isItemAvailableOnline({ type: 'item', details: { extra_fields: { 'Available Online': 'Yes' } } }) !== true) process.exit(4);
if (ctx.isItemAvailableOnline({ type: 'item', details: { hidden: true } }) !== false) process.exit(5);
if (ctx.isItemAvailableOnline({ type: 'item', details: { hidden: false } }) !== true) process.exit(6);

// 2. Issue category mapping
if (ctx.getIssueCategoryInfo('GRAMMAR_OR_SPELLING_WARNING').id !== 'grammar') process.exit(7);
if (ctx.getIssueCategoryInfo('MISSING_PRINTER_ROUTING').id !== 'printers') process.exit(8);
if (ctx.getIssueCategoryInfo('POTENTIAL_PRICE_ANOMALY').id !== 'pricing') process.exit(9);
if (ctx.getIssueCategoryInfo('POSSIBLE_MISSING_MODIFIERS').id !== 'modifiers') process.exit(10);

// 3. Issue filtering by severity + category + query
ctx.state.allIssues = [
  { nodeName: 'Taco', code: 'GRAMMAR_OR_SPELLING_WARNING', category: 'grammar', categoryLabel: 'Grammar & Spelling', severity: 'warning', message: 'Lowercase', path: 'Mains' },
  { nodeName: 'Burrito', code: 'MISSING_PRINTER_ROUTING', category: 'printers', categoryLabel: 'No Printers / Routing', severity: 'error', message: 'No printer', path: 'Mains' },
  { nodeName: 'Soda', code: 'POTENTIAL_PRICE_ANOMALY', category: 'pricing', categoryLabel: 'Pricing', severity: 'warning', message: 'Price outlier', path: 'Drinks' },
];

ctx.state.issuesFilter = { query: '', severity: 'error', category: 'all' };
ctx.filterIssues();
if (lastRendered.length !== 1 || lastRendered[0].nodeName !== 'Burrito') process.exit(11);

ctx.state.issuesFilter = { query: '', severity: 'warning', category: 'grammar' };
ctx.filterIssues();
if (lastRendered.length !== 1 || lastRendered[0].nodeName !== 'Taco') process.exit(12);

ctx.state.issuesFilter = { query: 'drinks', severity: 'all', category: 'all' };
ctx.filterIssues();
if (lastRendered.length !== 1 || lastRendered[0].nodeName !== 'Soda') process.exit(13);

process.exit(0);
'''
    proc_usability_test = subprocess.run(["node", "-e", node_usability_test], capture_output=True, text=True)
    results.append(check("tree.js online availability & issues severity/category filtering passes in Node", proc_usability_test.returncode == 0, f"exit code: {proc_usability_test.returncode}, stderr: {proc_usability_test.stderr.strip()}"))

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
