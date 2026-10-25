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

    # Real Clover export upload
    if os.path.exists("Clover_POS_Export.xlsx"):
        with open("Clover_POS_Export.xlsx", "rb") as f:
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

    # Real KwickPOS export upload
    if os.path.exists("Kwick_POS_Export.xlsx"):
        with open("Kwick_POS_Export.xlsx", "rb") as f:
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

    # ── 8. Static Assets & Client-Side JavaScript Integrity ───────────
    print("\n-- Client Static Assets & JavaScript Syntax Verification --")
    res_js = client.get("/static/js/tree.js")
    results.append(check("GET /static/js/tree.js returns 200 OK", res_js.status_code == 200, f"got {res_js.status_code}"))
    results.append(check("tree.js content-length > 5000 bytes", len(res_js.data) > 5000, f"got {len(res_js.data)} bytes"))

    res_css = client.get("/static/css/styles.css")
    results.append(check("GET /static/css/styles.css returns 200 OK", res_css.status_code == 200, f"got {res_css.status_code}"))

    # Node.js Syntax & Logic Verification
    import subprocess
    proc_check = subprocess.run(["node", "--check", "app/static/js/tree.js"], capture_output=True, text=True)
    results.append(check("tree.js passes Node.js syntax check (no SyntaxError)", proc_check.returncode == 0, proc_check.stderr.strip()))

    # Run in-depth node execution test
    node_test_code = """
const fs = require('fs');
const vm = require('vm');
const code = fs.readFileSync('app/static/js/tree.js', 'utf8');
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
const code = fs.readFileSync('app/static/js/tree.js', 'utf8');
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
