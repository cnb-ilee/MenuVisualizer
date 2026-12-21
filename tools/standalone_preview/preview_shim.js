/*
 * preview_shim.js
 * ===============
 * Lets MenuVisualizer's own page (templates/index.html + static/js/tree.js) run as a
 * single standalone HTML file with no Python server: it answers the page's /api/* calls
 * in the browser. Built into one file by tools/standalone_preview/build_preview.py.
 *
 * - The menu JSON is embedded in <script id="menu-preview-data"> by the menu-ai-converter
 *   skill's render_preview script, as {"__meta__": {...}, "menu": {...}} or
 *   {"__meta__": {...}, "__error__": "..."}. Left as the placeholder, the page starts empty
 *   and the Import button loads a JSON file.
 * - normalizeMenuTree() mirrors app/app.py normalize_menu_tree(), and runAudit() mirrors
 *   core/audit_engine.py run_audit(), so the tree and its issues match the desktop app.
 *   Keep them in step when those change.
 * - previewChecks() adds the menu-ai-converter skill's own rules (items that would ring up
 *   free, shared group names with different options, "choice of" with no options, ...).
 * - Excel import and export need the desktop app; those calls return a clear message.
 */
(function () {
  "use strict";

  const APP_VERSION = "__MV_VERSION__";
  const DATA_PLACEHOLDER = "__MENU_" + "JSON__";

  // localStorage is unavailable on some file:// and embedded pages; tree.js uses it for settings.
  try {
    const k = "__mv_probe__";
    window.localStorage.setItem(k, k);
    window.localStorage.removeItem(k);
  } catch (e) {
    const mem = {};
    Object.defineProperty(window, "localStorage", {
      configurable: true,
      value: {
        getItem: (key) => (key in mem ? mem[key] : null),
        setItem: (key, value) => { mem[key] = String(value); },
        removeItem: (key) => { delete mem[key]; },
        clear: () => { Object.keys(mem).forEach((key) => delete mem[key]); },
      },
    });
  }

  const clone = (o) => (typeof structuredClone === "function" ? structuredClone(o) : JSON.parse(JSON.stringify(o)));
  const has = (o, k) => Object.prototype.hasOwnProperty.call(o, k);
  const toNum = (v) => {
    if (typeof v === "number" && isFinite(v)) return v;
    if (typeof v === "string" && v.trim() !== "" && isFinite(Number(v))) return Number(v);
    return null;
  };
  const fnum = (v) => toNum(v) || 0;
  const money = (v) => "$" + fnum(v).toFixed(2);

  // ------------------------------------------------------------------
  // normalize_menu_tree (app/app.py)
  // ------------------------------------------------------------------
  function normalizeMenuTree(tree) {
    if (!tree || typeof tree !== "object" || Array.isArray(tree)) return tree;
    if (!has(tree, "id")) tree.id = "root";
    if (!has(tree, "type")) tree.type = "root";
    if (!has(tree, "alt_name")) tree.alt_name = null;
    if (!has(tree, "details")) tree.details = {};
    if (!has(tree.details, "system")) tree.details.system = tree.name || "Generic Menu";

    const nextType = { root: "category", category: "item", item: "modifier_group", modifier_group: "modifier" };

    function normalizeNode(node, parentType) {
      if (!node || typeof node !== "object") return;
      let ntype = node.type;
      if (!ntype) {
        ntype = nextType[parentType];
        if (ntype) node.type = ntype;
      }
      if (!has(node, "id")) node.id = null;
      if (!has(node, "alt_name")) node.alt_name = null;
      if (!has(node, "details")) node.details = {};
      const d = node.details;

      if (ntype === "item") {
        const desc = d.description || node.description;
        if (desc) {
          if (!has(d, "extra_fields")) d.extra_fields = {};
          d.extra_fields.Description = desc;
        }
        const defaults = { cost: 0.0, sku: "", printers: [], hidden: false, show_on_pos: true, taxable: true, discountable: true, errors: [] };
        Object.keys(defaults).forEach((k) => { if (!has(d, k)) d[k] = clone(defaults[k]); });
        if (!has(node, "children")) node.children = [];
      } else if (ntype === "modifier") {
        if (!has(d, "price")) d.price = 0.0;
        if (!has(d, "required_qty")) d.required_qty = null;
        if (!has(d, "max_qty")) d.max_qty = null;
        if (!has(d, "errors")) d.errors = [];
        if (!has(node, "children")) node.children = [];
      } else if (ntype === "modifier_group") {
        const minS = has(d, "min_select") ? d.min_select : 0;
        if (!has(d, "auto_popup")) d.auto_popup = true;
        if (!has(d, "min_select")) d.min_select = minS;
        if (!has(d, "max_select")) d.max_select = null;
        if (!has(node, "children")) node.children = [];
      } else if (ntype === "category") {
        if (!has(node, "children")) node.children = [];
      }
      (node.children || []).forEach((child) => normalizeNode(child, ntype));
    }

    (tree.children || []).forEach((cat) => normalizeNode(cat, "root"));
    return tree;
  }

  // ------------------------------------------------------------------
  // run_audit (core/audit_engine.py)
  // ------------------------------------------------------------------
  const RE_COMBO_KEYWORDS = /\b(combo|set|choice|selection|custom|platter|bundle|option)\b|세트|콤보/i;
  const PRICE_OUTLIER_MULTIPLIER = 2.5;
  const KOREAN_MENU_TYPOS = {
    "찌게": "찌개", "감밥": "김밥", "떡복이": "떡볶이", "떡복기": "떡볶이", "떡볶기": "떡볶이",
    "육계장": "육개장", "복음밥": "볶음밥", "덥밥": "덮밥", "갈국수": "칼국수", "비빕밥": "비빔밥",
  };
  const ENGLISH_MENU_TYPOS = [
    [/\b([sS])andwitch(es)?\b/, "Sandwich"], [/\b([tT])omatos\b/, "Tomatoes"], [/\b([pP])otatos\b/, "Potatoes"],
    [/\b([bB])everge(s)?\b/, "Beverage"], [/\b([bB])evarag(es)?\b/, "Beverage"], [/\b([cC])heeze\b/, "Cheese"],
    [/\b([aA])petizer(s)?\b/, "Appetizer"], [/\b([dD])esert(s)?\b/, "Dessert"], [/\b([cC])hiken\b/, "Chicken"],
    [/\b([bB])urgar(s)?\b/, "Burger"], [/\b([eE])ntre\b/, "Entree"], [/\b([sS])ource\b/, "Sauce"],
    [/\b([gG])iberish\b/, "Gibberish"], [/\b([rR])estaraunt\b/, "Restaurant"], [/\b([rR])esturant\b/, "Restaurant"],
    [/\b([cC])offe\b/, "Coffee"], [/\b([eE])xpresso\b/, "Espresso"], [/\b([sS])peical\b/, "Special"],
    [/\b([fF])rys\b/, "Fries"], [/\b([oO])mlet(e)?\b/, "Omelet"], [/\b([nN])oodels\b/, "Noodles"],
    [/\b([bB])arbeque\b/, "Barbecue"],
  ];
  const RE_STANDALONE_JAMO = /[ㄱ-ㆎ]/;
  const RE_REPEATED_HANGUL_JAMO = /([ㄱ-ㅎㅏ-ㅣ])\1+/;
  const RE_ELONGATED_CHARS = /([a-zA-Z가-힣])\1{2,}/i;
  const RE_PLACEHOLDER_TEXT = /\b(gibberish|placeholder|dummy)\b/i;
  const RE_KEYBOARD_WALK = /(asdfgh|qwertyui|zxcvbnm|ㅁㄴㅇㄹ|ㅂㅈㄷㄱ)/i;
  const RE_CONSECUTIVE_WORDS_EN = /\b([a-zA-Z]{2,})\s+\1\b/i;
  const RE_CONSECUTIVE_WORDS_KR = /([가-힣]{2,})\s+\1/;
  const RE_MULTIPLE_PUNCT = /([,;:?!]){2,}/;

  function roundUpPrice(amount) {
    if (amount <= 0) return 0.0;
    return Math.ceil(Number(amount.toFixed(6)) * 100.0) / 100.0;
  }

  function calculatePricingVectors(base) {
    if (base <= 0) return { cash: 0.0, online: 0.0, delivery: 0.0 };
    return { cash: roundUpPrice(base * 0.96), online: roundUpPrice(base * 1.10), delivery: roundUpPrice(base * 1.25) };
  }

  function addAuditIssue(node, code, message, severity) {
    severity = severity || "warning";
    if (!node.details || typeof node.details !== "object") node.details = {};
    const d = node.details;
    const ignored = d.ignored_warnings || [];
    const ignoredSigs = d.ignored_signatures || [];
    const sig = `${code}:${message}`;
    if (ignored.includes(sig) || ignored.includes(code) || ignoredSigs.includes(sig) || ignoredSigs.includes(code)) return;
    if (!Array.isArray(d.errors)) d.errors = [];
    if (!d.errors.includes(code)) d.errors.push(code);
    if (!Array.isArray(d.audit_warnings)) d.audit_warnings = [];
    if (!d.audit_warnings.some((w) => w.code === code && w.message === message)) {
      d.audit_warnings.push({ code, message, severity });
    }
  }

  function checkUnbalancedBrackets(text) {
    const findings = [];
    [["(", ")"], ["[", "]"], ["{", "}"]].forEach(([o, c]) => {
      const nOpen = text.split(o).length - 1;
      const nClose = text.split(c).length - 1;
      if (nOpen !== nClose) findings.push(`Unbalanced '${o}${c}' brackets (${nOpen} open vs ${nClose} close)`);
    });
    if ((text.split('"').length - 1) % 2 !== 0) findings.push("Unclosed double quotation mark '\"'");
    const cleanSq = text.replace(/\b'\b/g, "");
    if ((cleanSq.split("'").length - 1) % 2 !== 0) findings.push("Unclosed single quotation mark '''");
    return findings;
  }

  function auditTextField(field, text, node) {
    if (!text || typeof text !== "string") return;
    const val = text.trim();
    if (!val) return;
    const warn = (msg) => addAuditIssue(node, "GRAMMAR_OR_SPELLING_WARNING", `${field} '${val}': ${msg}`, "warning");

    checkUnbalancedBrackets(val).forEach((err) => warn(`${err}.`));
    let m = RE_CONSECUTIVE_WORDS_EN.exec(val);
    if (m) warn(`Repeated consecutive word '${m[1]}'.`);
    m = RE_CONSECUTIVE_WORDS_KR.exec(val);
    if (m) warn(`Repeated consecutive Korean word '${m[1]}'.`);
    if (RE_MULTIPLE_PUNCT.test(val)) warn("Consecutive duplicate punctuation detected.");
    m = RE_STANDALONE_JAMO.exec(val);
    if (m) warn(`Uncomposed standalone Korean character (Jamo '${m[0]}') detected.`);
    else if (RE_REPEATED_HANGUL_JAMO.test(val)) warn("Informal Korean consonant/vowel repetition detected.");
    m = RE_ELONGATED_CHARS.exec(val);
    if (m) warn(`Excessive repeated characters '${m[0]}' (potential typo or elongation).`);
    m = RE_PLACEHOLDER_TEXT.exec(val);
    if (m) warn(`Test or placeholder text '${m[0]}' detected.`);
    m = RE_KEYBOARD_WALK.exec(val);
    if (m) warn(`Potential keyboard-mashing sequence detected in '${m[0]}'.`);
    Object.keys(KOREAN_MENU_TYPOS).forEach((typo) => {
      if (val.includes(typo)) warn(`Common Korean typo '${typo}' detected (suggested spelling: '${KOREAN_MENU_TYPOS[typo]}').`);
    });
    ENGLISH_MENU_TYPOS.forEach(([re, suggestion]) => {
      const mm = re.exec(val);
      if (mm) warn(`Possible English spelling error '${mm[0]}' (suggested spelling: '${suggestion}').`);
    });
  }

  function auditNodeGrammar(node) {
    if (node.name) auditTextField("Name", String(node.name), node);
    if (node.alt_name) auditTextField("Alternate Name", String(node.alt_name), node);
    const d = node.details;
    if (d && typeof d === "object") {
      const desc = d.description || d.Description;
      if (desc) auditTextField("Description", String(desc), node);
    }
  }

  function auditCategoryPriceOutliers(cat) {
    const priced = [];
    (cat.children || []).forEach((it) => {
      if (it.type !== "item") return;
      const p = fnum(it.details && it.details.base_price);
      if (p > 0) priced.push([it, p]);
    });
    if (priced.length < 2) return;
    priced.forEach(([it, price]) => {
      const peers = priced.filter(([other]) => other !== it).map(([, p]) => p);
      if (!peers.length) return;
      const avg = peers.reduce((a, b) => a + b, 0) / peers.length;
      const threshold = avg * PRICE_OUTLIER_MULTIPLIER;
      if (price > threshold) {
        addAuditIssue(it, "POTENTIAL_PRICE_ANOMALY",
          `Price $${price.toFixed(2)} is significantly higher than category '${cat.name || "Category"}' peer average ($${avg.toFixed(2)}). Threshold is $${threshold.toFixed(2)} (2.5x peer average).`,
          "warning");
      }
    });
  }

  function auditItemNode(item, checkPrinters) {
    if (!item.details) item.details = {};
    const d = item.details;
    const name = item.name || "";
    const base = fnum(d.base_price);
    if (base > 0) d.pricing_vectors = calculatePricingVectors(base);

    if (checkPrinters) {
      const printers = d.printers || [];
      if (!printers || printers.length === 0) {
        addAuditIssue(item, "MISSING_PRINTER_ROUTING",
          `No kitchen printers or KDS routing stations configured for '${name}'. Orders placed on POS will not print or display in the kitchen.`,
          "error");
      }
    }

    const children = item.children || [];
    const hasGroups = children.some((c) => c.type === "modifier_group");
    if (RE_COMBO_KEYWORDS.test(`${name} ${item.alt_name || ""}`) && !hasGroups) {
      addAuditIssue(item, "POSSIBLE_MISSING_MODIFIERS",
        `Item name '${name}' indicates a combo, set, or choice, but zero modifier groups are linked. Cashiers may be unable to capture choices.`,
        "warning");
    }

    if (base > 0) {
      children.forEach((mg) => {
        if (mg.type !== "modifier_group") return;
        (mg.children || []).forEach((mod) => {
          const mp = fnum(mod.details && mod.details.price);
          if (mp > base) {
            addAuditIssue(mod, "MODIFIER_EXCEEDS_BASE_PRICE",
              `Modifier '${mod.name}' price ($${mp.toFixed(2)}) exceeds parent item base price ($${base.toFixed(2)}).`,
              "warning");
          }
        });
      });
    }
  }

  function runAudit(root) {
    if (!root || typeof root !== "object") return root;
    auditNodeGrammar(root);
    const counts = {};
    let totalItems = 0, itemsWithIssues = 0;
    const system = String((root.details && root.details.system) || "").trim().toLowerCase();
    const checkPrinters = !system.includes("kwick");
    const record = (node) => ((node.details && node.details.errors) || []).forEach((e) => { counts[e] = (counts[e] || 0) + 1; });

    record(root);
    (root.children || []).forEach((cat) => {
      auditNodeGrammar(cat);
      auditCategoryPriceOutliers(cat);
      record(cat);
      (cat.children || []).forEach((item) => {
        totalItems += 1;
        auditNodeGrammar(item);
        auditItemNode(item, checkPrinters);
        if (((item.details && item.details.errors) || []).length) itemsWithIssues += 1;
        record(item);
        (item.children || []).forEach((mg) => {
          auditNodeGrammar(mg);
          record(mg);
          (mg.children || []).forEach((mod) => { auditNodeGrammar(mod); record(mod); });
        });
      });
    });

    if (!root.details) root.details = {};
    root.details.audit_summary = {
      total_issues: Object.values(counts).reduce((a, b) => a + b, 0),
      items_audited: totalItems,
      items_with_issues: itemsWithIssues,
      issue_counts: counts,
    };
    return root;
  }

  // ------------------------------------------------------------------
  // menu-ai-converter checks (run on the raw JSON, before defaults are filled in)
  // ------------------------------------------------------------------
  function previewChecks(rawMenu, tree) {
    const found = []; // [path array of indexes, code, message, severity]
    const add = (path, code, message, severity) => found.push([path, code, message, severity]);
    const minSel = (g) => toNum(g.details && g.details.min_select) || 0;
    const maxSel = (g) => {
      const v = g.details && g.details.max_select;
      return v === undefined || v === null || v === "" ? null : toNum(v);
    };
    const groupsByName = new Map();

    (rawMenu.children || []).forEach((cat, ci) => {
      if (cat.type && cat.type !== "category") add([ci], "MISPLACED_MENU_NODE", `The top level holds categories, but '${cat.name || "?"}' is a "${cat.type}".`, "error");
      const items = cat.children || [];
      if (!items.length) add([ci], "EMPTY_CATEGORY", `Category '${cat.name || "?"}' has no items.`, "warning");

      items.forEach((it, ii) => {
        const p = [ci, ii];
        const d = it.details || {};
        const groups = it.children || [];
        if (it.type && it.type !== "item") add(p, "MISPLACED_MENU_NODE", `Categories can only hold items, but '${it.name || "?"}' is a "${it.type}". Modifiers belong on an item.`, "error");
        if (d.raw_options) add(p, "LEFTOVER_RAW_OPTIONS", `Leftover Phase 1 note in raw_options: "${d.raw_options}". Turn it into modifier groups and remove it.`, "warning");

        const priceType = d.price_type || "Fixed";
        const base = toNum(d.base_price);
        if (d.base_price !== undefined && base === null) add(p, "INVALID_PRICE", `base_price is not a number: ${JSON.stringify(d.base_price)}.`, "error");
        if (priceType === "Variable") {
          add(p, "VARIABLE_PRICE_CONFIRM", "Market / variable price. Confirm with the owner.", "info");
        } else if (priceType !== "Fixed") {
          add(p, "INVALID_PRICE_TYPE", `price_type should be "Fixed" or "Variable", not "${priceType}".`, "warning");
        } else if ((base || 0) === 0) {
          const priced = groups.some((g) => minSel(g) >= 1 && (g.children || []).some((m) => fnum(m.details && m.details.price) > 0));
          if (!priced) add(p, "ZERO_PRICE_NO_REQUIRED_OPTION", `'${it.name || "Item"}' is $0.00 and no required option carries a price, so it would ring up free.`, "error");
        }
        if (/\b(choice of|choose|your choice|served with (two|2|three|3) sides)\b/i.test(d.description || "") && !groups.length) {
          add(p, "CHOICE_WITHOUT_MODIFIERS", `The description mentions a choice, but '${it.name || "Item"}' has no modifier groups.`, "warning");
        }

        groups.forEach((g, gi) => {
          const gp = [ci, ii, gi];
          const mods = g.children || [];
          const mn = minSel(g), mx = maxSel(g);
          if (g.type && g.type !== "modifier_group") add(gp, "MISPLACED_MENU_NODE", `Items can only hold modifier groups, but '${g.name || "?"}' is a "${g.type}".`, "error");
          if (!mods.length) add(gp, "EMPTY_MODIFIER_GROUP", `Modifier group '${g.name || "?"}' has no options.`, "error");
          if (mx !== null && mn > mx) add(gp, "INVALID_MODIFIER_SELECTION_RANGE", `min_select (${mn}) is more than max_select (${mx}).`, "error");
          if (mx === 0) add(gp, "INVALID_MODIFIER_SELECTION_RANGE", "max_select is 0, so nothing can be picked.", "warning");
          if (mods.length && mn > mods.length) add(gp, "INVALID_MODIFIER_SELECTION_RANGE", `Needs ${mn} picks but has only ${mods.length} options (fine only if an option can be picked more than once).`, "warning");

          const seen = new Set();
          mods.forEach((m, mi) => {
            const mp = [ci, ii, gi, mi];
            const md = m.details || {};
            if (m.children && m.children.length) add(mp, "MISPLACED_MENU_NODE", "Modifier options cannot have their own children.", "error");
            if (md.price !== undefined && toNum(md.price) === null) add(mp, "INVALID_PRICE", `price is not a number: ${JSON.stringify(md.price)}.`, "error");
            const key = String(m.name || "").trim().toLowerCase();
            if (key && seen.has(key)) add(mp, "DUPLICATE_MODIFIER_OPTION", `'${m.name}' appears twice in this group.`, "warning");
            seen.add(key);
          });

          const nameKey = String(g.name || "").trim().toLowerCase();
          if (nameKey) {
            const sig = JSON.stringify([mn, mx, mods.map((m) => [String(m.name || "").trim(), toNum(m.details && m.details.price)])]);
            if (!groupsByName.has(nameKey)) groupsByName.set(nameKey, []);
            groupsByName.get(nameKey).push({ sig, path: gp, name: g.name });
          }
        });
      });
    });

    groupsByName.forEach((list) => {
      const variants = new Set(list.map((x) => x.sig)).size;
      if (variants > 1) {
        list.forEach((x) => add(x.path, "DUPLICATE_MODIFIER_GROUP_NAME",
          `Group name '${x.name}' is shared by ${list.length} groups with ${variants} different option lists. POS imports would merge them, so give each list its own name.`, "error"));
      }
    });

    found.forEach(([path, code, message, severity]) => {
      let node = tree;
      for (const i of path) node = node && (node.children || [])[i];
      if (node) addAuditIssue(node, code, message, severity);
    });

    const summary = tree.details && tree.details.audit_summary;
    if (summary) {
      summary.total_issues += found.length;
      found.forEach(([, code]) => { summary.issue_counts[code] = (summary.issue_counts[code] || 0) + 1; });
    }
  }

  function buildTree(rawMenu) {
    const tree = normalizeMenuTree(clone(rawMenu));
    try { runAudit(tree); } catch (e) { console.warn("Audit failed", e); }
    try { previewChecks(rawMenu, tree); } catch (e) { console.warn("Preview checks failed", e); }
    // The Excel path fills this in (tree_converter.py); count distinct group names the same way.
    if (!tree.details.total_modifier_groups) {
      const names = new Set();
      (tree.children || []).forEach((c) => (c.children || []).forEach((i) => (i.children || []).forEach((g) => names.add(String(g.name || "").trim().toLowerCase()))));
      tree.details.total_modifier_groups = names.size;
    }
    return tree;
  }

  // ------------------------------------------------------------------
  // In-page stand-in for the Flask API
  // ------------------------------------------------------------------
  const systems = new Map(); // id -> { raw, tree, filename, title }

  function register(id, rawMenu, filename) {
    const tree = buildTree(rawMenu);
    const title = tree.name || (tree.details && tree.details.system) || String(filename).replace(/\.[^.]+$/, "");
    const entry = { id, raw: rawMenu, tree, filename, title };
    systems.delete(id);
    const rest = Array.from(systems.entries());
    systems.clear();
    systems.set(id, entry);
    rest.forEach(([k, v]) => systems.set(k, v));
    return entry;
  }

  const reply = (obj, status) => new Response(JSON.stringify(obj), { status: status || 200, headers: { "Content-Type": "application/json" } });
  const isMenuTree = (o) => o && typeof o === "object" && !Array.isArray(o) && Array.isArray(o.children);

  let previewError = null;
  let previewMeta = {};
  const dataEl = document.getElementById("menu-preview-data");
  const rawData = dataEl ? dataEl.textContent.trim() : DATA_PLACEHOLDER;
  if (rawData && rawData !== DATA_PLACEHOLDER) {
    try {
      const payload = JSON.parse(rawData);
      previewMeta = payload.__meta__ || {};
      if (payload.__error__) previewError = payload.__error__;
      else {
        const menu = has(payload, "menu") ? payload.menu : payload;
        if (isMenuTree(menu)) register("preview_menu", menu, previewMeta.source || "menu.json");
        else previewError = "This is not a menu tree: the top level must be an object with a \"children\" array of categories.";
      }
    } catch (e) {
      previewError = "The embedded menu data could not be read: " + e.message;
    }
  }

  const realFetch = window.fetch ? window.fetch.bind(window) : null;
  window.fetch = async function (input, init) {
    init = init || {};
    const url = typeof input === "string" ? input : (input && input.url) || "";
    const path = url.replace(/^[a-z]+:\/\/[^/]*/i, "").split("?")[0];
    if (!path.startsWith("/api/")) return realFetch(input, init);
    const method = String(init.method || "GET").toUpperCase();
    let m;

    if (path === "/api/version") return reply({ version: APP_VERSION });

    if (path === "/api/pos-systems") {
      return reply({
        systems: Array.from(systems.values()).map((s) => ({
          id: s.id,
          name: `${s.title} (${s.filename})`,
          vendor: "json",
          display_name: s.title,
          has_tree: true,
          has_excel: false,
          is_uploaded: true,
          is_sample: false,
          original_filename: s.filename,
          stats: s.tree.details || {},
        })),
      });
    }

    if ((m = path.match(/^\/api\/tree\/(.+)$/))) {
      const s = systems.get(decodeURIComponent(m[1]));
      return s ? reply(s.tree) : reply({ error: `Unknown menu '${m[1]}'` }, 404);
    }

    if ((m = path.match(/^\/api\/refresh\/(.+)$/)) && method === "POST") {
      const s = systems.get(decodeURIComponent(m[1]));
      if (!s) return reply({ error: `Unknown menu '${m[1]}'` }, 404);
      s.tree = buildTree(s.raw);
      return reply({ success: true, message: `Successfully reloaded ${s.title} JSON tree.`, tree: s.tree });
    }

    if (path === "/api/upload" && method === "POST") {
      const file = init.body && typeof init.body.get === "function" ? init.body.get("file") : null;
      if (!file || !file.name) return reply({ error: "No file selected for upload." }, 400);
      const ext = (file.name.match(/\.[^.]+$/) || [""])[0].toLowerCase();
      if (ext === ".xlsx" || ext === ".xls") {
        return reply({ error: "This preview opens menu tree JSON files only. Open Excel workbooks in the MenuVisualizer app." }, 400);
      }
      if (ext !== ".json") return reply({ error: `Invalid file format '${ext}'. Please upload a Menu Tree JSON file (.json).` }, 400);
      let menu;
      let text = await file.text();
      if (text.charCodeAt(0) === 0xfeff) text = text.slice(1); // byte-order mark
      try { menu = JSON.parse(text); }
      catch (e) { return reply({ error: `Failed to parse JSON file: ${e.message}` }, 400); }
      if (!isMenuTree(menu)) return reply({ error: "Invalid Menu Tree JSON: root object must be a dictionary with a 'children' array." }, 400);
      const stamp = new Date().toISOString().replace(/[-:T]/g, "").slice(0, 15);
      const s = register(`uploaded_json_${stamp}`, menu, file.name);
      const detection = { vendor: "json", display_name: s.title, confidence: 1.0, filename: file.name };
      return reply({ success: true, system_id: s.id, vendor: "json", vendor_name: s.title, confidence: 1.0, filename: file.name, detection, tree: s.tree });
    }

    if (path === "/api/export/excel") {
      return reply({ error: "Excel export needs the MenuVisualizer app. Import this JSON there to export it for Clover or KwickPOS." }, 400);
    }

    if (path === "/api/live/status") return reply({ active: false });

    return reply({ error: `Not available in the preview: ${path}` }, 404);
  };

  // Show a JSON error in place of the menu, and mark the page as a preview.
  document.addEventListener("DOMContentLoaded", () => {
    if (previewError) {
      const box = document.createElement("div");
      box.setAttribute("role", "alert");
      box.style.cssText = "position:fixed;left:50%;top:84px;transform:translateX(-50%);z-index:9999;max-width:min(720px,92vw);" +
        "background:#fdecea;color:#a12622;border:1px solid #e0a19c;border-radius:10px;padding:14px 18px;" +
        "font:14px/1.45 'Segoe UI',system-ui,sans-serif;box-shadow:0 6px 24px rgba(0,0,0,.15)";
      box.innerHTML = "<b>The menu could not be shown</b><br>" +
        (previewMeta.source ? "File: " + previewMeta.source.replace(/[&<>]/g, "") + "<br>" : "") +
        "<code style='white-space:pre-wrap'>" + String(previewError).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c])) + "</code>" +
        "<br>Fix the JSON and render the preview again.";
      document.body.appendChild(box);
    }
    const badge = document.querySelector(".version-badge");
    if (badge) {
      badge.textContent = `v${APP_VERSION} · preview`;
      badge.title = previewMeta.generated ? `Preview of ${previewMeta.source || "menu"}, rendered ${new Date(previewMeta.generated).toLocaleString()}` : "Standalone preview";
    }
  });
})();
