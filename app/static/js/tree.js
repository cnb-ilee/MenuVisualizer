/**
 * app/static/js/tree.js
 * =====================
 * Interactive Tree Controller for POS Menu Visualizer.
 *
 * Responsibilities:
 * 1. Fetch available POS systems and load tree JSON via REST API.
 * 2. Recursively render 4-tier menu hierarchy using native <details>/<summary>.
 * 3. Provide live search filtering with automatic ancestor auto-expansion.
 * 4. Expand All / Collapse All controls.
 * 5. Handle node selection and render the rich right-pane Inspector Card.
 * 6. Support on-demand Excel re-parsing via the Refresh button.
 */

(function () {
  "use strict";

  // Application State
  const state = {
    currentSystem: null,
    treeData: null,
    selectedNode: null,
    searchQuery: "",
    systems: [],
    cashDiscount: {
      enabled: false,
      percentage: 4,
      mode: "divide", // "divide" for Card -> Orig (÷), "multiply" for Orig -> Card (+)
    },
    inspectorCollapsed: false,
  };

  // DOM Elements Cache
  const elements = {
    posSelect: document.getElementById("pos-select"),
    btnRefresh: document.getElementById("btn-refresh"),
    btnImportFile: document.getElementById("btn-import-file"),
    fileInput: document.getElementById("file-input"),
    btnBannerChange: document.getElementById("btn-banner-change"),
    vendorBanner: document.getElementById("vendor-banner"),
    vendorBannerIcon: document.getElementById("vendor-banner-icon"),
    vendorBannerTitle: document.getElementById("vendor-banner-title"),
    vendorBannerBadge: document.getElementById("vendor-banner-badge"),
    vendorBannerConfidence: document.getElementById("vendor-banner-confidence"),
    vendorBannerSubtitle: document.getElementById("vendor-banner-subtitle"),
    dropOverlay: document.getElementById("drop-overlay"),
    appContainer: document.getElementById("app-container"),
    searchInput: document.getElementById("search-input"),
    btnClearSearch: document.getElementById("btn-clear-search"),
    expandDepthSelect: document.getElementById("expand-depth-select"),
    btnExpandAll: document.getElementById("btn-expand-all"),
    btnCollapseAll: document.getElementById("btn-collapse-all"),
    treeContainer: document.getElementById("tree-container"),
    workspace: document.getElementById("workspace"),
    btnCollapseInspector: document.getElementById("btn-collapse-inspector"),
    btnShowInspector: document.getElementById("btn-show-inspector"),
    inspectorContent: document.getElementById("inspector-content"),
    inspectorNodeType: document.getElementById("inspector-node-type"),
    statSystem: document.getElementById("stat-system"),
    statCategories: document.getElementById("stat-categories"),
    statItems: document.getElementById("stat-items"),
    statModgroups: document.getElementById("stat-modgroups"),
    statAudit: document.getElementById("stat-audit"),
    statAuditPill: document.getElementById("stat-audit-pill"),
    searchCount: document.getElementById("search-count"),
    searchMatches: document.getElementById("search-matches"),
    tabBtnInspector: document.getElementById("tab-btn-inspector"),
    tabBtnIssues: document.getElementById("tab-btn-issues"),
    tabContentInspector: document.getElementById("tab-content-inspector"),
    tabContentIssues: document.getElementById("tab-content-issues"),
    inspectorIssuesCount: document.getElementById("inspector-issues-count"),
    issuesSearchInput: document.getElementById("issues-search-input"),
    issuesFilterCount: document.getElementById("issues-filter-count"),
    issuesListContainer: document.getElementById("issues-list-container"),
    groupPosPriceBasis: document.getElementById("group-pos-price-basis"),
    toggleCashDiscount: document.getElementById("toggle-cash-discount"),
    cashDiscountContainer: document.getElementById("cash-discount-container"),
    cashDiscountPct: document.getElementById("cash-discount-pct"),
    cashDiscountMode: document.getElementById("cash-discount-mode"),
    cashDiscountDivisorLabel: document.getElementById("cash-discount-divisor-label"),
    statCashDiscountPill: document.getElementById("stat-cash-discount-pill"),
    statCashDiscountVal: document.getElementById("stat-cash-discount-val"),
    toastContainer: document.getElementById("toast-container"),
    btnExportExcel: document.getElementById("btn-export-excel"),
    btnBannerExport: document.getElementById("btn-banner-export"),
    exportModal: document.getElementById("export-modal"),
    btnCloseExportModal: document.getElementById("btn-close-export-modal"),
    btnCancelExport: document.getElementById("btn-cancel-export"),
    btnDoExport: document.getElementById("btn-do-export"),
    exportFilenameInput: document.getElementById("export-filename-input"),
    formatRadioClover: document.getElementById("format-radio-clover"),
    formatRadioKwickpos: document.getElementById("format-radio-kwickpos"),
    formatCardClover: document.getElementById("format-card-clover"),
    formatCardKwickpos: document.getElementById("format-card-kwickpos"),
    purposeRadioImport: document.getElementById("purpose-radio-import"),
    purposeRadioPrices: document.getElementById("purpose-radio-prices"),
    purposeCardImport: document.getElementById("purpose-card-import"),
    purposeCardPrices: document.getElementById("purpose-card-prices"),
    groupTargetPos: document.getElementById("group-target-pos"),
    targetPosLabel: document.getElementById("target-pos-label"),
    groupPriceSheetOptions: document.getElementById("group-price-sheet-options"),
    priceSheetHint: document.getElementById("price-sheet-hint"),
    priceBasisCardOrig: document.getElementById("price-basis-card-orig"),
    priceBasisCardCard: document.getElementById("price-basis-card-card"),
    priceBasisCardDesc: document.getElementById("price-basis-card-desc"),
    priceBasisRadioOrig: document.getElementById("price-basis-radio-orig"),
    priceBasisRadioCard: document.getElementById("price-basis-radio-card"),
    exportDiscountPct: document.getElementById("export-discount-pct"),
    exportDiscountMode: document.getElementById("export-discount-mode"),
    exportFormulaBanner: document.getElementById("export-formula-banner"),
    formulaPosBadge: document.getElementById("formula-pos-badge"),
    formulaExample: document.getElementById("formula-example"),
    formulaEquation: document.getElementById("formula-equation"),
  };

  // ------------------------------------------------------------------
  // 1. Initialization & System Loading
  // ------------------------------------------------------------------

  async function init() {
    loadCashDiscountSettings();
    bindEvents();
    setupDragAndDrop();
    await loadPosSystems();
  }

  function bindEvents() {
    elements.posSelect.addEventListener("change", (e) => {
      loadTree(e.target.value);
    });

    elements.btnRefresh.addEventListener("click", () => {
      if (state.currentSystem) {
        refreshTree(state.currentSystem);
      }
    });

    // File Import Button & Hidden File Input
    if (elements.btnImportFile && elements.fileInput) {
      elements.btnImportFile.addEventListener("click", () => {
        elements.fileInput.click();
      });
      elements.fileInput.addEventListener("change", (e) => {
        if (e.target.files && e.target.files.length > 0) {
          uploadMenuFile(e.target.files[0]);
        }
      });
    }

    if (elements.btnBannerChange && elements.fileInput) {
      elements.btnBannerChange.addEventListener("click", () => {
        elements.fileInput.click();
      });
    }

    elements.searchInput.addEventListener("input", (e) => {
      handleSearch(e.target.value);
    });

    elements.btnClearSearch.addEventListener("click", () => {
      elements.searchInput.value = "";
      handleSearch("");
      elements.searchInput.focus();
    });

    if (elements.expandDepthSelect) {
      elements.expandDepthSelect.addEventListener("change", (e) => {
        expandToLevel(e.target.value);
      });
    }

    elements.btnExpandAll.addEventListener("click", () => {
      const level = elements.expandDepthSelect ? elements.expandDepthSelect.value : "all";
      expandToLevel(level);
    });

    elements.btnCollapseAll.addEventListener("click", () => {
      expandToLevel("collapse");
    });

    if (elements.btnCollapseInspector) {
      elements.btnCollapseInspector.addEventListener("click", () => {
        toggleInspector(true);
      });
    }

    if (elements.btnShowInspector) {
      elements.btnShowInspector.addEventListener("click", () => {
        toggleInspector(false);
      });
    }

    // Excel Export Dialog Triggers
    if (elements.btnExportExcel) {
      elements.btnExportExcel.addEventListener("click", () => {
        openExportModal();
      });
    }

    if (elements.btnBannerExport) {
      elements.btnBannerExport.addEventListener("click", () => {
        openExportModal();
      });
    }

    if (elements.btnCloseExportModal) {
      elements.btnCloseExportModal.addEventListener("click", () => {
        closeExportModal();
      });
    }

    if (elements.btnCancelExport) {
      elements.btnCancelExport.addEventListener("click", () => {
        closeExportModal();
      });
    }

    if (elements.exportModal) {
      elements.exportModal.addEventListener("click", (e) => {
        if (e.target === elements.exportModal) {
          closeExportModal();
        }
      });
    }

    window.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && elements.exportModal && elements.exportModal.style.display !== "none") {
        closeExportModal();
      }
    });

    if (elements.btnDoExport) {
      elements.btnDoExport.addEventListener("click", () => {
        doExportExcel();
      });
    }

    if (elements.exportFilenameInput) {
      elements.exportFilenameInput.addEventListener("keydown", (e) => {
        if (e.key === "Enter") {
          e.preventDefault();
          doExportExcel();
        }
      });
    }

    // Format selection cards & radios
    const formatRadios = document.querySelectorAll('input[name="export-format"]');
    formatRadios.forEach((radio) => {
      radio.addEventListener("change", (e) => {
        setExportFormat(e.target.value);
      });
    });

    if (elements.formatCardClover) {
      elements.formatCardClover.addEventListener("click", () => {
        setExportFormat("clover");
      });
    }

    if (elements.formatCardKwickpos) {
      elements.formatCardKwickpos.addEventListener("click", () => {
        setExportFormat("kwickpos");
      });
    }

    // Export Purpose selection cards & radios
    const purposeRadios = document.querySelectorAll('input[name="export-purpose"]');
    purposeRadios.forEach((radio) => {
      radio.addEventListener("change", (e) => {
        setExportPurpose(e.target.value);
      });
    });

    if (elements.purposeCardImport) {
      elements.purposeCardImport.addEventListener("click", () => {
        setExportPurpose("pos_import");
      });
    }

    if (elements.purposeCardPrices) {
      elements.purposeCardPrices.addEventListener("click", () => {
        setExportPurpose("price_sheet");
      });
    }

    // Inspector & Issues Tabs Navigation
    if (elements.tabBtnInspector) {
      elements.tabBtnInspector.addEventListener("click", () => {
        switchInspectorTab("inspector");
      });
    }
    if (elements.tabBtnIssues) {
      elements.tabBtnIssues.addEventListener("click", () => {
        switchInspectorTab("issues");
      });
    }
    if (elements.statAuditPill) {
      elements.statAuditPill.style.cursor = "pointer";
      elements.statAuditPill.title = "Click to inspect all menu issues";
      elements.statAuditPill.addEventListener("click", () => {
        if (state.inspectorCollapsed) {
          toggleInspector(false);
        }
        switchInspectorTab("issues");
      });
    }
    if (elements.issuesSearchInput) {
      elements.issuesSearchInput.addEventListener("input", (e) => {
        filterIssues(e.target.value);
      });
    }

    // Export Modal Price Basis selection cards & radios
    const priceBasisRadios = document.querySelectorAll('input[name="export-price-basis"]');
    priceBasisRadios.forEach((radio) => {
      radio.addEventListener("change", (e) => {
        setExportPriceBasis(e.target.value);
      });
    });

    if (elements.priceBasisCardOrig) {
      elements.priceBasisCardOrig.addEventListener("click", () => {
        setExportPriceBasis("original");
      });
    }

    if (elements.priceBasisCardCard) {
      elements.priceBasisCardCard.addEventListener("click", () => {
        setExportPriceBasis("card");
      });
    }

    if (elements.exportDiscountPct) {
      elements.exportDiscountPct.addEventListener("input", () => {
        updateExportFormulaDisplay();
      });
      elements.exportDiscountPct.addEventListener("change", () => {
        updateExportFormulaDisplay();
      });
    }

    if (elements.exportDiscountMode) {
      elements.exportDiscountMode.addEventListener("change", () => {
        updateExportFormulaDisplay();
      });
    }

    // Cash Discount Dual Pricing Listeners
    if (elements.toggleCashDiscount) {
      elements.toggleCashDiscount.addEventListener("change", (e) => {
        state.cashDiscount.enabled = e.target.checked;
        if (elements.cashDiscountContainer) {
          elements.cashDiscountContainer.style.display = state.cashDiscount.enabled ? "inline-flex" : "none";
        }
        saveCashDiscountSettings();
        updateCashDiscountStatPill();
        refreshTreePriceDisplays();
        const isClover = isCloverDetected();
        const toastMsg = state.cashDiscount.enabled
          ? (isClover
              ? `Clover Dual Pricing enabled: Card = Orig / ${(1 - state.cashDiscount.percentage / 100).toFixed(2)}, Orig = Card × ${(1 - state.cashDiscount.percentage / 100).toFixed(2)}`
              : `Original Price enabled: Current prices divided by ${(1 + state.cashDiscount.percentage / 100).toFixed(2)}`)
          : "Original Price disabled: Current menu prices shown";
        showToast(toastMsg, "info");
      });
    }

    if (elements.cashDiscountPct) {
      const handlePctChange = () => {
        let val = parseInt(elements.cashDiscountPct.value, 10);
        if (isNaN(val) || val < 0) val = 0;
        if (val > 100) val = 100;
        state.cashDiscount.percentage = val;
        saveCashDiscountSettings();
        updateCashDiscountStatPill();
        refreshTreePriceDisplays();
      };
      elements.cashDiscountPct.addEventListener("input", handlePctChange);
      elements.cashDiscountPct.addEventListener("change", handlePctChange);
    }

    if (elements.cashDiscountMode) {
      elements.cashDiscountMode.addEventListener("change", (e) => {
        state.cashDiscount.mode = e.target.value;
        try {
          localStorage.setItem("menuviz_cash_discount_user_mode", "1");
        } catch (_) {}
        saveCashDiscountSettings();
        updateCashDiscountStatPill();
        refreshTreePriceDisplays();
        const isClover = isCloverDetected();
        const msg = isClover
          ? (state.cashDiscount.mode === "multiply"
              ? `Clover: Original → Card [orig / ${(1 - state.cashDiscount.percentage / 100).toFixed(2)}] active`
              : `Clover: Card → Original [card × ${(1 - state.cashDiscount.percentage / 100).toFixed(2)}] active`)
          : (state.cashDiscount.mode === "multiply"
              ? `Original Price → Card (+${state.cashDiscount.percentage}%) mode active`
              : `Card Price → Original Price (÷${(1 + state.cashDiscount.percentage / 100).toFixed(2)}) mode active`);
        showToast(msg, "info");
      });
    }
  }

  // ------------------------------------------------------------------
  // 1.2. Cash Discount / Dual Pricing Settings & Calculations
  // ------------------------------------------------------------------

  function loadCashDiscountSettings() {
    try {
      const saved = localStorage.getItem("menuviz_cash_discount");
      if (saved) {
        const parsed = JSON.parse(saved);
        state.cashDiscount.enabled = Boolean(parsed.enabled);
        if (typeof parsed.percentage === "number" && !isNaN(parsed.percentage) && parsed.percentage >= 0) {
          state.cashDiscount.percentage = Math.round(parsed.percentage);
        }
        if (parsed.mode === "multiply" || parsed.mode === "divide") {
          state.cashDiscount.mode = parsed.mode;
        }
      }
    } catch (_) {}

    if (elements.toggleCashDiscount) {
      elements.toggleCashDiscount.checked = state.cashDiscount.enabled;
    }
    if (elements.cashDiscountContainer) {
      elements.cashDiscountContainer.style.display = state.cashDiscount.enabled ? "inline-flex" : "none";
    }
    if (elements.cashDiscountPct) {
      elements.cashDiscountPct.value = state.cashDiscount.percentage;
    }
    if (elements.cashDiscountMode) {
      elements.cashDiscountMode.value = state.cashDiscount.mode;
    }
    updateCashDiscountStatPill();
  }

  function saveCashDiscountSettings() {
    try {
      localStorage.setItem("menuviz_cash_discount", JSON.stringify(state.cashDiscount));
    } catch (_) {}
  }

  function isCloverDetected() {
    const sys = (
      state.currentSystem ||
      (state.treeData && state.treeData.details && state.treeData.details.system) ||
      ""
    ).toLowerCase();
    return sys.includes("clover");
  }

  function updateCashDiscountStatPill() {
    const isMultiply = (state.cashDiscount.mode === "multiply");
    const isClover = isCloverDetected();
    const pct = state.cashDiscount.percentage;

    if (isClover) {
      // Clover Margin Formula:
      // Card Price = Original / (1 - percentage)
      // Original Price = Card * (1 - percentage)
      const marginFactor = 1 - (pct / 100);
      if (elements.cashDiscountDivisorLabel) {
        elements.cashDiscountDivisorLabel.textContent = isMultiply
          ? `%(÷${marginFactor.toFixed(2)})`
          : `%(×${marginFactor.toFixed(2)})`;
      }
      if (!elements.statCashDiscountPill || !elements.statCashDiscountVal) return;
      if (state.cashDiscount.enabled) {
        elements.statCashDiscountPill.style.display = "inline-flex";
        elements.statCashDiscountVal.textContent = isMultiply
          ? `÷${marginFactor.toFixed(2)}`
          : `×${marginFactor.toFixed(2)}`;
        elements.statCashDiscountPill.title = isMultiply
          ? `Clover Dual Pricing active: Card Price = Original Price ÷ ${marginFactor.toFixed(2)} [Orig / (1 - ${pct}%)]`
          : `Clover Dual Pricing active: Original Price = Card Price × ${marginFactor.toFixed(2)} [Card × (1 - ${pct}%)]`;
      } else {
        elements.statCashDiscountPill.style.display = "none";
      }
    } else {
      // KwickPOS & simple markup:
      // Card Price = Original * (1 + percentage)
      // Original Price = Card / (1 + percentage)
      const markupFactor = 1 + (pct / 100);
      if (elements.cashDiscountDivisorLabel) {
        elements.cashDiscountDivisorLabel.textContent = isMultiply
          ? `%(×${markupFactor.toFixed(2)})`
          : `%(÷${markupFactor.toFixed(2)})`;
      }
      if (!elements.statCashDiscountPill || !elements.statCashDiscountVal) return;
      if (state.cashDiscount.enabled) {
        elements.statCashDiscountPill.style.display = "inline-flex";
        elements.statCashDiscountVal.textContent = isMultiply
          ? `+${pct}%`
          : `÷${markupFactor.toFixed(2)}`;
        elements.statCashDiscountPill.title = isMultiply
          ? `Dual Pricing active: Card Price = Original Price × ${markupFactor.toFixed(2)} (+${pct}%)`
          : `Original Price active: Original Price = Current Menu Price ÷ ${markupFactor.toFixed(2)} (-${pct}%)`;
      } else {
        elements.statCashDiscountPill.style.display = "none";
      }
    }
  }

  function calculateSecondaryPrice(currentPrice) {
    if (typeof currentPrice !== "number" || isNaN(currentPrice)) return 0.0;
    const isClover = isCloverDetected();
    const pct = state.cashDiscount.percentage;

    if (isClover) {
      // Clover Margin Formula:
      // Original -> Card: original / (1 - percentage)
      // Card -> Original: card * (1 - percentage)
      const marginFactor = 1 - (pct / 100);
      if (state.cashDiscount.mode === "multiply") {
        if (marginFactor <= 0) return currentPrice;
        return Math.round((currentPrice / marginFactor) * 100) / 100;
      } else {
        return Math.round((currentPrice * marginFactor) * 100) / 100;
      }
    } else {
      // KwickPOS & simple markup:
      // Original -> Card: original * (1 + percentage)
      // Card -> Original: card / (1 + percentage)
      const markupFactor = 1 + (pct / 100);
      if (state.cashDiscount.mode === "multiply") {
        return Math.round(currentPrice * markupFactor * 100) / 100;
      } else {
        if (markupFactor <= 0) return currentPrice;
        return Math.round((currentPrice / markupFactor) * 100) / 100;
      }
    }
  }

  function calculateOriginalPrice(currentPrice) {
    return calculateSecondaryPrice(currentPrice);
  }

  function autoDetectPricingMode(tree) {
    if (!tree) return;
    try {
      if (localStorage.getItem("menuviz_cash_discount_user_mode") === "1") {
        return; // User has made an explicit choice, don't overwrite
      }
    } catch (_) {}

    let roundCount = 0;
    let totalPriced = 0;

    function checkNode(node) {
      if (node.details && typeof node.details.base_price === "number" && node.details.base_price > 0) {
        totalPriced++;
        const cents = Math.round((node.details.base_price * 100)) % 100;
        if ([0, 50, 99, 95, 49, 25, 75].includes(cents)) {
          roundCount++;
        }
      }
      if (node.children) {
        node.children.forEach(checkNode);
      }
    }
    checkNode(tree);

    if (totalPriced > 0) {
      const isRoundOriginal = (roundCount / totalPriced) >= 0.65;
      const detectedMode = isRoundOriginal ? "multiply" : "divide";
      state.cashDiscount.mode = detectedMode;
      if (elements.cashDiscountMode) {
        elements.cashDiscountMode.value = detectedMode;
      }
      updateCashDiscountStatPill();
    }
  }

  function refreshTreePriceDisplays() {
    if (!state.treeData) return;

    // Preserve IDs of currently opened <details> elements
    const openNodeIds = new Set();
    elements.treeContainer.querySelectorAll(".tree-node").forEach((nodeEl) => {
      const details = nodeEl.querySelector(":scope > details");
      if (details && details.open && nodeEl.dataset.nodeId) {
        openNodeIds.add(nodeEl.dataset.nodeId);
      }
    });

    // Re-render tree without resetting default expansion
    renderTree(state.treeData, false);

    // Restore expanded details
    openNodeIds.forEach((id) => {
      const nodeEl = elements.treeContainer.querySelector(`.tree-node[data-node-id="${id}"] > details`);
      if (nodeEl) nodeEl.open = true;
    });

    // Restore selected node styling & inspector view
    if (state.selectedNode) {
      const selectedEl = elements.treeContainer.querySelector(`.tree-node[data-node-id="${state.selectedNode.id}"]`);
      if (selectedEl) {
        const target = selectedEl.querySelector(":scope > details > summary") || selectedEl.querySelector(".tree-leaf") || selectedEl;
        target.classList.add("selected");
      }
      renderInspector(state.selectedNode);
    }
  }

  // ------------------------------------------------------------------
  // 1.5. Excel Export Modal & Download Logic
  // ------------------------------------------------------------------

  function getDefaultExportFilename(formatOrPurpose) {
    const today = new Date().toISOString().slice(0, 10).replace(/-/g, "");
    if (formatOrPurpose === "price_sheet") {
      return `Menu_Dual_Pricing_Price_Sheet_${today}.xlsx`;
    }
    const vendorLabel = (formatOrPurpose === "kwickpos") ? "KwickPOS" : "Clover";
    return `${vendorLabel}_Menu_Export_${today}.xlsx`;
  }

  function setExportPurpose(purpose) {
    const isPriceSheet = (purpose === "price_sheet");
    if (elements.purposeCardImport && elements.purposeCardPrices) {
      elements.purposeCardImport.classList.toggle("active", !isPriceSheet);
      elements.purposeCardPrices.classList.toggle("active", isPriceSheet);
    }
    if (elements.purposeRadioImport && elements.purposeRadioPrices) {
      elements.purposeRadioImport.checked = !isPriceSheet;
      elements.purposeRadioPrices.checked = isPriceSheet;
    }

    if (elements.groupTargetPos) {
      elements.groupTargetPos.style.display = "block";
    }
    if (elements.targetPosLabel) {
      elements.targetPosLabel.textContent = isPriceSheet
        ? "Target POS Format (Pricing Calculation):"
        : "Target POS Format:";
    }
    if (elements.groupPosPriceBasis) {
      elements.groupPosPriceBasis.style.display = isPriceSheet ? "none" : "block";
    }
    const currentPriceBasis = document.querySelector('input[name="export-price-basis"]:checked')?.value || "original";
    if (elements.groupPriceSheetOptions) {
      elements.groupPriceSheetOptions.style.display = (isPriceSheet || currentPriceBasis === "card") ? "block" : "none";
    }
    if (elements.priceSheetHint) {
      elements.priceSheetHint.style.display = isPriceSheet ? "block" : "none";
    }

    updateExportFormulaDisplay();

    // Auto-update filename to match new purpose if user hasn't typed a custom name
    if (elements.exportFilenameInput) {
      const currentVal = elements.exportFilenameInput.value.trim();
      const prevDefault = elements.exportFilenameInput.dataset.lastDefault;
      if (!currentVal || currentVal === prevDefault) {
        let newDefault = "";
        if (isPriceSheet) {
          newDefault = getDefaultExportFilename("price_sheet");
        } else {
          const selectedFormatRadio = document.querySelector('input[name="export-format"]:checked');
          const currentFmt = selectedFormatRadio ? selectedFormatRadio.value : "clover";
          newDefault = getDefaultExportFilename(currentFmt);
        }
        elements.exportFilenameInput.value = newDefault;
        elements.exportFilenameInput.dataset.lastDefault = newDefault;
      }
    }
  }

  function setExportFormat(format) {
    const isKwick = (format === "kwickpos");
    if (elements.formatCardClover && elements.formatCardKwickpos) {
      elements.formatCardClover.classList.toggle("active", !isKwick);
      elements.formatCardKwickpos.classList.toggle("active", isKwick);
    }
    if (elements.formatRadioClover && elements.formatRadioKwickpos) {
      elements.formatRadioClover.checked = !isKwick;
      elements.formatRadioKwickpos.checked = isKwick;
    }

    // Auto-update filename if it was unchanged from the previous default
    const isPriceSheet = (document.querySelector('input[name="export-purpose"]:checked')?.value === "price_sheet");
    if (!isPriceSheet && elements.exportFilenameInput) {
      const currentVal = elements.exportFilenameInput.value.trim();
      const prevDefault = elements.exportFilenameInput.dataset.lastDefault;
      if (!currentVal || currentVal === prevDefault) {
        const newDefault = getDefaultExportFilename(format);
        elements.exportFilenameInput.value = newDefault;
        elements.exportFilenameInput.dataset.lastDefault = newDefault;
      }
    }

    updateExportFormulaDisplay();
  }

  function setExportPriceBasis(basis) {
    const isCard = (basis === "card");
    if (elements.priceBasisCardOrig && elements.priceBasisCardCard) {
      elements.priceBasisCardOrig.classList.toggle("active", !isCard);
      elements.priceBasisCardCard.classList.toggle("active", isCard);
    }
    if (elements.priceBasisRadioOrig && elements.priceBasisRadioCard) {
      elements.priceBasisRadioOrig.checked = !isCard;
      elements.priceBasisRadioCard.checked = isCard;
    }

    const isPriceSheet = (document.querySelector('input[name="export-purpose"]:checked')?.value === "price_sheet");
    if (elements.groupPriceSheetOptions) {
      elements.groupPriceSheetOptions.style.display = (isPriceSheet || isCard) ? "block" : "none";
    }
    if (elements.priceSheetHint) {
      elements.priceSheetHint.style.display = isPriceSheet ? "block" : "none";
    }

    updateExportFormulaDisplay();
  }

  function updateExportFormulaDisplay() {
    const purpose = document.querySelector('input[name="export-purpose"]:checked')?.value || "pos_import";
    const isPriceSheet = (purpose === "price_sheet");
    const currentPriceBasis = document.querySelector('input[name="export-price-basis"]:checked')?.value || "original";

    // Format selected on Target POS radio (now available for both POS Import and Price Sheet)
    const selectedFormatRadio = document.querySelector('input[name="export-format"]:checked');
    const format = selectedFormatRadio ? selectedFormatRadio.value : "clover";
    const isClover = (format !== "kwickpos");

    // Percentage & Mode
    let pctVal = parseFloat(elements.exportDiscountPct?.value || "4");
    if (isNaN(pctVal) || pctVal < 0) pctVal = 4.0;
    const mode = (elements.exportDiscountMode?.value || "multiply");
    const isMultiply = (mode !== "divide");

    // Compute equation details
    let badgeText = "";
    let equationHtml = "";
    let exampleText = "";
    let basisDescText = "";

    if (isClover) {
      // Clover Margin Formula
      const marginFactor = Math.max(0.01, 1 - (pctVal / 100));
      const factorStr = marginFactor.toFixed(2);
      badgeText = "🍀 Clover POS Margin Formula";
      if (isMultiply) {
        // Original -> Card: card = orig / (1 - pct)
        const sampleCard = (10.0 / marginFactor).toFixed(2);
        equationHtml = `Card Price = Original Price ÷ (1 - ${(pctVal / 100).toFixed(2)}) = <strong>Original Price ÷ ${factorStr}</strong>`;
        exampleText = `Sample: $10.00 cash → $${sampleCard} card`;
        basisDescText = `Clover margin: Original ÷ ${factorStr}`;
      } else {
        // Card -> Original: orig = card * (1 - pct)
        const sampleOrig = (10.42 * marginFactor).toFixed(2);
        equationHtml = `Original Price = Card Price × (1 - ${(pctVal / 100).toFixed(2)}) = <strong>Card Price × ${factorStr}</strong>`;
        exampleText = `Sample: $10.42 card → $${sampleOrig} cash`;
        basisDescText = `Clover margin: Card × ${factorStr}`;
      }
    } else {
      // KwickPOS Markup Formula
      const markupFactor = 1 + (pctVal / 100);
      const factorStr = markupFactor.toFixed(2);
      badgeText = "⚡ KwickPOS Markup Formula";
      if (isMultiply) {
        // Original -> Card: card = orig * (1 + pct)
        const sampleCard = (10.0 * markupFactor).toFixed(2);
        equationHtml = `Card Price = Original Price × (1 + ${(pctVal / 100).toFixed(2)}) = <strong>Original Price × ${factorStr}</strong>`;
        exampleText = `Sample: $10.00 cash → $${sampleCard} card`;
        basisDescText = `KwickPOS markup: Original × ${factorStr}`;
      } else {
        // Card -> Original: orig = card / (1 + pct)
        const sampleOrig = (10.40 / markupFactor).toFixed(2);
        equationHtml = `Original Price = Card Price ÷ (1 + ${(pctVal / 100).toFixed(2)}) = <strong>Card Price ÷ ${factorStr}</strong>`;
        exampleText = `Sample: $10.40 card → $${sampleOrig} cash`;
        basisDescText = `KwickPOS markup: Card ÷ ${factorStr}`;
      }
    }

    if (elements.priceBasisCardDesc) {
      elements.priceBasisCardDesc.textContent = basisDescText;
    }

    if (elements.formulaPosBadge) {
      elements.formulaPosBadge.textContent = badgeText;
    }
    if (elements.formulaExample) {
      elements.formulaExample.textContent = exampleText;
    }
    if (elements.formulaEquation) {
      elements.formulaEquation.innerHTML = `Formula: ${equationHtml}`;
    }

    if (elements.exportFormulaBanner) {
      elements.exportFormulaBanner.classList.toggle("kwickpos-theme", !isClover);
      elements.exportFormulaBanner.style.display = (isPriceSheet || currentPriceBasis === "card") ? "flex" : "none";
    }
  }

  function openExportModal() {
    if (!elements.exportModal) return;

    // Detect format based on active tree system
    const currentSys = (state.currentSystem || (state.treeData && state.treeData.details && state.treeData.details.system) || "").toLowerCase();
    const isKwick = currentSys.includes("kwick");
    const initialFormat = isKwick ? "kwickpos" : "clover";

    // Reset price basis to original default with active highlights
    setExportPriceBasis("original");

    // Sync dual pricing values with current state
    if (elements.exportDiscountPct) {
      elements.exportDiscountPct.value = state.cashDiscount.percentage;
    }
    if (elements.exportDiscountMode) {
      elements.exportDiscountMode.value = state.cashDiscount.mode;
    }

    setExportFormat(initialFormat);
    setExportPurpose("pos_import");
    updateExportFormulaDisplay();

    elements.exportModal.style.display = "flex";

    // Focus and select the filename base (before .xlsx)
    setTimeout(() => {
      if (elements.exportFilenameInput) {
        elements.exportFilenameInput.focus();
        const dotIndex = elements.exportFilenameInput.value.lastIndexOf(".");
        if (dotIndex > 0) {
          elements.exportFilenameInput.setSelectionRange(0, dotIndex);
        } else {
          elements.exportFilenameInput.select();
        }
      }
    }, 60);
  }

  function closeExportModal() {
    if (elements.exportModal) {
      elements.exportModal.style.display = "none";
    }
  }

  async function doExportExcel() {
    const selectedPurposeRadio = document.querySelector('input[name="export-purpose"]:checked');
    const isPriceSheet = (selectedPurposeRadio && selectedPurposeRadio.value === "price_sheet");

    const selectedFormatRadio = document.querySelector('input[name="export-format"]:checked');
    const selectedFormat = selectedFormatRadio ? selectedFormatRadio.value : "clover";

    const selectedPriceBasisRadio = document.querySelector('input[name="export-price-basis"]:checked');
    const priceBasis = selectedPriceBasisRadio ? selectedPriceBasisRadio.value : "original";

    let filename = elements.exportFilenameInput ? elements.exportFilenameInput.value.trim() : "";
    if (!filename) {
      filename = isPriceSheet ? getDefaultExportFilename("price_sheet") : getDefaultExportFilename(selectedFormat);
    }

    // Enforce .xlsx extension
    if (!filename.toLowerCase().endsWith(".xlsx") && !filename.toLowerCase().endsWith(".xls")) {
      filename += ".xlsx";
    }

    const btn = elements.btnDoExport;
    const originalText = btn ? btn.innerHTML : "📥 Download Excel File";

    let discountPct = 4;
    if (elements.exportDiscountPct) {
      const parsed = parseInt(elements.exportDiscountPct.value, 10);
      if (!isNaN(parsed) && parsed >= 0) discountPct = parsed;
    }

    const discountMode = elements.exportDiscountMode ? elements.exportDiscountMode.value : "multiply";

    try {
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = isPriceSheet
          ? `<span>⏳ Exporting Dual Price Sheet (${selectedFormat === "kwickpos" ? "KwickPOS" : "Clover"})...</span>`
          : `<span>⏳ Exporting ${selectedFormat === "kwickpos" ? "KwickPOS" : "Clover"} Excel...</span>`;
      }

      const payload = {
        system_id: state.currentSystem,
        filename: filename,
        tree: state.treeData,
        export_type: isPriceSheet ? "price_sheet" : "pos_import",
        format: selectedFormat,
        price_basis: priceBasis,
        cash_discount_pct: discountPct,
        cash_discount_mode: discountMode,
      };

      const response = await fetch("/api/export/excel", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });

      if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        throw new Error(errorData.error || `Export failed with status ${response.status}`);
      }

      // Download binary Excel blob directly in browser
      const blob = await response.blob();

      // If browser supports File System Access API, prompt user with native "Save As" dialog
      if (typeof window.showSaveFilePicker === "function") {
        try {
          const handle = await window.showSaveFilePicker({
            suggestedName: filename,
            types: [
              {
                description: "Excel Spreadsheet (*.xlsx)",
                accept: {
                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"],
                },
              },
            ],
          });
          const writable = await handle.createWritable();
          await writable.write(blob);
          await writable.close();

          showToast(`Saved "${handle.name || filename}" successfully!`, "success");
          closeExportModal();
          return;
        } catch (pickerErr) {
          if (pickerErr.name === "AbortError") {
            // User cancelled the Save dialog
            return;
          }
          // If permission denied or restricted context, fall through to anchor download
        }
      }

      // Fallback: standard browser download
      const downloadUrl = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = downloadUrl;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(downloadUrl);

      showToast(`Exported "${filename}" successfully!`, "success");
      closeExportModal();
    } catch (err) {
      showToast(`Export failed: ${err.message}`, "error");
    } finally {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = originalText;
      }
    }
  }

  // ------------------------------------------------------------------
  // 2. Drag & Drop File Upload Handling
  // ------------------------------------------------------------------

  function setupDragAndDrop() {
    let dragCounter = 0;

    window.addEventListener("dragenter", (e) => {
      e.preventDefault();
      dragCounter++;
      if (elements.dropOverlay) {
        elements.dropOverlay.style.display = "flex";
      }
    });

    window.addEventListener("dragleave", (e) => {
      e.preventDefault();
      dragCounter--;
      if (dragCounter <= 0 && elements.dropOverlay) {
        elements.dropOverlay.style.display = "none";
        dragCounter = 0;
      }
    });

    window.addEventListener("dragover", (e) => {
      e.preventDefault();
    });

    window.addEventListener("drop", (e) => {
      e.preventDefault();
      dragCounter = 0;
      if (elements.dropOverlay) {
        elements.dropOverlay.style.display = "none";
      }

      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
        const file = e.dataTransfer.files[0];
        uploadMenuFile(file);
      }
    });
  }

  async function uploadMenuFile(file) {
    if (!file) return;

    const validExtensions = [".xlsx", ".xls"];
    const ext = file.name.substring(file.name.lastIndexOf(".")).toLowerCase();
    if (!validExtensions.includes(ext)) {
      showToast(`Invalid file type "${file.name}". Please upload an Excel .xlsx or .xls file.`, "error");
      return;
    }

    const originalBtnText = elements.btnImportFile ? elements.btnImportFile.innerHTML : "";
    if (elements.btnImportFile) {
      elements.btnImportFile.innerHTML = "⏳ Detecting Format...";
      elements.btnImportFile.disabled = true;
    }
    showToast(`Analyzing workbook format for "${file.name}"...`, "info");
    showLoading();

    const formData = new FormData();
    formData.append("file", file);

    try {
      const response = await fetch("/api/upload", {
        method: "POST",
        body: formData,
      });

      const result = await response.json();
      if (!response.ok) {
        throw new Error(result.error || result.message || `Upload failed (status ${response.status})`);
      }

      // Add to select options if not present
      let optionExists = false;
      for (let i = 0; i < elements.posSelect.options.length; i++) {
        if (elements.posSelect.options[i].value === result.system_id) {
          optionExists = true;
          break;
        }
      }

      const icon = result.vendor === "clover" ? "🍀" : result.vendor === "kwickpos" ? "⚡" : "📋";
      if (!optionExists) {
        const newOption = document.createElement("option");
        newOption.value = result.system_id;
        newOption.textContent = `${icon} ${result.vendor_name} (${result.filename})`;
        elements.posSelect.insertBefore(newOption, elements.posSelect.firstChild);
      }

      // Store in state.systems
      const newSysObj = {
        id: result.system_id,
        name: `${result.vendor_name} (${result.filename})`,
        vendor: result.vendor,
        display_name: result.vendor_name,
        original_filename: result.filename,
        is_uploaded: true,
      };
      state.systems = [newSysObj, ...state.systems.filter((s) => s.id !== result.system_id)];

      elements.posSelect.value = result.system_id;
      state.currentSystem = result.system_id;
      state.treeData = result.tree;
      state.selectedNode = null;
      clearInspector();

      updateVendorBanner(newSysObj, result.detection);
      updateStatsBar(result.tree);
      renderTree(result.tree);

      const confidencePct = Math.round((result.confidence || 1.0) * 100);
      showToast(
        `Auto-detected as ${result.vendor_name} (${confidencePct}% match). Menu loaded!`,
        "success"
      );
    } catch (err) {
      showToast(err.message, "error");
      showEmptyState(`Upload error: ${err.message}`);
    } finally {
      if (elements.btnImportFile) {
        elements.btnImportFile.innerHTML = originalBtnText || "📂 Import Menu File";
        elements.btnImportFile.disabled = false;
      }
      if (elements.fileInput) {
        elements.fileInput.value = "";
      }
    }
  }

  function updateVendorBanner(systemInfo, detection = null) {
    if (!elements.vendorBanner) return;

    elements.vendorBanner.style.display = "flex";
    elements.vendorBanner.classList.remove("vendor-banner-clover", "vendor-banner-kwickpos");

    const vendor = (systemInfo && systemInfo.vendor) || (detection && detection.vendor) || "clover";
    const isClover = vendor === "clover";
    const isKwick = vendor === "kwickpos";

    if (isClover) {
      elements.vendorBanner.classList.add("vendor-banner-clover");
      if (elements.vendorBannerIcon) elements.vendorBannerIcon.textContent = "🍀";
      if (elements.vendorBannerTitle) elements.vendorBannerTitle.textContent = "Clover POS";
    } else if (isKwick) {
      elements.vendorBanner.classList.add("vendor-banner-kwickpos");
      if (elements.vendorBannerIcon) elements.vendorBannerIcon.textContent = "⚡";
      if (elements.vendorBannerTitle) elements.vendorBannerTitle.textContent = "KwickPOS";
    } else {
      if (elements.vendorBannerIcon) elements.vendorBannerIcon.textContent = "📋";
      if (elements.vendorBannerTitle) elements.vendorBannerTitle.textContent = (systemInfo && systemInfo.name) || "POS Menu";
    }

    if (detection && typeof detection.confidence === "number") {
      if (elements.vendorBannerConfidence) {
        elements.vendorBannerConfidence.style.display = "inline-block";
        elements.vendorBannerConfidence.textContent = `${Math.round(detection.confidence * 100)}% Match`;
      }
      if (elements.vendorBannerBadge) {
        elements.vendorBannerBadge.textContent = "Auto-Detected";
      }
    } else {
      if (elements.vendorBannerConfidence) {
        elements.vendorBannerConfidence.style.display = "inline-block";
        elements.vendorBannerConfidence.textContent = "100% Match";
      }
      if (elements.vendorBannerBadge) {
        elements.vendorBannerBadge.textContent = (systemInfo && systemInfo.is_uploaded) ? "Imported File" : "Standard Export";
      }
    }

    const filename =
      (detection && detection.filename) ||
      (systemInfo && (systemInfo.original_filename || systemInfo.default_filename || systemInfo.name)) ||
      "";
    if (elements.vendorBannerSubtitle) {
      elements.vendorBannerSubtitle.textContent = `Active File: ${filename}`;
    }
  }

  // ------------------------------------------------------------------
  // 3. Systems Loading & Tree Data
  // ------------------------------------------------------------------

  async function loadPosSystems() {
    try {
      const response = await fetch("/api/pos-systems");
      const data = await response.json();
      const systems = data.systems || [];
      state.systems = systems;

      elements.posSelect.innerHTML = "";

      if (systems.length === 0) {
        elements.posSelect.innerHTML = '<option value="">No POS systems found</option>';
        showEmptyState("No POS export files found. Click 'Import Menu File' above to load an Excel workbook.");
        return;
      }

      systems.forEach((sys) => {
        const option = document.createElement("option");
        option.value = sys.id;
        const icon = sys.vendor === "clover" ? "🍀" : sys.vendor === "kwickpos" ? "⚡" : "📋";
        option.textContent = `${icon} ${sys.name}`;
        elements.posSelect.appendChild(option);
      });

      // Default to the first available system
      const initialSystem = systems[0].id;
      elements.posSelect.value = initialSystem;
      await loadTree(initialSystem);
    } catch (err) {
      showToast(`Failed to load POS systems list: ${err.message}`, "error");
      showEmptyState("Could not connect to the backend API.");
    }
  }

  async function loadTree(systemId) {
    state.currentSystem = systemId;
    state.selectedNode = null;
    clearInspector();
    showLoading();

    const sysInfo = state.systems.find((s) => s.id === systemId) || {
      id: systemId,
      name: systemId,
      vendor: systemId.includes("kwick") ? "kwickpos" : "clover",
    };
    updateVendorBanner(sysInfo);

    try {
      const response = await fetch(`/api/tree/${systemId}`);
      if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        throw new Error(errorData.error || `HTTP ${response.status}`);
      }

      const tree = await response.json();
      state.treeData = tree;
      updateStatsBar(tree);
      renderTree(tree);
      showToast(`Loaded ${tree.name || systemId}`, "success");
    } catch (err) {
      showEmptyState(`Error loading menu tree: ${err.message}`);
      showToast(err.message, "error");
    }
  }

  async function refreshTree(systemId) {
    const originalText = elements.btnRefresh.textContent;
    elements.btnRefresh.textContent = "⏳ Re-parsing...";
    elements.btnRefresh.disabled = true;

    try {
      const response = await fetch(`/api/refresh/${systemId}`, { method: "POST" });
      const result = await response.json();

      if (!response.ok) {
        throw new Error(result.error || `Refresh failed with status ${response.status}`);
      }

      state.treeData = result.tree;
      state.selectedNode = null;
      clearInspector();
      updateStatsBar(result.tree);
      renderTree(result.tree);
      showToast(result.message || "Workbook re-parsed and tree refreshed!", "success");
    } catch (err) {
      showToast(err.message, "error");
    } finally {
      elements.btnRefresh.textContent = originalText;
      elements.btnRefresh.disabled = false;
    }
  }

  // ------------------------------------------------------------------
  // 2.7. Live Audit Engine & Issue Management (Client-Side)
  // ------------------------------------------------------------------

  function auditTextGrammar(fieldName, text, addWarning) {
    if (!text || typeof text !== "string") return;
    const val = text.trim();
    if (!val) return;

    // 1. Unbalanced brackets / parentheses / unclosed quotes
    const pairs = [["(", ")"], ["[", "]"], ["{", "}"]];
    for (const [openB, closeB] of pairs) {
      const cOpen = (val.match(new RegExp("\\" + openB, "g")) || []).length;
      const cClose = (val.match(new RegExp("\\" + closeB, "g")) || []).length;
      if (cOpen !== cClose) {
        addWarning(
          "GRAMMAR_OR_SPELLING_WARNING",
          `${fieldName} '${val}': Unbalanced '${openB}${closeB}' brackets (${cOpen} open vs ${cClose} close).`,
          "warning"
        );
      }
    }
    if ((val.match(/"/g) || []).length % 2 !== 0) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Unclosed double quotation mark '\"'.`,
        "warning"
      );
    }

    // 2. Consecutive repeated identical words
    const enDup = val.match(/\b([a-zA-Z]{2,})\s+\1\b/i);
    if (enDup) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Repeated consecutive word '${enDup[1]}'.`,
        "warning"
      );
    }
    const krDup = val.match(/([가-힣]{2,})\s+\1/);
    if (krDup) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Repeated consecutive Korean word '${krDup[1]}'.`,
        "warning"
      );
    }

    // 3. Excessive repeated punctuation (e.g. ",,", ";;", "??", "!!")
    if (/([,;:?!]){2,}/.test(val)) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Consecutive duplicate punctuation detected.`,
        "warning"
      );
    }

    // 4. Incomplete Korean Hangul (standalone Jamo like "치킨ㄱ" or repeated Jamo like "ㅋㅋㅋㅋ")
    const jamoMatch = val.match(/[\u3131-\u318e]/);
    if (jamoMatch) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Uncomposed standalone Korean character (Jamo '${jamoMatch[0]}') detected.`,
        "warning"
      );
    } else {
      const repeatedJamo = val.match(/([ㄱ-ㅎㅏ-ㅣ])\1+/);
      if (repeatedJamo) {
        addWarning(
          "GRAMMAR_OR_SPELLING_WARNING",
          `${fieldName} '${val}': Informal Korean consonant/vowel repetition detected.`,
          "warning"
        );
      }
    }

    // 5. Excessive repeated letters / elongation (3+ identical letters, e.g. "Cooool", "aaaaa")
    const elongatedMatch = val.match(/([a-zA-Z가-힣])\1{2,}/i);
    if (elongatedMatch) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Excessive repeated characters '${elongatedMatch[0]}' (potential typo or elongation).`,
        "warning"
      );
    }

    // 6. Obvious placeholder / testing text or keyboard mashing (e.g. "gibberish", "asdfghjk", "zxcvbnm", "ㅁㄴㅇㄹ")
    const placeholderMatch = val.match(/\b(gibberish|placeholder|dummy)\b/i);
    if (placeholderMatch) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Test or placeholder text '${placeholderMatch[0]}' detected.`,
        "warning"
      );
    }
    const keyboardWalk = val.match(/(asdfgh|qwertyui|zxcvbnm|ㅁㄴㅇㄹ|ㅂㅈㄷㄱ)/i);
    if (keyboardWalk) {
      addWarning(
        "GRAMMAR_OR_SPELLING_WARNING",
        `${fieldName} '${val}': Potential keyboard-mashing sequence detected in '${keyboardWalk[0]}'.`,
        "warning"
      );
    }

    // 7. Common Korean restaurant menu typos
    const koreanTypos = {
      "찌게": "찌개",
      "감밥": "김밥",
      "떡복이": "떡볶이",
      "떡복기": "떡볶이",
      "떡볶기": "떡볶이",
      "육계장": "육개장",
      "복음밥": "볶음밥",
      "덥밥": "덮밥",
      "갈국수": "칼국수",
      "비빕밥": "비빔밥"
    };
    for (const [typo, correction] of Object.entries(koreanTypos)) {
      if (val.includes(typo)) {
        addWarning(
          "GRAMMAR_OR_SPELLING_WARNING",
          `${fieldName} '${val}': Common Korean typo '${typo}' detected (suggested spelling: '${correction}').`,
          "warning"
        );
      }
    }

    // 8. Common English restaurant menu typos
    const englishTypos = [
      [/\b([sS])andwitch(es)?\b/, "Sandwich"],
      [/\b([tT])omatos\b/, "Tomatoes"],
      [/\b([pP])otatos\b/, "Potatoes"],
      [/\b([bB])everge(s)?\b/, "Beverage"],
      [/\b([bB])evarag(es)?\b/, "Beverage"],
      [/\b([cC])heeze\b/, "Cheese"],
      [/\b([aA])petizer(s)?\b/, "Appetizer"],
      [/\b([dD])esert(s)?\b/, "Dessert"],
      [/\b([cC])hiken\b/, "Chicken"],
      [/\b([bB])urgar(s)?\b/, "Burger"],
      [/\b([eE])ntre\b/, "Entree"],
      [/\b([sS])ource\b/, "Sauce"],
      [/\b([rR])estaraunt\b/, "Restaurant"],
      [/\b([rR])esturant\b/, "Restaurant"],
      [/\b([cC])offe\b/, "Coffee"],
      [/\b([eE])xpresso\b/, "Espresso"],
      [/\b([sS])peical\b/, "Special"],
      [/\b([fF])rys\b/, "Fries"],
      [/\b([oO])mlet(e)?\b/, "Omelet"],
      [/\b([nN])oodels\b/, "Noodles"],
      [/\b([bB])arbeque\b/, "Barbecue"],
    ];
    for (const [re, suggestion] of englishTypos) {
      const match = val.match(re);
      if (match) {
        addWarning(
          "GRAMMAR_OR_SPELLING_WARNING",
          `${fieldName} '${val}': Possible English spelling error '${match[0]}' (suggested spelling: '${suggestion}').`,
          "warning"
        );
      }
    }
  }

  const DYNAMIC_AUDIT_CODES = new Set([
    "GRAMMAR_OR_SPELLING_WARNING",
    "MISSING_PRINTER_ROUTING",
    "POSSIBLE_MISSING_MODIFIERS",
    "MODIFIER_EXCEEDS_BASE_PRICE",
  ]);

  function recheckNodeAudits(node) {
    if (!node) return;
    const details = node.details || (node.details = {});
    const ignoredSigs = details.ignored_signatures || details.ignored_warnings || [];

    // Retain existing non-dynamic warnings (from server / other rules)
    const existingNonDynamic = (details.audit_warnings || []).filter(w => !DYNAMIC_AUDIT_CODES.has(w.code));
    const newWarnings = [...existingNonDynamic];
    const newErrors = existingNonDynamic.map(w => w.code);

    function addWarning(code, message, severity = "warning") {
      const sig = `${code}:${message}`;
      if (ignoredSigs.includes(sig)) {
        return;
      }
      if (!newErrors.includes(code)) {
        newErrors.push(code);
      }
      if (!newWarnings.some(w => w.code === code && w.message === message)) {
        newWarnings.push({ code, message, severity });
      }
    }

    // 1. Grammar checks on text fields
    auditTextGrammar("Name", node.name || "", addWarning);
    auditTextGrammar("Alternate Name", node.alt_name || "", addWarning);
    const desc = details.description || details.Description;
    if (desc) {
      auditTextGrammar("Description", desc, addWarning);
    }

    const currentSys = (state.currentSystem || (state.treeData && state.treeData.details && state.treeData.details.system) || "").toLowerCase();
    const isKwick = currentSys.includes("kwick");
    const nodeType = (node.type || "").toLowerCase();

    // 2. Item-specific rules
    if (nodeType === "item") {
      // Kitchen / KDS Printer Routing Check
      if (!isKwick) {
        const printers = details.printers || [];
        if (!Array.isArray(printers) || printers.length === 0) {
          addWarning(
            "MISSING_PRINTER_ROUTING",
            `No kitchen printers or KDS routing stations configured for '${node.name || "Item"}'. Orders placed on POS will not print or display in the kitchen.`,
            "error"
          );
        }
      }

      // Combo integrity check
      const combinedName = `${node.name || ""} ${node.alt_name || ""}`;
      const hasComboKeyword = /(combo|set|choice|selection|custom|platter|bundle|option|세트|콤보)/i.test(combinedName);
      const hasModGroups = Array.isArray(node.children) && node.children.some(c => (c.type || "").toLowerCase() === "modifier_group");
      if (hasComboKeyword && !hasModGroups) {
        addWarning(
          "POSSIBLE_MISSING_MODIFIERS",
          `Item name '${node.name || "Item"}' indicates a combo, set, or choice, but zero modifier groups are linked. Cashiers may be unable to capture choices.`,
          "warning"
        );
      }

      // Recheck children modifiers if item base price changed
      const basePrice = typeof details.base_price === "number" ? details.base_price : 0;
      if (Array.isArray(node.children)) {
        node.children.forEach(mg => {
          if (Array.isArray(mg.children)) {
            mg.children.forEach(mod => {
              mod.parentItemBasePrice = basePrice;
              recheckNodeAudits(mod);
              updateTreeNodeDOM(mod);
            });
          }
        });
      }
    }

    // 3. Modifier-specific rules
    if (nodeType === "modifier") {
      const modPrice = parseFloat(details.price) || 0;
      const parentBase = parseFloat(node.parentItemBasePrice) || 0;
      if (parentBase > 0 && modPrice > parentBase) {
        addWarning(
          "MODIFIER_EXCEEDS_BASE_PRICE",
          `Modifier '${node.name || "Option"}' price ($${modPrice.toFixed(2)}) exceeds parent item base price ($${parentBase.toFixed(2)}).`,
          "warning"
        );
      }
    }

    // Update node details
    details.audit_warnings = newWarnings;
    details.errors = newErrors;
  }

  function dismissWarningForNode(node, code, message) {
    if (!node) return;
    const details = node.details || (node.details = {});
    const dismissed = details.dismissed_warnings || (details.dismissed_warnings = []);
    const ignoredSigs = details.ignored_signatures || (details.ignored_signatures = []);

    const currentWarnings = details.audit_warnings || [];
    const remainingWarnings = [];

    currentWarnings.forEach((w) => {
      const isMatch = message ? (w.code === code && w.message === message) : (w.code === code);
      if (isMatch) {
        if (!dismissed.some(d => d.code === w.code && d.message === w.message)) {
          dismissed.push({ code: w.code, message: w.message, severity: w.severity || "warning" });
        }
        const sig = `${w.code}:${w.message}`;
        if (!ignoredSigs.includes(sig)) ignoredSigs.push(sig);
      } else {
        remainingWarnings.push(w);
      }
    });

    // If details.errors had error codes without audit_warnings objects
    if (currentWarnings.length === 0 && Array.isArray(details.errors)) {
      if (details.errors.includes(code)) {
        const msg = message || `Issue flagged: ${code}`;
        if (!dismissed.some(d => d.code === code && d.message === msg)) {
          dismissed.push({ code: code, message: msg, severity: "warning" });
        }
        const sig = `${code}:${msg}`;
        if (!ignoredSigs.includes(sig)) ignoredSigs.push(sig);
      }
    }

    details.audit_warnings = remainingWarnings;
    details.errors = remainingWarnings.map(w => w.code).filter((v, i, a) => a.indexOf(v) === i);
    details.ignored_warnings = ignoredSigs;

    updateTreeNodeDOM(node);
    updateInspectorAuditBox(node);
    recalculateTreeAuditSummary(state.treeData);
    populateIssuesTab(state.treeData);
    showToast(`Warning dismissed: ${code}`, "info");
  }

  function clearAllWarningsForNode(node) {
    if (!node) return;
    const details = node.details || (node.details = {});
    const dismissed = details.dismissed_warnings || (details.dismissed_warnings = []);
    const ignoredSigs = details.ignored_signatures || (details.ignored_signatures = []);

    const warnings = details.audit_warnings || [];
    warnings.forEach((w) => {
      if (!dismissed.some(d => d.code === w.code && d.message === w.message)) {
        dismissed.push({ code: w.code, message: w.message, severity: w.severity || "warning" });
      }
      const sig = `${w.code}:${w.message}`;
      if (!ignoredSigs.includes(sig)) ignoredSigs.push(sig);
    });

    const errs = details.errors || [];
    errs.forEach((errCode) => {
      if (!warnings.some(w => w.code === errCode)) {
        const msg = `Issue flagged: ${errCode}`;
        if (!dismissed.some(d => d.code === errCode)) {
          dismissed.push({ code: errCode, message: msg, severity: "warning" });
        }
        const sig = `${errCode}:${msg}`;
        if (!ignoredSigs.includes(sig)) ignoredSigs.push(sig);
      }
    });

    details.audit_warnings = [];
    details.errors = [];
    details.ignored_warnings = ignoredSigs;

    updateTreeNodeDOM(node);
    updateInspectorAuditBox(node);
    recalculateTreeAuditSummary(state.treeData);
    populateIssuesTab(state.treeData);
    showToast(`All warnings cleared for "${node.name || 'node'}"`, "success");
  }

  function restoreIgnoredWarningsForNode(node) {
    if (!node) return;
    const details = node.details || {};
    const dismissed = details.dismissed_warnings || [];
    const currentWarnings = details.audit_warnings || [];

    // Restore all previously dismissed warnings back into audit_warnings
    dismissed.forEach((w) => {
      if (!currentWarnings.some(cw => cw.code === w.code && cw.message === w.message)) {
        currentWarnings.push(w);
      }
    });

    details.audit_warnings = currentWarnings;
    details.errors = currentWarnings.map(w => w.code).filter((v, i, a) => a.indexOf(v) === i);

    // Clear dismissed and ignored lists completely
    details.dismissed_warnings = [];
    details.ignored_signatures = [];
    details.ignored_warnings = [];

    // Recheck dynamic node audits so current field values are refreshed
    recheckNodeAudits(node);

    updateTreeNodeDOM(node);
    updateInspectorAuditBox(node);
    recalculateTreeAuditSummary(state.treeData);
    populateIssuesTab(state.treeData);
    showToast(`Restored warnings for "${node.name || 'node'}"`, "info");
  }

  function recalculateTreeAuditSummary(treeRoot) {
    if (!treeRoot) return;
    let totalIssues = 0;
    let itemsAudited = 0;
    let itemsWithIssues = 0;
    const issueCounts = {};

    function tally(node) {
      if (!node) return;
      const errs = node.details?.errors || [];
      if (errs.length > 0) {
        errs.forEach(err => {
          issueCounts[err] = (issueCounts[err] || 0) + 1;
          totalIssues++;
        });
        if ((node.type || "").toLowerCase() === "item") {
          itemsWithIssues++;
        }
      }
      if ((node.type || "").toLowerCase() === "item") {
        itemsAudited++;
      }
      if (Array.isArray(node.children)) {
        node.children.forEach(tally);
      }
    }

    tally(treeRoot);

    const rootDetails = treeRoot.details || (treeRoot.details = {});
    rootDetails.audit_summary = {
      total_issues: totalIssues,
      items_audited: itemsAudited,
      items_with_issues: itemsWithIssues,
      issue_counts: issueCounts,
    };

    updateStatsBar(treeRoot);
  }

  function renderAuditBoxElement(node) {
    const details = node.details || {};
    const errors = details.errors || [];
    const warnings = details.audit_warnings || [];
    const dismissed = details.dismissed_warnings || [];

    if (errors.length === 0 && dismissed.length === 0) {
      return null;
    }

    const auditBox = document.createElement("div");
    auditBox.className = "inspector-audit-box";

    // Box Header
    const boxHeader = document.createElement("div");
    boxHeader.className = "inspector-audit-box-header";
    boxHeader.innerHTML = `<h4>⚠️ Audit Warnings (${errors.length})</h4>`;

    if (errors.length > 0) {
      const clearAllBtn = document.createElement("button");
      clearAllBtn.type = "button";
      clearAllBtn.className = "btn-clear-node-warnings";
      clearAllBtn.textContent = "✕ Clear All";
      clearAllBtn.title = "Clear / ignore all warnings on this node";
      clearAllBtn.addEventListener("click", () => {
        clearAllWarningsForNode(node);
      });
      boxHeader.appendChild(clearAllBtn);
    }
    auditBox.appendChild(boxHeader);

    if (warnings.length > 0) {
      warnings.forEach((w) => {
        const sevClass = w.severity === "error" ? "sev-error" : "sev-warning";
        const item = document.createElement("div");
        item.className = "audit-warning-item";

        const itemHeader = document.createElement("div");
        itemHeader.className = "audit-warning-header";

        const titleGroup = document.createElement("div");
        titleGroup.className = "audit-warning-title-group";
        titleGroup.innerHTML = `
          <span class="audit-warning-code">${escapeHtml(w.code)}</span>
          <span class="audit-warning-sev ${sevClass}">${escapeHtml(w.severity)}</span>
        `;

        const ignoreBtn = document.createElement("button");
        ignoreBtn.type = "button";
        ignoreBtn.className = "btn-dismiss-warning";
        ignoreBtn.textContent = "✕ Ignore";
        ignoreBtn.title = "Ignore / Remove this warning";
        ignoreBtn.addEventListener("click", () => {
          dismissWarningForNode(node, w.code, w.message);
        });

        itemHeader.appendChild(titleGroup);
        itemHeader.appendChild(ignoreBtn);

        const msgDiv = document.createElement("div");
        msgDiv.className = "audit-warning-msg";
        msgDiv.textContent = w.message;

        item.appendChild(itemHeader);
        item.appendChild(msgDiv);
        auditBox.appendChild(item);
      });
    } else if (errors.length > 0) {
      errors.forEach((errCode) => {
        const item = document.createElement("div");
        item.className = "audit-warning-item";

        const itemHeader = document.createElement("div");
        itemHeader.className = "audit-warning-header";

        const titleGroup = document.createElement("div");
        titleGroup.className = "audit-warning-title-group";
        titleGroup.innerHTML = `
          <span class="audit-warning-code">${escapeHtml(errCode)}</span>
        `;

        const ignoreBtn = document.createElement("button");
        ignoreBtn.type = "button";
        ignoreBtn.className = "btn-dismiss-warning";
        ignoreBtn.textContent = "✕ Ignore";
        ignoreBtn.title = "Ignore / Remove this warning";
        ignoreBtn.addEventListener("click", () => {
          dismissWarningForNode(node, errCode, "");
        });

        itemHeader.appendChild(titleGroup);
        itemHeader.appendChild(ignoreBtn);

        item.appendChild(itemHeader);
        auditBox.appendChild(item);
      });
    }

    // Restore notice if any warnings were ignored on this node
    if (dismissed.length > 0) {
      const notice = document.createElement("div");
      notice.className = "audit-ignored-notice";
      notice.innerHTML = `<span>✓ ${dismissed.length} warning(s) ignored</span>`;

      const restoreBtn = document.createElement("button");
      restoreBtn.type = "button";
      restoreBtn.className = "btn-restore-warnings";
      restoreBtn.textContent = "⟲ Restore";
      restoreBtn.title = "Restore all ignored warnings for this node";
      restoreBtn.addEventListener("click", () => {
        restoreIgnoredWarningsForNode(node);
      });

      notice.appendChild(restoreBtn);
      auditBox.appendChild(notice);
    }

    return auditBox;
  }

  function updateInspectorAuditBox(node) {
    if (!node || state.selectedNode !== node) return;
    const existingAuditBox = elements.inspectorContent.querySelector(".inspector-audit-box");
    const newAuditBox = renderAuditBoxElement(node);

    if (existingAuditBox && newAuditBox) {
      existingAuditBox.replaceWith(newAuditBox);
    } else if (existingAuditBox && !newAuditBox) {
      existingAuditBox.remove();
    } else if (!existingAuditBox && newAuditBox) {
      const titleSection = elements.inspectorContent.querySelector(".inspector-title-section");
      if (titleSection) {
        titleSection.parentElement.insertBefore(newAuditBox, titleSection);
      } else {
        elements.inspectorContent.prepend(newAuditBox);
      }
    }
  }

  function handleNodeFieldEditLive(node) {
    if (!node) return;
    // Only update live visual labels during typing - do NOT run audit checks or clear issues while editing
    const treeNodeEl = (node._runtimeId ? document.getElementById(node._runtimeId) : null)
      || elements.treeContainer.querySelector(`.tree-node[data-node-id="${node.id}"]`);
    if (treeNodeEl) {
      treeNodeEl.dataset.nodeName = (node.name || "").toLowerCase();
      treeNodeEl.dataset.nodeAlt = (node.alt_name || "").toLowerCase();
      const targetRow = treeNodeEl.querySelector("summary") || treeNodeEl.querySelector(".tree-leaf");
      if (targetRow) {
        let labelEl = targetRow.querySelector(".node-label");
        if (labelEl) {
          labelEl.textContent = node.name || "Unnamed";
          if (node.alt_name && node.alt_name !== node.name) {
            const altSpan = document.createElement("span");
            altSpan.className = "node-alt-name";
            altSpan.textContent = ` (${node.alt_name})`;
            labelEl.appendChild(altSpan);
          }
        }
      }
    }
  }

  function handleNodeFieldCommitted(node) {
    if (!node) return;
    // User moved away from the edit field - run test logic and check if errors still occur
    recheckNodeAudits(node);
    updateTreeNodeDOM(node);
    updateInspectorAuditBox(node);
    recalculateTreeAuditSummary(state.treeData);
    populateIssuesTab(state.treeData);
    triggerSaveStatusFlash();
  }

  const handleNodeFieldChange = handleNodeFieldCommitted;

  // ------------------------------------------------------------------
  // 2.8. Inspector & Issues Tab Interface
  // ------------------------------------------------------------------

  function switchInspectorTab(tabName) {
    const isInspector = (tabName === "inspector");
    if (elements.tabBtnInspector && elements.tabBtnIssues) {
      elements.tabBtnInspector.classList.toggle("active", isInspector);
      elements.tabBtnInspector.setAttribute("aria-selected", isInspector ? "true" : "false");
      elements.tabBtnIssues.classList.toggle("active", !isInspector);
      elements.tabBtnIssues.setAttribute("aria-selected", !isInspector ? "true" : "false");
    }
    if (elements.tabContentInspector && elements.tabContentIssues) {
      elements.tabContentInspector.style.display = isInspector ? "flex" : "none";
      elements.tabContentInspector.classList.toggle("active", isInspector);
      elements.tabContentIssues.style.display = isInspector ? "none" : "flex";
      elements.tabContentIssues.classList.toggle("active", !isInspector);
    }
    if (!isInspector && elements.issuesSearchInput) {
      elements.issuesSearchInput.focus();
    }
  }

  function populateIssuesTab(rootNode) {
    state.allIssues = [];
    if (!rootNode) {
      renderIssuesList([]);
      return;
    }

    function collectNodeIssues(node, pathSegments) {
      if (!node) return;
      const details = node.details || {};
      const errors = details.errors || [];
      const warnings = details.audit_warnings || [];
      const currentPath = pathSegments.join(" › ");

      if (warnings.length > 0) {
        warnings.forEach((w) => {
          state.allIssues.push({
            node: node,
            runtimeId: node._runtimeId,
            nodeType: node.type || "node",
            nodeName: node.name || "Unnamed",
            path: currentPath,
            code: w.code || "WARNING",
            message: w.message || "Audit warning",
            severity: w.severity || "warning",
          });
        });
      } else if (errors.length > 0) {
        errors.forEach((errCode) => {
          state.allIssues.push({
            node: node,
            runtimeId: node._runtimeId,
            nodeType: node.type || "node",
            nodeName: node.name || "Unnamed",
            path: currentPath,
            code: errCode,
            message: `Issue flagged: ${errCode}`,
            severity: errCode.includes("ERROR") || errCode.includes("MISSING") ? "error" : "warning",
          });
        });
      }

      if (Array.isArray(node.children)) {
        node.children.forEach((child) => {
          const nextSegments = node.name ? [...pathSegments, node.name] : [...pathSegments];
          collectNodeIssues(child, nextSegments);
        });
      }
    }

    if (Array.isArray(rootNode.children)) {
      rootNode.children.forEach((cat) => {
        collectNodeIssues(cat, []);
      });
    }

    if (elements.inspectorIssuesCount) {
      elements.inspectorIssuesCount.textContent = state.allIssues.length;
    }

    if (elements.issuesSearchInput && elements.issuesSearchInput.value.trim()) {
      filterIssues(elements.issuesSearchInput.value.trim());
    } else {
      renderIssuesList(state.allIssues);
    }
  }

  function renderIssuesList(issues) {
    if (!elements.issuesListContainer) return;
    elements.issuesListContainer.innerHTML = "";

    if (!issues || issues.length === 0) {
      elements.issuesListContainer.innerHTML = `
        <div class="empty-inspector">
          <div class="empty-icon">✅</div>
          <h3>No Issues Found</h3>
          <p>All items and modifier groups conform to business logic and grammar rules.</p>
        </div>
      `;
      if (elements.issuesFilterCount) {
        elements.issuesFilterCount.textContent = "0 issues";
      }
      return;
    }

    if (elements.issuesFilterCount) {
      elements.issuesFilterCount.textContent = `${issues.length} issue${issues.length === 1 ? '' : 's'}`;
    }

    const fragment = document.createDocumentFragment();
    issues.forEach((issue) => {
      const card = document.createElement("div");
      card.className = `issue-card ${issue.severity === 'error' ? 'severity-error' : ''}`;
      card.dataset.runtimeId = issue.runtimeId;

      const header = document.createElement("div");
      header.className = "issue-card-header";

      const titleGroup = document.createElement("div");
      titleGroup.className = "issue-card-title-group";

      const typeBadge = document.createElement("span");
      typeBadge.className = `issue-card-type badge badge-${issue.nodeType}`;
      typeBadge.textContent = issue.nodeType;

      const title = document.createElement("span");
      title.className = "issue-card-title";
      title.textContent = issue.nodeName;

      titleGroup.appendChild(typeBadge);
      titleGroup.appendChild(title);

      const actions = document.createElement("div");
      actions.className = "issue-card-actions";

      const sev = document.createElement("span");
      sev.className = `audit-warning-sev ${issue.severity === 'error' ? 'sev-error' : 'sev-warning'}`;
      sev.textContent = issue.severity;

      const dismissBtn = document.createElement("button");
      dismissBtn.type = "button";
      dismissBtn.className = "btn-issue-dismiss";
      dismissBtn.textContent = "✕ Dismiss";
      dismissBtn.title = "Ignore / Dismiss this issue";
      dismissBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        dismissWarningForNode(issue.node, issue.code, issue.message);
      });

      actions.appendChild(sev);
      actions.appendChild(dismissBtn);

      header.appendChild(titleGroup);
      header.appendChild(actions);
      card.appendChild(header);

      if (issue.path) {
        const pathEl = document.createElement("div");
        pathEl.className = "issue-card-path";
        pathEl.textContent = `📍 ${issue.path}`;
        card.appendChild(pathEl);
      }

      const msg = document.createElement("div");
      msg.className = "issue-card-msg";
      msg.textContent = issue.message;
      card.appendChild(msg);

      const code = document.createElement("div");
      code.className = "issue-card-code";
      code.textContent = issue.code;
      card.appendChild(code);

      card.addEventListener("click", () => {
        navigateToIssueNode(issue);
      });

      fragment.appendChild(card);
    });

    elements.issuesListContainer.appendChild(fragment);
  }

  function filterIssues(query) {
    const q = (query || "").trim().toLowerCase();
    if (!q) {
      renderIssuesList(state.allIssues);
      if (elements.issuesFilterCount) {
        elements.issuesFilterCount.textContent = `${state.allIssues.length} issues`;
      }
      return;
    }
    const filtered = state.allIssues.filter((iss) => {
      return (
        (iss.nodeName && iss.nodeName.toLowerCase().includes(q)) ||
        (iss.code && iss.code.toLowerCase().includes(q)) ||
        (iss.message && iss.message.toLowerCase().includes(q)) ||
        (iss.path && iss.path.toLowerCase().includes(q)) ||
        (iss.nodeType && iss.nodeType.toLowerCase().includes(q))
      );
    });
    renderIssuesList(filtered);
    if (elements.issuesFilterCount) {
      elements.issuesFilterCount.textContent = `${filtered.length} of ${state.allIssues.length}`;
    }
  }

  function navigateToIssueNode(issue) {
    if (!issue || !issue.runtimeId) return;

    if (state.inspectorCollapsed) {
      toggleInspector(false);
    }

    const targetElement = document.getElementById(issue.runtimeId);
    if (targetElement) {
      // Expand all parent <details> in tree
      let parent = targetElement.parentElement;
      while (parent && parent !== elements.treeContainer) {
        if (parent.tagName === "DETAILS") {
          parent.open = true;
        }
        parent = parent.parentElement;
      }

      // Smooth scroll to the node
      targetElement.scrollIntoView({ behavior: "smooth", block: "center" });

      // Highlight & select node
      const clickable = targetElement.querySelector(".tree-leaf") || targetElement.querySelector("summary") || targetElement;
      selectNode(issue.node, clickable);

      // Switch to Node Inspector tab for immediate inspection/editing
      switchInspectorTab("inspector");
      showToast(`Navigated to "${issue.nodeName}"`, "info");
    }
  }

  // ------------------------------------------------------------------
  // 3. Tree Rendering Engine
  // ------------------------------------------------------------------

  let runtimeIdCounter = 0;

  function renderTree(rootNode, defaultOpen = true) {
    if (!elements.treeContainer) return;
    runtimeIdCounter = 0;
    autoDetectPricingMode(rootNode);
    elements.treeContainer.innerHTML = "";
    if (!rootNode || !rootNode.children || rootNode.children.length === 0) {
      showEmptyState("The selected POS export does not contain any categories.");
      populateIssuesTab(null);
      return;
    }

    const fragment = document.createDocumentFragment();

    // Render Level 1: Categories
    rootNode.children.forEach((categoryNode) => {
      const catElement = createTreeNodeElement(categoryNode, "category");
      fragment.appendChild(catElement);
    });

    elements.treeContainer.appendChild(fragment);

    // Expand top-level categories by default for easy initial browsing (if defaultOpen)
    if (defaultOpen) {
      const topCategories = elements.treeContainer.querySelectorAll(":scope > .tree-node > details");
      topCategories.forEach((catDetails, idx) => {
        if (idx < 3) catDetails.open = true; // Open first 3 categories
      });
    }

    // Populate Issues Tab with all issues across the tree
    populateIssuesTab(rootNode);
  }

  function createPricePill(node) {
    if (!node || !node.details) return null;

    const cdActive = state.cashDiscount.enabled;
    const cdPct = state.cashDiscount.percentage;

    // 1. For Item nodes: print base price if it exists (> 0). If it does not, do not print it.
    if (typeof node.details.base_price === "number" && node.details.base_price > 0) {
      const menuBase = node.details.base_price;
      const pill = document.createElement("span");

      if (cdActive) {
        const isMultiply = (state.cashDiscount.mode === "multiply");
        const isClover = isCloverDetected();
        const factor = isClover ? (1 - (cdPct / 100)) : (1 + (cdPct / 100));
        const factorDesc = isClover ? `× ${factor.toFixed(2)}` : `÷ ${factor.toFixed(2)}`;
        const secondBase = calculateSecondaryPrice(menuBase);
        pill.className = "node-price-pill node-dual-price-pill";
        if (isMultiply) {
          pill.innerHTML = `
            <span class="cash-price" title="Original Cash Price">&dollar;${menuBase.toFixed(2)}</span>
            <span class="card-price-divider">/</span>
            <span class="card-price" title="Card Price (+${cdPct}%)">💳 &dollar;${secondBase.toFixed(2)}</span>
          `;
          pill.title = `Original (Cash): $${menuBase.toFixed(2)} | Card (+${cdPct}%): $${secondBase.toFixed(2)}`;
        } else {
          pill.innerHTML = `
            <span class="cash-price" title="Original Price (Current ${factorDesc})">💵 &dollar;${secondBase.toFixed(2)}</span>
            <span class="card-price-divider">/</span>
            <span class="card-price" title="Current Menu Price">&dollar;${menuBase.toFixed(2)}</span>
          `;
          pill.title = `Original Price: $${secondBase.toFixed(2)} (Current $${menuBase.toFixed(2)} ${factorDesc}) | Current Menu Price: $${menuBase.toFixed(2)}`;
        }
      } else {
        pill.className = "node-price-pill";
        pill.textContent = `$${menuBase.toFixed(2)}`;
        pill.title = `Base Price: $${menuBase.toFixed(2)}`;
      }
      return pill;
    }

    // 2. For Modifier / Choice nodes:
    const isModifier = (node.type === "modifier");
    const hasPriceField = (typeof node.details.price === "number");

    if (isModifier || hasPriceField) {
      const modCashPrice = (hasPriceField && node.details.price > 0) ? node.details.price : 0.0;
      const groupHasPricedChoice = Boolean(node.groupHasPricedChoice);
      const itemBasePrice = typeof node.parentItemBasePrice === "number" ? node.parentItemBasePrice : null;

      // Show price if:
      // a) Choice has a surcharge (> 0)
      // b) OR at least one other choice in the same group has a price (> 0), so $0 options remain visible with final price
      if (modCashPrice > 0 || groupHasPricedChoice) {
        const pill = document.createElement("span");

        if (cdActive) {
          const isMultiply = (state.cashDiscount.mode === "multiply");
          const isClover = isCloverDetected();
          const factor = isClover ? (1 - (cdPct / 100)) : (1 + (cdPct / 100));
          const factorDesc = isClover ? `×${factor.toFixed(2)}` : `÷${factor.toFixed(2)}`;
          const secondModPrice = calculateSecondaryPrice(modCashPrice);
          pill.className = "node-price-pill node-mod-price-pill node-dual-price-pill node-mod-dual-pill";

          if (itemBasePrice !== null) {
            const currentFinal = itemBasePrice + modCashPrice;
            const secondFinal = calculateSecondaryPrice(currentFinal);
            if (isMultiply) {
              pill.innerHTML = `
                <span class="cash-price" title="Original Option & Final">+&dollar;${modCashPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${currentFinal.toFixed(2)})</span></span>
                <span class="card-price-divider">/</span>
                <span class="card-price" title="Card Option & Final (+${cdPct}%)">💳 +&dollar;${secondModPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${secondFinal.toFixed(2)})</span></span>
              `;
              pill.title = `Original: +$${modCashPrice.toFixed(2)} (Total $${currentFinal.toFixed(2)}) | Card (+${cdPct}%): +$${secondModPrice.toFixed(2)} (Total $${secondFinal.toFixed(2)})`;
            } else {
              pill.innerHTML = `
                <span class="cash-price" title="Original Option & Final (${factorDesc})">💵 +&dollar;${secondModPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${secondFinal.toFixed(2)})</span></span>
                <span class="card-price-divider">/</span>
                <span class="card-price" title="Current Menu Option & Final">+&dollar;${modCashPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${currentFinal.toFixed(2)})</span></span>
              `;
              pill.title = `Original: +$${secondModPrice.toFixed(2)} (Total $${secondFinal.toFixed(2)}) | Current: +$${modCashPrice.toFixed(2)} (Total $${currentFinal.toFixed(2)})`;
            }
          } else {
            if (isMultiply) {
              pill.innerHTML = `
                <span class="cash-price" title="Original Option Surcharge">+&dollar;${modCashPrice.toFixed(2)}</span>
                <span class="card-price-divider">/</span>
                <span class="card-price" title="Card Option Surcharge (+${cdPct}%)">💳 +&dollar;${secondModPrice.toFixed(2)}</span>
              `;
              pill.title = `Option Surcharge: Original +$${modCashPrice.toFixed(2)} | Card (+${cdPct}%): +$${secondModPrice.toFixed(2)}`;
            } else {
              pill.innerHTML = `
                <span class="cash-price" title="Original Option Surcharge (${factorDesc})">💵 +&dollar;${secondModPrice.toFixed(2)}</span>
                <span class="card-price-divider">/</span>
                <span class="card-price" title="Current Option Surcharge">+&dollar;${modCashPrice.toFixed(2)}</span>
              `;
              pill.title = `Option Surcharge: Original +$${secondModPrice.toFixed(2)} | Current +$${modCashPrice.toFixed(2)}`;
            }
          }
        } else {
          pill.className = "node-price-pill node-mod-price-pill";
          if (itemBasePrice !== null) {
            const finalPrice = itemBasePrice + modCashPrice;
            pill.innerHTML = `+&dollar;${modCashPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${finalPrice.toFixed(2)})</span>`;
            pill.title = `Option: +$${modCashPrice.toFixed(2)} | Final Item Price: $${finalPrice.toFixed(2)} (Base $${itemBasePrice.toFixed(2)} + $${modCashPrice.toFixed(2)})`;
          } else {
            pill.textContent = `+$${modCashPrice.toFixed(2)}`;
            pill.title = `Option Surcharge: +$${modCashPrice.toFixed(2)}`;
          }
        }
        return pill;
      }
    }

    return null;
  }

  function createPrinterPill(node) {
    if (!node || !node.details || !Array.isArray(node.details.printers) || node.details.printers.length === 0) {
      return null;
    }
    const printPill = document.createElement("span");
    printPill.className = "node-printer-pill";
    printPill.textContent = `🖨️ ${node.details.printers.join(", ")}`;
    printPill.title = `Printers: ${node.details.printers.join(", ")}`;
    return printPill;
  }


  // ------------------------------------------------------------------
  // Inspector Collapse & Node Editing Helpers
  // ------------------------------------------------------------------

  function toggleInspector(collapsed) {
    state.inspectorCollapsed = collapsed;
    if (elements.workspace) {
      elements.workspace.classList.toggle("inspector-collapsed", collapsed);
    }
    if (elements.btnShowInspector) {
      elements.btnShowInspector.style.display = collapsed ? "inline-flex" : "none";
    }
    if (!collapsed && state.selectedNode) {
      renderInspector(state.selectedNode);
    }
  }

  function createExpandedInfo(node) {
    const container = document.createElement("div");
    container.className = "node-expanded-info";
    const type = (node.type || "").toLowerCase();
    const details = node.details || {};

    if (type === "category") {
      const childCount = Array.isArray(node.children) ? node.children.length : 0;
      container.innerHTML += `<span class="exp-tag">📦 <strong>${childCount}</strong> Items</span>`;
      if (details.menu_name) {
        container.innerHTML += `<span class="exp-tag">📋 <strong>${escapeHtml(details.menu_name)}</strong></span>`;
      }
    } else if (type === "item") {
      if (details.sku) {
        container.innerHTML += `<span class="exp-tag exp-tag-sku">🏷️ ${escapeHtml(details.sku)}</span>`;
      }
      if (typeof details.cost === "number" && details.cost > 0) {
        container.innerHTML += `<span class="exp-tag">Cost: <strong>$${details.cost.toFixed(2)}</strong></span>`;
      }
      if (details.taxable !== undefined) {
        container.innerHTML += `<span class="exp-tag">${details.taxable !== false ? 'Taxable' : 'Non-tax'}</span>`;
      }
      if (details.extra_fields) {
        const entries = Object.entries(details.extra_fields);
        entries.slice(0, 3).forEach(([k, v]) => {
          if (v !== null && v !== undefined && v !== "") {
            container.innerHTML += `<span class="exp-tag exp-tag-extra" title="${escapeHtml(k)}: ${escapeHtml(String(v))}">${escapeHtml(k)}: <strong>${escapeHtml(String(v))}</strong></span>`;
          }
        });
      }
    } else if (type === "modifier_group") {
      const minVal = details.min_select !== null && details.min_select !== undefined ? details.min_select : 0;
      const maxVal = details.max_select !== null && details.max_select !== undefined ? details.max_select : "∞";
      container.innerHTML += `<span class="exp-tag exp-tag-rule">Min: <strong>${minVal}</strong>, Max: <strong>${maxVal}</strong></span>`;
      if (details.auto_popup) {
        container.innerHTML += `<span class="exp-tag">⚡ Auto-Popup</span>`;
      }
      const choiceCount = Array.isArray(node.children) ? node.children.length : 0;
      container.innerHTML += `<span class="exp-tag"><strong>${choiceCount}</strong> Options</span>`;
    } else if (type === "modifier") {
      if (details.max_qty !== null && details.max_qty !== undefined && details.max_qty > 1) {
        container.innerHTML += `<span class="exp-tag">Max: <strong>${details.max_qty}</strong></span>`;
      }
      if (details.required_qty !== null && details.required_qty !== undefined && details.required_qty > 0) {
        container.innerHTML += `<span class="exp-tag">Req: <strong>${details.required_qty}</strong></span>`;
      }
      if (details.extra_fields) {
        const entries = Object.entries(details.extra_fields);
        entries.slice(0, 2).forEach(([k, v]) => {
          if (v !== null && v !== undefined && v !== "") {
            container.innerHTML += `<span class="exp-tag exp-tag-extra" title="${escapeHtml(k)}: ${escapeHtml(String(v))}">${escapeHtml(k)}: <strong>${escapeHtml(String(v))}</strong></span>`;
          }
        });
      }
    }

    return container;
  }

  let saveFlashTimer = null;
  function triggerSaveStatusFlash() {
    const statusEl = document.getElementById("inspector-save-status");
    if (!statusEl) return;
    statusEl.textContent = "✓ Saved";
    statusEl.classList.add("saved-flash");
    clearTimeout(saveFlashTimer);
    saveFlashTimer = setTimeout(() => {
      statusEl.classList.remove("saved-flash");
      statusEl.textContent = "✓ Live Editable";
    }, 700);
  }

  function updateTreeNodeDOM(node) {
    if (!node || !node.id) return;
    const treeNodeEl = (node._runtimeId ? document.getElementById(node._runtimeId) : null)
      || elements.treeContainer.querySelector(`.tree-node[data-node-id="${node.id}"]`);
    if (!treeNodeEl) return;

    treeNodeEl.dataset.nodeName = (node.name || "").toLowerCase();
    treeNodeEl.dataset.nodeAlt = (node.alt_name || "").toLowerCase();

    const targetRow = treeNodeEl.querySelector("summary") || treeNodeEl.querySelector(".tree-leaf");
    if (!targetRow) return;

    // 1. Update label & alt name
    let labelEl = targetRow.querySelector(".node-label");
    if (labelEl) {
      labelEl.textContent = node.name || "Unnamed";
      if (node.alt_name && node.alt_name !== node.name) {
        const altSpan = document.createElement("span");
        altSpan.className = "node-alt-name";
        altSpan.textContent = ` (${node.alt_name})`;
        labelEl.appendChild(altSpan);
      }
    }

    // 2. Update price pill
    const oldPricePill = targetRow.querySelector(".node-price-pill");
    const newPricePill = createPricePill(node);
    if (oldPricePill && newPricePill) {
      oldPricePill.replaceWith(newPricePill);
    } else if (oldPricePill && !newPricePill) {
      oldPricePill.remove();
    } else if (!oldPricePill && newPricePill) {
      if (labelEl && labelEl.nextSibling) {
        targetRow.insertBefore(newPricePill, labelEl.nextSibling);
      } else {
        targetRow.appendChild(newPricePill);
      }
    }

    // 3. Update printer pill
    const oldPrinterPill = targetRow.querySelector(".node-printer-pill");
    const newPrinterPill = createPrinterPill(node);
    if (oldPrinterPill && newPrinterPill) {
      oldPrinterPill.replaceWith(newPrinterPill);
    } else if (oldPrinterPill && !newPrinterPill) {
      oldPrinterPill.remove();
    } else if (!oldPrinterPill && newPrinterPill) {
      targetRow.appendChild(newPrinterPill);
    }

    // 4. Update expanded info
    const oldExp = targetRow.querySelector(".node-expanded-info");
    const newExp = createExpandedInfo(node);
    if (oldExp) {
      oldExp.replaceWith(newExp);
    } else {
      targetRow.appendChild(newExp);
    }

    // 5. Update audit issues pill
    const oldAuditPill = targetRow.querySelector(".node-audit-pill");
    const errors = node.details?.errors || [];
    if (errors.length > 0) {
      const newAuditPill = document.createElement("span");
      newAuditPill.className = "node-audit-pill";
      newAuditPill.innerHTML = `⚠️ ${errors.length}`;
      newAuditPill.title = `Audit issues: ${errors.join(", ")}`;
      if (oldAuditPill) {
        oldAuditPill.replaceWith(newAuditPill);
      } else {
        targetRow.appendChild(newAuditPill);
      }
    } else if (oldAuditPill) {
      oldAuditPill.remove();
    }
  }

  function getExcelColumnSchema(system, nodeType) {
    const sys = (system || "").toLowerCase();
    const isKwick = sys.includes("kwick");
    const t = (nodeType || "").toLowerCase();

    if (isKwick) {
      if (t === "category") {
        return {
          sheet: "Category",
          fields: [
            { key: "name", label: "Category Name", type: "text" },
            { key: "alt_name", label: "Category Alt Name", type: "text" },
            { key: "menu_name", label: "Menu Name", type: "text" },
            { key: "menu_alt_name", label: "Menu Alt Name", type: "text" },
          ]
        };
      }
      if (t === "item") {
        return {
          sheet: "Items",
          fields: [
            { key: "name", label: "Item Name", type: "text" },
            { key: "alt_name", label: "Item Alt Name", type: "text" },
            { key: "price", label: "Price", type: "currency" },
            { key: "cost", label: "Cost", type: "currency" },
            { key: "sku", label: "Short Name", type: "text" },
            { key: "taxable", label: "Taxable", type: "boolean" },
            { key: "discountable", label: "Discountable", type: "boolean" },
          ]
        };
      }
      if (t === "modifier_group") {
        return {
          sheet: "Global Modifiers",
          fields: [
            { key: "name", label: "Group Name", type: "text" },
            { key: "alt_name", label: "Group Alt Name", type: "text" },
            { key: "min_select", label: "Min", type: "number" },
            { key: "max_select", label: "Max", type: "number" },
          ]
        };
      }
      if (t === "modifier") {
        return {
          sheet: "Global Modifiers",
          fields: [
            { key: "name", label: "Modifier Name", type: "text" },
            { key: "alt_name", label: "Modifier Alt Name", type: "text" },
            { key: "price", label: "Price", type: "currency" },
          ]
        };
      }
    }

    // Clover POS (or default)
    if (t === "category") {
      return {
        sheet: "Categories",
        fields: [
          { key: "name", label: "Category Name", type: "text" },
          { key: "alt_name", label: "Alternate Name", type: "text" },
        ]
      };
    }
    if (t === "item") {
      return {
        sheet: "Items",
        fields: [
          { key: "name", label: "Name", type: "text" },
          { key: "alt_name", label: "Alternate Name", type: "text" },
          { key: "price", label: "Price", type: "currency" },
          { key: "cost", label: "Cost", type: "currency" },
          { key: "sku", label: "SKU", type: "text" },
          { key: "printers", label: "Printer Labels", type: "text", placeholder: "e.g. KDS, Kitchen" },
          { key: "taxable", label: "Default tax rates?", type: "boolean" },
        ]
      };
    }
    if (t === "modifier_group") {
      return {
        sheet: "Modifier Groups",
        fields: [
          { key: "name", label: "Modifier Group Name", type: "text" },
          { key: "auto_popup", label: "Pop up Automatically?", type: "boolean" },
        ]
      };
    }
    if (t === "modifier") {
      return {
        sheet: "Modifier Groups",
        fields: [
          { key: "name", label: "Modifier", type: "text" },
          { key: "price", label: "Price", type: "currency" },
          { key: "required_qty", label: "Required Quantity", type: "number" },
          { key: "max_qty", label: "Max Quantity", type: "number" },
        ]
      };
    }

    return {
      sheet: "Sheet1",
      fields: [
        { key: "name", label: "Name", type: "text" },
        { key: "alt_name", label: "Alternate Name", type: "text" },
        { key: "price", label: "Price", type: "currency" },
      ]
    };
  }

  function createTreeNodeElement(node, tierType, parentContext = {}) {
    const hasChildren = node.children && node.children.length > 0;
    const runtimeId = "treenode-" + (++runtimeIdCounter);
    node._runtimeId = runtimeId;
    const wrapper = document.createElement("div");
    wrapper.id = runtimeId;
    wrapper.className = "tree-node";
    wrapper.dataset.nodeId = node.id || runtimeId;
    wrapper.dataset.nodeType = node.type || tierType;
    wrapper.dataset.nodeName = (node.name || "").toLowerCase();
    wrapper.dataset.nodeAlt = (node.alt_name || "").toLowerCase();

    // Attach parent item context to node for inspector & pricing calculations
    if (parentContext.itemBasePrice !== undefined) {
      node.parentItemBasePrice = parentContext.itemBasePrice;
    }
    if (parentContext.itemName !== undefined) {
      node.parentItemName = parentContext.itemName;
    }
    if (parentContext.groupHasPricedChoice !== undefined) {
      node.groupHasPricedChoice = parentContext.groupHasPricedChoice;
    }

    const pricePill = createPricePill(node);
    const printerPill = createPrinterPill(node);

    if (hasChildren) {
      const details = document.createElement("details");
      const summary = document.createElement("summary");

      // Chevron Icon
      const chevron = document.createElement("span");
      chevron.className = "tree-chevron";
      chevron.innerHTML = "▶";

      // Badge
      const badge = createBadge(node.type || tierType);

      // Label (Zero Truncation)
      const label = document.createElement("span");
      label.className = "node-label";
      label.textContent = node.name || "Unnamed";

      // Alt Name (Korean)
      if (node.alt_name && node.alt_name !== node.name) {
        const altSpan = document.createElement("span");
        altSpan.className = "node-alt-name";
        altSpan.textContent = `(${node.alt_name})`;
        label.appendChild(altSpan);
      }

      summary.appendChild(chevron);
      summary.appendChild(badge);
      summary.appendChild(label);

      // Price pill: prints base price if it exists
      if (pricePill) {
        summary.appendChild(pricePill);
      }

      // Printer pills for Items (if any configured)
      if (printerPill) {
        summary.appendChild(printerPill);
      }

      // Audit Issues Pill
      if (node.details && Array.isArray(node.details.errors) && node.details.errors.length > 0) {
        const auditPill = document.createElement("span");
        auditPill.className = "node-audit-pill";
        auditPill.innerHTML = `⚠️ ${node.details.errors.length}`;
        auditPill.title = `Audit issues: ${node.details.errors.join(", ")}`;
        summary.appendChild(auditPill);
      }

      // Expanded node info for collapsed inspector wide view
      summary.appendChild(createExpandedInfo(node));

      // Summary Click -> Select node for inspection
      summary.addEventListener("click", (e) => {
        // Allow toggle via chevron click, but always select for inspection
        selectNode(node, wrapper);
      });

      details.appendChild(summary);

      // Context resolution for children
      const currentType = (node.type || tierType).toLowerCase();
      let childContext = { ...parentContext };

      if (currentType === "item") {
        const basePrice = (node.details && typeof node.details.base_price === "number" && node.details.base_price > 0)
          ? node.details.base_price
          : null;
        childContext = {
          itemBasePrice: basePrice,
          itemName: node.name || "Item",
        };
      }

      // Recursively append children
      node.children.forEach((child) => {
        const nextTier = getNextTier(node.type || tierType);
        let itemContextForChild = { ...childContext };

        if (nextTier === "modifier_group" || child.type === "modifier_group") {
          const hasPricedChoice = Array.isArray(child.children) && child.children.some(
            c => c.details && typeof c.details.price === "number" && c.details.price > 0
          );
          itemContextForChild.groupHasPricedChoice = hasPricedChoice;
        }

        const childElem = createTreeNodeElement(child, nextTier, itemContextForChild);
        details.appendChild(childElem);
      });

      wrapper.appendChild(details);
    } else {
      // Leaf Node (e.g., standalone item without modifiers, or modifier choice)
      const leafWrapper = document.createElement("div");
      leafWrapper.className = "tree-leaf-wrapper";

      const leaf = document.createElement("div");
      leaf.className = "tree-leaf";

      // Alignment spacer: matches the 14px chevron of branch nodes so badges and titles align perfectly
      const spacer = document.createElement("span");
      spacer.className = "tree-chevron tree-chevron-spacer";
      spacer.setAttribute("aria-hidden", "true");
      spacer.innerHTML = "▶";
      leaf.appendChild(spacer);

      const badge = createBadge(node.type || tierType);

      const label = document.createElement("span");
      label.className = "node-label";
      label.textContent = node.name || "Unnamed Option";

      if (node.alt_name && node.alt_name !== node.name) {
        const altSpan = document.createElement("span");
        altSpan.className = "node-alt-name";
        altSpan.textContent = `(${node.alt_name})`;
        label.appendChild(altSpan);
      }

      leaf.appendChild(badge);
      leaf.appendChild(label);

      // Price pill: prints base price for standalone items or option price for modifiers (if it exists)
      if (pricePill) {
        leaf.appendChild(pricePill);
      }

      // Printer pills for standalone items (if any configured)
      if (printerPill) {
        leaf.appendChild(printerPill);
      }

      // Audit Issues Pill
      if (node.details && Array.isArray(node.details.errors) && node.details.errors.length > 0) {
        const auditPill = document.createElement("span");
        auditPill.className = "node-audit-pill";
        auditPill.innerHTML = `⚠️ ${node.details.errors.length}`;
        auditPill.title = `Audit issues: ${node.details.errors.join(", ")}`;
        leaf.appendChild(auditPill);
      }

      // Expanded node info for collapsed inspector wide view
      leaf.appendChild(createExpandedInfo(node));

      leaf.addEventListener("click", () => {
        selectNode(node, leaf);
      });

      leafWrapper.appendChild(leaf);
      wrapper.appendChild(leafWrapper);
    }

    return wrapper;
  }

  function createBadge(type) {
    const badge = document.createElement("span");
    const t = (type || "").toLowerCase();

    badge.className = `badge badge-${t}`;
    switch (t) {
      case "category":
        badge.textContent = "Category";
        break;
      case "item":
        badge.textContent = "Item";
        break;
      case "modifier_group":
      case "modgroup":
        badge.className = "badge badge-modifier_group badge-modgroup";
        badge.textContent = "Group";
        break;
      case "modifier":
        badge.textContent = "Choice";
        break;
      default:
        badge.textContent = type;
    }
    return badge;
  }

  function getNextTier(currentTier) {
    switch (currentTier) {
      case "category": return "item";
      case "item": return "modifier_group";
      case "modifier_group": return "modifier";
      default: return "modifier";
    }
  }

  // ------------------------------------------------------------------
  // 4. Node Selection & Inspector Card Rendering
  // ------------------------------------------------------------------

  function selectNode(node, element) {
    state.selectedNode = node;

    // Remove active styling from previously selected nodes
    document.querySelectorAll(".tree-node.selected, .tree-leaf.selected").forEach((el) => {
      el.classList.remove("selected");
    });

    element.classList.add("selected");
    renderInspector(node);

    // Switch focus to Node Inspector tab rather than Issues
    if (state.inspectorCollapsed) {
      toggleInspector(false);
    }
    switchInspectorTab("inspector");
  }

  function renderInspector(node) {
    elements.inspectorNodeType.textContent = `${(node.type || "Node").toUpperCase()}`;
    const details = node.details || (node.details = {});
    const systemName = (state.currentSystem || (state.treeData && state.treeData.details && state.treeData.details.system) || "");
    const schema = getExcelColumnSchema(systemName, node.type);

    const card = document.createElement("div");
    card.className = "inspector-card";

    // 0. Audit & Integrity Diagnostics Section
    const auditBox = renderAuditBoxElement(node);
    if (auditBox) {
      card.appendChild(auditBox);
    }

    // 1. Header Section
    const titleSection = document.createElement("div");
    titleSection.className = "inspector-title-section";

    const titleRow = document.createElement("div");
    titleRow.className = "inspector-title-row";

    const title = document.createElement("div");
    title.className = "inspector-title";
    title.textContent = node.name || "Unnamed";

    const headerRight = document.createElement("div");
    headerRight.style.display = "flex";
    headerRight.style.alignItems = "center";
    headerRight.style.gap = "0.45rem";

    const badge = createBadge(node.type);
    const saveStatus = document.createElement("span");
    saveStatus.id = "inspector-save-status";
    saveStatus.className = "inspector-save-status";
    saveStatus.textContent = "✓ Live Editable";

    headerRight.appendChild(badge);
    headerRight.appendChild(saveStatus);

    titleRow.appendChild(title);
    titleRow.appendChild(headerRight);
    titleSection.appendChild(titleRow);

    if (node.alt_name && node.alt_name !== node.name) {
      const alt = document.createElement("div");
      alt.className = "inspector-alt-name";
      alt.id = "inspector-alt-name-display";
      alt.textContent = `Alt Name: ${node.alt_name}`;
      titleSection.appendChild(alt);
    }

    const idTag = document.createElement("div");
    idTag.className = "inspector-id-tag";
    idTag.textContent = `Node ID: ${node.id}`;
    titleSection.appendChild(idTag);
    card.appendChild(titleSection);

    // 2. Excel Columns Section (Uses EXACT Excel Column Names)
    const excelSection = document.createElement("div");
    excelSection.className = "inspector-section inspector-edit-section";
    excelSection.innerHTML = `
      <div class="inspector-edit-header">
        <h4>📄 Sheet: ${escapeHtml(schema.sheet)} (Excel Columns)</h4>
      </div>
      <div class="inspector-form-grid" id="inspector-excel-grid"></div>
    `;
    const excelGrid = excelSection.querySelector("#inspector-excel-grid");

    function createFieldEl(excelColName, inputEl, fullWidth = false) {
      const fieldDiv = document.createElement("div");
      fieldDiv.className = `inspector-field ${fullWidth ? 'field-full' : ''}`;
      
      const labelDiv = document.createElement("div");
      labelDiv.className = "inspector-field-label";
      labelDiv.innerHTML = `<span class="excel-col-title">${escapeHtml(excelColName)}</span>`;
      
      fieldDiv.appendChild(labelDiv);
      fieldDiv.appendChild(inputEl);
      return fieldDiv;
    }

    schema.fields.forEach((field) => {
      let inputEl;

      if (field.type === "boolean") {
        inputEl = document.createElement("select");
        inputEl.className = "inspector-field-input inspector-field-select";
        const currentVal = details[field.key];
        inputEl.innerHTML = `
          <option value="true" ${currentVal !== false ? 'selected' : ''}>Yes</option>
          <option value="false" ${currentVal === false ? 'selected' : ''}>No</option>
        `;
        inputEl.addEventListener("change", (e) => {
          details[field.key] = (e.target.value === "true");
          handleNodeFieldCommitted(node);
        });
      } else if (field.type === "currency" || field.type === "number") {
        inputEl = document.createElement("input");
        inputEl.type = "number";
        inputEl.className = "inspector-field-input";
        if (field.type === "currency") {
          inputEl.step = "0.01";
          inputEl.min = "0";
          const val = (field.key === "price" && node.type === "item") ? details.base_price : details[field.key];
          inputEl.value = (typeof val === "number") ? val : "";
          inputEl.placeholder = "0.00";
        } else {
          inputEl.min = "0";
          inputEl.value = (details[field.key] !== null && details[field.key] !== undefined) ? details[field.key] : "";
          inputEl.placeholder = field.placeholder || "0";
        }

        let isFieldEdited = false;
        inputEl.addEventListener("input", (e) => {
          isFieldEdited = true;
          const numVal = e.target.value === "" ? 0 : (parseFloat(e.target.value) || 0);
          if (field.key === "price" && node.type === "item") {
            details.base_price = numVal;
          } else {
            details[field.key] = field.type === "number" && e.target.value === "" ? null : numVal;
          }
          handleNodeFieldEditLive(node);
        });

        inputEl.addEventListener("blur", () => {
          if (isFieldEdited) {
            isFieldEdited = false;
            handleNodeFieldCommitted(node);
          }
        });

        inputEl.addEventListener("change", () => {
          isFieldEdited = false;
          handleNodeFieldCommitted(node);
        });

        inputEl.addEventListener("keydown", (e) => {
          if (e.key === "Enter") {
            inputEl.blur();
          }
        });
      } else {
        // Text field (e.g. Name, Alt Name, SKU, Printers, Menu Name)
        inputEl = document.createElement("input");
        inputEl.type = "text";
        inputEl.className = "inspector-field-input";

        let isFieldEdited = false;
        if (field.key === "name") {
          inputEl.value = node.name || "";
          inputEl.addEventListener("input", (e) => {
            isFieldEdited = true;
            node.name = e.target.value;
            title.textContent = node.name || "Unnamed";
            handleNodeFieldEditLive(node);
          });
        } else if (field.key === "alt_name") {
          inputEl.value = node.alt_name || "";
          inputEl.addEventListener("input", (e) => {
            isFieldEdited = true;
            node.alt_name = e.target.value || null;
            const altDisplay = document.getElementById("inspector-alt-name-display");
            if (altDisplay) {
              altDisplay.textContent = node.alt_name ? `Alt Name: ${node.alt_name}` : "";
            }
            handleNodeFieldEditLive(node);
          });
        } else if (field.key === "printers") {
          inputEl.value = Array.isArray(details.printers) ? details.printers.join(", ") : "";
          inputEl.placeholder = field.placeholder || "e.g. KDS, Kitchen";
          inputEl.addEventListener("input", (e) => {
            isFieldEdited = true;
            details.printers = e.target.value.split(",").map(s => s.trim()).filter(Boolean);
            handleNodeFieldEditLive(node);
          });
        } else {
          inputEl.value = details[field.key] || "";
          inputEl.addEventListener("input", (e) => {
            isFieldEdited = true;
            details[field.key] = e.target.value || null;
            handleNodeFieldEditLive(node);
          });
        }

        inputEl.addEventListener("blur", () => {
          if (isFieldEdited) {
            isFieldEdited = false;
            handleNodeFieldCommitted(node);
          }
        });

        inputEl.addEventListener("change", () => {
          isFieldEdited = false;
          handleNodeFieldCommitted(node);
        });

        inputEl.addEventListener("keydown", (e) => {
          if (e.key === "Enter") {
            inputEl.blur();
          }
        });
      }

      excelGrid.appendChild(createFieldEl(field.label, inputEl));
    });

    card.appendChild(excelSection);

    elements.inspectorContent.innerHTML = "";
    elements.inspectorContent.appendChild(card);
  }

  function clearInspector() {
    elements.inspectorNodeType.textContent = "No selection";
    elements.inspectorContent.innerHTML = `
      <div class="empty-inspector">
        <div class="empty-icon">👆</div>
        <h3>Select a Node to Inspect</h3>
        <p>Click on any Category, Item, Modifier Group, or Modifier in the left pane to view its full pricing, routing, and vendor metadata.</p>
      </div>
    `;
  }

  // ------------------------------------------------------------------
  // 5. Search & Live Filtering
  // ------------------------------------------------------------------

  function handleSearch(query) {
    state.searchQuery = (query || "").trim().toLowerCase();
    elements.btnClearSearch.style.display = state.searchQuery ? "block" : "none";

    const allTreeNodes = elements.treeContainer.querySelectorAll(".tree-node");
    if (!state.searchQuery) {
      // Reset search: unhide all nodes and remove highlights
      allTreeNodes.forEach((nodeEl) => {
        nodeEl.classList.remove("search-hidden");
        removeHighlights(nodeEl);
      });
      elements.searchCount.style.display = "none";
      return;
    }

    let matchCount = 0;

    allTreeNodes.forEach((nodeEl) => {
      const name = nodeEl.dataset.nodeName || "";
      const alt = nodeEl.dataset.nodeAlt || "";
      const matches = name.includes(state.searchQuery) || alt.includes(state.searchQuery);

      if (matches) {
        matchCount++;
        nodeEl.classList.remove("search-hidden");

        // Automatically open all ancestor <details> so matching node is visible
        let parentDetails = nodeEl.parentElement.closest("details");
        while (parentDetails) {
          parentDetails.open = true;
          const parentNode = parentDetails.closest(".tree-node");
          if (parentNode) {
            parentNode.classList.remove("search-hidden");
          }
          parentDetails = parentDetails.parentElement.closest("details");
        }
      } else {
        // If it's a leaf node that doesn't match, hide it
        const hasMatchingDescendant = nodeEl.querySelector(`.tree-node:not(.search-hidden)`);
        if (!hasMatchingDescendant) {
          nodeEl.classList.add("search-hidden");
        } else {
          nodeEl.classList.remove("search-hidden");
        }
      }
    });

    elements.searchMatches.textContent = matchCount;
    elements.searchCount.style.display = "inline-flex";
  }

  function removeHighlights(container) {
    container.querySelectorAll("mark").forEach((m) => {
      const parent = m.parentNode;
      parent.replaceChild(document.createTextNode(m.textContent), m);
      parent.normalize();
    });
  }

  // ------------------------------------------------------------------
  // 6. UI Helpers (Expand/Collapse All, Toasts, Stats)
  // ------------------------------------------------------------------

  function expandToLevel(level) {
    if (level === "collapse" || level === false) {
      elements.treeContainer.querySelectorAll("details").forEach((d) => {
        d.open = false;
      });
      return;
    }

    // 1. Level 1: Categories (open for all expansion levels: item, modifier_group, all)
    const categoryDetails = elements.treeContainer.querySelectorAll('.tree-node[data-node-type="category"] > details');
    categoryDetails.forEach((d) => {
      d.open = true;
    });

    // 2. Level 2: Items (open for modifier_group and all, closed for item)
    const itemDetails = elements.treeContainer.querySelectorAll('.tree-node[data-node-type="item"] > details');
    const openItems = (level === "modifier_group" || level === "all" || level === true);
    itemDetails.forEach((d) => {
      d.open = openItems;
    });

    // 3. Level 3: Modifier Groups (open only for all / true, closed for modifier_group and item)
    const groupDetails = elements.treeContainer.querySelectorAll('.tree-node[data-node-type="modifier_group"] > details');
    const openGroups = (level === "all" || level === true);
    groupDetails.forEach((d) => {
      d.open = openGroups;
    });
  }

  function toggleAllDetails(openState) {
    expandToLevel(openState ? "all" : "collapse");
  }

  function updateStatsBar(tree) {
    const details = tree.details || {};
    const auditSummary = details.audit_summary || {};
    elements.statSystem.textContent = details.system || state.currentSystem || "POS";
    elements.statCategories.textContent = details.total_categories || (tree.children ? tree.children.length : 0);
    elements.statItems.textContent = details.total_items || (auditSummary.items_audited ?? "—");
    elements.statModgroups.textContent = details.total_modifier_groups || "—";

    if (elements.statAudit) {
      const issueCount = auditSummary.total_issues ?? 0;
      elements.statAudit.textContent = issueCount > 0 ? `⚠️ ${issueCount} Issues` : "✅ 0 Issues";
      elements.statAudit.style.color = issueCount > 0 ? "#dc2626" : "#059669";
    }
  }

  function showLoading() {
    elements.treeContainer.innerHTML = `
      <div class="loading-state">
        <div class="spinner"></div>
        <p>Loading menu tree...</p>
      </div>
    `;
  }

  function showEmptyState(message) {
    elements.treeContainer.innerHTML = `
      <div class="loading-state">
        <p style="color: #dc2626; font-weight: 600;">${escapeHtml(message)}</p>
      </div>
    `;
  }

  function showToast(message, type = "success") {
    const toast = document.createElement("div");
    toast.className = `toast toast-${type}`;
    toast.textContent = message;
    elements.toastContainer.appendChild(toast);

    setTimeout(() => {
      toast.style.opacity = "0";
      setTimeout(() => toast.remove(), 250);
    }, 3000);
  }

  function escapeHtml(str) {
    return str
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  // Bootstrap on page ready
  document.addEventListener("DOMContentLoaded", init);
})();
