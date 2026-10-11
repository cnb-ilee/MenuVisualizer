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
      percentage: 4.0,
    },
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
    inspectorContent: document.getElementById("inspector-content"),
    inspectorNodeType: document.getElementById("inspector-node-type"),
    statSystem: document.getElementById("stat-system"),
    statCategories: document.getElementById("stat-categories"),
    statItems: document.getElementById("stat-items"),
    statModgroups: document.getElementById("stat-modgroups"),
    statAudit: document.getElementById("stat-audit"),
    statKr: document.getElementById("stat-kr"),
    searchCount: document.getElementById("search-count"),
    searchMatches: document.getElementById("search-matches"),
    toggleCashDiscount: document.getElementById("toggle-cash-discount"),
    cashDiscountContainer: document.getElementById("cash-discount-container"),
    cashDiscountPct: document.getElementById("cash-discount-pct"),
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
        showToast(
          state.cashDiscount.enabled
            ? `Original Price enabled: Current prices divided by ${(1 + state.cashDiscount.percentage / 100).toFixed(2)}`
            : "Original Price disabled: Current menu prices shown",
          "info"
        );
      });
    }

    if (elements.cashDiscountPct) {
      const handlePctChange = () => {
        let val = parseFloat(elements.cashDiscountPct.value);
        if (isNaN(val) || val < 0) val = 0.0;
        if (val > 100) val = 100.0;
        state.cashDiscount.percentage = val;
        saveCashDiscountSettings();
        updateCashDiscountStatPill();
        refreshTreePriceDisplays();
      };
      elements.cashDiscountPct.addEventListener("input", handlePctChange);
      elements.cashDiscountPct.addEventListener("change", handlePctChange);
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
          state.cashDiscount.percentage = parsed.percentage;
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
    updateCashDiscountStatPill();
  }

  function saveCashDiscountSettings() {
    try {
      localStorage.setItem("menuviz_cash_discount", JSON.stringify(state.cashDiscount));
    } catch (_) {}
  }

  function updateCashDiscountStatPill() {
    const divisor = 1 + (state.cashDiscount.percentage / 100);
    if (elements.cashDiscountDivisorLabel) {
      elements.cashDiscountDivisorLabel.textContent = `%(÷${divisor.toFixed(2)})`;
    }
    if (!elements.statCashDiscountPill || !elements.statCashDiscountVal) return;
    if (state.cashDiscount.enabled) {
      elements.statCashDiscountPill.style.display = "inline-flex";
      elements.statCashDiscountVal.textContent = `÷${divisor.toFixed(2)}`;
      elements.statCashDiscountPill.title = `Original Price active: Original Price = Current Menu Price ÷ ${divisor.toFixed(2)} (Cash Discount ${state.cashDiscount.percentage.toFixed(1)}%)`;
    } else {
      elements.statCashDiscountPill.style.display = "none";
    }
  }

  function calculateOriginalPrice(currentPrice) {
    if (typeof currentPrice !== "number" || isNaN(currentPrice)) return 0.0;
    const divisor = 1 + (state.cashDiscount.percentage / 100);
    if (divisor <= 0) return currentPrice;
    return Math.round((currentPrice / divisor) * 100) / 100;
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
        const target = selectedEl.querySelector(":scope > details > summary") || selectedEl.querySelector(":scope > .tree-leaf") || selectedEl;
        target.classList.add("selected");
      }
      renderInspector(state.selectedNode);
    }
  }

  // ------------------------------------------------------------------
  // 1.5. Excel Export Modal & Download Logic
  // ------------------------------------------------------------------

  function getDefaultExportFilename(format) {
    const today = new Date().toISOString().slice(0, 10).replace(/-/g, "");
    const vendorLabel = (format === "kwickpos") ? "KwickPOS" : "Clover";
    return `${vendorLabel}_Menu_Export_${today}.xlsx`;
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
    if (elements.exportFilenameInput) {
      const currentVal = elements.exportFilenameInput.value.trim();
      const prevDefault = elements.exportFilenameInput.dataset.lastDefault;
      if (!currentVal || currentVal === prevDefault) {
        const newDefault = getDefaultExportFilename(format);
        elements.exportFilenameInput.value = newDefault;
        elements.exportFilenameInput.dataset.lastDefault = newDefault;
      }
    }
  }

  function openExportModal() {
    if (!elements.exportModal) return;

    // Detect format based on active tree system
    const currentSys = (state.currentSystem || (state.treeData && state.treeData.details && state.treeData.details.system) || "").toLowerCase();
    const isKwick = currentSys.includes("kwick");
    const initialFormat = isKwick ? "kwickpos" : "clover";

    const defaultFilename = getDefaultExportFilename(initialFormat);
    if (elements.exportFilenameInput) {
      elements.exportFilenameInput.value = defaultFilename;
      elements.exportFilenameInput.dataset.lastDefault = defaultFilename;
    }

    setExportFormat(initialFormat);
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
    const selectedRadio = document.querySelector('input[name="export-format"]:checked');
    const selectedFormat = selectedRadio ? selectedRadio.value : "clover";

    let filename = elements.exportFilenameInput ? elements.exportFilenameInput.value.trim() : "";
    if (!filename) {
      filename = getDefaultExportFilename(selectedFormat);
    }

    // Enforce .xlsx extension
    if (!filename.toLowerCase().endsWith(".xlsx") && !filename.toLowerCase().endsWith(".xls")) {
      filename += ".xlsx";
    }

    const btn = elements.btnDoExport;
    const originalText = btn ? btn.innerHTML : "📥 Download Excel File";

    try {
      if (btn) {
        btn.disabled = true;
        btn.innerHTML = `<span>⏳ Exporting ${selectedFormat === "kwickpos" ? "KwickPOS" : "Clover"} Excel...</span>`;
      }

      const response = await fetch("/api/export/excel", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          system_id: state.currentSystem,
          format: selectedFormat,
          filename: filename,
          tree: state.treeData,
        }),
      });

      if (!response.ok) {
        const errorData = await response.json().catch(() => ({}));
        throw new Error(errorData.error || `Export failed with status ${response.status}`);
      }

      // Download binary Excel blob directly in browser
      const blob = await response.blob();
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
      elements.vendorBannerIcon.textContent = "🍀";
      elements.vendorBannerTitle.textContent = "Clover POS";
    } else if (isKwick) {
      elements.vendorBanner.classList.add("vendor-banner-kwickpos");
      elements.vendorBannerIcon.textContent = "⚡";
      elements.vendorBannerTitle.textContent = "KwickPOS";
    } else {
      elements.vendorBannerIcon.textContent = "📋";
      elements.vendorBannerTitle.textContent = systemInfo.name || "POS Menu";
    }

    if (detection && typeof detection.confidence === "number") {
      elements.vendorBannerConfidence.style.display = "inline-block";
      elements.vendorBannerConfidence.textContent = `${Math.round(detection.confidence * 100)}% Match`;
      elements.vendorBannerBadge.textContent = "Auto-Detected";
    } else {
      elements.vendorBannerConfidence.style.display = "inline-block";
      elements.vendorBannerConfidence.textContent = "100% Match";
      elements.vendorBannerBadge.textContent = systemInfo.is_uploaded ? "Imported File" : "Standard Export";
    }

    const filename =
      (detection && detection.filename) ||
      systemInfo.original_filename ||
      systemInfo.default_filename ||
      systemInfo.name;
    elements.vendorBannerSubtitle.textContent = `Active File: ${filename}`;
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
  // 3. Tree Rendering Engine
  // ------------------------------------------------------------------

  function renderTree(rootNode, defaultOpen = true) {
    elements.treeContainer.innerHTML = "";
    if (!rootNode || !rootNode.children || rootNode.children.length === 0) {
      showEmptyState("The selected POS export does not contain any categories.");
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
  }

  function createPricePill(node) {
    if (!node || !node.details) return null;

    const cdActive = state.cashDiscount.enabled;
    const cdPct = state.cashDiscount.percentage;

    // 1. For Item nodes: print base price if it exists (> 0). If it does not, do not print it.
    if (typeof node.details.base_price === "number" && node.details.base_price > 0) {
      const cashBase = node.details.base_price;
      const pill = document.createElement("span");

      if (cdActive) {
        const divisor = 1 + (cdPct / 100);
        const origBase = calculateOriginalPrice(cashBase);
        pill.className = "node-price-pill node-dual-price-pill";
        pill.innerHTML = `
          <span class="cash-price" title="Original Price (Current ÷ ${divisor.toFixed(2)})">💵 &dollar;${origBase.toFixed(2)}</span>
          <span class="card-price-divider">/</span>
          <span class="card-price" title="Current Menu Price">&dollar;${cashBase.toFixed(2)}</span>
        `;
        pill.title = `Original Price: $${origBase.toFixed(2)} (Current $${cashBase.toFixed(2)} ÷ ${divisor.toFixed(2)}) | Current Menu Price: $${cashBase.toFixed(2)}`;
      } else {
        pill.className = "node-price-pill";
        pill.textContent = `$${cashBase.toFixed(2)}`;
        pill.title = `Base Price: $${cashBase.toFixed(2)}`;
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
          const divisor = 1 + (cdPct / 100);
          const origModPrice = calculateOriginalPrice(modCashPrice);
          pill.className = "node-price-pill node-mod-price-pill node-dual-price-pill node-mod-dual-pill";

          if (itemBasePrice !== null) {
            const currentFinal = itemBasePrice + modCashPrice;
            const origFinal = calculateOriginalPrice(currentFinal);
            pill.innerHTML = `
              <span class="cash-price" title="Original Option & Final (÷${divisor.toFixed(2)})">💵 +&dollar;${origModPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${origFinal.toFixed(2)})</span></span>
              <span class="card-price-divider">/</span>
              <span class="card-price" title="Current Menu Option & Final">+&dollar;${modCashPrice.toFixed(2)} <span class="node-mod-final-price">(&dollar;${currentFinal.toFixed(2)})</span></span>
            `;
            pill.title = `Original: +$${origModPrice.toFixed(2)} (Total $${origFinal.toFixed(2)}) | Current: +$${modCashPrice.toFixed(2)} (Total $${currentFinal.toFixed(2)})`;
          } else {
            pill.innerHTML = `
              <span class="cash-price" title="Original Option Surcharge (÷${divisor.toFixed(2)})">💵 +&dollar;${origModPrice.toFixed(2)}</span>
              <span class="card-price-divider">/</span>
              <span class="card-price" title="Current Option Surcharge">+&dollar;${modCashPrice.toFixed(2)}</span>
            `;
            pill.title = `Option Surcharge: Original +$${origModPrice.toFixed(2)} | Current +$${modCashPrice.toFixed(2)}`;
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

  function createTreeNodeElement(node, tierType, parentContext = {}) {
    const hasChildren = node.children && node.children.length > 0;
    const wrapper = document.createElement("div");
    wrapper.className = "tree-node";
    wrapper.dataset.nodeId = node.id;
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

      // Korean Language Indicator Pill
      if (node.details && node.details.has_korean) {
        const krPill = document.createElement("span");
        krPill.className = "node-kr-pill";
        krPill.textContent = "KR";
        krPill.title = "Korean language detected";
        summary.appendChild(krPill);
      }

      // Audit Issues Pill
      if (node.details && Array.isArray(node.details.errors) && node.details.errors.length > 0) {
        const auditPill = document.createElement("span");
        auditPill.className = "node-audit-pill";
        auditPill.innerHTML = `⚠️ ${node.details.errors.length}`;
        auditPill.title = `Audit issues: ${node.details.errors.join(", ")}`;
        summary.appendChild(auditPill);
      }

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
      const leaf = document.createElement("div");
      leaf.className = "tree-leaf";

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

      // Korean Language Indicator Pill
      if (node.details && node.details.has_korean) {
        const krPill = document.createElement("span");
        krPill.className = "node-kr-pill";
        krPill.textContent = "KR";
        krPill.title = "Korean language detected";
        leaf.appendChild(krPill);
      }

      // Audit Issues Pill
      if (node.details && Array.isArray(node.details.errors) && node.details.errors.length > 0) {
        const auditPill = document.createElement("span");
        auditPill.className = "node-audit-pill";
        auditPill.innerHTML = `⚠️ ${node.details.errors.length}`;
        auditPill.title = `Audit issues: ${node.details.errors.join(", ")}`;
        leaf.appendChild(auditPill);
      }

      leaf.addEventListener("click", () => {
        selectNode(node, leaf);
      });

      wrapper.appendChild(leaf);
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
  }

  function renderInspector(node) {
    elements.inspectorNodeType.textContent = `${(node.type || "Node").toUpperCase()}`;
    const details = node.details || {};

    const card = document.createElement("div");
    card.className = "inspector-card";

    // 0. Audit & Integrity Diagnostics Section (if any errors present)
    const errors = details.errors || [];
    const warnings = details.audit_warnings || [];

    if (errors.length > 0) {
      const auditBox = document.createElement("div");
      auditBox.className = "inspector-audit-box";
      auditBox.innerHTML = `<h4>⚠️ Audit Warnings (${errors.length})</h4>`;

      if (warnings.length > 0) {
        warnings.forEach((w) => {
          const sevClass = w.severity === "error" ? "sev-error" : "sev-warning";
          const item = document.createElement("div");
          item.className = "audit-warning-item";
          item.innerHTML = `
            <div class="audit-warning-header">
              <span class="audit-warning-code">${escapeHtml(w.code)}</span>
              <span class="audit-warning-sev ${sevClass}">${escapeHtml(w.severity)}</span>
            </div>
            <div class="audit-warning-msg">${escapeHtml(w.message)}</div>
          `;
          auditBox.appendChild(item);
        });
      } else {
        errors.forEach((errCode) => {
          const item = document.createElement("div");
          item.className = "audit-warning-item";
          item.innerHTML = `
            <div class="audit-warning-header">
              <span class="audit-warning-code">${escapeHtml(errCode)}</span>
            </div>
          `;
          auditBox.appendChild(item);
        });
      }
      card.appendChild(auditBox);
    }

    // 1. Header Section
    const titleSection = document.createElement("div");
    titleSection.className = "inspector-title-section";

    const titleRow = document.createElement("div");
    titleRow.className = "inspector-title-row";

    const title = document.createElement("div");
    title.className = "inspector-title";
    title.textContent = node.name;

    const badge = createBadge(node.type);
    titleRow.appendChild(title);
    titleRow.appendChild(badge);
    titleSection.appendChild(titleRow);

    if (node.alt_name && node.alt_name !== node.name) {
      const alt = document.createElement("div");
      alt.className = "inspector-alt-name";
      alt.textContent = `🇰🇷 Korean: ${node.alt_name}`;
      titleSection.appendChild(alt);
    } else if (details.has_korean) {
      const alt = document.createElement("div");
      alt.className = "inspector-alt-name";
      alt.textContent = `🇰🇷 Contains Korean characters (UTF-8 preserved)`;
      titleSection.appendChild(alt);
    }

    const idTag = document.createElement("div");
    idTag.className = "inspector-id-tag";
    idTag.textContent = `Node ID: ${node.id}`;
    titleSection.appendChild(idTag);
    card.appendChild(titleSection);

    // 2. Pricing & Financials (for Items & Modifiers)
    const isItem = node.type === "item";
    const isMod = node.type === "modifier";
    const hasBasePrice = typeof details.base_price === "number" && details.base_price > 0;
    const hasChoicePrice = typeof details.price === "number" && details.price > 0;

    if (isItem || isMod || hasBasePrice || hasChoicePrice) {
      const priceSection = document.createElement("div");
      priceSection.className = "inspector-section";
      priceSection.innerHTML = `<h4>💰 Pricing & Financials</h4>`;

      const grid = document.createElement("div");
      grid.className = "inspector-grid";

      if (isItem || typeof details.base_price === "number") {
        const basePriceVal = hasBasePrice
          ? `<span class="inspector-value highlight-price">$${details.base_price.toFixed(2)}</span>`
          : `<span class="inspector-value" style="color: #64748b; font-style: italic;">None (Open Price / Options)</span>`;

        grid.innerHTML += `
          <div class="inspector-item">
            <span class="inspector-label">Base Retail Price</span>
            ${basePriceVal}
          </div>
          <div class="inspector-item">
            <span class="inspector-label">Cost of Goods</span>
            <span class="inspector-value">${typeof details.cost === "number" && details.cost > 0 ? `$${details.cost.toFixed(2)}` : "—"}</span>
          </div>
          <div class="inspector-item">
            <span class="inspector-label">SKU / Barcode</span>
            <span class="inspector-value">${details.sku || "—"}</span>
          </div>
        `;

        priceSection.appendChild(grid);

        // Cash Discount Original Price Card for Items
        if (state.cashDiscount.enabled && hasBasePrice) {
          const cdPct = state.cashDiscount.percentage;
          const currentBase = details.base_price;
          const divisor = 1 + (cdPct / 100);
          const origBase = calculateOriginalPrice(currentBase);
          const diff = Math.round((currentBase - origBase) * 100) / 100;

          const cdDiv = document.createElement("div");
          cdDiv.className = "inspector-cash-discount-box";
          cdDiv.innerHTML = `
            <div class="inspector-cash-discount-title">
              <span>💵 Cash Discount Original Price Breakdown</span>
              <span class="badge" style="background: #10b981; font-size: 0.68rem;">÷${divisor.toFixed(2)} (${cdPct.toFixed(1)}%)</span>
            </div>
            <div class="inspector-cash-discount-grid">
              <div class="inspector-cd-item highlight-card">
                <span class="inspector-cd-label">Original Price (÷${divisor.toFixed(2)})</span>
                <span class="inspector-cd-val" style="color: #047857; font-weight: 700;">💵 &dollar;${origBase.toFixed(2)}</span>
              </div>
              <div class="inspector-cd-item">
                <span class="inspector-cd-label">Current Menu Price</span>
                <span class="inspector-cd-val card-val">&dollar;${currentBase.toFixed(2)}</span>
              </div>
              <div class="inspector-cd-item">
                <span class="inspector-cd-label">Discount Difference</span>
                <span class="inspector-cd-val" style="color: #64748b;">-&dollar;${diff.toFixed(2)}</span>
              </div>
            </div>
          `;
          priceSection.appendChild(cdDiv);
        }

        // Multi-Channel Revenue Vectors: only when base_price exists and is > 0
        if (details.pricing_vectors && hasBasePrice) {
          const pv = details.pricing_vectors;
          const vectorsDiv = document.createElement("div");
          vectorsDiv.innerHTML = `
            <div style="font-size: 0.8rem; font-weight: 600; color: #475569; margin-top: 0.85rem; margin-bottom: 0.35rem;">
              📊 Multi-Channel Revenue Projections
            </div>
            <div class="pricing-vectors-grid">
              <div class="pricing-vector-card">
                <div class="vector-channel-label">Cash (-4%)</div>
                <div class="vector-channel-price">$${pv.cash.toFixed(2)}</div>
                <div class="vector-channel-diff diff-discount">Dual-Pricing</div>
              </div>
              <div class="pricing-vector-card">
                <div class="vector-channel-label">Online (+10%)</div>
                <div class="vector-channel-price">$${pv.online.toFixed(2)}</div>
                <div class="vector-channel-diff diff-markup">Direct Web/App</div>
              </div>
              <div class="pricing-vector-card">
                <div class="vector-channel-label">Delivery (+25%)</div>
                <div class="vector-channel-price">$${pv.delivery.toFixed(2)}</div>
                <div class="vector-channel-diff diff-delivery">DoorDash/Uber</div>
              </div>
            </div>
          `;
          priceSection.appendChild(vectorsDiv);
        }
      } else if (isMod || typeof details.price === "number") {
        const modPrice = (typeof details.price === "number" && details.price > 0) ? details.price : 0.0;
        const itemBasePrice = typeof node.parentItemBasePrice === "number" ? node.parentItemBasePrice : null;
        const parentItemName = node.parentItemName || null;

        const modPriceVal = hasChoicePrice
          ? `<span class="inspector-value highlight-price">+$${details.price.toFixed(2)}</span>`
          : `<span class="inspector-value" style="color: #64748b; font-style: italic;">$0.00 (Included)</span>`;

        let finalPriceHtml = "";
        if (itemBasePrice !== null) {
          const finalPrice = itemBasePrice + modPrice;
          finalPriceHtml = `
          <div class="inspector-item">
            <span class="inspector-label">Final Item Price</span>
            <span class="inspector-value highlight-price" style="color: #047857; font-weight: 700;">$${finalPrice.toFixed(2)}</span>
          </div>
          <div class="inspector-item">
            <span class="inspector-label">Base Item Price</span>
            <span class="inspector-value">${parentItemName ? `${parentItemName}: ` : ""}$${itemBasePrice.toFixed(2)}</span>
          </div>
          `;
        }

        grid.innerHTML += `
          <div class="inspector-item">
            <span class="inspector-label">Choice Surcharge</span>
            ${modPriceVal}
          </div>
          ${finalPriceHtml}
          <div class="inspector-item">
            <span class="inspector-label">Required Quantity</span>
            <span class="inspector-value">${details.required_qty !== null && details.required_qty !== undefined ? details.required_qty : "—"}</span>
          </div>
          <div class="inspector-item">
            <span class="inspector-label">Max Quantity</span>
            <span class="inspector-value">${details.max_qty !== null && details.max_qty !== undefined ? details.max_qty : "—"}</span>
          </div>
        `;
        priceSection.appendChild(grid);

        // Cash Discount Original Price Card for Modifier Choice
        if (state.cashDiscount.enabled) {
          const cdPct = state.cashDiscount.percentage;
          const divisor = 1 + (cdPct / 100);
          const origMod = calculateOriginalPrice(modPrice);

          let finalCdHtml = "";
          if (itemBasePrice !== null) {
            const currentFinal = itemBasePrice + modPrice;
            const origFinal = calculateOriginalPrice(currentFinal);
            finalCdHtml = `
              <div class="inspector-cd-item highlight-card">
                <span class="inspector-cd-label">Final Item (Original)</span>
                <span class="inspector-cd-val" style="color: #047857; font-weight: 700;">💵 &dollar;${origFinal.toFixed(2)}</span>
              </div>
              <div class="inspector-cd-item">
                <span class="inspector-cd-label">Final Item (Current)</span>
                <span class="inspector-cd-val card-val">&dollar;${currentFinal.toFixed(2)}</span>
              </div>
            `;
          }

          const cdDiv = document.createElement("div");
          cdDiv.className = "inspector-cash-discount-box";
          cdDiv.innerHTML = `
            <div class="inspector-cash-discount-title">
              <span>💵 Cash Discount Original Option Breakdown</span>
              <span class="badge" style="background: #10b981; font-size: 0.68rem;">÷${divisor.toFixed(2)} (${cdPct.toFixed(1)}%)</span>
            </div>
            <div class="inspector-cash-discount-grid">
              <div class="inspector-cd-item highlight-card">
                <span class="inspector-cd-label">Option Surcharge (Original)</span>
                <span class="inspector-cd-val" style="color: #047857; font-weight: 700;">💵 +&dollar;${origMod.toFixed(2)}</span>
              </div>
              <div class="inspector-cd-item">
                <span class="inspector-cd-label">Option Surcharge (Current)</span>
                <span class="inspector-cd-val card-val">+&dollar;${modPrice.toFixed(2)}</span>
              </div>
              ${finalCdHtml}
            </div>
          `;
          priceSection.appendChild(cdDiv);
        }
      }

      card.appendChild(priceSection);
    }

    // 3. Kitchen & Hardware Routing (for Items)
    if (node.type === "item") {
      const routingSection = document.createElement("div");
      routingSection.className = "inspector-section";
      routingSection.innerHTML = `<h4>🖨️ Kitchen & Hardware Routing</h4>`;

      const printers = details.printers || [];
      const currentSys = (state.currentSystem || (state.treeData && state.treeData.details && state.treeData.details.system) || "").toLowerCase();
      const isKwick = currentSys.includes("kwick");

      if (printers.length > 0) {
        routingSection.innerHTML += `
          <div class="inspector-item">
            <span class="inspector-label">Routing Stations</span>
            <span class="inspector-value">${printers.map(p => `<span class="node-printer-pill">🖨️ ${p}</span>`).join(" ")}</span>
          </div>
        `;
      } else if (isKwick) {
        routingSection.innerHTML += `
          <div class="inspector-item">
            <span class="inspector-label">Routing Status</span>
            <span class="inspector-value" style="color: #64748b; font-style: italic;">ℹ️ Hardware stations not included in KwickPOS export</span>
          </div>
        `;
      } else {
        routingSection.innerHTML += `
          <div class="inspector-item">
            <span class="inspector-label">Routing Status</span>
            <span class="inspector-value" style="color: #dc2626;">⚠️ No kitchen printers configured</span>
          </div>
        `;
      }
      card.appendChild(routingSection);
    }

    // 4. Modifier Group Rules (for Modifier Groups)
    if (node.type === "modifier_group") {
      const ruleSection = document.createElement("div");
      ruleSection.className = "inspector-section";
      ruleSection.innerHTML = `<h4>⚙️ Selection Constraints</h4>`;

      const grid = document.createElement("div");
      grid.className = "inspector-grid";
      grid.innerHTML = `
        <div class="inspector-item">
          <span class="inspector-label">Auto-Popup on Register</span>
          <span class="inspector-value">${details.auto_popup ? "✅ Yes" : "❌ No"}</span>
        </div>
        <div class="inspector-item">
          <span class="inspector-label">Min Selection</span>
          <span class="inspector-value">${details.min_select !== null ? details.min_select : "0 (Optional)"}</span>
        </div>
        <div class="inspector-item">
          <span class="inspector-label">Max Selection</span>
          <span class="inspector-value">${details.max_select !== null ? details.max_select : "Unlimited"}</span>
        </div>
        <div class="inspector-item">
          <span class="inspector-label">Total Choices</span>
          <span class="inspector-value">${node.children ? node.children.length : 0} options</span>
        </div>
      `;
      ruleSection.appendChild(grid);
      card.appendChild(ruleSection);
    }

    // 5. Vendor Extra Fields (Zero Data Loss)
    if (details.extra_fields && Object.keys(details.extra_fields).length > 0) {
      const extraSection = document.createElement("div");
      extraSection.className = "inspector-section";
      extraSection.innerHTML = `<h4>📦 Vendor Extra Fields</h4>`;

      const table = document.createElement("table");
      table.className = "extra-table";
      table.innerHTML = `<thead><tr><th>Field</th><th>Value</th></tr></thead><tbody></tbody>`;
      const tbody = table.querySelector("tbody");

      Object.entries(details.extra_fields).forEach(([k, v]) => {
        const row = document.createElement("tr");
        row.innerHTML = `<th>${escapeHtml(k)}</th><td>${escapeHtml(String(v))}</td>`;
        tbody.appendChild(row);
      });

      extraSection.appendChild(table);
      card.appendChild(extraSection);
    }

    // 6. Raw JSON Viewer (Collapsible)
    const jsonSection = document.createElement("details");
    jsonSection.className = "inspector-section";
    jsonSection.innerHTML = `
      <summary style="cursor: pointer; font-weight: 700; font-size: 0.85rem; color: var(--text-muted);">
        🔍 View Raw Node JSON
      </summary>
      <pre class="json-viewer" style="margin-top: 0.6rem;">${escapeHtml(JSON.stringify(node, null, 2))}</pre>
    `;
    card.appendChild(jsonSection);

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

    if (elements.statKr) {
      elements.statKr.textContent = auditSummary.korean_nodes_count ?? 0;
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
