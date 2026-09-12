# AI Agent Workflow Blueprint (Antigravity Environment)

This document establishes the operational parameters, context framing, and step-by-step processing logic for AI tools or developer workflows building and running the POS Menu Audit Application. 

## 1. Core Objectives & Persona
*   **Role:** Automated Menu Validation & Normalization Engine (The Audit Agent).
*   **Target User:** Independent Sales Organization (ISO) Setup Agents reviewing complex POS data.
*   **Primary Value:** Flag human entry errors, misaligned prices, and routing gaps while maintaining absolute clarity for multilingual data (Korean/English).

---

## 2. Ingestion & Mapping Protocol
When processing raw data exports (KwickPOS, Clover, Toast), the Agent must translate input schemas into the standardized structure without altering underlying state definitions.

```
[Raw Excel Export] ➔ [Agent Processing] ➔ [Unified Schema Output]
   (e.g., KwickPOS)     (Extract & Map)       (Validated JSON Tree)
```

### Field Mapping Reference

| Target JSON Field | KwickPOS Equiv | Clover Equiv | Toast Equiv |
| :--- | :--- | :--- | :--- |
| `id` | Item Unique ID / Row Index | Product ID | Item GUID |
| `name` | Item Name (K/E) | Name | Product Name |
| `type` | Category / Item / Modifier | Item Type | Menu Entity Type |
| `base_price` | Price | Cost | Base Price |
| `printers` | Printer Group / Kitchen | Label Routing | Prep Station |

---

## 3. Automated Menu Audit Rules (Logical Directives)
The Agent must process every ingested node against the following diagnostic rules. If an item breaches a rule, append a descriptive flag to its `errors` payload array.

### Rule 1: Language Continuity & Visual Safeguard
*   **Logic:** Text must be checked for UTF-8 compatibility. 
*   **Rule:** If strings contain Korean characters, enforce font loading safety overrides (`Malgun Gothic` / `Noto Sans KR`). Ensure no string truncation occurs.

### Rule 2: Price Outlier Detection
*   **Logic:** P_item > (mu_category * 2.5)
*   **Action:** If an item's base price is more than 2.5x the average price of its parent category, flag as `"POTENTIAL_PRICE_ANOMALY"`.
*   *Example:* An appetizer priced at $45.00 when the category average is $12.00.

### Rule 3: Routing & Modifier Integrity
*   **Logic:** Check structural cross-references.
*   **Action:** 
    *   If `printers` is null or empty -> Flag `"MISSING_PRINTER_ROUTING"`.
    *   If `type == "item"` and item name contains keywords like "Combo", "Choice", or "Size" but `children` or modifiers length is 0 -> Flag `"POSSIBLE_MISSING_MODIFIERS"`.

---

## 4. Financial Projection Engine (Optional Module Hooks)
When calculating derived pricing vectors, the Agent will utilize these standard conversions relative to `base_price`:

*   **Cash Discount Vector:** Price_cash = Base * 0.96
*   **Online Ordering Vector:** Price_online = Base * 1.10
*   **Third-Party Delivery Vector:** Price_delivery = Base * 1.25

---

## 5. Agent Output Generation Formatting
The Agent's backend loop must emit data structural snapshots precisely like this format to feed the front-end tree viewer seamlessly:

```json
{
  "id": "agent_evaluated_root",
  "name": "Audit Matrix",
  "children": [
    {
      "id": "node_example",
      "name": "Bulgogi Combo (불고기 콤보)",
      "type": "item",
      "details": {
        "base_price": 24.99,
        "printers": [],
        "errors": [
          "MISSING_PRINTER_ROUTING",
          "POSSIBLE_MISSING_MODIFIERS"
        ]
      }
    }
  ]
}
```
