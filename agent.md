# AI Agent Workflow Blueprint (Antigravity Environment)

This document establishes the operational parameters, context framing, and step-by-step processing logic for AI tools or developer workflows building and running the POS Menu Audit Application.

## 1. Core Objectives & Persona
*   **Role:** Automated Menu Validation & Normalization Engine (The Audit Agent).
*   **Target User:** Independent Sales Organization (ISO) Setup Agents reviewing complex POS data.
*   **Primary Value:** Flag human entry errors, misaligned prices, and routing gaps while maintaining absolute clarity for multilingual data (Korean/English).

---

## 2. 3-Stage Processing Pipeline

```
[Raw Excel Export]  ➔  [Stage 1: POS Dict Extractor]  ➔  [Stage 2: Tree Converter + Audit]  ➔  [Stage 3: Visualizer]
(Clover / KwickPOS)    (parsers/clover_parser.py, etc.)   (core/tree_converter.py +              (Flask web app)
                                                            core/audit_engine.py)
```

### Stage 1 Output Contract (Intermediate Dictionary)
Every parser must return a dict matching this exact structure. Parsers MUST NOT apply audit rules.

```json
{
  "system": "KwickPOS",
  "categories": [{ "id": 1, "name": "세트 Set", "alt_name": null }],
  "modifier_groups": [
    {
      "name": "5 Gimbap Roll Set",
      "modifiers": [{ "name": "Egg Gimbap", "alt_name": "계란 김밥", "price": 19.24 }]
    }
  ],
  "items": [
    {
      "id": 5, "category": "세트 Set", "name": "5줄 세트 (5 Rolls Set)",
      "alt_name": "5줄 세트", "price": 0.0, "printers": [], "modifier_groups": ["5 Gimbap Roll Set"]
    }
  ]
}
```

---

## 3. Ingestion & Mapping Protocol

### Field Mapping Reference

| Target JSON Field | KwickPOS Equiv | Clover Equiv | Toast Equiv |
| :--- | :--- | :--- | :--- |
| `id` | KwickPOS-ID | Clover ID | Item GUID |
| `name` | Item Name (K/E) | Name | Product Name |
| `alt_name` | Item Alt Name | Alternate Name | n/a |
| `type` | (derived from sheet) | (derived from sheet) | Menu Entity Type |
| `base_price` | Price | Price | Base Price |
| `printers` | (not exported — leave `[]`) | Printer Labels | Prep Station |

### Known Parsing Quirks

#### Clover
- **Row-Spanning Items:** A single item with multiple modifier groups spans multiple rows in the `Items` sheet. Only the first row has `Clover ID`, `Name`, `Price`, etc. Subsequent rows have only `Modifier Groups` filled. Must use `ffill()` (forward-fill) on `Clover ID` and `Name` before processing.
- **Modifier Group Sheet:** Same row-spanning pattern — only first row of each group has the `Modifier Group ID` and `Modifier Group Name`.

#### KwickPOS
- **HTML Entities:** Modifier group names contain double/triple-encoded HTML entities (`&amp;amp;`). Must run `html.unescape()` repeatedly until the output is stable before storing any string.
- **Bilingual Names:** Item and category names blend Korean and English (e.g., `세트 Set`, `5줄 세트 (5 Rolls Set)`). Store the full blended string in `name` and the Korean-only alt name in `alt_name`. Do NOT attempt to split them.
- **Modifier Prices as Item Prices:** In the `Global Modifiers` sheet, the `Price` column represents the full item price for that modifier option, not a delta/surcharge.

---

## 4. Automated Menu Audit Rules (Logical Directives)

> ⚠️ **Architecture Rule:** All audit logic lives ONLY in `core/audit_engine.py`. Parsers extract data only. The audit engine runs on the completed unified tree — never on raw intermediate dicts.

The Agent must process every ingested node against the following diagnostic rules. If an item breaches a rule, append a descriptive flag to its `errors` payload array.

### Rule 1: Language Continuity & Visual Safeguard
*   **Logic:** Text must be checked for UTF-8 compatibility.
*   **Detection:** Korean characters fall in Unicode range `\uAC00`–`\uD7A3`.
*   **Rule:** If strings contain Korean characters, enforce font loading safety overrides (`Malgun Gothic` / `Noto Sans KR`). Ensure no string truncation occurs.

### Rule 2: Price Outlier Detection
*   **Logic:** P_item > (mu_category * 2.5)
*   **Action:** If an item's base price is more than 2.5x the average price of its parent category, flag as `"POTENTIAL_PRICE_ANOMALY"`.
*   *Example:* An appetizer priced at $45.00 when the category average is $12.00.

### Rule 3: Routing & Modifier Integrity
*   **Logic:** Check structural cross-references.
*   **Action:**
    *   If `printers` is null or empty -> Flag `"MISSING_PRINTER_ROUTING"`.
    *   If `type == "item"` and item name contains keywords like "Combo", "Choice", "Size", or "Set" but `children` or modifiers length is 0 -> Flag `"POSSIBLE_MISSING_MODIFIERS"`.

---

## 5. Financial Projection Engine (Optional Module Hooks)
When calculating derived pricing vectors, the Agent will utilize these standard conversions relative to `base_price`:

*   **Cash Discount Vector:** Price_cash = Base * 0.96
*   **Online Ordering Vector:** Price_online = Base * 1.10
*   **Third-Party Delivery Vector:** Price_delivery = Base * 1.25

---

## 6. Agent Output Generation Formatting

### JSON Export Step
Before the visualizer reads any data, `core/tree_converter.py` must write the finished tree to:
```
exports/<system>_tree.json
```
This decouples the parser/converter pipeline from the UI layer. The Flask app reads from `exports/` — it never calls parsers directly.

### Final Tree Node Format
The Agent's backend loop must emit data structural snapshots precisely like this format to feed the front-end tree viewer seamlessly:

```json
{
  "id": "agent_evaluated_root",
  "name": "Audit Matrix",
  "children": [
    {
      "id": "node_example",
      "name": "Bulgogi Combo (불고기 콤보)",
      "alt_name": "불고기 콤보",
      "type": "item",
      "details": {
        "base_price": 24.99,
        "printers": [],
        "errors": [
          "MISSING_PRINTER_ROUTING",
          "POSSIBLE_MISSING_MODIFIERS"
        ]
      },
      "children": []
    }
  ]
}
```

