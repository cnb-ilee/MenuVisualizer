---
name: menu-ai-converter
description: Convert unstructured restaurant menu PDFs or images into MenuVisualizer's streamlined 4-tier JSON tree (root -> category -> item -> modifier_group -> modifier) with delta pricing math, category-wide modifier inheritance, bilingual alt_name handling, and a QA audit report.
---

# MenuVisualizer: AI Menu Digitization & Ingestion Skill

Convert unstructured restaurant menu PDFs and photos (JPEG/PNG) into a streamlined 4-tier JSON tree containing **only necessary attributes** for POS import and MenuVisualizer ingestion.

---

## 1. System Architecture & The Streamlined 4-Tier Tree

MenuVisualizer strictly enforces a 4-tier hierarchical tree:

```
Level 0: Root (type: "root")
  └── Level 1: Category (type: "category")
        └── Level 2: Item (type: "item")
              └── Level 3: Modifier Group (type: "modifier_group")
                    └── Level 4: Modifier Choice (type: "modifier")
```

### Streamlined JSON Schema Contract (Essential Attributes Only)

Strip unnecessary boilerplate, synthetic IDs, and default flags. MenuVisualizer's backend ingestion (`normalize_menu_tree`) automatically applies system defaults upon import.

```json
{
  "name": "Restaurant Name Menu",
  "children": [
    {
      "name": "Appetizers",
      "type": "category",
      "children": [
        {
          "name": "Pork Gyoza (6 pcs)",
          "type": "item",
          "alt_name": "焼き餃子",
          "details": {
            "base_price": 7.95,
            "description": "Pan-fried pork and vegetable dumplings"
          },
          "children": [
            {
              "name": "Preparation Style",
              "type": "modifier_group",
              "details": {
                "min_select": 1,
                "max_select": 1
              },
              "children": [
                {
                  "name": "Pan Fried",
                  "type": "modifier",
                  "details": {
                    "price": 0.00
                  }
                },
                {
                  "name": "Steamed",
                  "type": "modifier",
                  "details": {
                    "price": 0.00
                  }
                }
              ]
            }
          ]
        }
      ]
    }
  ]
}
```

### Unnecessary Structure to Omit
- No `id` or `"id": null` (POS systems auto-generate internal IDs during bulk import).
- No synthetic default flags (`cost`, `sku`, `printers`, `hidden`, `show_on_pos`, `taxable`, `discountable`, `errors`) on items.
- No nested `extra_fields.Description` — place `"description"` directly in `details`.
- No `required_qty`, `max_qty`, or `errors` on modifiers — modifiers only need `name`, `type: "modifier"`, and `details: { "price": <number> }`.
- No empty `details: {}` on categories — categories only need `name`, `type: "category"`, and `children`.
- No empty `children: []` on modifiers — modifiers are leaf choices.
- No `"alt_name": null` — omit `alt_name` entirely unless an alternative foreign language is physically printed on the menu.

---

## 2. Mandatory Architectural Rules

1. **Only Necessary Attributes:** Output only what is physically printed on the menu (names, prices, descriptions, choices). Never invent SKUs, inventory counts, costs, or printer lists.
2. **Strict Placement (No Modifiers on Categories):** Categories can **ONLY** contain items in `children`. Modifiers and Modifier Groups must strictly belong to an `item`.
3. **Category-Wide Inheritance:** If a menu note applies to an entire section (e.g., *"All Entrees served with choice of Miso Soup or House Salad"*), clone and attach that modifier group to **every single item** in that category.
4. **Smart Price Partitioning (Delta Math):** When a dish has tiered options (e.g., *"Pad Thai: Tofu $13, Chicken $14.50, Beef $16, Shrimp $17.50"*):
   - Set item `base_price` to the **lowest tier** (`13.00`).
   - Set each modifier `price` to `Choice Total Price - Item Base Price` (`0.00`, `1.50`, `3.00`, `4.50`).
   - Set `min_select: 1, max_select: 1`.
5. **Included Choices vs. Optional Add-ons:**
   - Included choices: `min_select: 1, max_select: 1`, default option `price: 0.00`.
   - Optional add-ons: `min_select: 0, max_select: 1`, `price: <surcharge>`.
   - Removals / exclusions (e.g., `"No Onions"`): `price: 0.00`.
6. **Strict `alt_name` Policy:** Include `alt_name` **ONLY** when an alternative language (Korean, Japanese, Chinese, Spanish, etc.) is physically printed alongside the English name. Never machine-translate or invent foreign text.
7. **Pricing Policy:** Default to single `base_price` (float). Only populate `details.pricing_vectors: {"cash": ..., "card": ...}` if the menu explicitly prints separate Cash and Card prices side-by-side.

---

## 3. The 4-Phase Execution Workflow

Process dense multi-page menus in 4 sequential phases to prevent dropped items, incorrect modifier scoping, or missing options:

1. **Phase 1 — Category & Item Skeleton Extraction:** Extract 100% of categories and items with `base_price` (use `0.00` for Market Price/unlisted), `description`, and any detected option notes captured in `details["raw_options"]`. Keep `children` arrays empty (`[]`).
2. **Phase 2 — Modifier & Option Discovery:** Catalog every customization into two lists:
   - *Category-Wide Options* (header/footer notes, section add-ons, global choices, spice levels).
   - *Item-Specific Options* (multi-protein pricing, specific add-ons, preparations & removals).
3. **Phase 3 — Scope Resolution & Smart Pricing Assembly:** Combine Phase 1 & Phase 2, attach category-wide modifier groups to every item in the category, compute delta pricing math, remove temporary `raw_options`, and output the streamlined 4-tier JSON.
4. **Phase 4 — Visual Audit & Ambiguity Review (QA):** Cross-check the JSON against the original menu image/PDF for missing items, `$0.00`/blurry prices, schema compliance, ambiguous modifier scopes, and printed typos.

---

## 4. Output Delivery

1. **JSON File:** Deliver the complete, valid streamlined 4-tier JSON (`<restaurant_name>_menu.json`) ready for upload into MenuVisualizer.
2. **Audit & Attention Report:** Present a Markdown summary highlighting:
   - Ambiguities needing human confirmation
   - Suspected missing prices or Market Price items
   - Scope questions for the restaurant owner
