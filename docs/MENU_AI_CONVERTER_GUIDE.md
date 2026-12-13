# MenuVisualizer: AI Menu Digitization & Ingestion Guide

> **Purpose:** Instructions, architectural rules, and copy-paste prompt templates for AI Vision models (Gemini, Claude, GPT-4o) to accurately convert unstructured menu PDFs and photos (JPEG/PNG) into a streamlined 4-tier JSON tree containing **only necessary attributes** for POS import.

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

The JSON structure is stripped of unnecessary boilerplate, synthetic IDs, and default flags. The backend ingestion engine automatically applies system defaults upon import.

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

### Unnecessary Structure Removed
- ❌ **No `id` or `"id": null`:** POS systems auto-generate their own unique internal IDs during bulk import.
- ❌ **No synthetic default flags:** Eliminated `cost`, `sku`, `printers`, `hidden`, `show_on_pos`, `taxable`, `discountable`, `errors` from items.
- ❌ **No nested `extra_fields.Description`:** Clean `"description"` directly in `details`.
- ❌ **No `required_qty`, `max_qty`, or `errors` on modifiers:** Modifiers only need `name`, `type: "modifier"`, and `details: { "price": <number> }`.
- ❌ **No empty `details: {}` on categories:** Categories only need `name`, `type: "category"`, and `children`.
- ❌ **No empty `children: []` on modifiers:** Modifiers are leaf choices and do not declare children.
- ❌ **No `"alt_name": null`:** `alt_name` is omitted entirely unless an alternative foreign language is physically printed on the menu.

---

## 2. Mandatory Architectural Rules

1. **Only Necessary Attributes:**
   - Output only what is physically printed on the menu: names, prices, descriptions, and choices.
   - Do NOT populate dummy SKUs, inventory counts, costs, or printer lists.

2. **Strict Placement (No Modifiers on Categories):**
   - Categories can **ONLY** contain items in their `children` array.
   - Modifiers and Modifier Groups can **NEVER** be attached directly to a category; they must strictly belong to an `item`.

3. **Category-Wide Inheritance:**
   - If a menu note applies to a whole section (e.g. *"All Entrees served with choice of Somen or Kal-Guksu"*, or *"Choice of Dressing with all Salads"*), you **must clone and attach that modifier group to every single item** in that category.

4. **Smart Price Partitioning (Delta Math):**
   - When a dish has options with varying prices (e.g. *"Pad Thai: Tofu $13, Chicken $14.50, Beef $16, Shrimp $17.50"*):
     - Set the item `base_price` to the **lowest tier** (`13.00`).
     - Set each modifier price to the **delta surcharge**:
       $$\text{Modifier Surcharge} = \text{Choice Total Price} - \text{Item Base Price}$$
       - *Tofu:* `0.00`
       - *Chicken:* `1.50` (`14.50 - 13.00`)
       - *Beef:* `3.00` (`16.00 - 13.00`)
       - *Shrimp:* `4.50` (`17.50 - 13.00`)
     - Set `min_select: 1, max_select: 1`.

5. **Included Choices vs. Optional Add-ons:**
   - **Included Choices (e.g., Choice of Noodle):** `min_select: 1, max_select: 1`. Default option is `price: 0.00`.
   - **Optional Add-ons (e.g., "Add Chicken +$3.50"):** `min_select: 0, max_select: 1`, `price: 3.50`.
   - **Removals / Exclusions (e.g., "No Onions"):** `price: 0.00`.

6. **Strict `alt_name` Policy:**
   - `alt_name` is **ONLY** included when an alternative language (Korean, Japanese, Chinese, Spanish) is explicitly printed on the physical menu alongside the English name.
   - If only an English name is printed, **omit `alt_name` completely**. Never machine-translate or invent foreign text.

7. **Pricing Policy (Single Base vs. Dual Pricing):**
   - **Default:** Retrieve the single printed price as `base_price` (float).
   - **Dual Pricing:** Only if the menu explicitly prints separate Cash and Card prices side-by-side (e.g., *"Cash $10.00 / Card $10.40"*), populate `details.pricing_vectors: {"cash": 10.00, "card": 10.40}`.

---

## 3. The 4-Phase AI Execution Workflow

Dense multi-page menus require a phased approach to prevent dropped items, incorrect modifier scoping, or missing options.

```
[ Menu Image / PDF ] 
       │
       ▼
[ Phase 1: Category & Item Skeleton ] ──► Extracts 100% of dishes & prices (streamlined)
       │
       ▼
[ Phase 2: Modifier & Option Hunting ] ──► Catalogs all customizations & notes
       │
       ▼
[ Phase 3: Scope Resolution & Math ] ──► Calculates deltas & builds clean 4-tier JSON
       │
       ▼
[ Phase 4: Visual Audit & QA ] ────────► Cross-checks with menu & flags ambiguities
```

---

### Phase 1: Category & Item Skeleton Extraction

**Goal:** Establish the complete menu catalog without missing a single category or item.

#### Prompt for Phase 1:
```text
You are Phase 1 of a Restaurant Menu Digitization Pipeline: Skeleton Specialist.
Analyze the attached menu (image or PDF). Extract all categories and all items.

CRITICAL RULES:
1. ONLY NECESSARY ATTRIBUTES: Do NOT output "id", "printers", "sku", "cost", or boolean flags. Keep output minimal.
2. ALT NAME: Only include "alt_name" if an alternate language (Korean, Japanese, Chinese, etc.) is printed on the physical menu. If only English is printed, do not include "alt_name".
3. PRICING: Extract numeric prices as floats (e.g. 12.50). If Market Price or unlisted, use 0.00.
4. PRESERVE DESCRIPTIONS & OPTIONS:
   - "description": Item description text.
   - "raw_options": If an item or category has notes (e.g. "Choose Somen or Kal-Guksu", "Add Chicken +$3.50"), capture that text in details["raw_options"] for Phase 2.
5. Keep category and item "children" arrays empty ([]).

OUTPUT FORMAT:
Return ONLY clean JSON conforming to this minimal structure:
{
  "name": "<Restaurant Name>",
  "children": [
    {
      "name": "<Category Name>",
      "type": "category",
      "children": [
        {
          "name": "<Item Name>",
          "type": "item",
          "details": {
            "base_price": <number>,
            "description": "<Description>",
            "raw_options": "<Any detected options text>"
          },
          "children": []
        }
      ]
    }
  ]
}
```

---

### Phase 2: Modifier & Option Discovery

**Goal:** Catalog every customization, size variation, protein choice, add-on, and exclusion rule on the menu.

#### Prompt for Phase 2:
```text
You are Phase 2 of a Restaurant Menu Digitization Pipeline: Modifier & Option Hunter.
Examine the attached menu image/PDF and catalog every customization, option, and add-on.

CATALOG INTO TWO LISTS:

1. Category-Wide Options (Apply to all items in a section):
   - Header/footer notes (e.g., "All Entrees served with choice of Miso Soup or House Salad").
   - Section add-ons (e.g., "Add Chicken (+$3) to any Salad").
   - Global choices (e.g., "Choose Somen or Kal-Guksu noodles for all noodle dishes").
   - Spice levels (e.g., "Spice 1-5 available on all curries").

2. Item-Specific Options (Apply only to a specific dish):
   - Multi-protein pricing (e.g., "Pad Thai: Veggie $12, Chicken $14, Beef $16, Shrimp $17").
   - Specific add-ons (e.g., "Add Shredded Chicken +$3.50", "Add Cheese +$1.00").
   - Preparations & Removals (e.g., "Pan Fried or Steamed", "No Onions", "Gluten Free").

Output a structured Markdown list organizing all discovered options by Category and by Item.
```

---

### Phase 3: Scope Resolution & Smart Pricing Assembly

**Goal:** Combine the Phase 1 skeleton and Phase 2 options list, scope modifiers correctly, calculate delta pricing, and assemble the streamlined 4-tier JSON.

#### Prompt for Phase 3:
```text
You are Phase 3 of a Restaurant Menu Digitization Pipeline: Synthesis & Pricing Engine.
Given the Phase 1 Skeleton JSON and the Phase 2 Options Catalog, build the complete streamlined 4-tier JSON tree.

CRITICAL RULES:
1. STREAMLINED ATTRIBUTES ONLY:
   - Root: "name", "children".
   - Category: "name", "type": "category", "children".
   - Item: "name", "type": "item", "details": { "base_price": <number>, "description": "<text>" }, "children": [ ...modifier_groups... ].
   - Modifier Group: "name", "type": "modifier_group", "details": { "min_select": <number>, "max_select": <number> }, "children": [ ...modifiers... ].
   - Modifier Choice: "name", "type": "modifier", "details": { "price": <number> }.
   - Do NOT include "id", "cost", "sku", "printers", "hidden", or "errors".
   - Include "alt_name" ONLY when bilingual text is physically printed on the menu.
2. SCOPE RESOLUTION:
   - Category-Wide Options: Attach the modifier group to EVERY SINGLE ITEM under that category. Never attach to the category itself.
   - Item-Specific Options: Attach only to the target item.
3. SMART PRICING MATH:
   When choices have different prices (e.g. "Chicken $14, Beef $16, Shrimp $18"):
   - Item "base_price": Lowest baseline price (14.00).
   - Modifier Surcharge:
       Modifier Price = (Choice Total Price) - (Item Base Price)
       - Chicken: 0.00
       - Beef:    2.00
       - Shrimp:  4.00
   - Group rules: min_select: 1, max_select: 1.
4. CLEANUP:
   - Remove temporary "raw_options" from details.
   - If an item has no modifiers, omit "children" or leave it as [].

Output the complete, final streamlined 4-tier JSON tree.
```

---

### Phase 4: Visual Audit & Ambiguity Review (QA)

**Goal:** Cross-check the constructed JSON against the original menu image/PDF. Flag any ambiguities, blurry text, or skipped items for human review.

#### Prompt for Phase 4:
```text
You are Phase 4 of a Restaurant Menu Digitization Pipeline: Quality Assurance & Visual Auditor.
Compare the generated Phase 3 JSON directly against the original menu image/PDF.

AUDIT TASKS:
1. Missing Items Check:
   - Verify every printed dish on the menu appears in the JSON. Did anything get omitted?
2. Price Verification:
   - Verify base prices and modifier delta math.
   - Flag any items with $0.00 price (e.g. Market Price or missing price).
   - Flag any blurry or illegible numbers where a guess was made.
3. Schema Verification:
   - Verify only necessary attributes are included (no dummy IDs, no default flags).
   - Verify "alt_name" is only included where bilingual text is printed on the physical menu.
4. Ambiguity & Scope Flags:
   - Flag ambiguous rules (e.g. "Does 'Add Fries +$2' apply to all Sandwiches or only Burgers?").
   - Flag combos where it is unclear if an option is included or an extra charge.
5. Spelling & Grammar:
   - Note any typos found on the printed menu (e.g. "Avacado", "Chiken").

OUTPUT:
1. The Final Approved JSON (with any corrections applied).
2. An "AUDIT & ATTENTION REPORT" in Markdown detailing:
   - ⚠️ Ambiguities Needing Human Confirmation
   - ❓ Suspected Missing Prices or Market Price Items
   - 🔍 Scope Questions for Restaurant Owner
```

---

## 4. Output Delivery: Downloadable JSON File

Once the AI generates the finalized menu tree:

1. **Deliver JSON for Download:** Return the complete, valid streamlined 4-tier JSON structure ready for the end user to download (e.g., `<restaurant_name>_menu.json`).
2. **Accompanying Audit Report:** Present the Section B "Audit & Attention Report" immediately alongside the file download so the user can quickly inspect any flagged items (e.g. unlisted market prices, ambiguous modifier scopes, or low-resolution text).
