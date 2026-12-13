# Vision Menu Ingestion Architecture & Technical Specification

> **Status:** Architecture Designed & Ready for Implementation  
> **Target Outcome:** Transform unstructured restaurant menu photos/scans into validated 4-tier POS menu trees ready for Clover and KwickPOS onboarding.

---

## 1. Executive Summary & Strategy

Digitizing printed paper menus into Point-of-Sale (POS) systems is traditionally a tedious manual process taking 2–4 hours per restaurant. 

### Why Cloud Multimodal AI over Local LLMs or Traditional OCR?
* **Traditional OCR (Tesseract / EasyOCR) Fails:** Traditional OCR only outputs unordered bounding boxes of text. It has no semantic understanding of menu layouts (e.g. connecting a price on the right across dotted leader lines to a dish name on the left, or understanding category headers).
* **Local LLM Fine-Tuning is Cost-Prohibitive:** Training and serving a local multimodal vision model requires high-end GPU workstations (NVIDIA A100/H100), continuous retraining, and specialized maintenance.
* **Cloud Multimodal Vision (Gemini 1.5 / 2.0 Flash) is Optimal:**
  * **Cost:** Extremely cheap (< \$0.001 per menu image; 1,000 menus cost under \$1.00).
  * **Spatial Reasoning:** Native visual understanding of columns, banners, and alignment.
  * **Native Structured Output:** Guarantees strict JSON schema conformance via API parameters (`response_mime_type="application/json"`).

---

## 2. End-to-End Ingestion Pipeline

```mermaid
flowchart LR
    A["📸 Menu Photo / Scan"] --> B["🤖 Multimodal Vision AI<br>(Gemini Flash + Strict JSON Schema)"]
    B --> C["🧹 Python Sanitizer & Audit<br>(Regex, Clean Prices, Korean Split)"]
    C --> D["🌳 MenuVisualizer Web UI<br>(Visual Inspection & Dual Pricing)"]
    D --> E["💾 Export POS Import<br>(Clover / KwickPOS / Price Sheet)"]
```

1. **Capture:** User uploads one or more menu photos (.jpg, .png, .pdf).
2. **Extraction:** Multimodal Vision AI maps visual elements into structured **Relational Menu JSON (Format 1)**.
3. **Deterministic Sanitization:** Python cleans numeric prices, validates Korean characters with `core.audit_engine.is_korean_text()`, and maps categories.
4. **Tree Assembly:** `core.tree_converter.convert_to_tree()` builds the standardized 4-tier hierarchy.
5. **Human-in-the-Loop Review:** The user visually reviews the menu in the existing web UI, tweaks any camera-blurred items, and applies Dual Pricing.
6. **Export:** Click-to-export into native Clover Excel or KwickPOS Excel formats.

---

## 3. Standard JSON Contracts

MenuVisualizer supports two JSON contracts. **Format 1 is strongly recommended for Vision AI extraction.**

### Format 1: Relational Menu JSON (*Recommended for Image OCR*)
Flat, relational structures prevent deep recursion errors in LLMs and allow shared modifier groups (e.g. *"Spice Level"*, *"Choice of Dressing"*) to be extracted once and referenced by multiple items.

```json
{
  "system": "Clover",
  "categories": [
    {
      "id": "cat_1",
      "name": "Main Dishes",
      "alt_name": "식사류"
    },
    {
      "id": "cat_2",
      "name": "Beverages",
      "alt_name": "음료"
    }
  ],
  "modifier_groups": [
    {
      "id": "mg_spice",
      "name": "Spice Level",
      "alt_name": "매운맛 선택",
      "auto_popup": true,
      "min_select": 1,
      "max_select": 1,
      "modifiers": [
        {
          "name": "Mild",
          "alt_name": "순한맛",
          "price": 0.00,
          "required_qty": 0,
          "max_qty": 1
        },
        {
          "name": "Medium",
          "alt_name": "중간맛",
          "price": 0.00,
          "required_qty": 0,
          "max_qty": 1
        },
        {
          "name": "Spicy",
          "alt_name": "매운맛",
          "price": 0.50,
          "required_qty": 0,
          "max_qty": 1
        }
      ]
    }
  ],
  "items": [
    {
      "id": "item_1",
      "category": "Main Dishes",
      "name": "Bibimbap",
      "alt_name": "비빔밥",
      "base_price": 14.99,
      "cost": 4.50,
      "sku": "BOWL-01",
      "printers": ["KITCHEN"],
      "taxable": true,
      "discountable": true,
      "modifier_groups": ["Spice Level"],
      "extra_fields": {
        "description": "Warm rice topped with seasoned vegetables and chili pepper paste."
      }
    },
    {
      "id": "item_2",
      "category": "Beverages",
      "name": "Iced Green Tea",
      "alt_name": "아이스 녹차",
      "base_price": 3.50,
      "cost": 0.60,
      "sku": "BEV-01",
      "printers": ["BAR"],
      "taxable": true,
      "discountable": true,
      "modifier_groups": [],
      "extra_fields": {}
    }
  ]
}
```

---

### Format 2: Direct 4-Tier Hierarchical Tree JSON
Direct DOM representation used by `app/static/js/tree.js` and cached in `exports/<system>_tree.json`.

```json
{
  "id": "root",
  "name": "Restaurant Menu",
  "type": "root",
  "details": {
    "system": "Clover"
  },
  "children": [
    {
      "id": "cat_main",
      "name": "Main Dishes",
      "type": "category",
      "alt_name": "식사류",
      "details": {},
      "children": [
        {
          "id": "item_bibimbap",
          "name": "Bibimbap",
          "type": "item",
          "alt_name": "비빔밥",
          "details": {
            "base_price": 14.99,
            "cost": 4.50,
            "sku": "BOWL-01",
            "printers": ["KITCHEN"],
            "taxable": true,
            "discountable": true,
            "extra_fields": {}
          },
          "children": [
            {
              "id": "mg_spice",
              "name": "Spice Level",
              "type": "modifier_group",
              "alt_name": "매운맛 선택",
              "details": {
                "auto_popup": true,
                "min_select": 1,
                "max_select": 1
              },
              "children": [
                {
                  "id": "mod_mild",
                  "name": "Mild",
                  "type": "modifier",
                  "alt_name": "순한맛",
                  "details": { "price": 0.00 },
                  "children": []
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

---

## 4. Field Specification & Constraints

| Level | Field Name | Type | Required | Default | Notes & Edge Cases |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **All Nodes** | `id` | `string` | **Yes** | — | Clean slug/ID safe for DOM attributes. |
| | `name` | `string` | **Yes** | — | Primary display label (English or dual). |
| | `alt_name` | `string` | No | `null` | Secondary language (Korean Hangul text). |
| **Category** | `name` | `string` | **Yes** | — | Section header (e.g. "Appetizers", "Lunch Special"). |
| **Item** | `category` | `string` | **Yes** | `"Uncategorized"` | Target category name. |
| | `base_price` | `number` | **Yes** | `0.00` | Floating-point retail price (e.g. `14.99`). |
| | `cost` | `number` | No | `0.00` | Ingredient cost. |
| | `sku` | `string` | No | `""` | Barcode / POS item code. |
| | `printers` | `list[str]` | No | `["KITCHEN"]` | Station routing (`KITCHEN`, `BAR`, `KDS`). |
| | `taxable` | `bool` | No | `true` | Tax status flag. |
| | `discountable`| `bool` | No | `true` | Dual pricing eligibility flag. |
| | `modifier_groups`| `list[str]` | No | `[]` | Names of groups attached to this item. |
| | `extra_fields` | `dict` | No | `{}` | Description, calories, spicy index, allergens. |
| **Modifier Group**| `name` | `string` | **Yes** | — | Option header (e.g. "Choice of Sauce"). |
| | `auto_popup` | `bool` | No | `false` | Set `true` if mandatory on POS register. |
| | `min_select` | `int` | No | `null` | e.g. `1` for required choices. |
| | `max_select` | `int` | No | `null` | Maximum allowed selections. |
| **Modifier** | `name` | `string` | **Yes** | — | Choice option label. |
| | `price` | `number` | No | `0.00` | Surcharge amount (e.g. `0.50`). |

---

## 5. Vision AI Prompt Engineering Guidelines

When querying Gemini Vision API or OpenAI Vision, the system prompt must explicitly handle restaurant menu layout quirks:

1. **Bilingual Separation:**  
   * When items feature both Korean and English (`불고기 Bulgogi $16.99`), store `"Bulgogi"` in `name` and `"불고기"` in `alt_name`.
2. **Modifier Group vs Menu Item:**  
   * Phrases like *"Choice of Soup or Salad"*, *"Choose Dressing"*, or *"Add Cheese (+$1.50)"* must be extracted as `modifier_groups`, not standalone menu items.
3. **Multi-Size Pricing Rules:**  
   * If an item lists multiple sizes (e.g. *"Soup: Cup $5 / Bowl $8"*):
     * Create Item with `base_price: 5.00`.
     * Create a Modifier Group `"Size"` with choices: `Cup (+$0.00)` and `Bowl (+$3.00)`.
4. **Market Price & Combo Defaults:**  
   * Items marked `MP` (Market Price) or seasonal prices should default to `0.00` with `"market_price": true` stored in `extra_fields`.

---

## 6. Python Integration Blueprint

Integrating an external JSON or Vision OCR payload into MenuVisualizer requires only a few lines in `app/app.py`:

```python
from core.tree_converter import convert_to_tree
from core.audit_engine import run_audit

@app.route("/api/menu/import-json", methods=["POST"])
def import_json_menu():
    """
    Accepts either Format 1 (Relational) or Format 2 (Hierarchical) JSON,
    validates the schema, runs the POS integrity audit, saves to disk,
    and returns the visual tree.
    """
    payload = request.get_json(force=True)
    system_name = payload.get("system", "Custom")

    # If relational format:
    if "items" in payload:
        tree = convert_to_tree(payload, run_audits=True)
    # If direct tree format:
    else:
        tree = payload
        run_audit(tree)

    # Save to disk for web dashboard access:
    slug = _slugify(system_name)
    export_path = os.path.join(EXPORTS_DIR, f"{slug}_tree.json")
    with open(export_path, "w", encoding="utf-8") as f:
        json.dump(tree, f, ensure_ascii=False, indent=2)

    return jsonify({
        "success": True,
        "system_id": slug,
        "tree": tree
    }), 200
```

---

## 7. Continuous Improvement Strategy: The "Golden Dataset"

To improve prompt accuracy without regression:

1. **Curate 10 Benchmark Images in `scratch/benchmark_menus/`:**
   * 2 single-page cafe/drink menus.
   * 3 dense multi-column dinner menus.
   * 3 bilingual Korean BBQ / stew menus.
   * 2 chalkboard or stylized cursive menus.
2. **Version Prompts:**
   * Store prompts in `configs/prompts/menu_ocr_v1.txt`.
3. **Automated Evaluation Script:**
   * Run a benchmark script that measures:
     * Category capture rate.
     * Item extraction count vs expected.
     * Price accuracy percentage.
     * Korean `alt_name` separation accuracy.

---

## 8. Dual Pricing Alignment (Clover vs KwickPOS)

All ingested menus automatically inherit MenuVisualizer's vendor-specific dual pricing engine:

* **Clover Dual Pricing (Margin Method):**
  $$\text{Card Price} = \frac{\text{Original Price}}{1 - \text{pct}}$$
  $$\text{Original Price} = \text{Card Price} \times (1 - \text{pct})$$
* **KwickPOS Dual Pricing (Markup Method):**
  $$\text{Card Price} = \text{Original Price} \times (1 + \text{pct})$$
  $$\text{Original Price} = \frac{\text{Card Price}}{1 + \text{pct}}$$
* **Percentage Step:** Whole-number integer increments (3%, 4%, etc.).
