# Menu JSON import format

**Upload** accepts a menu as a `.json` file as well as Clover or KwickPOS spreadsheets. Use it for menus made by an AI, for example with the `menu-ai-converter` skill in CompanyAISkills, or for a tree saved earlier from MenuVisualizer.

## Shape

The file is a 4-level tree: **root → category → item → modifier group → modifier**. The root must be an object with a `children` list. Anything else is rejected with *"Invalid Menu Tree JSON"*.

```json
{
  "name": "Sample Cafe Menu",
  "children": [
    {
      "name": "Noodles",
      "type": "category",
      "children": [
        {
          "name": "Pad Thai",
          "type": "item",
          "alt_name": "팟타이",
          "details": { "base_price": 0.00, "price_type": "Fixed", "description": "Rice noodles, peanuts" },
          "children": [
            {
              "name": "Protein",
              "type": "modifier_group",
              "details": { "min_select": 1, "max_select": 1 },
              "children": [
                { "name": "Tofu",    "type": "modifier", "details": { "price": 13.00 } },
                { "name": "Chicken", "type": "modifier", "details": { "price": 14.50 } }
              ]
            }
          ]
        }
      ]
    }
  ]
}
```

## Fields

| Level | Fields | Notes |
| :--- | :--- | :--- |
| Root | `name`, `children` | `name` becomes the system name. |
| Category | `name`, `type: "category"`, `children` | Holds items only. Never put modifier groups directly on a category. |
| Item | `name`, `type: "item"`, `details.base_price`, `children` | Optional: `alt_name` (second language), `details.description`, `details.price_type` (`"Fixed"` or `"Variable"`), `details.pricing_vectors` (`{"cash": …, "card": …}`). |
| Modifier group | `name`, `type: "modifier_group"`, `details.min_select`, `details.max_select`, `children` | Optional `details.auto_popup` (defaults to `true`). |
| Modifier | `name`, `type: "modifier"`, `details.price` | `price` is what the POS charges for the choice. |

## Defaults filled in on upload

You can leave out everything that is not printed on the menu. On upload, `normalize_menu_tree` in [`app.py`](../src/menu_visualizer/app/app.py) fills in:

- a missing `type`, from the level (root → category → item → modifier group → modifier);
- empty IDs. New entries export with a blank POS ID, so Clover and KwickPOS assign their own;
- item defaults: no printers, cost `0`, SKU blank, visible, taxable, discountable. A `description` is also copied to the export's description field;
- modifier price `0`, modifier group `min_select` `0` and `auto_popup` `true`.

Then the audit runs, so missing printer routing, price outliers, items that look like they need modifiers, and modifiers priced above their item show up straight away.

## Pricing

- A **Variable** item (market price) exports to Clover as `Price Type = Variable` with a blank price, and to KwickPOS as `Unit = Ask Price` with price `0.00`.
- **Dual pricing** (Price Sheet export and the pricing toggle) uses whole-number percentages:
  - Clover, margin method: card = original ÷ (1 − pct); original = card × (1 − pct).
  - KwickPOS, markup method: card = original × (1 + pct); original = card ÷ (1 + pct).
