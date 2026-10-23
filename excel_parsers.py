import pandas as pd

def parse_clover_export(file_path):
    """
    Parses a Clover Excel export file into a universal tree-ready format.
    Standardized Output: [{'category': ..., 'item': ..., 'price': ..., 'sku': ..., 'modifier': ...}]
    """
    try:
        df = pd.read_excel(file_path)
        
        # Define Clover specific column keys
        category_col = 'Category'
        item_col = 'Item Name'
        price_col = 'Price'
        sku_col = 'SKU'
        modifier_col = 'Modifier'

        # Fallbacks for missing columns
        cols = df.columns.tolist()
        cat_field = category_col if category_col in cols else cols[0]
        item_field = item_col if item_col in cols else (cols[1] if len(cols) > 1 else cols[0])
        price_field = price_col if price_col in cols else None
        sku_field = sku_col if sku_col in cols else None

        # Clean NaN values
        df[cat_field] = df[cat_field].fillna("Uncategorized")
        df[item_field] = df[item_field].fillna("Unnamed Item")

        standardized_data = []
        
        for _, row in df.iterrows():
            record = {
                "category": str(row[cat_field]),
                "item": str(row[item_field]),
                "price": str(row[price_field]) if price_field and pd.notna(row[price_field]) else "",
                "sku": str(row[sku_field]) if sku_field and pd.notna(row[sku_field]) else "",
                "modifier": str(row[modifier_col]) if modifier_col in cols and pd.notna(row[modifier_col]) else None
            }
            standardized_data.append(record)
            
        return standardized_data

    except Exception as e:
        raise ValueError(f"Clover parsing failed: {str(e)}")


def parse_kwick_pos_export(file_path):
    """
    Parses a Kwick POS export file into a universal tree-ready format.
    Standardized Output: [{'category': ..., 'item': ..., 'price': ..., 'sku': ..., 'modifier': ...}]
    Handles single or multiple modifiers/modifier groups per item.
    """
    try:
        from parsers.kwick_parser import KwickPOSParser
        parser = KwickPOSParser()
        parsed = parser.parse(file_path)
        standardized_data = []

        for item in parsed.get("items", []):
            mgs = item.get("modifier_groups", [])
            cat = item.get("category", "Uncategorized")
            name = item.get("name", "Unnamed Item")
            price = str(item.get("base_price", "")) if item.get("base_price") is not None else ""
            sku = str(item.get("sku", ""))

            if mgs:
                for mg in mgs:
                    standardized_data.append({
                        "category": cat,
                        "item": name,
                        "price": price,
                        "sku": sku,
                        "modifier": mg,
                    })
            else:
                standardized_data.append({
                    "category": cat,
                    "item": name,
                    "price": price,
                    "sku": sku,
                    "modifier": None,
                })

        return standardized_data
    except Exception as e:
        raise ValueError(f"Kwick POS parsing failed: {str(e)}")
