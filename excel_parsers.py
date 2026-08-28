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
    Placeholder for your upcoming Kwick POS mapping.
    """
    try:
        df = pd.read_excel(file_path)
        cols = df.columns.tolist()
        
        # TODO: Once you see the Kwick POS excel headers, map them here:
        # Example: Kwick might use 'Dept', 'Product Name', 'Cost' instead of Clover's terms.
        cat_field = 'Department' if 'Department' in cols else cols[0] 
        item_field = 'Product Name' if 'Product Name' in cols else cols[1]
        
        standardized_data = []
        for _, row in df.iterrows():
            record = {
                "category": str(row[cat_field]) if pd.notna(row[cat_field]) else "Uncategorized",
                "item": str(row[item_field]) if pd.notna(row[item_field]) else "Unnamed Item",
                "price": "", # Map Kwick price col
                "sku": "",   # Map Kwick SKU col
                "modifier": None
            }
            standardized_data.append(record)
            
        return standardized_data
    except Exception as e:
        raise ValueError(f"Kwick POS parsing failed: {str(e)}")
