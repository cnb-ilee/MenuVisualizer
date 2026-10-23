import tkinter as tk
from tkinter import ttk

class UniversalTreeViewer(ttk.Frame):
    def __init__(self, parent):
        super().__init__(parent, padding="10")
        self.pack(fill=tk.BOTH, expand=True)
        self.setup_ui()

    def setup_ui(self):
        # Setup Scrollbars
        vsb = ttk.Scrollbar(self, orient="vertical")
        hsb = ttk.Scrollbar(self, orient="horizontal")

        # Setup Treeview Component
        self.tree = ttk.Treeview(
            self, 
            columns=("Price", "SKU"), 
            yscrollcommand=vsb.set, 
            xscrollcommand=hsb.set
        )
        
        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)

        # Formats and Headers
        self.tree.heading("#0", text="Menu / Inventory Structure", anchor=tk.W)
        self.tree.heading("Price", text="Price", anchor=tk.W)
        self.tree.heading("SKU", text="SKU/Code", anchor=tk.W)
        
        self.tree.column("#0", width=450, minwidth=250)
        self.tree.column("Price", width=100, minwidth=70)
        self.tree.column("SKU", width=150, minwidth=100)

        # Layout Pack
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

    def display_data(self, standardized_data):
        """
        Accepts standardized POS dictionary records and draws the tree structure.
        """
        # Clear existing entries
        for item in self.tree.get_children():
            self.tree.delete(item)

        categories = {}

        for row in standardized_data:
            cat_name = row["category"]
            item_name = row["item"]
            price_val = row["price"]
            sku_val = row["sku"]
            mod_name = row["modifier"]

            # 1. Parent Node: Category
            if cat_name not in categories:
                cat_node = self.tree.insert("", "end", text=cat_name, open=False)
                categories[cat_name] = {"node_id": cat_node, "items": {}}

            # 2. Child Node: Item
            cat_data = categories[cat_name]
            if item_name not in cat_data["items"]:
                item_node = self.tree.insert(
                    cat_data["node_id"], 
                    "end", 
                    text=item_name, 
                    values=(price_val, sku_val)
                )
                cat_data["items"][item_name] = item_node
            
            # 3. Grandchild Node: Modifier (If exists)
            if mod_name:
                mods = [m.strip() for m in str(mod_name).split(";") if m.strip()] if ";" in str(mod_name) else [str(mod_name)]
                for m in mods:
                    self.tree.insert(cat_data["items"][item_name], "end", text=m, values=("", ""))
