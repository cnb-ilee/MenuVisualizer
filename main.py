import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# Import our compartmentalized modules
from excel_parsers import parse_clover_export, parse_kwick_pos_export
from tree_viewer import UniversalTreeViewer

class MainApplication:
    def __init__(self, root):
        self.root = root
        self.root.title("Multi-POS Inventory Tree Viewer")
        self.root.geometry("850x650")

        # Top Bar: File Type & Loading Controls
        self.control_frame = ttk.Frame(root, padding="10")
        self.control_frame.pack(fill=tk.X)

        ttk.Label(self.control_frame, text="Select POS Format:").pack(side=tk.LEFT, padx=5)
        
        # Dropdown selection for POS system type
        self.pos_type_var = tk.StringVar(value="Clover")
        self.pos_selector = ttk.Combobox(
            self.control_frame, 
            textvariable=self.pos_type_var, 
            values=["Clover", "Kwick POS"], 
            state="readonly",
            width=12
        )
        self.pos_selector.pack(side=tk.LEFT, padx=5)

        self.load_btn = ttk.Button(self.control_frame, text="Import & View Excel", command=self.import_file)
        self.load_btn.pack(side=tk.LEFT, padx=10)

        self.status_label = ttk.Label(self.control_frame, text="Ready", font=("Arial", 9, "italic"))
        self.status_label.pack(side=tk.RIGHT, padx=5)

        # Main Visualization Canvas
        self.viewer_widget = UniversalTreeViewer(root)

    def import_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if not file_path:
            return

        selected_pos = self.pos_type_var.get()
        self.status_label.config(text="Processing parsing logic...")
        
        try:
            # Route processing based on file selection rules
            if selected_pos == "Clover":
                parsed_records = parse_clover_export(file_path)
            elif selected_pos == "Kwick POS":
                parsed_records = parse_kwick_pos_export(file_path)
            else:
                raise ValueError("Unknown POS Engine Profile chosen.")

            # Hand standardized payload directly over to GUI pipeline
            self.viewer_widget.display_data(parsed_records)
            self.status_label.config(text=f"Loaded: {file_path.split('/')[-1]}")
            messagebox.showinfo("Import Success", f"Successfully mapped hierarchy into standard visual engine.")

        except Exception as e:
            self.status_label.config(text="Error on last action")
            messagebox.showerror("IO Processing Error", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = MainApplication(root)
    root.mainloop()
