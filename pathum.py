import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl
from openpyxl import load_workbook

class ExcelSearchApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Material Search Tool")
        self.root.geometry("800x600")
        
        # Data storage
        self.all_data = []
        self.filtered_data = []
        
        # Create UI
        self.create_widgets()
        
    def create_widgets(self):
        # Top frame for file selection and search
        top_frame = tk.Frame(self.root, padx=10, pady=10)
        top_frame.pack(fill=tk.X)
        
        # File selection
        file_frame = tk.Frame(top_frame)
        file_frame.pack(fill=tk.X, pady=(0, 10))
        
        tk.Button(file_frame, text="Load Excel File", 
                 command=self.load_file).pack(side=tk.LEFT)
        
        self.file_label = tk.Label(file_frame, text="No file loaded", 
                                   fg="gray")
        self.file_label.pack(side=tk.LEFT, padx=10)
        
        # Search bar
        search_frame = tk.Frame(top_frame)
        search_frame.pack(fill=tk.X)
        
        tk.Label(search_frame, text="Search:").pack(side=tk.LEFT)
        
        self.search_var = tk.StringVar()
        self.search_var.trace('w', self.on_search)
        
        self.search_entry = tk.Entry(search_frame, textvariable=self.search_var,
                                     font=("Arial", 12))
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        tk.Button(search_frame, text="Clear", 
                 command=self.clear_search).pack(side=tk.LEFT)
        
        # Results count
        self.count_label = tk.Label(top_frame, text="", fg="blue")
        self.count_label.pack(anchor=tk.W, pady=(5, 0))
        
        # Treeview for data display
        tree_frame = tk.Frame(self.root)
        tree_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Scrollbars
        vsb = ttk.Scrollbar(tree_frame, orient="vertical")
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal")
        
        # Treeview
        self.tree = ttk.Treeview(tree_frame, columns=("Material", "MM Code"),
                                show="headings", yscrollcommand=vsb.set,
                                xscrollcommand=hsb.set)
        
        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)
        
        # Column headers
        self.tree.heading("Material", text="Material Name")
        self.tree.heading("MM Code", text="MM Code")
        
        self.tree.column("Material", width=400, anchor=tk.W)
        self.tree.column("MM Code", width=200, anchor=tk.W)
        
        # Grid layout
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        
        tree_frame.grid_rowconfigure(0, weight=1)
        tree_frame.grid_columnconfigure(0, weight=1)
        
        # Enable copying
        self.tree.bind('<Control-c>', self.copy_selection)
        self.tree.bind('<Command-c>', self.copy_selection)  # For Mac
        
        # Bottom info frame
        bottom_frame = tk.Frame(self.root, padx=10, pady=5)
        bottom_frame.pack(fill=tk.X)
        
        tk.Label(bottom_frame, text="Tip: Select rows and press Ctrl+C to copy",
                fg="gray", font=("Arial", 9)).pack(anchor=tk.W)
        
    def load_file(self):
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        try:
            wb = load_workbook(file_path, data_only=True)
            ws = wb.active
            
            # Clear existing data
            self.all_data = []
            
            # Read data from columns B and C (skip header if exists)
            for row in ws.iter_rows(min_row=2, min_col=2, max_col=4):
                material = row[2].value
                mm_code = row[0].value
                
                # Skip empty rows
                if material or mm_code:
                    self.all_data.append({
                        'material': str(material) if material else "",
                        'mm_code': str(mm_code) if mm_code else ""
                    })
            
            wb.close()
            
            # Update UI
            self.file_label.config(text=f"Loaded: {file_path.split('/')[-1]}", 
                                  fg="green")
            self.filtered_data = self.all_data.copy()
            self.update_tree()
            
            messagebox.showinfo("Success", 
                              f"Loaded {len(self.all_data)} records successfully!")
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load file:\n{str(e)}")
    
    def on_search(self, *args):
        search_text = self.search_var.get().lower()
        
        if not search_text:
            self.filtered_data = self.all_data.copy()
        else:
            self.filtered_data = [
                item for item in self.all_data
                if search_text in item['material'].lower()
            ]
        
        self.update_tree()
    
    def update_tree(self):
        # Clear existing items
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Insert filtered data
        for item in self.filtered_data:
            self.tree.insert("", tk.END, values=(item['material'], item['mm_code']))
        
        # Update count
        total = len(self.all_data)
        shown = len(self.filtered_data)
        
        if total == 0:
            self.count_label.config(text="No data loaded")
        elif shown == total:
            self.count_label.config(text=f"Showing all {total} records")
        else:
            self.count_label.config(text=f"Showing {shown} of {total} records")
    
    def clear_search(self):
        self.search_var.set("")
        self.search_entry.focus()
    
    def copy_selection(self, event):
        # Get selected items
        selected_items = self.tree.selection()
        
        if not selected_items:
            return
        
        # Build clipboard text
        clipboard_text = []
        for item in selected_items:
            values = self.tree.item(item, 'values')
            clipboard_text.append('\t'.join(values))
        
        # Copy to clipboard
        self.root.clipboard_clear()
        self.root.clipboard_append('\n'.join(clipboard_text))
        
        # Show feedback
        self.root.update()

def main():
    root = tk.Tk()
    app = ExcelSearchApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()