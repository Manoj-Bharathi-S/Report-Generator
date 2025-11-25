import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import matplotlib
matplotlib.use("TkAgg") # Force Matplotlib to use Tkinter backend
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image as XLImage
import io
import os

class ResizableDashboard:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Analytics Dashboard v5.0")
        self.root.geometry("1300x850")

        # --- Data State ---
        self.df = None
        self.pivot_df = None
        self.current_fig = None
        
        # Toggles
        self.show_data_var = tk.BooleanVar(value=True)
        self.show_stats_var = tk.BooleanVar(value=True)

        # --- TOP CONTROL BAR ---
        top_bar = tk.Frame(root, bg="#2c3e50", pady=10, padx=15)
        top_bar.pack(fill=tk.X)

        btn_load = tk.Button(top_bar, text="📂 1. Load CSV", command=self.load_csv, bg="#27ae60", fg="white", font=("Segoe UI", 10, "bold"), padx=10)
        btn_load.pack(side=tk.LEFT, padx=(0, 10))

        self.btn_export = tk.Button(top_bar, text="💾 3. Export Excel", command=self.export_excel, bg="#2980b9", fg="white", font=("Segoe UI", 10, "bold"), padx=10, state=tk.DISABLED)
        self.btn_export.pack(side=tk.LEFT, padx=(0, 20))

        # Toggles
        toggle_frame = tk.Frame(top_bar, bg="#2c3e50")
        toggle_frame.pack(side=tk.LEFT)

        tk.Checkbutton(toggle_frame, text="Show Data Preview", variable=self.show_data_var, 
                       command=self.toggle_preview, bg="#2c3e50", fg="white", selectcolor="#34495e", activebackground="#2c3e50", activeforeground="white").pack(side=tk.LEFT, padx=10)

        tk.Checkbutton(toggle_frame, text="Show Statistics", variable=self.show_stats_var, 
                       command=self.toggle_stats, bg="#2c3e50", fg="white", selectcolor="#34495e", activebackground="#2c3e50", activeforeground="white").pack(side=tk.LEFT, padx=10)

        self.lbl_status = tk.Label(top_bar, text="Ready", bg="#2c3e50", fg="#bdc3c7", font=("Segoe UI", 9, "italic"))
        self.lbl_status.pack(side=tk.RIGHT)

        # --- LAYOUT MANAGER (PANED WINDOWS) ---
        
        # 1. Main Horizontal Split (Left Panel vs Right Panel)
        self.main_split = tk.PanedWindow(root, orient=tk.HORIZONTAL, sashwidth=8, bg="#bdc3c7", sashrelief=tk.RAISED)
        self.main_split.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # --- LEFT PANEL (Settings + Data Preview) ---
        self.left_frame = tk.Frame(self.main_split, bg="white", width=450)
        self.main_split.add(self.left_frame)

        # 2. Analysis Config (Fixed at top of left panel)
        config_frame = tk.LabelFrame(self.left_frame, text="2. Analysis Configuration", font=("Segoe UI", 11, "bold"), padx=15, pady=15, bg="white")
        config_frame.pack(fill=tk.X, padx=10, pady=10)

        tk.Label(config_frame, text="Group By:", bg="white").pack(anchor="w")
        self.cb_cat = ttk.Combobox(config_frame, state="readonly")
        self.cb_cat.pack(fill=tk.X, pady=5)

        tk.Label(config_frame, text="Calculate Value:", bg="white").pack(anchor="w")
        self.cb_val = ttk.Combobox(config_frame, state="readonly")
        self.cb_val.pack(fill=tk.X, pady=5)

        tk.Label(config_frame, text="Operation:", bg="white").pack(anchor="w")
        self.cb_agg = ttk.Combobox(config_frame, values=["Sum", "Average", "Count", "Max", "Min"], state="readonly")
        self.cb_agg.current(0)
        self.cb_agg.pack(fill=tk.X, pady=5)

        tk.Button(config_frame, text="GENERATE CHART", command=self.generate_analysis, bg="#e67e22", fg="white", font=("Segoe UI", 10, "bold")).pack(fill=tk.X, pady=15)

        # 3. Data Preview (Fill rest of left panel)
        self.preview_container = tk.Frame(self.left_frame, bg="white")
        self.preview_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        tk.Label(self.preview_container, text="Data Preview", font=("Segoe UI", 10, "bold"), bg="white").pack(anchor="w")
        
        tree_frame = tk.Frame(self.preview_container)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        
        self.tree = ttk.Treeview(tree_frame, show="headings")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree.pack(fill=tk.BOTH, expand=True)

        # --- RIGHT PANEL (Vertical Split: Stats vs Chart) ---
        self.right_split = tk.PanedWindow(self.main_split, orient=tk.VERTICAL, sashwidth=8, bg="#bdc3c7", sashrelief=tk.RAISED)
        self.main_split.add(self.right_split)

        # 4. Statistics Container
        self.stats_container = tk.Frame(self.right_split, bg="#f5f6fa", height=150)
        
        self.stats_inner_frame = tk.Frame(self.stats_container, bg="#f5f6fa") # Wrapper for padding
        self.stats_inner_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        tk.Label(self.stats_inner_frame, text="Statistical Summary", font=("Segoe UI", 11, "bold"), bg="#f5f6fa", fg="#333").pack(anchor="w")
        self.txt_stats = tk.Text(self.stats_inner_frame, height=6, bg="white", font=("Consolas", 9), relief=tk.FLAT)
        self.txt_stats.pack(fill=tk.BOTH, expand=True, pady=5)

        # 5. Chart Container
        self.chart_container = tk.Frame(self.right_split, bg="white", relief=tk.RIDGE, bd=1)
        self.right_split.add(self.chart_container) 
        
        self.placeholder_lbl = tk.Label(self.chart_container, text="Chart Area\n(Load CSV -> Configure -> Generate)", bg="white", fg="#95a5a6")
        self.placeholder_lbl.place(relx=0.5, rely=0.5, anchor="center")

        # Initial Toggle State
        self.toggle_preview()
        self.toggle_stats()

    def toggle_preview(self):
        if self.show_data_var.get():
            self.preview_container.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        else:
            self.preview_container.pack_forget()

    def toggle_stats(self):
        if self.show_stats_var.get():
            if self.stats_container not in self.right_split.panes():
                self.right_split.add(self.stats_container)
                self.right_split.paneconfigure(self.stats_container, height=200) 
                # Re-order to ensure stats is top
                self.right_split.forget(self.chart_container)
                self.right_split.add(self.stats_container)
                self.right_split.add(self.chart_container)
        else:
            if self.stats_container in self.right_split.panes():
                self.right_split.forget(self.stats_container)

    def load_csv(self):
        file_path = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv")])
        if not file_path: return

        try:
            self.df = pd.read_csv(file_path)
            self.lbl_status.config(text=f"Loaded: {os.path.basename(file_path)}")
            
            # Setup Columns
            cols = list(self.df.columns)
            self.df_numeric = self.df.select_dtypes(include=['number'])
            num_cols = list(self.df_numeric.columns)
            if not num_cols: num_cols = cols

            self.cb_cat['values'] = cols
            self.cb_val['values'] = num_cols
            if cols: self.cb_cat.current(0)
            if num_cols: self.cb_val.current(0)

            self.update_preview()
            self.update_statistics()
            self.btn_export.config(state=tk.DISABLED)

        except Exception as e:
            messagebox.showerror("Error", f"Failed to load file: {e}")

    def update_preview(self):
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = list(self.df.columns)
        for col in self.df.columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100)
        for _, row in self.df.head(100).iterrows():
            self.tree.insert("", "end", values=list(row))

    def update_statistics(self):
        if self.df is None: return
        stats = self.df.describe().to_string()
        rows, cols = self.df.shape
        header = f"Rows: {rows} | Cols: {cols}\n" + "-"*40 + "\n"
        self.txt_stats.delete(1.0, tk.END)
        self.txt_stats.insert(tk.END, header + stats)

    def generate_analysis(self):
        if self.df is None: return

        cat = self.cb_cat.get()
        val = self.cb_val.get()
        op = self.cb_agg.get()

        if not cat or not val:
            messagebox.showwarning("Input Missing", "Select both columns.")
            return

        try:
            clean_df = self.df.copy()
            clean_df[val] = pd.to_numeric(clean_df[val], errors='coerce')
            clean_df = clean_df.dropna(subset=[val])

            if op == "Sum": self.pivot_df = clean_df.groupby(cat)[val].sum()
            elif op == "Average": self.pivot_df = clean_df.groupby(cat)[val].mean()
            elif op == "Count": self.pivot_df = clean_df.groupby(cat)[val].count()
            elif op == "Max": self.pivot_df = clean_df.groupby(cat)[val].max()
            elif op == "Min": self.pivot_df = clean_df.groupby(cat)[val].min()

            self.pivot_df = self.pivot_df.sort_values(ascending=False).head(15)

            for w in self.chart_container.winfo_children(): w.destroy()

            fig, ax = plt.subplots(figsize=(6, 5), dpi=100)
            self.pivot_df.plot(kind='bar', ax=ax, color='#3498db', alpha=0.9, edgecolor='#2980b9')
            
            ax.set_title(f"Top 15 {cat} by {op} ({val})", fontsize=11, fontweight='bold')
            ax.set_ylabel(val)
            plt.xticks(rotation=45, ha='right', fontsize=9)
            plt.tight_layout()

            canvas = FigureCanvasTkAgg(fig, master=self.chart_container)
            canvas.draw()
            canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
            
            self.current_fig = fig
            self.btn_export.config(state=tk.NORMAL)

        except Exception as e:
            messagebox.showerror("Analysis Failed", f"Error: {e}")

    def export_excel(self):
        if self.current_fig is None: return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
        if not path: return

        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Analysis"
            ws["A1"] = "Analysis Report"
            ws["A1"].font = Font(size=16, bold=True)
            
            rows = dataframe_to_rows(self.pivot_df.reset_index(), index=False, header=True)
            for r_idx, row in enumerate(rows, 1):
                for c_idx, val in enumerate(row, 1):
                    cell = ws.cell(row=r_idx+3, column=c_idx, value=val)
                    if r_idx == 1:
                        cell.fill = PatternFill(start_color="3498db", end_color="3498db", fill_type="solid")
                        cell.font = Font(color="white", bold=True)
            
            img_buf = io.BytesIO()
            self.current_fig.savefig(img_buf, format='png')
            img_buf.seek(0)
            img = XLImage(img_buf)
            img.anchor = "E4"
            ws.add_image(img)

            wb.save(path)
            messagebox.showinfo("Exported", f"Saved to {path}")

        except Exception as e:
            messagebox.showerror("Export Error", str(e))

if __name__ == "__main__":
    root = tk.Tk()
    app = ResizableDashboard(root)
    root.mainloop()