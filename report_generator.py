import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.drawing.image import Image as XLImage
import io
import os

class ExcelReportApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Report Generator")
        self.root.geometry("1000x700")

        # Data placeholders
        self.df = None
        self.pivot_df = None
        self.file_path = None

        # --- UI Layout ---
        
        # 1. Control Panel (Top)
        control_frame = tk.Frame(root, pady=10, padx=10, bg="#f0f0f0")
        control_frame.pack(fill=tk.X)

        self.btn_load = tk.Button(control_frame, text="1. Load CSV", command=self.load_csv, bg="#4CAF50", fg="white", font=("Arial", 10, "bold"))
        self.btn_load.pack(side=tk.LEFT, padx=5)

        self.lbl_file = tk.Label(control_frame, text="No file loaded", bg="#f0f0f0", fg="#333")
        self.lbl_file.pack(side=tk.LEFT, padx=10)

        self.btn_export = tk.Button(control_frame, text="2. Export to Excel", command=self.export_excel, bg="#2196F3", fg="white", font=("Arial", 10, "bold"), state=tk.DISABLED)
        self.btn_export.pack(side=tk.RIGHT, padx=5)

        # 2. Split View (Left: Stats/Data, Right: Charts)
        content_frame = tk.Frame(root, padx=10, pady=10)
        content_frame.pack(fill=tk.BOTH, expand=True)

        # Left Side
        left_frame = tk.Frame(content_frame, width=400)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tk.Label(left_frame, text="Data Summary", font=("Arial", 12, "bold")).pack(anchor="w")
        self.txt_summary = tk.Text(left_frame, height=10, width=50, bg="#FAFAFA")
        self.txt_summary.pack(fill=tk.X, pady=5)

        tk.Label(left_frame, text="Data Preview (First 50 rows)", font=("Arial", 12, "bold")).pack(anchor="w", pady=(10, 0))
        
        # Treeview for Data Preview
        self.tree_frame = tk.Frame(left_frame)
        self.tree_frame.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(self.tree_frame, show="headings")
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.configure(yscrollcommand=scrollbar.set)

        # Right Side (Charts)
        right_frame = tk.Frame(content_frame, bg="white", relief=tk.RIDGE, borderwidth=2)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(10, 0))

        tk.Label(right_frame, text="Analysis Visualization", bg="white", font=("Arial", 12, "bold")).pack(pady=5)
        
        self.chart_frame = tk.Frame(right_frame, bg="white")
        self.chart_frame.pack(fill=tk.BOTH, expand=True)

    def load_csv(self):
        file_path = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv")])
        if not file_path:
            return

        try:
            self.df = pd.read_csv(file_path)
            self.file_path = file_path
            self.lbl_file.config(text=os.path.basename(file_path))
            
            # Reset UI
            self.update_summary_stats()
            self.update_preview()
            self.generate_pivot_and_chart()
            self.btn_export.config(state=tk.NORMAL)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load CSV: {e}")

    def update_summary_stats(self):
        """Generates text-based summary statistics."""
        if self.df is None:
            return
        
        stats = self.df.describe().to_string()
        rows, cols = self.df.shape
        
        summary_text = f"Rows: {rows} | Columns: {cols}\n\n"
        summary_text += "--- Numerical Statistics ---\n"
        summary_text += stats
        
        self.txt_summary.delete(1.0, tk.END)
        self.txt_summary.insert(tk.END, summary_text)

    def update_preview(self):
        """Updates the Treeview with the first few rows."""
        # Clear old data
        for i in self.tree.get_children():
            self.tree.delete(i)
        
        # Set columns
        cols = list(self.df.columns)
        self.tree["columns"] = cols
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100)

        # Add rows (limit to 50 for performance)
        for _, row in self.df.head(50).iterrows():
            self.tree.insert("", "end", values=list(row))

    def generate_pivot_and_chart(self):
        """
        Smartly attempts to create a pivot table and chart.
        It looks for a text column to group by and a numeric column to sum.
        """
        # clear previous chart
        for widget in self.chart_frame.winfo_children():
            widget.destroy()

        # Identify categorical and numerical columns
        cat_cols = self.df.select_dtypes(include=['object']).columns
        num_cols = self.df.select_dtypes(include=['number']).columns

        if len(cat_cols) == 0 or len(num_cols) == 0:
            lbl = tk.Label(self.chart_frame, text="Not enough data types to generate chart.")
            lbl.pack()
            return

        # Default: Group by first categorical, Sum first numerical
        group_col = cat_cols[0]
        value_col = num_cols[0]

        # Create Pivot
        self.pivot_df = self.df.groupby(group_col)[value_col].sum().sort_values(ascending=False)

        # Generate Matplotlib Figure
        fig, ax = plt.subplots(figsize=(5, 4), dpi=100)
        self.pivot_df.plot(kind='bar', ax=ax, color='skyblue')
        ax.set_title(f"Total {value_col} by {group_col}")
        ax.set_ylabel(value_col)
        ax.set_xlabel(group_col)
        plt.tight_layout()

        # Embed in Tkinter
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)

        # Store fig for export
        self.current_fig = fig

    def export_excel(self):
        save_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Files", "*.xlsx")])
        if not save_path:
            return

        try:
            wb = Workbook()
            
            # --- Sheet 1: Raw Data ---
            ws_data = wb.active
            ws_data.title = "Raw Data"
            
            for r in dataframe_to_rows(self.df, index=False, header=True):
                ws_data.append(r)
            
            self.style_worksheet(ws_data)

            # --- Sheet 2: Summary Report ---
            ws_report = wb.create_sheet("Summary Report")
            
            # Add Title
            ws_report["A1"] = "Executive Summary"
            ws_report["A1"].font = Font(size=16, bold=True, color="0000FF")
            
            # Add Pivot Data
            ws_report["A3"] = "Pivot Table Analysis"
            ws_report["A3"].font = Font(bold=True)
            
            # Write pivot table (reset index to make it a dataframe again)
            pivot_reset = self.pivot_df.reset_index()
            rows = dataframe_to_rows(pivot_reset, index=False, header=True)
            
            start_row = 4
            for r_idx, row in enumerate(rows, 1):
                for c_idx, value in enumerate(row, 1):
                    cell = ws_report.cell(row=start_row + r_idx - 1, column=c_idx, value=value)
                    if r_idx == 1: # Header style
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

            # --- Add Chart Image ---
            # Save matplotlib figure to buffer
            img_buffer = io.BytesIO()
            self.current_fig.savefig(img_buffer, format='png')
            img_buffer.seek(0)
            
            # Add to Excel
            img = XLImage(img_buffer)
            img.anchor = "D4" # Place image next to data
            ws_report.add_image(img)

            wb.save(save_path)
            messagebox.showinfo("Success", "Excel Report generated successfully!")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to save Excel: {e}")

    def style_worksheet(self, ws):
        """Applies basic styling to a worksheet header."""
        # Header Styling
        header_fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
        header_font = Font(bold=True)
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')

        # Auto-adjust column width (simple approximation)
        for col in ws.columns:
            max_length = 0
            column = col[0].column_letter # Get the column name
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws.column_dimensions[column].width = adjusted_width

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelReportApp(root)
    root.mainloop()