import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
import pyreadstat
import os

# ── App Settings ──────────────────────────────────────
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class ExcelAutomationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("📊 Excel Data Automation Tool")
        self.geometry("750x600")
        self.df = None

        self.build_ui()

    # ── UI Layout ──────────────────────────────────────
    def build_ui(self):

        # Title
        ctk.CTkLabel(self, text="📊 Excel Data Automation Tool",
                     font=("Arial", 22, "bold")).pack(pady=20)

        # Load Button
        ctk.CTkButton(self, text="📂 Load Excel File",
                      command=self.load_excel,
                      width=220, height=40).pack(pady=5)

        # File name label
        self.file_label = ctk.CTkLabel(self,
                          text="No file loaded...",
                          font=("Arial", 12))
        self.file_label.pack(pady=5)

        # Stats label
        self.stats_label = ctk.CTkLabel(self, text="",
                           font=("Arial", 13))
        self.stats_label.pack(pady=5)

        # ── Action Buttons Frame ───────────────────────
        frame = ctk.CTkFrame(self)
        frame.pack(pady=15, padx=20, fill="x")

        ctk.CTkLabel(frame, text="🔧 Data Cleaning Actions",
                     font=("Arial", 15, "bold")).pack(pady=10)

        # Buttons Grid
        btn_frame = ctk.CTkFrame(frame)
        btn_frame.pack(pady=5)

        actions = [
            ("🗑️ Remove Duplicates",   self.remove_duplicates),
            ("🧹 Remove Empty Rows",    self.remove_empty_rows),
            ("✂️  Trim Column Spaces",  self.trim_columns),
            ("🔢 Fill Missing Values",  self.fill_missing),
        ]

        for i, (text, cmd) in enumerate(actions):
            ctk.CTkButton(btn_frame, text=text, command=cmd,
                          width=200, height=35).grid(
                          row=i//2, column=i%2,
                          padx=10, pady=5)

        # ── Export Buttons ─────────────────────────────
        export_frame = ctk.CTkFrame(self)
        export_frame.pack(pady=10, padx=20, fill="x")

        ctk.CTkLabel(export_frame, text="💾 Export Options",
                     font=("Arial", 15, "bold")).pack(pady=10)

        exp_btn_frame = ctk.CTkFrame(export_frame)
        exp_btn_frame.pack(pady=5)

        ctk.CTkButton(exp_btn_frame, text="📗 Export to Excel",
                      command=self.export_excel,
                      width=200, height=35,
                      fg_color="green").grid(
                      row=0, column=0, padx=10, pady=5)

        ctk.CTkButton(exp_btn_frame, text="📦 Export to SPSS (.sav)",
                      command=self.export_spss,
                      width=200, height=35,
                      fg_color="#8B0000").grid(
                      row=0, column=1, padx=10, pady=5)

        # ── Log Box ────────────────────────────────────
        self.log_box = ctk.CTkTextbox(self, height=100,
                                       font=("Courier", 11))
        self.log_box.pack(pady=10, padx=20, fill="x")
        self.log("🚀 App started. Please load an Excel file.")

    # ── Functions ──────────────────────────────────────
    def log(self, message):
        self.log_box.insert("end", f"{message}\n")
        self.log_box.see("end")

    def load_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls")]
        )
        if path:
            self.df = pd.read_excel(path)
            name = os.path.basename(path)
            self.file_label.configure(text=f"📄 {name}")
            self.update_stats()
            self.log(f"✅ Loaded: {name}")

    def update_stats(self):
        if self.df is not None:
            self.stats_label.configure(
                text=f"Rows: {len(self.df):,}  |  "
                     f"Columns: {len(self.df.columns)}  |  "
                     f"Missing: {self.df.isnull().sum().sum():,}"
            )

    def remove_duplicates(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        before = len(self.df)
        self.df.drop_duplicates(inplace=True)
        removed = before - len(self.df)
        self.update_stats()
        self.log(f"🗑️  Removed {removed} duplicate rows.")

    def remove_empty_rows(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        before = len(self.df)
        self.df.dropna(how="all", inplace=True)
        removed = before - len(self.df)
        self.update_stats()
        self.log(f"🧹 Removed {removed} empty rows.")

    def trim_columns(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        self.df.columns = self.df.columns.str.strip()
        self.df = self.df.applymap(
            lambda x: x.strip() if isinstance(x, str) else x
        )
        self.log("✂️  Trimmed all column names and text values.")

    def fill_missing(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        num_cols  = self.df.select_dtypes(include="number").columns
        text_cols = self.df.select_dtypes(include="object").columns
        self.df[num_cols]  = self.df[num_cols].fillna(0)
        self.df[text_cols] = self.df[text_cols].fillna("N/A")
        self.update_stats()
        self.log("🔢 Filled missing: numbers→0, text→N/A")

    def export_excel(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")]
        )
        if path:
            self.df.to_excel(path, index=False)
            self.log(f"📗 Exported to Excel: {os.path.basename(path)}")
            messagebox.showinfo("Success", "Excel file saved!")

    def export_spss(self):
        if self.df is None:
            return messagebox.showwarning("Warning", "Load a file first!")
        path = filedialog.asksaveasfilename(
            defaultextension=".sav",
            filetypes=[("SPSS Files", "*.sav")]
        )
        if path:
            pyreadstat.write_sav(self.df, path)
            self.log(f"📦 Exported to SPSS: {os.path.basename(path)}")
            messagebox.showinfo("Success", "SPSS .sav file saved!")

# ── Run App ────────────────────────────────────────────
if __name__ == "__main__":
    app = ExcelAutomationApp()
    app.mainloop()