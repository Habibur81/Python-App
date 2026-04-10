import tkinter as tk
from tkinter import filedialog, messagebox
import openpyxl

workbook = None
sheet_vars = {}
file_path_opened = None

def open_excel_file():
    global workbook, sheet_vars, file_path_opened

    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls"), ("All Files", "*.*")]
    )

    if not file_path:
        return

    try:
        workbook = openpyxl.load_workbook(file_path, data_only=True)
        file_path_opened = file_path
        file_label_var.set(file_path.split('/')[-1])
        # messagebox.showinfo("Success", f"Opened: {file_path.split('/')[-1]}")
    except Exception as e:
        messagebox.showerror("Error", f"Could not open file:\n{e}")

# ── Window ──────────────────────────────
root = tk.Tk()
root.title("Open-End Syntax Creator")
root.geometry("520x100")
root.config(bg="#f0f0f0")

open_row_frame = tk.Frame(root, bg="#f0f0f0")
open_row_frame.pack(fill="x", padx=20, pady=20)
open_row_frame.columnconfigure(0, weight=1)
open_row_frame.columnconfigure(1, weight=9)
open_row_frame.rowconfigure(0, weight=1)

tk.Button(open_row_frame, text="📂", command=open_excel_file,
          font=("Arial", 11), bg="#0E2519", fg="white",
          padx=2, pady=3, relief="flat").grid(row=0, column=0, sticky="nsew")

file_label_var = tk.StringVar(value="No file selected")
file_label = tk.Entry(open_row_frame, textvariable=file_label_var,
                      font=("Arial", 9), fg="black", bg="#ffffff",
                      relief="sunken", borderwidth=1, state="readonly")
file_label.grid(row=0, column=1, sticky="nsew", padx=(10, 0))

root.mainloop()



