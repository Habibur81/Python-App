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
        show_sheet_checkboxes()
    except Exception as e:
        messagebox.showerror("Error", f"Could not open file:\n{e}")


def show_sheet_checkboxes():
    global sheet_vars
    sheet_vars = {}

    for widget in sheet_frame.winfo_children():
        widget.destroy()

    for sheet_name in workbook.sheetnames:
        var = tk.BooleanVar()
        sheet_vars[sheet_name] = var
        tk.Checkbutton(
            sheet_frame,
            text=sheet_name,
            variable=var,
            font=("Arial", 11),
            anchor="w",
            bg="#f0f0f0"
        ).pack(fill="x", padx=10, pady=3)


def run():
    if not workbook:
        messagebox.showwarning("No File", "Please open an Excel file first.")
        return

    selected = [name for name, var in sheet_vars.items() if var.get()]

    if not selected:
        messagebox.showwarning("No Selection", "Please select at least one sheet.")
        return

    # Calculate row counts for selected sheets
    # sheet_row_counts = {}
    # for sheet_name in selected:
    #     sheet = workbook[sheet_name]
    #     rows = list(sheet.iter_rows(values_only=True))
    #     sheet_row_counts[sheet_name] = len(rows)

    # Show row counts in a message box
    # counts_text = "\n".join([f"{name}: {count} rows" for name, count in sheet_row_counts.items()])
    # messagebox.showinfo("Selected Sheet Row Counts", f"Row counts for selected sheets:\n\n{counts_text}")

    # ── YOUR AUTOMATION WORK STARTS HERE ──────────────────────
    do_automation(selected)
    # ──────────────────────────────────────────────────────────


def do_automation(sheet_names):
    """
    For each sheet, create new columns with syntax formulas.
    Column A = Respondent ID
    A1 = Variable name (used for all new columns)
    Columns D onwards = Data
    For each column with data, insert a new column with: RespondentId=A, VariableName=A1
    """
    global workbook
    
    # Close the read-only workbook and reopen in write mode
    workbook.close()
    workbook = openpyxl.load_workbook(file_path_opened)
    
    for sheet_name in sheet_names:
        sheet = workbook[sheet_name]
        
        # Get the variable name from A1 (first row, first column)
        variable_name_base = sheet.cell(row=1, column=1).value or "Variable"
        
        # Get the last column with data
        max_col = sheet.max_column
        max_row = sheet.max_row
        
        #print(f"Processing sheet '{sheet_name}': Variable name from A1 = '{variable_name_base}'")
        
        # Collect the data columns first so numbering is left-to-right
        data_columns = []
        for col_idx in range(4, max_col + 1):
            # Check if this column has any data (excluding header)
            has_data = False
            for row_idx in range(4, max_row + 1):
                cell = sheet.cell(row=row_idx, column=col_idx)
                if cell.value is not None:
                    has_data = True
                    break
            if has_data:
                data_columns.append(col_idx)

        # Insert columns from right to left to avoid index shifts
        for reverse_index, col_idx in enumerate(reversed(data_columns), start=1):
            # Insert a new column after this data column
            sheet.insert_cols(col_idx + 1)
            
            # Get the header name for this column
            header_cell = sheet.cell(row=1, column=col_idx)
            column_name = header_cell.value or f"Col_{col_idx}"
            
            # Create unique variable name using left-to-right numbering
            unique_var_name = f"{variable_name_base}_OE{len(data_columns) - reverse_index + 1}"
            
            # Add header to new column
            sheet.cell(row=1, column=col_idx + 1).value = f"{column_name}_Syntax"

            # For each data row, create the syntax formula
            for row_idx in range(4, max_row + 1):
                respondent_id = sheet.cell(row=row_idx, column=1).value
                data_value = sheet.cell(row=row_idx, column=col_idx).value
                
                if respondent_id is not None and data_value is not None:
                    # Format the value: numeric without quotes, text with quotes
                    try:
                        # Try to convert to float/int
                        numeric_value = float(data_value)
                        if numeric_value.is_integer():
                            formatted_value = str(int(numeric_value))
                        else:
                            formatted_value = str(numeric_value)
                    except (ValueError, TypeError):
                        # If not numeric, keep as string with quotes
                        formatted_value = f"'{data_value}'"
                    
                    # Create syntax: RespondentId='XXX', VariableName=VALUE
                    syntax = f"RespondentId='{respondent_id}', {unique_var_name}={formatted_value}"
                    sheet.cell(row=row_idx, column=col_idx + 1).value = syntax
                        
        print(f"✓ Sheet '{sheet_name}': New columns with syntax created using '{variable_name_base}'")
    
    # Save the workbook
    try:
        # Convert path to Windows format if needed
        save_path = file_path_opened.replace('/', '\\')
        workbook.save(save_path)
        messagebox.showinfo("Success", f"Syntax columns created for {len(sheet_names)} sheet(s)!")
    except PermissionError:
        messagebox.showerror("Error", "Permission denied. Make sure the file is not open in Excel.")
    except Exception as e:
        messagebox.showerror("Error", f"Failed to save file:\n{e}")


# ── Main Window ───────────────────────────────────────────────
root = tk.Tk()
root.title("Open-End Syntax Creator")
root.geometry("520x520")
root.minsize(520, 520)
root.config(bg="#f0f0f0")
root.resizable(True, True)

# Center window on screen
root.update_idletasks()
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
window_width = 520
window_height = 520
x = (screen_width - window_width) // 2
y = (screen_height - window_height) // 2
root.geometry(f"{window_width}x{window_height}+{x}+{y}")

# Title
tk.Label(root, text="Excel Sheet Selector", font=("Arial", 13, "bold"),
         bg="#f0f0f0").pack(pady=(15, 5))

# Open Excel button and file name in one row
open_row_frame = tk.Frame(root, bg="#f0f0f0")
open_row_frame.pack(fill="x", padx=20, pady=3)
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
file_label.grid(row=0, column=1, sticky="nsew", padx=(10, 0), pady=0)

# Divider
tk.Frame(root, height=1, bg="#cccccc").pack(fill="x", padx=20, pady=8)

# Sheet checkboxes with scrollbar
list_frame = tk.Frame(root, bg="#f0f0f0")
list_frame.pack(fill="both", expand=True, padx=20, pady=(0, 5))

canvas = tk.Canvas(list_frame, bg="#f0f0f0", highlightthickness=0)
scrollbar = tk.Scrollbar(list_frame, orient="vertical", command=canvas.yview)
sheet_frame = tk.Frame(canvas, bg="#f0f0f0")

sheet_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
)

canvas.create_window((0, 0), window=sheet_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

# ── Bottom Run + Close buttons ─────────────────────────────────
bottom_btn_frame = tk.Frame(root, bg="#f0f0f0")
bottom_btn_frame.pack(pady=(10, 15), anchor="center")

tk.Button(bottom_btn_frame, text="▶ Run", command=run,
          font=("Arial", 10, "bold"), bg="#0078d4", fg="white",
          width=12, padx=8, pady=6, relief="flat").pack(side="left", padx=(0, 5))

tk.Button(bottom_btn_frame, text="✖ Close", command=root.destroy,
          font=("Arial", 10, "bold"), bg="#e53935", fg="white",
          width=12, padx=8, pady=6, relief="flat").pack(side="left", padx=(5, 0))

root.mainloop()