import os
import sys
import sqlite3
import tkinter as tk
from tkinter import filedialog, messagebox


def open_sqlite_db():
    file_path = filedialog.askopenfilename(
        title="Select SQLite Database",
        filetypes=[("SQLite Database", "*.db;*.sqlite;*.sqlite3"), ("All Files", "*.*")]
    )

    if not file_path:
        return

    file_label_var.set(file_path)

    try:
        conn = sqlite3.connect(file_path)
        cursor = conn.cursor()

        project_info = cursor.execute("SELECT ProjectName, Version FROM T_ProjectInfo").fetchone()
        
        conn.close()

        if project_info:
            project_info_var.set(f"Project Name: {project_info[0]} | Version: {project_info[1]}")
        else:
            project_info_var.set("Project Name: N/A | Version: N/A")

    except sqlite3.Error as e:
        messagebox.showerror("SQLite Error", f"Could not open database:\n{e}")

def run():
    file_path = file_label_var.get()
    if file_path == "No file selected":
        messagebox.showwarning("No File", "Please select a SQLite database file first.")
        return

    try:
        conn = sqlite3.connect(file_path)
        cursor = conn.cursor()
        ProjectInfo = cursor.execute("SELECT ProjectName FROM T_ProjectInfo").fetchone()
        AllQT = cursor.execute("SELECT DISTINCT QId, QType FROM T_Question WHERE QId IS NOT NULL").fetchall()

        allVariableList = [(qid, qtype) for qid, qtype in AllQT]

        if not allVariableList:
            messagebox.showinfo("SPSS Syntax Creator", "No rows found in the selected database.")
            conn.close()
            return

        altertypelist = {
            "Id": 1,
            "RespondentId": 3,
            "Latitude": 3,
            "Longitude": 3,
            "SurveyDateTime": 3,
            "SurveyEndTime": 3,
            "LengthOfIntv": 1,
        }

        for qid, qtype in allVariableList:
            try:
                qtype_int = int(qtype)
            except (TypeError, ValueError):
                qtype_int = qtype

            if qtype_int in (1, 3, 4, 16, 41, 50, 51):
                altertypelist[str(qid)] = qtype_int
            elif qtype_int in (2, 5, 12, 17):       
                rows = cursor.execute(
                    "SELECT QId, AttributeValue FROM T_OptAttribute WHERE QId = ?",
                    (qid,)
                ).fetchall()
                for qid2, attr_value in rows:
                    key = f"{qid2}_{attr_value}"
                    altertypelist[key] = qtype_int
            elif qtype_int in (48, 60):
                rows = cursor.execute(
                    "SELECT QId, AttributeValue, LinkId1 FROM T_OptAttribute WHERE QId = ?",
                    (qid,)
                ).fetchall()
                for qid2, attr_value, linkid in rows:
                    if linkid is not None and linkid != "":
                        key = f"{qid2}_{attr_value}"
                        altertypelist[key] = linkid
            elif qtype_int == 7:
                rows = cursor.execute(
                    "SELECT QId, AttributeValue, LinkId1, LinkId2 FROM T_OptAttribute WHERE QId = ?",
                    (qid,)
                ).fetchall()
                for qid2, attr_value, linkid1, linkid2 in rows:
                    if linkid1 is not None and linkid1 != "":
                        key = f"{qid2}_{attr_value}"
                        altertypelist[key] = [linkid1, linkid2]
            elif qtype_int == 8:
                rows = cursor.execute(
                    "SELECT QId, AttributeValue, LinkId1, LinkId2 FROM T_OptAttribute WHERE QId = ?",
                    (qid,)
                ).fetchall()
                for qid2, attr_value, linkid1, linkid2 in rows:
                    if linkid1 is not None and linkid1 != "":
                        rows = cursor.execute(
                            "SELECT QId, AttributeValue FROM T_GridInfo WHERE QId = ?",
                            (linkid2,)
                        ).fetchall()
                        for qid3, attr_value2 in rows:
                            key = f"{qid2}_{attr_value}_{attr_value2}"
                            altertypelist[key] = [linkid1, qid3]            
            else:
                print(f"Branch other for QId {qid} with qtype {qtype}")

        
        conn.close()

        fileName = "01." + str(ProjectInfo[0]).strip().replace(" ", "_").replace("/", "_")
        print(f"Project Name: {fileName}")




        # dict_text = "\n".join(f"{key}: {value}" for key, value in altertypelist.items())
        # messagebox.showinfo("Alter Type Dictionary", dict_text)

    except sqlite3.Error as e:
        messagebox.showerror("SQLite Error", f"Could not read database:\n{e}")

# ── Main Window ───────────────────────────────────────────────
root = tk.Tk()
root.title("SPSS Syntax Creator")
root.geometry("520x520")
root.minsize(420, 420)
root.config(bg="#f0f0f0")
root.resizable(True, True)

# Center window on screen
root.update_idletasks()
screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
window_width = 420
window_height = 420
x = (screen_width - window_width) // 2
y = (screen_height - window_height) // 2
root.geometry(f"{window_width}x{window_height}+{x}+{y}")

# Title
tk.Label(root, text="SPSS Syntax Creator", font=("Arial", 13, "bold"), bg="#f0f0f0").pack(pady=(15, 5))

project_info_var = tk.StringVar(value="Project Name: N/A | Version: N/A")
tk.Label(root, textvariable=project_info_var, font=("Arial", 11), bg="#f0f0f0").pack(pady=(0, 12))

# Open Excel button and file name in one row
open_row_frame = tk.Frame(root, bg="#f0f0f0")
open_row_frame.pack(fill="x", padx=20, pady=3)
open_row_frame.columnconfigure(0, weight=1)
open_row_frame.columnconfigure(1, weight=9)
open_row_frame.rowconfigure(0, weight=1)

tk.Button(open_row_frame, text="📂", command=open_sqlite_db,
          font=("Arial", 11), bg="#0E2519", fg="white",
          padx=2, pady=3, relief="flat").grid(row=0, column=0, sticky="nsew")

file_label_var = tk.StringVar(value="No file selected")
file_label = tk.Entry(open_row_frame, textvariable=file_label_var,
                      font=("Arial", 9), fg="black", bg="#ffffff",
                      relief="sunken", borderwidth=1, state="readonly")
file_label.grid(row=0, column=1, sticky="nsew", padx=(10, 0), pady=0)


# ── Bottom Run + Close buttons ─────────────────────────────────
bottom_btn_frame = tk.Frame(root, bg="#f0f0f0")
bottom_btn_frame.pack(pady=(10, 15), anchor="center")

tk.Button(bottom_btn_frame, text="▶ Run", command=run,
          font=("Arial", 10, "bold"), bg="#0078d4", fg="white",
          width=8, padx=5, pady=2, relief="flat").pack(side="left", padx=(0, 5))

tk.Button(bottom_btn_frame, text="✖ Close", command=root.destroy,
          font=("Arial", 10, "bold"), bg="#e53935", fg="white",
          width=8, padx=5, pady=2, relief="flat").pack(side="left", padx=(5, 0))


root.mainloop()