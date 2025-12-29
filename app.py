import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from dbfread import DBF
from openpyxl import Workbook
import os

def convert_dbf_to_excel(dbf_path, excel_path):
    try:
        table = DBF(dbf_path, load=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "DBF Data"

        headers = table.field_names
        ws.append(headers)

        for record in table:
            ws.append([record[field] for field in headers])

        wb.save(excel_path)
        return True
    except Exception as e:
        print(f"Error: {e}")
        return False

def browse_file():
    file_path = filedialog.askopenfilename(filetypes=[("DBF files", "*.dbf")])
    if file_path:
        dbf_path_var.set(file_path)
        output_path = os.path.splitext(file_path)[0] + ".xlsx"
        excel_path_var.set(output_path)

def convert():
    dbf_path = dbf_path_var.get()
    excel_path = excel_path_var.get()
    if not dbf_path:
        messagebox.showerror("Error", "Please select a .dbf file.")
        return

    success = convert_dbf_to_excel(dbf_path, excel_path)
    if success:
        messagebox.showinfo("Success", f"Converted to:\n{excel_path}")
    else:
        messagebox.showerror("Failed", "Conversion failed. See console for details.")

# GUI Setup
root = tk.Tk()
root.title("DBF to Excel Converter  (Aftab Hussain Shar)")
root.geometry("500x250")
root.resizable(False, False)

# Style Theme
style = ttk.Style(root)
style.theme_use("clam")
style.configure("TButton", font=("Arial", 11), padding=6)
style.configure("TLabel", font=("Arial", 10))
style.configure("TEntry", padding=4)

# Variables
dbf_path_var = tk.StringVar()
excel_path_var = tk.StringVar()

# Widgets
ttk.Label(root, text="Select DBF File:").pack(pady=(20, 5))
ttk.Entry(root, textvariable=dbf_path_var, width=60).pack()
ttk.Button(root, text="Browse", command=browse_file).pack(pady=5)

ttk.Label(root, text="Excel Output Path:").pack(pady=(10, 5))
ttk.Entry(root, textvariable=excel_path_var, width=60).pack()

ttk.Button(root, text="Convert to Excel", command=convert).pack(pady=20)

# Start GUI
root.mainloop()
