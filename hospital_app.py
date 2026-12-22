import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook

# Keep Hospital_Data.xlsx in the same folder as this Python file.
EXCEL_FILE = Path(__file__).resolve().parent / "Hospital_Data.xlsx"
SHEET_NAME = "Emergency"

COLUMNS = [
    "SR NO", "Patient", "Helper", "Helper_Contact",
    "Patient_Contact", "Helper_Relation",
    "Admission_Date", "Admission time"
]

# ---------------- Excel setup ----------------
try:
    workbook = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in workbook.sheetnames:
        raise ValueError(f"Worksheet '{SHEET_NAME}' was not found.")

    sheet = workbook[SHEET_NAME]
    actual_headers = [sheet.cell(1, col).value for col in range(1, len(COLUMNS) + 1)]
    if actual_headers != COLUMNS:
        raise ValueError(
            "The column headings in row 1 do not match the expected headings.\n"
            f"Expected: {COLUMNS}\nFound: {actual_headers}"
        )
except Exception as exc:
    # Show a clear error before opening the main application.
    error_root = tk.Tk()
    error_root.withdraw()
    messagebox.showerror("Workbook setup error", str(exc))
    error_root.destroy()
    raise SystemExit(1)


# ---------------- Window and theme ----------------
root = tk.Tk()
root.title("Hospital Emergency Management System")
root.geometry("1120x760")
root.minsize(980, 680)
root.configure(bg="#edf3f8")

style = ttk.Style()
style.theme_use("clam")
style.configure("TFrame", background="#edf3f8")
style.configure("Card.TFrame", background="#ffffff")
style.configure("TLabel", background="#ffffff", foreground="#243b53",
                font=("Segoe UI", 10))
style.configure("Heading.TLabel", background="#ffffff", foreground="#173b57",
                font=("Segoe UI", 15, "bold"))
style.configure("TEntry", padding=8, fieldbackground="#f7fafc")
style.configure("TCombobox", padding=8, fieldbackground="#f7fafc")
style.configure("Primary.TButton", background="#1677a8", foreground="white",
                padding=(14, 9), font=("Segoe UI", 10, "bold"))
style.map("Primary.TButton", background=[("active", "#105c85")])
style.configure("Secondary.TButton", background="#e2edf5", foreground="#173b57",
                padding=(12, 9), font=("Segoe UI", 10, "bold"))
style.configure("Treeview", rowheight=29, font=("Segoe UI", 9),
                background="white", fieldbackground="white")
style.configure("Treeview.Heading", background="#173b57", foreground="white",
                font=("Segoe UI", 9, "bold"), padding=8)

# Header
header = tk.Frame(root, bg="#173b57", height=94)
header.pack(fill="x")
header.pack_propagate(False)
tk.Label(header, text="✚  HOSPITAL MANAGEMENT SYSTEM",
         bg="#173b57", fg="white", font=("Segoe UI", 21, "bold")).pack(pady=(15, 2))
tk.Label(header, text="Emergency Patient Registration Portal",
         bg="#173b57", fg="#c8dfef", font=("Segoe UI", 10)).pack()

main = ttk.Frame(root, padding=18)
main.pack(fill="both", expand=True)

# Registration card
form = tk.LabelFrame(main, text=" PATIENT REGISTRATION ",
                     bg="white", fg="#1677a8", font=("Segoe UI", 11, "bold"),
                     padx=16, pady=12, bd=1, relief="solid")
form.pack(fill="x", pady=(0, 14))
form.columnconfigure(1, weight=1)
form.columnconfigure(3, weight=1)

entries = {}

def add_entry(label, key, row, col):
    ttk.Label(form, text=label).grid(row=row, column=col, sticky="w",
                                     padx=9, pady=8)
    widget = ttk.Entry(form)
    widget.grid(row=row, column=col + 1, sticky="ew", padx=9, pady=8)
    entries[key] = widget

add_entry("Patient Name", "Patient", 0, 0)
add_entry("Helper Name", "Helper", 0, 2)
add_entry("Helper Contact", "Helper_Contact", 1, 0)
add_entry("Patient Contact", "Patient_Contact", 1, 2)

ttk.Label(form, text="Helper Relation").grid(row=2, column=0, sticky="w",
                                             padx=9, pady=8)
relation = ttk.Combobox(
    form, state="readonly",
    values=["Father", "Mother", "Brother", "Sister", "Husband", "Wife",
            "Son", "Daughter", "Friend", "Other"]
)
relation.grid(row=2, column=1, sticky="ew", padx=9, pady=8)

add_entry("Admission Date (DD-MM-YYYY)", "Admission_Date", 2, 2)
add_entry("Admission Time (HH:MM)", "Admission time", 3, 0)

def set_default_datetime():
    entries["Admission_Date"].delete(0, tk.END)
    entries["Admission_Date"].insert(0, datetime.now().strftime("%d-%m-%Y"))
    entries["Admission time"].delete(0, tk.END)
    entries["Admission time"].insert(0, datetime.now().strftime("%H:%M"))

set_default_datetime()

# Records card
records = tk.LabelFrame(main, text=" REGISTERED PATIENTS ",
                        bg="white", fg="#1677a8",
                        font=("Segoe UI", 11, "bold"), padx=12, pady=10,
                        bd=1, relief="solid")
records.pack(fill="both", expand=True)

toolbar = ttk.Frame(records)
toolbar.pack(fill="x", pady=(0, 9))
ttk.Label(toolbar, text="Search records:").pack(side="left", padx=(2, 7))
search_var = tk.StringVar()
search_box = ttk.Entry(toolbar, textvariable=search_var, width=32)
search_box.pack(side="left", padx=(0, 7))

table_frame = ttk.Frame(records)
table_frame.pack(fill="both", expand=True)

tree = ttk.Treeview(table_frame, columns=COLUMNS, show="headings")
for column in COLUMNS:
    tree.heading(column, text=column)
    tree.column(column, width=135, minwidth=100, anchor="center")
tree.column("SR NO", width=65, minwidth=55)

yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
tree.grid(row=0, column=0, sticky="nsew")
yscroll.grid(row=0, column=1, sticky="ns")
xscroll.grid(row=1, column=0, sticky="ew")
table_frame.rowconfigure(0, weight=1)
table_frame.columnconfigure(0, weight=1)
tree.tag_configure("even", background="#f0f6fa")
tree.tag_configure("odd", background="#ffffff")

def next_serial_number():
    serials = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row and row[0] is not None:
            try:
                serials.append(int(row[0]))
            except (TypeError, ValueError):
                pass
    return max(serials, default=0) + 1

def format_excel_value(value, column_index):
    if isinstance(value, datetime):
        if column_index == 6:
            return value.strftime("%d-%m-%Y")
        if column_index == 7:
            return value.strftime("%H:%M")
    if value is None:
        return ""
    return str(value)

def refresh_records(*_):
    for item in tree.get_children():
        tree.delete(item)

    term = search_var.get().strip().casefold()
    for index, row in enumerate(sheet.iter_rows(min_row=2, values_only=True)):
        values = [format_excel_value(row[i] if i < len(row) else None, i)
                  for i in range(len(COLUMNS))]
        if not any(values):
            continue
        if term and term not in " ".join(values).casefold():
            continue
        tree.insert("", "end", values=values,
                    tags=("even" if index % 2 == 0 else "odd",))

def clear_form():
    for widget in entries.values():
        widget.delete(0, tk.END)
    relation.set("")
    set_default_datetime()
    entries["Patient"].focus_set()

def validate_form():
    data = {key: widget.get().strip() for key, widget in entries.items()}
    data["Helper_Relation"] = relation.get().strip()

    for key, value in data.items():
        if not value:
            messagebox.showwarning("Missing information",
                                   f"Please complete: {key.replace('_', ' ')}")
            return None

    for field in ("Helper_Contact", "Patient_Contact"):
        contact = data[field]
        if not contact.isdigit() or len(contact) != 10:
            messagebox.showerror("Invalid contact",
                                 f"{field.replace('_', ' ')} must contain 10 digits.")
            return None

    try:
        datetime.strptime(data["Admission_Date"], "%d-%m-%Y")
        datetime.strptime(data["Admission time"], "%H:%M")
    except ValueError:
        messagebox.showerror(
            "Invalid date or time",
            "Use DD-MM-YYYY for the date and 24-hour HH:MM for the time."
        )
        return None

    return data

def submit_patient():
    data = validate_form()
    if data is None:
        return

    new_row = [
        next_serial_number(),
        data["Patient"],
        data["Helper"],
        data["Helper_Contact"],
        data["Patient_Contact"],
        data["Helper_Relation"],
        data["Admission_Date"],
        data["Admission time"]
    ]

    try:
        sheet.append(new_row)
        workbook.save(EXCEL_FILE)
    except PermissionError:
        # Remove the unsaved row from the in-memory worksheet.
        sheet.delete_rows(sheet.max_row, 1)
        messagebox.showerror(
            "Workbook is open",
            "Please close Hospital_Data.xlsx in Excel, then submit again."
        )
        return
    except Exception as exc:
        sheet.delete_rows(sheet.max_row, 1)
        messagebox.showerror("Save error", str(exc))
        return

    messagebox.showinfo(
        "Registration successful",
        f"Patient saved successfully.\nSerial Number: {new_row[0]}"
    )
    clear_form()
    refresh_records()

# Buttons
button_bar = ttk.Frame(form)
button_bar.grid(row=4, column=0, columnspan=4, pady=(12, 4))
ttk.Button(button_bar, text="✚  SUBMIT PATIENT",
           style="Primary.TButton", command=submit_patient).pack(side="left", padx=6)
ttk.Button(button_bar, text="CLEAR FORM",
           style="Secondary.TButton", command=clear_form).pack(side="left", padx=6)
ttk.Button(button_bar, text="REFRESH",
           style="Secondary.TButton", command=refresh_records).pack(side="left", padx=6)

ttk.Button(toolbar, text="SEARCH", style="Primary.TButton",
           command=refresh_records).pack(side="left", padx=4)
ttk.Button(toolbar, text="SHOW ALL", style="Secondary.TButton",
           command=lambda: (search_var.set(""), refresh_records())).pack(side="left", padx=4)

search_box.bind("<Return>", refresh_records)
refresh_records()

footer = tk.Label(root,
                  text="Hospital Emergency Management System  |  Excel-backed classroom project",
                  bg="#173b57", fg="white", font=("Segoe UI", 9), pady=8)
footer.pack(fill="x")

root.mainloop()
