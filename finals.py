import os
import tkinter as tk
from tkinter import ttk, messagebox
import openpyxl
from openpyxl import Workbook

# --- CONFIGURATION & DATABASE SETUP ---
DB_FILENAME = "LastName_Database.xlsx"
HOURLY_RATE = 15.00  # Rate per hour for automatic computation

def initialize_database():
    """Creates the Excel file with headers if it doesn't exist."""
    if not os.path.exists(DB_FILENAME):
        wb = Workbook()
        ws = wb.active
        ws.title = "CustomerLog"
        # Database Headers
        headers = ["Log ID", "Customer Name", "Computer No", "Hours Used", "Total Cost ($)"]
        ws.append(headers)
        wb.save(DB_FILENAME)

initialize_database()

# --- HELPER FUNCTIONS ---
def get_all_records():
    """Reads all records from the Excel file."""
    wb = openpyxl.load_workbook(DB_FILENAME)
    ws = wb.active
    records = []
    # Skip the header row
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:  # Ensure it's not an empty row
            records.append(row)
    wb.close()
    return records

def generate_next_id():
    """Automatically generates the next Log ID (e.g., 1001, 1002...)."""
    records = get_all_records()
    if not records:
        return 1001
    else:
        # Get the ID of the last record and increment
        last_id = int(records[-1][0])
        return last_id + 1

# --- CRUD OPERATIONS & LOGIC ---
def refresh_treeview():
    """Clears and reloads data into the Treeview."""
    for item in tree.get_children():
        tree.delete(item)
    for row in get_all_records():
        tree.insert("", "end", values=row)
    
    # Auto-populate the next ID for convenience
    lbl_id_val.config(text=str(generate_next_id()))

def clear_inputs():
    """Clears all input fields."""
    ent_name.delete(0, tk.END)
    ent_pc.delete(0, tk.END)
    ent_hours.delete(0, tk.END)
    tree.selection_remove(tree.selection())

def validate_inputs(name, pc_num, hours):
    """Validates user entry fields."""
    if not name.strip():
        messagebox.showerror("Validation Error", "Customer Name cannot be empty.")
        return False
    
    if not pc_num.isdigit():
        messagebox.showerror("Validation Error", "Computer Number must be a valid integer.")
        return False
        
    try:
        hrs = float(hours)
        if hrs <= 0:
            raise ValueError
    except ValueError:
        messagebox.showerror("Validation Error", "Hours Used must be a positive number.")
        return False
        
    return True

def create_record():
    """C - CREATE: Adds a new log to the Excel file."""
    name = ent_name.get()
    pc_num = ent_pc.get()
    hours = ent_hours.get()
    
    if not validate_inputs(name, pc_num, hours):
        return

    next_id = generate_next_id()
    # Automatic Computation
    total_cost = round(float(hours) * HOURLY_RATE, 2)
    
    # Save to Excel
    wb = openpyxl.load_workbook(DB_FILENAME)
    ws = wb.active
    ws.append([next_id, name.strip(), int(pc_num), float(hours), total_cost])
    wb.save(DB_FILENAME)
    
    messagebox.showinfo("Success", f"Record #{next_id} added successfully!")
    refresh_treeview()
    clear_inputs()

def update_record():
    """U - UPDATE: Modifies an existing record based on selected ID."""
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Selection Missing", "Please select a record from the table to update.")
        return
    
    log_id = int(lbl_id_val.cget("text"))
    name = ent_name.get()
    pc_num = ent_pc.get()
    hours = ent_hours.get()
    
    if not validate_inputs(name, pc_num, hours):
        return
        
    confirm = messagebox.askyesno("Confirm Update", f"Are you sure you want to update Record #{log_id}?")
    if not confirm:
        return

    # Automatic Computation for update
    total_cost = round(float(hours) * HOURLY_RATE, 2)
    
    # Update Excel
    wb = openpyxl.load_workbook(DB_FILENAME)
    ws = wb.active
    
    for row in ws.iter_rows(min_row=2):
        if row[0].value == log_id:
            row[1].value = name.strip()
            row[2].value = int(pc_num)
            row[3].value = float(hours)
            row[4].value = total_cost
            break
            
    wb.save(DB_FILENAME)
    messagebox.showinfo("Success", f"Record #{log_id} updated successfully!")
    refresh_treeview()
    clear_inputs()

def delete_record():
    """D - DELETE: Removes a record from the Excel file."""
    selected = tree.selection()
    if not selected:
        messagebox.showwarning("Selection Missing", "Please select a record from the table to delete.")
        return
        
    log_id = int(lbl_id_val.cget("text"))
    
    confirm = messagebox.askyesno("Confirm Delete", f"Are you sure you want to permanently delete Record #{log_id}?")
    if not confirm:
        return
        
    wb = openpyxl.load_workbook(DB_FILENAME)
    ws = wb.active
    
    # Find row index to delete
    row_to_delete = None
    for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if row[0] == log_id:
            row_to_delete = idx
            break
            
    if row_to_delete:
        ws.delete_rows(row_to_delete, 1)
        wb.save(DB_FILENAME)
        messagebox.showinfo("Deleted", f"Record #{log_id} has been removed.")
    else:
        messagebox.showerror("Error", "Record could not be found in the database.")
        
    refresh_treeview()
    clear_inputs()

def on_tree_select(event):
    """Auto-populates entry boxes when a row is selected from Treeview."""
    selected = tree.selection()
    if not selected:
        return
        
    # Get values of selected row
    item_values = tree.item(selected[0], "values")
    
    # Populate UI Elements
    lbl_id_val.config(text=item_values[0])
    ent_name.delete(0, tk.END)
    ent_name.insert(0, item_values[1])
    ent_pc.delete(0, tk.END)
    ent_pc.insert(0, item_values[2])
    ent_hours.delete(0, tk.END)
    ent_hours.insert(0, item_values[3])

# --- GUI DESIGN ---
root = tk.Tk()
root.title("Internet Café Customer Log System")
root.geometry("750dynamic")
root.resizable(False, False)

# Main Title Label
lbl_title = tk.Label(root, text="INTERNET CAFÉ CUSTOMER LOG", font=("Arial", 16, "bold"), fg="#2c3e50")
lbl_title.pack(pady=10)

# --- Management Form Frame ---
form_frame = tk.LabelFrame(root, text=" Customer Information ", font=("Arial", 10, "bold"), padx=15, pady=10)
form_frame.pack(fill="x", padx=15, pady=5)

tk.Label(form_frame, text="Log ID:", font=("Arial", 10, "bold")).grid(row=0, column=0, sticky="w", pady=5)
lbl_id_val = tk.Label(form_frame, text="", font=("Arial", 10, "bold"), fg="blue")
lbl_id_val.grid(row=0, column=1, sticky="w", pady=5)

tk.Label(form_frame, text="Customer Name:").grid(row=1, column=0, sticky="w", pady=5)
ent_name = tk.Entry(form_frame, width=30)
ent_name.grid(row=1, column=1, pady=5, padx=5)

tk.Label(form_frame, text="Computer No:").grid(row=0, column=2, sticky="w", pady=5, padx=(20, 0))
ent_pc = tk.Entry(form_frame, width=15)
ent_pc.grid(row=0, column=3, pady=5, padx=5)

tk.Label(form_frame, text="Hours Used:").grid(row=1, column=2, sticky="w", pady=5, padx=(20, 0))
ent_hours = tk.Entry(form_frame, width=15)
ent_hours.grid(row=1, column=3, pady=5, padx=5)

# --- Control Buttons Frame ---
btn_frame = tk.Frame(root)
btn_frame.pack(fill="x", padx=15, pady=10)

btn_create = tk.Button(btn_frame, text="Add Record", bg="#2ec4b6", fg="white", width=12, font=("Arial", 9, "bold"), command=create_record)
btn_create.pack(side="left", padx=5)

btn_update = tk.Button(btn_frame, text="Update Record", bg="#ff9f1c", fg="white", width=12, font=("Arial", 9, "bold"), command=update_record)
btn_update.pack(side="left", padx=5)

btn_delete = tk.Button(btn_frame, text="Delete Record", bg="#e71d36", fg="white", width=12, font=("Arial", 9, "bold"), command=delete_record)
btn_delete.pack(side="left", padx=5)

btn_clear = tk.Button(btn_frame, text="Clear Fields", bg="#7f8c8d", fg="white", width=12, font=("Arial", 9, "bold"), command=clear_inputs)
btn_clear.pack(side="left", padx=5)

# --- Treeview Data Table Frame ---
tree_frame = tk.Frame(root)
tree_frame.pack(fill="both", expand=True, padx=15, pady=5)

# Scrollbars for Treeview
scroll_y = tk.Scrollbar(tree_frame, orient="vertical")
scroll_y.pack(side="right", fill="y")

columns = ("log_id", "name", "pc_no", "hours", "total_cost")
tree = ttk.Treeview(tree_frame, columns=columns, show="headings", yscrollcommand=scroll_y.set)
scroll_y.config(command=tree.yview)

# Heading Configuration
tree.heading("log_id", text="Log ID")
tree.heading("name", text="Customer Name")
tree.heading("pc_no", text="PC Number")
tree.heading("hours", text="Hours Used")
tree.heading("total_cost", text="Total Cost ($)")

# Column Sizing Configuration
tree.column("log_id", width=80, anchor="center")
tree.column("name", width=250, anchor="w")
tree.column("pc_no", width=100, anchor="center")
tree.column("hours", width=100, anchor="center")
tree.column("total_cost", width=120, anchor="e")

tree.pack(fill="both", expand=True)

# Bind selection event to trigger form auto-population
tree.bind("<<TreeviewSelect>>", on_tree_select)

# Initial execution sequence
refresh_treeview()
root.mainloop()
