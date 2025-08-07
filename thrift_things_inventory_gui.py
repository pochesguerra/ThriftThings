import os
import tkinter as tk
from tkinter import ttk, messagebox
from PIL import Image, ImageTk, ImageDraw
import openpyxl
from openpyxl import Workbook
import webbrowser
from datetime import datetime
import sys

def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

DATA_DIR = resource_path("data")
ASSETS_DIR = resource_path("assets")

EXCEL_PATH = os.path.join(DATA_DIR, "thrift_things_inventory_data.xlsx")
LOGO_PATH = os.path.join(ASSETS_DIR, "thrift_logo.jpg")
ICON_PATH = os.path.join(ASSETS_DIR, "thrift_logo.ico")

# === Helper Functions ===
def make_circle_image_with_border(path, size=(150, 150), border=2):
    img = Image.open(path).resize(size).convert("RGBA")
    mask = Image.new("L", size, 0)
    draw = ImageDraw.Draw(mask)
    draw.ellipse((0, 0, size[0], size[1]), fill=255)
    img.putalpha(mask)

    border_size = (size[0] + border * 2, size[1] + border * 2)
    bordered_img = Image.new("RGBA", border_size, (255, 255, 255, 0))
    draw = ImageDraw.Draw(bordered_img)
    draw.ellipse((0, 0, border_size[0], border_size[1]), fill="white")
    bordered_img.paste(img, (border, border), mask=img)
    return ImageTk.PhotoImage(bordered_img)

def on_size_select(event):
    pass

def on_condition_select(event):
    pass

def save_to_excel():
    if not item_name_entry.get().strip():
        messagebox.showerror("Input Error", "Item Name is required.")
        return
    if os.path.exists(EXCEL_PATH):
        workbook = openpyxl.load_workbook(EXCEL_PATH)
        sheet = workbook.active
    else:
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["Item Name", "Size", "Dimensions", "Condition", "Issues", "Price", "Date Added"])
    next_row = sheet.max_row + 1
    sheet.cell(row=next_row, column=1).value = item_name_entry.get()
    sheet.cell(row=next_row, column=2).value = selected_size.get()
    sheet.cell(row=next_row, column=3).value = item_dimensions_entry.get()
    sheet.cell(row=next_row, column=4).value = selected_condition.get()
    sheet.cell(row=next_row, column=5).value = item_issues_entry.get()
    sheet.cell(row=next_row, column=6).value = item_price_entry.get()
    sheet.cell(row=next_row, column=7).value = datetime.now().strftime("%Y-%m-%d")
    workbook.save(EXCEL_PATH)
    print("Data saved to Excel.")

def view_excel():
    if os.path.exists(EXCEL_PATH):
        webbrowser.open(f"file:///{EXCEL_PATH}")
    else:
        print("Excel file not found.")

def add_item():
    save_to_excel()
    print("Item added.")

def on_clear():
    item_name_entry.delete(0, tk.END)
    item_dimensions_entry.delete(0, tk.END)
    item_price_entry.delete(0, tk.END)
    item_issues_entry.delete(0, tk.END)
    selected_size.set("")
    selected_condition.set("")
    item_name_entry.focus_set()

# MARK AS SOLD WINDOW
def mark_as_sold():
    if not os.path.exists(EXCEL_PATH):
        messagebox.showerror("Error, Excel file not found.")
        return
    
    sold_window = tk.Toplevel(window)
    sold_window.title("Mark Items as Sold")
    sold_window.geometry("1025x500")
    sold_window.configure(bg="black")
    
     # --- TOP FRAME (logo + title) ---
    top_frame = tk.Frame(sold_window, bg="black")
    top_frame.pack(fill="x", pady=10)

    top_frame.grid_columnconfigure(0, weight=1)
    top_frame.grid_columnconfigure(1, weight=0)
    top_frame.grid_columnconfigure(2, weight=1)
    
    # LOGO
    logo_img = make_circle_image_with_border(LOGO_PATH)
    logo_label = tk.Label(top_frame, image=logo_img, bg="black", borderwidth=0)
    logo_label.image = logo_img
    logo_label.grid(row=0, column=0, sticky="w", padx=(10, 20))
    
    title_label = tk.Label(
        top_frame,
        text="Mark Items as Sold",
        font=title_font,
        bg="black",
        fg="white"
    )
    title_label.grid(row=0, column=1, sticky="nsew")

    # --- MIDDLE FRAME (scrollable content) ---
    middle_frame = tk.Frame(sold_window, bg="grey")
    middle_frame.pack(fill="both", expand=True, padx=10, pady=(0,10))

    canvas = tk.Canvas(middle_frame, bg="white")
    scrollbar = tk.Scrollbar(middle_frame, orient="vertical", command=canvas.yview)
    scrollable_frame = tk.Frame(canvas)

    scrollable_frame.bind(
        "<Configure>",
        lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
    )

    canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)

    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    # --- Load Excel Data ---
    workbook = openpyxl.load_workbook(EXCEL_PATH)
    sheet = workbook.active

    headers = [cell.value for cell in sheet[1]]
    check_vars = []

    # Add headers
    tk.Label(scrollable_frame, text="", font=label_font).grid(row=0, column=0, padx=5, pady=5)
    for col, header in enumerate(headers, start=1):
        tk.Label(scrollable_frame, text=header, font=label_font, bg="lightgrey").grid(row=0, column=col, padx=5, pady=5)

    for i, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=1):
        var = tk.BooleanVar()
        check = tk.Checkbutton(scrollable_frame, variable=var, bg="white")
        check.grid(row=i, column=0, padx=5)
        check_vars.append((var, i+1))  # store the row number

        for j, cell in enumerate(row):
            label = tk.Label(scrollable_frame, text=cell, font=("Consolas", 9), bg="white", anchor= "center",width=16,wraplength=150)
            label.grid(row=i, column=j+1, sticky="ew", padx=3, pady=2)

    # --- BOTTOM BUTTON ---
    def save_marked():
        for var, row_num in check_vars:
            if var.get():
                for col in range(1, sheet.max_column + 1):
                    sheet.cell(row=row_num, column=col).fill = openpyxl.styles.PatternFill(
                        start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"
                    )
        workbook.save(EXCEL_PATH)
        messagebox.showinfo("Success", "Selected items marked as sold!")
        sold_window.destroy()

    save_btn = tk.Button(sold_window, text="Save Changes", command=save_marked,
                         bg="green", fg="white", font=button_font, width=15)
    save_btn.pack(pady=10)
    
# === GUI Setup ===
window = tk.Tk()
window.title("Thrift Things Inventory")
window.geometry("750x525")
window.configure(bg="black")

try:
    window.iconbitmap(ICON_PATH)
except:
    print("Could not load icon. Continuing without it.")

# Fonts
custom_font = ("Consolas", 12)
label_font = ("Consolas", 12)
entry_font = ("Consolas", 12)
button_font = ("Verdana", 11, "bold")
title_font = ("Cooper Black", 25, "bold")

# Combobox style
style = ttk.Style()
style.configure("TCombobox", font=custom_font)

# === Layout ===
window.grid_rowconfigure(1, weight=1)
window.grid_columnconfigure(0, weight=1)

# === Top Frame ===
top_frame = tk.Frame(window, bg="black")
top_frame.grid(row=0, column=0, sticky="ew", pady=10)
top_frame.grid_columnconfigure(0, weight=1)
top_frame.grid_columnconfigure(1, weight=0)
top_frame.grid_columnconfigure(2, weight=1)

logo = make_circle_image_with_border(LOGO_PATH)
logo_label = tk.Label(top_frame, image=logo, bg="black", borderwidth=0)
logo_label.image = logo
logo_label.grid(row=0, column=0, sticky="w", padx=(10, 20))

title_label = tk.Label(top_frame, text="Thrift Things Inventory", font=title_font, bg="black", fg="white")
title_label.grid(row=0, column=1, sticky="nsew")

# === Middle Frame ===
middle_frame = tk.Frame(window, bg="grey")
middle_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=10)
middle_frame.grid_rowconfigure(0, weight=1)
middle_frame.grid_columnconfigure(0, weight=1)

item_info_frame = tk.LabelFrame(middle_frame, text="Item Information", padx=50, pady=10, font=label_font, labelanchor='n')
item_info_frame.grid(row=0, column=0, sticky="nsew")
item_info_frame.grid_propagate(False)
item_info_frame.config(width=700, height=500)

item_info_frame.grid_columnconfigure(0, weight=0)
item_info_frame.grid_columnconfigure(1, weight=1)

# === Variables ===
selected_size = tk.StringVar(master=window)
selected_condition = tk.StringVar(master=window)

# === Entry Fields ===
tk.Label(item_info_frame, text="Item Name:", font=label_font).grid(row=0, column=0, sticky="ew", padx=5, pady=5)
item_name_entry = tk.Entry(item_info_frame, font=entry_font)
item_name_entry.grid(row=0, column=1, sticky="ew", padx=5, pady=5)

tk.Label(item_info_frame, text="Item Size:", font=label_font).grid(row=1, column=0, sticky="ew", padx=5, pady=5)
item_size_combobox = ttk.Combobox(item_info_frame, textvariable=selected_size,
                                   values=('XSMALL', 'SMALL', 'MEDIUM', 'LARGE', 'XLARGE', '2XL', '3XL'))
item_size_combobox.set("")
item_size_combobox.grid(row=1, column=1, sticky="ew", padx=5, pady=5, ipady=5)
item_size_combobox.bind("<<ComboboxSelected>>", on_size_select)

tk.Label(item_info_frame, text="Item Dimensions:", font=label_font).grid(row=2, column=0, sticky="ew", padx=5, pady=5)
item_dimensions_entry = tk.Entry(item_info_frame, font=entry_font)
item_dimensions_entry.grid(row=2, column=1, sticky="ew", padx=5, pady=5)

tk.Label(item_info_frame, text="Item Condition:", font=label_font).grid(row=3, column=0, sticky="ew", padx=5, pady=5)
item_condition_combobox = ttk.Combobox(item_info_frame, textvariable=selected_condition,
                                       values=('WELL USED', 'GOOD', 'EXCELLENT AS NEW'))
item_condition_combobox.set("")
item_condition_combobox.grid(row=3, column=1, sticky="ew", padx=5, pady=5, ipady=5)
item_condition_combobox.bind("<<ComboboxSelected>>", on_condition_select)

tk.Label(item_info_frame, text="Item Issues (IF APPLICABLE):", font=label_font).grid(row=4, column=0, sticky="ew", padx=5, pady=5)
item_issues_entry = tk.Entry(item_info_frame, font=entry_font)
item_issues_entry.grid(row=4, column=1, sticky="ew", padx=5, pady=5)

# Item Price Label
tk.Label(item_info_frame, text="Item Price:", font=label_font).grid(row=5, column=0, sticky="ew", padx=5, pady=5)

# Peso Sign + Entry Field Frame (tight, flat)
price_frame = tk.Frame(item_info_frame, bg="white")
price_frame.grid(row=5, column=1, sticky="ew", padx=5, pady=5)

# Peso container (small box look)
peso_container = tk.Frame(price_frame, bg="white", width=25, height=25)
peso_container.pack_propagate(False)
peso_container.pack(side="left")

# Peso sign label
peso_label = tk.Label(peso_container, text="₱", font=("Consolas", 12), bg="white")
peso_label.pack(expand=True, fill="both")

# Entry field (same height as peso container)
item_price_entry = tk.Entry(price_frame, font=("Consolas", 12), relief="sunken")
item_price_entry.pack(side="left", fill="x", expand=True)


# === Bottom Buttons ===
bottom_frame = tk.Frame(window, bg="black", height=60)
bottom_frame.grid(row=2, column=0, sticky="ew")
bottom_frame.grid_propagate(False)

button_container = tk.Frame(bottom_frame, bg="black")
button_container.pack(anchor="center", pady=10)

tk.Button(button_container, text="Add Item", command=add_item, bg="white", font=button_font, width=10).pack(side="left", padx=10)
tk.Button(button_container, text="Clear", command=on_clear, bg="white", font=button_font, width=10).pack(side="left", padx=10)
tk.Button(button_container, text="Exit", command=window.quit, bg="white", font=button_font, width=10).pack(side="left", padx=10)
tk.Button(button_container, text="View Excel", command=view_excel, bg="white", font=button_font, width=12).pack(side="left", padx=10)
tk.Button(button_container, text = "Mark as Sold", command = mark_as_sold, bg="white", font=button_font, width=12).pack(side="left",padx =10)

# === Run App ===
if __name__ == "__main__":
    item_name_entry.focus_set()
    window.mainloop()
