import os
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import load_workbook
from PIL import Image, ImageTk, ImageDraw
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


#  Load logo with circular mask 
def make_circle_image_with_border(path, size=(120, 120), border=4):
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

# Load Excel Data 
def load_items():
    try:
        wb = load_workbook(EXCEL_PATH)
        sheet = wb.active
        items = []
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if not row or all(cell is None or str(cell).strip() == "" for cell in row[:6]):
                continue  # skip empty or incomplete rows
            items.append(row)
        return items
    except Exception as e:
        messagebox.showerror("Error", f"Could not load Excel file:\n{e}")
        return []


#  Generate Caption 
def generate_caption(item):
    name, size, dimensions, condition, issues, price = item[:6]
    try:
        price = float(price)
        price_str = f"{price:,.0f}" if price.is_integer() else f"{price:,.2f}"
    except (ValueError, TypeError):
        price_str = "N/A"

    caption = f"""❗ {name} ❗
Size: {size}
Dimensions: {dimensions}
Condition: {condition}
{"NO ISSUES" if not issues else "Issues: " + issues}
Price: {price_str} PESOS
"""
    return caption

# On item selected 
def on_select(event):
    index = item_selector.current()
    if index >= 0:
        caption = generate_caption(items[index])
        caption_box.delete("1.0", tk.END)
        caption_box.insert(tk.END, caption)
        caption_box.tag_add("center", "1.0", "end")
        caption_box.tag_configure("center", justify="center")


# Copy to clipboard 
def copy_to_clipboard():
    caption = caption_box.get("1.0", tk.END).strip()
    if caption:
        root.clipboard_clear()
        root.clipboard_append(caption)
        messagebox.showinfo("Copied", "Caption copied to clipboard!")

# GUI Setup 
root = tk.Tk()
root.title("Thrift Things Caption Generator")
root.geometry("500x400")
root.config(bg="black")
root.iconbitmap(resource_path("assets/thrift_logo.ico"))

# Top Frame for logo and title 
top_frame = tk.Frame(root, bg="black")
top_frame.pack(pady=10)

logo = make_circle_image_with_border(LOGO_PATH)
logo_label = tk.Label(top_frame, image=logo, bg="black")
logo_label.pack(side=tk.LEFT, padx=10)

title_label = tk.Label(top_frame, text="Thrift Things\nCaption Generator",
                       font=("Cooper Black", 20), fg="white", bg="black", justify="center")
title_label.pack(side=tk.LEFT, padx=10)

# Item Selector 
items = load_items()
item_names = [i[0] for i in items]

item_selector = ttk.Combobox(root, values=item_names, font=("Arial", 12), state="readonly", width=40)
item_selector.set("Select an item...")
item_selector.pack(pady=10)
item_selector.bind("<<ComboboxSelected>>", on_select)

# Caption Display 
caption_box = tk.Text(root, height= 5.5, width=40, font=("Consolas", 12), wrap=tk.WORD)
caption_box.pack(padx= 10,pady=10)

# Copy Button 
copy_btn = tk.Button(root, text="Copy Caption", command=copy_to_clipboard,
                     bg="white", font=("Verdana", 11, "bold"), width=20)
copy_btn.pack(pady=10)

root.mainloop()
