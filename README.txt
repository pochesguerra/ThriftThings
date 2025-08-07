# Thrift Things Caption Generator 🧥🧼

This is a simple Python GUI application built with Tkinter to generate captions for thrift shop items using data from an Excel file.

## 💡 Features

- Load product data from an Excel file (`.xlsx`)
- Display item details such as size, condition, issues, and price
- Automatically generate captions
- Copy captions to clipboard with one click
- Polished GUI with custom logo

## 📂 Folder Structure
thrift_things/
│
├── thrift_things_inventory_gui.py # Main GUI program
├── thrift_things_caption_generator.py # Alternate/script version
│
├── assets/
│ ├── thrift_logo.jpg
│ └── thrift_logo.ico
│
├── data/
│ └── thrift_things_inventory_data.xlsx




## ▶️ How to Run

1. Install the required packages:
    ```bash
    pip install openpyxl Pillow
    ```

2. Run the app:
    ```bash
    python thrift_things_inventory_gui.py
    ```

> You need Python installed. This app works best on Windows.

## 🛠 Built With

- Python
- Tkinter
- Pillow (for image processing)
- openpyxl (for Excel reading)


