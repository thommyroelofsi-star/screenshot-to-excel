import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from PIL import Image
import pytesseract

# Point to the portable Tesseract-OCR folder next to the .exe (or .py script)
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

LOCAL_TESSERACT = os.path.join(BASE_DIR, "Tesseract-OCR", "tesseract.exe")
if os.path.exists(LOCAL_TESSERACT):
    pytesseract.pytesseract.tesseract_cmd = LOCAL_TESSERACT


def parse_cell_address(cell_str: str):
    """Parse a cell address like 'A1' or 'BC45' into (col_index, row_number)."""
    match = re.fullmatch(r"([A-Za-z]+)(\d+)", cell_str.strip())
    if not match:
        return None
    col_letters, row_str = match.groups()
    col_idx = column_index_from_string(col_letters.upper())
    row_idx = int(row_str)
    if row_idx < 1:
        return None
    return col_idx, row_idx


def clean_number(text: str):
    """Convert numeric strings to int/float when possible; keep text otherwise."""
    cleaned = text.strip()
    num_candidate = cleaned.replace(",", "")
    if re.fullmatch(r"-?\d+", num_candidate):
        return int(num_candidate)
    if re.fullmatch(r"-?\d+\.\d+", num_candidate):
        return float(num_candidate)
    return cleaned


def extract_table_from_image(image_path: str, y_tolerance: int = 12):
    """
    Use OCR word bounding boxes to group detected items into rows (by Y)
    and columns (sorted left-to-right by X).
    """
    img = Image.open(image_path)
    data = pytesseract.image_to_data(
        img, output_type=pytesseract.Output.DICT, config="--psm 6"
    )

    words = []
    n = len(data["text"])
    for i in range(n):
        text = data["text"][i].strip()
        conf = int(data["conf"][i]) if str(data["conf"][i]).lstrip("-").isdigit() else -1
        if text and conf > 20:
            x = data["left"][i]
            y = data["top"][i]
            h = data["height"][i]
            y_center = y + h / 2
            words.append({"text": text, "x": x, "y_center": y_center})

    words.sort(key=lambda w: w["y_center"])

    rows = []
    for w in words:
        placed = False
        for row in rows:
            avg_y = sum(item["y_center"] for item in row) / len(row)
            if abs(w["y_center"] - avg_y) <= y_tolerance:
                row.append(w)
                placed = True
                break
        if not placed:
            rows.append([w])

    extracted_rows = []
    for row in rows:
        row.sort(key=lambda w: w["x"])
        extracted_rows.append([clean_number(item["text"]) for item in row])

    return extracted_rows


def main():
    root = tk.Tk()
    root.withdraw()

    # Steps 2 & 3: Ask which workbook to use + standard Windows Open dialog
    messagebox.showinfo(
        "Select Workbook",
        "First, please select the Excel workbook (.xlsx) you want to use.",
    )
    excel_path = filedialog.askopenfilename(
        title="Open Excel Workbook",
        filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
    )
    if not excel_path:
        return

    try:
        wb = openpyxl.load_workbook(excel_path)
    except Exception as e:
        messagebox.showerror("Error", f"Could not open workbook:\n{e}")
        return

    if len(wb.sheetnames) > 1:
        sheet_choice = simpledialog.askstring(
            "Select Sheet",
            f"Available sheets:\n{', '.join(wb.sheetnames)}\n\nEnter sheet name (leave blank for active sheet '{wb.active.title}'):",
        )
        if sheet_choice and sheet_choice.strip() in wb.sheetnames:
            ws = wb[sheet_choice.strip()]
        else:
            ws = wb.active
    else:
        ws = wb.active

    # Steps 4 & 5: Prompt for starting column letter and row number
    while True:
        start_cell = simpledialog.askstring(
            "Starting Cell",
            "Enter the starting column letter and row number (e.g., A1, B12):",
            initialvalue="A1",
        )
        if start_cell is None:
            return
        parsed = parse_cell_address(start_cell)
        if parsed:
            start_col, current_row = parsed
            break
        messagebox.showwarning(
            "Invalid Cell", "Please enter a valid cell reference like A1 or C45."
        )

    total_rows_added = 0

    # Steps 6, 7 & 8: Loop to allow single or multiple screenshots sequentially
    while True:
        image_paths = filedialog.askopenfilenames(
            title=f"Select Screenshot(s) — Will paste starting at {get_column_letter(start_col)}{current_row}",
            filetypes=[
                ("Image Files", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"),
                ("All Files", "*.*"),
            ],
        )

        if not image_paths:
            break

        batch_rows = 0
        for img_path in image_paths:
            try:
                rows = extract_table_from_image(img_path)
            except Exception as e:
                messagebox.showerror(
                    "OCR Error",
                    f"Failed to read screenshot:\n{os.path.basename(img_path)}\n\n{e}",
                )
                continue

            for row_values in rows:
                for offset, value in enumerate(row_values):
                    ws.cell(row=current_row, column=start_col + offset, value=value)
                current_row += 1
                batch_rows += 1
                total_rows_added += 1

        next_cell_label = f"{get_column_letter(start_col)}{current_row}"
        add_more = messagebox.askyesno(
            "Batch Complete",
            f"Added {batch_rows} row(s).\n"
            f"Next empty row will start at: {next_cell_label}\n\n"
            "Do you want to add another screenshot or batch?",
        )
        if not add_more:
            break

    # Step 9: Prompt to save the workbook when finished
    if total_rows_added == 0:
        save_anyway = messagebox.askyesno(
            "No Data Added",
            "No rows were extracted. Do you still want to save the workbook?",
        )
        if not save_anyway:
            return
    else:
        confirm_save = messagebox.askyesno(
            "Save Workbook",
            f"Finished! Total rows added: {total_rows_added}.\n"
            "Would you like to save the workbook now?",
        )
        if not confirm_save:
            return

    save_path = filedialog.asksaveasfilename(
        title="Save Excel Workbook",
        initialfile=os.path.basename(excel_path),
        initialdir=os.path.dirname(excel_path),
        defaultextension=".xlsx",
        filetypes=[("Excel Workbook", "*.xlsx")],
    )
    if save_path:
        try:
            wb.save(save_path)
            messagebox.showinfo("Saved", f"Workbook successfully saved to:\n{save_path}")
        except Exception as e:
            messagebox.showerror("Save Error", f"Could not save workbook:\n{e}")


if __name__ == "__main__":
    main()
  
