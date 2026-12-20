import os
import re
import statistics
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from PIL import Image, ImageOps
import pytesseract

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

LOCAL_TESSERACT = os.path.join(BASE_DIR, "Tesseract-OCR", "tesseract.exe")
if os.path.exists(LOCAL_TESSERACT):
    pytesseract.pytesseract.tesseract_cmd = LOCAL_TESSERACT


def parse_cell_address(cell_str: str):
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
    cleaned = text.strip()
    num_candidate = cleaned.replace(",", "")
    if re.fullmatch(r"-?\d+", num_candidate):
        return int(num_candidate)
    if re.fullmatch(r"-?\d+\.\d+", num_candidate):
        return float(num_candidate)
    return cleaned


def preprocess_for_terminal(img: Image.Image) -> Image.Image:
    gray = img.convert("L")
    # If average brightness is dark, invert to black text on white background
    pixels = list(gray.getdata())
    if pixels and (sum(pixels) / len(pixels)) < 127:
        gray = ImageOps.invert(gray)
    # Upscale 2x so small/blocky terminal fonts read more cleanly
    new_size = (gray.width * 2, gray.height * 2)
    return gray.resize(new_size, Image.Resampling.LANCZOS)


def cluster_column_anchors(reference_rows, x_tolerance):
    """Build column X-center anchors from rows 2..N (skipping offset row 1)."""
    all_x = sorted(w["x_center"] for row in reference_rows for w in row)
    if not all_x:
        return []

    clusters = [[all_x[0]]]
    for x in all_x[1:]:
        if abs(x - statistics.mean(clusters[-1])) <= x_tolerance:
            clusters[-1].append(x)
        else:
            clusters.append([x])

    return [statistics.mean(c) for c in clusters]


def align_row_to_anchors(row, anchors):
    """Place each value in the nearest column anchor so offsets & blanks align."""
    num_cols = len(anchors)
    aligned = [""] * num_cols
    row_sorted = sorted(row, key=lambda w: w["x_center"])

    for w in row_sorted:
        best_idx = min(range(num_cols), key=lambda i: abs(w["x_center"] - anchors[i]))
        val = str(w["text"]).strip()
        if aligned[best_idx] == "":
            aligned[best_idx] = clean_number(val)
        else:
            # If two tokens snap to the same column, combine them
            aligned[best_idx] = f"{aligned[best_idx]} {val}"

    return aligned


def extract_table_from_image(image_path: str):
    raw_img = Image.open(image_path)
    img = preprocess_for_terminal(raw_img)

    data = pytesseract.image_to_data(
        img, output_type=pytesseract.Output.DICT, config="--psm 6"
    )

    words = []
    heights = []
    widths = []
    n = len(data["text"])
    for i in range(n):
        text = data["text"][i].strip()
        conf = int(data["conf"][i]) if str(data["conf"][i]).lstrip("-").isdigit() else -1
        if text and conf > 20:
            x = data["left"][i]
            y = data["top"][i]
            w = data["width"][i]
            h = data["height"][i]
            words.append({
                "text": text,
                "x": x,
                "x_center": x + w / 2,
                "y_center": y + h / 2,
            })
            heights.append(h)
            widths.append(w)

    if not words:
        return []

    # Dynamic tolerances based on actual font size in the screenshot
    median_h = statistics.median(heights)
    median_w = statistics.median(widths)
    y_tolerance = max(12, median_h * 0.65)
    x_tolerance = max(25, median_w * 0.85)

    # Group into rows top-to-bottom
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

    # Learn column positions from rows 2 onward so a shifted row 1 doesn't skew them
    reference_rows = rows[1:] if len(rows) >= 2 else rows
    anchors = cluster_column_anchors(reference_rows, x_tolerance)

    if not anchors:
        return []

    return [align_row_to_anchors(row, anchors) for row in rows]


def main():
    root = tk.Tk()
    root.withdraw()

    messagebox.showinfo(
        "Select Workbook",
        "First, please select the Excel workbook (.xlsx) you want to use.",
    )
    
