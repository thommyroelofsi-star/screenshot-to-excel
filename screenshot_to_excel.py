import os
import re
import statistics
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

import cv2
import easyocr
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter


def preprocess_for_terminal(img_bgr: np.ndarray) -> np.ndarray:
    """Smooth auto-inverted green/red grayscale with percentile contrast stretch."""
    b, g, r = cv2.split(img_bgr)
    gray = ((g.astype(np.float32) * 6.0 + r.astype(np.float32) * 4.0) / 10.0)
    gray = np.clip(gray, 0, 255).astype(np.uint8)

    is_dark_bg = float(np.mean(gray)) < 127.0

    # Stretch contrast between the 5th and 99th percentile
    low = float(np.percentile(gray, 5))
    high = float(np.percentile(gray, 99))
    scale_range = max(1.0, high - low)

    stretched = np.clip((gray.astype(np.float32) - low) * 255.0 / scale_range, 0, 255).astype(np.uint8)
    if is_dark_bg:
        stretched = 255 - stretched

    h, w = stretched.shape
    scale = 2.0 if w < 1200 else max(1.0, min(1.5, 2400.0 / w))
    if scale != 1.0:
        stretched = cv2.resize(
            stretched,
            (int(w * scale), int(h * scale)),
            interpolation=cv2.INTER_CUBIC,
        )

    return stretched


def fix_digits(s: str) -> str:
    """Repair common OCR letter/symbol swaps inside numeric fields."""
    replacements = {
        "Ø": "0",
        "ø": "0",
        "O": "0",
        "D": "0",
        "Q": "0",
        "I": "1",
        "l": "1",
        "B": "8",
        "S": "5",
    }
    return "".join(replacements.get(ch, ch) for ch in s)


def clean_cell_value(col_offset: int, raw: str) -> str:
    """Format-aware cleanup for Dynamic Connect terminal output."""
    v = raw.strip().replace("Ø", "0").replace("ø", "0")
    if not v:
        return v

    # Col A: Document ID (EB-XXXX##-#######GE)
    if col_offset == 0:
        upper = v.upper()
        parts = upper.split("-")
        if len(parts) == 3 and parts[0] == "EB" and len(parts[1]) >= 5:
            letters = parts[1][:4]
            site_num = (
                parts[1][4:]
                .replace("O", "0")
                .replace("D", "0")
                .replace("Q", "0")
                .replace("B", "0")
                .replace("I", "1")
            )
            tail = parts[2]
            if tail.endswith("GE") and len(tail) > 2:
                doc_tail = fix_digits(tail[:-2]) + "GE"
            else:
                doc_tail = tail
            return f"EB-{letters}{site_num}-{doc_tail}"
        return upper

    # Col B: Site code (GEO)
    if col_offset == 1:
        if re.match(r"^GE[O0DCQ]$", v, flags=re.IGNORECASE):
            return "GEO"
        return v

    # Col C: Date (DD/MM/YY)
    if col_offset == 2:
        if "/" in v:
            fixed = fix_digits(v)
            parts = fixed.split("/")
            if len(parts) == 3 and len(parts[0]) == 2 and parts[0].startswith("8"):
                return f"0{parts[0][1]}/{parts[1]}/{parts[2]}"
            return fixed
        return v

    # Col D: Reference (GE#####EB)
    if col_offset == 3:
        s = v.upper().replace(" ", "")
        if s.startswith("6E") or s.startswith("EE"):
            s = "GE" + s[2:]
        if s.endswith("ER") or s.endswith("E3"):
            s = s[:-2] + "EB"
        if s.startswith("GE") and s.endswith("EB") and len(s) >= 6:
            middle = fix_digits(s[2:-2])
            s = f"GE{middle}EB"
        elif re.match(r"^GE\d{5}$", s):
            s = f"{s}EB"
        return s

    return v


def has_right_side_mark(
    gray_img: np.ndarray,
    start_x: int,
    row_center_y: float,
    row_height: float,
) -> bool:
    """Direct pixel check for an isolated 'Y' mark in the right margin of a row."""
    h, w = gray_img.shape
    x0 = max(0, min(w - 1, int(start_x)))
    x1 = max(x0 + 1, min(w, int(w - w * 0.01)))
    y0 = max(0, min(h - 1, int(row_center_y - row_height * 0.45)))
    y1 = max(y0 + 1, min(h, int(row_center_y + row_height * 0.45)))

    region = gray_img[y0:y1, x0:x1]
    if region.size == 0:
        return False

    dark_count = int(np.sum(region < 120))
    region_h = y1 - y0
    min_dark_pixels = max(25, int(region_h * 0.9))
    return dark_count >= min_dark_pixels


def extract_aligned_table(ocr_results: list, gray_img: np.ndarray) -> list[list[str]]:
    """Group OCR tokens into rows, anchor columns by left edge, and detect Y column."""
    img_h, img_w = gray_img.shape
    words = []

    for bbox, text, _conf in ocr_results:
        cleaned = text.strip().lstrip(".:,").rstrip(":")
        if not cleaned or not any(ch.isalnum() for ch in cleaned):
            continue

        xs = [pt[0] for pt in bbox]
        ys = [pt[1] for pt in bbox]
        left = float(min(xs))
        right = float(max(xs))
        top = float(min(ys))
        bottom = float(max(ys))

        # Split tokens that EasyOCR merged across big horizontal gaps? No, keep as-is,
        # but split whitespace-separated words within one box evenly by character position.
        tokens = cleaned.split()
        if len(tokens) > 1 and (right - left) > 0:
            total_chars = max(1, len(cleaned))
            cursor = 0
            for tok in tokens:
                start_idx = cleaned.find(tok, cursor)
                end_idx = start_idx + len(tok)
                tok_left = left + (right - left) * (start_idx / total_chars)
                tok_right = left + (right - left) * (end_idx / total_chars)
                words.append(
                    {
                        "text": tok,
                        "left": tok_left,
                        "right": tok_right,
                        "x_center": (tok_left + tok_right) / 2.0,
                        "y_center": (top + bottom) / 2.0,
                        "height": bottom - top,
                    }
                )
                cursor = end_idx
        else:
            words.append(
                {
                    "text": cleaned,
                    "left": left,
                    "right": right,
                    "x_center": (left + right) / 2.0,
                    "y_center": (top + bottom) / 2.0,
                    "height": bottom - top,
                }
            )

    if not words:
        return []

    median_h = float(statistics.median(w["height"] for w in words))
    y_tolerance = max(12.0, median_h * 0.65)

    # Group words into horizontal rows
    words.sort(key=lambda w: w["y_center"])
    rows: list[list[dict]] = []
    for w in words:
        matched = None
        for r in rows:
            avg_y = sum(item["y_center"] for item in r) / len(r)
            if abs(w["y_center"] - avg_y) <= y_tolerance:
                matched = r
                break
        if matched is not None:
            matched.append(w)
        else:
            rows.append([w])

    # Ignore partial/clipped header or footer lines
    body_rows = [r for r in rows if len(r) >= 3]
    if not body_rows:
        return []

    # Skip row 1 when learning column anchors so an offset top row doesn't skew them
    ref_rows = body_rows[1:] if len(body_rows) >= 3 else body_rows

    x_tolerance = max(35.0, img_w * 0.04)
    all_lefts = sorted(w["left"] for r in ref_rows for w in r)
    clusters: list[list[float]] = [[all_lefts[0]]]
    for x in all_lefts[1:]:
        avg = sum(clusters[-1]) / len(clusters[-1])
        if abs(x - avg) <= x_tolerance:
            clusters[-1].append(x)
        else:
            clusters.append([x])

    min_occurrences = max(2, int(len(ref_rows) * 0.2))
    anchors = [sum(c) / len(c) for c in clusters if len(c) >= min_occurrences]
    if not anchors:
        return []

    # Locate right edge of the Ref column (last multi-character column)
    multi_char = [w["right"] for r in ref_rows for w in r if len(w["text"]) >= 3]
    ref_right_edge = max(multi_char) if multi_char else max(w["right"] for r in ref_rows for w in r)
    right_margin_start_x = min(img_w - 1, int(ref_right_edge + img_w * 0.05))
    has_space_for_y = (img_w - right_margin_start_x) > (img_w * 0.06)

    table: list[list[str]] = []
    for row in body_rows:
        aligned = [""] * len(anchors)
        found_y_by_ocr = False

        for w in sorted(row, key=lambda item: item["left"]):
            if (
                w["left"] > ref_right_edge + img_w * 0.03
                and w["text"].upper() == "Y"
            ):
                found_y_by_ocr = True
                continue
            best_idx = min(range(len(anchors)), key=lambda i: abs(w["left"] - anchors[i]))
            if not aligned[best_idx]:
                aligned[best_idx] = w["text"]
            else:
                aligned[best_idx] = f"{aligned[best_idx]} {w['text']}"

        avg_y = sum(w["y_center"] for w in row) / len(row)
        has_y = found_y_by_ocr or (
            has_space_for_y
            and has_right_side_mark(gray_img, right_margin_start_x, avg_y, median_h)
        )
        aligned.append("Y" if has_y else "")
        table.append(aligned)

    return table


def parse_start_cell(cell_ref: str) -> tuple[int, int] | None:
    """Convert e.g. 'A1' or 'C12' to 1-based (row, col) for openpyxl."""
    m = re.match(r"^([A-Za-z]+)([1-9]\d*)$", cell_ref.strip())
    if not m:
        return None
    col_letters, row_str = m.groups()
    return int(row_str), column_index_from_string(col_letters.upper())


def main() -> None:
    root = tk.Tk()
    root.withdraw()

    workbook_path = filedialog.askopenfilename(
        title="Select Excel Workbook to Update",
        filetypes=[("Excel files", "*.xlsx")],
    )
    if not workbook_path:
        return

    try:
        wb = load_workbook(workbook_path)
    except Exception as exc:
        messagebox.showerror("Error", f"Could not open workbook:\n{exc}")
        return

    # Sheet selection if multiple sheets exist
    if len(wb.sheetnames) > 1:
        prompt = "Available sheets:\n" + "\n".join(
            f"  {i + 1}. {name}" for i, name in enumerate(wb.sheetnames)
        )
        choice = simpledialog.askstring(
            "Select Sheet",
            f"{prompt}\n\nEnter sheet name or number:",
            initialvalue="1",
        )
        if not choice:
            return
        choice = choice.strip()
        if choice.isdigit() and 1 <= int(choice) <= len(wb.sheetnames):
            ws = wb[wb.sheetnames[int(choice) - 1]]
        elif choice in wb.sheetnames:
            ws = wb[choice]
        else:
            messagebox.showerror("Error", f"Sheet '{choice}' not found.")
            return
    else:
        ws = wb.active

    # Starting cell prompt
    start_row, start_col = None, None
    while start_row is None:
        cell_input = simpledialog.askstring(
            "Starting Cell",
            "Enter the starting cell (e.g., A1 or B12):",
            initialvalue="A1",
        )
        if cell_input is None:
            return
        parsed = parse_start_cell(cell_input)
        if parsed is None:
            messagebox.showwarning("Invalid Cell", "Use a format like A1 or C45.")
        else:
            start_row, start_col = parsed

    current_row = start_row
    total_rows_added = 0

    print("Loading OCR engine (first run downloads model files)...")
    reader = easyocr.Reader(["en"], gpu=False)

    while True:
        image_paths = filedialog.askopenfilenames(
            title=f"Select Screenshot(s) — next row starts at {get_column_letter(start_col)}{current_row}",
            filetypes=[("Image files", "*.png *.jpg *.jpeg *.bmp *.webp")],
        )
        if not image_paths:
            break

        batch_rows = 0
        for img_path in image_paths:
            print(f"Processing: {os.path.basename(img_path)}")
            raw = cv2.imdecode(np.fromfile(img_path, dtype=np.uint8), cv2.IMREAD_COLOR)
            if raw is None:
                print(f"  Skipped (could not read file): {img_path}")
                continue

            gray = preprocess_for_terminal(raw)
            ocr_results = reader.readtext(gray, detail=1, paragraph=False)
            rows = extract_aligned_table(ocr_results, gray)

            for row_values in rows:
                for offset, raw_val in enumerate(row_values):
                    cleaned = clean_cell_value(offset, raw_val)
                    if not cleaned:
                        continue
                    cell = ws.cell(row=current_row, column=start_col + offset)
                    num_candidate = cleaned.replace(",", "")
                    if re.match(r"^-?\d+(\.\d+)?$", num_candidate):
                        cell.value = float(num_candidate)
                    else:
                        cell.value = cleaned
                current_row += 1
                batch_rows += 1
                total_rows_added += 1

        next_label = f"{get_column_letter(start_col)}{current_row}"
        add_more = messagebox.askyesno(
            "Batch Complete",
            f"Added {batch_rows} row(s).\n"
            f"Next empty row will start at: {next_label}\n\n"
            f"Add another screenshot or batch?",
        )
        if not add_more:
            break

    save_path = filedialog.asksaveasfilename(
        title="Save Updated Workbook",
        initialfile=os.path.basename(workbook_path),
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
    )
    if save_path:
        try:
            wb.save(save_path)
            messagebox.showinfo(
                "Saved",
                f"Workbook saved successfully!\nTotal rows added: {total_rows_added}",
            )
        except Exception as exc:
            messagebox.showerror("Save Error", f"Could not save workbook:\n{exc}")


if __name__ == "__main__":
    main()
    
