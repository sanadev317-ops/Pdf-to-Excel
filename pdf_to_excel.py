"""
pdf_to_excel.py — Extract tables from PDFs (text-based OR scanned/image) → Excel

Usage:
    python pdf_to_excel.py input.pdf
    python pdf_to_excel.py input.pdf output.xlsx

Requirements:
    pip install pdfplumber openpyxl pdf2image pytesseract opencv-python-headless Pillow
    sudo apt install tesseract-ocr poppler-utils   (Linux)
    brew install tesseract poppler                  (macOS)
"""

import pdfplumber
import openpyxl
from openpyxl.styles import Font, PataternFill, Alignment
import sys
import os


# ─────────────────────────────────────────────────────────────────────────────
# MAIN ENTRY
# ─────────────────────────────────────────────────────────────────────────────

def extract_tables_to_excel(pdf_path, output_path=None):
    if not os.path.exists(pdf_path):
        print(f"Error: File not found — {pdf_path}")
        sys.exit(1)

    if output_path is None:
        base = os.path.splitext(pdf_path)[0]
        output_path = base + "_extracted.xlsx"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="D3D1C7")
    header_font = Font(bold=True, name="Arial")
    body_font   = Font(name="Arial")
    center      = Alignment(horizontal="center")

    total_tables = 0

    # ── Step 1: pdfplumber (text-based PDF) ───────────────────────────────────
    print("Checking PDF type...")
    text_tables_found = False

    with pdfplumber.open(pdf_path) as pdf:
        num_pages = len(pdf.pages)
        print(f"Pages: {num_pages}")

        for page_num, page in enumerate(pdf.pages, start=1):
            tables = page.extract_tables()
            if not tables:
                continue

            for t_idx, table in enumerate(tables, start=1):
                if not table or all(all(c is None for c in row) for row in table):
                    continue

                text_tables_found = True
                total_tables += 1
                sheet_name = f"P{page_num}_T{t_idx}"
                ws = wb.create_sheet(title=sheet_name)

                for r_idx, row in enumerate(table, start=1):
                    for c_idx, val in enumerate(row, start=1):
                        cell = ws.cell(row=r_idx, column=c_idx, value=val or "")
                        if r_idx == 1:
                            cell.font      = header_font
                            cell.fill      = header_fill
                            cell.alignment = center
                        else:
                            cell.font = body_font

                _autofit(ws)
                print(f"  [text] Page {page_num}, Table {t_idx}: "
                      f"{len(table)} rows × {len(table[0])} cols  →  '{sheet_name}'")

    # ── Step 2: OCR fallback for scanned/image PDFs ───────────────────────────
    if not text_tables_found:
        print("\nNo text tables found — switching to OCR mode "
              "(may take a moment per page)...")
        ocr_count = _ocr_extract(pdf_path, wb, header_font, body_font,
                                  header_fill, center)
        total_tables += ocr_count

    if total_tables == 0:
        print("\nNo tables extracted.")
        print("Tips:")
        print("  • PDF must contain tabular data (rows & columns).")
        print("  • Scanned PDFs need clear, high-contrast print.")
        print("  • Very low-resolution scans may fail OCR.")
        sys.exit(0)

    wb.save(output_path)
    print(f"\nDone! {total_tables} table(s) saved → {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# OCR PIPELINE
# ─────────────────────────────────────────────────────────────────────────────

def _ocr_extract(pdf_path, wb, header_font, body_font, header_fill, center):
    try:
        from pdf2image import convert_from_path
        import pytesseract
        import cv2
        import numpy as np
    except ImportError as e:
        print(f"\nMissing OCR library: {e}")
        print("Install with:  pip install pdf2image pytesseract opencv-python-headless")
        print("Also install:  sudo apt install tesseract-ocr poppler-utils")
        return 0

    try:
        pages = convert_from_path(pdf_path, dpi=300)
    except Exception as e:
        print(f"Cannot convert PDF to images: {e}")
        print("Install poppler:  sudo apt install poppler-utils")
        return 0

    tables_added = 0

    for page_num, pil_img in enumerate(pages, start=1):
        print(f"  [OCR] Page {page_num} / {len(pages)}...", end=" ", flush=True)

        clean_img = _remove_grid_lines(pil_img)
        table_rows = _ocr_to_rows(clean_img)

        if not table_rows or len(table_rows) < 2:
            print("no table detected.")
            continue

        tables_added += 1
        sheet_name = f"P{page_num}_OCR"
        ws = wb.create_sheet(title=sheet_name)

        for r_idx, row in enumerate(table_rows, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if r_idx == 1:
                    cell.font      = header_font
                    cell.fill      = header_fill
                    cell.alignment = center
                else:
                    cell.font = body_font

        _autofit(ws)
        print(f"{len(table_rows)} rows × {len(table_rows[0])} cols  →  '{sheet_name}'")

    return tables_added


def _remove_grid_lines(pil_img):
    """
    Remove horizontal & vertical grid lines from a scanned table image.
    Returns a cleaned PIL image ready for OCR.
    """
    import cv2
    import numpy as np

    gray  = np.array(pil_img.convert("L"))
    _, bw = cv2.threshold(gray, 180, 255, cv2.THRESH_BINARY_INV)

    # detect & erase horizontal lines
    h_ker    = cv2.getStructuringElement(cv2.MORPH_RECT, (60, 1))
    h_lines  = cv2.morphologyEx(bw, cv2.MORPH_OPEN, h_ker)

    # detect & erase vertical lines
    v_ker    = cv2.getStructuringElement(cv2.MORPH_RECT, (1, 60))
    v_lines  = cv2.morphologyEx(bw, cv2.MORPH_OPEN, v_ker)

    cleaned  = bw - cv2.add(h_lines, v_lines)
    result   = cv2.bitwise_not(cleaned)          # back to white background

    from PIL import Image
    return Image.fromarray(result)


def _ocr_to_rows(pil_img):
    """
    Run Tesseract on a cleaned image, group words by line, return list of rows.
    Each row is a list of cell strings.
    """
    import pytesseract

    # First try: structured line-by-line (PSM 6)
    raw = pytesseract.image_to_string(pil_img, config="--oem 3 --psm 6")
    lines = [l.strip() for l in raw.splitlines() if l.strip()]

    if not lines:
        # fallback PSM 4 (single column of text blocks)
        raw = pytesseract.image_to_string(pil_img, config="--oem 3 --psm 4")
        lines = [l.strip() for l in raw.splitlines() if l.strip()]

    if not lines:
        return []

    rows = [line.split() for line in lines if line.split()]
    if not rows:
        return []

    max_cols = max(len(r) for r in rows)
    if max_cols < 2:
        return []

    # pad short rows
    rows = [r + [""] * (max_cols - len(r)) for r in rows]
    return rows


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _autofit(ws):
    """Set column widths based on content."""
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 45)


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage:   python pdf_to_excel.py input.pdf [output.xlsx]")
        print("Example: python pdf_to_excel.py report.pdf")
        sys.exit(1)

    extract_tables_to_excel(
        pdf_path    = sys.argv[1],
        output_path = sys.argv[2] if len(sys.argv) > 2 else None
    )
