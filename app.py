from flask import Flask, request, jsonify, send_file, render_template
import os, uuid, threading

import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB limit

UPLOAD_DIR = os.path.join(os.path.dirname(__file__), 'uploads')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'outputs')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# job status store: job_id -> dict
jobs = {}


# ── Routes ───────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    f = request.files['file']
    if not f.filename.lower().endswith('.pdf'):
        return jsonify({'error': 'Only PDF files are accepted'}), 400

    job_id = str(uuid.uuid4())[:8]
    pdf_path = os.path.join(UPLOAD_DIR, f'{job_id}.pdf')
    f.save(pdf_path)

    jobs[job_id] = {'status': 'queued', 'log': [], 'output': None, 'filename': f.filename}

    t = threading.Thread(target=process_pdf, args=(job_id, pdf_path, f.filename), daemon=True)
    t.start()

    return jsonify({'job_id': job_id})


@app.route('/status/<job_id>')
def status(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({'error': 'Job not found'}), 404
    return jsonify(job)


@app.route('/download/<job_id>')
def download(job_id):
    job = jobs.get(job_id)
    if not job or job['status'] != 'done' or not job['output']:
        return jsonify({'error': 'Not ready'}), 404
    return send_file(job['output'], as_attachment=True,
                     download_name=job['output_name'])


# ── Processing ────────────────────────────────────────────────────────────────

def log(job_id, msg):
    jobs[job_id]['log'].append(msg)


def process_pdf(job_id, pdf_path, original_name):
    jobs[job_id]['status'] = 'running'

    header_fill = PatternFill('solid', fgColor='D3D1C7')
    header_font = Font(bold=True, name='Arial')
    body_font = Font(name='Arial')
    center = Alignment(horizontal='center')

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted_Data"

    current_row = 1
    total_tables = 0
    text_found = False

    try:
        log(job_id, 'Checking PDF type...')

        with pdfplumber.open(pdf_path) as pdf:
            log(job_id, f'Pages found: {len(pdf.pages)}')

            for page_num, page in enumerate(pdf.pages, 1):
                tables = page.extract_tables()

                if not tables:
                    continue

                for t_idx, table in enumerate(tables, 1):

                    if not table or all(all(c is None for c in r) for r in table):
                        continue

                    text_found = True
                    total_tables += 1

                    # Table title
                    ws.cell(
                        row=current_row,
                        column=1,
                        value=f"Page {page_num} - Table {t_idx}"
                    )
                    ws.cell(
                        row=current_row,
                        column=1
                    ).font = Font(bold=True, size=12)

                    current_row += 1

                    # Table data
                    for r_i, row in enumerate(table):

                        for c_i, val in enumerate(row, 1):

                            cell = ws.cell(
                                row=current_row,
                                column=c_i,
                                value=val or ''
                            )

                            if r_i == 0:
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = center
                            else:
                                cell.font = body_font

                        current_row += 1

                    # Empty rows between tables
                    current_row += 2

                    log(
                        job_id,
                        f'[text] Page {page_num}, Table {t_idx}: '
                        f'{len(table)} rows × {len(table[0])} cols'
                    )

        # OCR fallback
        if not text_found:

            log(job_id, 'No text tables found. Starting OCR mode...')

            try:
                from pdf2image import convert_from_path
                import pytesseract
                import cv2
                import numpy as np

                pages = convert_from_path(pdf_path, dpi=300)

                for page_num, pil_img in enumerate(pages, 1):

                    log(
                        job_id,
                        f'[OCR] Processing page {page_num}/{len(pages)}...'
                    )

                    clean = _remove_lines(pil_img)
                    rows = _ocr_rows(clean)

                    if not rows or len(rows) < 2:
                        log(
                            job_id,
                            f'[OCR] Page {page_num}: no table detected'
                        )
                        continue

                    total_tables += 1

                    ws.cell(
                        row=current_row,
                        column=1,
                        value=f"OCR Page {page_num}"
                    )
                    ws.cell(
                        row=current_row,
                        column=1
                    ).font = Font(bold=True, size=12)

                    current_row += 1

                    for r_i, row in enumerate(rows):

                        for c_i, val in enumerate(row, 1):

                            cell = ws.cell(
                                row=current_row,
                                column=c_i,
                                value=val
                            )

                            if r_i == 0:
                                cell.font = header_font
                                cell.fill = header_fill
                                cell.alignment = center
                            else:
                                cell.font = body_font

                        current_row += 1

                    current_row += 2

                    log(
                        job_id,
                        f'[OCR] Page {page_num}: '
                        f'{len(rows)} rows × {len(rows[0])} cols extracted'
                    )

            except ImportError as e:
                log(job_id, f'OCR libraries missing: {e}')

        if total_tables == 0:
            log(job_id, 'No tables found in this PDF.')
            jobs[job_id]['status'] = 'no_tables'
            return

        _autofit(ws)

        base = os.path.splitext(original_name)[0]
        out_name = f'{base}_extracted.xlsx'
        out_path = os.path.join(OUTPUT_DIR, f'{job_id}.xlsx')

        wb.save(out_path)

        jobs[job_id]['status'] = 'done'
        jobs[job_id]['output'] = out_path
        jobs[job_id]['output_name'] = out_name
        jobs[job_id]['tables'] = total_tables

        log(job_id, f'Done! {total_tables} table(s) saved in one sheet.')

    except Exception as e:
        log(job_id, f'Error: {str(e)}')
        jobs[job_id]['status'] = 'error'
def _remove_lines(pil_img):
    import cv2, numpy as np
    from PIL import Image
    gray  = np.array(pil_img.convert('L'))
    _, bw = cv2.threshold(gray, 180, 255, cv2.THRESH_BINARY_INV)
    h_ker = cv2.getStructuringElement(cv2.MORPH_RECT, (60, 1))
    v_ker = cv2.getStructuringElement(cv2.MORPH_RECT, (1, 60))
    h_lines = cv2.morphologyEx(bw, cv2.MORPH_OPEN, h_ker)
    v_lines = cv2.morphologyEx(bw, cv2.MORPH_OPEN, v_ker)
    cleaned = bw - cv2.add(h_lines, v_lines)
    return Image.fromarray(cv2.bitwise_not(cleaned))


def _ocr_rows(pil_img):
    import pytesseract
    raw   = pytesseract.image_to_string(pil_img, config='--oem 3 --psm 6')
    lines = [l.strip() for l in raw.splitlines() if l.strip()]
    if not lines:
        raw   = pytesseract.image_to_string(pil_img, config='--oem 3 --psm 4')
        lines = [l.strip() for l in raw.splitlines() if l.strip()]
    if not lines:
        return []
    rows = [l.split() for l in lines if l.split()]
    if not rows:
        return []
    max_cols = max(len(r) for r in rows)
    if max_cols < 2:
        return []
    return [r + [''] * (max_cols - len(r)) for r in rows]


def _autofit(ws):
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


if __name__ == '__main__':
    app.run(debug=True, port=5000)
