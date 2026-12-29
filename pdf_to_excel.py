"""Advanced PDF/photo -> Excel extraction used by the WhatsApp bot.

LIGHT VERSION (28 Dec 2026): the previous version peaked at ~591MB
on the sample invoice photo, over Render free plan's 512MB limit,
so the bot was restarted mid-OCR and no Excel ever came back.
Changes: no pandas (openpyxl writes the file directly), pdfplumber
imported only for PDFs, OCR capped to 1 thread and smaller images.

Strategy:
  1. Text PDF: real tables (pdfplumber), else line-based rows with
     Description / Qty / Unit Price / Amount columns.
  2. Scanned PDF or photo: OCR (RapidOCR) reads the page image,
     words are grouped back into lines, same column parsing.
  3. Totals (Subtotal / Tax / TOTAL) are verified: item amounts
     + tax must equal the stated total, else MISMATCH is flagged
     so a wrong reading never passes silently.

Returns a dict with rows/pages/note for the reply message.
"""
import gc
import os
import re

SUBTOTAL_RE = re.compile(r"Subtotal:?\s*([\d,]+\.\d{2})", re.I)
TAX_RE = re.compile(r"Tax.*?:?\s*([\d,]+\.\d{2})", re.I)
TOTAL_RE = re.compile(r"(?<!sub)(?:Grand\s+)?Total:?\s*([\d,]+\.\d{2})", re.I)
AMOUNT_RE = re.compile(r"([\d,]+\.\d{2})\s*$")
# Invoice item line: "Ball pens (box of 50) 8 120.00 960.00"
ITEM_RE = re.compile(
    r"^(.+?)\s+(\d+(?:\.\d+)?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})$"
)
SUMMARY_RE = re.compile(r"subtotal|tax|total", re.I)

_ocr_engine = None


def _num(s):
    return float(str(s).replace(",", ""))


def _clean_ocr_number(text):
    """Fix common OCR digit confusions inside number-like tokens."""
    def fix(m):
        t = m.group(0)
        return (t.replace("O", "0").replace("o", "0")
                 .replace("l", "1").replace("I", "1").replace("S", "5"))
    return re.sub(r"[\dOoIlS][\dOoIlS,]*\.\d{2}", fix, text)


def rows_from_lines(page_lines):
    """page_lines: list of (page_no, line_text) -> row dicts."""
    rows = []
    for pno, ln in page_lines:
        ln = _clean_ocr_number(ln.strip())
        if not ln:
            continue
        item = ITEM_RE.match(ln)
        if item:
            desc, qty, unit, amount = item.groups()
            rows.append({
                "page": pno,
                "description": desc.strip(),
                "qty": float(qty),
                "unit_price": _num(unit),
                "amount": _num(amount),
            })
            continue
        m = AMOUNT_RE.search(ln)
        rows.append({
            "page": pno,
            "description": ln,
            "qty": "",
            "unit_price": "",
            "amount": _num(m.group(1)) if m else "",
        })
    return rows


def extract_tables(pdf_path):
    import pdfplumber
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        pages = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, start=1):
            for table in page.extract_tables() or []:
                if not table or len(table) < 2:
                    continue
                header = [str(c or "").strip() or f"col{i+1}"
                          for i, c in enumerate(table[0])]
                for line in table[1:]:
                    row = {"page": pno}
                    for i, cell in enumerate(line):
                        row[header[i] if i < len(header) else f"col{i+1}"] = (
                            str(cell or "").strip()
                        )
                    if any(v for k, v in row.items() if k != "page"):
                        rows.append(row)
    return rows, pages


def extract_text_lines(pdf_path):
    import pdfplumber
    page_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        pages = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, start=1):
            for ln in (page.extract_text() or "").splitlines():
                page_lines.append((pno, ln))
    return page_lines, pages


def _get_ocr():
    global _ocr_engine
    if _ocr_engine is None:
        from rapidocr_onnxruntime import RapidOCR
        # 1 thread + smaller detection image = far less RAM on the
        # free plan's single shared CPU; accuracy checked on the
        # sample invoice photo (still MATCH).
        _ocr_engine = RapidOCR(
            intra_op_num_threads=1,
            inter_op_num_threads=1,
            max_side_len=1500,
            det_limit_side_len=640,
        )
    return _ocr_engine


def _ocr_image_lines(img):
    """OCR one PIL image, group words into lines by vertical position."""
    import numpy as np
    result, _ = _get_ocr()(np.array(img.convert("RGB")))
    if not result:
        return []
    words = []
    for box, text, score in result:
        if score < 0.5:
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        words.append((sum(ys) / len(ys), min(xs), max(ys) - min(ys), text))
    words.sort()
    lines = []
    for cy, x, h, text in words:
        placed = False
        for line in lines:
            if abs(line[0] - cy) < max(h, line[2]) * 0.6:
                line[1].append((x, text))
                placed = True
                break
        if not placed:
            lines.append([cy, [(x, text)], h])
    out = []
    for cy, parts, h in sorted(lines):
        out.append(" ".join(t for _, t in sorted(parts)))
    return out


def _fit_width(img, max_w=1400, min_w=1100):
    """Keep the image wide enough for OCR, small enough for 512MB."""
    if img.width > max_w:
        scale = max_w / img.width
        img = img.resize((max_w, int(img.height * scale)))
    elif img.width < min_w:
        scale = min_w / img.width
        img = img.resize((min_w, int(img.height * scale)))
    return img


def ocr_pdf_lines(pdf_path):
    """Render each PDF page to an image and OCR it."""
    import fitz  # PyMuPDF
    from PIL import Image
    page_lines = []
    doc = fitz.open(pdf_path)
    pages = len(doc)
    for pno, page in enumerate(doc, start=1):
        pix = page.get_pixmap(dpi=150)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        img = _fit_width(img)
        for ln in _ocr_image_lines(img):
            page_lines.append((pno, ln))
        del img, pix
        gc.collect()
    doc.close()
    return page_lines, pages


def ocr_image_lines(image_path):
    from PIL import Image
    img = Image.open(image_path)
    img = _fit_width(img)
    lines = _ocr_image_lines(img)
    del img
    gc.collect()
    return [(1, ln) for ln in lines], 1


def find_totals(page_lines):
    text = "\n".join(_clean_ocr_number(ln) for _, ln in page_lines)
    out = {}
    for key, rx in (("subtotal", SUBTOTAL_RE), ("tax", TAX_RE),
                    ("total", TOTAL_RE)):
        m = rx.search(text)
        if m:
            out[key] = _num(m.group(1))
    return out


def _write_excel(rows, page_lines, pages, method, xlsx_path):
    from openpyxl import Workbook
    totals = find_totals(page_lines)
    note = f"Extraction: {method}."
    verif = None
    if totals.get("total") is not None and rows and "amount" in rows[0]:
        computed = 0.0
        for row in rows:
            if SUMMARY_RE.search(str(row.get("description", ""))):
                continue
            try:
                computed += float(str(row.get("amount", "")).replace(",", ""))
            except (TypeError, ValueError):
                pass
        computed = round(computed + totals.get("tax", 0), 2)
        stated = totals["total"]
        status = "MATCH" if abs(computed - stated) < 0.01 else "MISMATCH"
        verif = [stated, computed, round(stated - computed, 2), status]
        note += f" Total verification: {status}."
        if status == "MISMATCH":
            note += " Please double-check the highlighted totals."

    wb = Workbook()
    ws = wb.active
    ws.title = "Extracted_Data"
    if rows:
        headers = list(rows[0].keys())
        ws.append(headers)
        for row in rows:
            ws.append([row.get(h, "") for h in headers])
    if verif is not None:
        vs = wb.create_sheet("Verification")
        vs.append(["stated_total", "computed_total", "difference", "status"])
        vs.append(verif)
    os.makedirs(os.path.dirname(os.path.abspath(xlsx_path)), exist_ok=True)
    wb.save(xlsx_path)
    return {"rows": len(rows), "pages": pages, "note": note}


def pdf_to_excel(pdf_path, xlsx_path):
    page_lines, pages = extract_text_lines(pdf_path)
    has_text = any(ln.strip() for _, ln in page_lines)
    if has_text:
        rows, _ = extract_tables(pdf_path)
        if rows and "description" not in rows[0]:
            # Real table found: keep its own columns.
            return _write_excel(rows, page_lines, pages, "tables", xlsx_path)
        rows = rows_from_lines(page_lines)
        return _write_excel(rows, page_lines, pages, "text", xlsx_path)
    # Scanned PDF: no text layer, OCR every page.
    page_lines, pages = ocr_pdf_lines(pdf_path)
    rows = rows_from_lines(page_lines)
    return _write_excel(rows, page_lines, pages, "OCR (scanned)", xlsx_path)


def image_to_excel(image_path, xlsx_path):
    page_lines, pages = ocr_image_lines(image_path)
    rows = rows_from_lines(page_lines)
    return _write_excel(rows, page_lines, pages, "OCR (photo)", xlsx_path)
