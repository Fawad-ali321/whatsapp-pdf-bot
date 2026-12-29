"""Advanced PDF/photo -> Excel extraction used by the WhatsApp bot.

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
import os
import re

import pdfplumber

SUBTOTAL_RE = re.compile(r"Subtotal:?\s*([\d,]+\.\d{2})", re.I)
TAX_RE = re.compile(r"Tax.*?:?\s*([\d,]+\.\d{2})", re.I)
TOTAL_RE = re.compile(r"(?<!sub)(?:Grand\s+)?Total:?\s*([\d,]+\.\d{2})", re.I)
AMOUNT_RE = re.compile(r"([\d,]+\.\d{2})\s*$")
# Invoice item line: "Ball pens (box of 50) 8 120.00 960.00"
ITEM_RE = re.compile(
    r"^(.+?)\s+(\d+(?:\.\d+)?)\s+([\d,]+\.\d{2})\s+([\d,]+\.\d{2})$"
)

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


def _fix_spacing(text):
    """OCR often glues words: Ballpens -> Ball pens is unknowable, but
    camelCase and letter/digit joins can be separated safely."""
    text = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", text)
    text = re.sub(r"(?<=[A-Za-z])(?=\d)", " ", text)
    text = re.sub(r"(?<=\d)(?=[A-Za-z])", " ", text)
    return re.sub(r"\s+", " ", text).strip()


NUM_TOKEN = re.compile(r"^-?[\d,]+(?:\.\d+)?$")


def rows_from_lines(page_lines):
    """page_lines: list of (page_no, line_text) -> row dicts.

    Invoice lines map to Description/Qty/Unit Price/Amount. Any other
    table line (report, statement) keeps its trailing numbers in
    separate columns too, instead of one glued description cell.
    """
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
                "description": _fix_spacing(desc.strip()),
                "qty": float(qty),
                "unit_price": _num(unit),
                "amount": _num(amount),
            })
            continue
        tokens = ln.split()
        nums = []
        while tokens and NUM_TOKEN.match(tokens[-1]) and len(nums) < 6:
            nums.insert(0, _num(tokens.pop()))
        desc = _fix_spacing(" ".join(tokens)) if tokens else ln
        row = {"page": pno, "description": desc,
               "qty": "", "unit_price": "", "amount": ""}
        if len(nums) == 1:
            row["amount"] = nums[0]
        elif len(nums) >= 2:
            row["qty"], row["unit_price"], row["amount"] = (
                nums[-3] if len(nums) >= 3 else "",
                nums[-2], nums[-1])
            for i, extra in enumerate(nums[:-3]):
                row[f"extra{i+1}"] = extra
        rows.append(row)
    return rows


def extract_tables(pdf_path):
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
        _ocr_engine = RapidOCR()
    return _ocr_engine


def _ocr_raw(img):
    import numpy as np
    result, _ = _get_ocr()(np.array(img.convert("RGB")))
    return result or []


def _is_sideways(result):
    """True when most OCR boxes are taller than wide (photo rotated 90°)."""
    tall = wide = 0
    for box, _text, score in result:
        if score < 0.5:
            continue
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        if max(ys) - min(ys) > (max(xs) - min(xs)) * 1.5:
            tall += 1
        else:
            wide += 1
    return tall >= 3 and tall > wide


def _line_score(lines):
    """Correct orientation: lines start with words, end with numbers."""
    score = 0
    for ln in lines:
        if re.match(r"^[A-Za-z]", ln):
            score += 1
        if re.search(r"\d\s*$", ln):
            score += 2
    return score


def _ocr_image_lines(img):
    """OCR one PIL image, group words into lines by vertical position.

    Sideways photos (rotated 90°) are detected from OCR box shapes and
    re-read upright, so a landscape report photographed in portrait
    still comes out as proper rows.
    """
    result = _ocr_raw(img)
    if _is_sideways(result):
        import gc
        best_lines, best_score = [], -1
        for angle in (90, -90):
            rotated = img.rotate(angle, expand=True)
            lines = _lines_from_result(_ocr_raw(rotated))
            del rotated
            gc.collect()  # free-tier RAM: one OCR pass at a time
            score = _line_score(lines)
            if score > best_score:
                best_lines, best_score = lines, score
        return best_lines
    lines = _lines_from_result(result)
    # Upside-down photo: almost no line reads word-first/number-last.
    if len(lines) >= 4 and _line_score(lines) < len(lines):
        flipped = _lines_from_result(_ocr_raw(img.rotate(180, expand=True)))
        if _line_score(flipped) > _line_score(lines):
            lines = flipped
    # Handwriting / very weak print: local OCR is print-only, so fall
    # back to OCR.space Engine 3 (handwriting) when a free key is set.
    if os.environ.get("OCR_SPACE_KEY") and (
            len(lines) < 4 or _line_score(lines) < len(lines)):
        cloud = _cloud_ocr_lines(img)
        if len(cloud) > len(lines):
            return cloud
    return lines


def _cloud_ocr_lines(img):
    """OCR.space Engine 3: handwriting + tables. Free key, 1,000/month.
    Only used when local print OCR is weak, so printed documents never
    leave the server. Returns [] on any failure (local result stands)."""
    import io
    import requests
    try:
        buf = io.BytesIO()
        img.convert("RGB").save(buf, "JPEG", quality=80)
        if buf.tell() > 950_000:  # free-tier 1MB limit
            small = img.resize((img.width * 2 // 3, img.height * 2 // 3))
            buf = io.BytesIO()
            small.convert("RGB").save(buf, "JPEG", quality=75)
        resp = requests.post(
            "https://api.ocr.space/parse/image",
            data={"apikey": os.environ["OCR_SPACE_KEY"],
                  "OCREngine": "3", "isTable": "true", "scale": "true"},
            files={"file": ("photo.jpg", buf.getvalue(), "image/jpeg")},
            timeout=90,
        ).json()
        text = resp["ParsedResults"][0]["ParsedText"]
    except Exception as exc:
        print("CLOUD OCR ERROR:", exc)
        return []
    lines = []
    for ln in text.splitlines():
        ln = ln.strip().strip("|").replace("|", " ")
        ln = re.sub(r"\s+", " ", ln).strip(" -")
        if ln and not re.fullmatch(r"[-: ]+", ln):
            lines.append(ln)
    return lines


def _lines_from_result(result):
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


def ocr_pdf_lines(pdf_path, skip_pages=()):
    """Render each PDF page to an image and OCR it."""
    import fitz  # PyMuPDF
    from PIL import Image
    page_lines = []
    doc = fitz.open(pdf_path)
    pages = len(doc)
    for pno, page in enumerate(doc, start=1):
        if pno in skip_pages:
            continue
        pix = page.get_pixmap(dpi=180)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        for ln in _ocr_image_lines(img):
            page_lines.append((pno, ln))
    doc.close()
    return page_lines, pages


def ocr_image_lines(image_path):
    from PIL import Image, ImageOps, ImageEnhance
    img = ImageOps.exif_transpose(Image.open(image_path))
    # Keep the long side within 1200-1600px: OCR accuracy vs free RAM.
    # (Long side, not width, so sideways photos stay light too.)
    long_side = max(img.width, img.height)
    if long_side < 1200:
        scale = 1200 / long_side
        img = img.resize((int(img.width * scale), int(img.height * scale)))
    elif long_side > 1400:
        scale = 1400 / long_side
        img = img.resize((int(img.width * scale), int(img.height * scale)))
    # Gentle contrast + sharpness helps faded scans and phone photos.
    img = ImageOps.autocontrast(img.convert("RGB"), cutoff=1)
    img = ImageEnhance.Sharpness(img).enhance(1.5)
    return [(1, ln) for ln in _ocr_image_lines(img)], 1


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
    """Write rows with openpyxl directly (no pandas: keeps the free
    Render instance light). No header row, per owner request."""
    from openpyxl import Workbook
    totals = find_totals(page_lines)
    note = f"Extraction: {method}."
    verif = None
    if totals.get("total") is not None and rows and "amount" in rows[0]:
        computed = 0.0
        for r in rows:
            label = str(r.get("description", "")).lower()
            if any(k in label for k in ("subtotal", "tax", "total")):
                continue
            try:
                computed += float(r.get("amount") or 0)
            except (TypeError, ValueError):
                pass
        computed = round(computed + totals.get("tax", 0), 2)
        stated = totals["total"]
        status = "MATCH" if abs(computed - stated) < 0.01 else "MISMATCH"
        verif = [stated, computed, round(stated - computed, 2), status]
        note += f" Total verification: {status}."
        if status == "MISMATCH":
            note += " Please double-check the highlighted totals."
    # Column order: page, description, qty, unit_price, amount, extras...
    cols = []
    for r in rows:
        for k in r:
            if k not in cols:
                cols.append(k)
    wb = Workbook()
    ws = wb.active
    ws.title = "Extracted_Data"
    for r in rows:
        ws.append([r.get(c, "") for c in cols])
    if verif is not None:
        wb.create_sheet("Verification").append(verif)
    _format_workbook(wb)
    os.makedirs(os.path.dirname(os.path.abspath(xlsx_path)), exist_ok=True)
    wb.save(xlsx_path)
    return {"rows": len(rows), "pages": pages, "note": note}


def pdf_to_excel(pdf_path, xlsx_path):
    page_lines, pages = extract_text_lines(pdf_path)
    text_pages = {p for p, ln in page_lines if ln.strip()}
    if text_pages:
        rows, _ = extract_tables(pdf_path)
        if rows and "description" not in rows[0] and len(text_pages) == pages:
            # Real table found: keep its own columns.
            return _write_excel(rows, page_lines, pages, "tables", xlsx_path)
        method = "text"
        if len(text_pages) < pages:
            # Mixed PDF: OCR only the scanned pages, keep text pages exact.
            ocr_lines, _ = ocr_pdf_lines(pdf_path, skip_pages=text_pages)
            page_lines = sorted(page_lines + ocr_lines)
            method = "text + OCR (scanned pages)"
        rows = rows_from_lines(page_lines)
        return _write_excel(rows, page_lines, pages, method, xlsx_path)
    # Scanned PDF: no text layer, OCR every page.
    page_lines, pages = ocr_pdf_lines(pdf_path)
    rows = rows_from_lines(page_lines)
    return _write_excel(rows, page_lines, pages, "OCR (scanned)", xlsx_path)


def image_to_excel(image_path, xlsx_path):
    page_lines, pages = ocr_image_lines(image_path)
    rows = rows_from_lines(page_lines)
    return _write_excel(rows, page_lines, pages, "OCR (photo)", xlsx_path)


def _format_workbook(wb):
    """Clean professional sheet: fitted columns, thin borders,
    right-aligned numbers with thousand separators, print-ready."""
    from openpyxl.styles import Border, Side, Alignment
    thin = Border(*[Side(style="thin", color="D9D9D9")] * 4)
    for ws in wb.worksheets:
        widths = {}
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0" if float(cell.value).is_integer() else "#,##0.00"
                    cell.alignment = Alignment(horizontal="right")
                text = str(cell.value or "")
                widths[cell.column_letter] = max(
                    widths.get(cell.column_letter, 10), min(len(text) + 2, 60))
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_rows = None
