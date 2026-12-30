"""PDF / photo -> Excel. Nothing is silently dropped: every text line goes to All_Text."""
import re
from contextlib import closing

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

NUM = r"\d+(?:,\d{2,3})*(?:\.\d+)?"
NUM_CELL = re.compile(rf"^(\()?(-)?({NUM})(\))?$")
ITEM = re.compile(rf"^(.+?)\s+(\d+(?:\.\d+)?)\s+(-?[\d,]+\.\d{{2}})\s+(-?[\d,]+\.\d{{2}})$")
MONEY = rf"\s*:?\s*(?:Rs\.?|PKR|USD|\$)?\s*(-?{NUM})$"
TOTALS = {
    "subtotal": re.compile(r"^sub[\s-]*total" + MONEY, re.I),
    "tax": re.compile(r"^(?:sales\s+)?(?:tax|gst|vat)(?:\s*\(?\d+(?:\.\d+)?\s*%\)?)?" + MONEY, re.I),
    "discount": re.compile(r"^discount" + MONEY, re.I),
    "total": re.compile(r"^(?:grand\s+|net\s+)?total(?:\s+amount)?" + MONEY, re.I),
}


class ConversionError(Exception):
    """Message is safe to show to the customer."""


def to_value(text):
    """Number only when it is certainly safe; IDs, codes and leading zeros stay text."""
    s = str(text or "").strip()
    m = NUM_CELL.match(s)
    if not m or bool(m.group(1)) != bool(m.group(4)):
        return s
    digits = m.group(3).replace(",", "")
    whole = digits.split(".")[0]
    if (len(whole) > 1 and whole[0] == "0") or len(digits.replace(".", "")) > 15:
        return s
    value = float(digits) if "." in digits else int(digits)
    return -value if (m.group(1) or m.group(2)) else value


def split_line(line):
    """'Refund 12 (500.00)' -> ['Refund', 12, -500.0]"""
    tokens, nums = line.split(), []
    while tokens and NUM_CELL.match(tokens[-1]):
        nums.insert(0, to_value(tokens.pop()))
    return [" ".join(tokens)] + nums


_engine = None


def _ocr(img):
    global _engine
    import numpy as np
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR
        _engine = RapidOCR()
    result, _ = _engine(np.array(img.convert("RGB")))
    return [r for r in (result or []) if float(r[2]) >= 0.5]


def _unglue(line):
    """OCR sometimes joins neighbouring columns: 'pens8 120.00960.00'."""
    line = re.sub(r"(\.\d{2})(?=\d)", r"\1 ", line)
    return re.sub(r"(?<=[A-Za-z])(?=\d+\s+\d[\d,]*\.\d{2}\b)", " ", line)


def _lines(result):
    words = sorted(
        (sum(p[1] for p in b) / 4, min(p[0] for p in b),
         max(p[1] for p in b) - min(p[1] for p in b), t)
        for b, t, _ in result)
    rows = []
    for cy, x, h, t in words:
        if rows and abs(rows[-1][0] - cy) < max(h, rows[-1][2]) * 0.6:
            rows[-1][1].append((x, t))
        else:
            rows.append([cy, [(x, t)], h])
    return [_unglue(" ".join(t for _, t in sorted(parts))) for _, parts, _ in rows]


def _score(lines):
    return sum(bool(re.match(r"[A-Za-z]", l)) + 2 * bool(re.search(r"\d$", l)) for l in lines)


def ocr_lines(img):
    """OCR with auto-rotation for sideways and upside-down photos."""
    result = _ocr(img)
    tall = sum((max(p[1] for p in b) - min(p[1] for p in b)) >
               1.5 * (max(p[0] for p in b) - min(p[0] for p in b)) for b, _, _ in result)
    if tall >= 3 and tall > len(result) / 2:
        return max((_lines(_ocr(img.rotate(a, expand=True))) for a in (90, -90)), key=_score)
    lines = _lines(result)
    if len(lines) >= 4 and _score(lines) < len(lines):
        lines = max(lines, _lines(_ocr(img.rotate(180, expand=True))), key=_score)
    return lines


def read_pdf(path, max_pages):
    import pypdfium2 as pdfium
    try:
        pdf = pdfplumber.open(path)
        count = len(pdf.pages)
    except Exception:
        raise ConversionError("This PDF could not be opened. It may be damaged or password protected.")
    lines, tables, ocr_pages = [], [], []
    with pdf:
        if count > max_pages:
            raise ConversionError(f"This PDF has {count} pages. The limit is {max_pages} pages per file.")
        for no, page in enumerate(pdf.pages, 1):
            text = (page.extract_text() or "").strip()
            if text:
                lines += [(no, l.strip()) for l in text.splitlines() if l.strip()]
                tables += [(no, t) for t in page.extract_tables() if t]
            else:
                with closing(pdfium.PdfDocument(path)) as doc:
                    p = doc[no - 1]
                    img = p.render(scale=min(2.5, 1600 / max(p.get_size()))).to_pil()
                lines += [(no, l) for l in ocr_lines(img)]
                ocr_pages.append(no)
    return lines, tables, count, ocr_pages


def read_image(path):
    from PIL import Image, ImageOps
    try:
        img = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    except Exception:
        raise ConversionError("This image could not be opened. Please send a JPG or PNG photo.")
    img.thumbnail((1400, 1400))
    return [(1, l) for l in ocr_lines(ImageOps.autocontrast(img, cutoff=1))], [], 1, [1]


def check_totals(lines):
    """Return (status, detail). Never says MATCH without both items and a real total."""
    found, items, bad_rows = {}, [], 0
    for _, line in lines:
        for key, rx in TOTALS.items():
            m = rx.match(line)
            if m:
                found[key] = float(m.group(1).replace(",", ""))
                break
        else:
            m = ITEM.match(line)
            if m:
                qty, unit, amt = (float(g.replace(",", "")) for g in m.groups()[1:])
                items.append(amt)
                bad_rows += abs(qty * unit - amt) > 0.01
    if not items or "total" not in found:
        return "NOT CHECKED", "No item lines with a matching total were found."
    subtotal = round(sum(items), 2)
    computed = round(subtotal + found.get("tax", 0) - abs(found.get("discount", 0)), 2)
    ok = (abs(computed - found["total"]) < 0.01 and not bad_rows
          and abs(found.get("subtotal", subtotal) - subtotal) < 0.01)
    detail = f"Stated total {found['total']:,.2f}; calculated {computed:,.2f}; rows with qty x price errors: {bad_rows}."
    return ("MATCH" if ok else "MISMATCH"), detail


def _append(ws, values, header=False):
    ws.append(values)
    for cell, value in zip(ws[ws.max_row], values):
        if isinstance(value, str):
            cell.data_type = "s"  # block formula injection from document text
        elif isinstance(value, float):
            cell.number_format = "#,##0.00"
        cell.alignment = Alignment(vertical="top")
        if header:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")


def _clean(s):
    return re.sub(r"[\x00-\x08\x0b-\x1f]", "", str(s or ""))


def convert(source, target, is_image=False, max_pages=10):
    lines, tables, pages, ocr_pages = read_image(source) if is_image else read_pdf(source, max_pages)
    lines = [(p, _clean(l)) for p, l in lines]
    if not lines:
        raise ConversionError("No readable text was found. Please send a clearer file.")
    wb = Workbook()
    wb.remove(wb.active)
    if tables:
        ws = wb.create_sheet("Tables")
        for page, table in tables:
            _append(ws, [f"Page {page}"])
            for i, row in enumerate(table):
                cells = [_clean(c) for c in row]
                _append(ws, cells if i == 0 else [to_value(c) for c in cells], header=i == 0)
            ws.append([])
    ws = wb.create_sheet("All_Text")
    _append(ws, ["Page", "Description", "Numbers"], header=True)
    for page, line in lines:
        _append(ws, [page] + split_line(line))
    status, detail = check_totals(lines)
    ws = wb.create_sheet("Check")
    _append(ws, ["Total check", status], header=True)
    _append(ws, ["Details", detail])
    if ocr_pages:
        _append(ws, ["OCR pages", ", ".join(map(str, ocr_pages)) + " (please verify against the original)"])
    for sheet in wb:
        for col in sheet.columns:
            width = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(max(width + 2, 12), 60)
        sheet.freeze_panes = "A2"
    wb.save(target)
    return {"pages": pages, "lines": len(lines), "status": status, "ocr": bool(ocr_pages)}
