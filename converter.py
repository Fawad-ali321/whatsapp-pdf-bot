"""PDF / photo / scanned / handwritten -> Excel.

- Digital PDFs: extracted directly with pdfplumber (fast & free).
- Scanned PDFs, mobile photos & handwriting:
  * If GEMINI_API_KEY is configured, uses Gemini Vision API for high-accuracy
    extraction of tables, mobile photos, skewed scans, and handwriting (English,
    Urdu, mixed bills/ledgers), with automatic fallback to local RapidOCR.
  * Without GEMINI_API_KEY (or on API failure), uses enhanced local RapidOCR
    with EXIF fix, auto-rotation, tall-receipt tiling, contrast/sharpen
    preprocessing, and column-gap table reconstruction.
- Nothing is silently dropped: every extracted line goes to All_Text.
"""
import base64
import io
import json
import logging
import os
import re
from contextlib import closing

import pdfplumber
import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

log = logging.getLogger("sheetwala.converter")

NUM = r"\d+(?:,\d{2,3})*(?:\.\d+)?"
CUR = r"(?:Rs\.?|PKR|USD|EUR|GBP|AED|SAR|INR|\$|£|€)"
NUM_CELL = re.compile(rf"^(\()?(-)?(?:{CUR}\s*)?({NUM})(?:\s*/-)?(\))?$", re.I)

UNITS = (
    r"(?:kgs?|gms?|g|ltrs?|ltr|l|ml|pcs?|boxes|box|dozen|dz|pkts?|packs?|bags?|"
    r"mtrs?|mtr|m|ft|sets?|units?|nos?|no|cartons?|ctns?|ctn|btls?|tin|pairs?|prs)"
)
ITEM = re.compile(
    rf"^(.+?)\s+(\d+(?:\.\d+)?)(?:\s+{UNITS}\.?)?\s+"
    rf"(?:{CUR}\s*)?(-?{NUM})(?:\s*/-)?\s+"
    rf"(?:{CUR}\s*)?(-?{NUM})(?:\s*/-)?$",
    re.I,
)
SKIP_ITEM_PREFIX = re.compile(
    r"^(?:invoice|inv|date|bill|receipt|phone|tel|mob|mobile|cnic|ntn|strn|"
    r"ref|order|po|account|acc|sr\.?|page|id|no\.?)\b",
    re.I,
)

MONEY = rf"\s*:?\s*(?:{CUR}\s*)?(-?{NUM})(?:\s*/-)?$"
TOTALS = {
    "subtotal": re.compile(r"^sub[\s-]*total(?:\s*\([^)]*\))?" + MONEY, re.I),
    "tax": re.compile(
        r"^(?:sales\s+)?(?:tax|gst|vat)(?:\s*\(?\d+(?:\.\d+)?\s*%\)?)?(?:\s*\([^)]*\))?" + MONEY, re.I
    ),
    "shipping": re.compile(
        r"^(?:shipping|delivery|freight|service\s+charges?|carriage)(?:\s+charges?)?" + MONEY, re.I
    ),
    "discount": re.compile(r"^(?:less\s*:?\s*)?discount(?:\s*\(?\d+(?:\.\d+)?\s*%\)?)?" + MONEY, re.I),
    "total": re.compile(
        r"^(?:grand\s+|net\s+|invoice\s+|bill\s+|total\s+)?(?:total|balance\s+due|amount\s+payable|net\s+payable|total\s+payable)"
        r"(?:\s+amount)?(?:\s*\([^)]*\))?" + MONEY,
        re.I,
    ),
}

GEMINI_PROMPT = """You are an expert invoice, receipt, ledger, and table OCR engine.
Extract ALL content from the attached page image(s). Handle:
- Printed PDFs & scans
- Mobile camera photos (skewed, shadowed, blurry, tall receipts)
- Handwritten bills, registers, notes, and ledgers (English, Urdu, Roman Urdu, mixed)

Return ONLY valid JSON matching this exact schema:
{
  "document_type": "invoice | receipt | table | ledger | handwritten_note | other",
  "is_handwritten": false,
  "headers": ["Column1", "Column2"],
  "rows": [["val1", "val2"]],
  "summary": {
    "subtotal": null,
    "tax": null,
    "shipping": null,
    "discount": null,
    "total": null
  },
  "raw_lines": ["every readable line in reading order"],
  "notes": "mention any unclear, faded, crossed-out, or guessed text (empty string if clean)"
}

Rules:
1. NEVER invent or guess unreadable numbers. Use "[unclear]" for illegible text and note it in "notes".
2. Keep exact IDs, phone numbers, invoice numbers, dates, and codes with leading zeros as strings.
3. For numeric prices, quantities, and totals in "rows" and "summary", output plain JSON numbers (e.g. 1200.5) when clearly readable.
4. Put every item/row in "rows" aligned cleanly to "headers" (if there are line items, prefer headers like ["Description", "Qty", "Rate", "Amount"] or match the document's exact headers).
5. Do NOT drop any line: include headers, metadata, items, and totals inside "raw_lines".
6. For handwritten Urdu/English mixed documents, preserve names/items accurately (transliterate only if unreadable, otherwise keep original script).
"""


class ConversionError(Exception):
    """Message is safe to show to the customer."""


def to_value(text):
    """Number only when it is certainly safe; IDs, codes and leading zeros stay text."""
    if isinstance(text, (int, float)) and not isinstance(text, bool):
        return text
    s = str(text or "").strip()
    if not s:
        return ""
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


def _local_ocr_enabled():
    return os.environ.get("DISABLE_LOCAL_OCR", "false").strip().lower() not in ("1", "true", "yes", "on")


def _ocr(img):
    global _engine
    if not _local_ocr_enabled():
        raise ConversionError("AI OCR is temporarily busy. Please try again in a minute.")
    try:
        import numpy as np
        if _engine is None:
            from rapidocr_onnxruntime import RapidOCR
            # Single thread avoids OpenMP/onnxruntime deadlock & RAM spikes on small cloud containers.
            try:
                _engine = RapidOCR(intra_op_num_threads=1, inter_op_num_threads=1)
            except TypeError:
                _engine = RapidOCR()
    except ImportError:
        raise ConversionError("AI OCR is temporarily busy (local OCR not installed). Please try again in a minute.")
    result, _ = _engine(np.array(img.convert("RGB")))
    return [r for r in (result or []) if float(r[2]) >= 0.45]


def _unglue(line):
    """OCR sometimes joins neighbouring columns: 'pens8 120.00960.00'."""
    line = re.sub(r"(\.\d{2})(?=-?\d[\d,]*\.\d{2}\b)", r"\1 ", line)
    return re.sub(r"(?<=[A-Za-z])(?=\d+(?:\.\d+)?\s+\d[\d,]*(?:\.\d{2})?\b)", " ", line)


def _group_rows(result):
    words = sorted(
        (
            sum(p[1] for p in b) / 4,
            min(p[0] for p in b),
            max(p[0] for p in b),
            max(p[1] for p in b) - min(p[1] for p in b),
            t.strip(),
        )
        for b, t, _ in result
        if t and t.strip()
    )
    rows = []
    for cy, x1, x2, h, t in words:
        if rows and abs(rows[-1][0] - cy) < max(h, rows[-1][2]) * 0.6:
            rows[-1][1].append((x1, x2, t))
        else:
            rows.append([cy, [(x1, x2, t)], h])
    return rows


def _lines_from_rows(rows):
    return [_unglue(" ".join(t for _, _, t in sorted(parts, key=lambda p: p[0]))) for _, parts, _ in rows]


def _table_from_rows(rows):
    """Reconstruct simple column-aligned table rows from OCR bounding boxes."""
    parsed = []
    for _, parts, h in rows:
        parts = sorted(parts, key=lambda p: p[0])
        if len(parts) < 2:
            continue
        cells = [parts[0][2]]
        prev_x2 = parts[0][1]
        gap_threshold = max(h * 1.1, 18)
        for x1, x2, t in parts[1:]:
            if x1 - prev_x2 > gap_threshold:
                cells.append(t)
            else:
                cells[-1] = f"{cells[-1]} {t}"
            prev_x2 = max(prev_x2, x2)
        if len(cells) >= 2:
            parsed.append(cells)
    if len(parsed) < 2:
        return []
    max_cols = max(len(r) for r in parsed)
    if max_cols < 2 or max_cols > 12:
        return []
    # Keep rows padded to uniform column width for cleaner Excel layout
    return [r + [""] * (max_cols - len(r)) for r in parsed]


def _score(lines):
    return sum(bool(re.match(r"[A-Za-z]", l)) + 2 * bool(re.search(r"\d(?:/-)?$", l)) for l in lines)


def _prepare_rgb(img):
    """Safely convert any image (including RGBA/palette PNG) to upright RGB."""
    from PIL import Image, ImageOps
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        rgba = img.convert("RGBA")
        bg.paste(rgba, mask=rgba.split()[-1])
        return bg
    return img.convert("RGB")


def _enhance_for_ocr(img):
    """Boost contrast and sharpness slightly for shadowed/blurry mobile photos."""
    from PIL import ImageFilter, ImageOps
    enhanced = ImageOps.autocontrast(img, cutoff=1)
    return enhanced.filter(ImageFilter.UnsharpMask(radius=1.2, percent=120, threshold=3))


def _resize_for_ocr(img, max_side=1800):
    from PIL import Image
    w, h = img.size
    if max(w, h) <= max_side:
        return img
    scale = max_side / max(w, h)
    return img.resize((max(1, int(w * scale)), max(1, int(h * scale))), Image.Resampling.LANCZOS)


def _ocr_single(img):
    result = _ocr(img)
    tall = sum(
        (max(p[1] for p in b) - min(p[1] for p in b)) > 1.5 * (max(p[0] for p in b) - min(p[0] for p in b))
        for b, _, _ in result
    )
    if tall >= 3 and tall > len(result) / 2:
        best_rows = max(
            (_group_rows(_ocr(img.rotate(a, expand=True))) for a in (90, -90)),
            key=lambda r: _score(_lines_from_rows(r)),
        )
        return best_rows
    rows = _group_rows(result)
    lines = _lines_from_rows(rows)
    if len(lines) >= 4 and _score(lines) < len(lines) * 0.5:
        rot_rows = _group_rows(_ocr(img.rotate(180, expand=True)))
        if _score(_lines_from_rows(rot_rows)) > _score(lines):
            return rot_rows
    return rows


def ocr_page_data(img):
    """OCR with auto-rotation, tall-receipt tiling, and simple table reconstruction."""
    from PIL import Image
    max_side = int(os.environ.get("LOCAL_OCR_MAX_SIDE", "1280"))
    w, h = img.size
    # Tall receipts (e.g. 1000x4000): avoid squashing width to ~350px by tiling vertically.
    if h > w * 2.2 and h > max_side:
        target_w = min(w, 1100)
        if w != target_w:
            new_h = int(h * (target_w / w))
            img = img.resize((target_w, new_h), Image.Resampling.LANCZOS)
            w, h = img.size
        chunk_h, overlap = max_side, 160
        all_lines, all_rows = [], []
        y = 0
        while y < h:
            bottom = min(y + chunk_h, h)
            crop = _enhance_for_ocr(img.crop((0, y, w, bottom)))
            rows = _ocr_single(crop)
            for row in rows:
                line = _unglue(" ".join(t for _, _, t in sorted(row[1], key=lambda p: p[0])))
                # Deduplicate lines captured inside the vertical overlap zone
                if line and (not all_lines or line not in all_lines[-6:]):
                    all_lines.append(line)
                    all_rows.append(row)
            if bottom >= h:
                break
            y = bottom - overlap
        return all_lines, _table_from_rows(all_rows)

    work = _enhance_for_ocr(_resize_for_ocr(img, max_side=max_side))
    rows = _ocr_single(work)
    return _lines_from_rows(rows), _table_from_rows(rows)


def ocr_lines(img):
    """OCR returning text lines (kept for compatibility)."""
    lines, _ = ocr_page_data(img)
    return lines


def _gemini_config():
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    model = os.environ.get("GEMINI_MODEL", "gemini-flash-latest").strip() or "gemini-flash-latest"
    mode = os.environ.get("GEMINI_MODE", "auto").strip().lower() or "auto"
    return key, model, mode


def _encode_jpeg_b64(img, max_side=1800):
    resized = _resize_for_ocr(img, max_side=max_side)
    buf = io.BytesIO()
    resized.save(buf, format="JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _parse_json_response(raw_text):
    text = (raw_text or "").strip()
    if text.startswith("```"):
        text = re.sub(r"^```(?:json)?\s*", "", text)
        text = re.sub(r"\s*```$", "", text)
    return json.loads(text)


def _call_gemini_batch(images, key, model):
    parts = [{"text": GEMINI_PROMPT}]
    for img in images:
        parts.append({"inlineData": {"mimeType": "image/jpeg", "data": _encode_jpeg_b64(img)}})
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    resp = requests.post(
        url,
        headers={"x-goog-api-key": key, "Content-Type": "application/json"},
        json={
            "contents": [{"parts": parts}],
            "generationConfig": {
                "responseMimeType": "application/json",
                "temperature": 0.1,
            },
        },
        timeout=90,
    )
    if resp.status_code >= 400:
        raise RuntimeError(f"Gemini HTTP {resp.status_code}: {resp.text[:300]}")
    data = resp.json()
    candidates = data.get("candidates") or []
    if not candidates:
        raise ValueError("Gemini returned no candidates")
    text_parts = candidates[0].get("content", {}).get("parts", [])
    if not text_parts:
        raise ValueError("Gemini returned empty content")
    return _parse_json_response(text_parts[0].get("text", ""))


def _extract_with_gemini(page_images, key, model):
    """Process page PIL images via Gemini Vision in batches of 4. Returns structured dict."""
    combined = {
        "headers": [],
        "rows": [],
        "summary": {},
        "raw_lines": [],
        "notes": [],
        "handwritten": False,
        "document_type": "other",
    }
    batch_size = 4
    for start in range(0, len(page_images), batch_size):
        batch = page_images[start:start + batch_size]
        page_no = start + 1
        res = _call_gemini_batch(batch, key, model)
        if not isinstance(res, dict):
            continue
        if res.get("is_handwritten"):
            combined["handwritten"] = True
        if res.get("document_type") and combined["document_type"] == "other":
            combined["document_type"] = str(res["document_type"])
        headers = res.get("headers") or []
        rows = res.get("rows") or []
        if headers and not combined["headers"]:
            combined["headers"] = [_clean(h) for h in headers]
        if isinstance(rows, list):
            for r in rows:
                if isinstance(r, list):
                    combined["rows"].append([
                        c if (isinstance(c, (int, float)) and not isinstance(c, bool)) else to_value(_clean(c))
                        for c in r
                    ])
        summary = res.get("summary")
        if isinstance(summary, dict):
            for k in ("subtotal", "tax", "shipping", "discount", "total"):
                v = summary.get(k)
                if v is not None and v != "":
                    val = _to_float_or_none(v)
                    if val is not None:
                        combined["summary"][k] = val
        raw = res.get("raw_lines") or []
        if isinstance(raw, list):
            for line in raw:
                cleaned = _clean(line).strip()
                if cleaned:
                    combined["raw_lines"].append((page_no, cleaned))
        note = _clean(res.get("notes") or "").strip()
        if note:
            combined["notes"].append(f"Page {page_no}+: {note}")
    if not combined["raw_lines"] and not combined["rows"]:
        raise ValueError("Gemini returned no extracted text or rows")
    return combined


def _to_float_or_none(val):
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    parsed = to_value(val)
    if isinstance(parsed, (int, float)):
        return float(parsed)
    return None


def count_pages(source, is_image=False):
    """Fast page count for per-page credit billing (1 for images, page count for PDFs)."""
    if is_image:
        return 1
    try:
        with pdfplumber.open(source) as pdf:
            return len(pdf.pages)
    except Exception:
        raise ConversionError("This PDF could not be opened. It may be damaged or password protected.")


def _render_pdf_page(doc, page_index):
    p = doc[page_index]
    scale = min(2.5, 1800 / max(p.get_size()))
    return _prepare_rgb(p.render(scale=scale).to_pil())


def read_pdf(path, max_pages):
    import pypdfium2 as pdfium
    try:
        pdf = pdfplumber.open(path)
        count = len(pdf.pages)
    except Exception:
        raise ConversionError("This PDF could not be opened. It may be damaged or password protected.")

    key, model, mode = _gemini_config()
    lines, tables, ocr_pages = [], [], []
    scanned_images = []  # (page_no, pil_image)
    handwritten = False
    gemini_used = False
    ai_notes = []
    ai_summary = {}

    with pdf:
        if count > max_pages:
            raise ConversionError(f"This PDF has {count} pages. The limit is {max_pages} pages per file.")
        doc = None
        try:
            for no, page in enumerate(pdf.pages, 1):
                if mode == "always" and key:
                    if doc is None:
                        doc = pdfium.PdfDocument(path)
                    scanned_images.append((no, _render_pdf_page(doc, no - 1)))
                    ocr_pages.append(no)
                    continue
                text = (page.extract_text() or "").strip()
                if text:
                    lines += [(no, l.strip()) for l in text.splitlines() if l.strip()]
                    tables += [(no, t) for t in page.extract_tables() if t]
                else:
                    if doc is None:
                        doc = pdfium.PdfDocument(path)
                    scanned_images.append((no, _render_pdf_page(doc, no - 1)))
                    ocr_pages.append(no)
        finally:
            if doc is not None:
                doc.close()

    if scanned_images:
        if key:
            try:
                ai = _extract_with_gemini([img for _, img in scanned_images], key, model)
                gemini_used = True
                handwritten = ai["handwritten"]
                ai_notes = ai["notes"]
                ai_summary = ai["summary"]
                if ai["rows"]:
                    hdr = ai["headers"] or [f"Col {i + 1}" for i in range(max(len(r) for r in ai["rows"]))]
                    tables.append((scanned_images[0][0], [hdr] + ai["rows"]))
                if ai["raw_lines"]:
                    # Re-map batch page_no back to actual PDF page numbers when possible
                    for p_idx, text in ai["raw_lines"]:
                        mapped_no = scanned_images[min(max(p_idx - 1, 0), len(scanned_images) - 1)][0]
                        lines.append((mapped_no, text))
                elif ai["rows"]:
                    for r in ai["rows"]:
                        lines.append((scanned_images[0][0], " ".join(str(c) for c in r if c != "")))
            except Exception as exc:
                print(f"[sheetwala] GEMINI_ERROR pdf: {type(exc).__name__}: {exc}", flush=True)
                log.warning("Gemini Vision failed on PDF; falling back to local RapidOCR: %s", exc)
                if not _local_ocr_enabled():
                    raise ConversionError("AI OCR is temporarily busy. Please resend your file in a minute.")
                for no, img in scanned_images:
                    p_lines, p_table = ocr_page_data(img)
                    lines += [(no, l) for l in p_lines]
                    if p_table:
                        tables.append((no, p_table))
        else:
            for no, img in scanned_images:
                p_lines, p_table = ocr_page_data(img)
                lines += [(no, l) for l in p_lines]
                if p_table:
                    tables.append((no, p_table))

    engine = "gemini" if gemini_used else ("rapidocr" if ocr_pages else "pdf")
    return {
        "lines": lines,
        "tables": tables,
        "pages": count,
        "ocr_pages": ocr_pages,
        "handwritten": handwritten,
        "engine": engine,
        "ai_notes": ai_notes,
        "ai_summary": ai_summary,
    }


def read_image(path):
    from PIL import Image
    try:
        raw = Image.open(path)
        raw.load()
        img = _prepare_rgb(raw)
    except Exception:
        raise ConversionError("This image could not be opened. Please send a clear JPG, PNG, or WEBP photo.")

    key, model, _ = _gemini_config()
    if key:
        try:
            ai = _extract_with_gemini([img], key, model)
            tables = []
            if ai["rows"]:
                hdr = ai["headers"] or [f"Col {i + 1}" for i in range(max(len(r) for r in ai["rows"]))]
                tables.append((1, [hdr] + ai["rows"]))
            lines = ai["raw_lines"] or [(1, " ".join(str(c) for c in r if c != "")) for r in ai["rows"]]
            return {
                "lines": lines,
                "tables": tables,
                "pages": 1,
                "ocr_pages": [1],
                "handwritten": ai["handwritten"],
                "engine": "gemini",
                "ai_notes": ai["notes"],
                "ai_summary": ai["summary"],
            }
        except Exception as exc:
            print(f"[sheetwala] GEMINI_ERROR image: {type(exc).__name__}: {exc}", flush=True)
            log.warning("Gemini Vision failed on image; falling back to local RapidOCR: %s", exc)
            if not _local_ocr_enabled():
                raise ConversionError("AI OCR is temporarily busy. Please resend your photo in a minute.")

    p_lines, p_table = ocr_page_data(img)
    tables = [(1, p_table)] if p_table else []
    return {
        "lines": [(1, l) for l in p_lines],
        "tables": tables,
        "pages": 1,
        "ocr_pages": [1],
        "handwritten": False,
        "engine": "rapidocr",
        "ai_notes": [],
        "ai_summary": {},
    }


def check_totals(lines, summary_override=None, structured_rows=None):
    """Return (status, detail). Never says MATCH without both items and a real total."""
    found = dict(summary_override or {})
    items, bad_rows = [], 0

    for _, line in lines:
        matched_total = False
        for key, rx in TOTALS.items():
            m = rx.match(line)
            if m:
                if key not in found:
                    found[key] = float(m.group(1).replace(",", ""))
                matched_total = True
                break
        if matched_total:
            continue
        m = ITEM.match(line)
        if m:
            desc = m.group(1).strip()
            if SKIP_ITEM_PREFIX.match(desc):
                continue
            qty, unit, amt = (float(g.replace(",", "")) for g in m.groups()[1:])
            items.append(amt)
            bad_rows += abs(qty * unit - amt) > 0.01

    # Also support checking structured table rows when line regex didn't match (e.g. Gemini handwriting)
    if not items and structured_rows:
        for row in structured_rows:
            nums = [float(c) for c in row if isinstance(c, (int, float)) and not isinstance(c, bool)]
            if len(nums) >= 3:
                qty, unit, amt = nums[-3], nums[-2], nums[-1]
                items.append(amt)
                bad_rows += abs(qty * unit - amt) > 0.01

    if not items or "total" not in found:
        return "NOT CHECKED", "No item lines with a matching total were found."

    subtotal = round(sum(items), 2)
    computed = round(
        subtotal
        + found.get("tax", 0)
        + found.get("shipping", 0)
        - abs(found.get("discount", 0)),
        2,
    )
    ok = (
        abs(computed - found["total"]) < 0.01
        and not bad_rows
        and abs(found.get("subtotal", subtotal) - subtotal) < 0.01
    )
    detail = (
        f"Stated total {found['total']:,.2f}; calculated {computed:,.2f}; "
        f"rows with qty x price errors: {bad_rows}."
    )
    return ("MATCH" if ok else "MISMATCH"), detail


def _append(ws, values, header=False):
    ws.append(values)
    for cell, value in zip(ws[ws.max_row], values):
        if isinstance(value, str):
            cell.data_type = "s"  # block formula injection from document / AI text
        elif isinstance(value, float):
            cell.number_format = "#,##0.00"
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        if header:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")


def _clean(s):
    return re.sub(r"[\x00-\x08\x0b-\x1f]", "", str(s if s is not None else ""))


def convert(source, target, is_image=False, max_pages=10):
    data = read_image(source) if is_image else read_pdf(source, max_pages)
    lines = [(p, _clean(l)) for p, l in data["lines"] if _clean(l).strip()]
    tables = data["tables"]
    pages = data["pages"]
    ocr_pages = data["ocr_pages"]
    handwritten = data["handwritten"]
    engine = data["engine"]
    ai_notes = data["ai_notes"]
    ai_summary = data["ai_summary"]

    if not lines and not tables:
        raise ConversionError("No readable text was found. Please send a clearer, brighter photo or PDF.")

    wb = Workbook()
    wb.remove(wb.active)

    structured_rows = []
    if tables:
        ws = wb.create_sheet("Tables")
        for page, table in tables:
            _append(ws, [f"Page {page}"])
            for i, row in enumerate(table):
                cells = [_clean(c) for c in row]
                if i == 0:
                    _append(ws, cells, header=True)
                else:
                    vals = [to_value(c) for c in cells]
                    structured_rows.append(vals)
                    _append(ws, vals, header=False)
            ws.append([])

    # Build All_Text with dynamic column headers so no numeric columns are unheaded
    split_rows = [[page] + split_line(line) for page, line in lines]
    max_cols = max((len(r) for r in split_rows), default=3)
    val_headers = ["Value" if max_cols <= 3 else f"Value {i}" for i in range(1, max(max_cols - 1, 2))]
    all_headers = ["Page", "Description"] + val_headers
    ws = wb.create_sheet("All_Text")
    _append(ws, all_headers, header=True)
    for row in split_rows:
        _append(ws, row)

    status, detail = check_totals(
        lines,
        summary_override=ai_summary or None,
        structured_rows=structured_rows if engine == "gemini" else None,
    )
    ws = wb.create_sheet("Check")
    _append(ws, ["Total check", status], header=True)
    _append(ws, ["Details", detail])
    engine_label = {
        "pdf": "Direct PDF text extraction",
        "rapidocr": "Local OCR (printed text)",
        "gemini": "AI Vision OCR (supports handwriting & mobile photos)",
    }.get(engine, engine)
    _append(ws, ["Engine", engine_label])
    if ocr_pages:
        _append(ws, ["OCR pages", ", ".join(map(str, ocr_pages)) + " (please verify against the original)"])
    if handwritten:
        _append(ws, ["Handwriting", "Detected — please double-check all figures against the original image."])
    if ai_summary:
        for k, v in ai_summary.items():
            _append(ws, [f"Detected {k.title()}", v])
    if ai_notes:
        _append(ws, ["Notes", " | ".join(ai_notes)])

    for sheet in wb:
        for col in sheet.columns:
            width = max((len(str(c.value or "")) for c in col), default=12)
            sheet.column_dimensions[col[0].column_letter].width = min(max(width + 2, 12), 60)
        sheet.freeze_panes = "A2"

    wb.save(target)
    return {
        "pages": pages,
        "lines": len(lines),
        "status": status,
        "ocr": bool(ocr_pages),
        "handwritten": handwritten,
        "engine": engine,
    }
