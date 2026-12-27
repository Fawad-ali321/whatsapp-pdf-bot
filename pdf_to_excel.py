"""Generic PDF -> Excel extraction used by the WhatsApp bot.

Strategy:
  1. Try real tables (pdfplumber) on every page.
  2. If no tables, fall back to line-based rows.
  3. Look for totals (Subtotal / Tax / TOTAL) and verify them,
     the same way the invoice-extractor portfolio sample does.

Returns a dict with rows/pages/note for the reply message.
"""
import os
import re

import pdfplumber
import pandas as pd

SUBTOTAL_RE = re.compile(r"Subtotal:\s*([\d,]+\.\d{2})", re.I)
TAX_RE = re.compile(r"Tax.*?:\s*([\d,]+\.\d{2})", re.I)
TOTAL_RE = re.compile(r"(?:Grand\s+)?Total:\s*([\d,]+\.\d{2})", re.I)
AMOUNT_RE = re.compile(r"([\d,]+\.\d{2})\s*$")


def _num(s):
    return float(s.replace(",", ""))


def extract_tables(pdf_path):
    """Return list of row-dicts from pdfplumber tables."""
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


def extract_lines(pdf_path):
    """Fallback: one row per non-empty text line."""
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        pages = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            for ln in text.splitlines():
                ln = ln.strip()
                if ln:
                    m = AMOUNT_RE.search(ln)
                    rows.append({
                        "page": pno,
                        "line": ln,
                        "amount": m.group(1) if m else "",
                    })
    return rows, pages


def find_totals(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    out = {}
    for key, rx in (("subtotal", SUBTOTAL_RE), ("tax", TAX_RE),
                    ("total", TOTAL_RE)):
        m = rx.search(text)
        if m:
            out[key] = _num(m.group(1))
    return out


def pdf_to_excel(pdf_path, xlsx_path):
    rows, pages = extract_tables(pdf_path)
    method = "tables"
    if not rows:
        rows, pages = extract_lines(pdf_path)
        method = "text lines"

    df = pd.DataFrame(rows)
    totals = find_totals(pdf_path)

    note = f"Extraction: {method}."
    verif_df = None
    if totals.get("total") is not None and "amount" in df.columns:
        nums = pd.to_numeric(
            df["amount"].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        ).fillna(0)
        computed = round(float(nums.sum()) + totals.get("tax", 0), 2)
        stated = totals["total"]
        status = "MATCH" if abs(computed - stated) < 0.01 else "MISMATCH"
        verif_df = pd.DataFrame([{
            "stated_total": stated,
            "computed_total": computed,
            "difference": round(stated - computed, 2),
            "status": status,
        }])
        note += f" Total verification: {status}."

    os.makedirs(os.path.dirname(os.path.abspath(xlsx_path)), exist_ok=True)
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Extracted_Data", index=False)
        if verif_df is not None:
            verif_df.to_excel(writer, sheet_name="Verification", index=False)

    return {"rows": len(df), "pages": pages, "note": note}
