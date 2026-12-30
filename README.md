# PDF2XLSX Pro

Converts PDF tables into an Excel workbook and checks the result. It handles
text-based PDFs and scanned PDFs (Tesseract OCR, English and Urdu).

## What it does

| Input | Route | How accuracy is checked |
|---|---|---|
| Text-based PDF | pdfplumber: ruled tables, plus a column-grid reconstruction of the rest of the page | Every character in the PDF text layer is compared with the workbook. Any missing or invented character is an **ERROR**. |
| Scanned PDF | Render at 300 DPI, two OCR passes, merged; column boundaries from the table's ruling lines | Per-word OCR confidence, plus agreement between the two passes. Doubtful cells are highlighted yellow with a comment. |

Every workbook is also re-opened and each written value is compared with the
extracted value (write verification).

Workbook sheets: `Summary` (metrics), `Page N` (data), `Issues` (every warning and error with its cell address).

## Important: what "100% accuracy" means here

- **Text-based PDFs:** the tool verifies character-for-character preservation against the PDF's own text layer. Coverage is reported (e.g. 100.00%). Errors are reported, not hidden.
- **Scanned PDFs:** no OCR engine can guarantee 100%. The tool does not claim it. It flags every cell it is not confident about, so a person checks only those cells instead of the whole document.
- Numbers are converted to Excel numbers only when the conversion is unambiguous. `00123`, `+91 300`, `5%`, `12,34`, and IDs/account numbers longer than 15 significant digits stay as text so no value is rounded or changed. Both international (`1,234,567.00`) and South Asian (`1,23,456.00`) comma formats are supported.
- Text beginning with `=` is stored as text, never as a formula.

## Installation (Windows)

1. Install Python 3.10+ from python.org (tick "Add to PATH").
2. Install Tesseract OCR (UB Mannheim build): https://github.com/UB-Mannheim/tesseract/wiki
   - For Urdu, select the Urdu language data during install, or copy `urd.traineddata` into `tessdata`.
3. Install Python packages (or just double-click `setup_and_run.bat`, which creates `.venv` and installs once):
   ```
   pip install -r requirements.txt
   ```
4. Poppler is **optional** — PyMuPDF is installed by default and renders PDF pages with no extra tools.
   Tesseract is auto-detected on `PATH` and in standard Windows install folders (`C:\Program Files\Tesseract-OCR\tesseract.exe`), so `main.py --check` and CLI scans work without adding it to `PATH`.

## Usage

```
python main.py statement.pdf -o statement.xlsx
python main.py scan.pdf -o scan.xlsx --mode ocr --lang eng+urd --poppler "C:\poppler\Library\bin" --tesseract "C:\Program Files\Tesseract-OCR\tesseract.exe"
```

Options: `--mode auto|text|ocr`, `--conf 70` (OCR confidence threshold), `--dpi 300`,
`--no-double-read` (faster, less checking), `--no-number-convert` (keep every cell as text).

The exit code is `0` when there are no errors and the file was verified, `1` otherwise.

## Tests

```
python -m unittest discover -s tests -v
```

The tests generate their own PDFs (ruled table, unruled aligned table, multi-page, and an image-only scan) and check values, column alignment, error detection and write verification.

## Known limitations

- OCR can drop spaces inside a value (e.g. `+91 300` read as `+91300`). Such cells are flagged only when the two OCR passes disagree, so review flagged cells and spot-check the rest.
- Pure table-rule fragments (`|`, `_`) in scanned pages are removed and counted in the Issues sheet. Standalone underscores used as blank form fields are removed too, so check forms manually.
- Text that wraps onto a second line inside a table cell may appear as a separate row.
- Column layout follows the page's visual order (left to right). Urdu (right-to-left) text is read in right-to-left word order inside each cell when `urd` is included in `--lang`.
- Scanned pages should be at least 200 DPI and reasonably straight; heavily skewed or low-quality scans reduce accuracy and will show up as more flagged cells.
- Desktop interfaces: `gui.py` (simple) and `pro_gui.py` (professional). The engine is separate from the CLI, so a GUI can be added on top of `converter.pipeline.convert()`.

## Desktop interface (recommended for everyday use)

**Windows:** double-click `setup_and_run.bat`. On first run it creates a local `.venv` and installs the required packages; subsequent launches start offline immediately without re-running `pip` (pass `--reinstall` to refresh packages). It opens `pro_gui.py` (the simpler `gui.py` still works via `python gui.py`).

The `pro_gui.py` window has five sections in the sidebar:

1. **Convert:** choose a PDF/image (or add multiple files/a folder for **Batch mode**) and click *Convert to Excel*. Existing output files prompt before overwriting.
2. **Preview:** inspect the converted rows with `REVIEW` highlighting and horizontal/vertical scrollbars.
3. **Settings:** PDF mode (leave it on *Automatic*), OCR language, scan quality (DPI), review threshold, photo correction, merge pages, CSV export, and Tesseract path.
4. **History:** recent conversions stored locally in `~/.pdf2xlsx_history.json`.
5. **Activity log:** full progress and technical details of the last run.

Tesseract is detected automatically (only needed for scanned PDFs and photos). Poppler is not needed when PyMuPDF is installed. Settings are remembered in `~/.pdf2xlsx_pro.json`.

GUI tests (need a display; on a server use `xvfb-run`):
```
python -m unittest discover -s tests -v
```

## Scanned tables and images (how it works now)

- **PNG, JPG, TIFF and BMP scans can be converted directly.** No need to make a PDF first.
- **Ruled tables** (tables with grid lines) are detected from the pixels. Each cell is read
  separately, so columns stay aligned. Dark header bands are handled, and text above or below the
  table (title, totals line) is kept.
- **Small scans are upscaled** before OCR, because low resolution is a common cause of misreads.
- **Invoice math check:** when a table has Qty, Unit Price and Total columns, each row is checked
  (Qty × Unit Price must equal Total). A sum of the totals is reported so it can be compared with the
  document's grand total. If a value like `310,00` is read where `310.00` is the only value that
  fits the math, the tool warns and suggests the correction. **It never changes the value silently.**

### What to check after conversion
- Yellow cells: low confidence or the two OCR passes disagree.
- WARNING rows in the Issues sheet: math mismatches and decimal-comma suggestions.
- The INFO line with the sum of line totals: compare it with the document's grand total.

## Phone photos and the quality gate

Photos taken with a phone are accepted (PNG, JPG, TIFF, BMP). Before OCR, every page goes through:

1. **Page detection:** the paper's four corners are found.
2. **Perspective correction:** a page photographed at an angle is straightened. Flatbed scans, where the page fills the whole image, are left alone.
3. **Shadow and glare removal:** applied to every camera photo, and to scans only when the background is visibly uneven.
4. **Quality gate:** the image is measured for sharpness, contrast and resolution. If it is too poor to read reliably, **conversion is refused** and no Excel file is written. The message gives the exact reason. After OCR, a very low confidence also refuses the output.

Results:
- `PASS`: converted normally.
- `WARN`: converted, but check the yellow cells carefully (for example, a slightly soft photo).
- `FAIL`: refused. Retake the photo, or use `--force-low-quality` (CLI) or the **Allow low-quality input** checkbox (GUI), which is not recommended.

### Tips for the best result (tell your client these)
- Place the page on a dark, flat surface, and fill most of the frame.
- Keep the phone parallel to the page. Use the camera's grid lines.
- Use even daylight or a lamp on both sides. Avoid direct flash and strong shadows.
- Keep the camera steady, or use the timer. Blur is the most common reason for refusal.
- Use the highest resolution setting on the phone.

Options: `--no-photo` turns correction off. Handwriting is not supported.


## Accuracy testing (evaluation harness)

All test data is dummy, generated by code. Nothing real is used.

```
python eval/generate_cases.py        # writes dummy PDFs, scans, photos and exact truth
python eval/evaluate.py              # measures accuracy against the truth
python eval/evaluate.py --only synth_statement   # a subset
python eval/make_truth.py verified.xlsx --source file.pdf --name case1   # truth from a verified Excel
```

Baseline v4 (eval/baseline_v4_report.json): overall value recall 98.5% over 1365 values.
History: v1 77.5%, v2 93.7% (column voting), v3 97.6% (Hough deskew, paper-relative line threshold),
v4 98.5% (safe OCR text fixes, second read of empty numeric cells, stricter enlarged-reading choice).
- Ruled tables: 91-100% (digital, scan, photo).
- Dark-header tables: 98-100% (digital, scan, photo).
- Borderless tables: 90-100% (digital, scan, photo). Column voting fixed merged columns.

Known weak spots, in priority order:
1. Property register, borderless scan: text recall about 86% (OCR misreads such as "Anmed" and split header words).
2. Handwriting: not supported.

## Professional interface

`python pro_gui.py` (also started by `setup_and_run.bat`): Convert, Preview, Settings, History and Activity log pages, with a dark mode switch. The simpler `gui.py` still works.

## Client-work options
CLI: `--merge-pages` (one `All Data` sheet with a `Source Page` column), `--csv` (also write CSV), `--password PW` (encrypted PDFs).
GUI: the same options are on the Settings page (password is never saved). **Cancel** stops a running conversion after the current step.
**Batch mode** (Convert page of `pro_gui.py`): add files or a folder; a summary lists succeeded, flagged and failed files.

## Client Confidentiality & Offline Workflow
All processing runs on your PC; nothing is uploaded. Outputs are written next to the source files, and file paths are kept in
`~/.pdf2xlsx_history.json`. Delete client files and that history when a job ends, and use dummy data in demo recordings.

Test and evaluation dependencies: `pip install -r requirements-dev.txt`.
