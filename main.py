"""Command-line interface.

Examples:
  python main.py invoice.pdf -o invoice.xlsx
  python main.py scan.pdf -o scan.xlsx --mode ocr --lang eng+urd
"""
import argparse
import sys

from converter.engine import ConversionCancelled, ExtractOptions, PdfPasswordError
from converter.pipeline import convert
from converter.photo import QualityError
from converter.setup_check import normalize_folder


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description="Convert PDF tables to a verified Excel workbook.")
    p.add_argument("pdf", nargs="?", help="input PDF")
    p.add_argument("--check", action="store_true", help="verify the installation and exit")
    p.add_argument("-o", "--output", help="output .xlsx (default: next to the PDF)")
    p.add_argument("--mode", choices=["auto", "text", "ocr"], default="auto")
    p.add_argument("--lang", default="eng", help="Tesseract languages, e.g. eng+urd")
    p.add_argument("--dpi", type=int, default=300)
    p.add_argument("--conf", type=float, default=70.0, help="OCR confidence threshold")
    p.add_argument("--no-double-read", action="store_true", help="skip second OCR pass")
    p.add_argument("--no-number-convert", action="store_true", help="keep all cells as text")
    p.add_argument("--no-photo", action="store_true", help="skip perspective/shadow correction")
    p.add_argument("--force-low-quality", action="store_true",
                   help="write output even if the quality gate fails (not recommended)")
    p.add_argument("--merge-pages", action="store_true", help="one 'All Data' sheet for all pages")
    p.add_argument("--csv", action="store_true", help="also write a .csv next to the .xlsx")
    p.add_argument("--password", help="password for an encrypted PDF")
    p.add_argument("--poppler", help="path to poppler bin folder (Windows)")
    p.add_argument("--tesseract", help="full path to tesseract executable (Windows)")
    a = p.parse_args(argv)

    if a.check:
        from converter.setup_check import format_report, run_all
        checks = run_all(a.tesseract, normalize_folder(a.poppler), a.lang)
        print(format_report(checks))
        return 0 if all(c.ok for c in checks) else 1
    if not a.pdf:
        p.error("the following arguments are required: pdf (or use --check)")

    out = a.output or a.pdf.rsplit(".", 1)[0] + "_converted.xlsx"
    opts = ExtractOptions(
        mode=a.mode, ocr_lang=a.lang, ocr_dpi=a.dpi, conf_threshold=a.conf,
        poppler_path=normalize_folder(a.poppler), tesseract_cmd=a.tesseract,
        double_read=not a.no_double_read, convert_numbers=not a.no_number_convert,
        photo_mode="off" if a.no_photo else "auto",
        force_low_quality=a.force_low_quality,
        merge_pages=a.merge_pages, export_csv=a.csv, password=a.password,
    )
    try:
        report = convert(a.pdf, out, opts, progress=lambda i, n, msg: print(msg))
    except ConversionCancelled:
        print("\nConversion cancelled.")
        return 130
    except PdfPasswordError as exc:
        print(f"\n{exc} Use --password.")
        return 2
    except QualityError as exc:
        print("\nConversion refused: the input quality is too low.")
        for reason in exc.reasons:
            print(f"  - {reason}")
        print("Retake the photo or scan (flat, straight, even light, 300 DPI), or use --force-low-quality.")
        return 2
    except FileNotFoundError as exc:
        print(f"\nFile not found: {exc.filename or exc}")
        return 2
    except PermissionError:
        print(f"\nCannot save '{out}'. Close the file in Excel and try again.")
        return 2
    except Exception as exc:
        try:
            import pytesseract
            if isinstance(exc, pytesseract.TesseractNotFoundError):
                print("\nTesseract OCR was not found. Install it or pass --tesseract <path>.")
                return 2
        except ImportError:
            pass
        print(f"\nConversion failed: {exc}")
        return 1
    m = report.metrics
    print(f"\nOutput: {report.output_path}")
    print(f"Pages: {m.pages} (text {m.text_pages}, scanned {m.ocr_pages})")
    if m.text_coverage is not None:
        print(f"Text preservation: {m.text_coverage:.2%}")
    if m.ocr_mean_confidence is not None:
        print(f"Mean OCR confidence: {m.ocr_mean_confidence:.1f}%")
    print(f"Cells flagged for review: {m.flagged_cells}")
    print(f"Errors: {m.errors}  Warnings: {m.warnings}  Verified: {report.verified}")
    return 0 if report.ok else 1


if __name__ == "__main__":
    sys.exit(main())
