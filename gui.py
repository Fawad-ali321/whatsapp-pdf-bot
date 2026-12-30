"""
PDF to Excel Pro - desktop interface (CustomTkinter).

Run:  python gui.py
The conversion runs in a background thread so the window never freezes.
"""
from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox

import customtkinter as ctk

from converter.engine import ConversionCancelled, ExtractOptions, PdfPasswordError
from converter.pipeline import convert
from converter.photo import QualityError
from converter.setup_check import (
    find_tesseract, format_report, run_all,
)

APP_TITLE = "PDF to Excel Pro"
SETTINGS_FILE = Path.home() / ".pdf2xlsx_pro.json"

MODE_CHOICES = {
    "Automatic (recommended)": "auto",
    "Text-based PDF only": "text",
    "Scanned PDF (OCR)": "ocr",
}
LANG_CHOICES = {
    "English": "eng",
    "English + Urdu": "eng+urd",
    "Urdu": "urd",
}
DPI_CHOICES = ["200", "300", "400"]

# --------------------------------------------------------------------------- #
# Helpers (pure functions, unit-tested in tests/test_gui.py)
# --------------------------------------------------------------------------- #
def default_output_path(pdf_path: str) -> str:
    base, _ = os.path.splitext(pdf_path)
    return base + "_converted.xlsx"


def validate_inputs(pdf: str, out: str, mode: str, tesseract: str | None) -> list[str]:
    errors = []
    if not pdf:
        errors.append("Please choose a PDF file.")
    elif not os.path.isfile(pdf):
        errors.append("The selected PDF file was not found.")
    elif not pdf.lower().endswith((".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp")):
        errors.append("The input must be a PDF or a scanned image (PNG, JPG, TIFF, BMP).")
    if not out:
        errors.append("Please choose where to save the Excel file.")
    elif not out.lower().endswith(".xlsx"):
        errors.append("The output file name must end with .xlsx.")
    elif not os.path.isdir(os.path.dirname(os.path.abspath(out))):
        errors.append("The output folder does not exist.")
    if tesseract and not os.path.isfile(tesseract):
        errors.append("The Tesseract path does not point to an existing file.")
    if mode == "ocr" and not (tesseract or find_tesseract()):
        errors.append("Scanned PDFs need Tesseract OCR. Install it or set its path in OCR tools.")
    return errors


def build_options(mode: str, lang: str, dpi: int, conf: float, double_read: bool,
                  convert_numbers: bool, tesseract: str | None,
                  allow_low_quality: bool = False, photo_correction: bool = True) -> ExtractOptions:
    return ExtractOptions(
        mode=mode,
        ocr_lang=lang,
        ocr_dpi=dpi,
        conf_threshold=conf,
        tesseract_cmd=tesseract or None,
        double_read=double_read,
        convert_numbers=convert_numbers,
        photo_mode="auto" if photo_correction else "off",
        force_low_quality=allow_low_quality,
    )


def friendly_error(exc: BaseException, log_hint: str = "in the log below") -> str:
    if isinstance(exc, PdfPasswordError):
        return str(exc)
    if isinstance(exc, QualityError):
        return ("The photo or scan is too unclear to convert reliably:\n- "
                + "\n- ".join(exc.reasons)
                + "\n\nRetake it (flat, straight, even light), or tick "
                  "'Allow low-quality input' to convert anyway.")
    try:
        import pytesseract
        if isinstance(exc, pytesseract.TesseractNotFoundError):
            return ("Tesseract OCR was not found. Set its path in the OCR tools section, "
                    "then click 'Check setup' to confirm it works.")
    except ImportError:
        pass
    try:
        from pdf2image.exceptions import PDFInfoNotInstalledError
        if isinstance(exc, PDFInfoNotInstalledError):
            return ("A PDF page renderer is missing. Click 'Check setup' to see what to install.")
    except ImportError:
        pass
    if isinstance(exc, FileNotFoundError):
        return f"File not found: {exc.filename or exc}"
    if isinstance(exc, PermissionError):
        return ("The Excel file could not be saved. It may be open in Excel. "
                "Close it and try again.")
    if isinstance(exc, RuntimeError) and "language data missing" in str(exc):
        return str(exc)
    return ("The conversion could not be completed. The PDF may be damaged or "
            f"password protected. Technical details are {log_hint}.")


def open_path(path: str) -> None:
    if sys.platform == "win32":
        os.startfile(path)  # noqa: S606 - user-chosen local file
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def load_settings() -> dict:
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_settings(data: dict) -> None:
    try:
        SETTINGS_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")
    except OSError:
        pass  # settings are a convenience; never block the user


def run_conversion(pdf: str, out: str, opts: ExtractOptions, events: queue.Queue) -> None:
    try:
        report = convert(pdf, out, opts,
                         progress=lambda i, n, msg: events.put(("progress", i, n, msg)))
        events.put(("done", report))
    except ConversionCancelled:
        events.put(("cancelled",))
    except Exception as exc:  # reported to the user in the UI
        events.put(("error", exc, traceback.format_exc()))


# --------------------------------------------------------------------------- #
# Interface
# --------------------------------------------------------------------------- #
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")
        self.title(APP_TITLE)
        self.geometry("940x800")
        self.minsize(780, 620)

        self.settings = load_settings()
        self.events: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.last_output: str | None = None
        self.cancel_event = threading.Event()

        self._create_variables()
        self._build_layout()
        self._apply_settings()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll_events)

    # ----- state ----------------------------------------------------------- #
    def _create_variables(self):
        self.pdf_var = ctk.StringVar()
        self.out_var = ctk.StringVar()
        self.mode_var = ctk.StringVar(value=list(MODE_CHOICES)[0])
        self.lang_var = ctk.StringVar(value=list(LANG_CHOICES)[0])
        self.dpi_var = ctk.StringVar(value=DPI_CHOICES[1])
        self.conf_var = ctk.DoubleVar(value=70.0)
        self.double_var = ctk.BooleanVar(value=True)
        self.numbers_var = ctk.BooleanVar(value=True)
        self.photo_var = ctk.BooleanVar(value=True)
        self.lowq_var = ctk.BooleanVar(value=False)
        self.merge_var = ctk.BooleanVar(value=False)
        self.csv_var = ctk.BooleanVar(value=False)
        self.password_var = ctk.StringVar()   # never saved to disk
        self.tess_var = ctk.StringVar()

    def _apply_settings(self):
        s = self.settings
        for key, var, allowed in (("mode", self.mode_var, MODE_CHOICES),
                                  ("lang", self.lang_var, LANG_CHOICES),
                                  ("dpi", self.dpi_var, DPI_CHOICES)):
            if isinstance(s.get(key), str) and s[key] in allowed:
                var.set(s[key])
        try:
            conf = float(s.get("conf", 70.0))
        except (TypeError, ValueError):
            conf = 70.0
        if conf != conf:  # NaN
            conf = 70.0
        self.conf_var.set(min(95.0, max(40.0, conf)))
        self.merge_var.set(bool(s.get("merge", False)))
        self.csv_var.set(bool(s.get("csv", False)))
        self.double_var.set(bool(s.get("double", True)))
        self.numbers_var.set(bool(s.get("numbers", True)))
        self.photo_var.set(bool(s.get("photo", True)))
        self.lowq_var.set(bool(s.get("lowq", False)))
        tess = s.get("tesseract")
        self.tess_var.set((tess if isinstance(tess, str) else "") or find_tesseract() or "")
        self._on_conf_change(self.conf_var.get())
        self._refresh_tool_status()

    # ----- layout ---------------------------------------------------------- #
    def _build_layout(self):
        self.scroll = ctk.CTkScrollableFrame(self, corner_radius=0)
        self.scroll.pack(fill="both", expand=True)
        self.scroll.grid_columnconfigure(0, weight=1)

        header = ctk.CTkFrame(self.scroll, corner_radius=12)
        header.grid(row=0, column=0, sticky="ew", padx=18, pady=(14, 12))
        ctk.CTkLabel(header, text=APP_TITLE,
                     font=ctk.CTkFont(size=24, weight="bold")).pack(anchor="w", padx=18, pady=(14, 2))
        ctk.CTkLabel(header, text="Convert PDF tables into a checked Excel workbook. "
                     "Text PDFs and scanned PDFs are both supported.",
                     text_color=("gray35", "gray70")).pack(anchor="w", padx=18, pady=(0, 14))

        self._build_files_card(1)
        self._build_options_card(2)
        self._build_tools_card(3)
        self._build_action_card(4)
        self._build_results_card(5)
        self._build_log_card(6)

    def _card(self, row: int, title: str) -> ctk.CTkFrame:
        frame = ctk.CTkFrame(self.scroll, corner_radius=12)
        frame.grid(row=row, column=0, sticky="ew", padx=18, pady=(0, 12))
        frame.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(frame, text=title, font=ctk.CTkFont(size=16, weight="bold"),
                     anchor="w").grid(row=0, column=0, columnspan=3, sticky="w", padx=16, pady=(12, 6))
        return frame

    def _build_files_card(self, row):
        card = self._card(row, "1.  Choose files")
        ctk.CTkLabel(card, text="PDF file").grid(row=1, column=0, sticky="w", padx=(16, 10), pady=6)
        ctk.CTkEntry(card, textvariable=self.pdf_var,
                     placeholder_text="Click Browse and choose the PDF").grid(row=1, column=1, sticky="ew", pady=6)
        ctk.CTkButton(card, text="Browse...", width=120, command=self._browse_pdf).grid(
            row=1, column=2, padx=(10, 16), pady=6)

        ctk.CTkLabel(card, text="Save Excel as").grid(row=2, column=0, sticky="w", padx=(16, 10), pady=(6, 14))
        ctk.CTkEntry(card, textvariable=self.out_var,
                     placeholder_text="Excel file location").grid(row=2, column=1, sticky="ew", pady=(6, 14))
        ctk.CTkButton(card, text="Browse...", width=120, command=self._browse_out).grid(
            row=2, column=2, padx=(10, 16), pady=(6, 14))

    def _build_options_card(self, row):
        card = self._card(row, "2.  Options")
        ctk.CTkLabel(card, text="PDF type").grid(row=1, column=0, sticky="w", padx=(16, 10), pady=6)
        ctk.CTkOptionMenu(card, values=list(MODE_CHOICES), variable=self.mode_var,
                          width=260).grid(row=1, column=1, sticky="w", pady=6)

        ctk.CTkLabel(card, text="OCR language").grid(row=2, column=0, sticky="w", padx=(16, 10), pady=6)
        ctk.CTkOptionMenu(card, values=list(LANG_CHOICES), variable=self.lang_var,
                          width=260).grid(row=2, column=1, sticky="w", pady=6)

        ctk.CTkLabel(card, text="Scan quality (DPI)").grid(row=3, column=0, sticky="w", padx=(16, 10), pady=6)
        ctk.CTkOptionMenu(card, values=DPI_CHOICES, variable=self.dpi_var,
                          width=260).grid(row=3, column=1, sticky="w", pady=6)

        ctk.CTkLabel(card, text="Review threshold").grid(row=4, column=0, sticky="w", padx=(16, 10), pady=6)
        slider_row = ctk.CTkFrame(card, fg_color="transparent")
        slider_row.grid(row=4, column=1, sticky="ew", pady=6)
        slider_row.grid_columnconfigure(0, weight=1)
        ctk.CTkSlider(slider_row, from_=40, to=95, number_of_steps=55,
                      variable=self.conf_var, command=self._on_conf_change).grid(row=0, column=0, sticky="ew")
        self.conf_label = ctk.CTkLabel(slider_row, text="", width=190, anchor="w")
        self.conf_label.grid(row=0, column=1, padx=(10, 0))

        checks = ctk.CTkFrame(card, fg_color="transparent")
        checks.grid(row=5, column=0, columnspan=3, sticky="w", padx=16, pady=(8, 14))
        ctk.CTkCheckBox(checks, text="Second OCR pass (more accurate, slower)",
                        variable=self.double_var).pack(anchor="w", pady=3)
        ctk.CTkCheckBox(checks, text="Convert amounts to Excel numbers",
                        variable=self.numbers_var).pack(anchor="w", pady=3)
        ctk.CTkCheckBox(checks, text="Correct phone photos (straighten page, remove shadows)",
                        variable=self.photo_var).pack(anchor="w", pady=3)
        ctk.CTkCheckBox(checks, text="Allow low-quality input (not recommended)",
                        variable=self.lowq_var).pack(anchor="w", pady=3)
        ctk.CTkCheckBox(checks, text="Merge all pages into one 'All Data' sheet",
                        variable=self.merge_var).pack(anchor="w", pady=3)
        ctk.CTkCheckBox(checks, text="Also export CSV",
                        variable=self.csv_var).pack(anchor="w", pady=3)
        ctk.CTkEntry(checks, textvariable=self.password_var, show="*", width=260,
                     placeholder_text="PDF password (only if protected)").pack(anchor="w", pady=3)

    def _build_tools_card(self, row):
        card = self._card(row, "3.  OCR tool (only needed for scanned PDFs)")
        ctk.CTkLabel(card, text="Tesseract").grid(row=1, column=0, sticky="w", padx=(16, 10), pady=6)
        ctk.CTkEntry(card, textvariable=self.tess_var,
                     placeholder_text="tesseract.exe (auto-detected)").grid(row=1, column=1, sticky="ew", pady=6)
        ctk.CTkButton(card, text="Browse...", width=120, command=self._browse_tesseract).grid(
            row=1, column=2, padx=(10, 16), pady=6)

        self.tool_status = ctk.CTkLabel(card, text="", anchor="w", justify="left")
        self.tool_status.grid(row=2, column=0, columnspan=2, sticky="w", padx=16, pady=(6, 14))
        self.check_btn = ctk.CTkButton(card, text="Check setup", width=120,
                                       command=self.run_setup_check)
        self.check_btn.grid(row=2, column=2, padx=(10, 16), pady=(6, 14))

    def _build_action_card(self, row):
        card = ctk.CTkFrame(self.scroll, corner_radius=12)
        card.grid(row=row, column=0, sticky="ew", padx=18, pady=(0, 12))
        card.grid_columnconfigure(0, weight=1)
        self.convert_btn = ctk.CTkButton(card, text="Convert to Excel", height=50,
                                         font=ctk.CTkFont(size=17, weight="bold"),
                                         command=self.start_conversion)
        self.convert_btn.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 10))
        self.progress = ctk.CTkProgressBar(card)
        self.progress.set(0)
        self.progress.grid(row=1, column=0, sticky="ew", padx=16, pady=4)
        self.status = ctk.CTkLabel(card, text="Ready. Choose a PDF to begin.", anchor="w")
        self.status.grid(row=2, column=0, sticky="w", padx=16, pady=(4, 14))
        self.cancel_btn = ctk.CTkButton(card, text="Cancel", width=110, state="disabled",
                                        fg_color="#64748B", command=self.cancel_conversion)
        self.cancel_btn.grid(row=2, column=0, sticky="e", padx=16, pady=(4, 14))

    def _build_results_card(self, row):
        self.results_card = self._card(row, "4.  Result")
        tiles = ctk.CTkFrame(self.results_card, fg_color="transparent")
        tiles.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 6))
        for i in range(4):
            tiles.grid_columnconfigure(i, weight=1)
        self.stat_labels = {}
        for i, (key, caption) in enumerate([("pages", "Pages"), ("coverage", "Text preserved"),
                                            ("flagged", "Cells to review"), ("errors", "Errors")]):
            tile = ctk.CTkFrame(tiles, corner_radius=10)
            tile.grid(row=0, column=i, sticky="ew", padx=5, pady=5)
            value = ctk.CTkLabel(tile, text="-", font=ctk.CTkFont(size=22, weight="bold"))
            value.pack(pady=(10, 0))
            ctk.CTkLabel(tile, text=caption, text_color=("gray35", "gray70")).pack(pady=(0, 10))
            self.stat_labels[key] = value

        buttons = ctk.CTkFrame(self.results_card, fg_color="transparent")
        buttons.grid(row=2, column=0, columnspan=3, sticky="w", padx=16, pady=(6, 14))
        self.open_xlsx_btn = ctk.CTkButton(buttons, text="Open Excel file", width=170,
                                           state="disabled", command=self._open_excel)
        self.open_xlsx_btn.pack(side="left", padx=(0, 10))
        self.open_folder_btn = ctk.CTkButton(buttons, text="Open folder", width=150,
                                             state="disabled", command=self._open_folder)
        self.open_folder_btn.pack(side="left")
        self.results_card.grid_remove()

    def _build_log_card(self, row):
        card = self._card(row, "Log")
        self.log_box = ctk.CTkTextbox(card, height=170, state="disabled")
        self.log_box.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 14))

    # ----- actions --------------------------------------------------------- #
    def _browse_pdf(self):
        path = filedialog.askopenfilename(
            title="Choose PDF or scanned image",
            filetypes=[("PDF or scanned image", "*.pdf *.png *.jpg *.jpeg *.tif *.tiff *.bmp"),
                       ("PDF files", "*.pdf"), ("Images", "*.png *.jpg *.jpeg *.tif *.tiff *.bmp")])
        if path:
            self.pdf_var.set(path)
            self.out_var.set(default_output_path(path))

    def _browse_out(self):
        path = filedialog.asksaveasfilename(title="Save Excel file", defaultextension=".xlsx",
                                            filetypes=[("Excel workbook", "*.xlsx")],
                                            initialfile=os.path.basename(self.out_var.get() or "output.xlsx"))
        if path:
            self.out_var.set(path)

    def _browse_tesseract(self):
        path = filedialog.askopenfilename(title="Locate tesseract executable")
        if path:
            self.tess_var.set(path)
            self._refresh_tool_status()

    def _on_conf_change(self, value):
        self.conf_label.configure(
            text=f"Flag cells below {float(value):.0f}% confidence")

    def _refresh_tool_status(self):
        tess = self.tess_var.get().strip() or find_tesseract()
        self.tool_status.configure(
            text=f"Tesseract OCR: {'found' if tess else 'NOT found'}",
            text_color=("gray10", "gray90") if tess else ("#B45309", "#F59E0B"))

    def run_setup_check(self):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo("Busy", "Please wait for the current conversion to finish.")
            return
        tess = self.tess_var.get().strip() or None
        lang = LANG_CHOICES[self.lang_var.get()]
        self.check_btn.configure(state="disabled", text="Checking...")
        self._clear_log()
        self._log("Checking setup. This takes about 10-20 seconds...")
        threading.Thread(target=self._checks_worker, args=(tess, lang), daemon=True).start()

    def _checks_worker(self, tess, lang):
        try:
            self.events.put(("checks", run_all(tess, None, lang)))
        except Exception as exc:
            self.events.put(("checks_error", exc, traceback.format_exc()))

    def cancel_conversion(self):
        self.cancel_event.set()
        self.cancel_btn.configure(state="disabled")
        self.status.configure(text="Cancelling after the current step...")

    def make_options(self, mode, tess):
        opts = build_options(mode, LANG_CHOICES[self.lang_var.get()], int(self.dpi_var.get()),
                             float(self.conf_var.get()), bool(self.double_var.get()),
                             bool(self.numbers_var.get()), tess,
                             allow_low_quality=bool(self.lowq_var.get()),
                             photo_correction=bool(self.photo_var.get()))
        opts.merge_pages = bool(self.merge_var.get())
        opts.export_csv = bool(self.csv_var.get())
        opts.password = self.password_var.get() or None
        self.cancel_event.clear()
        opts.cancel_event = self.cancel_event
        return opts

    def current_settings(self):
        return {"mode": self.mode_var.get(), "lang": self.lang_var.get(),
                "dpi": self.dpi_var.get(), "conf": float(self.conf_var.get()),
                "double": bool(self.double_var.get()), "numbers": bool(self.numbers_var.get()),
                "photo": bool(self.photo_var.get()), "lowq": bool(self.lowq_var.get()),
                "merge": bool(self.merge_var.get()), "csv": bool(self.csv_var.get()),
                "tesseract": self.tess_var.get().strip()}

    def start_conversion(self):
        if self.worker and self.worker.is_alive():
            return
        pdf = self.pdf_var.get().strip()
        out = self.out_var.get().strip()
        mode = MODE_CHOICES[self.mode_var.get()]
        tess = self.tess_var.get().strip() or None

        errors = validate_inputs(pdf, out, mode, tess)
        if errors:
            messagebox.showwarning("Please check", "\n".join(errors))
            return

        opts = self.make_options(mode, tess)
        save_settings(self.current_settings())

        self.last_output = None
        self.results_card.grid_remove()
        self.open_xlsx_btn.configure(state="disabled")
        self.open_folder_btn.configure(state="disabled")
        self._clear_log()
        self._log(f"Starting: {os.path.basename(pdf)}")
        self.progress.set(0)
        self.status.configure(text="Starting...", text_color=("gray10", "gray90"))
        self.convert_btn.configure(state="disabled", text="Converting...")
        self.cancel_btn.configure(state="normal")

        self.worker = threading.Thread(target=run_conversion,
                                       args=(pdf, out, opts, self.events), daemon=True)
        self.worker.start()

    def _poll_events(self):
        try:
            while True:
                event = self.events.get_nowait()
                kind = event[0]
                if kind == "progress":
                    _, i, n, msg = event
                    self._on_progress(i, n, msg)
                elif kind == "done":
                    self._on_done(event[1])
                elif kind == "error":
                    self._on_error(event[1], event[2])
                elif kind == "checks":
                    self._on_checks(event[1])
                elif kind == "cancelled":
                    self._on_cancelled()
                elif kind.startswith("batch"):
                    self._on_batch(event)
                elif kind == "checks_error":
                    self._log(event[2])
                    self.check_btn.configure(state="normal", text="Check setup")
        except queue.Empty:
            pass
        self.after(100, self._poll_events)

    def _on_progress(self, i, n, msg):
        self.status.configure(text=msg)
        self._log(msg)
        if n:
            self.progress.set(min(0.9, i / n * 0.9))
        else:
            self.progress.set(0.95)

    def _on_done(self, report):
        m = report.metrics
        self.progress.set(1.0)
        self.last_output = report.output_path
        self.stat_labels["pages"].configure(text=str(m.pages))
        self.stat_labels["coverage"].configure(
            text="n/a" if m.text_coverage is None else f"{m.text_coverage:.1%}")
        self.stat_labels["flagged"].configure(text=str(m.flagged_cells))
        self.stat_labels["errors"].configure(text=str(m.errors))
        self.results_card.grid()
        self.open_xlsx_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")

        self._log("")
        self._log(f"Saved: {report.output_path}")
        for issue in report.issues:
            if issue.severity != "INFO":
                loc = "" if issue.location == "-" else f" [{issue.location}]"
                self._log(f"{issue.severity}{loc}: {issue.message}")

        if report.ok and m.flagged_cells == 0:
            text, color = "Done. All checks passed.", ("#15803D", "#4ADE80")
        elif report.ok:
            text, color = (f"Done. {m.flagged_cells} cell(s) need a quick check (highlighted yellow)."
                           , ("#B45309", "#F59E0B"))
        else:
            text, color = "Finished with errors. Please read the log.", ("#B91C1C", "#F87171")
        self.status.configure(text=text, text_color=color)
        self._finish_button()

    def _on_error(self, exc, details):
        self._log(details)
        self.progress.set(0)
        self.status.configure(text="Conversion failed.", text_color=("#B91C1C", "#F87171"))
        self._finish_button()
        messagebox.showerror("Conversion failed", friendly_error(exc))

    def _on_checks(self, checks):
        self._log(format_report(checks))
        self.check_btn.configure(state="normal", text="Check setup")
        ok = all(c.ok for c in checks)
        self.tool_status.configure(
            text="Setup check: all items OK" if ok else "Setup check: some items FAIL (see log)",
            text_color=("#15803D", "#4ADE80") if ok else ("#B91C1C", "#F87171"))

    def _on_cancelled(self):
        self.progress.set(0)
        self.status.configure(text="Cancelled. No file was written for the cancelled item.",
                              text_color=("gray10", "gray90"))
        self._log("Cancelled by user.")
        self._finish_button()

    def _on_batch(self, event):
        """Batch events are produced and handled by pro_gui."""

    def _finish_button(self):
        self.cancel_btn.configure(state="disabled")
        self.convert_btn.configure(state="normal", text="Convert to Excel")

    def _open_excel(self):
        if self.last_output and os.path.isfile(self.last_output):
            open_path(self.last_output)

    def _open_folder(self):
        if self.last_output:
            open_path(os.path.dirname(os.path.abspath(self.last_output)))

    def _log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _clear_log(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def _on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno("Conversion running",
                                       "A conversion is still running. Quit anyway?"):
                return
        self.cancel_event.set()
        save_settings(self.current_settings())
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
