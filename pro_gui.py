"""PDF to Excel Pro - professional desktop interface.  Run: python pro_gui.py

Reuses all conversion logic from gui.App and adds: sidebar navigation, a result
preview with review highlighting, recent files and a light/dark switch.
"""
from __future__ import annotations

import json
import os
import threading
import time
import traceback
from pathlib import Path
from tkinter import filedialog, ttk

import customtkinter as ctk

import gui

BATCH_TYPES = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp")
HISTORY_FILE = Path.home() / ".pdf2xlsx_history.json"
NAVY, ACCENT, MUTED = "#0F172A", "#2563EB", "#94A3B8"
PAGES = {"Convert": "Turn a PDF, scan or photo into a checked Excel file",
         "Preview": "Rows marked REVIEW need a quick human check",
         "Settings": "OCR options and tools",
         "History": "Your recent conversions",
         "Activity log": "Details of the last run"}


def read_history() -> list:
    try:
        return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []


def add_history(path: str, flagged: int) -> None:
    items = [i for i in read_history() if i["path"] != path]
    items.insert(0, {"path": path, "flagged": flagged, "when": time.strftime("%d %b %Y  %H:%M")})
    try:
        HISTORY_FILE.write_text(json.dumps(items[:20]), encoding="utf-8")
    except OSError:
        pass


class ProApp(gui.App):
    def __init__(self):
        self.report = None
        self.batch_files: list = []
        ctk.set_appearance_mode("light")
        super().__init__()
        ctk.set_appearance_mode("light")
        self.geometry("1120x740")
        self.minsize(940, 600)

    # ----- layout ----------------------------------------------------------- #
    def _build_layout(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(1, weight=1)
        side = ctk.CTkFrame(self, width=220, corner_radius=0, fg_color=NAVY)
        side.grid(row=0, column=0, rowspan=2, sticky="nsw")
        side.grid_propagate(False)
        side.pack_propagate(False)
        ctk.CTkLabel(side, text="PDF2XLSX", text_color="white",
                     font=ctk.CTkFont(size=24, weight="bold")).pack(anchor="w", padx=22, pady=(24, 0))
        ctk.CTkLabel(side, text="PROFESSIONAL", text_color="#60A5FA",
                     font=ctk.CTkFont(size=12, weight="bold")).pack(anchor="w", padx=22, pady=(0, 24))
        self.nav = {}
        for name in PAGES:
            button = ctk.CTkButton(side, text=name, anchor="w", height=42, corner_radius=8,
                                   fg_color="transparent", hover_color="#1E293B",
                                   command=lambda n=name: self.show(n))
            button.pack(fill="x", padx=12, pady=3)
            self.nav[name] = button
        ctk.CTkLabel(side, text="100% Offline \u2022 Local Processing", text_color="#4ADE80",
                     font=ctk.CTkFont(size=11)).pack(side="bottom", anchor="w", padx=22, pady=(0, 16))
        theme = ctk.CTkSwitch(side, text="Dark mode", text_color=MUTED, command=lambda: self._theme(theme.get()))
        theme.pack(side="bottom", anchor="w", padx=22, pady=10)

        head = ctk.CTkFrame(self, corner_radius=0, fg_color=("white", "#111827"))
        head.grid(row=0, column=1, sticky="ew")
        self.title_label = ctk.CTkLabel(head, text="", font=ctk.CTkFont(size=22, weight="bold"))
        self.title_label.pack(anchor="w", padx=24, pady=(14, 0))
        self.sub_label = ctk.CTkLabel(head, text="", text_color=MUTED)
        self.sub_label.pack(anchor="w", padx=24, pady=(0, 12))

        self.views = {}
        self.containers = {}
        for name in PAGES:
            container = ctk.CTkFrame(self, corner_radius=0, fg_color=("#F1F5F9", "#0B1220"))
            container.grid(row=1, column=1, sticky="nsew")
            container.grid_columnconfigure(0, weight=1)
            container.grid_rowconfigure(0, weight=1)
            self.containers[name] = container
            view = ctk.CTkScrollableFrame(container, corner_radius=0, fg_color=("#F1F5F9", "#0B1220"))
            view.grid(row=0, column=0, sticky="nsew")
            view.grid_columnconfigure(0, weight=1)
            self.views[name] = view

        self.scroll = self.views["Convert"]
        self._build_files_card(0)
        self._build_action_card(1)
        self._build_results_card(2)
        self._build_batch_card(3)
        self.scroll = self.views["Settings"]
        self._build_options_card(0)
        self._build_tools_card(1)
        self.scroll = self.views["Activity log"]
        self._build_log_card(0)
        self._build_preview()
        self._build_history()
        self.show("Convert")

    def _build_preview(self):
        view = self.views["Preview"]
        self.page_menu = ctk.CTkOptionMenu(view, values=["No result yet"], command=self._fill_table)
        self.page_menu.grid(row=0, column=0, sticky="w", padx=18, pady=(14, 8))
        box = ctk.CTkFrame(view, corner_radius=12)
        box.grid(row=1, column=0, sticky="nsew", padx=18)
        box.grid_columnconfigure(0, weight=1)
        box.grid_rowconfigure(0, weight=1)
        self.table = ttk.Treeview(box, show="headings", height=18)
        self.table.grid(row=0, column=0, sticky="nsew", padx=(8, 0), pady=(8, 0))
        ybar = ctk.CTkScrollbar(box, orientation="vertical", command=self.table.yview)
        ybar.grid(row=0, column=1, sticky="ns", padx=(0, 8), pady=(8, 0))
        bar = ctk.CTkScrollbar(box, orientation="horizontal", command=self.table.xview)
        bar.grid(row=1, column=0, sticky="ew", padx=(8, 0), pady=(0, 8))
        self.table.configure(xscrollcommand=bar.set, yscrollcommand=ybar.set)
        self.table.tag_configure("review", background="#FEF3C7", foreground="#111827")
        self._style_table(False)

    def _build_history(self):
        self.history_box = ctk.CTkFrame(self.views["History"], fg_color="transparent")
        self.history_box.grid(row=0, column=0, sticky="ew", padx=18, pady=14)
        self.history_box.grid_columnconfigure(0, weight=1)

    # ----- behaviour -------------------------------------------------------- #
    def show(self, name: str):
        for key, button in self.nav.items():
            button.configure(fg_color=ACCENT if key == name else "transparent")
        self.title_label.configure(text=name)
        self.sub_label.configure(text=PAGES[name])
        self.containers[name].tkraise()
        if name == "History":
            self._fill_history()

    def _theme(self, dark):
        ctk.set_appearance_mode("dark" if dark else "light")
        self._style_table(bool(dark))

    def _style_table(self, dark: bool):
        bg, fg, head = ("#1E293B", "#E2E8F0", "#334155") if dark else ("#FFFFFF", "#111827", "#E2E8F0")
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview", rowheight=28, background=bg, fieldbackground=bg, foreground=fg)
        style.configure("Treeview.Heading", background=head, foreground=fg, relief="flat")
        style.map("Treeview", background=[("selected", ACCENT)], foreground=[("selected", "#FFFFFF")])
        style.map("Treeview.Heading", background=[("active", head)])
        self.table.tag_configure("review", background="#78350F" if dark else "#FEF3C7",
                                 foreground="#FEF3C7" if dark else "#111827")

    def _fill_table(self, label: str):
        self.table.delete(*self.table.get_children())
        parts = str(label).split()
        if (not self.report or len(parts) != 2 or parts[0] != "Page" or not parts[1].isdigit()
                or not 1 <= int(parts[1]) <= len(self.report.pages)):
            return
        rows = self.report.pages[int(parts[1]) - 1].rows
        width = max((len(r) for r in rows), default=0)
        columns = ["Status"] + [f"C{i + 1}" for i in range(width)]
        self.table.configure(columns=columns)
        for col in columns:
            self.table.heading(col, text=col)
            self.table.column(col, width=80 if col == "Status" else 150, stretch=False)
        for row in rows:
            flagged = any(c.flagged for c in row)
            values = ["REVIEW" if flagged else ""] + [c.text for c in row]
            self.table.insert("", "end", values=values, tags=("review",) if flagged else ())

    def _fill_history(self):
        for child in self.history_box.winfo_children():
            child.destroy()
        items = read_history()
        if not items:
            ctk.CTkLabel(self.history_box, text="No conversions yet.").grid(row=0, column=0, sticky="w")
        for i, item in enumerate(items):
            card = ctk.CTkFrame(self.history_box, corner_radius=10)
            card.grid(row=i, column=0, sticky="ew", pady=4)
            card.grid_columnconfigure(0, weight=1)
            text = f"{os.path.basename(item['path'])}\n{item['when']}   |   {item['flagged']} cell(s) to review"
            ctk.CTkLabel(card, text=text, justify="left").grid(row=0, column=0, sticky="w", padx=14, pady=8)
            ctk.CTkButton(card, text="Open", width=90,
                          state="normal" if os.path.isfile(item["path"]) else "disabled",
                          command=lambda p=item["path"]: gui.open_path(p)).grid(row=0, column=1, padx=12)

    # ----- batch ------------------------------------------------------------ #
    def _build_batch_card(self, row):
        card = self._card(row, "Batch mode (many files)")
        bar = ctk.CTkFrame(card, fg_color="transparent")
        bar.grid(row=1, column=0, columnspan=3, sticky="w", padx=16)
        for text, command in (("Add files", self._batch_add_files), ("Add folder", self._batch_add_folder),
                              ("Clear", lambda: self._batch_set([])), ("Run batch", self.start_batch)):
            ctk.CTkButton(bar, text=text, width=120, command=command).pack(side="left", padx=(0, 8))
        self.batch_label = ctk.CTkLabel(card, text="No files selected.", justify="left")
        self.batch_label.grid(row=2, column=0, columnspan=3, sticky="w", padx=16, pady=(8, 14))

    def _batch_set(self, files):
        self.batch_files = list(dict.fromkeys(files))
        names = ", ".join(os.path.basename(f) for f in self.batch_files[:5])
        self.batch_label.configure(text=f"{len(self.batch_files)} file(s): {names}"
                                   if self.batch_files else "No files selected.")

    def _batch_add_files(self):
        picked = filedialog.askopenfilenames(filetypes=[("PDF or image", " ".join("*" + e for e in BATCH_TYPES))])
        self._batch_set(self.batch_files + list(picked))

    def _batch_add_folder(self):
        folder = filedialog.askdirectory()
        if folder:
            self._batch_set(self.batch_files + sorted(
                str(p) for p in Path(folder).iterdir() if p.is_file() and p.suffix.lower() in BATCH_TYPES))

    def _confirm_overwrite(self, paths: list[str]) -> bool:
        existing = [os.path.basename(p) for p in paths if os.path.exists(p)]
        if not existing:
            return True
        preview = ", ".join(existing[:5])
        if len(existing) > 5:
            preview += f" (+{len(existing) - 5} more)"
        return bool(gui.messagebox.askyesno(
            "Overwrite existing file(s)?",
            f"The following Excel file(s) already exist:\n{preview}\n\nReplace them?",
        ))

    def start_conversion(self):
        out = self.out_var.get().strip()
        if out and os.path.exists(out) and not self._confirm_overwrite([out]):
            return
        super().start_conversion()

    def _on_error(self, exc, details):
        self._log(details)
        self.progress.set(0)
        self.status.configure(text="Conversion failed.", text_color=("#B91C1C", "#F87171"))
        self._finish_button()
        gui.messagebox.showerror(
            "Conversion failed",
            gui.friendly_error(exc, log_hint="in the 'Activity log' tab"),
        )

    def start_batch(self):
        if (self.worker and self.worker.is_alive()) or not self.batch_files:
            return
        mode = gui.MODE_CHOICES[self.mode_var.get()]
        tess = self.tess_var.get().strip() or None
        errors = []
        if tess and not os.path.isfile(tess):
            errors.append("The Tesseract path does not point to an existing file.")
        if mode == "ocr" and not (tess or gui.find_tesseract()):
            errors.append("Scanned PDFs need Tesseract OCR. Install it or set its path in Settings.")
        if errors:
            gui.messagebox.showwarning("Please check", "\n".join(errors))
            return
        opts = self.make_options(mode, tess)
        gui.save_settings(self.current_settings())
        jobs, used = [], set()
        for source in self.batch_files:
            base_out = gui.default_output_path(source)
            stem, ext = os.path.splitext(base_out)
            out = base_out
            n = 1
            while out.lower() in used:
                n += 1
                out = f"{stem}_{n}{ext}"
            used.add(out.lower())
            jobs.append((source, out))
        if not self._confirm_overwrite([out for _, out in jobs]):
            return
        self._clear_log()
        self.progress.set(0)
        self.convert_btn.configure(state="disabled", text="Batch running...")
        self.cancel_btn.configure(state="normal")
        self.worker = threading.Thread(target=self._batch_worker, args=(jobs, opts), daemon=True)
        self.worker.start()

    def _batch_worker(self, jobs, opts):
        results = []
        last_report = None
        for i, (source, out) in enumerate(jobs):
            if self.cancel_event.is_set():
                break
            self.events.put(("batch_item", i, len(jobs), os.path.basename(source)))
            try:
                report = gui.convert(source, out, opts)
                last_report = report
                flagged = report.metrics.flagged_cells
                status = "failed" if not report.ok else "flagged" if flagged else "succeeded"
                results.append((source, status, flagged, out, ""))
            except gui.ConversionCancelled:
                break
            except Exception as exc:
                results.append((source, "failed", 0, "", gui.friendly_error(exc, log_hint="in the 'Activity log' tab")))
                self.events.put(("progress", 0, 0, traceback.format_exc()))
        self.events.put(("batch_done", results, len(jobs), last_report))

    def _on_batch(self, event):
        if event[0] == "batch_item":
            _, i, total, name = event
            self.progress.set(i / total)
            self.status.configure(text=f"File {i + 1} of {total}: {name}")
            return
        _, results, total, last_report = event
        counts = {k: sum(r[1] == k for r in results) for k in ("succeeded", "flagged", "failed")}
        summary = (f"Batch: {counts['succeeded']} succeeded, {counts['flagged']} flagged for review, "
                   f"{counts['failed']} failed, {total - len(results)} not run.")
        for source, status, flagged, out, error in results:
            self._log(f"{status.upper():10} {os.path.basename(source)}  {flagged or ''} {error}")
            if out:
                add_history(out, flagged)
        if last_report is not None:
            self._populate_report(last_report)
        self._log(summary)
        self.batch_label.configure(text=summary)
        self.status.configure(text=summary)
        self.progress.set(len(results) / total)
        self._finish_button()

    def _populate_report(self, report):
        self.report = report
        self.last_output = report.output_path
        m = report.metrics
        self.stat_labels["pages"].configure(text=str(m.pages))
        self.stat_labels["coverage"].configure(
            text="n/a" if m.text_coverage is None else f"{m.text_coverage:.1%}")
        self.stat_labels["flagged"].configure(text=str(m.flagged_cells))
        self.stat_labels["errors"].configure(text=str(m.errors))
        self.results_card.grid()
        self.open_xlsx_btn.configure(state="normal")
        self.open_folder_btn.configure(state="normal")
        labels = [f"Page {i + 1}" for i in range(len(report.pages))]
        if labels:
            self.page_menu.configure(values=labels)
            self.page_menu.set(labels[0])
            self._fill_table(labels[0])

    def _on_done(self, report):
        super()._on_done(report)
        self._populate_report(report)
        add_history(report.output_path, report.metrics.flagged_cells)


if __name__ == "__main__":
    app = ProApp()
    app.mainloop()
