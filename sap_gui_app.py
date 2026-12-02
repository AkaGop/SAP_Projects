"""
SAP Spare Part Creator - window for people who don't use the command line.

Start it with "Start SAP Spare Parts.bat" (double-click). It uses
Spare_Part_Creator.py in the same folder for all SAP work.
"""
from __future__ import annotations

import datetime as dt
import json
import logging
import os
import queue
import subprocess
import sys
import threading
import traceback
from argparse import Namespace
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

try:                                            # drag & drop of files (pip install tkinterdnd2)
    from tkinterdnd2 import DND_FILES, TkinterDnD
    BaseTk = TkinterDnD.Tk
except Exception:                               # pragma: no cover - works without, then click to choose
    DND_FILES, BaseTk = None, tk.Tk

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
try:
    import Spare_Part_Creator as core           # name used on the PCs
except ImportError:                             # pragma: no cover
    import sap_spare_part_creator as core

APP_TITLE = "SAP Spare Part Creator"
SETTINGS = Path(os.environ.get("APPDATA", Path.home())) / "sap_spare_part_gui.json"
MODES = [
    ("check", "Check the Excel file only", "No SAP. Finds wrong cells and classes, suggests German texts."),
    ("check_sap", "Check Excel + search SAP for duplicates", "Read only. Looks in SAP (MM03) for parts that already exist."),
    ("test", "Test run - fill SAP, don't save", "Fills every screen, then cancels. Nothing is created."),
    ("review", "Create - I check each part before saving", "Recommended. The tool pauses before every save."),
    ("auto", "Create - fully automatic", "Creates all parts marked Y without stopping."),
]
OUT_COLS = ("out_matnr", "out_status", "out_message")
COLORS = {"OK": "#e3f4e6", "ERROR": "#fbe3e3", "PARTIAL": "#fff4d6", "DRYRUN": "#fff4d6", "DUPLICATE": "#fbd5b5"}


class QueueLogHandler(logging.Handler):
    def __init__(self, q):
        super().__init__()
        self.q = q

    def emit(self, record):
        self.q.put(("log", record.levelname, self.format(record)))


class App(BaseTk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_TITLE}  -  version {core.VERSION} ({core.VERSION_DATE})")
        self.geometry("1100x760")
        self.minsize(900, 620)
        self.q: queue.Queue = queue.Queue()
        self.worker: threading.Thread | None = None
        self.stop_flag = threading.Event()
        self.last_log: Path | None = None
        self.quotes_file: Path | None = None
        self.ticked: set[str] = set()
        self._style()
        self._build()
        self._load_settings()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ UI
    def _style(self):
        st = ttk.Style(self)
        if "vista" in st.theme_names():
            st.theme_use("vista")
        elif "clam" in st.theme_names():
            st.theme_use("clam")
        base = ("Segoe UI", 10)
        self.option_add("*Font", base)
        st.configure("Title.TLabel", font=("Segoe UI Semibold", 16))
        st.configure("Sub.TLabel", foreground="#5f6368")
        st.configure("Step.TLabelframe.Label", font=("Segoe UI Semibold", 11))
        st.configure("Start.TButton", font=("Segoe UI Semibold", 11), padding=(18, 8))
        st.configure("Treeview", rowheight=24)
        st.configure("Hint.TLabel", foreground="#5f6368", font=("Segoe UI", 9))

    def _build(self):
        pad = {"padx": 12, "pady": 6}
        head = ttk.Frame(self)
        head.pack(fill="x", padx=12, pady=(12, 0))
        ttk.Label(head, text=APP_TITLE, style="Title.TLabel").pack(side="left")
        ttk.Label(head, text="   MM01 spare parts - HTB3 / plant 0230", style="Sub.TLabel").pack(side="left", pady=(6, 0))
        ttk.Label(head, text=f"version {core.VERSION}  ({core.VERSION_DATE})", style="Sub.TLabel").pack(side="right", pady=(6, 0))
        self.status = tk.StringVar(value="Ready.")
        ttk.Label(self, textvariable=self.status, relief="sunken", anchor="w", padding=(8, 3)).pack(fill="x", side="bottom")
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=(6, 4))
        qt = ttk.Frame(self.nb)
        pt = ttk.Frame(self.nb)
        self.nb.add(qt, text="  A   Supplier quotes (PDF)  ")
        self.nb.add(pt, text="  B   Parts  ->  SAP  ")
        self.parts_tab = pt
        self._build_quotes(qt)

        # ---- step 1: Excel file
        f1 = ttk.LabelFrame(pt, text=" 1   Excel file with the parts ", style="Step.TLabelframe")
        f1.pack(fill="x", **pad)
        self.path_var = tk.StringVar()
        ttk.Entry(f1, textvariable=self.path_var).pack(side="left", fill="x", expand=True, padx=(10, 6), pady=10)
        ttk.Button(f1, text="Choose...", command=self.choose_file).pack(side="left", padx=3)
        ttk.Button(f1, text="Open in Excel", command=self.open_excel).pack(side="left", padx=3)
        ttk.Button(f1, text="Refresh list", command=self.refresh_parts).pack(side="left", padx=3)
        ttk.Button(f1, text="Import filled 'To fill' file...", command=self.import_quotes).pack(side="left", padx=(3, 10))

        # ---- parts list
        f2 = ttk.Frame(pt)
        f2.pack(fill="both", expand=True, padx=12, pady=(0, 4))
        cols = ("row", "create", "desc", "de", "cls", "matnr", "status", "msg")
        self.tree = ttk.Treeview(f2, columns=cols, show="headings", height=9, selectmode="extended")
        for c, t, w, anchor in (("row", "Row", 50, "center"), ("create", "Create", 60, "center"),
                                ("desc", "Description EN", 180, "w"), ("de", "German (DE)", 180, "w"),
                                ("cls", "Class", 250, "w"),
                                ("matnr", "SAP no.", 90, "center"), ("status", "Status", 100, "center"),
                                ("msg", "Message", 380, "w")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=anchor, stretch=(c in ("desc", "de", "msg")))
        for tag, col in COLORS.items():
            self.tree.tag_configure(tag, background=col)
        self.tree.tag_configure("skip", foreground="#9aa0a6")
        self.tree.tag_configure("badclass", background=COLORS["ERROR"], foreground="#9c0006")
        self.tree.tag_configure("pending_de", background="#fff59d")
        sb = ttk.Scrollbar(f2, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree.bind("<Double-1>", self.show_message)
        self.tree.bind("<<TreeviewSelect>>", self._parts_selection_changed)
        self._register_drop(self.tree)                     # To-fill files can be dropped on the parts list too
        self.tree.bind("<Control-a>", lambda e: (self.select_all_parts(), "break")[1])
        self.tree.bind("<Escape>", lambda e: self.unselect_all_parts())
        infof = ttk.Frame(pt)
        infof.pack(fill="x", padx=12)
        self.accept_btn = ttk.Button(infof, text="✓ Accept suggestions (selected rows)", command=self.accept_de)
        self.accept_btn.pack(side="right", pady=2)
        ttk.Button(infof, text="Unselect all", command=self.unselect_all_parts).pack(side="right", padx=(0, 8), pady=2)
        ttk.Button(infof, text="Select all", command=self.select_all_parts).pack(side="right", padx=(0, 4), pady=2)
        self.sel_lbl = ttk.Label(infof, text="", style="Hint.TLabel")
        self.sel_lbl.pack(side="right", padx=8)
        self.parts_info = ttk.Label(infof, text="", style="Hint.TLabel", wraplength=760, justify="left")
        self.parts_info.pack(side="left", anchor="w", padx=2, fill="x", expand=True)

        # ---- step 2: what to do
        f3 = ttk.LabelFrame(pt, text=" 2   What should happen? ", style="Step.TLabelframe")
        f3.pack(fill="x", **pad)
        self.mode = tk.StringVar(value="review")
        grid = ttk.Frame(f3)
        grid.pack(fill="x", padx=10, pady=6)
        for i, (key, title, hint) in enumerate(MODES):
            ttk.Radiobutton(grid, text=title, value=key, variable=self.mode).grid(row=i, column=0, sticky="w", pady=1)
            ttk.Label(grid, text=hint, style="Hint.TLabel").grid(row=i, column=1, sticky="w", padx=14)
        sysf = ttk.Frame(f3)
        sysf.pack(fill="x", padx=10, pady=(4, 0))
        ttk.Label(sysf, text="SAP system:", style="Hint.TLabel").pack(side="left")
        self.system = tk.StringVar(value="C48")
        ttk.Radiobutton(sysf, text="C48 - test", value="C48", variable=self.system,
                        command=self._system_changed).pack(side="left", padx=(8, 4))
        ttk.Radiobutton(sysf, text="P50 - production (real SAP numbers)", value="P50", variable=self.system,
                        command=self._system_changed).pack(side="left", padx=4)
        self.system_lbl = ttk.Label(sysf, text="", style="Hint.TLabel")
        self.system_lbl.pack(side="left", padx=12)
        rowf = ttk.Frame(f3)
        rowf.pack(fill="x", padx=10, pady=(2, 8))
        self.only_selected = tk.BooleanVar(value=False)
        ttk.Checkbutton(rowf, text="Only the rows I selected in the list above",
                        variable=self.only_selected).pack(side="left")
        self.detail = tk.BooleanVar(value=False)
        ttk.Checkbutton(rowf, text="Detailed log (for troubleshooting)", variable=self.detail).pack(side="right")

        # ---- step 3: run
        f4 = ttk.Frame(pt)
        f4.pack(fill="x", padx=12, pady=(2, 4))
        self.start_btn = ttk.Button(f4, text="▶  Start", style="Start.TButton", command=self.start)
        self.start_btn.pack(side="left")
        self.stop_btn = ttk.Button(f4, text="■  Stop after this part", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=8)
        ttk.Button(f4, text="Open log file", command=self.open_log).pack(side="right")
        self.progress = ttk.Progressbar(f4, mode="indeterminate", length=180)
        self.progress.pack(side="right", padx=10)

        # ---- log
        lf = ttk.Frame(pt)
        lf.pack(fill="both", expand=True, padx=12, pady=(0, 6))
        self.log_txt = tk.Text(lf, height=7, wrap="word", font=("Consolas", 9), bg="#fafafa",
                               relief="solid", borderwidth=1, state="disabled")
        lsb = ttk.Scrollbar(lf, orient="vertical", command=self.log_txt.yview)
        self.log_txt.configure(yscrollcommand=lsb.set)
        self.log_txt.pack(side="left", fill="both", expand=True)
        lsb.pack(side="left", fill="y")
        self.log_txt.tag_configure("ERROR", foreground="#c5221f")
        self.log_txt.tag_configure("WARNING", foreground="#b06000")
        self.log_txt.tag_configure("OKLINE", foreground="#188038")

    # ================================================================ tab A: supplier quotes
    def _build_quotes(self, qt):
        hint = ("Drop supplier quote PDFs here" if DND_FILES else "Click here to choose supplier quote PDFs")
        self.drop = tk.Label(qt, text=f"⬇   {hint}\n(SCHMID, Stepan, Hirata ... PDFs, or an AT&S spare part list .xlsx)"
                                      + ("   ·   or drop filled 'To fill' Excel files to import them" if DND_FILES else ""),
                             relief="groove", bd=2, bg="#eef4fb", fg="#1a5fb4", font=("Segoe UI Semibold", 12),
                             height=3, cursor="hand2")
        self.drop.pack(fill="x", padx=12, pady=(10, 6))
        self.drop.bind("<Button-1>", lambda e: self.choose_pdfs())
        self._register_drop(self.drop)
        self._register_drop(qt)

        bar = ttk.Frame(qt)
        bar.pack(fill="x", padx=12)
        ttk.Button(bar, text="Choose PDFs...", command=self.choose_pdfs).pack(side="left")
        ttk.Button(bar, text="Choose folder...", command=self.choose_pdf_folder).pack(side="left", padx=4)
        ttk.Button(bar, text="Open earlier extraction...", command=self.open_quotes_file).pack(side="left", padx=4)
        ttk.Button(bar, text="Open in Excel", command=lambda: self._startfile(self.quotes_file)).pack(side="left", padx=4)
        ttk.Button(bar, text="Import filled 'To fill' file(s)...", command=self.import_quotes).pack(side="right")
        self.qfile_lbl = ttk.Label(bar, text="", style="Hint.TLabel")
        self.qfile_lbl.pack(side="left", padx=10)

        lf = ttk.Frame(qt)
        lf.pack(fill="both", expand=True, padx=12, pady=6)
        cols = ("take", "supplier", "quote", "item", "part", "desc", "qty", "price", "eur", "check", "moved")
        self.qtree = ttk.Treeview(lf, columns=cols, show="headings", selectmode="extended")
        for c, t, w, anchor in (("take", "Take", 46, "center"), ("supplier", "Supplier", 95, "w"),
                                ("quote", "Quote", 95, "w"), ("item", "Item", 44, "center"),
                                ("part", "Supplier part no.", 140, "w"), ("desc", "Description", 220, "w"),
                                ("qty", "Qty / MOQ", 72, "e"), ("price", "Unit price", 95, "e"),
                                ("eur", "List EUR", 75, "e"), ("check", "Check", 170, "w"),
                                ("moved", "Transferred", 95, "w")):
            self.qtree.heading(c, text=t)
            self.qtree.column(c, width=w, anchor=anchor, stretch=c in ("desc", "check"))
        self.qtree.tag_configure("sap", background=COLORS["DUPLICATE"])
        self.qtree.tag_configure("bad", background=COLORS["ERROR"])
        self.qtree.tag_configure("warn", background="#fff8e1")
        self.qtree.tag_configure("done", foreground="#9aa0a6")
        self.qtree.tag_configure("ticked", background="#d9f2dc")
        sb = ttk.Scrollbar(lf, orient="vertical", command=self.qtree.yview)
        self.qtree.configure(yscrollcommand=sb.set)
        self.qtree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.qtree.bind("<Button-1>", self._qtree_click)
        self.qtree.bind("<space>", lambda e: self._toggle(self.qtree.selection()))
        self.qtree.bind("<Control-a>", lambda e: (self._tick_all(), "break")[1])
        self.qtree.bind("<Double-1>", self._qtree_details)
        self._register_drop(self.qtree)

        bot = ttk.Frame(qt)
        bot.pack(fill="x", padx=12, pady=(0, 8))
        ttk.Button(bot, text="Tick all", command=self._tick_all).pack(side="left")
        ttk.Button(bot, text="Tick selected rows", command=lambda: self._toggle(self.qtree.selection(), True)).pack(side="left", padx=4)
        ttk.Button(bot, text="Untick all", command=self._untick_all).pack(side="left")
        self.transfer_btn = ttk.Button(bot, text="Create 'To fill' Excel  ▶", style="Start.TButton",
                                       command=self.transfer_ticked)
        self.transfer_btn.pack(side="right")
        self.qinfo = ttk.Label(qt, text="1) Tick the lines you want SAP numbers for (click the Take box, or select rows "
                                        "and press Space). Orange = already in SAP, red = numbers don't add up.\n"
                                        "2) 'Create To fill Excel' -> give it to the people who know material group, class, "
                                        "MOQ, reorder point, supplier no., lead time.  3) Drop the filled file back here: "
                                        "complete rows go to the parts Excel, the rest stay in the file with the reason.",
                               style="Hint.TLabel", wraplength=1000, justify="left")
        self.qinfo.pack(fill="x", padx=14, pady=(0, 6))

    def _startfile(self, p):
        if p and Path(p).exists():
            os.startfile(p) if hasattr(os, "startfile") else subprocess.Popen(["xdg-open", str(p)])

    def _on_drop(self, event):
        self.drop.config(bg="#eef4fb")
        try:
            self._handle_dropped(list(self.tk.splitlist(event.data)))
        except Exception as exc:                          # never fail silently
            self._append_log("ERROR", f"Drop failed: {exc}")
            messagebox.showerror(APP_TITLE, f"Could not handle the dropped file(s):\n{exc}")
        return getattr(event, "action", "copy")

    def _handle_dropped(self, paths: list[str]):
        import quote_transfer
        paths = [p.strip().strip('"') for p in paths if p.strip()]
        self._append_log("INFO", "Dropped: " + "; ".join(Path(p).name for p in paths))
        fills, quotes, others, problems = [], [], [], []
        for p in paths:
            pp = Path(p)
            if pp.suffix.lower() in (".xlsx", ".xlsm"):
                kind, detail = quote_transfer.classify_excel(pp)
                self._append_log("INFO", f"   {pp.name}: {kind}{' - ' + detail if detail else ''}")
                if kind == "fill":
                    fills.append(pp)
                elif kind == "quotes":
                    quotes.append(pp)
                elif kind == "parts":
                    if core.is_parts_file(pp)[0]:
                        self.path_var.set(str(pp))
                        self.refresh_parts()
                        self._save_settings()
                        self.nb.select(self.parts_tab)
                        self._append_log("INFO", f"   {pp.name} is now the parts Excel (tab B)")
                elif kind == "spl":
                    others.append(p)                       # read like a quote: parts without SAP no. can be ticked
                else:
                    problems.append(detail or f"{pp.name}: not a To-fill file or quote extraction.")
            elif pp.suffix.lower() == ".xls":
                problems.append(f"{pp.name} is an old .xls file - save it as .xlsx in Excel and drop it again.")
            else:
                others.append(p)
        if fills:
            self.import_fill_files(fills)
        if quotes:
            self.load_quotes(quotes[-1])
        if others:
            self.extract_pdfs(others)
        if problems:
            messagebox.showwarning(APP_TITLE, "\n\n".join(problems))

    def _register_drop(self, widget):
        """Every part of tab A (and the parts list) accepts dropped files - not only the blue box."""
        if not DND_FILES:
            return
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop)
            widget.dnd_bind("<<DropEnter>>", lambda e: (self.drop.config(bg="#d6e6fa"), e.action)[1])
            widget.dnd_bind("<<DropPosition>>", lambda e: e.action)
            widget.dnd_bind("<<DropLeave>>", lambda e: (self.drop.config(bg="#eef4fb"), e.action)[1])
        except Exception as exc:
            logging.getLogger(__name__).debug("drop target %s: %s", widget, exc)

    def choose_pdfs(self):
        ps = filedialog.askopenfilenames(title="Choose supplier quote PDFs", filetypes=[("PDF", "*.pdf"), ("All", "*.*")])
        if ps:
            self.extract_pdfs(list(ps))

    def choose_pdf_folder(self):
        d = filedialog.askdirectory(title="Folder with supplier quote PDFs")
        if d:
            self.extract_pdfs([d])

    def open_quotes_file(self):
        p = filedialog.askopenfilename(title="Open an earlier extraction (Quotes_extracted_....xlsx)",
                                       filetypes=[("Excel", "*.xlsx")], initialdir=str(self._work_dir()))
        if p:
            self.load_quotes(Path(p))

    def _work_dir(self) -> Path:
        p = Path(self.path_var.get()) if self.path_var.get() else None
        return p.parent if p and p.exists() else HERE

    def extract_pdfs(self, paths: list[str]):
        if self.worker and self.worker.is_alive():
            messagebox.showinfo(APP_TITLE, "The tool is busy - wait until it has finished.")
            return
        import quote_extractor
        pdfs = quote_extractor.collect(paths)
        if not pdfs:
            messagebox.showwarning(APP_TITLE, "No PDF files or spare part lists found in what you dropped.")
            return
        out = self._work_dir() / f"Quotes_extracted_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"
        ai_url = ""
        try:
            if self.path_var.get() and Path(self.path_var.get()).exists():
                ai_url = core.Workbook(Path(self.path_var.get())).defaults.get("translate_ollama_url", "")
        except Exception:
            pass
        self.status.set(f"Reading {len(pdfs)} PDF file(s) ...")
        self.progress.start(12)

        def work():
            try:
                quote_extractor.extract_files([str(p) for p in pdfs], out, ai_url=ai_url,
                                              progress=lambda m: self.q.put(("qmsg", m)))
                self.q.put(("qdone", str(out), None))
            except BaseException as exc:                    # SystemExit included
                self.q.put(("qdone", None, str(exc)))
        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def load_quotes(self, path: Path):
        try:
            wb = __import__("openpyxl").load_workbook(path, data_only=True)
            ws = wb["Lines"]
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Cannot open {path.name}:\n{exc}")
            return
        h = {c.value: i for i, c in enumerate(next(ws.iter_rows(max_row=1, values_only=False)))}
        need = ("Take (Y)", "Supplier", "Supplier part no.", "Description (as quoted)", "Transferred to Parts")
        if any(n not in h for n in need):
            messagebox.showerror(APP_TITLE, f"{path.name} is not a quote extraction from this version.")
            return
        rates = {"EUR": 1.0}
        if "Rates" in wb.sheetnames:
            for r in wb["Rates"].iter_rows(min_row=2, values_only=True):
                if r and r[0] and isinstance(r[1], (int, float)):
                    rates[str(r[0]).upper()] = float(r[1])
        self.quotes_file = path
        self.ticked = set()
        self.qtree.delete(*self.qtree.get_children())
        counts = {"lines": 0, "sap": 0, "bad": 0, "done": 0}
        for rnum, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            g = lambda name: row[h[name]] if name in h and h[name] < len(row) else None
            if not g("Supplier"):
                continue
            counts["lines"] += 1
            check = str(g("Check") or "")
            moved = str(g("Transferred to Parts") or "")
            price, per, cur = g("Unit price"), g("Price per") or 1, (g("Currency") or "EUR")
            eur = price / per * rates[cur.upper()] if isinstance(price, (int, float)) and cur.upper() in rates else None
            qty = g("Qty") if g("Qty") is not None else (f"MOQ {g('MOQ'):g}" if isinstance(g("MOQ"), (int, float)) else "")
            if isinstance(qty, float):
                qty = f"{qty:g}"
            tags = []
            if moved:
                tags.append("done")
                counts["done"] += 1
            elif g("AT&S material no. (already in SAP)"):
                tags.append("sap")
                counts["sap"] += 1
            elif "CHECK" in check:
                tags.append("bad")
                counts["bad"] += 1
            elif check and check != "OK":
                tags.append("warn")
            if core.yes(g("Take (Y)")) and not moved:
                self.ticked.add(str(rnum))
                tags.append("ticked")
            sup = str(g("Supplier")).split("(")[0].strip()
            self.qtree.insert("", "end", iid=str(rnum), tags=tags, values=(
                "☑" if str(rnum) in self.ticked else ("" if moved or "sap" in tags else "☐"),
                sup, f"{g('Quote no.') or ''}", g("Item") or "", g("Supplier part no.") or "",
                g("Description (as quoted)") or "", qty,
                f"{price:,.2f} {cur}" if isinstance(price, (int, float)) else "",
                f"{eur:,.2f}" if eur is not None else "-", check, moved))
        self.qfile_lbl.config(text=f"{counts['lines']} lines · {counts['sap']} in SAP · {counts['bad']} to check · "
                                   f"{counts['done']} transferred")
        self.status.set(f"Quote file: {path.name}")
        self._update_transfer_btn()
        self._save_settings()

    def _qtree_click(self, event):
        if self.qtree.identify_region(event.x, event.y) == "cell" and self.qtree.identify_column(event.x) == "#1":
            iid = self.qtree.identify_row(event.y)
            if iid:
                self._toggle([iid])
                return "break"

    def _toggle(self, iids, force: bool | None = None):
        for iid in iids:
            tags = list(self.qtree.item(iid, "tags"))
            if "done" in tags or "sap" in tags:
                continue
            on = (iid not in self.ticked) if force is None else force
            vals = list(self.qtree.item(iid, "values"))
            if on:
                self.ticked.add(iid)
                tags = [t for t in tags if t != "ticked"] + ["ticked"]
                vals[0] = "☑"
            else:
                self.ticked.discard(iid)
                tags = [t for t in tags if t != "ticked"]
                vals[0] = "☐"
            self.qtree.item(iid, tags=tags, values=vals)
        self._update_transfer_btn()

    def _tick_all(self):
        self._toggle(list(self.qtree.get_children()), True)       # lines in SAP / already sent are skipped

    def _untick_all(self):
        self._toggle(list(self.ticked), False)

    def _update_transfer_btn(self):
        n = len(self.ticked)
        self.transfer_btn.config(text=f"Create 'To fill' Excel for {n} line(s)  ▶" if n else "Create 'To fill' Excel  ▶",
                                 state="normal" if n else "disabled")

    def _qtree_details(self, _e=None):
        sel = self.qtree.selection()
        if sel:
            v = self.qtree.item(sel[0], "values")
            messagebox.showinfo(f"{v[1]} {v[2]} item {v[3]}",
                                f"Part: {v[4]}\nDescription: {v[5]}\nQty/MOQ: {v[6]}\nPrice: {v[7]}  (list EUR {v[8]})\n\n"
                                f"Check: {v[9]}\n{('Transferred: ' + v[10]) if v[10] else ''}")

    def transfer_ticked(self):
        if not self.ticked or not self.quotes_file:
            return
        parts = Path(self.path_var.get())
        if not parts.exists():
            messagebox.showwarning(APP_TITLE, "Choose the parts Excel file first (tab B, step 1).")
            self.nb.select(self.parts_tab)
            return
        ok, msg = core.is_parts_file(parts)
        if not ok:
            messagebox.showwarning(APP_TITLE, msg)
            self.nb.select(self.parts_tab)
            return
        for p in (self.quotes_file, parts):
            if self._file_locked(p):
                messagebox.showwarning(APP_TITLE, f"{p.name} is open in Excel. Close it first.")
                return
        import openpyxl
        import quote_transfer
        wb = openpyxl.load_workbook(self.quotes_file)
        ws = wb["Lines"]
        h = {c.value: i + 1 for i, c in enumerate(ws[1])}
        for r in range(2, ws.max_row + 1):
            ws.cell(r, h["Take (Y)"]).value = "Y" if str(r) in self.ticked else (
                ws.cell(r, h["Take (Y)"]).value if ws.cell(r, h["Transferred to Parts"]).value else None)
        wb.save(self.quotes_file)
        lines = []
        try:
            res = quote_transfer.export_to_fill(self.quotes_file, parts, log=lines.append)
        except SystemExit as exc:
            messagebox.showwarning(APP_TITLE, str(exc))
            return
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not create the To-fill file:\n{exc}")
            return
        self.load_quotes(self.quotes_file)
        if not res.get("file"):
            messagebox.showinfo(APP_TITLE, "\n".join(lines))
            return
        self.last_fill = res["file"]
        self._append_log("INFO", "\n".join(lines))
        if messagebox.askyesno(APP_TITLE, "\n".join(lines) + f"\n\nThe file is next to your parts Excel:\n{res['file']}\n\n"
                               "Give it to the people who fill the missing data (yellow cells). When it comes back, "
                               "drop it here - complete rows go into the parts Excel.\n\nOpen it now?"):
            self._startfile(res["file"])

    def import_fill_files(self, files: list[Path]):
        parts = Path(self.path_var.get())
        if not parts.exists():
            messagebox.showwarning(APP_TITLE, "Choose the parts Excel file first (tab B, step 1).")
            self.nb.select(self.parts_tab)
            return
        ok, msg = core.is_parts_file(parts)
        if not ok:
            messagebox.showwarning(APP_TITLE, msg)
            self.nb.select(self.parts_tab)
            return
        for p in [parts, *files]:
            if self._file_locked(p):
                messagebox.showwarning(APP_TITLE, f"{p.name} is open in Excel. Save and close it first.")
                return
        import quote_transfer
        lines = []
        try:
            res = quote_transfer.import_filled(files, parts, log=lines.append)
        except SystemExit as exc:
            messagebox.showwarning(APP_TITLE, str(exc))
            return
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Import failed:\n{exc}")
            return
        for ln in lines:
            self._append_log("INFO", ln)
        for ln in res["open_rows"]:
            self._append_log("WARNING", "still open: " + ln)
        if self.quotes_file and Path(self.quotes_file).exists():
            self.load_quotes(Path(self.quotes_file))
        self.refresh_parts()
        msg = "\n".join(lines)
        if res["open_rows"]:
            msg += f"\n\n{len(res['open_rows'])} row(s) still open (reason in column 'Status' of the To-fill file):\n" \
                   + "\n".join("• " + (o if len(o) < 230 else o[:227] + "...") for o in res["open_rows"][:8]) \
                   + ("\n..." if len(res["open_rows"]) > 8 else "") \
                   + "\n\nFill them and drop the same file again - imported rows are skipped."
        if res.get("de_pending"):
            msg += f"\n\n{res['de_pending']} German text(s) not confirmed in the To-fill file - yellow in the parts Excel " \
                   "(button 'Accept suggestions')."
        if res["imported"]:
            msg += "\n\nNext: tab B -> 'Check the Excel file', then create in SAP."
            self.nb.select(self.parts_tab)
        messagebox.showinfo(APP_TITLE, msg)

    # ------------------------------------------------------------- settings
    def _load_settings(self):
        try:
            s = json.loads(SETTINGS.read_text(encoding="utf-8"))
        except Exception:
            s = {}
        path = s.get("excel") or ""
        if path and Path(path).exists() and not core.is_parts_file(Path(path))[0]:
            path = ""                                     # remembered file is not a parts Excel
        if not path or not Path(path).exists():
            default = HERE / "SP_input_template.xlsx"
            path = str(default) if default.exists() else ""
        self.path_var.set(path)
        self.mode.set(s.get("mode", "review"))
        self.system.set(s.get("system", "C48") if s.get("system") in ("C48", "P50") else "C48")
        self._system_changed()
        if path:
            self.refresh_parts()
        qf = s.get("quotes") or ""
        if qf and Path(qf).exists():
            self.load_quotes(Path(qf))
        else:
            self._update_transfer_btn()
        self.nb.select(self.parts_tab if not qf else 0)

    def _save_settings(self):
        try:
            SETTINGS.write_text(json.dumps({"excel": self.path_var.get(), "mode": self.mode.get(),
                                            "system": self.system.get(),
                                            "quotes": str(self.quotes_file or "")}), encoding="utf-8")
        except Exception:
            pass

    # ---------------------------------------------------------------- parts
    def choose_file(self):
        p = filedialog.askopenfilename(title="Choose the parts Excel file",
                                       filetypes=[("Excel", "*.xlsx"), ("All files", "*.*")],
                                       initialdir=str(Path(self.path_var.get() or HERE).parent))
        if p:
            ok, msg = core.is_parts_file(Path(p))
            if not ok:
                messagebox.showwarning(APP_TITLE, msg)
                return
            self.path_var.set(p)
            self.refresh_parts()
            self._save_settings()

    def open_excel(self):
        p = self.path_var.get()
        if p and Path(p).exists():
            os.startfile(p) if hasattr(os, "startfile") else subprocess.Popen(["xdg-open", p])

    def refresh_parts(self):
        self.tree.delete(*self.tree.get_children())
        self.only_selected.set(False)
        self.sel_lbl.config(text="")
        p = Path(self.path_var.get())
        if not p.exists():
            self.parts_info.config(text="Choose the Excel file first.")
            return
        try:
            wb = core.Workbook(p)
        except SystemExit as exc:
            messagebox.showerror(APP_TITLE, f"This Excel file can't be used:\n\n{exc}")
            return
        except PermissionError:
            messagebox.showwarning(APP_TITLE, "The Excel file is locked. Close it in Excel and click 'Refresh list'.")
            return
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not read the Excel file:\n\n{exc}")
            return
        todo = done = err = bad_cls = pending_de = 0
        classes = wb.classes
        for rnum, r in wb.rows():
            create = core.yes(r["create"])
            if not create and not r["desc_en"]:
                continue
            st = r["out_status"]
            tags = [st] if st in COLORS else []
            if not create:
                tags.append("skip")
            elif st == core.OK:
                done += 1
            else:
                todo += 1
                err += st in ("ERROR", "PARTIAL", "DUPLICATE")
            msg = (r["out_message"] or "").replace("\n", " ")
            cls_text = r["class_name"]
            if classes is not None and r["class_name"]:
                code, problem = classes.resolve(r["class_name"], r["desc_en"])
                if code:
                    cls_text = f"{code}  -  {classes.keyword(code)}"
                elif create and st != core.OK:
                    cls_text = f"!! {r['class_name']}  (not in class list)"
                    tags.append("badclass")
                    bad_cls += 1
                    if not msg:
                        msg = problem
            de_text = r["desc_de"]
            pend = wb.pending_suggestions(rnum) if (create and st != core.OK) else []
            if pend:
                tags = [t for t in tags if t not in ("ERROR", "badclass")] + ["pending_de"]   # yellow, not red
                if "desc_de" in pend:
                    de_text = f"? {de_text}  (suggestion)"
                if "class_name" in pend:
                    cls_text = f"? {cls_text}  (suggestion)"
                if st == "ERROR" and "SUGGESTION" in (r["out_message"] or ""):
                    st = "CHECK"
                pending_de += 1
            self.tree.insert("", "end", iid=str(rnum), tags=tags, values=(
                rnum, "Y" if create else "N", r["desc_en"], de_text, cls_text, r["out_matnr"], st, msg))
        info = f"{todo} part(s) waiting   ·   {done} done"
        if err:
            info += f"   ·   {err} need attention (double-click a row)"
        if bad_cls:
            info += f"   ·   {bad_cls} WRONG CLASS - fix column F in Excel"
        if pending_de:
            info += f"   ·   {pending_de} row(s) with suggestions to check (yellow)"
        info += f"   ·   {wb.class_note}" if classes is not None else "   ·   !! CLASS LIST NOT FOUND"
        self.parts_info.config(text=info, foreground="#c5221f" if (bad_cls or classes is None) else "")

    def show_message(self, _event=None):
        sel = self.tree.selection()
        if sel:
            v = self.tree.item(sel[0], "values")
            messagebox.showinfo(f"Row {v[0]} - {v[2]}", f"German: {v[3]}\nClass: {v[4]}\n\n{v[7] or 'No message.'}")

    # ------------------------------------------------------------- selection in the parts list
    def _selectable_parts(self):
        return [i for i in self.tree.get_children() if "skip" not in self.tree.item(i, "tags")]

    def select_all_parts(self):
        self.tree.selection_set(self._selectable_parts())

    def unselect_all_parts(self):
        self.tree.selection_remove(self.tree.selection())

    def _parts_selection_changed(self, _e=None):
        n, total = len(self.tree.selection()), len(self._selectable_parts())
        # some rows selected = run only those; none or all = normal run over every row marked Y
        self.only_selected.set(0 < n < total)
        self.sel_lbl.config(text=(f"{n} of {total} selected - only these will run" if 0 < n < total
                                  else f"all {total} selected" if n and n >= total else ""))

    def import_quotes(self):
        """Filled To-fill file(s) -> Parts sheet of the current file."""
        ps = filedialog.askopenfilenames(title="Choose the filled 'To fill' file(s) (To_fill_....xlsx)",
                                         filetypes=[("Excel", "*.xlsx")], initialdir=str(self._work_dir()))
        if ps:
            self.import_fill_files([Path(p) for p in ps])

    def accept_de(self):
        sel = [int(i) for i in self.tree.selection() if "pending_de" in self.tree.item(i, "tags")]
        if not sel:
            messagebox.showinfo(APP_TITLE, "Select the yellow rows first (Ctrl+click for several).\n"
                                           "Check the German text and the class before accepting.")
            return
        p = Path(self.path_var.get())
        if self._file_locked(p):
            messagebox.showwarning(APP_TITLE, "The Excel file is open in Excel. Close it first.")
            return
        def clean(t):
            return t.replace("? ", "", 1).replace("(suggestion)", "").strip()
        texts = "\n".join(f"  Row {i}: {clean(self.tree.item(str(i), 'values')[3])}   |   {clean(self.tree.item(str(i), 'values')[4])}"
                          for i in sel[:12])
        if not messagebox.askyesno(APP_TITLE, f"Accept these suggestions (German text | class)?\n\n{texts}\n\n"
                                              "The description cannot be changed in SAP after saving."):
            return
        n = core.accept_suggestions(p, sel)
        self.refresh_parts()
        self.status.set(f"{n} suggestion(s) accepted.")

    # ------------------------------------------------------------------ run
    def _file_locked(self, p: Path) -> bool:
        try:
            with open(p, "r+b"):
                return False
        except PermissionError:
            return True
        except OSError:
            return False

    def start(self):
        p = Path(self.path_var.get())
        if not p.exists():
            messagebox.showwarning(APP_TITLE, "Choose the Excel file first (step 1).")
            return
        if self._file_locked(p):
            messagebox.showwarning(APP_TITLE, "The Excel file is open in Excel.\n\nSave and close it, then click Start again.")
            return
        rows = None
        if self.only_selected.get():
            sel = self.tree.selection()
            if not sel:
                messagebox.showwarning(APP_TITLE, "Select one or more rows in the list (Ctrl+click for several).")
                return
            rows = ",".join(sel)
        mode = self.mode.get()
        system = self.system.get()
        if mode != "check":                                   # run plan before anything touches SAP
            n = len(rows.split(",")) if rows else sum(
                1 for i in self.tree.get_children() if "skip" not in self.tree.item(i, "tags")
                and self.tree.item(i, "values")[6] != core.OK)
            what = {"check_sap": "search SAP for duplicates (nothing is created)",
                    "test": "fill all screens, then cancel (nothing is created)",
                    "review": "CREATE parts - you confirm each part before it is saved",
                    "auto": "CREATE parts - fully automatic, no stop before saving"}[mode]
            creates = mode in ("review", "auto")
            text = (f"SAP system:  {system}  ({'PRODUCTION - real SAP numbers' if system == 'P50' else 'test system'})\n"
                    f"Excel:  {p.name}\nRows:  {'selected rows ' + rows if rows else f'all open rows (up to {n})'}\n"
                    f"Action:  {what}\n\n")
            if creates and system == "P50":
                ok = messagebox.askyesno(APP_TITLE, text + "This creates REAL material numbers in P50.\n"
                                         "Descriptions can't be changed after saving.\n\nContinue?", icon="warning")
            elif creates or mode == "test" or system == "P50":
                ok = messagebox.askokcancel(APP_TITLE, text + "Continue?")
            else:
                ok = True
            if not ok:
                return
        self._save_settings()
        args = Namespace(excel=str(p), validate=(mode == "check"), dry_run=(mode == "test"),
                         confirm=(mode == "review"), rows=rows, stop_on_error=False,
                         connection=0, session=0, pause=0.0, debug=self.detail.get(),
                         confirm_cb=self._confirm_from_worker, should_stop=self.stop_flag.is_set,
                         review_valuation=False, check_sap=(mode == "check_sap"), system=system)
        self.stop_flag.clear()
        self._clear_log()
        self._set_running(True)
        self.worker = threading.Thread(target=self._work, args=(args,), daemon=True)
        self.worker.start()

    def _system_changed(self):
        sysname = self.system.get()
        self.system_lbl.config(text="test system - numbers are not real" if sysname == "C48"
                               else "!! PRODUCTION - every saved part gets a real SAP number")
        self.title(f"{APP_TITLE}  -  version {core.VERSION} ({core.VERSION_DATE})  -  SAP {sysname}")

    def stop(self):
        self.stop_flag.set()
        self.stop_btn.config(state="disabled")
        self.status.set("Stopping after the current part ...")

    def _set_running(self, running: bool):
        self.start_btn.config(state="disabled" if running else "normal")
        self.stop_btn.config(state="normal" if running else "disabled")
        if running:
            self.progress.start(12)
            self.status.set("Working ... please don't use SAP while the tool is running.")
        else:
            self.progress.stop()

    def _work(self, args):
        """Runs in a background thread. SAP COM objects are created in this thread."""
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except ImportError:
            pass
        logger = logging.getLogger("sap_sp")
        logger.setLevel(logging.DEBUG if args.debug else logging.INFO)
        fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S")
        qh = QueueLogHandler(self.q)
        qh.setFormatter(fmt)
        qh.setLevel(logging.DEBUG if args.debug else logging.INFO)
        self.last_log = Path(args.excel).with_name(f"sap_run_{dt.datetime.now():%Y%m%d_%H%M}.log")
        fh = logging.FileHandler(self.last_log, encoding="utf-8")
        fh.setFormatter(fmt)
        logger.handlers = [qh, fh]
        logger.propagate = False
        core.ASK_PASSWORD = self._password_from_worker
        result, error = None, None
        try:
            result = core.process(args)
        except SystemExit as exc:
            error = str(exc) if str(exc) not in ("1", "None") else "Please fix the problems listed in the log."
        except Exception as exc:
            error = f"{exc}"
            logger.debug(traceback.format_exc())
        finally:
            fh.close()
            self.q.put(("done", result, error))

    # --- worker -> main thread questions (the worker waits for the answer)
    def _ask_main(self, kind, *payload):
        ev, box = threading.Event(), {}
        self.q.put(("ask", kind, payload, ev, box))
        ev.wait()
        return box.get("answer")

    def _confirm_from_worker(self, what):
        return self._ask_main("confirm", what)

    def _password_from_worker(self, prompt):
        return self._ask_main("password", prompt)

    def _review_dialog(self, what) -> str:
        win = tk.Toplevel(self)
        win.title("Check in SAP")
        win.attributes("-topmost", True)
        win.resizable(False, False)
        answer = {"v": "stop"}
        first, _, rest = what.partition("\n")
        ttk.Label(win, text=first, font=("Segoe UI Semibold", 12)).pack(padx=20, pady=(16, 2), anchor="w")
        if rest:
            ttk.Label(win, text=rest, font=("Segoe UI", 11), foreground="#1a5fb4").pack(padx=20, pady=(0, 8), anchor="w")
        ttk.Label(win, text="Switch to SAP and check the screens.\nThen come back and choose:",
                  justify="left").pack(padx=20, anchor="w")
        bf = ttk.Frame(win)
        bf.pack(padx=20, pady=16)

        def done(v):
            answer["v"] = v
            win.destroy()
        ttk.Button(bf, text="Save in SAP", style="Start.TButton", command=lambda: done("save")).pack(side="left", padx=4)
        ttk.Button(bf, text="Skip this part", command=lambda: done("skip")).pack(side="left", padx=4)
        ttk.Button(bf, text="Stop", command=lambda: done("stop")).pack(side="left", padx=4)
        win.protocol("WM_DELETE_WINDOW", lambda: done("stop"))
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.transient(self)
        win.grab_set()
        self.wait_window(win)
        return answer["v"]

    # ------------------------------------------------------------- polling
    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                kind = item[0]
                if kind == "log":
                    self._append_log(item[1], item[2])
                elif kind == "ask":
                    _, what, payload, ev, box = item
                    if what == "confirm":
                        self.status.set("Waiting for you: check the part in SAP.")
                        box["answer"] = self._review_dialog(payload[0])
                        self.status.set("Working ...")
                    else:
                        box["answer"] = simpledialog.askstring("SAP logon", payload[0], show="*", parent=self)
                    ev.set()
                elif kind == "done":
                    self._finished(item[1], item[2])
                elif kind == "qmsg":
                    self.status.set(item[1])
                elif kind == "qdone":
                    self.progress.stop()
                    if item[2]:
                        self.status.set("Reading the PDFs failed.")
                        messagebox.showerror(APP_TITLE, f"Reading the PDFs failed:\n{item[2]}")
                    else:
                        self.load_quotes(Path(item[1]))
                        self.status.set(f"Quotes read - tick the lines you want and click 'Transfer'. ({Path(item[1]).name})")
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _append_log(self, level, text):
        self.log_txt.config(state="normal")
        tag = level if level in ("ERROR", "WARNING") else ("OKLINE" if "created" in text or "Finished" in text else "")
        self.log_txt.insert("end", text + "\n", tag)
        self.log_txt.see("end")
        self.log_txt.config(state="disabled")

    def _clear_log(self):
        self.log_txt.config(state="normal")
        self.log_txt.delete("1.0", "end")
        self.log_txt.config(state="disabled")

    def _finished(self, result, error):
        self._set_running(False)
        self.refresh_parts()
        if error:
            self.status.set("Stopped with a problem - see the log.")
            messagebox.showerror(APP_TITLE, error)
            return
        if result is None:
            self.status.set("Done.")
            return
        mode = self.mode.get()
        if mode == "check":
            msg = f"Excel check finished: {result['ready']} part(s) ready for SAP."
            if result.get("invalid") == 0:
                msg += "\nNo problems found."
            bad = sum(1 for i in self.tree.get_children() if self.tree.item(i, "values")[6] == "ERROR")
            if bad:
                msg += f"\n{bad} row(s) have problems - see the Message column (double-click a row)."
        elif mode == "check_sap":
            msg = (f"SAP duplicate check finished. Nothing was created.\n"
                   f"{result.get('duplicates', 0)} part(s) already exist in SAP (orange rows).")
            if result.get("invalid"):
                msg += f"\n{result['invalid']} row(s) have wrong data (red rows)."
        elif mode == "test":
            msg = "Test run finished. Nothing was saved in SAP.\nRows marked DRYRUN went through every screen."
        else:
            msg = f"Finished: {result['ok']} part(s) created, {result['errors']} with errors."
            if result.get("invalid"):
                msg += f"\n{result['invalid']} row(s) were NOT started because of wrong data (e.g. class)."
            if result.get("duplicates"):
                msg += f"\n{result['duplicates']} row(s) NOT created - they already exist in SAP (orange)."
            if result["errors"] or result.get("invalid"):
                msg += "\nDouble-click a red row to see why, fix the Excel and click Start again."
        self.status.set(msg.splitlines()[0])
        messagebox.showinfo(APP_TITLE, msg)

    def open_log(self):
        logs = sorted(Path(self.path_var.get() or HERE).parent.glob("sap_run_*.log"))
        target = self.last_log if self.last_log and self.last_log.exists() else (logs[-1] if logs else None)
        if target is None:
            messagebox.showinfo(APP_TITLE, "No log file yet.")
        elif hasattr(os, "startfile"):
            os.startfile(target)
        else:
            subprocess.Popen(["xdg-open", str(target)])

    def _on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(APP_TITLE, "The tool is still working in SAP. Close anyway?\n"
                                                  "(The current part may stay half-filled in SAP.)"):
                return
        self._save_settings()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
