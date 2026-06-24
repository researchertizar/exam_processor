"""
=============================================================
  gui.py — Graphical User Interface (Tkinter)
  COMPLETE REWRITE — all style/export/processing bugs fixed
=============================================================
"""

import sys
import threading
import logging
from pathlib import Path
from typing import Optional

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import pandas as pd

from core import ExamProcessor, safe_export, ProcessingResult

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────
# THEME
# ─────────────────────────────────────────────────────────

COLORS = {
    "bg":        "#1a1a2e",
    "bg2":       "#16213e",
    "accent":    "#e94560",
    "accent_h":  "#ff6b81",
    "green":     "#2ecc71",
    "yellow":    "#f39c12",
    "red":       "#e74c3c",
    "fg":        "#ecf0f1",
    "fg_dim":    "#95a5a6",
    "input_bg":  "#1e2a4a",
    "input_fg":  "#ecf0f1",
    "row_alt":   "#1e2a4a",
    "header":    "#0f3460",
    "border":    "#2c3e6d",
}


# ─────────────────────────────────────────────────────────
# WIDGETS
# ─────────────────────────────────────────────────────────

class StyledFrame(tk.Frame):
    def __init__(self, parent, **kw):
        kw.setdefault("bg", COLORS["bg"])
        super().__init__(parent, **kw)


class FilePicker(StyledFrame):
    """File selection with entry + browse + status."""

    def __init__(self, parent, label, **kw):
        super().__init__(parent, **kw)
        self.path_var = tk.StringVar(value="")

        tk.Label(
            self, text=label, font=("Segoe UI", 10, "bold"),
            bg=COLORS["bg"], fg=COLORS["fg"], anchor="w",
        ).pack(fill="x", pady=(0, 4))

        row = tk.Frame(self, bg=COLORS["bg"])
        row.pack(fill="x")

        self.entry = tk.Entry(
            row, textvariable=self.path_var,
            font=("Consolas", 10),
            bg=COLORS["input_bg"], fg=COLORS["input_fg"],
            insertbackground=COLORS["fg"], relief="flat",
        )
        self.entry.pack(side="left", fill="x",
                        expand=True, ipady=6, padx=(0, 4))

        tk.Button(
            row, text="Browse", font=("Segoe UI", 9, "bold"),
            bg=COLORS["accent"], fg="white",
            activebackground=COLORS["accent_h"],
            relief="flat", cursor="hand2", padx=16, pady=5,
            command=self._browse,
        ).pack(side="right")

        self.status = tk.Label(
            self, text="No file selected", font=("Segoe UI", 8),
            bg=COLORS["bg"], fg=COLORS["fg_dim"], anchor="w",
        )
        self.status.pack(fill="x", pady=(2, 0))

    def _browse(self):
        p = filedialog.askopenfilename(filetypes=[
            ("Excel/CSV", "*.xlsx *.xls *.csv"), ("All", "*.*"),
        ])
        if p:
            self.path_var.set(p)
            try:
                sz = Path(p).stat().st_size
                s = f"{sz/1024:.1f} KB" if sz < 1048576 else f"{sz/1048576:.1f} MB"
                self.status.config(
                    text=f"  {Path(p).name} ({s})", fg=COLORS["green"])
            except Exception:
                self.status.config(
                    text=f"  {Path(p).name}", fg=COLORS["green"])

    def get(self) -> str:
        return self.path_var.get().strip()


class LogView(StyledFrame):
    """Scrollable colored log text."""

    def __init__(self, parent, **kw):
        super().__init__(parent, **kw)

        tk.Label(
            self, text="Log", font=("Segoe UI", 10, "bold"),
            bg=COLORS["bg"], fg=COLORS["fg"], anchor="w",
        ).pack(fill="x", pady=(0, 4))

        self.txt = scrolledtext.ScrolledText(
            self, font=("Consolas", 9),
            bg=COLORS["input_bg"], fg=COLORS["input_fg"],
            insertbackground=COLORS["fg"],
            relief="flat", height=8, state="disabled", wrap="word",
        )
        self.txt.pack(fill="both", expand=True)

        for tag, color in [
            ("ok", COLORS["fg"]), ("good", COLORS["green"]),
            ("warn", COLORS["yellow"]), ("err", COLORS["red"]),
            ("head", COLORS["accent"]),
        ]:
            self.txt.tag_configure(tag, foreground=color)

    def log(self, msg, tag="ok"):
        self.txt.config(state="normal")
        self.txt.insert("end", msg + "\n", tag)
        self.txt.see("end")
        self.txt.config(state="disabled")

    def clear(self):
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.config(state="disabled")


class DataTable(StyledFrame):
    """Treeview with scrollbars and status bar."""

    def __init__(self, parent, **kw):
        super().__init__(parent, **kw)
        self.df = None

        box = tk.Frame(self, bg=COLORS["bg"])
        box.pack(fill="both", expand=True)

        vs = ttk.Scrollbar(box, orient="vertical")
        hs = ttk.Scrollbar(box, orient="horizontal")

        self.tree = ttk.Treeview(
            box, style="Custom.Treeview",
            yscrollcommand=vs.set, xscrollcommand=hs.set, show="headings",
        )

        vs.config(command=self.tree.yview)
        hs.config(command=self.tree.xview)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        box.grid_rowconfigure(0, weight=1)
        box.grid_columnconfigure(0, weight=1)

        self.info = tk.Label(
            self, text="No data", font=("Segoe UI", 8),
            bg=COLORS["bg"], fg=COLORS["fg_dim"], anchor="w",
        )
        self.info.pack(fill="x", pady=(4, 0))

    def load(self, df, title=""):
        self.df = df
        self.tree.delete(*self.tree.get_children())

        cols = list(df.columns)
        self.tree["columns"] = cols

        for c in cols:
            self.tree.heading(c, text=str(c))
            w = max(len(str(c)), df[c].astype(
                str).str.len().max() if len(df) else 0)
            self.tree.column(c, width=min(max(w * 8, 70), 240), minwidth=50)

        for i, (_, row) in enumerate(df.iterrows()):
            vals = []
            for v in row:
                if pd.isna(v):
                    vals.append("")
                elif isinstance(v, float) and v == int(v):
                    vals.append(str(int(v)))
                else:
                    vals.append(str(v))
            tag = ("alt",) if i % 2 == 0 else ()
            self.tree.insert("", "end", values=vals, tags=tag)

        self.tree.tag_configure("alt", background=COLORS["row_alt"])
        self.info.config(
            text=f"  {title}: {len(df)} rows" if title else f"  {len(df)} rows")

    def clear(self):
        self.tree.delete(*self.tree.get_children())
        self.df = None
        self.info.config(text="No data")


# ─────────────────────────────────────────────────────────
# MAIN APP
# ─────────────────────────────────────────────────────────

class App:

    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Exam Results Corrector & Analyzer")
        self.root.geometry("1200x880")
        self.root.minsize(1000, 700)
        self.root.configure(bg=COLORS["bg"])

        try:
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

        self.result: Optional[ProcessingResult] = None

        # ── Central style setup (runs ONCE) ──
        self.style = ttk.Style()
        self.style.theme_use("clam")
        self._setup_styles()
        self._build()

    def _setup_styles(self):
        s = self.style

        s.configure("TNotebook", background=COLORS["bg"], borderwidth=0)
        s.configure("TNotebook.Tab",
                    background=COLORS["bg2"], foreground=COLORS["fg"],
                    padding=[14, 6], font=("Segoe UI", 9, "bold"))
        s.map("TNotebook.Tab",
              background=[("selected", COLORS["accent"])],
              foreground=[("selected", "white")])

        s.configure("Custom.Horizontal.TProgressbar",
                    troughcolor=COLORS["input_bg"],
                    background=COLORS["accent"], borderwidth=0)

        s.configure("Custom.Treeview",
                    background=COLORS["input_bg"],
                    foreground=COLORS["fg"],
                    fieldbackground=COLORS["input_bg"],
                    borderwidth=0, font=("Segoe UI", 9), rowheight=26)
        s.configure("Custom.Treeview.Heading",
                    background=COLORS["header"],
                    foreground=COLORS["fg"],
                    font=("Segoe UI", 9, "bold"), borderwidth=0)
        s.map("Custom.Treeview",
              background=[("selected", COLORS["accent"])],
              foreground=[("selected", "white")])

    def _build(self):
        # ── Header ──
        hdr = StyledFrame(self.root, bg=COLORS["bg2"])
        hdr.pack(fill="x")

        tk.Label(hdr, text="EXAM RESULTS CORRECTOR & ANALYZER",
                 font=("Segoe UI", 16, "bold"),
                 bg=COLORS["bg2"], fg=COLORS["fg"]).pack(pady=(12, 2))
        tk.Label(hdr, text="Correct roll numbers  |  Filter all-exam attendees  |  Count passed  |  Rank by score",
                 font=("Segoe UI", 9),
                 bg=COLORS["bg2"], fg=COLORS["fg_dim"]).pack(pady=(0, 10))

        # ── Notebook ──
        body = StyledFrame(self.root)
        body.pack(fill="both", expand=True, padx=12, pady=8)

        self.nb = ttk.Notebook(body)
        self.nb.pack(fill="both", expand=True)

        # Tab 0: Config
        cfg = StyledFrame(self.nb)
        self.nb.add(cfg, text="  Configuration  ")
        self._build_config(cfg)

        # Tab 1-5: Results tabs
        self.tab_summary = DataTable(self.nb)
        self.nb.add(self.tab_summary, text="  All 4 Exams Summary  ")

        self.tab_partial = DataTable(self.nb)
        self.nb.add(self.tab_partial, text="  Partial Attendance  ")

        self.tab_corrected = DataTable(self.nb)
        self.nb.add(self.tab_corrected, text="  Corrected Results  ")

        self.tab_log_table = DataTable(self.nb)
        self.nb.add(self.tab_log_table, text="  Corrections Log  ")

        self.tab_unmatched = DataTable(self.nb)
        self.nb.add(self.tab_unmatched, text="  Unmatched  ")

        # ── Status bar ──
        bar = StyledFrame(self.root, bg=COLORS["bg2"])
        bar.pack(fill="x")

        self.status_lbl = tk.Label(
            bar, text="  Ready  -  Select files and click Process",
            font=("Segoe UI", 9), bg=COLORS["bg2"], fg=COLORS["fg_dim"], anchor="w",
        )
        self.status_lbl.pack(fill="x", padx=12, pady=4)

    def _build_config(self, parent):
        canvas = tk.Canvas(parent, bg=COLORS["bg"], highlightthickness=0)
        sb = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        frame = StyledFrame(canvas)

        frame.bind("<Configure>", lambda e: canvas.configure(
            scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=frame, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        def _wheel(e):
            canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")
        canvas.bind_all("<MouseWheel>", _wheel)

        c = frame

        # ── Files ──
        s1 = StyledFrame(c)
        s1.pack(fill="x", padx=8, pady=(8, 4))

        tk.Label(s1, text="FILE SELECTION", font=("Segoe UI", 11, "bold"),
                 bg=COLORS["bg"], fg=COLORS["accent"]).pack(anchor="w", pady=(0, 8))

        self.picker_test = FilePicker(s1, "Test Results File")
        self.picker_test.pack(fill="x", pady=4)

        self.picker_reg = FilePicker(s1, "Roll Number Register")
        self.picker_reg.pack(fill="x", pady=4)

        of = StyledFrame(s1)
        of.pack(fill="x", pady=4)
        tk.Label(of, text="Output File Name", font=("Segoe UI", 10, "bold"),
                 bg=COLORS["bg"], fg=COLORS["fg"]).pack(fill="x", pady=(0, 4))
        self.out_var = tk.StringVar(value="corrected_results_analysis.xlsx")
        tk.Entry(of, textvariable=self.out_var, font=("Consolas", 10),
                 bg=COLORS["input_bg"], fg=COLORS["input_fg"], relief="flat").pack(fill="x", ipady=6)

        # ── Options ──
        s2 = StyledFrame(c)
        s2.pack(fill="x", padx=8, pady=4)

        tk.Label(s2, text="OPTIONS", font=("Segoe UI", 11, "bold"),
                 bg=COLORS["bg"], fg=COLORS["accent"]).pack(anchor="w", pady=(0, 8))

        g = StyledFrame(s2)
        g.pack(fill="x")

        tk.Label(g, text="Sheet names (comma-sep, blank=auto):", font=("Segoe UI", 9),
                 bg=COLORS["bg"], fg=COLORS["fg"]).grid(row=0, column=0, sticky="w", pady=2)
        self.sheets_var = tk.StringVar()
        tk.Entry(g, textvariable=self.sheets_var, font=("Consolas", 10),
                 bg=COLORS["input_bg"], fg=COLORS["input_fg"],
                 relief="flat", width=40).grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=2, ipady=4)

        tk.Label(g, text="Fuzzy threshold (0-100):", font=("Segoe UI", 9),
                 bg=COLORS["bg"], fg=COLORS["fg"]).grid(row=1, column=0, sticky="w", pady=2)
        self.fuzzy_var = tk.IntVar(value=85)
        tk.Spinbox(g, from_=0, to=100, textvariable=self.fuzzy_var, font=("Consolas", 10),
                   bg=COLORS["input_bg"], fg=COLORS["input_fg"],
                   relief="flat", width=10).grid(row=1, column=1, sticky="w", padx=(8, 0), pady=2, ipady=4)

        self.fuzzy_on = tk.BooleanVar(value=True)
        tk.Checkbutton(g, text="Enable fuzzy matching", variable=self.fuzzy_on,
                       font=("Segoe UI", 9), bg=COLORS["bg"], fg=COLORS["fg"],
                       selectcolor=COLORS["input_bg"],
                       activebackground=COLORS["bg"],
                       activeforeground=COLORS["fg"]).grid(row=2, column=0, columnspan=2, sticky="w", pady=2)

        tk.Label(g, text="Pass marks (blank=auto 40%):", font=("Segoe UI", 9),
                 bg=COLORS["bg"], fg=COLORS["fg"]).grid(row=3, column=0, sticky="w", pady=2)
        self.pass_var = tk.StringVar()
        tk.Entry(g, textvariable=self.pass_var, font=("Consolas", 10),
                 bg=COLORS["input_bg"], fg=COLORS["input_fg"],
                 relief="flat", width=10).grid(row=3, column=1, sticky="w", padx=(8, 0), pady=2, ipady=4)

        g.grid_columnconfigure(1, weight=1)

        # ── Column overrides ──
        s3 = StyledFrame(c)
        s3.pack(fill="x", padx=8, pady=4)

        tk.Label(s3, text="COLUMN OVERRIDES (blank=auto-detect)",
                 font=("Segoe UI", 11, "bold"),
                 bg=COLORS["bg"], fg=COLORS["accent"]).pack(anchor="w", pady=(0, 8))

        ov = StyledFrame(s3)
        ov.pack(fill="x")

        self.col_vars = {}

        tk.Label(ov, text="Test File:", font=("Segoe UI", 9, "bold"),
                 bg=COLORS["bg"], fg=COLORS["fg_dim"]).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))

        for i, (lbl, key) in enumerate([
            ("Roll", "test_roll"), ("Name", "test_name"),
            ("Phone", "test_phone"), ("Marks", "test_marks"),
            ("Exam", "test_exam"),
        ], 1):
            tk.Label(ov, text=f"  {lbl}:", font=("Segoe UI", 9),
                     bg=COLORS["bg"], fg=COLORS["fg"]).grid(row=i, column=0, sticky="e", pady=2)
            v = tk.StringVar()
            self.col_vars[key] = v
            tk.Entry(ov, textvariable=v, font=("Consolas", 10),
                     bg=COLORS["input_bg"], fg=COLORS["input_fg"],
                     relief="flat", width=25).grid(row=i, column=1, sticky="w", padx=(8, 0), pady=2, ipady=3)

        tk.Label(ov, text="Register File:", font=("Segoe UI", 9, "bold"),
                 bg=COLORS["bg"], fg=COLORS["fg_dim"]).grid(row=0, column=2, columnspan=2, sticky="w", pady=(0, 4), padx=(20, 0))

        for i, (lbl, key) in enumerate([
            ("Roll", "reg_roll"), ("Name", "reg_name"),
            ("Phone", "reg_phone"), ("Sub Group", "reg_subgroup"),
            ("Contact", "reg_contact"),
        ], 1):
            tk.Label(ov, text=f"  {lbl}:", font=("Segoe UI", 9),
                     bg=COLORS["bg"], fg=COLORS["fg"]).grid(row=i, column=2, sticky="e", pady=2, padx=(20, 0))
            v = tk.StringVar()
            self.col_vars[key] = v
            tk.Entry(ov, textvariable=v, font=("Consolas", 10),
                     bg=COLORS["input_bg"], fg=COLORS["input_fg"],
                     relief="flat", width=25).grid(row=i, column=3, sticky="w", padx=(8, 0), pady=2, ipady=3)

        # ── Buttons + progress ──
        s4 = StyledFrame(c)
        s4.pack(fill="x", padx=8, pady=8)

        br = StyledFrame(s4)
        br.pack(fill="x")

        self.btn_go = tk.Button(
            br, text="  >>  PROCESS  ", font=("Segoe UI", 13, "bold"),
            bg=COLORS["accent"], fg="white",
            activebackground=COLORS["accent_h"],
            relief="flat", cursor="hand2", padx=30, pady=8,
            command=self._go,
        )
        self.btn_go.pack(side="left", padx=(0, 12))

        self.btn_export = tk.Button(
            br, text="  Export to Excel  ", font=("Segoe UI", 10, "bold"),
            bg=COLORS["green"], fg="white",
            activebackground="#27ae60",
            relief="flat", cursor="hand2", padx=16, pady=6,
            state="disabled", command=self._export,
        )
        self.btn_export.pack(side="left")

        self.prog = tk.DoubleVar(value=0)
        ttk.Progressbar(s4, variable=self.prog, maximum=100,
                        style="Custom.Horizontal.TProgressbar").pack(fill="x", pady=(8, 4))

        self.prog_lbl = tk.Label(s4, text="Ready", font=("Segoe UI", 9),
                                 bg=COLORS["bg"], fg=COLORS["fg_dim"])
        self.prog_lbl.pack(anchor="w")

        # ── Log ──
        s5 = StyledFrame(c)
        s5.pack(fill="both", expand=True, padx=8, pady=4)
        self.log = LogView(s5)
        self.log.pack(fill="both", expand=True)

    # ─────────────────────────────────────
    # PROCESSING
    # ─────────────────────────────────────

    def _on_progress(self, msg, pct):
        self.root.after(0, self._update_ui, msg, pct)

    def _update_ui(self, msg, pct):
        self.prog.set(pct * 100)
        self.prog_lbl.config(text=msg)
        tag = "ok"
        if pct >= 1.0:
            tag = "good"
        elif "error" in msg.lower() or "fail" in msg.lower():
            tag = "err"
        elif "warn" in msg.lower():
            tag = "warn"
        self.log.log(f"  {msg}", tag)

    def _go(self):
        test_f = self.picker_test.get()
        reg_f = self.picker_reg.get()

        if not test_f:
            messagebox.showwarning("Missing", "Select the Test Results file.")
            return
        if not reg_f:
            messagebox.showwarning(
                "Missing", "Select the Roll Number Register file.")
            return
        if not Path(test_f).exists():
            messagebox.showerror("Not Found", f"File not found:\n{test_f}")
            return
        if not Path(reg_f).exists():
            messagebox.showerror("Not Found", f"File not found:\n{reg_f}")
            return

        pass_marks = None
        pm = self.pass_var.get().strip()
        if pm:
            try:
                pass_marks = float(pm)
                if pass_marks < 0:
                    messagebox.showwarning(
                        "Invalid", "Pass marks cannot be negative.")
                    return
            except ValueError:
                messagebox.showwarning(
                    "Invalid", "Pass marks must be a number.")
                return

        # Disable UI
        self.btn_go.config(state="disabled", text="  Processing...  ")
        self.btn_export.config(state="disabled")
        self.log.clear()
        self.prog.set(0)

        for t in [self.tab_summary, self.tab_partial, self.tab_corrected,
                  self.tab_log_table, self.tab_unmatched]:
            t.clear()
        self.result = None

        # Gather options
        sheets = None
        s = self.sheets_var.get().strip()
        if s:
            sheets = [x.strip() for x in s.split(",") if x.strip()]

        tc = {}
        rc = {}
        for k, v in self.col_vars.items():
            val = v.get().strip()
            if val:
                if k.startswith("test_"):
                    tc[k.replace("test_", "")] = val
                elif k.startswith("reg_"):
                    rc[k.replace("reg_", "")] = val

        fuzzy = 101 if not self.fuzzy_on.get() else self.fuzzy_var.get()

        def worker():
            try:
                proc = ExamProcessor(
                    test_file=test_f, register_file=reg_f,
                    test_sheets=sheets, test_columns=tc,
                    register_columns=rc, fuzzy_threshold=fuzzy,
                    pass_marks=pass_marks, progress_callback=self._on_progress,
                )
                res = proc.process()
                self.root.after(0, self._done, res)
            except Exception as e:
                self.root.after(0, self._fail, str(e))

        threading.Thread(target=worker, daemon=True).start()

    def _done(self, result: ProcessingResult):
        self.result = result
        self.btn_go.config(state="normal", text="  >>  PROCESS  ")

        if not result.success:
            self.log.log(f"\n  FAILED: {result.error}", "err")
            self.status_lbl.config(text="  Failed", fg=COLORS["red"])
            messagebox.showerror("Failed", result.error)
            return

        self.log.log("\n  Done!", "good")

        # Stats
        s = result.stats
        self.log.log(f"  Test rows      : {s.get('test_rows', '?')}", "head")
        self.log.log(
            f"  Register rows  : {s.get('register_rows', '?')}", "head")
        self.log.log(f"  Matched        : {s.get('matched', '?')}", "ok")
        self.log.log(f"  Rolls corrected: {s.get('corrected', '?')}", "ok")
        self.log.log(f"  Unmatched      : {s.get('unmatched', '?')}", "warn")
        self.log.log(f"  Exams found    : {s.get('exam_names', '?')}", "ok")
        self.log.log(
            f"  All-exam count : {s.get('all_exam_attendees', '?')}", "good")
        self.log.log(
            f"  Pass thresholds: {s.get('pass_thresholds', '?')}", "ok")

        # Load tables
        if result.summary_df is not None and not result.summary_df.empty:
            self.tab_summary.load(result.summary_df, "All 4 Exams Summary")
            n = len(result.summary_df)
            self.log.log(f"\n  {n} students attended ALL exams", "good")

        if result.partial_df is not None and not result.partial_df.empty:
            self.tab_partial.load(result.partial_df, "Partial Attendance")

        if result.corrected_df is not None:
            self.tab_corrected.load(result.corrected_df, "Corrected Results")

        if result.corrections_log is not None:
            self.tab_log_table.load(result.corrections_log, "Corrections")

        if result.unmatched_df is not None:
            self.tab_unmatched.load(result.unmatched_df, "Unmatched")

        self.nb.select(1)
        self.btn_export.config(state="normal")

        self.status_lbl.config(
            text=f"  Done  |  {s.get('all_exam_attendees', 0)} in all exams  |  "
            f"{s.get('corrected', 0)} corrected  |  {s.get('unmatched', 0)} unmatched",
            fg=COLORS["green"],
        )

    def _fail(self, msg):
        self.btn_go.config(state="normal", text="  >>  PROCESS  ")
        self.log.log(f"\n  ERROR: {msg}", "err")
        self.status_lbl.config(text="  Error", fg=COLORS["red"])
        messagebox.showerror("Error", msg)

    # ─────────────────────────────────────
    # EXPORT (uses safe_export with lock handling)
    # ─────────────────────────────────────

    def _export(self):
        if not self.result or not self.result.success:
            messagebox.showwarning("No Data", "Process data first.")
            return

        default_name = self.out_var.get().strip() or "corrected_results_analysis.xlsx"

        save_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=Path(default_name).name,
            title="Save As",
        )
        if not save_path:
            return

        self.log.log(f"\n  Exporting to: {save_path}...", "ok")

        # Build sheets dict
        sheets = {}
        if self.result.summary_df is not None and not self.result.summary_df.empty:
            sheets["All 4 Exams Summary"] = self.result.summary_df
        if self.result.partial_df is not None and not self.result.partial_df.empty:
            sheets["Partial Attendance"] = self.result.partial_df
        if self.result.corrected_df is not None:
            sheets["Corrected Results"] = self.result.corrected_df
        if self.result.corrections_log is not None:
            sheets["Corrections Log"] = self.result.corrections_log
        if self.result.unmatched_df is not None:
            sheets["Unmatched"] = self.result.unmatched_df

        ok, msg = safe_export(sheets, save_path)

        if ok:
            self.log.log(f"  Saved: {msg}", "good")
            messagebox.showinfo("Exported", f"Saved to:\n{msg}")
        else:
            self.log.log(f"  Export failed: {msg}", "err")
            messagebox.showerror("Export Failed", f"Error:\n{msg}")

    def run(self):
        self.root.mainloop()


# ─────────────────────────────────────────────────────────
# ENTRY
# ─────────────────────────────────────────────────────────

def run_gui():
    App().run()


if __name__ == "__main__":
    run_gui()
