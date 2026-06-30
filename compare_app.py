"""Macro VBA Compare - Tkinter UI (AGC theme, sidebar layout).

Run:  python compare_app.py

Layout:
  Header  : AGC red bar with title
  Toolbar : choose Excel | Compare All | progress
  Left    : file list with filter (All / Diff / Error) + search box + counter
  Right   : module dropdown + status | side-by-side diff (C vs D) | log panel

C[QC] = Master Macro (the reference). D[PD] = the file being checked.
"""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, font, ttk

from compare_engine import Job, compare_files, load_jobs
from email_sender import load_config

DEFAULT_XLSX = "Compare Macro-VBV program.xlsx"

# ---- AGC Microglass palette (blue) --------------------------------------- #
ACCENT = "#0072CE"        # AGC blue primary
ACCENT_DARK = "#00529B"   # hover / pressed
ACCENT_TINT = "#E3F0FB"   # selected row / soft fill
ACCENT_SOFT = "#CDE4F7"   # light text on the blue header
BG = "#F4F6F8"             # window background
CARD = "#FFFFFF"           # panels
BORDER = "#E1E4E8"
INK = "#1F2329"            # primary text
MUTED = "#6B7280"          # secondary text
OK_GREEN = "#1E7D34"
WARN_AMBER = "#B8860B"
DIFF_RED = "#C0392B"       # 'different' status / emphasis (stays red)

# diff highlight colours
BG_DIFF = "#FFD6D6"   # replaced line
BG_DEL = "#FFE3C2"    # line only in C
BG_INS = "#D6ECFF"    # line only in D
BG_PAD = "#EEF0F2"    # padding (no counterpart on this side)

STATUS_ICON = {"same": "OK", "diff": "DIFF", "error": "ERR", "pending": "-"}
STATUS_FG = {"same": OK_GREEN, "diff": DIFF_RED, "error": WARN_AMBER, "pending": MUTED}


class CompareApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("AGC Microglass - Macro VBA Compare")
        self.geometry("1340x840")
        self.minsize(1040, 620)
        self.configure(bg=BG)

        self.jobs: list[Job] = []
        self.excel_path: str = ""
        self.results: dict[int, object] = {}     # job index -> FileResult
        self._module_by_label: dict[str, object] = {}
        self._queue: "queue.Queue" = queue.Queue()
        self._worker: threading.Thread | None = None
        self.email_cfg = load_config(
            os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.ini"))

        self.ui_font = font.Font(family="Segoe UI", size=10)
        self.ui_bold = font.Font(family="Segoe UI", size=10, weight="bold")
        self.title_font = font.Font(family="Segoe UI Semibold", size=15)
        self.mono = font.Font(family="Consolas", size=10)

        self._setup_style()
        self._build_header()
        self._build_toolbar()

        body = ttk.Panedwindow(self, orient="horizontal")
        body.pack(fill="both", expand=True, padx=12, pady=(0, 12))
        self._build_sidebar(body)
        self._build_detail(body)

        default = os.path.join(os.path.dirname(os.path.abspath(__file__)), DEFAULT_XLSX)
        if os.path.exists(default):
            self._load_excel(default)

    # ------------------------------------------------------------------ #
    #  theme
    # ------------------------------------------------------------------ #
    def _setup_style(self):
        st = ttk.Style(self)
        st.theme_use("clam")

        st.configure(".", background=BG, foreground=INK, font=self.ui_font)
        st.configure("TFrame", background=BG)
        st.configure("Card.TFrame", background=CARD, relief="flat")
        st.configure("TLabel", background=BG, foreground=INK)
        st.configure("Card.TLabel", background=CARD, foreground=INK)
        st.configure("Muted.TLabel", background=BG, foreground=MUTED)
        st.configure("CardMuted.TLabel", background=CARD, foreground=MUTED)
        st.configure("ColHead.TLabel", background="#ECEFF3", foreground=MUTED,
                     font=self.ui_bold, padding=6, anchor="center")

        # buttons
        st.configure("TButton", padding=(12, 6), font=self.ui_font,
                     background="#FFFFFF", foreground=INK, bordercolor=BORDER, relief="flat")
        st.map("TButton",
               background=[("active", "#F0F1F3"), ("pressed", "#E6E8EB")],
               bordercolor=[("active", ACCENT)])
        st.configure("Accent.TButton", background=ACCENT, foreground="white",
                     font=self.ui_bold, bordercolor=ACCENT, padding=(14, 6))
        st.map("Accent.TButton",
               background=[("active", ACCENT_DARK), ("pressed", ACCENT_DARK),
                           ("disabled", "#A9CDEC")],
               foreground=[("disabled", "#FFFFFF")])

        # segmented filter (Toolbutton-style radios)
        st.configure("Seg.TRadiobutton", background=CARD, foreground=INK,
                     padding=(12, 4), font=self.ui_font, anchor="center", relief="flat")
        st.map("Seg.TRadiobutton",
               background=[("selected", ACCENT), ("active", ACCENT_TINT)],
               foreground=[("selected", "white")])

        # entry / combobox
        st.configure("TEntry", fieldbackground=CARD, bordercolor=BORDER, padding=4)
        st.configure("TCombobox", fieldbackground=CARD, bordercolor=BORDER, padding=4)
        st.map("TCombobox", fieldbackground=[("readonly", CARD)])

        # progressbar
        st.configure("TProgressbar", background=ACCENT, troughcolor="#E6E8EB",
                     bordercolor=BORDER, thickness=10)

        # treeview
        st.configure("Treeview", background=CARD, fieldbackground=CARD, foreground=INK,
                     rowheight=27, font=self.ui_font, bordercolor=BORDER, borderwidth=0)
        st.configure("Treeview.Heading", background="#ECEFF3", foreground=MUTED,
                     font=self.ui_bold, relief="flat", padding=6)
        st.map("Treeview.Heading", background=[("active", "#E1E4E8")])
        st.map("Treeview",
               background=[("selected", ACCENT_TINT)],
               foreground=[("selected", INK)])

        st.configure("Vertical.TScrollbar", background="#D8DBE0", troughcolor=BG,
                     bordercolor=BG, arrowcolor=MUTED)
        st.configure("Horizontal.TScrollbar", background="#D8DBE0", troughcolor=BG,
                     bordercolor=BG, arrowcolor=MUTED)

    # ------------------------------------------------------------------ #
    #  header
    # ------------------------------------------------------------------ #
    def _build_header(self):
        bar = tk.Frame(self, bg=ACCENT, height=52)
        bar.pack(fill="x")
        bar.pack_propagate(False)
        tk.Label(bar, text="AGC", bg=ACCENT, fg="white",
                 font=font.Font(family="Segoe UI", size=17, weight="bold")).pack(side="left", padx=(16, 6))
        tk.Label(bar, text="Microglass", bg=ACCENT, fg=ACCENT_SOFT,
                 font=font.Font(family="Segoe UI", size=15)).pack(side="left", padx=(0, 10))
        tk.Frame(bar, bg="white", width=1, height=24).pack(side="left", pady=14)
        tk.Label(bar, text="Macro VBA Compare", bg=ACCENT, fg="white",
                 font=self.title_font).pack(side="left", padx=12)
        tk.Label(bar, text="C[QC] Master  vs  D[PD] Checked", bg=ACCENT, fg=ACCENT_SOFT,
                 font=self.ui_font).pack(side="right", padx=16)

    def _build_toolbar(self):
        bar = ttk.Frame(self, padding=(12, 10))
        bar.pack(fill="x")
        ttk.Button(bar, text="Choose Excel...", command=self._choose_excel).pack(side="left")
        self.excel_label = ttk.Label(bar, text="(no file)", style="Muted.TLabel")
        self.excel_label.pack(side="left", padx=12)
        ttk.Button(bar, text="Compare All", style="Accent.TButton",
                   command=self._start_compare_all).pack(side="left", padx=6)
        self.compare_btn = bar.winfo_children()[-1]
        self.compare_btn.configure(state="disabled")
        self.export_btn = ttk.Button(bar, text="Export Report...", command=self._export_report, state="disabled")
        self.export_btn.pack(side="left", padx=6)
        self.progress = ttk.Progressbar(bar, length=200, mode="determinate")
        self.progress.pack(side="left", padx=12)
        self.status_label = ttk.Label(bar, text="", style="Muted.TLabel")
        self.status_label.pack(side="left", padx=6)

        # email (auto-send after Compare All when DIFF/ERROR found)
        ttk.Button(bar, text="Settings...", command=self._open_settings).pack(side="right", padx=(6, 0))
        self.to_label = ttk.Label(bar, text="", style="Muted.TLabel")
        self.to_label.pack(side="right", padx=6)
        self._update_to_label()

    # ------------------------------------------------------------------ #
    #  sidebar (file list)
    # ------------------------------------------------------------------ #
    def _build_sidebar(self, parent):
        outer = ttk.Frame(parent, style="Card.TFrame", padding=10)

        self.filter_var = tk.StringVar(value="All")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._refresh_list())

        ttk.Label(outer, text="FILES", style="CardMuted.TLabel", font=self.ui_bold).pack(anchor="w")

        seg = ttk.Frame(outer, style="Card.TFrame")
        seg.pack(fill="x", pady=(6, 6))
        for name in ("All", "Diff", "Error"):
            ttk.Radiobutton(seg, text=name, value=name, variable=self.filter_var,
                            style="Seg.TRadiobutton", command=self._refresh_list).pack(side="left", padx=(0, 4))

        srch = ttk.Frame(outer, style="Card.TFrame")
        srch.pack(fill="x", pady=(0, 6))
        ttk.Entry(srch, textvariable=self.search_var).pack(side="left", fill="x", expand=True)

        cols = ("status", "process", "file")
        self.tree = ttk.Treeview(outer, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("status", text="St")
        self.tree.heading("process", text="Process")
        self.tree.heading("file", text="File Name")
        self.tree.column("status", width=48, anchor="center", stretch=False)
        self.tree.column("process", width=112, anchor="w", stretch=False)
        self.tree.column("file", width=232, anchor="w")
        for s, fg in STATUS_FG.items():
            self.tree.tag_configure(f"st_{s}", foreground=fg)
        self.tree.tag_configure("odd", background="#FAFBFC")
        self.tree.tag_configure("even", background=CARD)
        ysb = ttk.Scrollbar(outer, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        ysb.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self._on_row_select)

        self.counter = ttk.Label(outer, text="", style="CardMuted.TLabel")
        self.counter.pack(fill="x", pady=(8, 0), side="bottom")

        parent.add(outer, weight=1)

    # ------------------------------------------------------------------ #
    #  detail (diff + log)
    # ------------------------------------------------------------------ #
    def _build_detail(self, parent):
        right = ttk.Frame(parent)
        vpane = ttk.Panedwindow(right, orient="vertical")
        vpane.pack(fill="both", expand=True)

        diff_area = ttk.Frame(vpane, style="Card.TFrame", padding=10)
        head = ttk.Frame(diff_area, style="Card.TFrame")
        head.pack(fill="x", pady=(0, 8))
        ttk.Label(head, text="Module", style="CardMuted.TLabel", font=self.ui_bold).pack(side="left")
        self.module_cb = ttk.Combobox(head, state="readonly", width=42)
        self.module_cb.pack(side="left", padx=8)
        self.module_cb.bind("<<ComboboxSelected>>", self._on_module_select)
        self.detail_title = ttk.Label(head, text="", style="CardMuted.TLabel")
        self.detail_title.pack(side="left", padx=12)

        sbs = ttk.Frame(diff_area, style="Card.TFrame")
        sbs.pack(fill="both", expand=True)
        ttk.Label(sbs, text="C [QC]  -  Master (reference)", style="ColHead.TLabel").grid(row=0, column=0, sticky="ew", padx=(0, 1))
        ttk.Label(sbs, text="D [PD]  -  Checked", style="ColHead.TLabel").grid(row=0, column=1, sticky="ew")
        self.text_c = self._make_code_text(sbs)
        self.text_d = self._make_code_text(sbs)
        self.text_c.grid(row=1, column=0, sticky="nsew", padx=(0, 1))
        self.text_d.grid(row=1, column=1, sticky="nsew")
        vsb = ttk.Scrollbar(sbs, orient="vertical", command=self._yview_both)
        vsb.grid(row=1, column=2, sticky="ns")
        hsb = ttk.Scrollbar(sbs, orient="horizontal", command=self._xview_both)
        hsb.grid(row=2, column=0, columnspan=2, sticky="ew")
        for t in (self.text_c, self.text_d):
            t.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        sbs.rowconfigure(1, weight=1)
        sbs.columnconfigure(0, weight=1)
        sbs.columnconfigure(1, weight=1)
        vpane.add(diff_area, weight=3)

        log_area = ttk.Frame(vpane, style="Card.TFrame", padding=10)
        ttk.Label(log_area, text="LOG  -  where it differs",
                  style="CardMuted.TLabel", font=self.ui_bold).pack(anchor="w", pady=(0, 6))
        lf = ttk.Frame(log_area, style="Card.TFrame")
        lf.pack(fill="both", expand=True)
        self.log_text = tk.Text(lf, wrap="word", font=self.mono, height=8, state="disabled",
                                bg="#FBFCFD", fg=INK, relief="flat", padx=8, pady=6,
                                highlightthickness=1, highlightbackground=BORDER)
        self.log_text.tag_configure("h", foreground=ACCENT, font=font.Font(family="Consolas", size=10, weight="bold"))
        lsb = ttk.Scrollbar(lf, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=lsb.set)
        self.log_text.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        vpane.add(log_area, weight=1)

        parent.add(right, weight=3)

    def _make_code_text(self, parent) -> tk.Text:
        t = tk.Text(parent, wrap="none", font=self.mono, width=10, undo=False,
                    state="disabled", bg=CARD, fg=INK, relief="flat",
                    padx=6, pady=4, highlightthickness=1, highlightbackground=BORDER,
                    selectbackground=ACCENT_TINT)
        t.tag_configure("replace", background=BG_DIFF)
        t.tag_configure("delete", background=BG_DEL)
        t.tag_configure("insert", background=BG_INS)
        t.tag_configure("pad", background=BG_PAD)
        t.tag_configure("ln", foreground=MUTED)
        t.bind("<MouseWheel>", self._on_wheel)
        return t

    # ------------------------------------------------------------------ #
    #  synced scrolling
    # ------------------------------------------------------------------ #
    def _yview_both(self, *a):
        self.text_c.yview(*a)
        self.text_d.yview(*a)

    def _xview_both(self, *a):
        self.text_c.xview(*a)
        self.text_d.xview(*a)

    def _on_wheel(self, event):
        delta = int(-event.delta / 120)
        self.text_c.yview_scroll(delta, "units")
        self.text_d.yview_scroll(delta, "units")
        return "break"

    # ------------------------------------------------------------------ #
    #  excel loading
    # ------------------------------------------------------------------ #
    def _choose_excel(self):
        path = filedialog.askopenfilename(
            title="Choose Excel", filetypes=[("Excel", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if path:
            self._load_excel(path)

    def _load_excel(self, path: str):
        try:
            self.jobs = load_jobs(path)
        except Exception as e:  # noqa: BLE001
            self.status_label.config(text=f"Cannot load Excel: {e}")
            return
        self.excel_path = path
        self.excel_label.config(text=f"{os.path.basename(path)}  -  {len(self.jobs)} rows")
        self.results.clear()
        self._clear_detail()
        self._refresh_list()
        self.compare_btn.config(state="normal" if self.jobs else "disabled")
        self.status_label.config(text="Ready - click Compare All, or click a file to compare just that one")

    # ------------------------------------------------------------------ #
    #  list rendering / filtering
    # ------------------------------------------------------------------ #
    def _status_of(self, idx: int) -> str:
        res = self.results.get(idx)
        return res.status if res is not None else "pending"

    def _refresh_list(self):
        self.tree.delete(*self.tree.get_children())
        flt = self.filter_var.get()
        needle = self.search_var.get().strip().lower()
        n_diff = n_err = 0
        shown = 0
        for idx, job in enumerate(self.jobs):
            status = self._status_of(idx)
            if status == "diff":
                n_diff += 1
            elif status == "error":
                n_err += 1
            if flt == "Diff" and status != "diff":
                continue
            if flt == "Error" and status != "error":
                continue
            if needle and needle not in job.file_name.lower() and needle not in job.process.lower():
                continue
            stripe = "odd" if shown % 2 else "even"
            self.tree.insert("", "end", iid=str(idx),
                             values=(STATUS_ICON[status], job.process, job.file_name),
                             tags=(stripe, f"st_{status}"))
            shown += 1
        self.counter.config(
            text=f"{n_diff} diff   /   {n_err} error   /   {len(self.jobs)} total      (showing {shown})"
        )
        self.export_btn.config(state="normal" if self.results else "disabled")

    # ------------------------------------------------------------------ #
    #  compare all (background thread)
    # ------------------------------------------------------------------ #
    def _start_compare_all(self):
        if self._worker and self._worker.is_alive():
            return
        self.compare_btn.config(state="disabled")
        self.progress.config(maximum=len(self.jobs), value=0)
        self._worker = threading.Thread(target=self._compare_all_worker, daemon=True)
        self._worker.start()
        self.after(80, self._drain_queue)

    def _compare_all_worker(self):
        for i, job in enumerate(self.jobs):
            res = compare_files(job.path_c, job.path_d)
            self._queue.put((i, res))
        self._queue.put(("done", None))

    def _drain_queue(self):
        dirty = False
        try:
            while True:
                key, res = self._queue.get_nowait()
                if key == "done":
                    self.compare_btn.config(state="normal")
                    self.status_label.config(text="Compare All finished")
                    self._refresh_list()
                    self._auto_send_email()
                    return
                self.results[key] = res
                self.progress.config(value=key + 1)
                self.status_label.config(text=f"Comparing... {key + 1}/{len(self.jobs)}")
                dirty = True
        except queue.Empty:
            pass
        if dirty:
            self._refresh_list()
        self.after(120, self._drain_queue)

    # ------------------------------------------------------------------ #
    #  row selection -> detail
    # ------------------------------------------------------------------ #
    def _on_row_select(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        res = self.results.get(idx)
        if res is None:
            self.status_label.config(text=f"Comparing {self.jobs[idx].file_name}...")
            self.update_idletasks()
            res = compare_files(self.jobs[idx].path_c, self.jobs[idx].path_d)
            self.results[idx] = res
            self.status_label.config(text="")
            self._refresh_list()
            self.tree.selection_set(str(idx))   # keep selection after refresh
        self._show_result(res)

    def _show_result(self, res):
        self._set_log(res.log_text)
        if res.status == "error":
            self.module_cb.config(values=[])
            self.module_cb.set("")
            self._render_module(None)
            return
        labels, self._module_by_label = [], {}
        first_diff = None
        for m in res.modules:
            mark = {"same": "OK", "diff": "DIFF", "only_c": "C only", "only_d": "D only"}[m.status]
            label = f"[{mark}] {m.name}"
            labels.append(label)
            self._module_by_label[label] = m
            if first_diff is None and m.status != "same":
                first_diff = label
        self.module_cb.config(values=labels)
        target = first_diff or (labels[0] if labels else "")
        self.module_cb.set(target)
        self._render_module(self._module_by_label.get(target))

    def _on_module_select(self, _event=None):
        self._render_module(self._module_by_label.get(self.module_cb.get()))

    def _render_module(self, module):
        self.text_c.config(state="normal")
        self.text_d.config(state="normal")
        self.text_c.delete("1.0", "end")
        self.text_d.delete("1.0", "end")
        if module is None:
            self.detail_title.config(text="")
        else:
            self.detail_title.config(text=f"status: {module.status}    {len(module.rows)} rows")
            for tag, c_no, c_txt, d_no, d_txt in module.rows:
                self._insert_row(self.text_c, c_no, c_txt, tag)
                self._insert_row(self.text_d, d_no, d_txt, tag)
        self.text_c.config(state="disabled")
        self.text_d.config(state="disabled")

    def _insert_row(self, widget: tk.Text, lineno, text, tag):
        no = f"{lineno:>4}" if lineno is not None else "    "
        start = widget.index("end-1c")
        widget.insert("end", f"{no} | {text}\n")
        line_index = int(start.split(".")[0])
        # grey line-number gutter
        widget.tag_add("ln", f"{line_index}.0", f"{line_index}.6")
        if tag != "equal":
            visual = "pad" if lineno is None else tag
            widget.tag_add(visual, f"{line_index}.0", f"{line_index}.end+1c")

    def _set_log(self, content: str):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        for line in content.splitlines():
            if line.startswith("#"):
                self.log_text.insert("end", line + "\n", "h")
            else:
                self.log_text.insert("end", line + "\n")
        self.log_text.config(state="disabled")

    # ------------------------------------------------------------------ #
    #  email (auto-send after Compare All when DIFF/ERROR found)
    # ------------------------------------------------------------------ #
    def _auto_send_email(self):
        import tempfile
        from report_export import build_report, render_html, export_report
        from email_sender import build_message, make_subject, send_message

        n_diff = sum(1 for r in self.results.values() if r.status == "diff")
        n_err = sum(1 for r in self.results.values() if r.status == "error")
        if n_diff == 0 and n_err == 0:
            self.status_label.config(text="Compare All finished - all match, no email sent")
            return

        recipients = self._recipients()
        if not recipients:
            self.status_label.config(text=f"DIFF {n_diff}/ERROR {n_err} - no email (add recipients in Settings)")
            return

        try:
            user = __import__("getpass").getuser()
        except Exception:  # noqa: BLE001
            user = os.environ.get("USERNAME", "unknown")
        source = os.path.basename(self.excel_path) if self.excel_path else "compare"

        data = build_report(self.jobs, self.results, source=source, user=user)
        html_body = render_html(data)

        tmp = tempfile.mkdtemp(prefix="macrocheck_")
        stamp = __import__("datetime").datetime.now().strftime("%Y%m%d_%H%M")
        base = os.path.splitext(source)[0]
        html_path = os.path.join(tmp, f"{base}_report_{stamp}.html")
        xlsx_path = os.path.join(tmp, f"{base}_report_{stamp}.xlsx")
        export_report(html_path, self.jobs, self.results, source, user)
        export_report(xlsx_path, self.jobs, self.results, source, user)

        subject = make_subject(self.email_cfg, data)
        msg = build_message(self.email_cfg, recipients, subject, html_body,
                            attachments=[html_path, xlsx_path])

        self.status_label.config(text=f"Sending report to {len(recipients)} recipient(s)...")
        self.update_idletasks()
        try:
            send_message(self.email_cfg, msg)
        except Exception as e:  # noqa: BLE001
            self.status_label.config(text=f"Email failed: {e}")
            return
        self.status_label.config(
            text=f"Report emailed to {', '.join(recipients)}  (DIFF {n_diff} / ERROR {n_err})")

    def _recipients(self):
        return list(self.email_cfg.default_to)

    def _update_to_label(self):
        to = self.email_cfg.default_to
        if not to:
            self.to_label.config(text="Email: (no recipient)")
        elif len(to) <= 2:
            self.to_label.config(text="Email: " + ", ".join(to))
        else:
            self.to_label.config(text=f"Email: {to[0]} +{len(to) - 1} more")

    def _open_settings(self):
        SettingsDialog(self, self.email_cfg, self._on_settings_saved)

    def _on_settings_saved(self):
        from email_sender import save_config
        save_config(self.email_cfg, os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "config.ini"))
        self._update_to_label()
        self.status_label.config(text="Settings saved")

    # ------------------------------------------------------------------ #
    #  export report
    # ------------------------------------------------------------------ #
    def _export_report(self):
        if not self.results:
            self.status_label.config(text="Nothing to export - run Compare All first")
            return
        import getpass
        from report_export import export_report

        base = os.path.splitext(os.path.basename(self.excel_path or "compare"))[0]
        default_name = f"{base}_report_{__import__('datetime').datetime.now():%Y%m%d_%H%M}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Export Report", defaultextension=".xlsx", initialfile=default_name,
            filetypes=[("Excel", "*.xlsx"), ("HTML", "*.html")],
        )
        if not path:
            return
        try:
            user = getpass.getuser()
        except Exception:  # noqa: BLE001
            user = os.environ.get("USERNAME", "unknown")
        try:
            data = export_report(path, self.jobs, self.results,
                                 source=os.path.basename(self.excel_path), user=user)
        except Exception as e:  # noqa: BLE001
            self.status_label.config(text=f"Export failed: {e}")
            return
        self.status_label.config(
            text=f"Report saved: {os.path.basename(path)}  "
                 f"({data.n_diff} diff / {data.n_error} error / {data.n_total} total)"
        )
        try:
            os.startfile(os.path.dirname(os.path.abspath(path)))  # open containing folder
        except Exception:  # noqa: BLE001
            pass

    def _clear_detail(self):
        self.module_cb.config(values=[])
        self.module_cb.set("")
        self._render_module(None)
        self._set_log("")


class SettingsDialog(tk.Toplevel):
    """Manage email recipients (add/remove each) and SMTP settings.

    On Save it mutates the shared EmailConfig in place and calls on_save,
    which persists it to config.ini.
    """

    def __init__(self, master, cfg, on_save):
        super().__init__(master)
        self.cfg = cfg
        self.on_save = on_save
        self.title("Settings - Email & SMTP")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.transient(master)

        wrap = ttk.Frame(self, padding=16)
        wrap.pack(fill="both", expand=True)

        # ---- recipients ----
        ttk.Label(wrap, text="RECIPIENTS", font=master.ui_bold).grid(row=0, column=0, sticky="w")
        ttk.Label(wrap, text="People who receive the report when DIFF/ERROR is found",
                  style="Muted.TLabel").grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 6))

        listfr = ttk.Frame(wrap)
        listfr.grid(row=2, column=0, columnspan=3, sticky="ew")
        self.listbox = tk.Listbox(listfr, height=6, width=46, font=master.ui_font,
                                  bg=CARD, relief="flat", highlightthickness=1,
                                  highlightbackground=BORDER, selectbackground=ACCENT_TINT,
                                  selectforeground=INK, activestyle="none")
        lsb = ttk.Scrollbar(listfr, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=lsb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        for addr in cfg.default_to:
            self.listbox.insert("end", addr)
        self.listbox.bind("<Double-Button-1>", lambda e: self._edit_selected())

        addfr = ttk.Frame(wrap)
        addfr.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(6, 2))
        self.email_entry = ttk.Entry(addfr, width=34)
        self.email_entry.pack(side="left", fill="x", expand=True)
        self.email_entry.bind("<Return>", lambda e: self._add())
        ttk.Button(addfr, text="Add", command=self._add).pack(side="left", padx=(6, 0))
        ttk.Button(addfr, text="Remove", command=self._remove).pack(side="left", padx=(6, 0))
        self.addr_err = ttk.Label(wrap, text="", style="Muted.TLabel")
        self.addr_err.grid(row=4, column=0, columnspan=3, sticky="w")

        ttk.Separator(wrap, orient="horizontal").grid(row=5, column=0, columnspan=3, sticky="ew", pady=12)

        # ---- SMTP ----
        ttk.Label(wrap, text="SMTP SERVER", font=master.ui_bold).grid(row=6, column=0, sticky="w")
        self.vars = {}
        fields = [
            ("host", "Host", cfg.host), ("port", "Port", str(cfg.port)),
            ("sender", "From", cfg.sender), ("sender_name", "From name", cfg.sender_name),
            ("user", "User", cfg.user), ("password", "Password", cfg.password),
        ]
        for i, (key, label, val) in enumerate(fields):
            r = 7 + i
            ttk.Label(wrap, text=label).grid(row=r, column=0, sticky="w", pady=2)
            var = tk.StringVar(value=val)
            self.vars[key] = var
            show = "*" if key == "password" else ""
            ttk.Entry(wrap, textvariable=var, width=36, show=show).grid(row=r, column=1, columnspan=2, sticky="ew", pady=2)
        ttk.Label(wrap, text="(leave User/Password blank for a relay with no login)",
                  style="Muted.TLabel").grid(row=13, column=0, columnspan=3, sticky="w", pady=(2, 0))

        # ---- buttons ----
        btns = ttk.Frame(wrap)
        btns.grid(row=14, column=0, columnspan=3, sticky="e", pady=(14, 0))
        ttk.Button(btns, text="Cancel", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Save", style="Accent.TButton", command=self._save).pack(side="right")

        wrap.columnconfigure(1, weight=1)
        self.update_idletasks()
        self.grab_set()
        self.email_entry.focus_set()

    @staticmethod
    def _valid(addr: str) -> bool:
        return "@" in addr and "." in addr.split("@")[-1] and " " not in addr

    def _add(self):
        addr = self.email_entry.get().strip()
        if not addr:
            return
        if not self._valid(addr):
            self.addr_err.config(text=f"Invalid email: {addr}")
            return
        if addr in self.listbox.get(0, "end"):
            self.addr_err.config(text="Already in the list")
            return
        self.listbox.insert("end", addr)
        self.email_entry.delete(0, "end")
        self.addr_err.config(text="")

    def _remove(self):
        for i in reversed(self.listbox.curselection()):
            self.listbox.delete(i)

    def _edit_selected(self):
        sel = self.listbox.curselection()
        if not sel:
            return
        addr = self.listbox.get(sel[0])
        self.listbox.delete(sel[0])
        self.email_entry.delete(0, "end")
        self.email_entry.insert(0, addr)
        self.email_entry.focus_set()

    def _save(self):
        try:
            port = int(self.vars["port"].get().strip() or "25")
        except ValueError:
            self.addr_err.config(text="Port must be a number")
            return
        self.cfg.default_to = list(self.listbox.get(0, "end"))
        self.cfg.host = self.vars["host"].get().strip()
        self.cfg.port = port
        self.cfg.sender = self.vars["sender"].get().strip()
        self.cfg.sender_name = self.vars["sender_name"].get().strip()
        self.cfg.user = self.vars["user"].get().strip()
        self.cfg.password = self.vars["password"].get()
        self.on_save()
        self.destroy()


if __name__ == "__main__":
    CompareApp().mainloop()
