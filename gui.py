"""
Open Project — TPM  (Desktop GUI)
Offline version — no internet required.
"""
import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

SUBFOLDERS = [
    "E1_Quotation",
    "E2_Source-Data",
    "E3_Outsource",
    "E4_Feedback",
    "E5_To_DTP",
    "E6_Translation",
    "E7_Others",
    "E8_Finish",
]


class OpenProjectApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Open Project — TPM")
        self.root.geometry("780x640")
        self.root.minsize(650, 500)
        self.root.configure(bg="#f0f2f5")
        self.rows = []
        self._build_ui()
        self._add_rows(3)

    # ── UI construction ──────────────────────────────────────────────
    def _build_ui(self):
        self._apply_style()

        # ── Header
        hdr = tk.Frame(self.root, bg="#1a237e", height=56)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text="Open Project  —  TPM",
                 font=("Segoe UI", 14, "bold"), bg="#1a237e", fg="white"
                 ).pack(side=tk.LEFT, padx=20, pady=12)
        tk.Label(hdr, text="Create project folder structures",
                 font=("Segoe UI", 9), bg="#1a237e", fg="#9fa8da"
                 ).pack(side=tk.LEFT)

        # ── Scrollable main area
        outer = tk.Frame(self.root, bg="#f0f2f5")
        outer.pack(fill=tk.BOTH, expand=True, padx=16, pady=14)

        # White card
        card = tk.Frame(outer, bg="white", relief="flat")
        card.pack(fill=tk.BOTH, expand=True)
        self.inner = tk.Frame(card, bg="white")
        self.inner.pack(fill=tk.BOTH, expand=True, padx=22, pady=18)

        # ── Save location
        self._label("SAVE LOCATION")
        path_row = tk.Frame(self.inner, bg="white")
        path_row.pack(fill=tk.X, pady=(4, 16))
        self.path_var = tk.StringVar(
            value=os.path.join(os.path.expanduser("~"), "Desktop", "Projects"))
        ttk.Entry(path_row, textvariable=self.path_var,
                  font=("Segoe UI", 10)).pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4)
        ttk.Button(path_row, text="Browse…",
                   command=self._browse).pack(side=tk.LEFT, padx=(6, 0))

        # ── Excel import strip
        self._label("IMPORT FROM EXCEL")
        strip = tk.Frame(self.inner, bg="#f3f4fd", relief="flat", bd=1)
        strip.pack(fill=tk.X, pady=(4, 16))

        tk.Label(strip, text="📊", font=("Segoe UI", 16),
                 bg="#f3f4fd").pack(side=tk.LEFT, padx=(12, 8), pady=8)
        lf = tk.Frame(strip, bg="#f3f4fd")
        lf.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=8)
        tk.Label(lf, text="Choose an Excel file to load all projects automatically",
                 font=("Segoe UI", 9), bg="#f3f4fd", fg="#333").pack(anchor="w")
        tk.Label(lf, text="Supported: .xlsx  .xlsm",
                 font=("Segoe UI", 8), bg="#f3f4fd", fg="#888").pack(anchor="w")
        ttk.Button(strip, text="Choose File",
                   command=self._import_excel).pack(side=tk.RIGHT, padx=12, pady=8)

        # ── Projects table header
        ph = tk.Frame(self.inner, bg="white")
        ph.pack(fill=tk.X, pady=(0, 2))
        self._label("PROJECTS", parent=ph, side=tk.LEFT)
        self.count_lbl = tk.Label(ph, text="", font=("Segoe UI", 8),
                                   bg="white", fg="#aaa")
        self.count_lbl.pack(side=tk.LEFT, padx=6)

        col_hdr = tk.Frame(self.inner, bg="white")
        col_hdr.pack(fill=tk.X)
        tk.Label(col_hdr, text="Project Number", font=("Segoe UI", 8, "bold"),
                 bg="white", fg="#666", width=22, anchor="w").pack(side=tk.LEFT)
        tk.Label(col_hdr, text="Project Name", font=("Segoe UI", 8, "bold"),
                 bg="white", fg="#666", anchor="w").pack(side=tk.LEFT)
        ttk.Separator(self.inner).pack(fill=tk.X, pady=(4, 0))

        # ── Scrollable rows area
        scroll_wrap = tk.Frame(self.inner, bg="white")
        scroll_wrap.pack(fill=tk.BOTH, expand=True, pady=(4, 0))

        self.canvas = tk.Canvas(scroll_wrap, bg="white", highlightthickness=0)
        vsb = ttk.Scrollbar(scroll_wrap, orient="vertical", command=self.canvas.yview)
        self.rows_frame = tk.Frame(self.canvas, bg="white")
        self.rows_frame.bind("<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=vsb.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.bind_all("<MouseWheel>",
            lambda e: self.canvas.yview_scroll(int(-1 * (e.delta / 120)), "units"))

        # ── Row action buttons
        btn_row = tk.Frame(self.inner, bg="white")
        btn_row.pack(fill=tk.X, pady=(10, 0))
        for text, cmd in [
            ("+ Add Row",    lambda: self._add_rows(1)),
            ("+ Add 5 Rows", lambda: self._add_rows(5)),
            ("Remove Empty", self._clear_empty),
            ("Clear All",    self._clear_all),
        ]:
            ttk.Button(btn_row, text=text, command=cmd).pack(side=tk.LEFT, padx=(0, 6))

        # ── Create button bar
        bar = tk.Frame(self.inner, bg="#f8f9ff", relief="flat", bd=1)
        bar.pack(fill=tk.X, pady=(14, 0))

        self.create_btn = tk.Button(
            bar, text="📁  Create Folders",
            font=("Segoe UI", 11, "bold"),
            bg="#2e7d32", fg="white", relief="flat", bd=0,
            padx=22, pady=10, cursor="hand2",
            command=self._create_folders,
            activebackground="#1b5e20", activeforeground="white")
        self.create_btn.pack(side=tk.LEFT, padx=16, pady=12)

        tk.Label(bar, text="Folders are created on this PC at the save location above.",
                 font=("Segoe UI", 8), bg="#f8f9ff", fg="#999"
                 ).pack(side=tk.LEFT, padx=(0, 16))

        # ── Results area
        self.results_frame = tk.Frame(self.inner, bg="white")
        self.results_frame.pack(fill=tk.X, pady=(14, 0))

    def _apply_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use("vista")
        except Exception:
            pass
        style.configure("TEntry",   padding=4, font=("Segoe UI", 10))
        style.configure("TButton",  font=("Segoe UI", 9), padding=5)

    def _label(self, text, parent=None, side=None):
        p = parent or self.inner
        kw = {"side": side} if side else {}
        tk.Label(p, text=text, font=("Segoe UI", 8, "bold"),
                 bg="white", fg="#888").pack(anchor="w", **kw)

    # ── Rows ─────────────────────────────────────────────────────────
    def _add_rows(self, n=1, data=None):
        pairs = data or [("", "")] * n
        for num_val, name_val in pairs:
            rf = tk.Frame(self.rows_frame, bg="white")
            rf.pack(fill=tk.X, pady=2)

            num_var  = tk.StringVar(value=num_val)
            name_var = tk.StringVar(value=name_val)

            num_e = ttk.Entry(rf, textvariable=num_var,  width=22, font=("Segoe UI", 10))
            num_e.pack(side=tk.LEFT, ipady=4, padx=(0, 4))
            name_e = ttk.Entry(rf, textvariable=name_var, font=("Segoe UI", 10))
            name_e.pack(side=tk.LEFT, fill=tk.X, expand=True, ipady=4, padx=(0, 4))

            row = {"frame": rf, "num": num_var, "name": name_var}
            self.rows.append(row)

            tk.Button(rf, text="✕", font=("Segoe UI", 9),
                      bg="white", fg="#bbb", relief="flat", bd=0, cursor="hand2",
                      command=lambda r=row: self._remove_row(r),
                      activebackground="#fce4e4", activeforeground="#e53935"
                      ).pack(side=tk.LEFT)

            for w in (num_e, name_e):
                w.bind("<MouseWheel>",
                    lambda e: self.canvas.yview_scroll(int(-1*(e.delta/120)), "units"))
                w.bind("<KeyRelease>", lambda e: self._update_count())

        self._refresh_canvas()
        self._update_count()

    def _remove_row(self, row):
        if len(self.rows) <= 1:
            row["num"].set(""); row["name"].set(""); return
        row["frame"].destroy()
        self.rows.remove(row)
        self._update_count()

    def _clear_empty(self):
        for r in [r for r in self.rows
                  if not r["num"].get().strip() and not r["name"].get().strip()]:
            if len(self.rows) > 1:
                r["frame"].destroy(); self.rows.remove(r)
        self._update_count()

    def _clear_all(self):
        for r in self.rows: r["frame"].destroy()
        self.rows.clear()
        self._add_rows(3)

    def _update_count(self):
        n = sum(1 for r in self.rows if r["num"].get().strip() or r["name"].get().strip())
        self.count_lbl.config(text=f"({n} project{'s' if n != 1 else ''})" if n else "")

    def _refresh_canvas(self):
        self.canvas.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    # ── Browse ───────────────────────────────────────────────────────
    def _browse(self):
        p = filedialog.askdirectory(title="Select Save Location")
        if p:
            self.path_var.set(p.replace("/", "\\"))

    # ── Excel import ─────────────────────────────────────────────────
    def _import_excel(self):
        try:
            import openpyxl
        except ImportError:
            messagebox.showerror("Missing Library",
                "openpyxl is required.\n\nRun:  pip install openpyxl")
            return

        path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")])
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
            rows = [[str(c) if c is not None else "" for c in row]
                    for row in ws.iter_rows(values_only=True)]
            if not rows:
                messagebox.showwarning("Empty File", "The Excel file has no data.")
                return
            self._column_dialog(rows[0], rows)
        except Exception as e:
            messagebox.showerror("Error", f"Could not read file:\n{e}")

    def _column_dialog(self, headers, rows):
        dlg = tk.Toplevel(self.root)
        dlg.title("Map Excel Columns")
        dlg.geometry("500x420")
        dlg.configure(bg="white")
        dlg.resizable(False, False)
        dlg.grab_set()
        self._center(dlg, 500, 420)

        f = tk.Frame(dlg, bg="white")
        f.pack(fill=tk.BOTH, expand=True, padx=24, pady=20)

        tk.Label(f, text="Map Excel Columns", font=("Segoe UI", 13, "bold"),
                 bg="white", fg="#1a237e").pack(anchor="w")
        tk.Label(f, text=f"{len(rows)-1} data row(s) found",
                 font=("Segoe UI", 9), bg="white", fg="#888").pack(anchor="w", pady=(2, 14))

        col_names = [f"{i+1}. {h}" if h else f"Column {i+1}" for i, h in enumerate(headers)]

        def guess(kws):
            for i, h in enumerate(headers):
                if any(k in str(h).lower() for k in kws): return i
            return 0

        ni_def  = guess(["number","no","num","id","code"])
        nmi_def = guess(["name","title","project","desc"])
        if ni_def == nmi_def: nmi_def = 1 if ni_def == 0 else 0

        for label_text, attr, default in [
            ("Project Number :", "num_cb",  ni_def),
            ("Project Name :",   "name_cb", nmi_def),
        ]:
            row = tk.Frame(f, bg="white")
            row.pack(fill=tk.X, pady=(0, 10))
            tk.Label(row, text=label_text, font=("Segoe UI", 10, "bold"),
                     bg="white", width=18, anchor="w").pack(side=tk.LEFT)
            cb = ttk.Combobox(row, values=col_names, state="readonly", width=30)
            cb.current(default)
            cb.pack(side=tk.LEFT)
            setattr(self, f"_dlg_{attr}", cb)

        skip_var = tk.BooleanVar(value=True)
        tk.Checkbutton(f, text="First row is a header (skip it)",
                       variable=skip_var, bg="white",
                       font=("Segoe UI", 9)).pack(anchor="w", pady=(0, 12))

        tk.Label(f, text="Preview  (first 3 rows)", font=("Segoe UI", 8, "bold"),
                 bg="white", fg="#888").pack(anchor="w")
        pf = tk.Frame(f, bg="#f5f5f5", relief="flat", bd=1)
        pf.pack(fill=tk.X, pady=(4, 14))
        prev_txt = tk.Text(pf, height=4, font=("Consolas", 9),
                           bg="#f5f5f5", relief="flat", state="disabled")
        prev_txt.pack(fill=tk.X, padx=8, pady=4)

        def refresh_preview(*_):
            ni  = self._dlg_num_cb.current()
            nmi = self._dlg_name_cb.current()
            start = 1 if skip_var.get() else 0
            prev_txt.config(state="normal")
            prev_txt.delete("1.0", tk.END)
            for row in rows[start:start+3]:
                nv  = row[ni]  if ni  < len(row) else ""
                nmv = row[nmi] if nmi < len(row) else ""
                prev_txt.insert(tk.END, f"  {nv:<22} {nmv}\n")
            prev_txt.config(state="disabled")

        self._dlg_num_cb.bind("<<ComboboxSelected>>", refresh_preview)
        self._dlg_name_cb.bind("<<ComboboxSelected>>", refresh_preview)
        skip_var.trace_add("write", refresh_preview)
        refresh_preview()

        def do_import():
            ni   = self._dlg_num_cb.current()
            nmi  = self._dlg_name_cb.current()
            start = 1 if skip_var.get() else 0
            data = []
            for row in rows[start:]:
                nv  = row[ni].strip()  if ni  < len(row) else ""
                nmv = row[nmi].strip() if nmi < len(row) else ""
                if nv or nmv: data.append((nv, nmv))
            if not data:
                messagebox.showwarning("No Data", "No project data found.", parent=dlg)
                return
            for r in self.rows: r["frame"].destroy()
            self.rows.clear()
            self._add_rows(data=data)
            dlg.destroy()

        btn_f = tk.Frame(f, bg="white")
        btn_f.pack(fill=tk.X)
        ttk.Button(btn_f, text="Cancel", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        tk.Button(btn_f, text="Import",
                  font=("Segoe UI", 10, "bold"), bg="#2e7d32", fg="white",
                  relief="flat", padx=16, pady=6, cursor="hand2",
                  command=do_import,
                  activebackground="#1b5e20", activeforeground="white"
                  ).pack(side=tk.RIGHT)

    def _center(self, win, w, h):
        rx, ry = self.root.winfo_x(), self.root.winfo_y()
        rw, rh = self.root.winfo_width(), self.root.winfo_height()
        win.geometry(f"+{rx + (rw - w)//2}+{ry + (rh - h)//2}")

    # ── Create folders ────────────────────────────────────────────────
    def _create_folders(self):
        base_dir = self.path_var.get().strip()
        if not base_dir:
            messagebox.showwarning("Missing Path", "Please enter a save location.")
            return

        projects = [(r["num"].get().strip(), r["name"].get().strip())
                    for r in self.rows
                    if r["num"].get().strip() and r["name"].get().strip()]
        if not projects:
            messagebox.showwarning("No Projects", "Please enter at least one project.")
            return

        try:
            os.makedirs(base_dir, exist_ok=True)
        except Exception as e:
            messagebox.showerror("Error", f"Cannot access folder:\n{e}")
            return

        created = exists = errors = 0
        details = []
        for num, name in projects:
            folder_name  = f"{num}_{name}"
            project_path = os.path.join(base_dir, folder_name)
            if os.path.exists(project_path):
                details.append(("exists", folder_name)); exists += 1; continue
            try:
                os.makedirs(project_path)
                for sub in SUBFOLDERS:
                    os.makedirs(os.path.join(project_path, sub))
                details.append(("created", folder_name)); created += 1
            except Exception as e:
                details.append(("error", f"{folder_name} — {e}")); errors += 1

        self._show_results(details, base_dir, created, exists, errors)

    # ── Results ───────────────────────────────────────────────────────
    def _show_results(self, details, base_dir, created, exists, errors):
        for w in self.results_frame.winfo_children():
            w.destroy()

        ttk.Separator(self.results_frame).pack(fill=tk.X, pady=(0, 10))

        summary = f"Done  —  {created} created  ·  {exists} already existed  ·  {errors} error(s)"
        tk.Label(self.results_frame, text=summary,
                 font=("Segoe UI", 9, "bold"), bg="white", fg="#1a237e").pack(anchor="w")
        tk.Label(self.results_frame, text=base_dir,
                 font=("Segoe UI", 8), bg="white", fg="#888").pack(anchor="w", pady=(0, 8))

        bg_map = {"created": "#e8f5e9", "exists": "#fff8e1", "error": "#fce4e4"}
        fg_map = {"created": "#2e7d32", "exists": "#f57f17", "error": "#c62828"}
        lbl_map = {"created": "CREATED", "exists": "EXISTS",  "error": "ERROR"}

        for status, folder in details:
            row = tk.Frame(self.results_frame, bg=bg_map.get(status, "#f5f5f5"))
            row.pack(fill=tk.X, pady=2)
            tk.Label(row, text=lbl_map.get(status, status),
                     font=("Consolas", 8, "bold"),
                     bg=fg_map.get(status, "#888"), fg="white",
                     padx=6, pady=2).pack(side=tk.LEFT, padx=(6, 8), pady=4)
            tk.Label(row, text=folder,
                     font=("Segoe UI", 9),
                     bg=bg_map.get(status, "#f5f5f5"), fg="#222"
                     ).pack(side=tk.LEFT, pady=4)

        self._refresh_canvas()
        if created:
            messagebox.showinfo("Done",
                f"{created} project folder{'s' if created > 1 else ''} created!\n\nLocation:\n{base_dir}")


# ── Entry point ───────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    OpenProjectApp(root)
    root.mainloop()
