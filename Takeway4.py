"""
Takeaway Price Manager
Connects to MS SQL Server and updates takeaway prices for selected article groups.
Requires: pip install pyodbc
"""

import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import threading
import math

try:
    import pyodbc
    PYODBC_AVAILABLE = True
except ImportError:
    PYODBC_AVAILABLE = False

# ─────────────────────────────────────────────
#  SQL BUILDERS
# ─────────────────────────────────────────────

def build_sql(mode: str, group_ids: list[int], overwrite: bool, pricelvl: int = 1) -> str:
    """
    mode: 'copy' | 'reduce' | 'reduce_round5'
    """
    groups_str = ", ".join(str(g) for g in group_ids)

    # ── price expressions ──────────────────────────────────────────────────────
    if mode == "copy":
        brutto_expr   = "p.amount"
        netto_expr    = "ROUND(p.amount / 1.06, 2)"
        tax_amt_expr  = "p.amount - ROUND(p.amount / 1.06, 2)"
    elif mode == "reduce":
        brutto_expr   = "ROUND(p.amount * 0.9464, 2)"
        netto_expr    = "ROUND(p.amount * 0.9464 / 1.06, 2)"
        tax_amt_expr  = "ROUND(p.amount * 0.9464, 2) - ROUND(p.amount * 0.9464 / 1.06, 2)"
    elif mode == "reduce_round5":
        brutto_expr   = "ROUND(p.amount * 0.9464, 0)"
        netto_expr    = "ROUND(ROUND(p.amount * 0.9464, 0) / 1.06, 2)"
        tax_amt_expr  = ("ROUND(p.amount * 0.9464, 0) "
                         "- ROUND(ROUND(p.amount * 0.9464, 0) / 1.06, 2)")
    else:
        raise ValueError(f"Unknown mode: {mode}")

    # ── SET clause ─────────────────────────────────────────────────────────────
    if overwrite:
        set_clause = f"""
    a.takeaway_brutto    = {brutto_expr},
    a.takeaway_netto     = {netto_expr},
    a.takeaway_taxamount = {tax_amt_expr},
    a.takeaway_taxrate   = 0.06,
    a.takeaway_taxid     = 2,
    a.istakeaway         = 1"""
    else:
        # Keep existing price if already set; always update tax to 6 %
        set_clause = f"""
    a.takeaway_brutto    = CASE
                               WHEN a.takeaway_brutto IS NULL OR a.takeaway_brutto = 0
                               THEN {brutto_expr}
                               ELSE a.takeaway_brutto
                           END,
    a.takeaway_netto     = CASE
                               WHEN a.takeaway_brutto IS NULL OR a.takeaway_brutto = 0
                               THEN {netto_expr}
                               ELSE ROUND(a.takeaway_brutto / 1.06, 2)
                           END,
    a.takeaway_taxamount = CASE
                               WHEN a.takeaway_brutto IS NULL OR a.takeaway_brutto = 0
                               THEN {tax_amt_expr}
                               ELSE a.takeaway_brutto - ROUND(a.takeaway_brutto / 1.06, 2)
                           END,
    a.takeaway_taxrate   = 0.06,
    a.takeaway_taxid     = 2,
    a.istakeaway         = 1"""

    sql = f"""UPDATE a
SET{set_clause}
FROM articles a
INNER JOIN prices p ON a.id = p.articleid
WHERE
    p.pricelvl      = {pricelvl}
    AND p.amount    IS NOT NULL
    AND a.groupid   IN ({groups_str})
    AND a.IsDeleted = 0;"""
    return sql


# ─────────────────────────────────────────────
#  MAIN APPLICATION
# ─────────────────────────────────────────────

class App(tk.Tk):
    # Colour palette
    BG        = "#1a1c22"
    PANEL     = "#22252e"
    ACCENT    = "#00c896"
    ACCENT2   = "#0099ff"
    WARN      = "#ff6b35"
    TEXT      = "#e8eaf0"
    MUTED     = "#7a7f94"
    BORDER    = "#2e3140"
    BTN_COPY   = "#00c896"
    BTN_REDUCE = "#0099ff"
    BTN_ROUND  = "#9b59ff"

    def __init__(self):
        super().__init__()
        self.title("Takeaway Price Manager")
        self.configure(bg=self.BG)
        self.resizable(True, True)
        self.minsize(900, 680)

        self._conn = None
        self._groups: list[dict] = []           # {id, name, checked}
        self._group_vars: list[tk.BooleanVar] = []

        self._build_ui()
        self.after(100, self._check_pyodbc)

    # ── PYODBC check ───────────────────────────────────────────────────────────
    def _check_pyodbc(self):
        if not PYODBC_AVAILABLE:
            self.log("⚠  pyodbc is not installed. Run:  pip install pyodbc", "warn")

    # ── UI construction ────────────────────────────────────────────────────────
    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        self._build_header()
        content = tk.Frame(self, bg=self.BG)
        content.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 16))
        content.columnconfigure(0, weight=0, minsize=320)
        content.columnconfigure(1, weight=1)
        content.rowconfigure(0, weight=1)

        self._build_left(content)
        self._build_right(content)

    def _build_header(self):
        hdr = tk.Frame(self, bg=self.PANEL, height=56)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.columnconfigure(1, weight=1)

        accent_bar = tk.Frame(hdr, bg=self.ACCENT, width=4)
        accent_bar.grid(row=0, column=0, sticky="ns", padx=(0, 12))

        tk.Label(hdr, text="TAKEAWAY PRICE MANAGER",
                 font=("Courier New", 14, "bold"),
                 bg=self.PANEL, fg=self.ACCENT).grid(row=0, column=1, sticky="w")
        tk.Label(hdr, text="MS SQL Server • Article Price Sync",
                 font=("Courier New", 9), bg=self.PANEL,
                 fg=self.MUTED).grid(row=0, column=2, sticky="e", padx=16)

    def _build_left(self, parent):
        left = tk.Frame(parent, bg=self.BG)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        left.columnconfigure(0, weight=1)

        # ── Connection ────────────────────────────────────────────────────────
        self._section(left, "CONNECTION", 0)
        conn_frame = self._panel(left, 1)
        conn_frame.columnconfigure(1, weight=1)

        # Windows Authentication toggle
        self._win_auth_var = tk.BooleanVar(value=True)
        style = ttk.Style()
        style.configure("WA.TCheckbutton",
                        background=self.PANEL, foreground=self.ACCENT,
                        font=("Courier New", 9, "bold"))
        win_auth_cb = ttk.Checkbutton(
            conn_frame, text="Windows Authentication",
            variable=self._win_auth_var,
            style="WA.TCheckbutton",
            command=self._toggle_auth_fields)
        win_auth_cb.grid(row=0, column=0, columnspan=2,
                         sticky="w", padx=8, pady=(8, 4))

        fields = [
            ("Server",   "server",   "localhost"),
            ("Instance", "instance", "SQLEXPRESS"),
            ("Database", "database", "truepos"),
            ("Username", "username", "sa"),
            ("Password", "password", ""),
        ]
        self._entries = {}
        self._cred_labels = {}
        self._cred_entries = {}
        for i, (label, key, placeholder) in enumerate(fields):
            lbl = tk.Label(conn_frame, text=label, bg=self.PANEL,
                           fg=self.MUTED, font=("Courier New", 9))
            lbl.grid(row=i + 1, column=0, sticky="w", pady=4, padx=(8, 8))
            var = tk.StringVar(value=placeholder)
            entry = tk.Entry(conn_frame, textvariable=var,
                             bg=self.BORDER, fg="#000000",
                             insertbackground=self.ACCENT,
                             relief="flat", font=("Courier New", 10),
                             show="*" if key == "password" else "")
            entry.grid(row=i + 1, column=1, sticky="ew",
                       pady=4, padx=(0, 8), ipady=4)
            self._entries[key] = var
            if key in ("username", "password"):
                self._cred_labels[key] = lbl
                self._cred_entries[key] = entry

        # Hide credential fields initially (Windows Auth is on by default)
        self._toggle_auth_fields()

        self._btn(conn_frame, "⚡  CONNECT", self._connect,
                  self.ACCENT, len(fields) + 1, colspan=2)

        # ── Settings ──────────────────────────────────────────────────────────
        self._section(left, "SETTINGS", 2)
        sett = self._panel(left, 3)

        self._overwrite_var = tk.BooleanVar(value=False)
        self._chk(sett, "Overwrite existing takeaway prices",
                  self._overwrite_var, 0)

        info = ("When disabled: articles that already have a takeaway\n"
                "price keep their price, but tax is updated to 6 %.")
        tk.Label(sett, text=info, bg=self.PANEL, fg=self.MUTED,
                 font=("Courier New", 8), justify="left",
                 wraplength=260).grid(row=1, column=0, sticky="w",
                                      padx=8, pady=(0, 8))

        # Price level selector
        lvl_row = tk.Frame(sett, bg=self.PANEL)
        lvl_row.grid(row=2, column=0, sticky="w", padx=8, pady=(0, 8))
        tk.Label(lvl_row, text="Source price level:", bg=self.PANEL,
                 fg=self.MUTED, font=("Courier New", 9)).pack(side="left")
        self._pricelvl_var = tk.IntVar(value=1)
        spin = tk.Spinbox(lvl_row, from_=1, to=5, width=3,
                          textvariable=self._pricelvl_var,
                          bg=self.BORDER, fg="#000000",
                          buttonbackground=self.BORDER,
                          insertbackground=self.ACCENT,
                          relief="flat", font=("Courier New", 10),
                          state="readonly")
        spin.pack(side="left", padx=(8, 0))

        # ── Actions ───────────────────────────────────────────────────────────
        self._section(left, "ACTIONS", 4)
        act = self._panel(left, 5)
        act.columnconfigure(0, weight=1)

        self._btn(act, "① COPY PRICE → TAKEAWAY",
                  lambda: self._run("copy"), self.BTN_COPY, 0)
        tk.Label(act, text="Copies regular price as-is with 6 % VAT",
                 bg=self.PANEL, fg=self.MUTED,
                 font=("Courier New", 8)).grid(row=1, sticky="w", padx=8)

        self._btn(act, "② REDUCE BY 5.36 %",
                  lambda: self._run("reduce"), self.BTN_REDUCE, 2)
        tk.Label(act, text="Lowers price by 5.36 % then applies 6 % VAT",
                 bg=self.PANEL, fg=self.MUTED,
                 font=("Courier New", 8)).grid(row=3, sticky="w", padx=8)

        self._btn(act, "③ REDUCE 5.36 % + ROUND TO WHOLE NR",
                  lambda: self._run("reduce_round5"), self.BTN_ROUND, 4)
        tk.Label(act, text="Reduces 5.36 % then rounds to nearest whole number",
                 bg=self.PANEL, fg=self.MUTED,
                 font=("Courier New", 8)).grid(row=5, sticky="w", padx=8)

    def _build_right(self, parent):
        right = tk.Frame(parent, bg=self.BG)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=2)
        right.rowconfigure(3, weight=1)

        # ── Group selector ────────────────────────────────────────────────────
        grp_hdr = tk.Frame(right, bg=self.BG)
        grp_hdr.grid(row=0, sticky="ew", pady=(0, 4))
        self._section_inline(grp_hdr, "ARTICLE GROUPS", 0)
        self._btn_small(grp_hdr, "Load groups", self._load_groups, self.ACCENT, 1)
        self._btn_small(grp_hdr, "All", self._select_all, self.MUTED, 2)
        self._btn_small(grp_hdr, "None", self._select_none, self.MUTED, 3)

        # Scrollable group list
        grp_outer = tk.Frame(right, bg=self.PANEL,
                             highlightbackground=self.BORDER, highlightthickness=1)
        grp_outer.grid(row=1, sticky="nsew", pady=(0, 12))
        grp_outer.rowconfigure(0, weight=1)
        grp_outer.columnconfigure(0, weight=1)

        self._canvas = tk.Canvas(grp_outer, bg=self.PANEL,
                                  highlightthickness=0)
        sb = ttk.Scrollbar(grp_outer, orient="vertical",
                           command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=sb.set)
        self._canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

        self._grp_frame = tk.Frame(self._canvas, bg=self.PANEL)
        self._canvas_win = self._canvas.create_window(
            (0, 0), window=self._grp_frame, anchor="nw")
        self._grp_frame.bind("<Configure>", self._on_frame_configure)
        self._canvas.bind("<Configure>", self._on_canvas_configure)
        self._canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        self._grp_placeholder = tk.Label(
            self._grp_frame,
            text="Connect to the database and click\n\"Load groups\" to see available groups.",
            bg=self.PANEL, fg=self.MUTED, font=("Courier New", 9))
        self._grp_placeholder.pack(pady=30)

        # ── SQL Preview ───────────────────────────────────────────────────────
        self._section(right, "SQL PREVIEW", 2)
        self._sql_preview = scrolledtext.ScrolledText(
            right, height=7, bg="#0d0f14", fg="#a8d8a0",
            font=("Courier New", 9), relief="flat",
            insertbackground=self.ACCENT, wrap="none")
        self._sql_preview.grid(row=3, sticky="nsew")

        # ── Log ───────────────────────────────────────────────────────────────
        self._section(right, "LOG", 4)
        self._log = scrolledtext.ScrolledText(
            right, height=6, bg="#0d0f14", fg=self.TEXT,
            font=("Courier New", 9), relief="flat",
            insertbackground=self.ACCENT)
        self._log.grid(row=5, sticky="nsew")
        right.rowconfigure(5, weight=1)

        self._log.tag_config("ok",   foreground=self.ACCENT)
        self._log.tag_config("warn", foreground="#f0c040")
        self._log.tag_config("err",  foreground="#ff5555")
        self._log.tag_config("info", foreground=self.ACCENT2)

    # ── Widget helpers ─────────────────────────────────────────────────────────
    def _panel(self, parent, row):
        f = tk.Frame(parent, bg=self.PANEL,
                     highlightbackground=self.BORDER, highlightthickness=1)
        f.grid(row=row, sticky="ew", pady=(0, 12))
        f.columnconfigure(0, weight=1)
        return f

    def _section(self, parent, text, row):
        tk.Label(parent, text=f"── {text} ──",
                 bg=self.BG, fg=self.MUTED,
                 font=("Courier New", 8, "bold")).grid(
            row=row, sticky="w", pady=(8, 2))

    def _section_inline(self, parent, text, col):
        tk.Label(parent, text=f"── {text} ──",
                 bg=self.BG, fg=self.MUTED,
                 font=("Courier New", 8, "bold")).grid(
            row=0, column=col, sticky="w")

    def _btn(self, parent, text, cmd, color, row, colspan=1):
        b = tk.Button(parent, text=text, command=cmd,
                      bg=color, fg="#000000" if color != self.WARN else self.TEXT,
                      activebackground=color, activeforeground="#000",
                      font=("Courier New", 9, "bold"),
                      relief="flat", cursor="hand2", pady=7)
        b.grid(row=row, column=0, columnspan=colspan,
               sticky="ew", padx=8, pady=(8, 2))

    def _btn_small(self, parent, text, cmd, color, col):
        tk.Button(parent, text=text, command=cmd,
                  bg=color, fg="#000" if color != self.MUTED else self.TEXT,
                  activebackground=color,
                  font=("Courier New", 8, "bold"),
                  relief="flat", cursor="hand2",
                  padx=8, pady=2).grid(row=0, column=col, padx=4)

    def _chk(self, parent, text, var, row):
        style = ttk.Style()
        style.configure("G.TCheckbutton",
                        background=self.PANEL, foreground=self.TEXT,
                        font=("Courier New", 9))
        cb = ttk.Checkbutton(parent, text=text, variable=var, style="G.TCheckbutton")
        cb.grid(row=row, sticky="w", padx=8, pady=(8, 4))

    # ── Canvas scroll helpers ──────────────────────────────────────────────────
    def _on_frame_configure(self, _):
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    def _on_canvas_configure(self, e):
        self._canvas.itemconfig(self._canvas_win, width=e.width)

    def _on_mousewheel(self, e):
        self._canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")

    # ── Logging ────────────────────────────────────────────────────────────────
    def log(self, msg: str, tag: str = "info"):
        self._log.insert("end", msg + "\n", tag)
        self._log.see("end")

    def _show_sql(self, sql: str):
        self._sql_preview.delete("1.0", "end")
        self._sql_preview.insert("1.0", sql)

    # ── Auth toggle ────────────────────────────────────────────────────────────
    def _toggle_auth_fields(self):
        win_auth = self._win_auth_var.get()
        for lbl in self._cred_labels.values():
            if win_auth:
                lbl.grid_remove()
            else:
                lbl.grid()
        for entry in self._cred_entries.values():
            if win_auth:
                entry.grid_remove()
            else:
                entry.grid()

    # ── Connection ─────────────────────────────────────────────────────────────
    def _connect(self):
        if not PYODBC_AVAILABLE:
            messagebox.showerror("Missing dependency",
                                 "pyodbc is not installed.\nRun: pip install pyodbc")
            return
        server   = self._entries["server"].get().strip()
        instance = self._entries["instance"].get().strip()
        database = self._entries["database"].get().strip()
        win_auth = self._win_auth_var.get()

        server_str = f"{server}\\{instance}" if instance else server

        if win_auth:
            conn_str = (
                f"DRIVER={{ODBC Driver 17 for SQL Server}};"
                f"SERVER={server_str};"
                f"DATABASE={database};"
                f"Trusted_Connection=yes;"
                f"TrustServerCertificate=yes;"
            )
            auth_desc = "Windows Auth"
        else:
            username = self._entries["username"].get().strip()
            password = self._entries["password"].get()
            conn_str = (
                f"DRIVER={{ODBC Driver 17 for SQL Server}};"
                f"SERVER={server_str};"
                f"DATABASE={database};"
                f"UID={username};"
                f"PWD={password};"
                f"TrustServerCertificate=yes;"
            )
            auth_desc = f"SQL Auth ({username})"

        self.log(f"Connecting to {server_str}/{database} [{auth_desc}] …")
        try:
            self._conn = pyodbc.connect(conn_str, timeout=10)
            self.log(f"✓ Connected to {database} on {server}", "ok")
        except Exception as ex:
            self._conn = None
            self.log(f"✗ Connection failed: {ex}", "err")

    # ── Load groups ────────────────────────────────────────────────────────────
    def _load_groups(self):
        if not self._conn:
            messagebox.showwarning("Not connected",
                                   "Please connect to the database first.")
            return
        try:
            cur = self._conn.cursor()

            # Block if any active group has TrueCloud programming active
            cur.execute(
                "SELECT COUNT(*) FROM group_tree "
                "WHERE isdeleted = 0 AND provider_type_id = 6"
            )
            truecloud_count = cur.fetchone()[0]
            if truecloud_count > 0:
                self.log("✗ TrueCloud programming is active — cannot proceed.", "err")
                messagebox.showerror(
                    "Cannot Proceed",
                    "Can not proceed\nTrueCloud programming is active")
                return

            cur.execute(
                "SELECT id, name FROM group_tree "
                "WHERE isdeleted = 0 "
                "ORDER BY name"
            )
            rows = cur.fetchall()
            self._groups = [{"id": r[0], "name": r[1]} for r in rows]
            self._render_groups()
            self.log(f"Loaded {len(rows)} groups from group_tree", "ok")
        except Exception as ex:
            self.log(f"✗ Failed to load groups: {ex}", "err")

    def _render_groups(self):
        for w in self._grp_frame.winfo_children():
            w.destroy()
        self._group_vars = []
        if not self._groups:
            tk.Label(self._grp_frame, text="No groups found.",
                     bg=self.PANEL, fg=self.MUTED,
                     font=("Courier New", 9)).pack(pady=20)
            return

        style = ttk.Style()
        style.configure("Grp.TCheckbutton",
                        background=self.PANEL, foreground=self.TEXT,
                        font=("Courier New", 9))

        for g in self._groups:
            var = tk.BooleanVar(value=False)
            self._group_vars.append(var)
            row = tk.Frame(self._grp_frame, bg=self.PANEL)
            row.pack(fill="x")
            cb = ttk.Checkbutton(row, text=f"[{g['id']}]  {g['name']}",
                                 variable=var, style="Grp.TCheckbutton",
                                 command=self._on_group_toggle)
            cb.pack(anchor="w", padx=8, pady=1)

    def _on_group_toggle(self):
        pass  # could auto-preview SQL here

    def _select_all(self):
        for v in self._group_vars:
            v.set(True)

    def _select_none(self):
        for v in self._group_vars:
            v.set(False)

    def _selected_group_ids(self) -> list[int]:
        return [g["id"] for g, v in zip(self._groups, self._group_vars)
                if v.get()]

    # ── Run action ─────────────────────────────────────────────────────────────
    def _run(self, mode: str):
        if not self._conn:
            messagebox.showwarning("Not connected",
                                   "Please connect to the database first.")
            return
        ids = self._selected_group_ids()
        if not ids:
            messagebox.showwarning("No groups selected",
                                   "Please select at least one article group.")
            return

        overwrite = self._overwrite_var.get()
        sql = build_sql(mode, ids, overwrite, self._pricelvl_var.get())
        self._show_sql(sql)

        labels = {
            "copy":          "Copy price → takeaway",
            "reduce":        "Reduce 5.36 %",
            "reduce_round5": "Reduce 5.36 % + round to 5 kr",
        }
        ow_txt = "overwrite ON" if overwrite else "overwrite OFF"
        if not messagebox.askyesno(
                "Confirm",
                f"Action:  {labels[mode]}\n"
                f"Groups:  {len(ids)} selected\n"
                f"Setting: {ow_txt}\n\n"
                f"Execute this UPDATE on the database?"):
            self.log("Cancelled.", "warn")
            return

        threading.Thread(target=self._execute, args=(sql, mode),
                         daemon=True).start()

    def _execute(self, sql: str, mode: str):
        self.log(f"Executing: {mode} …", "info")
        try:
            cur = self._conn.cursor()
            cur.execute(sql)
            rows = cur.rowcount
            self._conn.commit()
            self.log(f"✓ Done — {rows} row(s) updated.", "ok")
        except Exception as ex:
            self.log(f"✗ Error: {ex}", "err")


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()