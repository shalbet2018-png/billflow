"""BILLFLOW main screen, calm look: one page, three steps.

    Business and month at the top (BILLFLOW picks the next month that still needs billing)
    1  Meter readings   - type them in a table, last month's reading already filled in
    2  Payments         - type them in a list, checked as you type
    3  Bill the month   - Check shows every tenant first; Create makes everything, with a progress bar

Nothing is saved by Check. Create asks once, then writes invoices, statements, notices and PDFs, and puts all of
the month's PDFs in one 'Invoices to send' folder.
"""
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from . import licensing
from .config import ConfigError, load_config, parse_period, resolve_path
from .engine import commit, plan
from .entry_gui import (BG, BLUE, FONT, GREEN, LINE, MUTED, PANEL, RED, TEXT, AMBER, _button, open_payments,
                        open_readings, style)
from .friendly import explain, month_label
from .gui import (LicenceDialog, load_settings, month_choices, open_path, plural, save_settings, set_window_icon,
                  setup_label)
from .models import BillingError
from .monthly_entry import billed_months, payments_progress, readings_progress, suggested_month


def _where_to_fix(message):
    """Which step fixes a problem: 'readings', 'payments' or '' (anything else, e.g. a statement file)."""
    import re
    if re.search(r"(?i)reading|current_column|previous", message) and "statement" not in message.lower():
        return "readings"
    if re.search(r"(?i)payment", message):
        return "payments"
    return ""


def _card(parent, number, title):
    outer = tk.Frame(parent, bg=BG, highlightthickness=1, highlightbackground=LINE)
    head = tk.Frame(outer, bg=BG)
    head.pack(fill="x", padx=16, pady=(14, 2))
    tk.Label(head, text=f" {number} ", bg=BLUE, fg="white", font=(FONT, 11, "bold")).pack(side="left")
    tk.Label(head, text="  " + title, bg=BG, fg=TEXT, font=(FONT, 13, "bold")).pack(side="left")
    body = tk.Frame(outer, bg=BG)
    body.pack(fill="both", expand=True, padx=16, pady=(4, 14))
    return outer, body


class Home:
    def __init__(self, root):
        self.root = root
        root.title("BILLFLOW - monthly billing")
        root.configure(bg=BG)
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        w, h = min(1240, sw - 60), min(860, sh - 80)
        root.geometry(f"{w}x{h}+{(sw - w) // 2}+{max(0, (sh - h) // 4)}")
        root.minsize(980, 640)
        style(root)
        s = ttk.Style(root)
        s.configure("Treeview", font=(FONT, 10), rowheight=26)
        s.configure("Treeview.Heading", font=(FONT, 10, "bold"))
        s.configure("Big.Horizontal.TProgressbar", thickness=18)
        self.settings = load_settings()
        self.setups = [p for p in self.settings.get("setups", []) if os.path.isfile(p)]
        cfg_path = self.settings.get("config", "")
        if cfg_path and os.path.isfile(cfg_path) and cfg_path not in self.setups:
            self.setups.insert(0, cfg_path)
        self.cfg_path = cfg_path if os.path.isfile(cfg_path or "") else (self.setups[0] if self.setups else "")
        self.cfg = None
        self.period = ""
        self.checked = None            # (cfg_path, period, cfg, results) from the latest Check
        self.q = queue.Queue()
        self.busy = False
        self.last_folder = None
        self._build()
        self._load_setup(self.cfg_path, first=True)
        self._poll()

    # ---- layout ----------------------------------------------------------------------------------------------------
    def _build(self):
        r = self.root
        top = tk.Frame(r, bg=BG)
        top.pack(fill="x", padx=28, pady=(18, 8))
        tk.Label(top, text="BILLFLOW", bg=BG, fg=BLUE, font=(FONT, 22, "bold")).pack(side="left")
        tk.Label(top, text="   monthly billing", bg=BG, fg=MUTED, font=(FONT, 12)).pack(side="left", pady=(8, 0))
        self.lic = tk.Label(top, text="", bg=BG, fg=MUTED, font=(FONT, 9), justify="right", cursor="hand2")
        self.lic.pack(side="right")
        self.lic.bind("<Button-1>", lambda e: LicenceDialog(self.root, self._licence))
        self._licence()

        pick = tk.Frame(r, bg=PANEL, highlightthickness=1, highlightbackground=LINE)
        pick.pack(fill="x", padx=28, pady=(0, 12))
        inner = tk.Frame(pick, bg=PANEL)
        inner.pack(fill="x", padx=16, pady=12)
        tk.Label(inner, text="Business", bg=PANEL, fg=MUTED, font=(FONT, 10)).grid(row=0, column=0, sticky="w")
        tk.Label(inner, text="Month to bill", bg=PANEL, fg=MUTED, font=(FONT, 10)).grid(row=0, column=2, sticky="w",
                                                                                       padx=(24, 0))
        self.setup_box = ttk.Combobox(inner, state="readonly", width=46, font=(FONT, 12))
        self.setup_box.grid(row=1, column=0, sticky="w")
        self.setup_box.bind("<<ComboboxSelected>>", self._setup_chosen)
        more = tk.Frame(inner, bg=PANEL)
        more.grid(row=1, column=1, sticky="w", padx=(8, 0))
        _button(more, "Find...", self._browse).pack(side="left")
        _button(more, "New setup", self._new_setup).pack(side="left", padx=(6, 0))
        self.month_box = ttk.Combobox(inner, state="readonly", width=18, font=(FONT, 12))
        self.month_box.grid(row=1, column=2, sticky="w", padx=(24, 0))
        self.month_box.bind("<<ComboboxSelected>>", self._month_chosen)
        self.month_note = tk.Label(inner, text="", bg=PANEL, fg=MUTED, font=(FONT, 10, "bold"))
        self.month_note.grid(row=1, column=3, sticky="w", padx=(12, 0))

        steps = tk.Frame(r, bg=BG)
        steps.pack(fill="x", padx=28)
        for i in range(3):
            steps.grid_columnconfigure(i, weight=1, uniform="s")
        c1, b1 = _card(steps, 1, "Meter readings")
        c1.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self.read_note = tk.Label(b1, text="", bg=BG, fg=TEXT, font=(FONT, 11), anchor="w", justify="left", wraplength=330)
        self.read_note.pack(fill="x", pady=(0, 10))
        self.b_read = _button(b1, "Type readings", self._readings, primary=True)
        self.b_read.pack(anchor="w")
        c2, b2 = _card(steps, 2, "Payments received")
        c2.grid(row=0, column=1, sticky="nsew", padx=8)
        self.pay_note = tk.Label(b2, text="", bg=BG, fg=TEXT, font=(FONT, 11), anchor="w", justify="left", wraplength=330)
        self.pay_note.pack(fill="x", pady=(0, 10))
        self.b_pay = _button(b2, "Type payments", self._payments, primary=True)
        self.b_pay.pack(anchor="w")
        c3, b3 = _card(steps, 3, "Bill the month")
        c3.grid(row=0, column=2, sticky="nsew", padx=(8, 0))
        self.bill_note = tk.Label(b3, text="Check first: you see every invoice before anything is saved.", bg=BG,
                                  fg=TEXT, font=(FONT, 11), anchor="w", justify="left", wraplength=330)
        self.bill_note.pack(fill="x", pady=(0, 10))
        row = tk.Frame(b3, bg=BG)
        row.pack(anchor="w")
        self.b_check = _button(row, "Check", self._check, primary=True)
        self.b_check.pack(side="left")
        self.b_create = tk.Button(row, text="Create invoices", command=self._create, font=(FONT, 11, "bold"),
                                  bg=GREEN, fg="white", activebackground="#166c2e", activeforeground="white",
                                  disabledforeground="#cfd8dc", relief="flat", bd=0, padx=16, pady=6, cursor="hand2")
        self.b_create.pack(side="left", padx=(8, 0))

        tiles = tk.Frame(r, bg=BG)
        tiles.pack(fill="x", padx=28, pady=(12, 6))
        self.tile = {}
        for i, (key, label, color) in enumerate((("ready", "Ready to bill", GREEN), ("attention", "Need attention", RED),
                                                 ("total", "Total to bill", TEXT), ("notices", "Arrears notices", AMBER))):
            tiles.grid_columnconfigure(i, weight=1, uniform="t")
            t = tk.Frame(tiles, bg=PANEL, highlightthickness=1, highlightbackground=LINE)
            t.grid(row=0, column=i, sticky="we", padx=(0 if i == 0 else 6, 0 if i == 3 else 6))
            tk.Label(t, text=label, bg=PANEL, fg=MUTED, font=(FONT, 10), anchor="w").pack(fill="x", padx=14, pady=(8, 0))
            v = tk.StringVar(value="-")
            tk.Label(t, textvariable=v, bg=PANEL, fg=color, font=(FONT, 18, "bold"), anchor="w").pack(fill="x", padx=14,
                                                                                                    pady=(0, 8))
            self.tile[key] = v

        self.progress_row = tk.Frame(r, bg=BG)
        self.progress = ttk.Progressbar(self.progress_row, style="Big.Horizontal.TProgressbar", mode="determinate")
        self.progress.pack(fill="x")
        self.progress_text = tk.Label(self.progress_row, text="", bg=BG, fg=TEXT, font=(FONT, 10), anchor="w")
        self.progress_text.pack(fill="x", pady=(2, 0))

        self.done_row = tk.Frame(r, bg="#e9f6ec", highlightthickness=1, highlightbackground="#b7e1c1")
        self.done_text = tk.Label(self.done_row, text="", bg="#e9f6ec", fg=GREEN, font=(FONT, 11, "bold"), anchor="w")
        self.done_text.pack(side="left", padx=14, pady=10)
        for label, cmd in (("Print invoices", self._print), ("Open month summary", self._open_summary),
                           ("Open invoices to send", self._open_send)):
            _button(self.done_row, label, cmd).pack(side="right", padx=(0, 10), pady=8)

        # the advice line is packed before the list (at the bottom), so it always keeps its room
        self.help = tk.Label(r, text="", bg=PANEL, fg=TEXT, font=(FONT, 11), anchor="w", justify="left",
                             wraplength=1100, highlightthickness=1, highlightbackground=LINE)
        self.help.pack(side="bottom", fill="x", padx=28, pady=(8, 16), ipady=8, ipadx=10)
        table = tk.Frame(r, bg=BG)
        table.pack(fill="both", expand=True, padx=28, pady=(6, 0))
        cols = ("unit", "name", "status", "invoice", "billed", "paid", "balance", "notes")
        heads = ("Unit", "Name", "Status", "Invoice", "Billed", "Paid this month", "Balance after", "What it says")
        widths = (70, 210, 120, 90, 100, 110, 110, 420)
        self.tree = ttk.Treeview(table, columns=cols, show="headings", selectmode="browse")
        for c, h, w in zip(cols, heads, widths):
            self.tree.heading(c, text=h, anchor="w" if c in ("unit", "name", "status", "invoice", "notes") else "e")
            self.tree.column(c, width=w, minwidth=50, stretch=c in ("name", "notes"),
                             anchor="w" if c in ("unit", "name", "status", "invoice", "notes") else "e")
        sb = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("ERROR", foreground=RED)
        self.tree.tag_configure("SKIPPED", foreground=MUTED)
        self.tree.tag_configure("odd", background=PANEL)
        self.tree.bind("<<TreeviewSelect>>", self._row_chosen)
        self.tree.bind("<Double-1>", self._open_row)
        self.row_help = {}

    # ---- setup and month ------------------------------------------------------------------------------------------
    def _licence(self):
        lic = licensing.current()
        if lic.valid:
            lim = "unlimited" if not lic.max_clients else f"up to {lic.max_clients} tenants per run"
            self.lic.configure(text=f"Licensed to {lic.customer}\n{lim}, until {lic.expires:%d %b %Y}", fg=MUTED)
        else:
            self.lic.configure(text=f"Free trial: up to {licensing.TRIAL_MAX_CLIENTS} tenants per run\n"
                                    "click here to enter your licence key", fg=AMBER)

    def _remember(self, path):
        if path in self.setups:
            self.setups.remove(path)
        self.setups.insert(0, path)
        self.settings["setups"] = self.setups[:10]
        self.settings["config"] = path
        save_settings(self.settings)

    def _fill_setups(self):
        self.setup_labels = [setup_label(p) for p in self.setups]
        self.setup_box["values"] = self.setup_labels + ["Find another setup..."]
        if self.cfg_path in self.setups:
            self.setup_box.current(self.setups.index(self.cfg_path))
        else:
            self.setup_box.set("Choose your business")

    def _setup_chosen(self, _=None):
        i = self.setup_box.current()
        if i >= len(self.setups):
            self._fill_setups()
            self._browse()
        elif i >= 0:
            self._load_setup(self.setups[i])

    def _browse(self):
        p = filedialog.askopenfilename(parent=self.root, title="Find your BILLFLOW setup (config.yml)",
                                       filetypes=[("BILLFLOW setup", "*.yml *.yaml"), ("All files", "*.*")])
        if p:
            self._load_setup(os.path.normpath(p))

    def _new_setup(self):
        from .wizard_gui import open_wizard
        open_wizard(self.root, lambda path, period: self._load_setup(str(path), period))

    def _load_setup(self, path, period=None, first=False):
        self.cfg, self.checked = None, None
        if path:
            try:
                self.cfg = load_config(path)
                self.cfg_path = path
                self._remember(path)
            except (ConfigError, OSError, ValueError) as e:
                if not first:
                    messagebox.showerror("BILLFLOW", f"This setup could not be opened:\n\n{e}", parent=self.root)
        self._fill_setups()
        if self.cfg is None:
            self.help.configure(text="Start here: choose your business at the top (Find... if it is not in the list, "
                                     "or New setup to make one).", fg=TEXT)
            self._months(period)
            self._refresh()
            return
        self._months(period or suggested_month(self.cfg))

    def _months(self, period):
        choices = month_choices()
        if period and period not in choices:
            choices = sorted(set(choices + [period]), reverse=True)
        self.month_values = choices
        self.month_box["values"] = [month_label(p) for p in choices]
        if period:
            self.month_box.current(choices.index(period))
        self._month_chosen()

    def _month_chosen(self, _=None):
        i = self.month_box.current()
        self.period = self.month_values[i] if i >= 0 else ""
        self.checked = None
        self._clear_table()
        self._refresh()

    # ---- state -----------------------------------------------------------------------------------------------------
    def _refresh(self):
        has = self.cfg is not None and bool(self.period)
        if has:
            done = self.period in billed_months(self.cfg)
            self.month_note.configure(text="Already billed" if done else "Not billed yet", fg=AMBER if done else GREEN)
            rp = readings_progress(self.cfg, self.period)
            if rp is None:
                self.read_note.configure(text="This setup takes its readings from its own files.", fg=MUTED)
                self.b_read.configure(state="disabled")
            else:
                typed, needed = rp
                left = needed - typed
                self.read_note.configure(text=(f"All {needed} readings typed." if not left else
                                               f"{typed} of {needed} readings typed - {left} still to type."),
                                         fg=GREEN if not left else TEXT)
                self.b_read.configure(state="normal")
            pp = payments_progress(self.cfg, self.period)
            if pp is None:
                self.pay_note.configure(text="This setup does not record payments.", fg=MUTED)
                self.b_pay.configure(state="disabled")
            else:
                n, total = pp
                cur = (self.cfg.get("company") or {}).get("currency", "")
                self.pay_note.configure(text=(f"{plural(n, 'payment')} typed, {cur} {total:,.2f}." if n else
                                              "No payments typed yet. (If nobody paid, there is nothing to type.)"),
                                        fg=TEXT)
                self.b_pay.configure(state="normal")
        else:
            self.month_note.configure(text="")
            for lbl in (self.read_note, self.pay_note):
                lbl.configure(text="Choose your business first.", fg=MUTED)
            self.b_read.configure(state="disabled")
            self.b_pay.configure(state="disabled")
        ready = self.checked and any(r.status == "OK" for r in self.checked[3])
        self.b_check.configure(state="normal" if has and not self.busy else "disabled")
        self.b_create.configure(state="normal" if ready and not self.busy else "disabled")
        if has and not self.checked and not self.busy:
            self.help.configure(text=f"Type the readings and payments for {month_label(self.period)}, then press "
                                     "Check. Checking never saves or changes anything.", fg=TEXT)

    def _clear_table(self):
        self.tree.delete(*self.tree.get_children())
        self.row_help = {}
        for v in self.tile.values():
            v.set("-")
        self.done_row.pack_forget()

    # ---- steps 1 and 2 ---------------------------------------------------------------------------------------------
    def _saved(self, _path=None):
        self.checked = None
        self._clear_table()
        self._refresh()

    def _readings(self, focus_unit=None):
        if self.cfg:
            w = open_readings(self.root, self.cfg, self.period, self._saved, focus_unit)
            if w is not None:
                w.bind("<Destroy>", lambda e: self._refresh() if e.widget is w else None)

    def _payments(self):
        if self.cfg:
            w = open_payments(self.root, self.cfg, self.period, self._saved)
            if w is not None:
                w.bind("<Destroy>", lambda e: self._refresh() if e.widget is w else None)

    # ---- step 3 ----------------------------------------------------------------------------------------------------
    def _set_busy(self, on):
        self.busy = on
        self.root.configure(cursor="watch" if on else "")
        self._refresh()

    def _check(self):
        if self.busy or not self.cfg:
            return
        try:
            parse_period(self.period)
        except ConfigError:
            messagebox.showinfo("BILLFLOW", "Choose the month to bill.", parent=self.root)
            return
        self._clear_table()
        self.help.configure(text=f"Checking {month_label(self.period)}...", fg=TEXT)
        self._set_busy(True)
        path, period = self.cfg_path, self.period

        def work():
            try:
                cfg = load_config(path)
                self.q.put(("checked", path, period, cfg, plan(cfg, period)))
            except (ConfigError, BillingError, OSError) as e:
                self.q.put(("error", str(e)))
            except Exception as e:  # keep the screen alive on unexpected faults
                self.q.put(("error", f"Unexpected problem: {e}"))
        threading.Thread(target=work, daemon=True).start()

    def _show(self, cfg, period, results, created=False):
        self._clear_table()
        cur = (cfg.get("company") or {}).get("currency", "")
        order = {"ERROR": 0, "OK": 1, "SKIPPED": 2}
        words = {"OK": "Invoice made" if created else "Ready", "ERROR": "Needs attention", "SKIPPED": "Already billed"}
        for i, res in enumerate(sorted(results, key=lambda x: order.get(x.status, 3))):
            inv = res.invoice if res.status == "OK" else None
            paid = sum((p.amount for p in inv.payments), 0) if inv and inv.payments else None
            note = res.message
            if res.status == "ERROR":
                e = explain(res.message, cfg, period, res.client_id)
                note = e.text
                self.row_help[res.client_id] = (e, _where_to_fix(res.message))
            iid = f"{res.client_id}#{i}"
            self.tree.insert("", "end", iid=iid, tags=(res.status, "odd" if i % 2 else "even"), values=(
                res.client_id, res.client_name, words.get(res.status, res.status), inv.number if inv else "",
                f"{inv.total:,.2f}" if inv else "", f"{paid:,.2f}" if paid else "",
                f"{inv.balance:,.2f}" if inv and inv.balance is not None else "", note))
        ok = [r for r in results if r.status == "OK"]
        bad = [r for r in results if r.status == "ERROR"]
        self.tile["ready"].set(str(len(ok)))
        self.tile["attention"].set(str(len(bad)))
        self.tile["total"].set(f"{cur} {sum((r.invoice.total for r in ok), 0):,.2f}")
        self.tile["notices"].set(str(sum(1 for r in ok if r.invoice.notice_due)))
        if created:
            return
        if bad:
            self.help.configure(text=f"{plural(len(bad), 'tenant')} need attention (in red, at the top). Click one to "
                                     "see what to do. You can still create the others now and bill these later.", fg=RED)
        elif ok:
            self.help.configure(text=f"Everything checks out. Press Create invoices to make {plural(len(ok), 'invoice')} "
                                     f"for {month_label(period)}. Nothing has been saved yet.", fg=GREEN)
        else:
            self.help.configure(text=f"{month_label(period)} has already been billed for everyone.", fg=MUTED)

    def _row_chosen(self, _=None):
        sel = self.tree.selection()
        if not sel:
            return
        cid = sel[0].split("#")[0]
        found = self.row_help.get(cid)
        if found:
            e, where = found
            if where == "readings":
                text = f"{e.text}\nWhat to do: press Type readings (step 1), type it, then press Check again. " \
                       "(Double-click the row to open the readings.)"
            elif where == "payments":
                text = f"{e.text}\nWhat to do: press Type payments (step 2), correct the line, then press Check again. " \
                       "(Double-click the row to open the payments.)"
            else:
                text = e.text + (f"\nWhat to do: {e.fix}" if e.fix else "")
                if e.file:
                    text += "\n(Double-click the row to open the file.)"
            self.help.configure(text=text, fg=RED)

    def _open_row(self, _=None):
        sel = self.tree.selection()
        if sel:
            found = self.row_help.get(sel[0].split("#")[0])
            if not found:
                return
            e, where = found
            if where == "readings":
                self._readings(sel[0].split("#")[0])
            elif where == "payments":
                self._payments()
            elif e.file:
                open_path(e.file)

    def _create(self):
        if self.busy or not self.checked:
            return
        path, period, cfg, results = self.checked
        ok = [r for r in results if r.status == "OK"]
        lic = licensing.current()
        if lic.max_clients and len(ok) > lic.max_clients:
            messagebox.showerror("BILLFLOW", f"Your {'licence' if lic.valid else 'free trial'} covers up to "
                                             f"{lic.max_clients} tenants per run and {len(ok)} are ready.\n\n"
                                             "Click the licence text at the top right to enter a licence key. "
                                             "Nothing was saved.", parent=self.root)
            return
        cur = (cfg.get("company") or {}).get("currency", "")
        notices = sum(1 for r in ok if r.invoice.notice_due)
        pdf = any(o.get("type") == "office_pdf" for o in cfg.get("outputs", []))
        mins = max(1, round(len(ok) * (16 if pdf else 0.5) / 60))
        msg = (f"Create {plural(len(ok), 'invoice')} for {month_label(period)}, total {cur} {sum((r.invoice.total for r in ok), 0):,.2f}?\n\n"
               "Statements are updated" + (f" and {plural(notices, 'arrears notice')} written" if notices else "") +
               (", with PDFs" if pdf else "") + f". This takes about {plural(mins, 'minute')}.\n\n"
               "A copy of every statement is kept before it is changed. Nothing is emailed or sent.")
        if not messagebox.askyesno("Create invoices?", msg, parent=self.root):
            return
        cfg["_send_emails"] = False
        cfg["_push"] = False
        self._set_busy(True)
        self.progress["maximum"] = max(1, len(ok))
        self.progress["value"] = 0
        self.progress_text.configure(text="Starting...")
        self.progress_row.pack(fill="x", padx=28, pady=(4, 4), before=self.tree.master)

        def step(done, total, res):
            self.q.put(("progress", done, total, res.client_id, res.client_name))

        def work():
            try:
                self.q.put(("created", commit(cfg, period, results, progress=step), cfg, period, results))
            except (ConfigError, BillingError, OSError) as e:
                self.q.put(("error", str(e)))
            except Exception as e:
                self.q.put(("error", f"Unexpected problem: {e}"))
        threading.Thread(target=work, daemon=True).start()

    # ---- after creating --------------------------------------------------------------------------------------------
    def _open_send(self):
        if self.last_folder:
            send = self.last_folder / "Invoices to send"
            open_path(send if send.exists() else self.last_folder)

    def _open_summary(self):
        if self.last_folder and (self.last_folder / "summary.xlsx").exists():
            open_path(self.last_folder / "summary.xlsx")

    def _print(self):
        send = self.last_folder / "Invoices to send" if self.last_folder else None
        pdfs = sorted(send.glob("*.pdf")) if send and send.exists() else []
        if not pdfs:
            messagebox.showinfo("BILLFLOW", "There are no PDFs to print for this month.", parent=self.root)
            return
        invoices = [p for p in pdfs if p.name[:1].isdigit()]
        choice = messagebox.askyesnocancel(
            "Print", f"Print the {plural(len(invoices), 'invoice')} only?\n\n"
                     f"Yes: invoices only ({len(invoices)})\nNo: everything ({len(pdfs)}: invoices, statements and notices)\n"
                     "Cancel: print nothing", parent=self.root)
        if choice is None:
            return
        for p in (invoices if choice else pdfs):
            try:
                os.startfile(str(p), "print")
            except (OSError, AttributeError) as e:
                messagebox.showerror("BILLFLOW", f"Could not print {p.name}:\n{e}", parent=self.root)
                return

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "error":
                    self.progress_row.pack_forget()
                    self._set_busy(False)
                    e = explain(m[1], self.cfg, self.period)
                    self.help.configure(text=e.text + (f"\nWhat to do: {e.fix}" if e.fix else ""), fg=RED)
                elif m[0] == "checked":
                    _, path, period, cfg, results = m
                    self.checked = (path, period, cfg, results)
                    self.cfg = cfg
                    self._set_busy(False)
                    self._show(cfg, period, results)
                    self._refresh()
                elif m[0] == "progress":
                    _, done, total, cid, name = m
                    self.progress["value"] = done
                    self.progress_text.configure(text=f"Making {done + 1} of {total}:  {cid}  {name}")
                elif m[0] == "created":
                    _, summary, cfg, period, results = m
                    self.progress_row.pack_forget()
                    self.checked = None
                    self._set_busy(False)
                    self._show(cfg, period, results, created=True)
                    done = sum(r.status == "OK" for r in results)
                    failed = [r for r in results if r.status == "ERROR" and r.message.startswith("Writing files failed")]
                    self.last_folder = Path(summary).parent
                    self.done_text.configure(text=f"Done - {plural(done, 'invoice')} made for {month_label(period)}."
                                             + (f"  {len(failed)} could not be saved (see the list)." if failed else ""),
                                             fg=RED if failed else GREEN)
                    self.done_row.pack(fill="x", padx=28, pady=(4, 4), before=self.tree.master)
                    self.help.configure(text="Everything for the month is in 'Invoices to send': each tenant's invoice, "
                                             "statement and notice as PDFs, ready to print or email. The originals are "
                                             "in each tenant's folder as usual.", fg=TEXT)
                    self._refresh()
        except queue.Empty:
            pass
        self.root.after(100, self._poll)


def main():
    root = tk.Tk()
    set_window_icon(root)
    Home(root)
    root.mainloop()
    return 0
