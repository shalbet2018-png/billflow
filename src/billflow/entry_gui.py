"""Windows for typing this month's meter readings and payments (calm, plain look).

Readings: every unit is listed with last month's reading already filled in; type this month's reading and the units
used and the amount appear at once. A reading that is lower than last month's or not a number turns red and is
never saved. Payments: one line per payment; the unit is picked from a list and every line is checked as it is typed.
"""
import tkinter as tk
from tkinter import messagebox, ttk

from .friendly import month_label
from .models import BillingError
from .monthly_entry import (EntryError, check_payment, check_reading, payments_sheet, readings_sheet, save_payments,
                            save_readings)

# calm look: white, soft grey lines, one blue for actions, green for good, red for problems
BG, PANEL, LINE, TEXT, MUTED = "#ffffff", "#f5f7fa", "#d9dee5", "#1f2933", "#6b7785"
BLUE, GREEN, RED, AMBER = "#1f6feb", "#1a7f37", "#cf222e", "#9a6700"
FONT = "Segoe UI"


def _plain(n):
    """1147.0 -> 1147, 36783.40 -> 36783.4, 0.0 -> 0"""
    text = f"{n:f}"
    return text.rstrip("0").rstrip(".") if "." in text else text


def _button(parent, text, cmd, primary=False):
    b = tk.Button(parent, text=text, command=cmd, font=(FONT, 11, "bold" if primary else "normal"),
                  bg=BLUE if primary else PANEL, fg="white" if primary else TEXT, activebackground="#1a5fd0" if primary else LINE,
                  activeforeground="white" if primary else TEXT, relief="flat", bd=0, padx=16, pady=6, cursor="hand2")
    return b


class _Scroll(tk.Frame):
    """A tall area that scrolls with the mouse wheel; put rows into .inner."""

    def __init__(self, master):
        super().__init__(master, bg=BG)
        self.canvas = tk.Canvas(self, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=BG)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.canvas.configure(yscrollcommand=sb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.bind_all("<MouseWheel>", self._wheel, add="+")

    def _wheel(self, e):
        try:
            if str(self.winfo_toplevel().focus_get()).startswith(str(self.winfo_toplevel())):
                self.canvas.yview_scroll(int(-e.delta / 120), "units")
        except (tk.TclError, KeyError):
            pass

    def show(self, widget):
        """Scrolls just enough that widget is visible (rows near the top keep the headings in view)."""
        self.update_idletasks()
        h, view = self.inner.winfo_height(), self.canvas.winfo_height()
        if h <= view or h <= 1:
            return
        y = widget.winfo_y()
        top = self.canvas.yview()[0] * h
        if y < top + 30:
            self.canvas.yview_moveto(max(0.0, (y - 60) / h))
        elif y + widget.winfo_height() > top + view - 10:
            self.canvas.yview_moveto(min(1.0, (y + widget.winfo_height() + 20 - view) / h))


class _Window(tk.Toplevel):
    def __init__(self, master, title, subtitle):
        super().__init__(master)
        self.configure(bg=BG)
        self.title(title)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(1180, sw - 80), min(780, sh - 100)
        self.geometry(f"{w}x{h}+{(sw - w) // 2}+{max(10, (sh - h) // 3)}")
        self.minsize(760, 420)
        self.dirty = False
        head = tk.Frame(self, bg=BG)
        head.pack(fill="x", padx=24, pady=(18, 6))
        tk.Label(head, text=title, bg=BG, fg=TEXT, font=(FONT, 18, "bold"), anchor="w").pack(fill="x")
        tk.Label(head, text=subtitle, bg=BG, fg=MUTED, font=(FONT, 11), anchor="w", justify="left",
                 wraplength=980).pack(fill="x", pady=(2, 0))
        self.foot = tk.Frame(self, bg=PANEL, highlightthickness=1, highlightbackground=LINE)
        self.foot.pack(side="bottom", fill="x")
        self.status = tk.Label(self.foot, text="", bg=PANEL, fg=TEXT, font=(FONT, 11), anchor="w", justify="left")
        self.status.pack(side="left", fill="x", expand=True, padx=20, pady=12)
        _button(self.foot, "Close", self.close).pack(side="right", padx=(6, 20), pady=10)
        _button(self.foot, "Save", self.save, primary=True).pack(side="right", pady=10)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.bind("<Control-s>", lambda e: self.save())

    def changed(self, *_):
        self.dirty = True

    def close(self):
        if self.dirty:
            answer = messagebox.askyesnocancel("BILLFLOW", "Save what you typed before closing?", parent=self)
            if answer is None:
                return
            if answer and not self.save():
                return
        self.destroy()


# ---- readings ----------------------------------------------------------------------------------------------------

class ReadingsWindow(_Window):
    def __init__(self, master, cfg, period, on_saved=None, focus_unit=None):
        self.cfg, self.period, self.on_saved = cfg, period, on_saved
        self.path, self.units = readings_sheet(cfg, period)
        super().__init__(master, f"Meter readings - {month_label(period)}",
                         "Type this month's reading for each meter. Last month's reading is already filled in, and the "
                         "units used and the amount appear as you type. Press Enter to go to the next one. "
                         "Leave the electricity box empty for a house with no electricity meter.")
        meters = []
        for u in self.units:
            for m in u.meters:
                if m.charge not in meters:
                    meters.append(m.charge)
        self.meter_names = meters
        self.scroll = _Scroll(self)
        self.scroll.pack(fill="both", expand=True, padx=24, pady=(6, 10))
        g = self.scroll.inner
        heads = ["Unit", "Name"]
        for name in meters:
            heads += [f"{name}\nlast", "this month", "used", "amount"]
        for ci, h in enumerate(heads):
            tk.Label(g, text=h, bg=BG, fg=MUTED, font=(FONT, 10, "bold"), anchor="w" if ci < 2 else "e",
                     justify="left" if ci < 2 else "right").grid(row=0, column=ci, sticky="we", padx=6, pady=(0, 4))
        self.cells, self.order = {}, []
        r = 1
        for u in self.units:
            bgc = BG if r % 2 else PANEL
            row_frame = []
            tk.Label(g, text=u.id, bg=bgc, fg=TEXT, font=(FONT, 11, "bold"), anchor="w").grid(row=r, column=0, sticky="nswe")
            tk.Label(g, text=u.name, bg=bgc, fg=TEXT, font=(FONT, 11), anchor="w").grid(row=r, column=1, sticky="nswe")
            if u.service_only or not u.meters:
                tk.Label(g, text="Service charge only - no meter readings needed", bg=bgc, fg=MUTED,
                         font=(FONT, 10, "italic"), anchor="w").grid(row=r, column=2, columnspan=len(heads) - 2, sticky="nswe", padx=6)
            for m in u.meters:
                base = 2 + 4 * meters.index(m.charge)
                if m.last is None and not m.required and not m.current and not m.previous:
                    # e.g. a house with no electricity sub-meter: nothing to type
                    tk.Label(g, text="no meter", bg=bgc, fg=MUTED, font=(FONT, 10, "italic"), anchor="w").grid(
                        row=r, column=base, columnspan=4, sticky="nswe", padx=6)
                    continue
                last_var = tk.StringVar(value=_plain(m.last) if m.last is not None else m.previous)
                if m.last is None or m.previous:
                    last = ttk.Entry(g, textvariable=last_var, width=10, justify="right", font=(FONT, 11))
                    last.grid(row=r, column=base, sticky="e", padx=6, pady=3)
                    self.order.append(last)
                else:
                    tk.Label(g, textvariable=last_var, bg=bgc, fg=MUTED, font=(FONT, 11), anchor="e").grid(
                        row=r, column=base, sticky="nswe", padx=6)
                var = tk.StringVar(value=m.current)
                e = ttk.Entry(g, textvariable=var, width=11, justify="right", font=(FONT, 12))
                e.grid(row=r, column=base + 1, sticky="e", padx=6, pady=3)
                used = tk.Label(g, text="", bg=bgc, fg=TEXT, font=(FONT, 11), anchor="e", width=8)
                used.grid(row=r, column=base + 2, sticky="nswe", padx=6)
                amount = tk.Label(g, text="", bg=bgc, fg=TEXT, font=(FONT, 11), anchor="e", width=11)
                amount.grid(row=r, column=base + 3, sticky="nswe", padx=6)
                cell = {"unit": u, "meter": m, "var": var, "last_var": last_var, "entry": e, "used": used,
                        "amount": amount, "problem": None}
                self.cells[(u.id, m.current_column)] = cell
                self.order.append(e)
                for v in (var, last_var):
                    v.trace_add("write", lambda *a, c=cell: (self._check(c), self.changed()))
                e.bind("<Return>", lambda ev, w=e: self._next(w))
                e.bind("<Down>", lambda ev, w=e: self._next(w))
                e.bind("<Up>", lambda ev, w=e: self._next(w, -1))
                e.bind("<FocusIn>", lambda ev, w=e: self.scroll.show(w))
                self._check(cell)
            self.problem_label = None
            r += 1
        for ci in range(len(heads)):
            g.grid_columnconfigure(ci, weight=1 if ci == 1 else 0)
        self._summary()
        self.dirty = False
        if self.order:
            first = next((c["entry"] for (uid, _), c in self.cells.items() if uid == focus_unit), self.order[0])
            self.after(150, lambda: (self.scroll.canvas.yview_moveto(0), first.focus_set(), self.scroll.show(first)))

    def _next(self, widget, step=1):
        i = self.order.index(widget) + step
        if 0 <= i < len(self.order):
            self.order[i].focus_set()
            self.order[i].select_range(0, "end")
        return "break"

    def _check(self, cell):
        m = cell["meter"]
        last_text = cell["last_var"].get() if (m.last is None or m.previous) else None
        problem, used, amount = check_reading(m, cell["var"].get(), last_text)
        if not cell["var"].get().strip():
            problem = None
        cell["problem"] = problem
        cell["used"].configure(text=f"{used:g}" if used is not None else "", fg=TEXT)
        cell["amount"].configure(text=f"{amount:,.2f}" if amount is not None else "", fg=TEXT)
        if problem:
            cell["used"].configure(text="check", fg=RED)
            cell["amount"].configure(text="", fg=RED)
        style = "Bad.TEntry" if problem else "TEntry"
        cell["entry"].configure(style=style)
        self._summary()

    def _summary(self):
        cells = list(self.cells.values())
        typed = sum(1 for c in cells if c["var"].get().strip())
        needed = [c for c in cells if c["meter"].required]
        missing = [c for c in needed if not c["var"].get().strip()]
        bad = [c for c in cells if c["problem"]]
        total = sum(float(c["amount"]["text"].replace(",", "")) for c in cells
                    if c["amount"]["text"] and not c["problem"])
        parts = [f"{typed} reading(s) typed", f"meters billed so far: KES {total:,.2f}"]
        if missing:
            parts.append(f"{len(missing)} still to type (e.g. {missing[0]['unit'].id} {missing[0]['meter'].charge})")
        if bad:
            first = bad[0]
            parts = [f"{len(bad)} to check - {first['unit'].id} {first['meter'].charge}: {first['problem']}"] + parts
        self.status.configure(text="   |   ".join(parts), fg=RED if bad else TEXT)

    def save(self):
        typed = {}
        for (uid, col), c in self.cells.items():
            d = typed.setdefault(uid, {})
            d[col] = c["var"].get()
            m = c["meter"]
            if m.previous_column and (m.last is None or m.previous):
                d[m.previous_column] = c["last_var"].get()
        try:
            path = save_readings(self.cfg, self.period, typed)
        except BillingError as e:
            messagebox.showerror("BILLFLOW", str(e).replace("; ", "\n"), parent=self)
            return False
        except Exception as e:  # never fail silently: say what happened, keep what was typed on screen
            messagebox.showerror("BILLFLOW", f"The readings could not be saved:\n\n{e}", parent=self)
            return False
        self.dirty = False
        self.status.configure(text=f"Saved. {self.status['text']}", fg=GREEN)
        if self.on_saved:
            self.on_saved(path)
        return True


# ---- payments ----------------------------------------------------------------------------------------------------

class PaymentsWindow(_Window):
    def __init__(self, master, cfg, period, on_saved=None):
        self.cfg, self.period, self.on_saved = cfg, period, on_saved
        self.path, rows, units = payments_sheet(cfg, period)
        self.units = units
        self.known = {u for u, _ in units}
        self.choices = [f"{u} - {n}" for u, n in units]
        super().__init__(master, f"Payments received - {month_label(period)}",
                         "One line for each payment received this month. Pick the unit (type its number or part of "
                         f"the name), then type the date (like 03/{period[5:]}/{period[:4]}), the receipt or PMT "
                         "reference and the amount. "
                         "A payment that comes in after the month is billed goes in next month.")
        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", padx=24)
        _button(bar, "+  Add a payment", self.add_row, primary=True).pack(side="left")
        self.scroll = _Scroll(self)
        self.scroll.pack(fill="both", expand=True, padx=24, pady=(10, 10))
        g = self.scroll.inner
        for ci, (h, w) in enumerate((("Unit", 30), ("Date", 12), ("Reference", 24), ("Amount (KES)", 12), ("Paid by", 16),
                                     ("", 30), ("", 3))):
            tk.Label(g, text=h, bg=BG, fg=MUTED, font=(FONT, 10, "bold"), anchor="w").grid(row=0, column=ci, sticky="w", padx=6)
        g.grid_columnconfigure(5, weight=1)
        self.rows, self.next_row = [], 1
        for r in rows:
            self.add_row(r, focus=False)
        if not rows:
            self.add_row(focus=True)
        self._summary()
        self.dirty = False

    def _label_for(self, cid):
        return next((c for c in self.choices if c.split(" - ", 1)[0] == cid), cid)

    def add_row(self, values=None, focus=True):
        g, r = self.scroll.inner, self.next_row
        self.next_row += 1
        values = values or {}
        row = {"vars": {}, "widgets": []}
        unit = ttk.Combobox(g, values=self.choices, width=30, font=(FONT, 11))
        unit.set(self._label_for(values.get("id", "")) if values.get("id") else "")
        unit.grid(row=r, column=0, sticky="w", padx=6, pady=3)
        unit.bind("<KeyRelease>", lambda e, c=unit: self._filter(c))
        row["unit"] = unit
        row["widgets"].append(unit)
        for ci, (key, w) in enumerate((("date", 12), ("reference", 24), ("amount", 12), ("deposit_by", 16)), start=1):
            v = tk.StringVar(value=values.get(key, ""))
            e = ttk.Entry(g, textvariable=v, width=w, font=(FONT, 11), justify="right" if key == "amount" else "left")
            e.grid(row=r, column=ci, sticky="w", padx=6, pady=3)
            v.trace_add("write", lambda *a: (self._check_all(), self.changed()))
            row["vars"][key] = v
            row["widgets"].append(e)
        unit.bind("<<ComboboxSelected>>", lambda e: (self._check_all(), self.changed()))
        unit.bind("<FocusOut>", lambda e, c=unit: (self._show_name(c), self._check_all(), self.changed()))
        row["problem"] = tk.Label(g, text="", bg=BG, fg=RED, font=(FONT, 10), anchor="w")
        row["problem"].grid(row=r, column=5, sticky="we", padx=6)
        x = tk.Button(g, text="✕", command=lambda rr=row: self.remove_row(rr), bg=BG, fg=MUTED, relief="flat", bd=0,
                      font=(FONT, 11), cursor="hand2")
        x.grid(row=r, column=6, padx=4)
        row["widgets"] += [row["problem"], x]
        self.rows.append(row)
        if focus:
            unit.focus_set()
            self.scroll.show(unit)
        self._check_all()
        return row

    def _show_name(self, combo):
        """'10039' becomes '10039 - Mark Luta', so it is plain whose payment this is."""
        typed = combo.get().strip()
        cid = typed.split(" - ", 1)[0].strip()
        full = self._label_for(cid)
        if full != typed and full != cid:
            combo.set(full)
        elif cid and " - " not in typed:
            matches = [c for c in self.choices if typed.lower() in c.lower()]
            if len(matches) == 1:                      # e.g. typed part of the name: "luta"
                combo.set(matches[0])

    def _filter(self, combo):
        """Typing in the unit box narrows the list to matching units (by number or name)."""
        t = combo.get().strip().lower()
        combo["values"] = [c for c in self.choices if t in c.lower()] or self.choices

    def remove_row(self, row):
        for w in row["widgets"]:
            w.destroy()
        self.rows.remove(row)
        self.changed()
        self._check_all()

    def _values(self, row):
        unit = row["unit"].get().strip()
        cid = unit.split(" - ", 1)[0].strip()
        return dict({k: v.get() for k, v in row["vars"].items()}, id=cid)

    def _check_all(self):
        seen = []
        for row in self.rows:
            vals = self._values(row)
            problem = check_payment(self.cfg, self.period, vals, self.known, seen)
            unfinished = problem and not (vals["amount"].strip() and vals["reference"].strip() and vals["date"].strip())
            row["problem"].configure(text=("Not finished yet - " + problem.lower()) if unfinished else (problem or ""),
                                     fg=MUTED if unfinished else RED)
            seen.append(vals)
        self._summary()

    def _summary(self):
        vals = [self._values(r) for r in self.rows]
        good = [v for v, r in zip(vals, self.rows) if not r["problem"]["text"] and v["amount"].strip()]
        total = 0.0
        for v in good:
            try:
                total += float(v["amount"].replace(",", ""))
            except ValueError:
                pass
        bad = sum(1 for r in self.rows if r["problem"]["text"])
        text = f"{len(good)} payment(s), KES {total:,.2f}"
        if bad:
            text += f"   |   {bad} line(s) to correct (in red)"
        self.status.configure(text=text, fg=RED if bad else TEXT)

    def save(self):
        try:
            path = save_payments(self.cfg, self.period, [self._values(r) for r in self.rows])
        except BillingError as e:
            messagebox.showerror("BILLFLOW", str(e).replace("; ", "\n"), parent=self)
            return False
        except Exception as e:  # never fail silently
            messagebox.showerror("BILLFLOW", f"The payments could not be saved:\n\n{e}", parent=self)
            return False
        self.dirty = False
        self.status.configure(text=f"Saved. {self.status['text']}", fg=GREEN)
        if self.on_saved:
            self.on_saved(path)
        return True


def style(root):
    s = ttk.Style(root)
    try:
        s.theme_use("clam")
    except tk.TclError:
        pass
    s.configure("TEntry", padding=4, fieldbackground="white", bordercolor=LINE, lightcolor=LINE, darkcolor=LINE)
    s.configure("Bad.TEntry", padding=4, fieldbackground="#ffebe9", bordercolor=RED, lightcolor=RED, darkcolor=RED)
    s.configure("TCombobox", padding=4)


def open_readings(master, cfg, period, on_saved=None, focus_unit=None):
    style(master)
    try:
        return ReadingsWindow(master, cfg, period, on_saved, focus_unit)
    except (EntryError, BillingError) as e:
        messagebox.showinfo("BILLFLOW", str(e), parent=master)


def open_payments(master, cfg, period, on_saved=None):
    style(master)
    try:
        return PaymentsWindow(master, cfg, period, on_saved)
    except (EntryError, BillingError) as e:
        messagebox.showinfo("BILLFLOW", str(e), parent=master)
