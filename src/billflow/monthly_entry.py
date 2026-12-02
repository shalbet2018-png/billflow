"""This month's meter readings and payments, typed inside BILLFLOW instead of in CSV files.

The screens use these functions; they read the same files the billing run reads (readings-YYYY-MM.csv,
payments-YYYY-MM.csv, named as in the setup) and save them back in the same form, so nothing else changes.
Every value is checked the same way the billing run checks it, while it is typed."""
import csv
from dataclasses import dataclass, field
from decimal import Decimal

from . import connectors  # noqa: F401  (registers the sources)
from .config import period_end, previous_period, resolve_path
from .engine import Context, _skipped
from .models import BillingError, to_money
from .payments import _settings as _pay_settings, parse_day
from .registry import SOURCES


class EntryError(Exception):
    """Something in the setup stops the entry screens (shown to the user as it is)."""


@dataclass
class Meter:
    charge: str                 # e.g. "Water Bill"
    current_column: str
    previous_column: str
    rate: Decimal = None
    required: bool = True
    last: Decimal = None        # last month's reading (None: not known, so it has to be typed)
    current: str = ""           # this month's reading as saved so far
    previous: str = ""          # a previous reading typed by hand (only used when `last` is not known)


@dataclass
class UnitRow:
    id: str
    name: str
    service_only: bool = False
    meters: list = field(default_factory=list)


def _clients(cfg, ctx):
    cc = cfg["clients"]
    rows = SOURCES[cc.get("type", "csv")](dict(cc, type=cc.get("type", "csv")), ctx)
    idc, namec = cc.get("id_column", "id"), cc.get("name_column", "name")
    out = []
    for r in rows:
        cid = str(r.get(idc, "")).strip()
        if cid:
            out.append((cid, r.get(namec, cid), r))
    return out


def _meter_charges(cfg):
    """The metered charges and the one readings file they share."""
    charges = [c for c in cfg.get("charges", []) if c.get("rule") == "metered"]
    if not charges:
        raise EntryError("This setup has no meter readings to type (no metered charges).")
    sources = {c["source"] for c in charges}
    if len(sources) > 1:
        raise EntryError("The meter readings come from more than one file, so they cannot be typed here.")
    name = sources.pop()
    src = (cfg.get("sources") or {}).get(name)
    if not src or src.get("type", "csv") != "csv":
        raise EntryError("Readings can only be typed here when they are kept in a CSV file.")
    return charges, name, src


def _csv_path(cfg, src, period):
    from .config import period_vars
    return resolve_path(cfg, src["path"], **period_vars(period))


def _read_csv(path):
    if not path.exists():
        return [], []
    with open(path, newline="", encoding="utf-8-sig") as fh:
        rd = csv.DictReader(fh)
        rows = [{str(k).strip(): ("" if v is None else str(v).strip()) for k, v in r.items() if k is not None} for r in rd]
        return [str(h).strip() for h in (rd.fieldnames or [])], rows


def _write_csv(path, columns, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with open(tmp, "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in columns})
    tmp.replace(path)          # never leaves a half-written file behind


def number(text):
    """A typed reading or amount as a number (commas allowed), or None when blank. Raises on anything else."""
    t = str(text or "").strip().replace(",", "")
    if not t:
        return None
    try:
        return Decimal(t)
    except Exception:
        raise BillingError(f"'{text}' is not a number")


# ---- readings ----------------------------------------------------------------------------------------------------

def readings_sheet(cfg, period):
    """(file, rows): every unit with its meters, last month's reading and anything already typed this month."""
    charges, src_name, src = _meter_charges(cfg)
    ctx = Context(cfg, period)
    key = src.get("key", "id")
    path = _csv_path(cfg, src, period)
    _, now_rows = _read_csv(path)
    now = {r.get(key, ""): r for r in now_rows}
    prev_path = _csv_path(cfg, src, previous_period(period))
    _, prev_rows = _read_csv(prev_path)
    prev = {r.get(key, ""): r for r in prev_rows}
    out = []
    for cid, name, row in _clients(cfg, ctx):
        unit = UnitRow(cid, name)
        for ch in charges:
            try:
                if _skipped(ch, row):
                    unit.service_only = True
                    continue
            except BillingError as e:
                raise EntryError(str(e))
            m = Meter(ch["name"], ch["current_column"], ch.get("previous_column", ""), required=ch.get("required", True))
            try:
                if "rate_column" in ch:
                    m.rate = to_money(row.get(ch["rate_column"]), "rate")
                elif "rate" in ch:
                    m.rate = to_money(ch["rate"], "rate")
            except BillingError:
                m.rate = None
            mine_now = now.get(cid, {})
            m.current = mine_now.get(m.current_column, "")
            m.previous = mine_now.get(m.previous_column, "") if m.previous_column else ""
            if ch.get("previous_from_last_month"):
                try:
                    m.last = number(prev.get(cid, {}).get(m.current_column, ""))
                except BillingError:
                    m.last = None
            if m.previous:
                try:
                    m.last = number(m.previous)
                except BillingError:
                    pass
            unit.meters.append(m)
        out.append(unit)
    return path, out


def check_reading(meter, text, previous_text=None):
    """(problem, used, amount) for a reading as typed. problem is None when it is fine; blank is allowed."""
    try:
        cur = number(text)
        last = number(previous_text) if previous_text not in (None, "") else meter.last
    except BillingError as e:
        return str(e), None, None
    if cur is None:
        return None, None, None
    if last is None:
        return "Last month's reading is not known - type it in the 'last' box", None, None
    if cur < last:
        return f"Lower than last month's {last:g} - check the meter", None, None
    used = cur - last
    amount = (used * meter.rate).quantize(Decimal("0.01")) if meter.rate is not None else None
    return None, used, amount


def save_readings(cfg, period, typed):
    """Saves this month's readings file. typed = {unit: {column: text}} (the current readings, and a previous
    reading where last month's is not known). Units and columns not typed here are kept as they were."""
    charges, src_name, src = _meter_charges(cfg)
    path, units = readings_sheet(cfg, period)
    key = src.get("key", "id")
    columns, rows = _read_csv(path)
    by_id = {r.get(key, ""): r for r in rows}
    wanted = [key] + [c for ch in charges for c in (ch.get("previous_column"), ch["current_column"]) if c]
    for c in wanted:
        if c not in columns:
            columns.append(c)
    problems = []
    for unit in units:
        given = typed.get(unit.id, {})
        for m in unit.meters:
            cur = given.get(m.current_column, m.current)
            prev = given.get(m.previous_column, m.previous) if m.previous_column else ""
            problem, _, _ = check_reading(m, cur, prev or None)
            if problem and (cur or "").strip():
                problems.append(f"{unit.id} {m.charge}: {problem}")
            r = by_id.setdefault(unit.id, {key: unit.id})
            r[m.current_column] = (cur or "").strip().replace(",", "")
            if m.previous_column:
                r[m.previous_column] = (prev or "").strip().replace(",", "")
    if problems:
        raise BillingError("Not saved - please correct: " + "; ".join(problems))
    listed = [u.id for u in units if u.id in by_id]          # bought units (no meters) have no readings row
    order = listed + [k for k in by_id if k not in set(listed)]
    _write_csv(path, columns, [by_id[k] for k in order])
    return path


def readings_progress(cfg, period):
    """(typed, needed) for the readings card, or None when readings are not typed in BILLFLOW for this setup."""
    try:
        _, units = readings_sheet(cfg, period)
    except (EntryError, BillingError):
        return None
    needed = [m for u in units for m in u.meters if m.required]
    typed = [m for m in needed if str(m.current).strip()]
    return len(typed), len(needed)


# ---- which month ------------------------------------------------------------------------------------------------

def billed_months(cfg):
    """Months already billed (from BILLFLOW's record of finished runs), oldest first."""
    from .engine import _load_state
    return sorted(_load_state(cfg).get("done", {}))


def suggested_month(cfg, today=None):
    """The month to offer first: the one after the last month billed, or last month for a new setup."""
    from datetime import date
    done = billed_months(cfg)
    if done:
        y, m = map(int, done[-1].split("-"))
    else:
        today = today or date.today()
        y, m = today.year, today.month - 1
        if m == 0:
            y, m = y - 1, 12
        return f"{y}-{m:02d}"
    return f"{y + (m == 12)}-{1 if m == 12 else m + 1:02d}"


# ---- payments ----------------------------------------------------------------------------------------------------

PAY_FIELDS = ("id", "date", "reference", "amount", "deposit_by")


def _pay_source(cfg):
    s = _pay_settings(cfg)
    if not s["source"]:
        raise EntryError("This setup does not record payments.")
    src = (cfg.get("sources") or {}).get(s["source"])
    if not src or src.get("type", "csv") != "csv":
        raise EntryError("Payments can only be typed here when they are kept in a CSV file.")
    return s, src


def payments_progress(cfg, period):
    """(count, total) of this month's payments for the payments card, or None when payments are not recorded."""
    try:
        _, rows, _ = payments_sheet(cfg, period)
    except (EntryError, BillingError):
        return None
    total = Decimal(0)
    for r in rows:
        try:
            total += number(r.get("amount")) or 0
        except BillingError:
            pass
    return len(rows), total


def payments_sheet(cfg, period):
    """(file, rows, units): this month's payments as plain dicts (id, date, reference, amount, deposit_by)."""
    s, src = _pay_source(cfg)
    key = src.get("key", "id")
    path = _csv_path(cfg, src, period)
    _, rows = _read_csv(path)
    out = [{"id": r.get(key, ""), "date": r.get(s["date"], ""), "reference": r.get(s["reference"], ""),
            "amount": r.get(s["amount"], ""), "deposit_by": r.get(s["deposit_by"], "")} for r in rows]
    units = [(cid, name) for cid, name, _ in _clients(cfg, Context(cfg, period))]
    return path, out, units


def check_payment(cfg, period, row, known_ids, others=()):
    """The problem with one payment row as typed, or None. A completely blank row is fine (it is ignored)."""
    if not any(str(row.get(f, "")).strip() for f in PAY_FIELDS):
        return None
    s = _pay_settings(cfg)
    cid = str(row.get("id", "")).strip()
    if not cid:
        return "Choose the unit"
    if cid not in known_ids:
        return f"Unit {cid} is not in the client list"
    try:
        when = parse_day(row.get("date"), s["order"])
    except BillingError as e:
        return str(e)
    if not (period_end(period).replace(day=1) <= when <= period_end(period)):
        return f"The date must be in {period_end(period):%B %Y}"
    ref = str(row.get("reference", "")).strip()
    if not ref:
        return "Type the receipt / PMT reference"
    try:
        amount = number(row.get("amount"))
    except BillingError as e:
        return str(e)
    if amount is None or amount <= 0:
        return "Type the amount paid"
    norm = ("".join(ref.split()).lower(), amount)
    for o in others:
        try:
            if ("".join(str(o.get("reference", "")).split()).lower(), number(o.get("amount"))) == norm:
                return "This payment is listed twice (same reference and amount)"
        except BillingError:
            continue
    return None


def save_payments(cfg, period, rows):
    """Saves this month's payments file. Blank rows are dropped; any other problem stops the save."""
    s, src = _pay_source(cfg)
    key = src.get("key", "id")
    path, _, units = payments_sheet(cfg, period)
    known = {u for u, _ in units}
    keep, problems = [], []
    for i, r in enumerate(rows):
        problem = check_payment(cfg, period, r, known, rows[:i])
        if problem:
            problems.append(f"row {i + 1}: {problem}")
        elif any(str(r.get(f, "")).strip() for f in PAY_FIELDS):
            keep.append(r)
    if problems:
        raise BillingError("Not saved - please correct: " + "; ".join(problems))
    columns = [key, s["date"], s["reference"], s["amount"], s["deposit_by"]]
    out = [{key: r["id"].strip(), s["date"]: str(r["date"]).strip(), s["reference"]: str(r["reference"]).strip(),
            s["amount"]: str(r["amount"]).strip().replace(",", ""), s["deposit_by"]: str(r.get("deposit_by", "")).strip()}
           for r in keep]
    _write_csv(path, columns, out)
    return path
