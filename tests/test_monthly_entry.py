"""Readings and payments typed inside BILLFLOW: what the screens show, what they save, and that the billing run
reads the saved files exactly as if they had been made in Excel."""
from decimal import Decimal

import pytest

from billflow.config import load_config
from billflow.engine import plan
from billflow.models import BillingError
from billflow.monthly_entry import (EntryError, check_payment, check_reading, payments_sheet, readings_sheet,
                                    save_payments, save_readings)

from test_statements import estate, _with_payments  # noqa: F401  (the same small estate: U1 and U2)


def _cfg(estate):
    return load_config(estate / "config.yml")


def test_sheet_lists_every_unit_with_last_months_reading_and_what_is_typed_so_far(estate):
    path, units = readings_sheet(_cfg(estate), "2026-11")
    assert path.name == "readings-2026-11.csv"
    u1, u2 = units
    assert (u1.id, u1.name, [m.charge for m in u1.meters]) == ("U1", "Ann Demo", ["Water Bill", "Electricity Bill"])
    water = u1.meters[0]
    assert water.last == Decimal("1010") and water.current == "1020" and water.rate == 180
    assert u2.meters[1].last is None and u2.meters[1].required is False      # U2 has no electricity meter


def test_a_new_month_starts_empty_with_last_month_filled_in(estate):
    _, units = readings_sheet(_cfg(estate), "2026-12")
    assert [m.current for m in units[0].meters] == ["", ""]
    assert [m.last for m in units[0].meters] == [Decimal("1020"), Decimal("700.5")]


@pytest.mark.parametrize("typed, problem, used, amount", [
    ("1030", None, Decimal(10), Decimal("1800.00")),
    ("1,030", None, Decimal(10), Decimal("1800.00")),
    ("", None, None, None),
    ("1015", "Lower than last month's 1020", None, None),
    ("ten", "'ten' is not a number", None, None),
])
def test_each_reading_is_checked_as_it_is_typed(estate, typed, problem, used, amount):
    _, units = readings_sheet(_cfg(estate), "2026-12")
    p, u, a = check_reading(units[0].meters[0], typed)
    assert (p if p is None else p.startswith(problem), u, a) == (problem if problem is None else True, used, amount)


def test_saved_readings_are_billed_exactly_like_a_hand_made_file(estate):
    cfg = _cfg(estate)
    path = save_readings(cfg, "2026-12", {"U1": {"water_current": "1030", "power_current": "750.5"},
                                          "U2": {"water_current": "40"}})
    assert path.read_text(encoding="utf-8").splitlines() == [
        "id,water_previous,water_current,power_previous,power_current", "U1,,1030,,750.5", "U2,,40,,"]
    res = {r.client_id: r for r in plan(cfg, "2026-12")}
    assert res["U1"].invoice.total == 4000 + 10 * 180 + 50 * 30
    assert res["U2"].invoice.total == 4000 + 9 * 180


def test_a_wrong_reading_is_never_saved(estate):
    with pytest.raises(BillingError, match="U1 Water Bill: Lower than last month's 1020"):
        save_readings(_cfg(estate), "2026-12", {"U1": {"water_current": "999"}})
    assert not (estate / "readings-2026-12.csv").exists()


def test_previous_reading_can_be_typed_when_last_months_file_has_none(estate):
    cfg = _cfg(estate)
    (estate / "readings-2026-11.csv").unlink()
    _, units = readings_sheet(cfg, "2026-12")
    assert units[0].meters[0].last is None
    assert check_reading(units[0].meters[0], "1030")[0].startswith("Last month's reading is not known")
    save_readings(cfg, "2026-12", {"U1": {"water_previous": "1000", "water_current": "1030"}})
    _, units = readings_sheet(cfg, "2026-12")
    assert units[0].meters[0].last == 1000 and units[0].meters[0].current == "1030"


def test_bought_unit_is_shown_as_service_only_with_no_meters(estate):
    cfg = (estate / "config.yml").read_text(encoding="utf-8")
    (estate / "config.yml").write_text(cfg.replace("rate_column: water_rate}", "rate_column: water_rate, skip_if: service_only}")
                                          .replace("required: false}", "required: false, skip_if: service_only}"), encoding="utf-8")
    lines = (estate / "clients.csv").read_text(encoding="utf-8").splitlines()
    (estate / "clients.csv").write_text("\n".join([lines[0] + ",service_only", lines[1] + ",yes", lines[2] + ","]) + "\n",
                                        encoding="utf-8")
    _, units = readings_sheet(_cfg(estate), "2026-12")
    assert units[0].service_only and units[0].meters == []
    assert not units[1].service_only and len(units[1].meters) == 2
    path = save_readings(_cfg(estate), "2026-12", {"U2": {"water_current": "40"}})     # the bought unit has no row
    assert path.read_text(encoding="utf-8").splitlines()[1:] == ["U2,,40,,"]


def test_payments_are_checked_and_saved_in_the_file_the_run_reads(estate):
    _with_payments(estate, "")
    cfg = _cfg(estate)
    path, rows, units = payments_sheet(cfg, "2026-11")
    assert rows == [] and units == [("U1", "Ann Demo"), ("U2", "Ben Demo")]
    known = {"U1", "U2"}
    good = {"id": "U1", "date": "03/11/2026", "reference": "PMT#880 & P041/02", "amount": "1,500", "deposit_by": "Ann"}
    assert check_payment(cfg, "2026-11", good, known) is None
    assert check_payment(cfg, "2026-11", dict(good, id="U9"), known) == "Unit U9 is not in the client list"
    assert check_payment(cfg, "2026-11", dict(good, date="03/12/2026"), known) == "The date must be in November 2026"
    assert check_payment(cfg, "2026-11", dict(good, reference=""), known) == "Type the receipt / PMT reference"
    assert check_payment(cfg, "2026-11", dict(good, amount="0"), known) == "Type the amount paid"
    assert check_payment(cfg, "2026-11", good, known, [good]) == "This payment is listed twice (same reference and amount)"
    assert check_payment(cfg, "2026-11", {}, known) is None                      # an empty row is ignored
    save_payments(cfg, "2026-11", [good, {}, dict(good, amount="700", date="2026-11-20")])
    assert path.read_text(encoding="utf-8").splitlines() == [
        "id,date,reference,amount,deposit_by", "U1,03/11/2026,PMT#880 & P041/02,1500,Ann",
        "U1,2026-11-20,PMT#880 & P041/02,700,Ann"]
    res = {r.client_id: r for r in plan(cfg, "2026-11")}
    assert res["U1"].message.startswith("2 payment(s) received: 2,200.00")
    with pytest.raises(BillingError, match="row 1: Unit U9"):
        save_payments(cfg, "2026-11", [dict(good, id="U9")])


def test_setup_without_payments_says_so_plainly(estate):
    with pytest.raises(EntryError, match="does not record payments"):
        payments_sheet(_cfg(estate), "2026-11")


# ---------------------------------------------------------------- the calm one-page screen

def _pump(root, seconds, until):
    import time
    end = time.time() + seconds
    while time.time() < end and not until():
        root.update()
        time.sleep(0.02)
    return until()


def test_home_screen_month_steps_check_and_create(estate, monkeypatch):
    import tkinter as tk
    from billflow import gui, home_gui
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display")
    _with_payments(estate, "U1,2026-11-03,PMT#880,1500,Ann\n")
    monkeypatch.setattr(home_gui, "load_settings", lambda: {"config": str(estate / "config.yml")})
    monkeypatch.setattr(home_gui, "save_settings", lambda d: None)
    monkeypatch.setattr(home_gui.messagebox, "askyesno", lambda *a, **k: True)
    try:
        app = home_gui.Home(root)
        assert app.cfg is not None and app.period            # opens on the setup used last time, on a month
        app._months("2026-11")
        assert "2 of 2 readings typed" in app.read_note["text"] or "All 2 readings typed" in app.read_note["text"]
        assert "1 payment typed, KES 1,500.00" in app.pay_note["text"]
        assert str(app.b_create["state"]) == "disabled"      # Check comes first
        app._check()
        assert _pump(root, 15, lambda: app.checked is not None)
        assert app.tile["ready"].get() == "2" and str(app.b_create["state"]) == "normal"
        rows = [app.tree.item(i)["values"] for i in app.tree.get_children()]
        assert [r[2] for r in rows] == ["Ready", "Ready"]
        app._create()
        assert _pump(root, 30, lambda: app.last_folder is not None)
        assert (estate / "units" / "Ann Demo_U1" / "2_Ann Demo.docx").exists()
        assert app.month_note["text"] == "Already billed" and "Done - 2 invoices made" in app.done_text["text"]
        assert [app.tree.item(i)["values"][2] for i in app.tree.get_children()] == ["Invoice made", "Invoice made"]
    finally:
        root.destroy()


def test_next_month_to_bill_follows_the_last_billed(estate):
    from billflow.monthly_entry import suggested_month
    from datetime import date
    cfg = _cfg(estate)
    assert suggested_month(cfg, date(2026, 12, 2)) == "2026-11"         # nothing billed yet: last month
    (estate / "billflow-state.json").write_text('{"last_seq": {}, "done": {"2026-10": ["U1"], "2026-12": ["U1"]}}',
                                               encoding="utf-8-sig")    # also readable with a BOM
    assert suggested_month(cfg) == "2027-01"
