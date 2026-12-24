"""The workbook: made, filled twice from the demo, and still holding what the owner typed."""
import csv, datetime as dt, re

import openpyxl, pytest

import pp_sheet
from test_demo import demo  # noqa: F401  (fixture)

DAY = dt.date(2026, 12, 3)


def cells(path, tab):
    return [r for r in openpyxl.load_workbook(path)[tab].iter_rows(min_row=2, values_only=True) if r[0]]


def test_blank_file_has_every_tab_and_reads_nothing(demo, tmp_path):  # noqa: F811
    f = tmp_path / "kit.xlsx"
    demo("sheet", str(f), "--blank")
    wb = openpyxl.load_workbook(f)
    assert set(pp_sheet.HEADS) < set(wb.sheetnames) and wb.active.title == "Start here"
    assert not cells(f, "Data_Days")
    assert "already there" in demo("sheet", str(f), "--blank", ok=False)


def test_second_run_adds_days_and_keeps_typing(demo, tmp_path):  # noqa: F811
    f = tmp_path / "kit.xlsx"
    demo("sheet", str(f), "--from", "2026-11-25", "--to", "2026-12-01", "--weeks", "1")
    assert len(cells(f, "Data_Days")) == 7 * 4
    wb = openpyxl.load_workbook(f)
    wb["Monthly input"]["J13"], wb["Actions"]["F8"], wb["Settings"]["C17"] = 380000, "Head chef", 0.5
    wb.save(f)
    demo("sheet", str(f), "--to", str(DAY), "--weeks", "1")
    days = cells(f, "Data_Days")
    assert len(days) == len({(r[0], r[1]) for r in days}) == 9 * 4
    wb = openpyxl.load_workbook(f)
    assert (wb["Monthly input"]["J13"].value, wb["Actions"]["F8"].value, wb["Settings"]["C17"].value) == (380000, "Head chef", 0.5)
    assert wb["Data_Days"]["H30"].value.startswith("=IF(") and len(wb["Dashboard"]._charts) == 8
    assert (tmp_path / "kit (before last update).xlsx").exists()
    assert wb["Start here"]["C5"].value.startswith("OK")


def test_refuses_an_open_a_foreign_and_a_wrong_year_file(demo, tmp_path):  # noqa: F811
    f = tmp_path / "kit.xlsx"
    openpyxl.Workbook().save(f)
    assert "not made by this" in demo("sheet", str(f), ok=False)
    (tmp_path / "~$kit.xlsx").write_text("")
    assert "open in Excel" in demo("sheet", str(f), ok=False)
    g = tmp_path / "old.xlsx"
    demo("sheet", str(g), "--from", "2026-03-01", "--to", "2026-03-02", "--weeks", "0")
    assert "Start a new file" in demo("sheet", str(g), "--to", "2026-04-02", ok=False)


def test_days_by_channel(demo):  # noqa: F811
    text = demo("days", "--from", "2026-12-01", "--to", "2026-12-02")
    assert len(re.findall("Zomato", text)) == 2


def test_swiggy_charges_leave_out_gst_paid_for_the_customer(tmp_path):
    f = tmp_path / "s.csv"
    head = ["Order Date", "Total Swiggy fee (including taxes) S = P + Q + U1", "Total of Order Level Adjustments V", "GST Deduction X/V 9(5) U2"]
    with open(f, "w", newline="") as fh:
        csv.writer(fh).writerows([head, ["2026-11-01 08:05:30", "95.60", "20", "15"], ["2026-11-30 21:00:00", "1,004.40", "", "0"]])
    assert round(pp_sheet.swiggy_charges(f)[dt.date(2026, 11, 1)], 2) == 1105.0


def test_portal_that_stops_answering_keeps_what_was_read(monkeypatch, tmp_path):
    import click, petpooja as pp, pp_demo, pp_inventory
    monkeypatch.setattr(pp, "HOME", tmp_path)
    monkeypatch.setattr(pp_sheet.time, "sleep", lambda s: None)
    real, calls = pp_inventory.food_cost, []

    def flaky(p, a, b):
        calls.append(a)
        if len(calls) > 1:
            raise click.ClickException("Petpooja did not answer (ReadTimeout).")
        return real(p, a, b)
    monkeypatch.setattr(pp_inventory, "food_cost", flaky)
    wb = pp_sheet.new_book(dt.date(2026, 4, 1))
    got = pp_sheet.fill_book(pp_demo.DemoPortal(), wb, dt.date(2026, 11, 29), DAY, 0, lambda s: None)
    assert "did not answer" in got["stopped"] and len(calls) == 4
    assert [r[1] for r in pp_sheet.read_rows(wb["Data_Periods"])] == [dt.date(2026, 11, 1)]
    assert wb["Start here"]["C5"].value.startswith("CHECK")


def test_an_empty_kit_from_last_year_moves_to_this_one(demo, tmp_path):  # noqa: F811
    f = tmp_path / "kit.xlsx"
    wb = pp_sheet.new_book(dt.date(2025, 4, 1))
    pp_sheet.save_book(wb, f)
    demo("sheet", str(f), "--from", "2026-12-01", "--to", "2026-12-02", "--weeks", "0")
    assert len(cells(f, "Data_Days")) == 8
    assert openpyxl.load_workbook(f)["Settings"][pp_sheet.S["first"].split("!")[1].replace("$", "")].value.year == 2026


def test_every_cost_line_has_a_row_and_reaches_the_profit(demo):  # noqa: F811
    wb = pp_sheet.new_book(dt.date(2026, 4, 1))
    rows = {wb["Monthly input"][f"B{r}"].value for r in range(6, pp_sheet.LAST_INPUT + 1)}
    for key, _, text, repeats, _ in pp_sheet.EXPENSES:
        assert text in rows
        carried = wb["Expenses"][f"D{pp_sheet.ER[key]}"].value
        assert f"'Monthly input'!D{pp_sheet.IN[key]}" in carried and carried.endswith(f"C{pp_sheet.ER[key]})" if repeats else ",0)")
