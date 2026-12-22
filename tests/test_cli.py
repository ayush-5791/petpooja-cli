import json
import pytest
from click.testing import CliRunner
import petpooja as pp

HEAD = ["Item ID", "Category", "Item Name", "Variation", "Online Display Name", "Item Type",
        "Price", "Description", "Short Code", "Packing Charges"]


def row(i, name, price, var=""):
    return dict(zip(HEAD, [i, "Cat", name, var, "", "Item", price, "", "C" + i, "0.00"]))


class Fake:
    def __init__(self):
        self.rows = [row("1", "Dosa", "100.00"), row("2", "Peda", "50.00", "250 Gm"),
                     row("2", "Peda", "200.00", "1 Kg")]
        self.sent, self.accept = [], True

    def base_rows(self, ids=None):
        return HEAD, [dict(r) for r in self.rows]

    def areas(self):
        return []

    def import_csv(self, kind, text):
        import csv, io
        got = list(csv.DictReader(io.StringIO(text, newline="")))
        self.sent.append(got)
        if self.accept:
            new = pp.index(got)
            self.rows = [new.get(pp.row_key(r), r) for r in self.rows]
        return {"updated": len(got)}


@pytest.fixture
def env(tmp_path, monkeypatch):
    f = Fake()
    monkeypatch.setattr(pp, "Portal", lambda: f)
    monkeypatch.setattr(pp, "PLANS", tmp_path / "plans")
    monkeypatch.setattr(pp, "BACKUPS", tmp_path / "backups")
    monkeypatch.setattr(pp.time, "sleep", lambda s: None)
    return f, lambda *a: CliRunner().invoke(pp.cli, list(a)), tmp_path


def pid(t):
    return next((t / "plans").glob("*.json")).stem


def test_plan_sends_nothing_and_needs_yes(env):
    f, run, t = env
    assert run("set", "Dosa", "--price", "120").exit_code == 0
    assert run("apply", pid(t)).exit_code != 0
    assert f.sent == []


def test_apply_sends_only_that_row_and_only_once(env):
    f, run, t = env
    run("set", "2", "--variation", "1 Kg", "--price", "220")
    r = run("apply", pid(t), "--yes")
    assert r.exit_code == 0, r.output
    assert len(f.sent) == 1 and len(f.sent[0]) == 1
    assert f.sent[0][0]["Price"] == "220.00" and f.rows[1]["Price"] == "50.00"
    assert list((t / "backups").glob("*/base.csv"))
    assert run("apply", pid(t), "--yes").exit_code != 0 and len(f.sent) == 1


def test_refuses_when_live_value_moved(env):
    f, run, t = env
    run("set", "Dosa", "--price", "120")
    f.rows[0]["Price"] = "110.00"
    assert run("apply", pid(t), "--yes").exit_code != 0 and f.sent == []


def test_reports_when_portal_did_not_save(env):
    f, run, t = env
    f.accept = False
    run("set", "Dosa", "--description", "Crisp, with \"ghee\"")
    r = run("apply", pid(t), "--yes")
    assert r.exit_code != 0 and "NOT CONFIRMED" in r.output
    assert json.loads((t / "plans" / f"{pid(t)}.json").read_text(encoding="utf-8"))["status"] != "done"


def test_ambiguous_and_bad_price_refused(env):
    f, run, t = env
    assert run("set", "Peda", "--price", "10").exit_code != 0
    assert run("set", "Dosa", "--price", "abc").exit_code != 0
    assert run("set", "Dosa", "--price", "nan").exit_code != 0


def test_bulk_plans_only_differences(env):
    f, run, t = env
    rows = [dict(r) for r in f.rows]
    rows[0]["Price"] = "130"
    p = t / "edit.csv"
    p.write_text(pp.to_csv(HEAD, rows), newline="")
    assert run("bulk", str(p)).exit_code == 0
    assert len(json.loads((t / "plans" / f"{pid(t)}.json").read_text(encoding="utf-8"))["changes"]) == 1
