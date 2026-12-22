"""Every new kind of write, against a small stand-in for the portal."""
import copy, csv, datetime as dt, io, json
from pathlib import Path

import click, pytest
from click.testing import CliRunner

import petpooja as pp, pp_inventory as inv, pp_menu, pp_reports as rep

ITEM = json.loads((Path(__file__).parent / "fixtures/forms.json").read_text(encoding="utf-8"))[-1][0]
PNG = b"\x89PNG\r\n\x1a\n" + b"\0" * 8 + (800).to_bytes(4, "big") + (600).to_bytes(4, "big")
BASE = ["Item ID", "Category", "Item Name", "Variation", "Online Display Name", "Item Type", "Price", "Description",
        "Short Code", "Packing Charges", "HSN Code", "Goods/Services"]
AREA = ["Item ID", "Category", "Item Name", "Base Price", "Container Charge", "Dietary", "Swiggy", "Available"]


class Reply:
    def __init__(self, d): self.d = d
    def json(self): return self.d


class Fake:
    """Holds state, so a write that does not land is seen as not landing."""
    def __init__(self):
        self.base = [dict(zip(BASE, [i, "Snacks", n, "", "", "Item", pr, "", c, "0.00", "", ""]))
                     for i, n, pr, c in (("1", "Dosa", "100.00", "D1"), ("2", "Idli", "60.00", "I1"), ("3", "Water", "0.00", "W1"))]
        self.area = [dict(zip(AREA, [r["Item ID"], "Snacks", r["Item Name"], r["Price"], "0", "veg", "120.00", "Yes"])) for r in self.base]
        self.items = {}
        for r in self.base:
            i = copy.deepcopy(ITEM)
            i["id"] = int(r["Item ID"]); i["info"]["name"] = r["Item Name"]; i["taxes"]["tax_ids"] = [1, 2]
            self.items[r["Item ID"]] = i
        self.on, self.sent, self.ignore, self.side = {k: 1 for k in self.items}, [], False, None
        self.trigger = {"id": 7, "createdAt": "2026-12-05T10:00:00+05:30"}

    def base_rows(self, ids=None): return BASE, [dict(r) for r in self.base]
    def areas(self): return [{"id": 9, "name": "Swiggy"}, {"id": 8, "name": "Dining"}]
    def area_rows(self, a): return AREA, [dict(r) for r in self.area] if str(a) == "9" else []
    def categories(self): return [{"id": 11, "name": "Snacks"}]

    def import_csv(self, kind, text):
        got = list(csv.DictReader(io.StringIO(text, newline="")))
        self.sent.append((kind, got))
        mine = self.area if kind == "area-price" else self.base
        for g in got:
            next(r for r in mine if r["Item ID"] == g["Item ID"]).update({} if self.ignore else g)
        return {"updated": len(got)}

    def api(self, path, **q):
        if path.endswith("/area-status"):
            return {"master_status": self.on[path.split("/")[3]]}
        if path == "/menu/taxes/picker":
            return {"data": [{"id": 5, "label": "GST 5%", "status": 1, "twinComponents": [{"id": 5}, {"id": 6}]}]}
        if path == "/menu/trigger/integration-outlets":
            return [{"userId": 5409, "name": "Zomato", "menuTriggerType": 2, "outlets": [
                {"mappedId": 1, "restaurantId": 3, "clientRestaurantId": "x", "lastTrigger": dict(self.trigger), "lastTriggerState": "success"}]}]
        return copy.deepcopy(self.items[path.split("/")[3]])

    def call(self, method, url, json=None, files=None, **kw):
        self.sent.append((method, url.split("/api/v1")[-1], json))
        if url.endswith("/uploads/temp"):
            return Reply({"key": "tmp/1.png", "url": ""})
        if self.ignore:
            return Reply({"success": 1, "data": {"id": 1}})
        if method == "PATCH":
            for i in json["item_ids"]:
                self.on[str(i)] = int(json["value"])
        elif method == "PUT":
            i = self.items[url.split("/")[-1]]
            i["taxes"]["tax_ids"] = json["taxes"]["tax_ids"]
            for slot, key in json.get("images", {}).get("platform", {}).items():
                i["images"]["platformFiles"][slot] = "stored.png"
            if self.side:
                i["info"]["price"] = self.side
        elif url.endswith("/menu/items"):
            new = copy.deepcopy(ITEM)
            new["info"].update(name=json["info"]["name"], price=json["info"]["price"])
            new["taxes"] = json["taxes"]
            self.items["77"] = new
            return Reply({"data": {"id": 77}})
        elif url.endswith("/publish"):
            self.trigger["id"] = 8
        return Reply({"success": 1, "data": []})


@pytest.fixture
def env(tmp_path, monkeypatch):
    f = Fake()
    monkeypatch.setattr(pp, "Portal", lambda: f)
    monkeypatch.setattr(pp, "PLANS", tmp_path / "plans")
    monkeypatch.setattr(pp, "BACKUPS", tmp_path / "backups")
    monkeypatch.setattr(pp.time, "sleep", lambda s: None)
    monkeypatch.setattr(pp_menu, "FREEZE", [])

    def run(*a, ok=True):
        r = CliRunner().invoke(pp.cli, list(a))
        assert (r.exit_code == 0) == ok, r.output + repr(r.exception)
        return r.output

    def go(ok=True):
        return run("apply", max((tmp_path / "plans").glob("*.json"), key=lambda x: x.stat().st_mtime).stem, "--yes", ok=ok)
    return f, run, go, tmp_path


def test_master_switch(env):
    f, run, go, _ = env
    run("switch", "Dosa", "--off")
    assert f.sent == []
    go()
    assert f.sent == [("PATCH", "/menu/items/bulk", {"item_ids": [1], "action": "status", "value": False})]
    assert f.on == {"1": 0, "2": 1, "3": 1}


def test_area_switch_keeps_the_area_price(env):
    f, run, go, _ = env
    run("switch", "Dosa", "--off", "--area", "swiggy")
    go()
    assert [r["Available"] for r in f.area] == ["No", "Yes", "Yes"] and f.area[0]["Swiggy"] == "120.00"
    assert len(f.sent) == 1 and len(f.sent[0][1]) == 1


def test_wide_matches_need_all_and_unconfirmed_writes_fail(env):
    f, run, go, _ = env
    run("switch", "d", "--off", ok=False)
    run("switch", "Dosa", "--off")
    f.ignore = True
    assert "NOT CONFIRMED" in go(ok=False)
    go(ok=False)        # and it can never be sent twice
    assert len(f.sent) == 1


def test_reprice_rounds_and_skips_zero_prices(env):
    f, run, go, _ = env
    run("reprice", "--category", "snacks", "--percent", "7.5", "--round", "5")
    go()
    assert [r["Price"] for r in f.base] == ["110.00", "65.00", "0.00"]
    run("reprice", "Dosa", "--amount", "-10", "--area", "Swiggy")
    go()
    assert f.area[0]["Swiggy"] == "110.00" and f.area[1]["Swiggy"] == "120.00"
    run("reprice", "Dosa", "--amount", "-500", ok=False)


def test_tax_sends_the_whole_form_and_reports_side_effects(env):
    f, run, go, _ = env
    run("tax", "Dosa", "--to", "18%", ok=False)
    run("tax", "Dosa", "--to", "gst 5%")
    f.side = 1
    said = go()
    body = f.sent[-1][2]
    assert body["taxes"] == {"tax_ids": [5, 6]} and "images" not in body and body["info"]["name"] == "Dosa"
    assert "info.price" in said


def test_image_goes_only_to_the_chosen_platform_and_must_not_change_after_approval(env):
    f, run, go, t = env
    pic = t / "dosa.png"
    pic.write_bytes(PNG)
    run("image", "Dosa", str(pic), "--for", "swiggy")
    assert f.sent == []
    pic.write_bytes(PNG + b"x")
    go(ok=False)
    assert f.sent == []
    run("image", "Dosa", str(pic), "--for", "swiggy")
    go()
    assert f.sent[-1][2]["images"] == {"platform": {"swiggy": "tmp/1.png"}}
    pic.write_bytes(b"GIF89a")
    run("image", "Dosa", str(pic), ok=False)


def test_new_items_are_checked_then_created(env):
    f, run, go, t = env
    sheet = t / "new.csv"
    head = "Name,Category,Price,Short Code,GST\n"
    for bad in ("Dosa,Snacks,50,N1,GST 5%", "Vada,Nope,50,N1,GST 5%", "Vada,Snacks,50,D1,GST 5%", "Vada,Snacks,x,N1,GST 5%", "Vada,Snacks,50,N1,GST 18%"):
        sheet.write_text(head + bad)
        run("add", str(sheet), ok=False)
    sheet.write_text(head + "Vada,Snacks,50,N1,GST 5%")
    assert "on in: Dining" in run("add", str(sheet))
    go()
    body = f.sent[-1][2]
    assert body["info"]["name"] == "Vada" and body["taxes"]["tax_ids"] == [5, 6]
    assert {r["restaurant_area_id"]: r["status"] for r in body["channels"]["in_house"]} == {9: 0, 8: 1}


def test_publish_sends_only_the_named_platform_and_respects_the_freeze(env, monkeypatch):
    f, run, go, _ = env
    run("publish", "zomato")
    now = dt.datetime.now(dt.timezone.utc)
    monkeypatch.setattr(pp_menu, "FREEZE", [((now - dt.timedelta(1)).isoformat(), (now + dt.timedelta(1)).isoformat())])
    go(ok=False)
    run("publish", "zomato", ok=False)
    assert f.sent == []
    monkeypatch.setattr(pp_menu, "FREEZE", [])
    go()
    assert f.sent == [("POST", "/menu/trigger/publish", {"integrations": [
        {"userId": 5409, "outlets": [{"rid": 3, "clientRestaurantId": "x"}]}]})]


def test_christmas_freeze_times():
    at = lambda s: dt.datetime.fromisoformat(s)  # noqa: E731
    assert pp_menu.frozen("Zomato", at("2026-12-25T10:00:00+05:30")) and pp_menu.frozen("swiggy", at("2026-12-31T22:59:00+05:30"))
    assert not pp_menu.frozen("Zomato", at("2026-12-25T23:00:00+05:30")) and not pp_menu.frozen("Eksecond", at("2026-12-25T12:00:00+05:30"))


def test_stock_count(env, monkeypatch):
    f, run, go, t = env
    book = {"Sugar": {"qty": 10.0, "unit": "Kg", "category": "Dry"}, "Salt": {"qty": 5.0, "unit": "Kg", "category": "Dry"}}
    monkeypatch.setattr(inv, "closing", lambda p, day: copy.deepcopy(book))
    monkeypatch.setattr(inv, "stock", lambda p: [{"id": k, "name": k, "qty": v["qty"], "unit": "Kg"} for k, v in book.items()])
    monkeypatch.setattr(inv, "outlet", lambda p: "1")

    def call(method, url, data=None, files=None, **kw):
        import openpyxl
        if files:
            rows = list(openpyxl.load_workbook(io.BytesIO(files["upload_manualstock"][1])).active.iter_rows(values_only=True))
            f.sent.append(rows[1:])
            for r in rows[1:]:
                book[r[1]]["qty"] = r[3]
            return Reply({"error": 0})
        return Reply({"inprocess": 0})
    f.call = call
    sheet, head = t / "count.csv", "Category,Raw Material,Unit,Book Stock,Counted\n"
    for bad in ("Dry,Sugar,Kg,10,abc", "Dry,Pepper,Kg,1,2", "Dry,Sugar,pcs,10,8"):
        sheet.write_text(head + bad)
        run("count", str(sheet), ok=False)
    sheet.write_text(head + "Dry,Sugar,Kg,10,8.5\nDry,Salt,Kg,5,\n")
    run("count", str(sheet))
    go()
    assert [r[1:5] for r in f.sent[0]] == [("Sugar", "10 Kg", 8.5, "Kg")] and book["Salt"]["qty"] == 5.0
    run("count", str(sheet), "--date", "2020-01-01", ok=False)


def test_variance_is_counted_minus_book_in_rupees():
    row = {"name": "Sugar", "unit": "Kg", "used": 50.0, "excess": 0.0, "shortage": 2.0}
    got = inv.variance_rows([row, {**row, "name": "Salt", "shortage": 0.0}], {"Sugar": 45.0})
    assert [(r["name"], r["gap"], r["rupees"], r["pct_of_use"]) for r in got] == [("Sugar", -2.0, -90.0, -4.0)]


def test_report_columns_come_from_the_server_and_unlabelled_data_is_refused():
    class P:
        fields = '{"1": "Non Taxable", "0": "Percentage (%)"}'
        def call(self, *a, **k):
            return Reply({"final_result": [["7", "0.00"]], "fields": self.fields})
    r = {"id": "71", "name": "x", "filters": [], "columns": {}}
    day = dt.date(2026, 12, 20)
    assert rep.run(P(), r, day, day) == [{"Percentage (%)": "7", "Non Taxable": "0.00"}]
    P.fields = '{"0": "Only one"}'
    with pytest.raises(click.ClickException):
        rep.run(P(), r, day, day)


def test_report_filters_and_privacy():
    r = {"filters": [{"table": "B", "field": "created_date", "alias": "Order Date", "re_type": "date_range"},
                     {"table": "B", "field": "status", "alias": "Order Status", "value": "1,3", "re_type": "dropdown",
                      "custom_value": "multivalue", "list": [{"1,3": "Success", "0": "Cancelled"}]}]}
    day = dt.date(2026, 12, 20)
    assert rep.build_filter(r, day, day, {})[-1]["value"] == ["1", "3"]
    assert rep.build_filter(r, day, day, {"order status": "cancelled"})[-1]["value"] == ["0"]
    with pytest.raises(click.ClickException):
        rep.build_filter(r, day, day, {"colour": "red"})
    row = rep.hide([{"Customer Phone": "98", "Name": "A", "Total": "5"}])[0]
    assert row == {"Customer Phone": "(hidden)", "Name": "(hidden)", "Total": "5"}
    assert rep.hide([{"Name": "Samosa", "Qty.": "1"}])[0]["Name"] == "Samosa"


def test_food_cost_shows_loss_makers_the_portal_leaves_blank(env, monkeypatch):
    f, run, _, _ = env
    head = ["Item", "Selling Quantity", "Selling Amount ₹", "Purchase Amount ₹", "Food Cost %"]
    rows = [["Box", "1", "500", "12000", ""], ["Laddu", "2", "1,000", "400", "40"]]
    cells = lambda tag, r: "<tr>" + "".join(f"<{tag}>{c}</{tag}>" for c in r) + "</tr>"  # noqa: E731
    page = inv.html.fromstring("<table>" + cells("th", head) + "".join(cells("td", r) for r in rows) + "</table>")
    monkeypatch.setattr(inv, "pages", lambda *a: [page])
    said = run("food-cost")
    assert "Cost above the selling price: 1" in said and "2400%" in said and "food cost 40% on those" in said


def test_a_list_that_stops_early_is_an_error(monkeypatch):
    docs = iter(["Showing 1 to 100 of 250 records", "nothing here"])
    monkeypatch.setattr(inv, "fetch", lambda *a: inv.html.fromstring(f"<p>{next(docs)}</p>"))
    with pytest.raises(click.ClickException):
        list(inv.pages(None, "/x/", {}))
