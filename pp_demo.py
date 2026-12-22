"""An invented restaurant, so the tool can be tried without a Petpooja account.

`petpooja --demo <command>` answers every request from here. It never touches the network, and it keeps its
plans and backups in a separate folder so a demo plan can never be applied to a real menu.
"""
import csv, datetime as dt, io, json, random

import click

import petpooja as pp

MENU = [  # name, category, price, food cost %, popularity, trend (last 28 days against before), short code
    ("Masala Dosa", "South Indian", 140, 27, 60, 1.25, "SI01"), ("Idli Sambar", "South Indian", 90, 24, 42, 1.05, "SI02"),
    ("Rava Dosa", "South Indian", 160, 29, 22, 0.80, "SI03"), ("Medu Vada", "South Indian", 95, 30, 25, 1.10, "SI04"),
    ("Paneer Butter Masala", "North Indian", 290, 36, 38, 1.18, "NI01"), ("Dal Makhani", "North Indian", 240, 26, 30, 0.95, "NI02"),
    ("Chole Bhature", "North Indian", 180, 31, 45, 1.32, "NI03"), ("Veg Thali", "North Indian", 260, 38, 34, 1.45, "NI04"),
    ("Kadai Paneer", "North Indian", 295, 37, 18, 0.72, "NI05"), ("Butter Naan", "North Indian", 55, 18, 70, 1.08, "NI06"),
    ("Veg Biryani", "Rice", 230, 33, 28, 0.90, "RI01"), ("Jeera Rice", "Rice", 150, 20, 16, 1.00, "RI02"),
    ("Samosa", "Snacks", 30, 34, 90, 0.76, "SN01"), ("Pav Bhaji", "Snacks", 170, 30, 33, 1.12, "SN02"),
    ("Paneer Tikka", "Snacks", 270, 41, 20, 0.85, "SN03"), ("Masala Chai", "Drinks", 40, 15, 85, 1.04, "DR01"),
    ("Sweet Lassi", "Drinks", 90, 28, 24, 0.70, "DR02"), ("Gulab Jamun", "Sweets", 80, 112, 26, 1.15, "SW01"),
    ("Rasmalai", "Sweets", 110, 44, 14, 1.20, "SW02"), ("Mango Kulfi", "Sweets", 95, 35, 0, 1.00, "SW03"),
    ("Corn Soup", "Snacks", 130, 25, 0, 1.00, "SN04"), ("Masala Papad", "Snacks", 60, 22, 0, 1.00, "SN05")]
STOCK = [  # name, category, unit, price, opening, bought, used, wasted, shortage, excess
    ("Paneer", "Dairy", "Kg", 380, 12, 60, 58, 1, 4.5, 0), ("Butter", "Dairy", "Kg", 520, 6, 20, 19, 0, 1.2, 0),
    ("Refined Oil", "Grocery", "Ltr", 135, 40, 90, 101, 0, 6, 0), ("Basmati Rice", "Grocery", "Kg", 110, 50, 75, 82, 0, 0, 2),
    ("Dosa Batter", "Prep", "Kg", 60, 10, 0, 34, 0, 0, 0), ("Cashew", "Dry Fruit", "Kg", 850, 3, 5, 4.2, 0, 0.9, 0),
    ("Tomato", "Vegetable", "Kg", 40, 15, 80, 77, 5, 0, 1.5), ("Saffron", "Dry Fruit", "Gm", 210, 20, 25, 0, 0, 0, 0)]
CHANNELS = [("Dining", "Dine In", 0.36, 0.01), ("Zomato", "Delivery", 0.33, 0.27), ("Swiggy", "Delivery", 0.24, 0.22),
            ("Cashier", "Dine In", 0.07, 0.0)]
AREAS = [{"id": 1, "name": "Dining"}, {"id": 2, "name": "Zomato"}, {"id": 3, "name": "Swiggy"}]
BASE = ["Item ID", "Category", "Item Name", "Variation", "Online Display Name", "Item Type", "Price", "Description",
        "Short Code", "Packing Charges", "HSN Code", "Goods/Services"]
AREA = ["Item ID", "Category", "Item Name", "Variation", "Item Type", "Base Price"]
REPORTS = {"1": "Item Wise Sales", "5": "Day Wise Summary", "14": "Hourly Item Wise Sales", "58": "Sub Order Type Summary",
           "66": "Item Wise Sales With Discount", "73": "Item Status Summary"}


class Reply:
    def __init__(self, data=None, text=""):
        self.data, self.text = data, text or json.dumps(data)
        self.content = self.text.encode("utf-8")

    def json(self):
        return self.data


def daily(day):
    """Units of each item sold on a day. The same day always gives the same numbers."""
    rnd = random.Random(day.toordinal())
    lift = [0.85, 0.9, 0.88, 0.95, 1.1, 1.45, 1.55][day.weekday()]
    recent = (dt.date.today() - day).days <= 28
    return {m[0]: round(m[4] * lift * (m[5] if recent else 1) * rnd.uniform(0.85, 1.15)) for m in MENU}


def html_table(head, rows):
    tr = lambda tag, cells: "<tr>" + "".join(f"<{tag}>{c}</{tag}>" for c in cells) + "</tr>"  # noqa: E731
    return "<table>" + tr("th", head) + "".join(tr("td", r) for r in rows) + "</table>"


class DemoPortal(pp.Portal):
    def __init__(self):
        self.file = pp.HOME / "restaurant.json"
        if self.file.exists():
            self.state = json.loads(self.file.read_text(encoding="utf-8"))
        else:
            rows = [dict(zip(BASE, [str(101 + n), m[1], m[0], "", "", "Item", f"{m[2]:.2f}", "", m[6], "0.00", "", "services"]))
                    for n, m in enumerate(MENU)]
            self.state = {"base": rows, "on": {r["Item ID"]: 1 for r in rows}, "area": {
                str(a["id"]): [{**{k: r[k] for k in AREA[:5]}, "Base Price": r["Price"], "Available": "Yes",
                                a["name"]: f"{round(float(r['Price']) * (1 if a['id'] == 1 else 1.15)):.2f}"} for r in rows]
                for a in AREAS}}
            self.save()
        pp.write_private(pp.HOME / "reports.json", json.dumps({k: {"id": k, "name": v, "columns": {}, "filters": [
            {"table": "B", "field": "created_date", "alias": "Order Date", "re_type": "date_range"}]}
            for k, v in REPORTS.items()}))

    def save(self):
        pp.write_private(self.file, json.dumps(self.state))

    def call(self, method, url, params=None, data=None, files=None, json=None, **kw):
        path, params, data = url.split("petpooja.com", 1)[1].replace("/api/v1", ""), params or {}, data or {}
        if "get_data_query" in path:
            return self.report(data)
        if "/import" in path:
            return self.take_sheet(path, files["file"][1].decode("utf-8"))
        if path.endswith("base-sheet/export"):
            return Reply(text=pp.to_csv(BASE, self.state["base"]))
        if path.endswith("area-price/export"):
            a = next(a for a in AREAS if str(a["id"]) == str(params["restaurantAreaIds"]))
            return Reply(text=pp.to_csv(AREA + [a["name"], "Available"], self.state["area"][str(a["id"])]))
        if method == "PATCH" and path.endswith("/bulk") and json["action"] == "status":
            self.state["on"].update({str(i): int(json["value"]) for i in json["item_ids"]})
            self.save()
            return Reply({"success": 1})
        if path.endswith("/area-status"):
            return Reply({"data": {"master_status": self.state["on"][path.split("/")[3]]}})
        got = {"/menu/categories/picker": lambda: {"categories": [
                   {"id": n, "name": c} for n, c in enumerate(dict.fromkeys(m[1] for m in MENU), 1)]},
               "/menu/items/area-price/areas": lambda: {"areas": AREAS},
               "/menu/items": lambda: {"total": len(MENU), "data": [
                   {"id": int(r["Item ID"]), "name": r["Item Name"], "status": self.state["on"][r["Item ID"]],
                    "category": {"name": r["Category"]}, "modified": None} for r in self.state["base"]]}}.get(path)
        if got:
            return Reply({"data": got()})
        page = self.inventory(path, data)
        if page is None:
            raise click.ClickException("The demo restaurant does not cover this command.")
        return Reply(text=page)

    def take_sheet(self, path, text):
        rows = list(csv.DictReader(io.StringIO(text, newline="")))
        lists = [self.state["base"]] if "base-sheet" in path else [
            x for x in self.state["area"].values() if set(rows[0]) == set(x[0])]
        for r in rows:
            next(x for x in lists[0] if x["Item ID"] == r["Item ID"]).update(r)
        self.save()
        return Reply({"updated": len(rows)})

    def report(self, data):
        days = [dt.date.fromisoformat(f["value"][:10]) for f in json.loads(data["filter"]) if f["operator"] in ("gteq", "lteq")]
        span = [min(days) + dt.timedelta(n) for n in range((max(days) - min(days)).days + 1)]
        span = [d for d in span if d <= dt.date.today()]
        cut = sum(c[2] * c[3] for c in CHANNELS)
        sold = [(d, daily(d)) for d in span]
        qty = {m[0]: sum(s[m[0]] for _, s in sold) for m in MENU}
        gross = lambda s: sum(m[2] * s[m[0]] for m in MENU)  # noqa: E731
        whole, kind = gross(qty), str(data["datasource"])
        head, rows = {
            "1": lambda: (["category", "Item", "code", "id", "Qty.", "Total (Rs.)"],
                          [[m[1], m[0], m[6], "", qty[m[0]], round(m[2] * qty[m[0]] * (1 - cut) * 1.05, 2)] for m in MENU if qty[m[0]]]),
            "5": lambda: (["Date", "total_orders", "My Amount (Rs.)", "Discount (Rs.)", "net_sales"],
                          [[str(d), round(gross(s) / 420), gross(s), round(gross(s) * cut, 2), round(gross(s) * (1 - cut), 2)] for d, s in sold]),
            "14": lambda: (["Hour", "Net Sales (Rs.)"], [[h, round(whole * (1 - cut) * w, 2)] for h, w in (
                ("10 AM", .06), ("12 PM", .09), ("01 PM", .15), ("02 PM", .11), ("05 PM", .08), ("07 PM", .15), ("08 PM", .21), ("09 PM", .15))]),
            "58": lambda: (["Order Type", "sub_order_type", "Total no. of bills", "My Amount (Rs.)", "Total Discount (Rs.)", "Net Sales (Rs.)"],
                           [[t, n, round(whole * w / 420), round(whole * w, 2), round(whole * w * c, 2), round(whole * w * (1 - c), 2)]
                            for n, t, w, c in CHANNELS]),
            "66": lambda: (["Item", "Qty.", "net_sales"],
                           [[m[0], qty[m[0]], round(m[2] * qty[m[0]] * (1 - cut), 2)] for m in MENU if qty[m[0]]]),
            "73": lambda: (["cancel_t", "comp_t", "sales_r_t"], [[round(whole * .008), round(whole * .002), 0]])}[kind]()
        return Reply({"final_result": rows, "fields": {str(n): k for n, k in enumerate(head)}})

    def inventory(self, path, data):
        if path.endswith("/daily_report/"):
            return "var restaurant_id = '1'"
        if "newitemstocklist" in path:
            return "<table>" + "".join(
                f"<tr><td><a data-rm-id='{n}' data-rm-name='{s[0]}' data-avg-price='{s[3]}'></a>"
                f"<span class='cs-rm-name'>{s[0]}</span><span class='cs-qty'>{self.closing(s):g}</span>"
                f"<span class='cs-unit'>{s[2]}</span></td><td>{s[1]}</td></tr>" for n, s in enumerate(STOCK)) + "</table>"
        if "dailyreport" in path:
            import pp_inventory
            return html_table(["Raw Material", *pp_inventory.MOVES], [
                [f"{s[0]} [{s[2]}]", s[4], s[5], s[9], s[6], s[7], 0, 0, s[8], 0, round(self.closing(s), 3)] for s in STOCK])
        if "fcrreport" in path:
            days = [dt.datetime.strptime(data[f"data[FCR][{k}]"], "%d %b %Y").date() for k in ("startdate", "enddate")]
            sold = [daily(days[0] + dt.timedelta(n)) for n in range((days[1] - days[0]).days + 1)]
            rows = [(m, sum(s[m[0]] for s in sold)) for m in MENU]
            return html_table(["Item", "Selling Quantity", "Selling Amount", "Purchase Amount", "Food Cost %"], [
                [m[0], q, m[2] * q, round(m[2] * q * m[3] / 100, 2), m[3]] for m, q in rows if q])
        if "inv_reclist" in path:
            return "<table>" + "".join(
                f"<tr><td data-title='Name'>{m[0]}</td><td data-title='Category'>{m[1]}</td><td>"
                + ("<a id='add_recipe'></a>" if m[0] in ("Veg Thali", "Pav Bhaji", "Mango Kulfi") else "") + "</td></tr>" for m in MENU) + "</table>"
        return None

    @staticmethod
    def closing(s):
        return s[4] + s[5] - s[6] - s[7] - s[8] + s[9]
