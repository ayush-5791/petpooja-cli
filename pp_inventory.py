"""Stock, purchases, wastage, recipes, food cost and variance from inventory.petpooja.com."""
import collections, csv, datetime as dt, io, json, re
from pathlib import Path

import click
from lxml import html

import petpooja as pp

SITE = "https://inventory.petpooja.com"


def text(e):
    return re.sub(r"\s+", " ", " ".join(e.itertext())).strip()


def number(s):
    m = re.search(r"-?\d[\d,]*\.?\d*", s or "")
    return float(m.group().replace(",", "")) if m else 0.0


def outlet(p):
    if not getattr(p, "outlet", None):
        page = p.call("GET", SITE + "/inventories/daily_report/").text
        m = re.search(r"var restaurant_id = '(\d+)'", page)
        if not m:
            raise click.ClickException("Inventory did not open. Run: petpooja login")
        p.outlet = m.group(1)
    return p.outlet


def fetch(p, path, form=None):
    r = p.call("POST", SITE + path, headers={"X-Requested-With": "XMLHttpRequest"},
               data={"data[restaurant_id]": outlet(p), "data[current_page_url]": "", **(form or {})})
    return html.fromstring(r.text or "<p/>")


def pages(p, path, form):
    """Every page of a list. Stops with an error if it ends up short."""
    n, seen = 1, 0
    while True:
        doc = fetch(p, path + (f"page:{n}" if n > 1 else ""), form)
        yield doc
        m = re.search(r"Showing\s+(\d+)\s+to\s+(\d+)\s+of\s+(\d+)", text(doc))
        if not m:
            if n > 1:
                raise click.ClickException(f"The list stopped at page {n}; not all rows were read.")
            return
        if int(m[2]) >= int(m[3]) or int(m[2]) <= seen:
            return
        seen, n = int(m[2]), n + 1


def table(doc):
    """Rows of the first table as dicts by heading."""
    for t in doc.iter("table"):
        head = [text(h).rstrip() for h in next(t.iter("tr")).iter("th")]
        out = []
        for tr in list(t.iter("tr"))[1:]:
            cells = [text(c) for c in tr if c.tag == "td"]
            if len(cells) == len(head):
                out.append(dict(zip(head, cells)))
        return out
    return []


def d(day):
    return day.strftime("%d %b %Y")


# ---------- reading ----------

def stock(p):
    out = []
    for tr in fetch(p, "/inventories/newitemstocklist/").iter("tr"):
        one = lambda c: next(iter(tr.xpath(f".//span[@class='{c}']")), None)  # noqa: E731
        act = next(iter(tr.xpath(".//a[@data-rm-id]")), None)
        if one("cs-rm-name") is None or act is None:
            continue
        qty, price = number(text(one("cs-qty"))), number(act.get("data-avg-price"))
        out.append({"id": act.get("data-rm-id"), "name": act.get("data-rm-name").strip(),
                    "category": text([c for c in tr if c.tag == "td"][1]), "qty": qty,
                    "unit": text(one("cs-unit")), "avg_price": price, "value": round(qty * price, 2)})
    if not out:
        raise click.ClickException("No stock came back; the stock page may have changed.")
    return out


MOVES = {"Opening (A)": "opening", "Purchase (B)": "purchased", "Excess (C)": "excess", "Consumed (D)": "used",
         "Wastage (E)": "wasted", "Normal Loss (F)": "normal_loss", "Transfer (G)": "transferred",
         "Shortage (H)": "shortage", "Production (I)": "produced", "Closing Stock": "closing"}


def movement(p, start, end):
    """Stock summary: where each material came from and went between two dates."""
    form = {"data[RawMaterial][from_date]": f"{d(start)} 00:00:00", "data[RawMaterial][to_date]": f"{d(end)} 23:59:59"}
    out = []
    for doc in pages(p, "/inventories/dailyreport/", form):
        for r in table(doc):
            missing = set(MOVES) - set(r)
            if missing:
                raise click.ClickException(f"The stock summary has changed; missing {', '.join(missing)}.")
            m = re.match(r"(.*?)\s*\[([^\]]*)\]", r["Raw Material"])
            out.append({"name": m[1] if m else r["Raw Material"], "unit": m[2] if m else "",
                        **{v: number(r[k]) for k, v in MOVES.items()}})
    return out


def food_cost(p, start, end):
    out = []
    for doc in pages(p, "/inventory_reports/daywisefcrreportlistnew/",
                     {"data[FCR][startdate]": d(start), "data[FCR][enddate]": d(end)}):
        for r in table(doc):
            get = lambda k: next((number(v) for h, v in r.items() if h.startswith(k)), 0.0)  # noqa: E731
            sales, cost = get("Selling Amount"), get("Purchase Amount")
            # Worked out here because the portal leaves its own % blank whenever cost is above price.
            out.append({"item": r["Item"], "qty": get("Selling Quantity"), "sales": sales, "cost": cost,
                        "cost_pct": round(cost / sales * 100, 1) if sales else 0.0})
    return out


def recipes(p):
    out = []
    for doc in pages(p, "/inventories/inv_reclist/", {}):
        for tr in doc.iter("tr"):
            name = tr.xpath(".//td[@data-title='Name']")
            if name:
                out.append({"item": text(name[0]), "category": text(tr.xpath(".//td[@data-title='Category']")[0]),
                            "recipe": not tr.xpath(".//*[@id='add_recipe']")})
    return out


def variance_rows(moves, prices):
    """Count differences, in rupees. Excess and shortage only exist where a count was entered."""
    out = []
    for r in moves:
        gap = r["excess"] - r["shortage"]
        if r["excess"] or r["shortage"]:
            price = prices.get(r["name"], 0)
            out.append({**r, "gap": round(gap, 3), "avg_price": price, "rupees": round(gap * price, 2),
                        "pct_of_use": round(gap / r["used"] * 100, 1) if r["used"] else None})
    return sorted(out, key=lambda r: r["rupees"] or 0)


# ---------- commands ----------

@pp.cli.command("stock")
@click.argument("query", required=False, default="")
@click.option("--negative", is_flag=True, help="Only materials below zero")
@click.option("--top", default=30, show_default=True)
@click.option("--json", "as_json", is_flag=True)
def stock_(query, negative, top, as_json):
    """Current stock of raw materials."""
    every = stock(pp.Portal())
    rows = [r for r in every if query.lower() in (r["name"] + " " + r["category"]).lower() and (r["qty"] < 0 or not negative)]
    rows.sort(key=lambda r: r["value"] if negative else -r["value"])
    if as_json:
        return click.echo(json.dumps(rows, ensure_ascii=False, indent=1))
    for r in rows[:top]:
        click.echo(f"{r['value']:>12,.0f}  {r['qty']:>10g} {r['unit']:<8} {r['name']}  [{r['category']}]")
    up, down = [r for r in rows if r["qty"] > 0], [r for r in rows if r["qty"] < 0]
    click.echo(f"{len(rows)} materials: {len(up)} in stock worth {sum(r['value'] for r in up):,.0f}; "
               f"{len(down)} below zero worth {sum(r['value'] for r in down):,.0f}; "
               f"{sum(not r['avg_price'] for r in up)} in stock without a price")


def dates(fn):
    return click.option("--from", "start", callback=pp.day)(click.option("--to", "end", callback=pp.day)(fn))


@pp.cli.command()
@dates
@click.option("--top", default=20, show_default=True)
@click.option("--json", "as_json", is_flag=True)
def variance(start, end, top, as_json):
    """Book stock against counted stock, and the signs that the book is wrong."""
    p = pp.Portal()
    moves, held = movement(p, start, end), stock(p)
    prices = {r["name"]: r["avg_price"] for r in held}
    counted = variance_rows(moves, prices)
    worth = lambda r, k: abs(r[k]) * prices.get(r["name"], 0)  # noqa: E731
    signs = {
        "Closing stock below zero (sold or used more than was ever booked in)":
            sorted((r for r in moves if r["closing"] < 0), key=lambda r: -worth(r, "closing")),
        "Bought but nothing used (no recipe, or sales not linked to it)":
            sorted((r for r in moves if r["purchased"] > 0 and not r["used"] and not r["produced"] and not r["transferred"]),
                   key=lambda r: -worth(r, "purchased"))}
    if as_json:
        return click.echo(json.dumps({"counted": counted, "signs": signs}, ensure_ascii=False, indent=1))
    active = [r for r in moves if any(r[k] for k in ("purchased", "used", "wasted", "transferred", "produced"))]
    click.echo(f"{start} to {end}: {len(moves)} materials, {len(active)} with movement, {len(counted)} with a count difference.")
    if counted:
        click.echo("\nCounted against book (minus = missing):")
        for r in counted[:top]:
            share = f"{r['pct_of_use']:+.0f}% of use" if r["pct_of_use"] is not None else "no use booked"
            click.echo(f"  {r['rupees']:>+10,.0f}  {r['gap']:>+9g} {r['unit']:<6} {r['name']}  ({share})")
        click.echo(f"  Net {sum(r['rupees'] for r in counted):+,.0f}; missing {sum(min(r['rupees'], 0) for r in counted):,.0f}")
    else:
        click.echo("\nNo count differences are recorded for these dates. Unless every count matched exactly, that means "
                   "no physical stock count was entered, so real variance CANNOT be known yet. "
                   "Start with: petpooja count-sheet count.csv")
    for title, rows in signs.items():
        click.echo(f"\n{title}: {len(rows)}")
        key = "closing" if title.startswith("Closing") else "purchased"
        for r in rows[:top // 2]:
            click.echo(f"  {worth(r, key):>10,.0f}  {r[key]:>9g} {r['unit']:<6} {r['name']}")


@pp.cli.command("movement")
@click.argument("query", required=False, default="")
@dates
@click.option("--json", "as_json", is_flag=True)
def movement_(query, start, end, as_json):
    """Opening, purchased, used, wasted and closing stock per material."""
    rows = [r for r in movement(pp.Portal(), start, end) if query.lower() in r["name"].lower()
            and (query or any(v for v in r.values() if isinstance(v, float)))]
    pp.out(rows, as_json, lambda r: f"{r['name'][:40]:<40} {r['unit']:<6} " + "  ".join(
        f"{k} {r[k]:g}" for k in MOVES.values() if r[k]))


@pp.cli.command("food-cost")
@dates
@click.option("--top", default=20, show_default=True)
@click.option("--json", "as_json", is_flag=True)
def food_cost_(start, end, top, as_json):
    """Food cost per item sold, most expensive share first."""
    rows = food_cost(pp.Portal(), start, end)
    odd = sorted((r for r in rows if r["cost_pct"] > 100), key=lambda r: r["sales"] - r["cost"])
    costed = [r for r in rows if r["cost"] > 0 and r["cost_pct"] <= 100]
    if as_json:
        return click.echo(json.dumps(rows, ensure_ascii=False, indent=1))
    sales, every = sum(r["sales"] for r in costed), sum(r["sales"] for r in rows)
    click.echo(f"{len(rows)} items sold for {every:,.0f}. Cost is known for {len(costed)} of them ({sales:,.0f}, "
               f"{sales / (every or 1):.0%} of sales): food cost {sum(r['cost'] for r in costed) / (sales or 1):.0%} on those.")
    for title, pick in ((f"Cost above the selling price: {len(odd)}, left out of that figure. Check the recipe, unit or price", odd),
                        ("Biggest sellers with a cost", sorted(costed, key=lambda r: -r["sales"])),
                        ("Highest food cost", sorted(costed, key=lambda r: -r["cost_pct"]))):
        click.echo(f"\n{title}:")
        for r in pick[:top]:
            click.echo(f"  {r['cost_pct']:>6.0f}%  sales {r['sales']:>10,.0f}  cost {r['cost']:>10,.0f}  {r['item']}")


@pp.cli.command("recipes")
@click.option("--missing", is_flag=True, help="Only items without one, best sellers of the last 28 days first")
@click.option("--top", default=30, show_default=True)
def recipes_(missing, top):
    """Which menu items have a recipe. Without one, a sale uses no stock."""
    p = pp.Portal()
    rows = recipes(p)
    have = sum(r["recipe"] for r in rows)
    click.echo(f"{have} of {len(rows)} items have a recipe")
    if missing:
        end = dt.date.today() - dt.timedelta(days=1)
        sold = collections.Counter()
        for r in p.item_sales(str(end - dt.timedelta(days=27)), str(end)):
            sold[re.sub(r" \([^()]*\)$", "", r["item"]).strip().lower()] += r["total"]
            if r["item"].strip().lower() not in sold:
                sold[r["item"].strip().lower()] += r["total"]
        rows = sorted((r for r in rows if not r["recipe"]), key=lambda r: -sold[r["item"].lower()])
        for r in rows[:top]:
            click.echo(f"  {sold[r['item'].lower()]:>10,.0f}  {r['item']}  [{r['category']}]")


def list_command(name, path, prefix, what):
    @pp.cli.command(name, help=f"{what} between two dates (default today).")
    @dates
    @click.option("--json", "as_json", is_flag=True)
    def command(start, end, as_json):
        rows = [r for doc in pages(pp.Portal(), path, {f"data[{prefix}][invoice_start_date]": d(start),
                                                       f"data[{prefix}][invoice_end_date]": d(end)}) for r in table(doc)]
        rows = [{k: v for k, v in r.items() if k not in ("Action", "")} for r in rows]
        pp.out(rows, as_json, lambda r: "  |  ".join(v for v in r.values() if v))
        click.echo(f"{len(rows)} entries", err=True)


list_command("purchases", "/inventories/purchaselist/", "Purchase", "Purchase bills")
list_command("wastage", "/inventories/wastagelist/", "Wastage", "Wastage entries")


# ---------- physical counts ----------

HEAD = ["Category", "Raw Material", "Unit", "Book Stock", "Counted"]


def closing(p, day):
    """{material name: (book quantity, unit, category)} on the count screen for one date."""
    doc = fetch(p, "/inventory_common/closingstocklist/0", {
        "data[ManualStock][mdate]": d(day), "data[adjustment_date]": d(day),
        "data[ManualStock][calculated_on]": "0", "data[rm_search_calculated_on]": "0", "data[sap_group_master_id]": "0"})
    out, twice = {}, set()
    for tr in doc.xpath("//tr[@data-rm-id]"):
        cells = [c for c in tr if c.tag == "td"]
        name = text(cells[0].iter("p").__next__())
        have = tr.xpath(".//input[contains(@id,'_existingstock') and not(contains(@id,'cu'))]")
        unit = tr.xpath(".//input[contains(@id,'_currentstockname')]")
        cu = tr.xpath(".//input[contains(@id,'_currentstockcuname')]")
        if name in out:
            twice.add(name)
        out[name] = {"qty": number(have[0].get("value")) if have else 0.0, "unit": unit[0].get("value") if unit else "",
                     "category": tr.get("data-category") or "", "second_unit": cu[0].get("value") if cu else ""}
    for n in twice:
        out[n]["twice"] = True
    if not out:
        raise click.ClickException("The stock count screen came back empty for that date.")
    return out


class StockCount(pp.Sheet):
    settle, tries = 5, 6

    def backup(self, p, plan):
        self.before = stock(p)
        folder = pp.private_dir(pp.BACKUPS / dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
        pp.write_private(folder / "stock.json", json.dumps(self.before, ensure_ascii=False))
        return folder

    def read(self, p, plan):
        self.rows = closing(p, dt.date.fromisoformat(plan["date"]))
        return {k: {"Counted": f"{v['qty']:g}"} for k, v in self.rows.items()}

    def workbook(self, plan):
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Category", "Raw Material", "Closing Stock", "Update Stock For Purchase Unit", "Purchase Unit",
                   "Update Stock For Consumption Unit", "Consumption Unit", "Comments", "Barcode/SKU ID"])
        for c in plan["changes"]:
            r = self.rows[c["key"]]
            ws.append([None, c["key"], f"{c['old']} {r['unit']}", float(c["new"]), r["unit"], None, None, None, None])
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    def send(self, p, plan, rows):
        kind = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        r = p.call("POST", f"{SITE}/inventories/new_upload_manualstock_csv/{outlet(p)}",
                   headers={"X-Requested-With": "XMLHttpRequest"},
                   data={"data[call_from]": "0", "data[mdate]": d(dt.date.fromisoformat(plan["date"])),
                         "restaurant_id": outlet(p), "sap_group_master_id": "0"},
                   files={"upload_manualstock": ("count.xlsx", self.workbook(plan), kind)})
        try:
            res = r.json()
        except ValueError:
            raise click.ClickException(f"The count upload gave no clear answer: {r.text[:200]!r}")
        if res.get("error") != 0:
            raise click.ClickException(f"Petpooja refused the count: {res.get('error_msg') or res}")
        for _ in range(24):
            pp.time.sleep(5)
            state = p.call("POST", SITE + "/inventories/check_closing_batch_process",
                           headers={"X-Requested-With": "XMLHttpRequest"},
                           data={"restaurant_id": outlet(p), "call_from": "0"}).json()
            if not int(state.get("inprocess") or 0):
                return state
        return state

    def drift(self, p, plan, folder):
        planned, old = {c["key"] for c in plan["changes"]}, {r["id"]: r for r in self.before}
        return [f"{r['name']}: {old[r['id']]['qty']:g} -> {r['qty']:g} {r['unit']} (this can be a sale)"
                for r in stock(p) if r["name"] not in planned and r["id"] in old and old[r["id"]]["qty"] != r["qty"]]


@pp.cli.command("count-sheet")
@click.argument("file", type=click.Path(dir_okay=False))
@click.option("--date", "day_", callback=pp.day, help="Count date (default today)")
@click.option("--category", help="Only this category")
@click.option("--moving", is_flag=True, help="Only materials with stock or movement in the last 28 days")
def count_sheet(file, day_, category, moving):
    """Write a CSV to count into. Fill the Counted column; leave the rest blank."""
    p = pp.Portal()
    rows = {k: v for k, v in closing(p, day_).items() if not category or v["category"].lower() == category.lower()}
    if moving:
        live = {r["name"] for r in movement(p, day_ - dt.timedelta(days=27), day_)
                if any(v for v in r.values() if isinstance(v, float))}
        rows = {k: v for k, v in rows.items() if k in live}
    with open(file, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(HEAD)
        w.writerows([v["category"], k, v["unit"], f"{v['qty']:g}", ""] for k, v in sorted(
            rows.items(), key=lambda x: (x[1]["category"], x[0])))
    click.echo(f"{len(rows)} materials in {file}")


@pp.cli.command("count")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--date", "day_", callback=pp.day, help="The day the count was taken (default today)")
def count(file, day_):
    """Plan entering a physical stock count. Sends nothing. Blank rows are left alone."""
    if not dt.date.today() - dt.timedelta(days=30) <= day_ <= dt.date.today():
        raise click.ClickException("A count can be dated today or up to 30 days back")
    live, changes, wrong = closing(pp.Portal(), day_), [], []
    with open(file, encoding="utf-8-sig", newline="") as fh:
        for n, r in enumerate(csv.DictReader(fh), 2):
            name, raw = (r.get("Raw Material") or "").strip(), (r.get("Counted") or "").strip()
            if not raw:
                continue
            if not re.fullmatch(r"\d+(\.\d{1,3})?", raw):
                wrong.append(f"line {n} ({name}): '{raw}' is not a quantity")
            elif name not in live:
                wrong.append(f"line {n}: no material called '{name}'")
            elif live[name].get("twice"):
                wrong.append(f"line {n}: two materials are called '{name}'; count that one in the portal")
            elif (r.get("Unit") or live[name]["unit"]) != live[name]["unit"]:
                wrong.append(f"line {n} ({name}): the unit is {live[name]['unit']}, not {r['Unit']}")
            elif float(raw) != live[name]["qty"]:
                changes.append({"key": name, "item": f"{name} ({live[name]['unit']})", "field": "Counted",
                                "old": f"{live[name]['qty']:g}", "new": f"{float(raw):g}"})
    if wrong:
        raise click.ClickException("Nothing planned. Fix:\n  " + "\n  ".join(wrong))
    pp.make_plan("stock-count", changes, date=str(day_))


pp.HANDLERS["stock-count"] = StockCount
