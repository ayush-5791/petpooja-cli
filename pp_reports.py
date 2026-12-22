"""Every report on the portal's Reports page, plus analytics built on them."""
import collections, csv, datetime as dt, html, json, re, sys

import click

import petpooja as pp

PRIVATE = re.compile(r"phone|mobile|address|customer.?name|gstin|email|mapped json", re.I)
CATALOG_DAYS = 7


def catalog(p):
    """The portal's report definitions, kept for a week."""
    f = pp.HOME / "reports.json"
    if f.exists() and dt.datetime.now().timestamp() - f.stat().st_mtime < CATALOG_DAYS * 86400:
        return json.loads(f.read_text(encoding="utf-8"))
    page = p.call("GET", pp.BILLING + "/custom_reports/view_report/1").text
    m = re.search(r're_master_data = "((?:[^"\\]|\\.)*)"', page)
    if not m:
        raise click.ClickException("The reports page has changed; its report list was not found.")
    raw = json.loads(json.loads('"' + m.group(1).replace("\\'", "'") + '"'))
    out = {}
    for k, v in raw.items():
        shown = json.loads(v["json_display_fields"] or "{}").get("select", {})
        clean = lambda c: re.sub(r"<[^>]+>", "", html.unescape((c or {}).get("display") or "")).strip()  # noqa: E731
        out[k] = {"id": k, "name": v["data_set_name"],
                  "columns": {name: clean(c) or name for name, c in shown.items()},
                  "filters": json.loads(v["json_filter_fields"] or "{}").get("filter", [])}
    pp.write_private(f, json.dumps(out))
    return out


def find(cat, name):
    if name in cat:
        return cat[name]
    q = name.lower()
    hits = [r for r in cat.values() if q == r["name"].lower()] or [r for r in cat.values() if q in r["name"].lower()]
    hits = hits if len(hits) == 1 else [r for r in hits if "with time" not in r["name"].lower()]
    if len(hits) != 1:
        raise click.ClickException(f"{len(hits)} reports match '{name}': "
                                   + "; ".join(f"{r['id']} {r['name']}" for r in hits[:8]) + ". See: petpooja reports")
    return hits[0]


def build_filter(report, start, end, where):
    flt, used = [], set()
    for f in report["filters"]:
        base = {"table": f["table"], "field": f["field"]}
        if f["re_type"] == "date_range":
            timed = not f["field"].endswith("_date")
            flt += [{**base, "operator": "gteq", "value": f"{start} 00:00:00" if timed else str(start)},
                    {**base, "operator": "lteq", "value": f"{end} 23:59:59" if timed else str(end)}]
            continue
        value = f.get("value")
        if f["alias"].lower() in where:
            value = where[f["alias"].lower()]
            used.add(f["alias"].lower())
            for choice in f.get("list") or []:      # accept the label as well as the code
                for code, text in (choice.items() if isinstance(choice, dict) else ()):
                    if str(text).lower() == value.lower():
                        value = code
        if not isinstance(value, str) or value == "" or f["alias"] in ("From Time", "To Time"):
            continue
        op, _, rest = value.partition("#$")
        if rest:
            flt.append({**base, "operator": op, "value": rest})
        elif f.get("custom_value") == "multivalue":
            flt.append({**base, "operator": "eq", "value": value.split(",")})
        else:
            if f.get("is_value_lower"):
                value = value.lower()
            flt.append({**base, "operator": "eq", "value": value})
    unknown = set(where) - used
    if unknown:
        raise click.ClickException(f"This report has no filter called {', '.join(unknown)}. It has: "
                                   + ", ".join(f["alias"] for f in report["filters"]))
    return flt


def run(p, report, start, end, where=None):
    path = "tagwise_category_sales_report" if report["id"] == "81" else "get_data_query"
    r = p.call("POST", f"{pp.BILLING}/custom_reports/{path}/1/{report['id']}",
               headers={"X-Requested-With": "XMLHttpRequest"},
               data={"json_query": "", "datasource": report["id"], "replace": "[]",
                     "filter": json.dumps(build_filter(report, start, end, where or {}))})
    try:
        d = r.json()
    except ValueError:
        raise click.ClickException(f"Report '{report['name']}' did not return data: {r.text[:200]!r}")
    rows = d.get("final_result") or []
    extra = parsed(d.get("taxes_json_display"))     # names for the per-tax and per-platform columns
    extra = extra.get("select") if isinstance(extra, dict) else None
    for k, c in (extra.items() if isinstance(extra, dict) else ()):
        report["columns"].setdefault(k, c.get("display") or k)
    if not rows:
        return []
    # The order of the columns changes between reports and days; only this map says which is which.
    order = parsed(d.get("fields"))
    if isinstance(order, list):
        order = {str(n): k for n, k in enumerate(order)}
    if not order or len(order) != len(rows[0]):
        raise click.ClickException(f"Report '{report['name']}' came back without a usable column list, "
                                   "so its numbers cannot be labelled safely.")
    keys = [order.get(str(n), f"Unlabelled {n + 1}") for n in range(len(order))]
    return [dict(zip(keys, x if isinstance(x, list) else x.values())) for x in rows]


def parsed(v):
    return json.loads(v) if isinstance(v, str) and v else v


def hide(rows):
    """Blank out customers' personal details unless they were asked for."""
    keys = list(rows[0]) if rows else []
    private = {k for k in keys if PRIVATE.search(k)}
    if private and "Name" in keys:
        private.add("Name")
    return [{k: "(hidden)" if k in private and v not in (None, "", "-") else v for k, v in r.items()} for r in rows]


@pp.cli.command()
@click.argument("query", required=False, default="")
def reports(query):
    """List every report, or those matching a word, with their filters."""
    for r in catalog(pp.Portal()).values():
        if query.lower() in r["name"].lower():
            extra = [f["alias"] for f in r["filters"] if f["re_type"] != "date_range"]
            click.echo(f"{r['id']:>3}  {r['name']}" + (f"   [filters: {', '.join(extra)}]" if extra else ""))


@pp.cli.command()
@click.argument("name")
@click.option("--from", "start", callback=pp.day)
@click.option("--to", "end", callback=pp.day)
@click.option("--where", multiple=True, help="Filter as 'Name=value', e.g. --where 'Order Type=Dine In'")
@click.option("--csv", "csv_path", type=click.Path(dir_okay=False), help="Save to a file")
@click.option("--json", "as_json", is_flag=True)
@click.option("--rows", default=40, show_default=True, help="How many rows to print")
@click.option("--show-customers", is_flag=True, help="Include customer names, phones and addresses")
def report(name, start, end, where, csv_path, as_json, rows, show_customers):
    """Run one report by number or name, for any dates (default today)."""
    if start > end:
        raise click.ClickException("--from is after --to")
    p = pp.Portal()
    r = find(catalog(p), name)
    got = run(p, r, start, end, dict((k.strip().lower(), v.strip()) for k, _, v in (w.partition("=") for w in where)))
    if not show_customers:
        got = hide(got)
    if as_json:
        click.echo(json.dumps(got, ensure_ascii=False, indent=1))
    else:
        w = csv.writer(open(csv_path, "w", encoding="utf-8-sig", newline="") if csv_path else sys.stdout,
                       lineterminator="\r\n" if csv_path else "\n")
        w.writerow([r["columns"].get(k, k) for k in (got[0] if got else r["columns"])])
        w.writerows(list(x.values()) for x in (got if csv_path else got[:rows]))
    click.echo(f"{r['name']}, {start} to {end}: {len(got)} rows" + (f" saved to {csv_path}" if csv_path else ""), err=True)


# ---------- analytics ----------

def f(row, key):
    return float(row.get(key) or 0)


def totals(p, cat, start, end, spelled):
    """Everything insights needs for one period. `spelled` keeps one spelling per item name."""
    get = lambda n: run(p, cat[n], start, end)  # noqa: E731
    out = {"days": {}, "channels": {}, "items": {}, "hours": collections.Counter(), "lost": collections.Counter()}
    for r in get("5"):
        out["days"][r["Date"]] = {"orders": f(r, "total_orders"), "gross": f(r, "My Amount (Rs.)"),
                                  "discount": f(r, "Discount (Rs.)"), "net": f(r, "net_sales")}
    for r in get("58"):
        c = out["channels"].setdefault(str(r["sub_order_type"] or r["Order Type"]), collections.Counter())
        for k, col in (("orders", "Total no. of bills"), ("gross", "My Amount (Rs.)"),
                       ("discount", "Total Discount (Rs.)"), ("net", "Net Sales (Rs.)")):
            c[k] += f(r, col)
    for r in get("66"):
        name = str(r["Item"]).strip()      # the same item is often billed in different capitals
        c = out["items"].setdefault(spelled.setdefault(name.lower(), name), collections.Counter())
        c["qty"] += f(r, "Qty.")
        c["net"] += f(r, "net_sales")
    for r in get("14"):
        out["hours"][str(r["Hour"])] += f(r, "Net Sales (Rs.)")
    for r in get("73"):
        out["lost"].update({"cancelled": f(r, "cancel_t"), "complimentary": f(r, "comp_t"),
                            "returned": f(r, "sales_r_t")})
    out["total"] = {k: sum(d[k] for d in out["days"].values()) for k in ("orders", "gross", "discount", "net")}
    return out


def change(new, old):
    return f"{(new - old) / old * 100:+.0f}%" if old else "new"


def insight_data(p, days, end=None):
    cat, end = catalog(p), end or dt.date.today() - dt.timedelta(days=1)
    mid = end - dt.timedelta(days=days)
    spelled = {}
    return {"from": str(mid + dt.timedelta(days=1)), "to": str(end),
            "now": totals(p, cat, mid + dt.timedelta(days=1), end, spelled),
            "before": totals(p, cat, mid - dt.timedelta(days=days - 1), mid, spelled)}


def unsold(menu, sold):
    """Items switched on that nobody bought. Sizes are reported as 'Item (Size)'."""
    names = {s.lower().strip() for s in sold}
    return [i for i in menu if i["status"] == 1 and not any(
        s == i["name"].lower().strip() or s.startswith(i["name"].lower().strip() + " (") for s in names)]


@pp.cli.command()
@click.option("--days", default=28, show_default=True, type=click.IntRange(1, 90))
@click.option("--top", default=10, show_default=True)
@click.option("--json", "as_json", is_flag=True)
def insights(days, top, as_json):
    """What is working: the last N full days against the N before, by channel, day, hour and item."""
    import pp_menu
    p = pp.Portal()
    d = insight_data(p, days)
    now, old = d["now"], d["before"]
    idle = unsold(pp_menu.menu_items(p), now["items"])
    if as_json:
        d["unsold"] = [{"id": i["id"], "name": i["name"], "category": i["category"]["name"]} for i in idle]
        return click.echo(json.dumps(d, ensure_ascii=False, indent=1))
    say, a, b = click.echo, now["total"], old["total"]
    say(f"{d['from']} to {d['to']} against the {days} days before. Sales are before GST.\n")
    for name, x, y in (("Net sales", a["net"], b["net"]), ("Orders", a["orders"], b["orders"]),
                       ("Average order", a["net"] / (a["orders"] or 1), b["net"] / (b["orders"] or 1)),
                       ("Discounts given", a["discount"], b["discount"])):
        say(f"  {name:<18}{x:>12,.0f}   was {y:>12,.0f}   {change(x, y)}")
    say(f"  Discount is {a['discount'] / (a['gross'] or 1):.0%} of menu value (was {b['discount'] / (b['gross'] or 1):.0%})")
    say(f"  Cancelled {now['lost']['cancelled']:,.0f} (was {old['lost']['cancelled']:,.0f}), "
        f"complimentary {now['lost']['complimentary']:,.0f} (was {old['lost']['complimentary']:,.0f})")
    say("\nChannels" + " " * 28 + "net  share  orders  avg order  discount  change")
    for n, c in sorted(now["channels"].items(), key=lambda x: -x[1]["net"]):
        say(f"  {n[:30]:<30}{c['net']:>12,.0f}{c['net'] / (a['net'] or 1):>7.0%}{c['orders']:>8,.0f}"
            f"{c['net'] / (c['orders'] or 1):>11,.0f}{c['discount'] / (c['gross'] or 1):>10.0%}"
            f"  {change(c['net'], old['channels'].get(n, {}).get('net', 0))}")
    week = collections.defaultdict(list)
    for day_, x in now["days"].items():
        week[dt.date.fromisoformat(day_).strftime("%a")].append(x["net"])
    say("\nAverage day: " + "  ".join(f"{w} {sum(week[w]) / len(week[w]):,.0f}" for w in
                                      ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun") if week[w]))
    hours, whole = now["hours"].most_common(6), sum(now["hours"].values()) or 1
    say("Busiest hours: " + "  ".join(f"{h} {v / whole:.0%}" for h, v in hours))
    items = sorted(now["items"].items(), key=lambda x: -x[1]["net"])
    run_, half = 0, 0
    for _, c in items:
        run_, half = run_ + c["net"], half + 1
        if run_ >= sum(c["net"] for _, c in items) / 2:
            break
    say(f"\n{len(items)} items sold; the top {half} make half the sales. Best sellers:")
    for n, c in items[:top]:
        say(f"  {c['net']:>10,.0f}  {c['qty']:>7g}  {n[:50]:<50} {change(c['net'], old['items'].get(n, {}).get('net', 0))}")
    names = set(now["items"]) | set(old["items"])
    diff = {n: now["items"].get(n, {}).get("net", 0) - old["items"].get(n, {}).get("net", 0) for n in names}
    order = sorted(diff, key=lambda n: diff[n])
    for title, pick in (("Growing most", order[::-1][:top]), ("Falling most", order[:top])):
        say(f"\n{title}:")
        for n in pick:
            say(f"  {diff[n]:>+10,.0f}  {n}")
    by = collections.Counter(i["category"]["name"] for i in idle)
    say(f"\n{len(idle)} items are switched on but sold nothing. Most are in: "
        + ", ".join(f"{k} ({v})" for k, v in by.most_common(8)))
