"""Menu actions that go beyond the sheets: on/off, repricing, tax, images, new items, publishing."""
import csv, datetime as dt, hashlib, json, re, struct
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import click

import petpooja as pp
from pp_itemform import new_item, payload

# order_type codes: the places an item is exposed in
FLAGS = {"recommended": lambda i: i["tags"]["recommended"], "favourite": lambda i: i["tags"]["favorite"],
         "online": lambda i: 1 in i["info"]["order_type"], "captain": lambda i: 3 in i["info"]["order_type"],
         "kiosk": lambda i: 50 in i["info"]["order_type"],
         "ignore_tax": lambda i: i["info"]["ignore_taxes"] == 1,
         "ignore_discount": lambda i: i["info"]["ignore_discounts"] == 1}
SLOTS = {"main": "Main image", "zomato": "Zomato image", "swiggy": "Swiggy image",
         "paytm": "Paytm image", "homewebsite": "Website image"}
# From the portal's own notice: these platforms refuse menu publishing in these windows (IST).
FREEZE = [("2026-12-25T10:00:00+05:30", "2026-12-25T23:00:00+05:30"),
          ("2026-12-31T10:00:00+05:30", "2026-12-31T23:00:00+05:30")]
FROZEN = {"zomato", "swiggy", "ownly", "toing"}


def detail(p, item_id):
    return p.api(f"/menu/items/{item_id}")


def yes_no(v):
    return "Yes" if v else "No"


def menu_items(p):
    out, page = [], 1
    while True:
        d = p.api("/menu/items", page=page, limit=100)
        out += d["data"]
        if page * 100 >= d["total"] or not d["data"]:
            return out
        page += 1


def choose(rows, query, category, every):
    """Rows picked by name/ID/category. More than one match needs --all."""
    if not query and not category:
        raise click.ClickException("Say which items: a name, an ID or --category")
    if category:
        rows = [r for r in rows if r["Category"].lower() == category.lower()]
        if not rows:
            raise click.ClickException(f"No category called {category}")
    hits = pp.match(rows, query) if query else rows
    if query and len(hits) != 1 and not every:
        for r in hits[:15]:
            click.echo(f"  {r['Item ID']}  {pp.label(r)}", err=True)
        raise click.ClickException(f"{len(hits)} rows match '{query}'. Use an ID, or --all for every match.")
    return hits


def whole_items(rows):
    return [r for r in rows if r["Item Type"] == "Item"]


# ---------- on/off ----------

class Flags(pp.Sheet):
    def read(self, p, plan):
        rows = {}
        for c in plan["changes"]:
            if c["key"] in rows:
                continue
            row = rows[c["key"]] = {}
            fields = {x["field"] for x in plan["changes"] if x["key"] == c["key"]}
            if "status" in fields:
                row["status"] = yes_no(p.api(f"/menu/items/{c['key']}/area-status")["master_status"] == 1)
            if fields - {"status"}:
                item = detail(p, c["key"])
                row.update({f: yes_no(FLAGS[f](item)) for f in fields - {"status"}})
        return rows

    def send(self, p, plan, rows):
        groups, results = {}, []
        for c in plan["changes"]:
            groups.setdefault((c["field"], c["new"] == "Yes"), []).append(int(c["key"]))
        for (action, value), ids in groups.items():
            results.append(p.call("PATCH", pp.API + "/menu/items/bulk",
                                  json={"item_ids": ids, "action": action, "value": value}).json())
        return results


@pp.cli.command()
@click.argument("query", required=False, default="")
@click.option("--on/--off", "on", required=True, default=None)
@click.option("--area", multiple=True, help="Only in this area, e.g. Swiggy. Repeatable, or 'all'")
@click.option("--category", help="Every item in this category")
@click.option("--all", "every", is_flag=True, help="Every match, not just one")
@click.option("--what", type=click.Choice(["status", *FLAGS]), default="status", show_default=True,
              help="Which switch. 'status' is the item itself")
def switch(query, on, area, category, every, what):
    """Plan turning items on or off, everywhere or in some areas. Sends nothing."""
    p, value = pp.Portal(), yes_no(on)
    if area:
        if what != "status":
            raise click.ClickException("--area works with the item status only")
        return pp.make_plan("area-price", pp.area_changes(
            p, area, lambda rows: choose(rows, query, category, every), lambda r, c: ("Available", value)))
    hits = choose(whole_items(p.base_rows()[1]), query, category, every)
    if len(hits) > 200:
        raise click.ClickException(f"{len(hits)} items is too many for one plan. Go by category.")
    probe = {"changes": [{"key": r["Item ID"], "field": what} for r in hits]}
    live = Flags().read(p, probe)
    pp.make_plan("flags", [{"key": r["Item ID"], "item": pp.label(r), "field": what,
                            "old": live[r["Item ID"]][what], "new": value}
                           for r in hits if live[r["Item ID"]][what] != value])


# ---------- prices by percent or rupees ----------

def reprice_value(old, percent, amount, step):
    n = Decimal(old or 0)
    n = n * (1 + Decimal(str(percent)) / 100) if percent is not None else n + Decimal(str(amount))
    s = Decimal(str(step))
    n = (n / s).quantize(Decimal(1), ROUND_HALF_UP) * s
    return pp.money(str(n))


@pp.cli.command()
@click.argument("query", required=False, default="")
@click.option("--percent", type=float, help="e.g. 8 or -5")
@click.option("--amount", type=float, help="Rupees to add, e.g. 20 or -10")
@click.option("--area", multiple=True, help="In this area. Repeatable, or 'all'. Without it: the base price")
@click.option("--category")
@click.option("--all", "every", is_flag=True, help="Every match, not just one")
@click.option("--round", "step", type=float, default=1, show_default=True, help="Round to this many rupees")
def reprice(query, percent, amount, area, category, every, step):
    """Plan a price rise or cut for many items. Sends nothing. Zero-priced rows are left alone."""
    if (percent is None) == (amount is None) or step <= 0:
        raise click.ClickException("Give either --percent or --amount")
    p = pp.Portal()

    def new(r, col):
        return col, reprice_value(r[col], percent, amount, step) if float(r[col] or 0) else (r[col] or "")

    if area:
        return pp.make_plan("area-price", pp.area_changes(
            p, area, lambda rows: choose(rows, query, category, every), new))
    changes = []
    for r in choose(p.base_rows()[1], query, category, every):
        _, v = new(r, "Price")
        if v != (r["Price"] or ""):
            changes.append({"key": pp.row_key(r), "item": pp.label(r), "field": "Price",
                            "old": r["Price"] or "", "new": v})
    pp.make_plan("base-sheet", changes)


# ---------- the full item form: tax and images ----------

def tax_groups(p):
    """{name: sorted ids} for the taxes that are switched on."""
    return {t["label"]: sorted(c["id"] for c in t.get("twinComponents") or [t])
            for t in p.api("/menu/taxes/picker")["data"] if t["status"] == 1}


def ids_text(ids):
    return ", ".join(map(str, sorted(ids)))


def form_fields(item):
    files = item["images"]["platformFiles"]
    return {"Tax IDs": ids_text(item["taxes"]["tax_ids"]),
            **{name: files.get("kiosk" if slot == "main" else slot) or "" for slot, name in SLOTS.items()}}


def flatten(v, path=""):
    if isinstance(v, dict):
        for k, x in v.items():
            yield from flatten(x, f"{path}.{k}")
    elif isinstance(v, list):
        for n, x in enumerate(v):
            yield from flatten(x, f"{path}[{n}]")
    else:
        yield path, v


class ItemForm(pp.Sheet):
    """Saves the whole item form, the way the portal does, with only the planned fields different."""

    def backup(self, p, plan):
        folder = pp.do_backup(p)
        self.before = {k: detail(p, k) for k in dict.fromkeys(c["key"] for c in plan["changes"])}
        pp.write_private(folder / "items.json", json.dumps(self.before, ensure_ascii=False))
        return folder

    def read(self, p, plan):
        self.items = {k: detail(p, k) for k in dict.fromkeys(c["key"] for c in plan["changes"])}
        rows = {k: form_fields(i) for k, i in self.items.items()}
        for c in plan["changes"]:       # a stored image gets its own file name, so compare "changed"
            if c.get("file") and plan["status"] != "waiting" and rows[c["key"]][c["field"]] not in ("", c["old"]):
                rows[c["key"]][c["field"]] = c["new"]
        return rows

    def prepare(self, p, plan):
        self.uploads = {}
        for c in plan["changes"]:
            if c.get("file"):
                data = read_image(c["file"])
                if hashlib.sha256(data).hexdigest() != c["sha256"]:
                    raise click.ClickException(f"{c['file']} changed since the plan. Make a new plan.")
                if c["sha256"] not in self.uploads:
                    kind = "png" if data[:4] == b"\x89PNG" else "jpeg"
                    r = p.call("POST", pp.API + "/uploads/temp",
                               files={"image": (Path(c["file"]).name, data, f"image/{kind}")}).json()
                    self.uploads[c["sha256"]] = (r.get("data") or r)["key"]

    def send(self, p, plan, rows):
        results = {}
        for key, item in self.before.items():
            body = payload(item)
            for c in (c for c in plan["changes"] if c["key"] == key):
                if c["field"] == "Tax IDs":
                    body["taxes"] = {"tax_ids": [int(n) for n in c["new"].split(", ") if n]}
                else:
                    slot = next(s for s, n in SLOTS.items() if n == c["field"])
                    images, up = body.setdefault("images", {}), self.uploads[c["sha256"]]
                    if slot == "main":
                        images["main"] = up
                    else:
                        images.setdefault("platform", {})[slot] = up
            results[key] = p.call("PUT", f"{pp.API}/menu/items/{key}", json=body).json().get("message", "ok")
        return results

    def drift(self, p, plan, folder):
        found = super().drift(p, plan, folder)
        images = any(c.get("file") for c in plan["changes"])
        for key, old in self.before.items():
            a, b = dict(flatten(old)), dict(flatten(self.items[key]))
            for path in sorted(a.keys() | b.keys()):
                expected = path.startswith(".taxes" if not images else ".images")
                if (a.get(path) or None) != (b.get(path) or None) and not expected:
                    found.append(f"{old['info']['name']}{path}: {a.get(path)} -> {b.get(path)}")
        return found


@pp.cli.command()
def taxes():
    """List the taxes set up in Petpooja and which are switched on."""
    for t in pp.Portal().api("/menu/taxes")["data"]:
        parts = " + ".join(c["label"] for c in t.get("twinComponents") or []) or t["title"]
        click.echo(f"{'on ' if t['status'] == 1 else 'off'}  {t['title']} {t['price']}%  ({parts})")


@pp.cli.command()
@click.argument("query", required=False, default="")
@click.option("--to", "to", required=True, help="A tax that is on, e.g. 'GST 5%', or 'none'")
@click.option("--category")
@click.option("--all", "every", is_flag=True, help="Every match, not just one")
def tax(query, to, category, every):
    """Plan a tax change on items. Sends nothing."""
    p = pp.Portal()
    groups = tax_groups(p)
    hit = [ids for name, ids in groups.items() if to.lower() in (name.lower(), name.lower().split()[-1])]
    if to.lower() != "none" and len(hit) != 1:
        raise click.ClickException(f"'{to}' is not a tax that is switched on. On now: {', '.join(groups)}")
    new = "" if to.lower() == "none" else ids_text(hit[0])
    rows = choose(whole_items(p.base_rows()[1]), query, category, every)
    if len(rows) > 100:
        raise click.ClickException(f"{len(rows)} items is too many for one plan (100 at most).")
    changes = []
    for r in rows:
        old = ids_text(detail(p, r["Item ID"])["taxes"]["tax_ids"])
        if old != new:
            changes.append({"key": r["Item ID"], "item": pp.label(r), "field": "Tax IDs", "old": old, "new": new})
    pp.make_plan("item-form", changes, note=f"new tax: {to}")


def read_image(path):
    data = Path(path).read_bytes()
    if not (data[:8] == b"\x89PNG\r\n\x1a\n" or data[:3] == b"\xff\xd8\xff"):
        raise click.ClickException("The image must be a PNG or JPEG")
    if len(data) > 5 * 1024 * 1024:
        raise click.ClickException("The image must be 5 MB or smaller")
    return data


def image_size(data):
    if data[:4] == b"\x89PNG":
        return struct.unpack(">II", data[16:24])
    i = 2
    while i + 9 < len(data):
        if data[i] != 0xFF:
            i += 1
        elif data[i + 1] in (0xC0, 0xC1, 0xC2):
            h, w = struct.unpack(">HH", data[i + 5:i + 9])
            return w, h
        elif data[i + 1] == 0xFF:
            i += 1
        else:
            i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    return 0, 0


@pp.cli.command()
@click.argument("query")
@click.argument("file", type=click.Path(exists=True, dir_okay=False))
@click.option("--for", "slots", multiple=True, type=click.Choice(list(SLOTS)), default=["main"], show_default=True,
              help="Where it shows. Repeatable")
def image(query, file, slots):
    """Plan a new photo for one item. Sends nothing."""
    data = read_image(file)
    w, h = image_size(data)
    p = pp.Portal()
    r = pp.one(whole_items(p.base_rows()[1]), query)
    live, digest = form_fields(detail(p, r["Item ID"])), hashlib.sha256(data).hexdigest()
    pp.make_plan("item-form", [{
        "key": r["Item ID"], "item": pp.label(r), "field": SLOTS[s], "old": live[SLOTS[s]],
        "new": f"{Path(file).name} ({w}x{h}, {len(data) // 1024} KB)", "file": str(Path(file).resolve()),
        "sha256": digest} for s in slots])


# ---------- new items ----------

ADD_COLUMNS = ["Name", "Category", "Price", "Short Code", "Dietary", "Goods/Services", "GST", "HSN Code",
               "Packing Charges", "Online Name", "Description", "Areas"]


class NewItems(pp.Sheet):
    def read(self, p, plan):
        if plan["status"] == "waiting":
            live = {r["Item Name"].strip().lower() for r in p.base_rows()[1]}
            return {c["key"]: {"Item": "on the menu" if c["key"].lower() in live else ""} for c in plan["changes"]}
        rows = {}
        for c in plan["changes"]:
            if c["key"] in self.created:
                i = detail(p, self.created[c["key"]])
                same = (i["info"]["name"] == c["body"]["info"]["name"]
                        and float(i["info"]["price"]) == float(c["body"]["info"]["price"])
                        and sorted(i["taxes"]["tax_ids"]) == sorted(c["body"]["taxes"]["tax_ids"]))
                rows[c["key"]] = {"Item": c["new"] if same else "saved, but with different details"}
        return rows

    def send(self, p, plan, rows):
        self.created = {}
        for c in plan["changes"]:
            d = p.call("POST", pp.API + "/menu/items", json=c["body"]).json().get("data") or {}
            self.created[c["key"]] = d.get("id") or (d.get("item") or {}).get("id") or self.find(p, c["key"])
        return self.created

    @staticmethod
    def find(p, name):
        hit = [r for r in p.base_rows()[1] if r["Item Name"].strip() == name and r["Item Type"] == "Item"]
        return hit[0]["Item ID"] if hit else 0


@pp.cli.command()
@click.argument("csv_file", required=False, type=click.Path(exists=True, dir_okay=False))
@click.option("--template", type=click.Path(dir_okay=False), help="Write an empty sheet to fill in")
def add(csv_file, template):
    """Plan new items from a CSV (see --template). Sends nothing.

    Areas is a ;-separated list of where the item starts switched on; empty means the
    in-house areas only (Dining, Cashier, Home Delivery)."""
    if template:
        Path(template).write_text(",".join(ADD_COLUMNS) + "\r\n", encoding="utf-8")
        return click.echo(f"Fill in {template}, then: petpooja add {template}")
    if not csv_file:
        raise click.ClickException("Give a CSV, or start with --template new-items.csv")
    p = pp.Portal()
    with open(csv_file, encoding="utf-8-sig", newline="") as fh:
        rows = [{k: (v or "").strip() for k, v in r.items() if k} for r in csv.DictReader(fh)]
    cats = {c["name"].strip().lower(): c["id"] for c in p.categories()}
    live = p.base_rows()[1]
    names = {r["Item Name"].strip().lower() for r in live}
    codes = {(r["Short Code"] or "").strip().lower() for r in live} - {""}
    areas, groups, changes, wrong = p.areas(), tax_groups(p), [], []
    house = {"home delivery", "dining", "cashier"}
    for n, r in enumerate(rows, 2):
        name, code = r.get("Name", ""), r.get("Short Code", "")
        err = lambda m: wrong.append(f"line {n} ({name or 'no name'}): {m}")  # noqa: E731
        cat = cats.get(r.get("Category", "").lower())
        gst = [v for k, v in groups.items() if r.get("GST", "").lower() in (k.lower(), k.lower().split()[-1])]
        diet, supply = r.get("Dietary", "").lower() or "veg", r.get("Goods/Services", "").lower() or "services"
        try:
            price, packing = float(pp.money(r.get("Price", ""))), float(pp.money(r.get("Packing Charges") or "0"))
        except click.ClickException as e:
            err(e.message)
            continue
        on = {a["id"] for a in (pp.pick_areas(p, [x.strip() for x in r["Areas"].split(";")]) if r.get("Areas")
                                else [a for a in areas if a["name"].lower() in house])}
        checks = [(0 < len(name) <= 150, "name must be 1 to 150 characters"),
                  (0 < len(code) <= 20, "short code must be 1 to 20 characters"),
                  (on, "fill in Areas: this outlet has none called Dining, Cashier or Home Delivery"),
                  (cat, "no such category"), (name.lower() not in names, "already on the menu"),
                  (code.lower() not in codes, f"short code {code} is taken"),
                  (diet in ("veg", "non-veg", "egg"), "Dietary must be veg, non-veg or egg"),
                  (supply in ("goods", "services"), "Goods/Services must be goods or services"),
                  (len(gst) == 1 or r.get("GST", "").lower() == "none", f"GST must be none or one of: {', '.join(groups)}"),
                  (len(r.get("Description", "")) <= 1000, "description is over 1000 characters"),
                  (len(r.get("HSN Code", "")) <= 10, "HSN code is over 10 characters")]
        bad = [m for ok, m in checks if not ok]
        if bad:
            err("; ".join(bad))
            continue
        names.add(name.lower())
        codes.add(code.lower())
        num = lambda v: int(v) if v == int(v) else v  # noqa: E731
        body = new_item(name, cat, num(price), code, areas, on, online_name=r.get("Online Name"), dietary=diet,
                        packing=num(packing), description=r.get("Description"), hsn=r.get("HSN Code"),
                        supply=supply, tax_ids=gst[0] if gst else [])
        where = ", ".join(a["name"] for a in areas if a["id"] in on) or "nowhere"
        changes.append({"key": name, "item": name, "field": "Item", "old": "", "body": body,
                        "new": f"{r['Category']}, {price:.2f}, {diet}, {supply}, tax {r.get('GST')}, code {code}, "
                               f"on in: {where}"})
    if wrong:
        raise click.ClickException("Nothing planned. Fix:\n  " + "\n  ".join(wrong))
    pp.make_plan("new-items", changes)


# ---------- publishing ----------

def frozen(name, now=None):
    now = now or dt.datetime.now(dt.timezone.utc)
    if name.lower() in FROZEN:
        for a, b in FREEZE:
            if dt.datetime.fromisoformat(a) <= now < dt.datetime.fromisoformat(b):
                return b
    return None


def platforms(p):
    return p.api("/menu/trigger/integration-outlets")


def trigger(outlet):
    return outlet.get("lastTrigger") or {}


class Publish(pp.Sheet):
    settle, tries = 10, 12      # platforms take a while; wait up to two minutes

    def backup(self, p, plan):
        return "not needed (the menu itself is not changed)"

    def read(self, p, plan):
        self.live = {f"{i['userId']}/{o['mappedId']}": (i, o) for i in platforms(p) for o in i["outlets"]}
        rows = {}
        for k, (i, o) in self.live.items():
            last = str(trigger(o).get("id") or "")
            old = next((c["old"] for c in plan["changes"] if c["key"] == k), None)
            done = plan["status"] != "waiting" and last != old and o["lastTriggerState"] == "success"
            rows[k] = {"Last publish": "published" if done else last}
        return rows

    def prepare(self, p, plan):
        for i, _ in (self.live[c["key"]] for c in plan["changes"]):
            if frozen(i["name"]):
                raise click.ClickException(f"{i['name']} does not accept menus until {frozen(i['name'])}")

    def send(self, p, plan, rows):
        groups = {}
        for c in plan["changes"]:
            i, o = self.live[c["key"]]
            g = groups.setdefault(i["userId"], {"userId": i["userId"], "outlets": []})
            if i["menuTriggerType"] == 1:
                g["mtype"] = "1"
            g["outlets"].append({"rid": o["restaurantId"], "clientRestaurantId": o["clientRestaurantId"]})
        r = p.call("POST", pp.API + "/menu/trigger/publish", json={"integrations": list(groups.values())}).json()
        for x in r.get("data") if isinstance(r.get("data"), list) else []:
            res = x.get("result") or {}
            click.echo(f"  {x.get('userId')}: {res.get('message') or ('accepted' if res.get('flag') else 'refused')}")
        return r

    def drift(self, p, plan, folder):
        return []


@pp.cli.command("publish-status")
def publish_status():
    """When each platform last received the menu, and what has changed since."""
    p = pp.Portal()
    changed = [dt.datetime.fromisoformat(i["modified"].replace("Z", "+00:00")) for i in menu_items(p) if i["modified"]]
    for i in platforms(p):
        for o in i["outlets"]:
            at = trigger(o).get("createdAt")
            since = sum(m > dt.datetime.fromisoformat(at) for m in changed) if at else len(changed)
            click.echo(f"{i['name']:<18} {o['lastTriggerState']:<17} last sent {(at or 'never')[:16]:<17} "
                       f"{since} items edited since" + (f"  FROZEN until {frozen(i['name'])}" if frozen(i["name"]) else ""))


@pp.cli.command()
@click.argument("names", nargs=-1, required=True)
def publish(names):
    """Plan sending the current menu to platforms, e.g. petpooja publish zomato swiggy. Sends nothing."""
    p, changes = pp.Portal(), []
    live = platforms(p)
    for n in names:
        hit = [i for i in live if re.sub(r"\W", "", n.lower()) in re.sub(r"\W", "", i["name"].lower())]
        if len(hit) != 1:
            raise click.ClickException(f"No single platform called {n}. On this account: "
                                       + ", ".join(i["name"] for i in live))
        if frozen(hit[0]["name"]):
            raise click.ClickException(f"{hit[0]['name']} does not accept menus until {frozen(hit[0]['name'])}")
        for o in hit[0]["outlets"]:
            t = trigger(o)
            changes.append({"key": f"{hit[0]['userId']}/{o['mappedId']}", "field": "Last publish",
                            "item": f"{hit[0]['name']}: the WHOLE current menu, last sent {(t.get('createdAt') or 'never')[:16]}",
                            "old": str(t.get("id") or ""), "new": "published"})
    pp.make_plan("publish", changes)


pp.HANDLERS.update({"flags": Flags, "item-form": ItemForm, "new-items": NewItems, "publish": Publish})
