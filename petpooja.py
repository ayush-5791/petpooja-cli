"""petpooja: command line access to your own Petpooja portal.

Reads run straight away. Every menu change is first saved as a plan (old -> new);
only `apply <plan> --yes` sends it, after a backup and a check that nothing moved.
"""
import csv, datetime as dt, hashlib, io, json, os, sys, time
from pathlib import Path

import click
import requests

try:
    import fcntl
except ImportError:     # Windows
    fcntl = None
    import msvcrt

VERSION = "0.4.0"
HOME = Path(os.environ.get("PETPOOJA_HOME", Path.home() / ".petpooja"))
STATE, PLANS, BACKUPS = HOME / "session.json", HOME / "plans", HOME / "backups"
BILLING = "https://billing.petpooja.com"
API = "https://new-menu-be.petpooja.com/api/v1"
MENU_UI = "https://new-menu-fe.petpooja.com/menu/items"
FIELDS = {"name": "Item Name", "online_name": "Online Display Name", "price": "Price",
          "description": "Description", "packing": "Packing Charges", "code": "Short Code",
          "hsn": "HSN Code", "supply": "Goods/Services"}
MONEY = {"Price", "Packing Charges"}


def private_dir(p):
    p.mkdir(parents=True, exist_ok=True)
    os.chmod(p, 0o700)
    return p


def write_private(path, text):
    private_dir(path.parent)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8", newline="") as fh:
        fh.write(text)


_lock = None


def one_at_a_time():
    """The portal swaps the session cookie as you use it, so two commands must not overlap."""
    global _lock
    if _lock is None:
        _lock = open(private_dir(HOME) / "lock", "w")
        if fcntl:
            return fcntl.flock(_lock, fcntl.LOCK_EX)
        while True:     # Windows gives up after ten seconds, so keep asking
            try:
                return msvcrt.locking(_lock.fileno(), msvcrt.LK_LOCK, 1)
            except OSError:
                continue


class Portal:
    def __init__(self):
        one_at_a_time()
        if not STATE.exists():
            raise click.ClickException("Not signed in. Run: petpooja login")
        self.s = requests.Session()
        self.s.headers["User-Agent"] = f"petpooja-cli/{VERSION}"
        for c in json.loads(STATE.read_text(encoding="utf-8"))["cookies"]:
            if c["domain"].lstrip(".").endswith("petpooja.com"):
                self.s.cookies.set(c["name"], c["value"], domain=c["domain"], path=c["path"])

    def save_cookies(self):
        write_private(STATE, json.dumps({"cookies": [
            {"name": c.name, "value": c.value, "domain": c.domain, "path": c.path}
            for c in self.s.cookies]}))

    def send(self, method, url, **kw):
        try:
            r = self.s.request(method, url, timeout=60, allow_redirects=False, **kw)
        except requests.RequestException as e:
            raise click.ClickException(f"Petpooja did not answer ({type(e).__name__}). Check the internet and try again."
                                       + ("" if method == "GET" else " If this was an apply, check the portal first."))
        if len(r.cookies):
            self.save_cookies()
        return r

    def call(self, method, url, **kw):
        r = self.send(method, url, **kw)
        if r.status_code == 401 and url.startswith(API):
            # Refused before doing anything, so it is safe to renew the session and repeat once.
            if self.send("GET", BILLING + "/users/dashboard").status_code == 200:
                r = self.send(method, url, **kw)
        if r.status_code in (301, 302, 303, 307, 401):
            raise click.ClickException("Session expired. Run: petpooja login")
        if not r.ok:
            raise click.ClickException(f"Petpooja answered {r.status_code}: {r.text[:300]}")
        return r

    def api(self, path, **params):
        return self.call("GET", API + path, params=params).json()["data"]

    def categories(self):
        return self.api("/menu/categories/picker")["categories"]

    def areas(self):
        return self.api("/menu/items/area-price/areas")["areas"]

    def base_rows(self, category_ids=None):
        ids = category_ids or [c["id"] for c in self.categories()]
        header, rows = None, []
        for i in range(0, len(ids), 40):
            part = ",".join(map(str, ids[i:i + 40]))
            h, r = parse_csv(self.call("GET", API + "/menu/items/base-sheet/export",
                                       params={"categoryIds": part}))
            header = header or h
            rows += r
        return header, rows

    def area_rows(self, area_id):
        return parse_csv(self.call("GET", API + "/menu/items/area-price/export",
                                   params={"restaurantAreaIds": area_id}))

    def import_csv(self, kind, text):
        r = self.call("POST", f"{API}/menu/items/{kind}/import",
                      files={"file": (f"{kind}.csv", text.encode("utf-8"), "text/csv")})
        return r.json()

    def item_sales(self, start, end):
        flt = [{"table": "B", "field": "created_date", "operator": "gteq", "value": start},
               {"table": "B", "field": "created_date", "operator": "lteq", "value": end},
               {"table": "B", "field": "status", "operator": "eq", "value": ["1", "3"]}]
        r = self.call("POST", BILLING + "/custom_reports/get_data_query/1/1",
                      headers={"X-Requested-With": "XMLHttpRequest"},
                      data={"json_query": "", "datasource": "1", "replace": "[]",
                            "filter": json.dumps(flt)})
        try:
            rows = r.json()["final_result"] or []
        except (ValueError, KeyError):
            raise click.ClickException("The sales report did not return data. Run: petpooja login")
        return [{"category": x[0], "item": str(x[1]), "code": x[2], "qty": float(x[4] or 0),
                 "total": float(x[5] or 0)} for x in rows]


def parse_csv(resp):
    rd = csv.DictReader(io.StringIO(resp.content.decode("utf-8-sig"), newline=""))
    rows = list(rd)
    return rd.fieldnames, rows


def to_csv(header, rows):
    out = io.StringIO(newline="")
    w = csv.DictWriter(out, header, lineterminator="\r\n")
    w.writeheader()
    w.writerows(rows)
    return out.getvalue()


def row_key(r):
    return "|".join([r["Item ID"], r.get("Variation") or "", r.get("Item Type") or ""])


def label(r):
    return r["Item Name"] + (f" ({r['Variation']})" if r.get("Variation") else "")


def index(rows):
    out = {}
    for r in rows:
        if row_key(r) in out:
            raise click.ClickException(f"Two rows share the key {row_key(r)}; stopping to be safe.")
        out[row_key(r)] = r
    return out


def money(v):
    try:
        n = float(v)
    except ValueError:
        raise click.ClickException(f"'{v}' is not a number")
    if not 0 <= n < 1_000_000:
        raise click.ClickException(f"{v} is not a valid price")
    return f"{n:.2f}"


def match(rows, query):
    q = query.lower().strip()
    hits = [r for r in rows if q in (r["Item ID"], (r.get("Short Code") or "").lower(),
                                     r["Item Name"].lower())]
    return hits or [r for r in rows if q in label(r).lower()]


def make_plan(kind, changes, **extra):
    if not changes:
        raise click.ClickException("Already set to that. Nothing to change.")
    body = {"kind": kind, "changes": changes, **extra}
    pid = hashlib.sha256(json.dumps(body, sort_keys=True).encode()).hexdigest()[:8]
    body.update(id=pid, created=dt.datetime.now().isoformat(timespec="seconds"), status="waiting")
    write_private(PLANS / f"{pid}.json", json.dumps(body, indent=1, ensure_ascii=False))
    show_plan(body)
    click.echo(f"\nNothing sent yet. After approval: petpooja apply {pid} --yes")


def show_plan(p):
    click.echo(f"Plan {p['id']} [{p['status']}] {p['kind']} {p.get('area_name', '')}: "
               f"{len(p['changes'])} change(s)")
    for c in p["changes"]:
        click.echo(f"  {c['item']} | {c['field']}: {c['old'] or '(empty)'} -> {c['new'] or '(empty)'}")


def load_plan(pid):
    f = PLANS / f"{Path(pid).name}.json"
    if not f.exists():
        raise click.ClickException(f"No plan {pid}")
    return json.loads(f.read_text(encoding="utf-8"))


def apply_changes(live, changes):
    """Set the new values on fresh rows; refuse if a live value moved since the plan."""
    touched = {}
    for c in changes:
        r = live.get(c["key"])
        if r is None:
            raise click.ClickException(f"{c['item']} is no longer on the menu. Make a new plan.")
        if (r[c["field"]] or "") != c["old"]:
            raise click.ClickException(f"{c['item']} {c['field']} is now '{r[c['field']]}', "
                                       f"not '{c['old']}'. Make a new plan.")
        r[c["field"]] = c["new"]
        touched[c["key"]] = r
    return touched


def out(data, as_json, line):
    if as_json:
        click.echo(json.dumps(data, indent=1, ensure_ascii=False))
    else:
        for d in data:
            click.echo(line(d))


@click.group()
@click.version_option(VERSION, prog_name="petpooja")
@click.option("--demo", is_flag=True, help="Use an invented restaurant. No account, no network, nothing real")
def cli(demo):
    """Your Petpooja menu, reports and stock from the terminal. Unofficial."""
    if demo:
        use_demo()
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")        # Windows consoles cannot print the rupee sign otherwise


def use_demo():
    """Swap in the invented restaurant, with its own folder so its plans can never reach a real menu."""
    global HOME, STATE, PLANS, BACKUPS, Portal
    import pp_demo
    HOME = Path(os.environ.get("PETPOOJA_HOME", Path.home() / ".petpooja")) / "demo"
    STATE, PLANS, BACKUPS = HOME / "session.json", HOME / "plans", HOME / "backups"
    Portal = pp_demo.DemoPortal
    Sheet.settle = 0


def open_browser(p, folder):
    """Chrome if it is there, else Edge, which every Windows PC has."""
    from playwright.sync_api import Error
    for channel in ("chrome", "msedge"):
        try:
            return p.chromium.launch_persistent_context(str(folder), channel=channel, headless=False)
        except Error as e:
            if "is not found" not in str(e):
                raise
    raise click.ClickException("Install Google Chrome or Microsoft Edge, then run: petpooja login")


@cli.command()
def login():
    """Open a browser window, you sign in (OTP), the session is saved on this computer."""
    from playwright.sync_api import Error, sync_playwright
    private_dir(HOME)
    with sync_playwright() as p:
        ctx = open_browser(p, private_dir(HOME / "chrome"))
        page = ctx.new_page()
        for attempt in range(3):
            try:
                page.goto(BILLING + "/users/dashboard", wait_until="commit")
                break
            except Error:       # a redirect or a restored tab can abort the first load
                if attempt == 2:
                    raise
                if page.is_closed():
                    page = ctx.new_page()
                time.sleep(2)
        page.bring_to_front()
        click.echo("Sign in to Petpooja in the window that opened (30 minutes).")
        def answers(url):
            try:
                return ctx.request.get(url, max_redirects=0, timeout=20_000).status == 200
            except Error:
                return False

        def wait_until(check, seconds, problem):
            end = time.monotonic() + seconds
            while time.monotonic() < end:
                if page.is_closed():
                    raise click.ClickException("The window was closed before sign-in finished.")
                if check():
                    return
                page.wait_for_timeout(2000)
            raise click.ClickException(problem)

        # The address alone is not proof: ask the server whether the session is really signed in.
        wait_until(lambda: "/users/dashboard" in page.url and answers(BILLING + "/users/dashboard"),
                   1800, "No sign-in within 30 minutes. Run: petpooja login")
        page.goto(MENU_UI, wait_until="commit")
        wait_until(lambda: answers(API + "/session/me"), 90,
                   "Signed in, but the menu app did not open. Run: petpooja login")
        write_private(STATE, json.dumps(ctx.storage_state()))
        ctx.close()
    click.echo(f"Signed in. {len(Portal().categories())} menu categories visible.")


@cli.command()
def status():
    """Check the saved session."""
    click.echo(f"Session works. {len(Portal().categories())} menu categories visible.")


@cli.command()
@click.argument("query", required=False, default="")
@click.option("--json", "as_json", is_flag=True)
def items(query, as_json):
    """List menu items, or search by name, short code or ID."""
    _, rows = Portal().base_rows()
    out(match(rows, query) if query else rows, as_json,
        lambda r: f"{r['Item ID']}  {r['Price']:>9}  {label(r)}  [{r['Category']}] {r['Short Code']}")


@cli.command()
@click.option("--json", "as_json", is_flag=True)
def areas(as_json):
    """List price areas (Dining, Zomato, Swiggy...)."""
    out(Portal().areas(), as_json, lambda a: f"{a['id']}  {a['name']}")


def do_backup(p):
    folder = private_dir(BACKUPS / dt.datetime.now().strftime("%Y%m%d-%H%M%S"))
    for name, text in snapshot(p):
        write_private(folder / name, text)
    return folder


@cli.command()
def backup():
    """Save the whole menu and every area's prices as CSV."""
    click.echo(f"Saved to {do_backup(Portal())}")


def pick_areas(p, names):
    """Area names or IDs to area records. 'all' means every area."""
    every = p.areas()
    if [n.lower() for n in names] == ["all"]:
        return every
    got = []
    for n in names:
        q = n.lower()
        hit = ([a for a in every if q in (str(a["id"]), a["name"].lower())]
               or [a for a in every if a["name"].lower().startswith(q)])
        if len(hit) != 1:
            raise click.ClickException(f"No single area called {n}. See: petpooja areas")
        got += hit
    return got


def area_changes(p, names, choose, change):
    """Changes across areas. change(row, price column) gives (column, new value)."""
    changes = []
    for a in pick_areas(p, names):
        header, rows = p.area_rows(a["id"])
        price = header[header.index("Available") - 1]
        for r in choose(rows):
            col, new = change(r, price)
            if new != (r[col] or ""):
                changes.append({"key": f"{a['id']}#{row_key(r)}", "item": f"{label(r)} @ {a['name']}",
                                "field": col, "old": r[col] or "", "new": new})
    return changes


def one(rows, query, variation=None):
    hits = match(rows, query)
    if variation:
        hits = [r for r in hits if (r.get("Variation") or "").lower() == variation.lower()]
    if len(hits) != 1:
        for r in hits[:15]:
            click.echo(f"  {r['Item ID']}  {label(r)}", err=True)
        raise click.ClickException(f"{len(hits)} rows match '{query}'. Use the ID and --variation.")
    return hits[0]


@cli.command("set")
@click.argument("query")
@click.option("--variation", help="Only this variation, e.g. '1 Kg'")
@click.option("--area", multiple=True, help="Price in this area only, e.g. Zomato. Repeatable, or 'all'")
@click.option("--name")
@click.option("--online-name")
@click.option("--price")
@click.option("--description")
@click.option("--packing")
@click.option("--code")
@click.option("--hsn")
@click.option("--supply", type=click.Choice(["goods", "services"]), help="GST supply type")
def set_(query, variation, area, **new):
    """Plan an edit to one item. Sends nothing."""
    new = {k: v for k, v in new.items() if v is not None}
    if not new:
        raise click.ClickException("Say what to change, e.g. --price 249")
    p = Portal()
    r = one(p.base_rows()[1], query, variation)
    if area:
        if set(new) != {"price"}:
            raise click.ClickException("--area works with --price only")
        v = money(new["price"])
        return make_plan("area-price", area_changes(
            p, area, lambda rows: [one(rows, r["Item ID"])], lambda row, col: (col, v)))
    changes = []
    for k, v in new.items():
        col = FIELDS[k]
        v = money(v) if col in MONEY else v
        if v != (r[col] or ""):
            changes.append({"key": row_key(r), "item": label(r), "field": col,
                            "old": r[col] or "", "new": v})
    make_plan("base-sheet", changes)


@cli.command()
@click.argument("csv_file", type=click.Path(exists=True, dir_okay=False))
def bulk(csv_file):
    """Plan many edits from an edited copy of a backup's base.csv. Sends nothing."""
    text = Path(csv_file).read_text(encoding="utf-8-sig")
    edited = list(csv.DictReader(io.StringIO(text, newline="")))
    live, changes = index(Portal().base_rows()[1]), []
    for key, r in index(edited).items():
        if key not in live:
            raise click.ClickException(f"{label(r)} ({key}) is not on the live menu")
        for col in FIELDS.values():
            if col not in r:
                continue
            old, v = live[key][col] or "", r[col] or ""
            v = money(v) if col in MONEY and v else v
            if v != old:
                changes.append({"key": key, "item": label(live[key]), "field": col,
                                "old": old, "new": v})
    make_plan("base-sheet", changes)


@cli.command()
@click.argument("plan_id", required=False)
def plans(plan_id):
    """Show one plan, or all of them."""
    for f in ([PLANS / f"{plan_id}.json"] if plan_id else sorted(PLANS.glob("*.json"))):
        show_plan(load_plan(f.stem))


class Sheet:
    """The base menu sheet: send only the touched rows, with every other column as it is live."""
    settle = 3

    def backup(self, p, plan):
        return do_backup(p)

    def read(self, p, plan):
        self.header, rows = p.base_rows()
        return index(rows)

    def send(self, p, plan, rows):
        return p.import_csv("base-sheet", to_csv(self.header, rows.values()))

    def drift(self, p, plan, folder):
        return other_changes(folder, p, plan)


class AreaSheet(Sheet):
    """Prices and Yes/No availability per area. Keys are '<area id>#<row key>'."""

    def read(self, p, plan):
        self.headers, rows = {}, {}
        for area in dict.fromkeys(c["key"].split("#")[0] for c in plan["changes"]):
            self.headers[area], got = p.area_rows(area)
            rows.update({f"{area}#{k}": r for k, r in index(got).items()})
        return rows

    def send(self, p, plan, rows):
        return {area: p.import_csv("area-price", to_csv(
            head, [r for k, r in rows.items() if k.split("#")[0] == area]))
            for area, head in self.headers.items()}


# Not yet confirmed on a live account by the maintainers. Take a kind out once it has been.
UNPROVEN = {"area-price", "flags", "item-form", "new-items", "publish", "stock-count"}
HANDLERS = {"base-sheet": Sheet, "area-price": AreaSheet}


def snapshot(p):
    yield "base.csv", to_csv(*p.base_rows())
    for a in p.areas():
        yield f"area-{a['id']}.csv", to_csv(*p.area_rows(a["id"]))


def other_changes(folder, p, plan):
    """Everything on the menu that moved since the backup but was not in the plan."""
    planned = {(c["key"].split("#")[-1].split("|")[0], c["field"]) for c in plan["changes"]}
    found = []
    for name, text in snapshot(p):
        old, new = [index(csv.DictReader(io.StringIO(s, newline="")))
                    for s in ((folder / name).read_text(encoding="utf-8"), text)]
        for key in old.keys() | new.keys():
            o, n = old.get(key, {}), new.get(key, {})
            for col in o.keys() | n.keys():
                if (o.get(col) or "") != (n.get(col) or "") and (key.split("|")[0], col) not in planned:
                    found.append(f"{name}: {label(n or o)} | {col}: {o.get(col)} -> {n.get(col)}")
    return found


@cli.command()
@click.argument("plan_id")
@click.option("--yes", is_flag=True, help="The owner has approved this exact plan")
def apply(plan_id, yes):
    """Send one approved plan to Petpooja, then read it back."""
    plan = load_plan(plan_id)
    show_plan(plan)
    if plan["status"] != "waiting":
        raise click.ClickException(f"This plan is already '{plan['status']}'.")
    if not yes:
        raise click.ClickException("Not sent. Add --yes once the owner has approved this plan.")
    if plan["kind"] in UNPROVEN:
        click.echo("Note: this kind of change is new and has had little live use. Check the result in the portal.")
    p, h = Portal(), HANDLERS[plan["kind"]]()
    rows = apply_changes(h.read(p, plan), plan["changes"])
    if hasattr(h, "prepare"):
        h.prepare(p, plan)
    folder = h.backup(p, plan)
    click.echo(f"Backup: {folder}")

    def mark(status, **kw):
        plan.update(status=status, **kw)
        write_private(PLANS / f"{plan['id']}.json", json.dumps(plan, indent=1, ensure_ascii=False))

    mark("sent, unconfirmed")   # set first, so a dropped connection can never cause a resend
    result = h.send(p, plan, rows)
    mark("sent, unconfirmed", result=result)
    for _ in range(getattr(h, "tries", 3)):
        time.sleep(h.settle)
        live = h.read(p, plan)
        bad = [c for c in plan["changes"] if (live.get(c["key"], {}).get(c["field"]) or "") != c["new"]]
        if not bad:
            break
    if bad:
        for c in bad:
            click.echo(f"  NOT CONFIRMED: {c['item']} {c['field']}", err=True)
        raise click.ClickException(f"Petpooja said: {json.dumps(result)[:500]}")
    mark("done")
    click.echo("Done and read back from Petpooja.")
    for line in h.drift(p, plan, folder)[:20]:
        click.echo(f"  Also different since the backup: {line}")
    if plan["kind"] not in ("publish", "stock-count"):
        click.echo("Zomato and Swiggy show this after: petpooja publish")


def day(ctx, param, value):
    try:
        return dt.date.fromisoformat(value) if value else dt.date.today()
    except ValueError:
        raise click.BadParameter("use YYYY-MM-DD")


@cli.command()
@click.option("--from", "start", callback=day)
@click.option("--to", "end", callback=day)
@click.option("--top", default=20, show_default=True)
@click.option("--json", "as_json", is_flag=True)
def sales(start, end, top, as_json):
    """Item-wise sales between two dates (default today)."""
    rows = sorted(Portal().item_sales(str(start), str(end)), key=lambda r: -r["total"])
    if as_json:
        return out(rows, True, None)
    click.echo(f"{start} to {end}: {sum(r['total'] for r in rows):,.2f} across {len(rows)} items")
    out(rows[:top], False, lambda r: f"{r['total']:>12,.2f}  {r['qty']:>8g}  {r['item']}")


@cli.command()
@click.option("--days", default=7, show_default=True, type=click.IntRange(1, 180))
@click.option("--top", default=15, show_default=True)
def compare(days, top):
    """Last N full days against the N days before, biggest moves first."""
    p, end = Portal(), dt.date.today() - dt.timedelta(days=1)
    mid = end - dt.timedelta(days=days)
    now, old = {}, {}
    for box, a, b in ((now, mid + dt.timedelta(days=1), end),
                      (old, mid - dt.timedelta(days=days - 1), mid)):
        for r in p.item_sales(str(a), str(b)):
            box[r["item"]] = box.get(r["item"], 0) + r["total"]
    click.echo(f"Total {sum(old.values()):,.2f} -> {sum(now.values()):,.2f}")
    moves = sorted(set(now) | set(old), key=lambda i: -abs(now.get(i, 0) - old.get(i, 0)))
    for i in moves[:top]:
        click.echo(f"{now.get(i, 0) - old.get(i, 0):>+12,.2f}  {i}")


if __name__ == "__main__":      # python -m petpooja, for when the command is not on the PATH
    from petpooja import cli
    cli(prog_name="petpooja")
else:
    import pp_menu, pp_reports, pp_inventory, pp_sheet  # noqa: E402,F401  (they add their commands to cli)
