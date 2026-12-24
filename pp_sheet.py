"""`petpooja sheet`: a management workbook that fills itself from Petpooja. Reads only; it never changes the portal.

The workbook is made here, so there is one source for its layout. Tabs called Data_* are written by this file;
everything else is formulas on top of them, plus a few yellow cells for what Petpooja cannot know.
"""
import collections, csv, datetime as dt, os, re, shutil, time
from pathlib import Path

import click
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.data_source import AxDataSource, NumRef, StrRef
from openpyxl.chart.series import SeriesLabel
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DrawFont, Paragraph, ParagraphProperties
from openpyxl.formatting.rule import DataBarRule, FormulaRule, Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import petpooja as pp
import pp_inventory as inv
import pp_reports as rep

INK, GOLD, PALE, GREY, LINE = "14213D", "FFC83D", "FFF6D6", "F3F4F6", "D9DCE3"
RED, GREEN = "C62828", "1B7F4B"
INR = r'[>=10000000]##\,##\,##\,##0;[>=100000]##\,##\,##0;#,##0'
PCT, DAY, MON = "0.0%", "dd mmm", "mmm yyyy"
ROWS = {"Data_Days": 6000, "Data_Items": 12000, "Data_Stock": 12000, "Data_Periods": 200, "Data_Hours": 400, "Data_Watch": 2500, "Data_Cash": 400}
HEADS = {
    "Data_Days": ["Date", "Channel", "Orders", "Menu value", "Discount", "Net sales", "Packing & other charges", "Group"],
    "Data_Items": ["Month", "Dish", "Category", "Qty", "Net sales", "Recipe cost", "₹ left per plate", "Group", "Sort"],
    "Data_Stock": ["Month", "Material", "Category", "Unit", "Avg price", "Opening", "Bought", "Used by recipes", "Wasted",
                   "Normal loss", "Missing", "Extra", "Closing", "₹ lost", "Sort"],
    "Data_Periods": ["Type", "Start", "End", "Recipe cost", "Sales with a usable recipe", "Sales of all dishes", "Packaging used",
                     "Wasted", "Missing", "Extra", "Used by recipes", "Bought", "Materials counted", "Cancelled", "Complimentary",
                     "Dishes costing more than they sell for"],
    "Data_Hours": ["Month", "Hour", "Net sales"],
    "Data_Watch": ["Date", "Material", "Unit", "Bought", "Used by recipes", "Wasted", "Avg price"],
    "Data_Cash": ["Date", "Cash billed"]}
GROUPS = ["Tables & counter", "Zomato", "Swiggy", "Other delivery"]
HOURS = [f"{(h - 1) % 12 + 1:02d} {'AM' if h % 24 < 12 else 'PM'}" for h in range(7, 26)]
PACKING = ["Packing Material", "Packaging Material", "Packaging", "Disposable", "Disposible", "Laminated", "Lable & Sticker", "Map Boxes"]


def rng(sheet, col):
    return f"{sheet}!${col}$2:${col}${ROWS[sheet]}"


# ---------- settings: label, value, format, note ----------
SET = [
    ("name", "Restaurant name", "My restaurant", None, ""),
    ("type", "Type", "Restaurant", None, "Restaurant or Cloud kitchen. Cloud kitchen greys out the tables and counter"),
    ("first", "First month in this file", None, MON, "The file holds 12 months from here. Start a new file each year"),
    ("comm", "App commission and charges, until you type the real figure", 0.28, PCT, "Share of app sales before GST, after discounts"),
    ("ads", "App ads, until you type the real figure", 0.10, PCT, "Share of app sales before GST, after discounts"),
    ("other", "Other delivery: charges", 0.0, PCT, "Share of those sales. Zero for your own phone orders"),
    ("nofood", "Food cost to assume for dishes without a recipe", None, PCT, "Blank = the average of the dishes that have one"),
    ("cover", "Recipes must cover at least", 0.80, PCT, "Below this, the food cost is marked as an estimate"),
    ("noise", "Trust stock counts up to", 0.25, PCT, "If missing + extra is a bigger share of use than this, the stock book is wrong and the gap is left out"),
]
LIMIT = [
    ("l_apps", "Commission and charges, share of app sales", 0.30, PCT), ("l_ads", "Ads, share of app sales", 0.10, PCT),
    ("l_disc", "Discounts, share of menu value", 0.20, PCT), ("l_food", "All food, share of sales", 0.35, PCT),
    ("l_gap", "Food gap and wastage, share of sales", 0.02, PCT), ("l_pack", "Packaging, share of sales", 0.05, PCT),
    ("l_sal", "People, share of sales", 0.25, PCT), ("l_rent", "Rent, share of sales", 0.12, PCT),
    ("l_pow", "Power and gas, share of sales", 0.07, PCT), ("l_canc", "Cancelled orders, share of sales", 0.02, PCT),
    ("l_pay", "Payout short of what it should be", 0.02, PCT)]
S = {k: f"Settings!$C${5 + n}" for n, (k, *_) in enumerate(SET)}
S.update({k: f"Settings!$C${17 + n}" for n, (k, *_) in enumerate(LIMIT)})
WATCH_ROW, MAP_ROW, PACK_ROW = 31, 5, 23       # Settings: C31:C35, F5:G19, F23:F34
MAP = "Settings!$F$5:$G$19"

# ---------- the monthly costs most kitchens have: key, group, label, repeats when blank, note ----------
EXPENSES = [
    ("salary", "People", "Salaries, with your own", True, "Your own salary too, even if you do not take it"),
    ("staff", "People", "Staff food, room, PF and bonus", True, ""), ("contract", "People", "Contract staff: housekeeping, security", True, ""),
    ("rent", "Rent", "Rent, all places", True, "Every rent you pay: kitchen, store, staff room"), ("upkeep", "Rent", "Building maintenance", True, ""),
    ("power", "Power and gas", "Electricity", True, ""), ("gas", "Power and gas", "Gas and charcoal", True, ""),
    ("water", "Power and gas", "Water and generator fuel", True, ""),
    ("repairs", "Everything else", "Repairs", False, ""), ("clean", "Everything else", "Cleaning and pest control", True, ""),
    ("promo", "Everything else", "Marketing outside the apps", False, "App ads go above"), ("transport", "Everything else", "Transport and own riders", True, ""),
    ("bank", "Everything else", "Card, UPI and bank charges", True, ""), ("soft", "Everything else", "Software, internet and phone", True, "Billing software too"),
    ("office", "Everything else", "Accountant, office and printing", True, ""), ("licence", "Everything else", "Licences and insurance", False, "FSSAI, trade licence, fire"),
    ("misc", "Everything else", "Anything else", False, "")]
COST_GROUPS = [("People", "e_sal"), ("Rent", "e_rent"), ("Power and gas", "e_pow"), ("Everything else", "e_misc")]
ER, _n = {}, 6                                  # rows on the Expenses tab
for _g, _k in COST_GROUPS:
    ER[_k], _n = _n, _n + 1
    for _e in EXPENSES:
        if _e[1] == _g:
            ER[_e[0]], _n = _n, _n + 1
ER["total"], ER["interest"], ER["after"] = _n, _n + 1, _n + 2

# ---------- monthly input: row, key, label, note ----------
INPUT = [
    (6, None, "What the apps charged (from their statements)", ""),
    (7, "z_fee", "Zomato: commission and all charges", "With GST on the charges. Not discounts, ads or groceries"),
    (8, "z_ads", "Zomato: ads", ""),
    (9, "s_fee", "Swiggy: commission and all charges", "petpooja sheet FILE --swiggy annexure.csv fills this"),
    (10, "s_ads", "Swiggy: ads", "")]
_n = 12
for _g, _ in COST_GROUPS:
    INPUT.append((_n, None, _g + (" (blank = same as last month, 0 = stopped)" if _n == 12 else ""), ""))
    for _k, _eg, _t, _rep, _note in EXPENSES:
        if _eg == _g:
            _n += 1
            INPUT.append((_n, _k, _t, ". ".join(x for x in (_note, "" if _rep else "Blank counts as zero") if x)))
    _n += 1
for _row in (
        (None, "Only if you have it", ""),
        ("income", "Catering or other income not billed in Petpooja", "Before GST"),
        ("pack", "Packaging, if it is not in Petpooja stock", ""),
        ("food", "Food cost from your accountant", "Used instead of everything below and of the recipes"),
        ("open", "Stock value on the first", "Fill all three, or none"), ("buy", "Food bought in the month", ""),
        ("close", "Stock value on the last day", ""),
        ("interest", "Loan interest", "Kept out of PROFIT. Shown at the bottom of Expenses. Not the full EMI"),
        (None, "Payout check", ""),
        ("z_groc", "Zomato: grocery bills cut from the payout", "Hyperpure. This is food, not commission"),
        ("s_groc", "Swiggy: grocery bills cut from the payout", "Assure"),
        ("z_bank", "Zomato: money received in the bank", ""), ("s_bank", "Swiggy: money received in the bank", "")):
    INPUT.append((_n, *_row))
    _n += 1
LAST_INPUT = _n - 1
IN = {k: r for r, k, *_ in INPUT if k}
MONTHS = [L(c) for c in range(3, 15)]            # C..N on both monthly tabs


def font(**k):
    return Font(name="Arial", **{"size": 10, **k})


def fill(c):
    return PatternFill("solid", start_color=c)


def put(ws, ref, v, fmt=None, bold=False, color=None, bg=None, size=10, align=None, wrap=False, unlock=False, italic=False):
    c = ws[ref]
    c.value, c.font = v, font(bold=bold, color=color or "222222", size=size, italic=italic)
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = fill(bg)
    if align or wrap:
        c.alignment = Alignment(horizontal=align, vertical="center" if not wrap else "top", wrap_text=wrap)
    if unlock:
        c.protection = Protection(locked=False)
        c.fill = fill(PALE)
        c.border = Border(*[Side(style="thin", color="E5C65A")] * 4)
        c.font = font(color="1F4FBF")
    return c


def page(wb, name, title, sub, widths, color=INK, last="N"):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = color
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    for c in range(1, 60):
        if ws.cell(1, c).column_letter == last:
            break
    for x in range(1, c + 1):
        ws.cell(1, x).fill = ws.cell(2, x).fill = fill(INK)
    put(ws, "B1", title, bold=True, color="FFFFFF", bg=INK, size=16)
    put(ws, "B2", sub, color="D6DAE5", bg=INK)
    ws.row_dimensions[1].height, ws.row_dimensions[2].height = 30, 20
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def head(ws, row, cells, start=2):
    for n, t in enumerate(cells):
        put(ws, f"{L(start + n)}{row}", t, bold=True, color="FFFFFF", bg="33415C", align="center" if n else "left", wrap=True)
    ws.row_dimensions[row].height = 32


def rule(ws, area, formula, color=None, bg=None, bold=False):
    ws.conditional_formatting.add(area, FormulaRule(
        formula=[formula], font=Font(color=color, bold=bold) if color else None, fill=PatternFill(bgColor=bg, fill_type="solid") if bg else None))


def lakhs(ws, area):
    """Indian commas for big minus figures; a cell format has room for only two conditions."""
    first = area.split(":")[0]
    ws.conditional_formatting.add(area, Rule(type="expression", formula=[f"AND(ISNUMBER({first}),{first}<=-100000)"], dxf=DifferentialStyle(
        numFmt=NumberFormat(numFmtId=190, formatCode=r"##\,##\,##0"), font=Font(color=RED))))
    rule(ws, area, f"AND(ISNUMBER({first}),{first}<0)", RED)


# ---------- helper formulas on the data tabs ----------

SEL, SHOW = "Dashboard!$C$4", "'Menu ranking'!$C$4"


def helpers(ws, r):
    if ws.title == "Data_Days":
        ws[f"H{r}"] = (f'=IF(B{r}="","",IFERROR(VLOOKUP(B{r},{MAP},2,FALSE),IF(ISNUMBER(SEARCH("zomato",B{r})),"Zomato",'
                       f'IF(ISNUMBER(SEARCH("swiggy",B{r})),"Swiggy","Tables & counter"))))')
    if ws.title == "Data_Items":
        m = "'Menu ranking'!"
        ws[f"G{r}"] = f'=IF(AND(SUM(D{r})>0,SUM(F{r})>0),(E{r}-F{r})/D{r},"")'
        ws[f"H{r}"] = (f'=IF(OR(A{r}="",A{r}<>{SEL}),"",IF(SUM(F{r})<=0,"ADD RECIPE",IF(F{r}>=E{r},"CHECK RECIPE",IF(D{r}>={m}$H$4,'
                       f'IF(G{r}>={m}$H$5,"PROTECT","FIX"),IF(G{r}>={m}$H$5,"PUSH","REMOVE")))))')
        ws[f"I{r}"] = f'=IF(H{r}="","",IF(OR({SHOW}="ALL",{SHOW}=H{r}),E{r}+ROW()/1000000,""))'
    if ws.title == "Data_Stock":
        ws[f"N{r}"] = f'=IF(A{r}="","",(I{r}+J{r}+K{r}-L{r})*E{r})'
        ws[f"O{r}"] = f'=IF(OR(A{r}="",A{r}<>{SEL}),"",IF(N{r}>0,N{r}+ROW()/1000000,""))'


FORMATS = {"Data_Days": {"A": "dd mmm yyyy"}, "Data_Items": {"A": MON, "G": "#,##0"}, "Data_Stock": {"A": MON, "N": "#,##0"},
           "Data_Periods": {"B": "dd mmm yyyy", "C": "dd mmm yyyy"}, "Data_Hours": {"A": MON}, "Data_Watch": {"A": "dd mmm yyyy"},
           "Data_Cash": {"A": "dd mmm yyyy"}}


def write_rows(ws, rows, spare=0):
    """Replace a data tab. Helper columns are formulas, so they are written with each row."""
    width = len(HEADS[ws.title]) - {"Data_Days": 1, "Data_Items": 3, "Data_Stock": 2}.get(ws.title, 0)
    if len(rows) + 1 > ROWS[ws.title]:
        raise click.ClickException(f"{ws.title} is full ({len(rows)} rows). Start a new file for the new year.")
    old = ws.max_row
    if old > 1:
        ws.delete_rows(2, old - 1)
    for n in range(max(len(rows), spare)):
        r = n + 2
        for c, v in enumerate(rows[n] if n < len(rows) else [], 1):
            ws.cell(r, c).value = v
        for col, f in FORMATS[ws.title].items():
            ws[f"{col}{r}"].number_format = f
        helpers(ws, r)
        for c in range(1, width + 1):
            ws.cell(r, c).protection = Protection(locked=False)


def read_rows(ws):
    width = len(HEADS[ws.title]) - {"Data_Days": 1, "Data_Items": 3, "Data_Stock": 2}.get(ws.title, 0)
    out = []
    for r in ws.iter_rows(min_row=2, max_col=width, values_only=True):
        if r[0] is not None and r[0] != "":
            out.append([x.date() if isinstance(x, dt.datetime) else x for x in r])
    return out


# ---------- the workbook ----------

def new_book(first, name="My restaurant", kind="Restaurant"):
    wb = Workbook()
    wb.remove(wb.active)
    start_tab(wb)
    dashboard(wb)
    actions(wb)
    daily(wb)
    weekly(wb)
    monthly(wb)
    expenses(wb)
    menu(wb)
    stock_tab(wb)
    count_tab(wb)
    payout(wb)
    inputs(wb)
    settings(wb, first, name, kind)
    for n, h in HEADS.items():
        ws = wb.create_sheet(n)
        ws.sheet_properties.tabColor = "9AA3B5"
        ws.freeze_panes = "A2"
        for c, t in enumerate(h, 1):
            put(ws, f"{L(c)}1", t, bold=True, color="FFFFFF", bg="5B6680", wrap=True)
            ws.column_dimensions[L(c)].width = 30 if t in ("Dish", "Material", "Channel") else 15
        write_rows(ws, [], spare={"Data_Days": 1500, "Data_Items": 600, "Data_Stock": 300}.get(n, 0))
    for ws in wb:
        ws.protection.sheet = True          # no password: it only stops a formula being typed over by accident
        ws.protection.formatColumns = ws.protection.formatRows = ws.protection.autoFilter = ws.protection.sort = False
        if ws.title.startswith("Data_"):
            ws.protection.sheet = False
    wb.calculation.fullCalcOnLoad = True
    charts(wb)
    return wb


def start_tab(wb):
    ws = page(wb, "Start here", "Restaurant Control Kit", "One workbook for a restaurant or a cloud kitchen: sales, food, wastage, payouts, profit",
              {"A": 2, "B": 30, "C": 92}, GOLD, "C")
    rows = [("Last filled from Petpooja", None), ("Sales check", None), ("", ""),
            ("1. Fill it", "Double-click Update (Mac: Update.command, Windows: Update.bat). Close this file first."),
            ("2. Type what Petpooja can't know", "Monthly input, yellow cells only: app charges, ads and 17 common costs, from salaries to licences. Skip what you don't have. A regular cost left blank repeats last month's."),
            ("3. Pick the month", "Dashboard, cell C4. Every other tab follows it."),
            ("4. Read the Actions tab", "Red = over your limit. Write one name next to each red line."), ("", ""),
            ("Every night, 10 minutes", "Daily (today against your daily number) and Nightly count (five ingredients)."),
            ("Every Monday, 30 minutes", "Weekly, Menu ranking, Store room."),
            ("By the 7th", "Monthly input, Monthly profit, Payout check, Actions."), ("", ""),
            ("Yellow cells", "The only cells you type in. Everything else is a formula or comes from Petpooja."),
            ("Sales", "Before GST and after discounts, everywhere in this file."),
            ("Estimates", "Until you type the real app charges, the file uses the shares in Settings and says so. The notes line under Monthly profit lists what is estimated."),
            ("Daily number", "What you must bill a day in Petpooja to break even. Catering and other income you type is taken off it first."),
            ("Food gap", "What left the store room minus what the recipes say. It needs a stock count. No count, or a count that looks wrong, and the file says so instead of guessing."),
            ("Another billing software?", "Paste your sales into Data_Days (Date, Channel, Orders, Menu value, Discount, Net sales, Charges). Prompt 1 in the kit turns any export into that shape."),
            ("Unofficial", "Petpooja did not make this and does not support it. Read your terms before connecting any tool to your account. The limits are starting points: change them in Settings.")]
    for n, (a, b) in enumerate(rows, 4):
        put(ws, f"B{n}", a, bold=True, wrap=True)
        put(ws, f"C{n}", b, wrap=True)
        if b and len(b) > 95:
            ws.row_dimensions[n].height = 28
    ws["C4"] = "Not yet"
    ws["C5"] = "Not yet"


def pl(row, m):
    return f"'Monthly profit'!{m}${row}"


def at(row):
    """The chosen month's figure on the Monthly profit tab."""
    return f"INDEX('Monthly profit'!$C${row}:$N${row},1,Dashboard!$Q$4)"


P = {k: n for n, k in enumerate(
    "days orders menu disc counter zomato swiggy other extra income sales fee ads reached recipe gap pack left salary rent power misc fixed "
    "profit profit_pct paper".split(), 6)}
P.update({k: n for n, k in enumerate("daily avg over contrib food_pct fee_pct ads_pct disc_pct sal_pct rent_pct pow_pct pack_pct canc_pct cover noise "
                                     "source notes".split(), 34)})
P.update({k: n for n, k in enumerate("dim e_sal e_rent e_pow e_misc r_zfee r_zads r_sfee r_sads known covered dishes netmiss used counted estfood "
                                     "full reliable z_extra s_extra".split(), 54)})


def monthly(wb):
    ws = page(wb, "Monthly profit", "Monthly profit", "Fills itself. Sales before GST, after discounts. Rupees", {"A": 2, "B": 44, **{m: 13 for m in MONTHS}, "O": 14}, GREEN, "O")
    head(ws, 5, ["", *[""] * 12, "Total"])
    for m in MONTHS:
        put(ws, f"{m}5", f"='Monthly input'!{m}5", MON, True, "FFFFFF", "33415C", align="center")
    ws.freeze_panes = "C6"
    label = {
        "days": "Days in this file", "orders": "Orders", "menu": "Menu value", "disc": "Discounts you gave", "counter": "Tables and counter",
        "zomato": "Zomato", "swiggy": "Swiggy", "other": "Other delivery", "extra": "Packing and other charges billed", "income": "Catering and other income",
        "sales": "SALES", "fee": "App commission and charges", "ads": "App ads", "reached": "WHAT REACHED YOU", "recipe": "Food, as the recipes say",
        "gap": "Food gap and wastage", "pack": "Packaging", "left": "LEFT AFTER APPS AND FOOD", "salary": "People", "rent": "Rent and maintenance",
        "power": "Power and gas", "misc": "Everything else", "fixed": "Monthly costs", "profit": "PROFIT", "profit_pct": "Profit, share of sales",
        "paper": "Profit on paper, before the food gap", "daily": "YOUR DAILY NUMBER (sales a day to break even)", "avg": "Average sale a day, without catering",
        "over": "Above or below it", "contrib": "Kept from every ₹100, before monthly costs", "food_pct": "All food", "fee_pct": "Commission and charges, of app sales",
        "ads_pct": "Ads, of app sales", "disc_pct": "Discounts, of menu value", "sal_pct": "People", "rent_pct": "Rent", "pow_pct": "Power and gas",
        "pack_pct": "Packaging", "canc_pct": "Cancelled orders", "cover": "Sales covered by a recipe", "noise": "Count differences, share of food used",
        "source": "Where the food cost comes from", "notes": "Estimated or missing", "dim": "Days in the month", "e_sal": "People, full month",
        "e_rent": "Rent, full month", "e_pow": "Power, full month", "e_misc": "Other, full month", "r_zfee": "Zomato charges rate", "r_zads": "Zomato ads rate",
        "r_sfee": "Swiggy charges rate", "r_sads": "Swiggy ads rate", "known": "Recipe cost, usable", "covered": "Sales with a usable recipe",
        "dishes": "Sales of all dishes", "netmiss": "Missing less extra, plus wasted", "used": "Used by recipes", "counted": "Materials counted",
        "estfood": "Food for all dishes", "full": "Monthly costs, full month", "reliable": "Food method (1 accountant, 2 stock value, 3 recipes + count, 4 recipes only)",
        "z_extra": "Zomato packing charges", "s_extra": "Swiggy packing charges"}
    D = "Data_Days"
    for i, m in enumerate(MONTHS):
        prev = MONTHS[i - 1] if i else None
        c = lambda k, m=m: f"{m}${P[k]}"  # noqa: E731
        x = lambda k, m=m: f"'Monthly input'!{m}${IN[k]}"  # noqa: E731
        mon = f"{m}$5"
        inside = f'{rng(D, "A")},">="&{mon},{rng(D, "A")},"<"&EDATE({mon},1)'
        days = lambda col, extra="": f"SUMIFS({rng(D, col)},{inside}{extra})"  # noqa: E731
        grp = lambda g, col="F": days(col, f',{rng(D, "H")},"{g}"')  # noqa: E731
        per = lambda col: f'SUMIFS({rng("Data_Periods", col)},{rng("Data_Periods", "A")},"M",{rng("Data_Periods", "B")},{mon})'  # noqa: E731
        cost = lambda me, m=m: f"Expenses!{m}${ER[me]}"  # noqa: E731
        rate = lambda k, net, me, s: f'IF(AND({x(k)}<>"",SUM({c(net)})>0),{x(k)}/{c(net)},{prev + "$" + str(P[me]) if prev else S[s]})'  # noqa: E731
        share = f"{c('days')}/{c('dim')}"
        app = f"({c('zomato')}+{c('swiggy')})"
        typed = f"'Monthly input'!{m}{IN['salary']}:{m}{IN['misc']}"
        f = {
            "days": f'IF(COUNTIFS({inside})=0,0,MIN(EDATE({mon},1)-1,MAX({rng(D, "A")}))-MAX({mon},MIN({rng(D, "A")}))+1)',
            "orders": days("C"), "menu": days("D"), "disc": days("E"), "counter": grp(GROUPS[0]), "zomato": grp("Zomato"), "swiggy": grp("Swiggy"),
            "other": grp(GROUPS[3]), "extra": days("G"), "income": f"SUM({x('income')})", "sales": f"SUM({m}{P['counter']}:{m}{P['income']})",
            "fee": f"IF({x('z_fee')}<>\"\",{x('z_fee')},{c('zomato')}*{c('r_zfee')})+IF({x('s_fee')}<>\"\",{x('s_fee')},{c('swiggy')}*{c('r_sfee')})+{c('other')}*{S['other']}",
            "ads": f"IF({x('z_ads')}<>\"\",{x('z_ads')},{c('zomato')}*{c('r_zads')})+IF({x('s_ads')}<>\"\",{x('s_ads')},{c('swiggy')}*{c('r_sads')})",
            "reached": f"{c('sales')}-{c('fee')}-{c('ads')}",
            # With only an accountant's figure and few recipes, the recipe line cannot be told apart, so all of it sits here.
            "recipe": f"IF(AND({c('reliable')}<=2,{c('cover')}<{S['cover']}),IF({c('reliable')}=1,{x('food')},{x('open')}+{x('buy')}-{x('close')}),{c('estfood')})",
            "gap": f"IF({c('reliable')}=1,{x('food')},IF({c('reliable')}=2,{x('open')}+{x('buy')}-{x('close')},IF({c('reliable')}=3,{c('estfood')}+{c('netmiss')},{c('estfood')}+{per('H')})))-{c('recipe')}",
            "pack": f"IF({x('pack')}<>\"\",{x('pack')},{per('G')})",
            "left": f"{c('reached')}-{c('recipe')}-{c('gap')}-{c('pack')}",
            "salary": f"{c('e_sal')}*{share}", "rent": f"{c('e_rent')}*{share}", "power": f"{c('e_pow')}*{share}", "misc": f"{c('e_misc')}*{share}",
            "fixed": f"SUM({m}{P['salary']}:{m}{P['misc']})", "profit": f"{c('left')}-{c('fixed')}", "profit_pct": f"IFERROR({c('profit')}/{c('sales')},0)",
            "paper": f"{c('profit')}+{c('gap')}",
            "daily": f'IF({c("contrib")}<=0,"No sale is enough",MAX(0,{c("full")}/{c("contrib")}/{c("dim")}-{c("income")}/{c("days")}))',
            "avg": f"({c('sales')}-{c('income')})/{c('days')}",
            "over": f'IF(ISNUMBER({c("daily")}),{c("avg")}-{c("daily")},"")', "contrib": f"IFERROR({c('left')}/{c('sales')},0)",
            "food_pct": f"IFERROR(({c('recipe')}+{c('gap')})/{c('sales')},0)", "fee_pct": f"IFERROR(({c('fee')}-{c('other')}*{S['other']})/{app},0)",
            "ads_pct": f"IFERROR({c('ads')}/{app},0)", "disc_pct": f"IFERROR({c('disc')}/{c('menu')},0)",
            **{k: f"IFERROR({c(v)}/{c('sales')},0)" for k, v in (("sal_pct", "salary"), ("rent_pct", "rent"), ("pow_pct", "power"), ("pack_pct", "pack"))},
            "canc_pct": f"IFERROR({per('N')}/{c('sales')},0)", "cover": f"IFERROR({c('covered')}/{c('dishes')},0)",
            "noise": f"IFERROR(({per('I')}+{per('J')})/{c('used')},0)",
            "source": f'CHOOSE({c("reliable")},"Accountant","Stock value","Recipes + count","Recipes only")',
            "notes": (f'IF(COUNT({x("z_fee")},{x("z_ads")},{x("s_fee")},{x("s_ads")})<2*(({c("zomato")}>0)+({c("swiggy")}>0)),"App costs estimated. ","")'
                      f'&IF({c("e_sal")}*{c("e_rent")}=0,"Salaries or rent missing. ",IF(COUNT({typed})=0,"Monthly costs copied from last month. ",""))&IF({c("pack")}=0,"No packaging cost. ","")'
                      f'&IF({c("reliable")}=4,IF({c("noise")}>{S["noise"]},"Stock counts look wrong, gap left out. ","No stock count, gap unknown. "),"")'
                      f'&IF(AND({c("reliable")}>=3,{c("cover")}<{S["cover"]}),"Few recipes, food cost is a guess. ","")'
                      + (f'&IF(AND({x("income")}="",SUM(\'Monthly input\'!{prev}{IN["income"]})>0),"Catering and other income not typed yet. ","")' if prev else "")
                      + f'&IF({c("days")}<{c("dim")},"Part of a month. ","")'),
            "dim": f"EDATE({mon},1)-{mon}", **{k: cost(k) for _, k in COST_GROUPS},
            "r_zfee": rate("z_fee", "zomato", "r_zfee", "comm"), "r_zads": rate("z_ads", "zomato", "r_zads", "ads"),
            "r_sfee": rate("s_fee", "swiggy", "r_sfee", "comm"), "r_sads": rate("s_ads", "swiggy", "r_sads", "ads"),
            "known": f"MAX(0,{per('D')}-{per('G')})", "covered": per("E"), "dishes": per("F"),
            "netmiss": f"{per('H')}+{per('I')}-{per('J')}", "used": per("K"), "counted": per("M"),
            "estfood": (f"{c('known')}+IF({c('dishes')}>0,MAX(0,{c('dishes')}-{c('covered')}),{c('sales')})"
                        f"*IF({S['nofood']}<>\"\",{S['nofood']},IFERROR({c('known')}/{c('covered')},0))"),
            "full": f"SUM({m}{P['e_sal']}:{m}{P['e_misc']})",
            "reliable": (f'IF({x("food")}<>"",1,IF(COUNT({m}${P["days"]},{x("open")},{x("buy")},{x("close")})=4,2,'
                         f'IF(AND({c("counted")}>0,{c("noise")}<={S["noise"]}),3,4)))'),
            "z_extra": grp("Zomato", "G"), "s_extra": grp("Swiggy", "G")}
        always = {"days", "dim", "e_sal", "e_rent", "e_pow", "e_misc", "r_zfee", "r_zads", "r_sfee", "r_sads"}
        for k, v in f.items():
            put(ws, f"{m}{P[k]}", "=" + v if k in always else f'=IF({c("days")}=0,"",{v})', align="right")
    big = {"sales", "reached", "left", "profit", "daily"}
    pct = {k for k in P if k.endswith("_pct") or k in ("contrib", "cover", "noise") or k.startswith("r_")}
    for k, r in P.items():
        bg = {"profit": GOLD, "daily": GOLD}.get(k, "E6EAF3" if k in big else None)
        put(ws, f"B{r}", label[k], bold=k in big, bg=bg)
        for m in MONTHS + ["O"]:
            c = ws[f"{m}{r}"]
            c.number_format = PCT if k in pct else "0" if k in ("reliable", "days", "dim", "counted") else INR
            c.font = font(bold=k in big, size=10 if k not in ("notes", "source") else 8)
            if bg:
                c.fill = fill(bg)
            if k in ("notes", "source"):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if k in ("days orders menu disc counter zomato swiggy other extra income sales fee ads reached recipe gap pack left salary rent power misc fixed profit paper".split()):
            put(ws, f"O{r}", f"=SUM(C{r}:N{r})", INR, k in big, bg=bg, align="right")
    put(ws, f"O{P['profit_pct']}", f"=IFERROR(O{P['profit']}/O{P['sales']},0)", PCT, align="right")
    ws.row_dimensions[P["notes"]].height = 96
    put(ws, "B33", "Daily number and shares of sales", bold=True, color="FFFFFF", bg="33415C")
    put(ws, "B53", "Workings (nothing to fill here)", bold=True, color="FFFFFF", bg="33415C")
    lakhs(ws, f"C{P['days']}:O{P['paper']}")
    lakhs(ws, f"C{P['daily']}:O{P['over']}")
    for k, lim in (("food_pct", "l_food"), ("fee_pct", "l_apps"), ("ads_pct", "l_ads"), ("disc_pct", "l_disc"), ("sal_pct", "l_sal"), ("rent_pct", "l_rent"),
                   ("pow_pct", "l_pow"), ("pack_pct", "l_pack"), ("canc_pct", "l_canc")):
        rule(ws, f"C{P[k]}:N{P[k]}", f"AND(ISNUMBER(C{P[k]}),C{P[k]}>{S[lim]}+0.00001)", "FFFFFF", RED, True)
    rule(ws, f"B{P['counter']}:O{P['counter']}", f'{S["type"]}="Cloud kitchen"', "BBBBBB")


def expenses(wb):
    """Every monthly cost, line by line, with last month's figure carried where a line was left blank."""
    ws = page(wb, "Expenses", "Expenses", "Every monthly cost, line by line. Grey = copied from the month before. Type them in Monthly input",
              {"A": 2, "B": 42, **{m: 12 for m in MONTHS}, "O": 13, "P": 3, "Q": 14, "R": 11, "S": 14, "T": 13}, INK, "T")
    put(ws, "Q4", f'=TEXT({SEL},"mmmm yyyy")', bold=True)
    head(ws, 5, ["Full month, rupees", *[""] * 12, "Total"])
    head(ws, 5, ["This month", "Of ₹100", "Last month", "Change"], 17)
    ws.freeze_panes = "C6"
    for m in MONTHS:
        put(ws, f"{m}5", f"='Monthly input'!{m}5", MON, True, "FFFFFF", "33415C", align="center")
    rows = []
    for g, k in COST_GROUPS:
        lines = [e for e in EXPENSES if e[1] == g]
        rows.append((ER[k], g, True, lambda m, i, k=k, n=len(lines): f"=SUM({m}{ER[k] + 1}:{m}{ER[k] + n})"))
        for key, _, text_, rep, _ in lines:
            rows.append((ER[key], "   " + text_, False, lambda m, i, key=key, rep=rep: "=IF('Monthly input'!{0}{1}<>\"\",'Monthly input'!{0}{1},{2})".format(
                m, IN[key], f"{MONTHS[i - 1]}{ER[key]}" if i and rep else 0)))
    rows.append((ER["total"], "ALL MONTHLY COSTS", True, lambda m, i: "=" + "+".join(f"{m}{ER[k]}" for _, k in COST_GROUPS)))
    rows.append((ER["interest"], "Loan interest, not in PROFIT", False, lambda m, i: "=IF('Monthly input'!{0}{1}<>\"\",'Monthly input'!{0}{1},{2})".format(
        m, IN["interest"], f"{MONTHS[i - 1]}{ER['interest']}" if i else 0)))
    rows.append((ER["after"], "PROFIT AFTER LOAN INTEREST", True, lambda m, i: f'=IF(SUM({pl(P["days"], m)})=0,"",{pl(P["profit"], m)}-{m}{ER["interest"]}*{pl(P["days"], m)}/{pl(P["dim"], m)})'))
    for n, text_, big, f in rows:
        bg = GOLD if n == ER["after"] else "E6EAF3" if big else None
        put(ws, f"B{n}", text_, bold=big, bg=bg)
        for i, m in enumerate(MONTHS):
            put(ws, f"{m}{n}", f(m, i), INR, big, bg=bg, align="right")
        # months without sales are left out of the total: their figures are only last month's, carried on
        put(ws, f"O{n}", f"=SUMIFS(C{n}:N{n},'Monthly profit'!C{P['days']}:N{P['days']},\">0\")", INR, True, bg=bg, align="right")
        put(ws, f"Q{n}", f"=INDEX(C{n}:N{n},1,Dashboard!$Q$4)", INR, big, bg=bg, align="right")
        put(ws, f"R{n}", f'=IFERROR(Q{n}/{at(P["sales"])}*{at(P["days"])}/{at(P["dim"])}*100,"")', "0.0", big, bg=bg, align="right")
        put(ws, f"S{n}", f'=IF(Dashboard!$Q$4=1,"",INDEX(C{n}:N{n},1,Dashboard!$Q$4-1))', INR, big, bg=bg, align="right")
        put(ws, f"T{n}", f'=IF(OR(S{n}="",Q{n}=""),"",Q{n}-S{n})', INR, big, bg=bg, align="right")
    for key, *_ in EXPENSES:
        rule(ws, f"C{ER[key]}:N{ER[key]}", f"'Monthly input'!C{IN[key]}=\"\"", "B5BAC6")
    lakhs(ws, f"C6:O{ER['after']}")
    lakhs(ws, f"Q6:T{ER['after']}")
    ws.conditional_formatting.add(f"R6:R{ER['total'] - 1}", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB4E0"))


def inputs(wb):
    ws = page(wb, "Monthly input", "Monthly input", "The only monthly typing: what Petpooja can't know. Yellow cells only. Blank is allowed",
              {"A": 2, "B": 52, **{m: 13 for m in MONTHS}, "O": 60}, GOLD, "O")
    head(ws, 5, ["Rupees for the full month", *[""] * 12, "Note"])
    for i, m in enumerate(MONTHS):
        put(ws, f"{m}5", f"={S['first']}" if not i else f"=EDATE({MONTHS[i - 1]}5,1)", MON, True, "FFFFFF", "33415C", align="center")
    ws.freeze_panes = "C6"
    for r, k, text_, note in INPUT:
        put(ws, f"B{r}", text_, bold=not k, bg=None if k else "E6EAF3")
        put(ws, f"O{r}", note, color="777777", italic=True)
        for m in MONTHS if k else ():
            put(ws, f"{m}{r}", None, INR, unlock=True)
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, showErrorMessage=True,
                        errorTitle="Rupees only", error="Type a plain number, without ₹ or a minus sign.")
    ws.add_data_validation(dv)
    dv.add(f"C7:N{LAST_INPUT}")
    put(ws, f"B{LAST_INPUT + 2}", "Still estimated or missing", bold=True)
    ws.row_dimensions[LAST_INPUT + 2].height = 96
    for m in MONTHS:
        put(ws, f"{m}{LAST_INPUT + 2}", f"={pl(P['notes'], m)}", size=8, wrap=True, color=RED)


def settings(wb, first, name, kind):
    ws = page(wb, "Settings", "Settings", "Set once. Limits are starting points: change them to suit your kitchen", {"A": 2, "B": 58, "C": 18, "D": 66, "E": 3, "F": 36, "G": 20}, GOLD, "G")
    head(ws, 4, ["Your restaurant", "Value", "Note"])
    for n, (k, text_, v, fmt, note) in enumerate(SET):
        put(ws, f"B{5 + n}", text_)
        put(ws, f"C{5 + n}", {"first": first, "name": name, "type": kind}.get(k, v), fmt, unlock=True)
        put(ws, f"D{5 + n}", note, color="777777", italic=True)
    head(ws, 16, ["Limits: a figure turns red above this", "Limit", ""])
    for n, (k, text_, v, fmt) in enumerate(LIMIT):
        put(ws, f"B{17 + n}", text_)
        put(ws, f"C{17 + n}", v, fmt, unlock=True)
    head(ws, WATCH_ROW - 1, ["Five ingredients to count every night", "Name in Petpooja", "Blank = the five that cost you most, picked at the first update"])
    for n in range(5):
        put(ws, f"B{WATCH_ROW + n}", f"Ingredient {n + 1}")
        put(ws, f"C{WATCH_ROW + n}", None, unlock=True)
    head(ws, MAP_ROW - 1, ["Channel, exactly as in Petpooja", "Counts as"], 6)
    for n in range(15):
        put(ws, f"F{MAP_ROW + n}", None, unlock=True)
        put(ws, f"G{MAP_ROW + n}", None, unlock=True)
    dv = DataValidation(type="list", formula1='"' + ",".join(GROUPS) + '"', allow_blank=True)
    dk = DataValidation(type="list", formula1='"Restaurant,Cloud kitchen"')
    ws.add_data_validation(dv)
    ws.add_data_validation(dk)
    dv.add("G5:G19")
    dk.add(S["type"].split("!")[1].replace("$", ""))
    head(ws, PACK_ROW - 1, ["Stock categories that are packaging", ""], 6)
    for n in range(12):
        put(ws, f"F{PACK_ROW + n}", PACKING[n] if n < len(PACKING) else None, unlock=True)


def dashboard(wb):
    """Cards and charts. Every number behind them is on the Details tab."""
    ws = page(wb, "Dashboard", f'={S["name"]}&" · Dashboard"', "Pick a month in the yellow cell. Every tab follows it", {"A": 2, **{L(c): 11.3 for c in range(2, 18)}}, GOLD, "Q")
    put(ws, "B4", "Month", bold=True, size=12)
    put(ws, "C4", None, MON, unlock=True, align="center")
    dv = DataValidation(type="list", formula1="'Monthly input'!$C$5:$N$5", showErrorMessage=True, error="Pick a month from the list.")
    ws.add_data_validation(dv)
    dv.add("C4")
    put(ws, "E4", f'=IF(SUM({at(P["days"])})=0,"No sales in the file for this month",{at(P["days"])}&" days of sales. Food cost comes from: "&{at(P["source"])})', color="777777", italic=True)
    d = lambda c: f"Details!{c}"  # noqa: E731
    over = f'{d("$G$9")}'
    unknown = f'AND(ISNUMBER({at(P["reliable"])}),{at(P["reliable"])}<>2,{at(P["reliable"])}<>3,SUM({d("C12")})<1)'
    cards = [  # first column, title, value, format, line under it
        ("B", "SALES", f"={d('C7')}", INR, f'=IFERROR(IF(Dashboard!$Q$4=1,"",IF({d("C7")}>={d("G14")},"+","-")&TEXT(ABS({d("C7")}/{d("G14")}-1)*100,"0")&"%"&" on last month, per day"),"")'),
        ("E", "REACHED YOU, AFTER APPS", f"={d('C10')}", INR, f'=IFERROR("₹"&TEXT({d("D10")},"0")&" of every ₹100","")'),
        ("H", "PROFIT", f"={d('C18')}", INR, f'=IFERROR(IF({d("D18")}<0,"A loss of ₹","₹")&TEXT(ABS({d("D18")}),"0.0")&" on every ₹100","")'),
        ("K", "DAILY NUMBER", f"={d('G7')}", INR, f'=IF(ISNUMBER({over}),IF({over}>=0,"You beat it by ₹","You miss it by ₹")&TEXT(ABS({over}),"#,##0")&" a day","")'),
        ("N", "FOOD GAP AND WASTAGE", f'=IF({unknown},"Not known",{d("C12")})', INR, f'=IF({unknown},"Needs a usable stock count",IFERROR("₹"&TEXT({d("D12")},"0.0")&" of every ₹100",""))')]
    for col, title, value, fmt, under in cards:
        c0 = ord(col) - 64
        for r in range(6, 10):
            for c in range(c0, c0 + 3 if col != "N" else c0 + 4):
                ws.cell(r, c).fill = fill("F3F5FA")
                if r == 6:
                    ws.cell(r, c).border = Border(top=Side(style="thick", color=GOLD if col == "H" else INK))
        end = L(c0 + 1)
        for r in range(6, 10):          # a white edge keeps the cards apart
            b = ws.cell(r, c0 + (2 if col != "N" else 3))
            b.border = Border(top=b.border.top, right=Side(style="thick", color="FFFFFF"))
        ws.merge_cells(f"{col}7:{end}8")
        put(ws, f"{col}6", title, bold=True, color="5B6680", bg="F3F5FA", size=9)
        value = f"=IFERROR(ROUND({value[1:]},0),{value[1:]})"       # phone previews show stray decimals
        put(ws, f"{col}7", value, fmt, True, INK, "F3F5FA", 22, "left")
        ws[f"{col}7"].alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
        put(ws, f"{col}9", under, color="5B6680", bg="F3F5FA", size=9)
        lakhs(ws, f"{col}7:{col}7")
    rule(ws, "H7", "AND(ISNUMBER(H7),H7>0)", GREEN)
    rule(ws, "B11:Q11", '$B$11<>""', "7A4B00", "FFF1CC")
    put(ws, "B11", f'=IF({at(P["notes"])}="","",'
                   f'"Read with care: "&{at(P["notes"])})', bold=True, size=9)
    put(ws, "B65", "Do these first", bold=True, color="FFFFFF", bg=INK, size=12)
    for c in range(3, 18):
        ws.cell(65, c).fill = fill(INK)
    put(ws, "H65", "Now", bold=True, color="FFFFFF", bg=INK, align="right")
    put(ws, "I65", "Limit", bold=True, color="FFFFFF", bg=INK, align="right")
    put(ws, "K65", "Start here", bold=True, color="FFFFFF", bg=INK)
    for n in range(6):
        r, hit = 66 + n, f"MATCH({n + 1},Actions!$I$6:$I$22,0)"
        pick = lambda c: f"INDEX(Actions!${c}$6:${c}$22,{hit})"  # noqa: E731,B023
        none = '"Nothing is over your limits"' if not n else '""'
        put(ws, f"B{r}", f"=IFERROR({pick('B')},{none})", bold=True)
        put(ws, f"H{r}", f'=IFERROR({pick("C")},"")', PCT, True, RED, align="right")
        put(ws, f"I{r}", f'=IFERROR({pick("D")},"")', PCT, align="right")
        put(ws, f"K{r}", f'=IFERROR({pick("G")},"")', color="555555")
        for c in range(2, 18):
            ws.cell(r, c).border = Border(bottom=Side(style="thin", color=LINE))
    put(ws, "B73", "The numbers behind every chart: Details, Daily, Weekly, Monthly profit, Menu ranking and Store room.", color="777777", italic=True)
    put(ws, "Q4", "=IFERROR(MATCH(C4,'Monthly input'!$C$5:$N$5,0),1)", "0", color="CCCCCC", size=8)
    details(wb)


def details(wb):
    ws = page(wb, "Details", "Details: the numbers behind the Dashboard", f'=TEXT({SEL},"mmmm yyyy")',
              {"A": 2, "B": 36, "C": 16, "D": 13, "E": 3, "F": 30, "G": 15, "H": 13, "I": 3, "J": 34, "K": 14, "L": 12, "M": 12, "N": 3, "O": 16, **{L(c): 13 for c in range(16, 23)}}, INK, "V")
    head(ws, 6, ["This month", "Rupees", "Of ₹100"])
    for n, (k, t) in enumerate((("sales", "Sales"), ("fee", "App commission and charges"), ("ads", "App ads"), ("reached", "What reached you"), ("recipe", "Food, as the recipes say"),
                                ("gap", "Food gap and wastage"), ("pack", "Packaging"), ("salary", "People: salaries and staff"), ("rent", "Rent"), ("power", "Power and gas"), ("misc", "Everything else"), ("profit", "PROFIT")), 7):
        b = k in ("sales", "reached", "profit")
        bg = GOLD if k == "profit" else "E6EAF3" if b else None
        put(ws, f"B{n}", t, bold=b, bg=bg)
        put(ws, f"C{n}", f"={at(P[k])}", INR, b, bg=bg, align="right")
        put(ws, f"D{n}", f'=IFERROR(C{n}/C$7*100,"")', "0.0", b, bg=bg, align="right")
    head(ws, 6, ["The number to beat", "", ""], 6)
    before = lambda k: f"INDEX('Monthly profit'!$C${P[k]}:$N${P[k]},1,Dashboard!$Q$4-1)"  # noqa: E731
    back = f"{before('sales')}/{before('days')}*{at(P['days'])}"
    for n, (t, f, fmt) in enumerate((
            ("Your daily number", f"={at(P['daily'])}", INR), ("Average sale a day", f"={at(P['avg'])}", INR), ("Above or below it", f"={at(P['over'])}", INR),
            ("Profit on paper", f"={at(P['paper'])}", INR), ("Average order", f'=IFERROR(({at(P["sales"])}-{at(P["income"])})/{at(P["orders"])},"")', INR), ("Orders", f"={at(P['orders'])}", INR),
            ("Discounts you gave", f"={at(P['disc'])}", INR), ("Last month at this month's days", f'=IF(Dashboard!$Q$4=1,"",IFERROR({back},""))', INR)), 7):
        put(ws, f"F{n}", t)
        put(ws, f"G{n}", f, fmt, True, align="right")
    head(ws, 6, ["Online only (your cloud kitchen)", "Rupees", "Of ₹100", "An order"], 10)
    online = f"({at(P['zomato'])}+{at(P['swiggy'])}+{at(P['other'])})"
    rows = [("Online sales", f"=IFERROR({online},0)"), ("Commission, charges and ads", f"=IFERROR({at(P['fee'])}+{at(P['ads'])},0)"),
            ("Food, as the recipes say", f"=IFERROR({at(P['recipe'])}*K7/{at(P['sales'])},0)"), ("Packaging", f"=IFERROR({at(P['pack'])}+0,0)"), ("Left, before the food gap", "=K7-K8-K9-K10"),
            ("Food gap and wastage", f"=IFERROR({at(P['gap'])}*K7/{at(P['sales'])},0)"), ("LEFT FOR COSTS AND YOU", "=K11-K12")]
    for n, (t, f) in enumerate(rows, 7):
        b = n in (7, 11, 13)
        put(ws, f"J{n}", t, bold=b, bg=GOLD if n == 13 else None)
        put(ws, f"K{n}", f, INR, b, bg=GOLD if n == 13 else None, align="right")
        put(ws, f"L{n}", f'=IFERROR(K{n}/K$7*100,"")', "0.0", b, bg=GOLD if n == 13 else None, align="right")
        put(ws, f"M{n}", f'=IFERROR(K{n}/SUM(Daily!$P$7:$P$37),"")', "#,##0", b, bg=GOLD if n == 13 else None, align="right")
    put(ws, "J14", "Food is split by sales. All packaging is put on delivery.", color="777777", italic=True, size=8)
    head(ws, 21, ["Where every ₹100 went", "Rupees of ₹100"])
    for n, (t, src) in enumerate((("App charges", "D8"), ("App ads", "D9"), ("Food", "D11"), ("Gap, wastage", "D12"), ("Packaging", "D13"), ("People", "D14"), ("Rent", "D15"),
                                  ("Power, gas", "D16"), ("Other", "D17"), ("PROFIT", "D18")), 22):
        put(ws, f"B{n}", t, bold=t == "PROFIT")
        put(ws, f"C{n}", f"=SUM({src})", "0.0", align="right")
    head(ws, 21, ["Day of the week", "Average sale", "Against best"], 6)
    for n, d in enumerate(("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")):
        r = 22 + n
        put(ws, f"F{r}", d)
        put(ws, f"G{r}", f'=IFERROR(SUMIFS(Daily!$I$7:$I$37,Daily!$C$7:$C$37,F{r})/COUNTIFS(Daily!$C$7:$C$37,F{r},Daily!$I$7:$I$37,">0"),0)', INR, align="right")
        put(ws, f"H{r}", f'=IFERROR(G{r}/MAX(G$22:G$28),0)', "0%", align="right")
    head(ws, 21, ["Hour", "Sales", "Share"], 10)
    for n, h in enumerate(HOURS):
        r = 22 + n
        put(ws, f"J{r}", h)
        put(ws, f"K{r}", f'=SUMIFS({rng("Data_Hours", "C")},{rng("Data_Hours", "A")},{SEL},{rng("Data_Hours", "B")},J{r})', INR, align="right")
        put(ws, f"L{r}", f"=IFERROR(K{r}/SUM(K$22:K${21 + len(HOURS)}),0)", "0%", align="right")
    head(ws, 6, ["Month", *GROUPS, "Profit", "Made", "Lost"], 15)
    for n, m in enumerate(MONTHS):
        r = 7 + n
        put(ws, f"O{r}", f"='Monthly input'!{m}5", "mmm yy")
        for col, k in zip("PQRST", ("counter", "zomato", "swiggy", "other", "profit")):
            put(ws, f"{col}{r}", f"=SUM({pl(P[k], m)})", INR, k == "profit", align="right")
        put(ws, f"U{r}", f"=MAX(T{r},0)", INR, align="right")
        put(ws, f"V{r}", f"=MIN(T{r},0)", INR, align="right")
    head(ws, 21, ["Material", "₹ lost"], 15)
    head(ws, 21, ["Menu ranking", "Dishes", "Sales"], 18)
    for n in range(8):
        r = 22 + n
        put(ws, f"O{r}", f"='Store room'!C{9 + n}")
        put(ws, f"P{r}", f"=SUM('Store room'!L{9 + n})", INR, align="right")
    for n, k in enumerate(("PROTECT", "FIX", "PUSH", "REMOVE", "ADD RECIPE", "CHECK RECIPE")):
        r = 22 + n
        put(ws, f"R{r}", k)
        put(ws, f"S{r}", f'=COUNTIF({rng("Data_Items", "H")},R{r})', "#,##0", align="right")
        put(ws, f"T{r}", f'=SUMIFS({rng("Data_Items", "E")},{rng("Data_Items", "H")},R{r})', INR, align="right")
    for area, colour in (("H22:H28", GOLD), (f"L22:L{21 + len(HOURS)}", GOLD), ("P22:P29", "E57373"), ("C22:C31", "9DB4E0")):
        ws.conditional_formatting.add(area, DataBarRule(start_type="num", start_value=0, end_type="max", color=colour))
    for area in ("C7:C18", "G7:G14", "K7:K13", "T7:V18"):
        lakhs(ws, area)


COLOURS = {"ink": INK, "gold": "F5B301", "red": "E4572E", "green": "2E9E6B", "blue": "4C78C9", "grey": "A9B2C3"}


def charts(wb):
    """Charts are remade on every save, because the library does not keep them faithfully."""
    ws, dy, dt_ = wb["Dashboard"], wb["Daily"], wb["Details"]
    for name in ("Dashboard", "Weekly", "Store room", "Menu ranking", "Expenses"):
        wb[name]._charts = []

    def text_(size, bold=False, colour="444B5C"):
        cp = CharacterProperties(sz=size * 100, b=bold, solidFill=colour, latin=DrawFont(typeface="Arial"))
        return cp

    def rich(size, colour="6B7280"):
        return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=text_(size, colour=colour)), endParaRPr=text_(size, colour=colour))])

    def place(sheet, ch, title, where, w, h, legend=None, fmt="#,##0"):
        ch.title = title
        ch.title.tx.rich.p[0].pPr = ParagraphProperties(algn="l", defRPr=text_(12, True, INK))
        for run in ch.title.tx.rich.p[0].r:
            run.rPr = text_(12, True, INK)
        ch.title.overlay = False
        ch.width, ch.height = w, h
        if legend:
            ch.legend.position = legend
            ch.legend.txPr = rich(9)
        else:
            ch.legend = None
        ch.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill="E3E6EC"))
        if hasattr(ch, "x_axis"):
            ch.x_axis.delete = ch.y_axis.delete = False
            ch.y_axis.number_format, ch.y_axis.majorGridlines = fmt, ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill="ECEEF3")))
            ch.x_axis.txPr = ch.y_axis.txPr = rich(8)
            ch.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
            ch.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="C9CED8"))
            ch.x_axis.tickLblPos = "low"
            ch.y_axis.title = ch.x_axis.title = None
        sheet.add_chart(ch, where)

    def bars(sheet, col, top, bottom, cats, colour, titles=False, kind="col", gap=45, last=None):
        b = BarChart()
        b.type, b.gapWidth = kind, gap
        b.add_data(Reference(sheet, min_col=col, max_col=last or col, min_row=top - titles, max_row=bottom), titles_from_data=titles)
        if sheet.cell(top, cats).number_format == "General":        # words, not dates
            ref = StrRef(f=f"'{sheet.title}'!${L(cats)}${top}:${L(cats)}${bottom}")
            for s in b.series:
                s.cat = AxDataSource(strRef=ref)
        else:
            b.set_categories(Reference(sheet, min_col=cats, min_row=top, max_row=bottom))
        for s, c in zip(b.series, colour if isinstance(colour, list) else [colour]):
            s.graphicalProperties.solidFill, s.graphicalProperties.line.noFill, s.invertIfNegative = c, True, False
        return b

    def labels(b, fmt):
        b.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False, showLegendKey=False, showPercent=False, numFmt=fmt, txPr=rich(8, "333A4A"))

    def paint(b, points):
        for n, c in points.items():
            pt = DataPoint(idx=n, invertIfNegative=False)
            pt.graphicalProperties.solidFill, pt.graphicalProperties.line.noFill = c, True
            b.series[0].dPt.append(pt)
    C = COLOURS
    K = '[>=100000]#,##0,"k";[<=-1000]-#,##0,"k";#,##0'
    # 1. the whole month in one look
    b = bars(dy, 9, 7, 37, 2, C["ink"], True, gap=35)
    ln = LineChart()
    ln.add_data(Reference(dy, min_col=10, min_row=6, max_row=37), titles_from_data=True)
    ln.series[0].graphicalProperties.line.solidFill, ln.series[0].graphicalProperties.line.width, ln.series[0].smooth = C["gold"], 32000, False
    b += ln
    b.x_axis.number_format = "d"
    place(ws, b, "Every day against your daily number", "B13", 21.6, 7.8, "b", K)
    # 2. where every 100 rupees went
    h = bars(dt_, 3, 22, 31, 2, C["blue"], kind="bar", gap=30)
    paint(h, {0: C["red"], 1: C["red"], 2: C["gold"], 3: "B3261E", 9: C["ink"]})
    labels(h, "0.0")
    h.x_axis.scaling.orientation = "maxMin"
    place(ws, h, "Where every ₹100 went", "L13", 13.4, 7.8, fmt="0")
    h.y_axis.delete = True
    # 3-5
    g = bars(dt_, 16, 7, 18, 15, [C["ink"], C["red"], "F39C4A", C["grey"]], True, gap=45, last=19)
    g.grouping, g.overlap = "stacked", 100
    g.x_axis.number_format = "mmm"
    place(ws, g, "Sales by month and channel", "B30", 14.2, 7.6, "b", K)
    pr = bars(dt_, 21, 7, 18, 15, [C["green"], C["red"]], gap=45, last=22)
    pr.grouping, pr.overlap = "stacked", 100
    pr.x_axis.number_format = "mmm"
    place(ws, pr, "Profit by month", "H30", 10.4, 7.6, fmt=K)
    m = bars(dt_, 19, 22, 27, 18, C["blue"], kind="bar", gap=35)
    paint(m, {0: C["green"], 1: C["gold"], 2: C["blue"], 3: C["red"], 4: C["grey"], 5: "B3261E"})
    labels(m, "0")
    m.x_axis.scaling.orientation = "maxMin"
    place(ws, m, "Your menu, dish by dish", "M30", 10.4, 7.6, fmt="0")
    m.y_axis.delete = True
    # 6-8
    w = bars(dt_, 7, 22, 28, 6, C["ink"], gap=40)
    paint(w, {5: C["gold"], 6: C["gold"]})
    place(ws, w, "Average sale by weekday", "B47", 11.4, 7.6, fmt=K)
    hr = bars(dt_, 11, 22, 21 + len(HOURS), 10, C["ink"], gap=20)
    place(ws, hr, "When the money comes, by hour", "G47", 13, 7.6, fmt=K)
    s = bars(dt_, 16, 22, 29, 15, C["red"], kind="bar", gap=35)
    s.x_axis.scaling.orientation = "maxMin"
    place(ws, s, "Food you paid for and never sold", "M47", 10.4, 7.6, fmt=K)
    # one chart on each detail tab that has the room
    ex = wb["Expenses"]
    under = f"{ER['after'] + 2}"
    e1 = BarChart()
    e1.type, e1.gapWidth, e1.grouping, e1.overlap = "col", 45, "stacked", 100
    for (_, k), c in zip(COST_GROUPS, (C["ink"], C["gold"], C["blue"], C["grey"])):
        s = Series(Reference(ex, min_col=3, max_col=14, min_row=ER[k]))
        s.tx = SeriesLabel(strRef=StrRef(f=f"'Expenses'!$B${ER[k]}"))
        s.cat = AxDataSource(numRef=NumRef(f="'Expenses'!$C$5:$N$5"))
        s.graphicalProperties.solidFill, s.graphicalProperties.line.noFill, s.invertIfNegative = c, True, False
        e1.series.append(s)
    e1.x_axis.number_format = "mmm"
    place(ex, e1, "Monthly costs, by month", "B" + under, 20, 8.4, "b", K)
    e2 = bars(ex, 17, 6, ER["total"] - 1, 2, C["blue"], kind="bar", gap=25)
    paint(e2, {ER[k] - 6: C["ink"] for _, k in COST_GROUPS})
    e2.x_axis.scaling.orientation = "maxMin"
    place(ex, e2, "This month, line by line", "J" + under, 21, 12, fmt=K)
    wk = wb["Weekly"]
    v = bars(wk, 5, 6, 18, 2, C["ink"], True)
    v.x_axis.scaling.orientation = "maxMin"
    v.x_axis.number_format = "d mmm"
    place(wk, v, "Sales by week", "B23", 15.5, 7.5, fmt=K)
    q = bars(wk, 16, 6, 18, 2, C["blue"], True)
    q.x_axis.scaling.orientation = "maxMin"
    q.x_axis.number_format = "d mmm"
    place(wk, q, "Profit by week, estimate", "I23", 15.5, 7.5, fmt=K)


def daily(wb):
    ws = page(wb, "Daily", "Daily", f'=TEXT({SEL},"mmmm yyyy")&" · every day against your daily number"',
              {"A": 2, "B": 10, "C": 7, "D": 9, "E": 12, "F": 12, "G": 12, "H": 12, "I": 13, "J": 13, "K": 13, "L": 14, "M": 11, "N": 12, "O": 12, "P": 10}, INK, "P")
    put(ws, "B4", '=IF(COUNT(K7:K37)=0,"",COUNTIF(K7:K37,">=0")&" of "&COUNT(K7:K37)&" days made the daily number")', bold=True)
    head(ws, 6, ["Date", "Day", "Orders", "Tables & counter", "Zomato", "Swiggy", "Other delivery", "Sales", "Daily number", "Over or under", "Month so far, over or under", "Discount share", "Average order", "Cash billed", "Online orders"])
    ws.freeze_panes = "D7"
    D = "Data_Days"
    for n in range(31):
        r = 7 + n
        put(ws, f"B{r}", f"={SEL}" if not n else f'=IF(B{r - 1}="","",IF(MONTH(B{r - 1}+1)=MONTH({SEL}),B{r - 1}+1,""))', DAY)
        got = lambda f: f'=IF(OR(B{r}="",COUNTIFS({rng(D, "A")},B{r})=0),"",{f})'  # noqa: E731,B023
        g = lambda name, col="F": f'SUMIFS({rng(D, col)},{rng(D, "A")},B{r},{rng(D, "H")},"{name}")'  # noqa: E731,B023
        tot = lambda col: f'SUMIFS({rng(D, col)},{rng(D, "A")},B{r})'  # noqa: E731,B023
        put(ws, f"C{r}", f'=IF(B{r}="","",CHOOSE(WEEKDAY(B{r},2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun"))')
        for col, f, fmt in (("D", tot("C"), "#,##0"), ("E", g(GROUPS[0]), INR), ("F", g("Zomato"), INR), ("G", g("Swiggy"), INR), ("H", g(GROUPS[3]), INR),
                            ("I", f'{tot("F")}+{tot("G")}', INR), ("M", f'IFERROR({tot("E")}/{tot("D")},0)', PCT), ("N", f'IFERROR(I{r}/D{r},0)', "#,##0")):
            put(ws, f"{col}{r}", got(f), fmt, col == "I", align="right")
        put(ws, f"J{r}", f'=IF(I{r}="","",IF(ISNUMBER({at(P["daily"])}),{at(P["daily"])},""))', INR, align="right")
        put(ws, f"K{r}", f'=IF(OR(I{r}="",J{r}=""),"",I{r}-J{r})', INR, align="right")
        put(ws, f"L{r}", f'=IF(K{r}="","",SUM(K$7:K{r}))', INR, align="right")
        put(ws, f"O{r}", f'=IF(I{r}="","",SUMIFS({rng("Data_Cash", "B")},{rng("Data_Cash", "A")},B{r}))', INR, align="right")
        put(ws, f"P{r}", f'=IF(I{r}="",0,{tot("C")}-{g(GROUPS[0], "C")})', "#,##0;-#,##0;", align="right")
    rule(ws, "K7:K37", 'AND(ISNUMBER(K7),K7>=0)', GREEN, "E3F4EA")
    lakhs(ws, "K7:L37")
    ws.conditional_formatting.add("I7:I37", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB4E0"))
    rule(ws, "B7:P37", 'OR($C7="Sat",$C7="Sun")', None, "FFF9E8")


def weekly(wb):
    ws = page(wb, "Weekly", "Weekly", "The last 13 weeks, Monday to Sunday, newest first. Profit is an estimate: monthly costs are spread by day",
              {"A": 2, "B": 11, "C": 11, "D": 7, **{L(c): 12.5 for c in range(5, 18)}}, INK, "Q")
    head(ws, 5, ["Monday", "Sunday", "Days", "Sales", "Against the week before", "Orders", "Average order", "Discount share", "Online share", "Sale a day", "Daily number", "App costs", "Food", "Of which wasted or missing", "Profit, estimate", "Share of sales"])
    ws.freeze_panes = "D6"
    D, W = "Data_Days", "Data_Periods"
    for n in range(13):
        r = 6 + n
        put(ws, f"B{r}", (f'=IF(COUNT({rng(D, "A")})=0,"",MAX({rng(D, "A")})-WEEKDAY(MAX({rng(D, "A")}),2)+1)' if not n
                          else f'=IF(B{r - 1}="","",IF(B{r - 1}<=MIN({rng(D, "A")}),"",B{r - 1}-7))'), DAY)
        put(ws, f"C{r}", f'=IF(B{r}="","",B{r}+6)', DAY)
        w = f'{rng(D, "A")},">="&B{r},{rng(D, "A")},"<="&C{r}'
        tot = lambda c, x="": f"SUMIFS({rng(D, c)},{w}{x})"  # noqa: E731,B023
        g = lambda name: tot("F", f',{rng(D, "H")},"{name}"')  # noqa: E731,B023
        # The month the week starts in, or the first month with sales
        mi = f"MATCH(MAX(B{r},MIN({rng(D, 'A')})),'Monthly input'!$C$5:$N$5,1)"
        mv = lambda k: f"INDEX('Monthly profit'!$C${P[k]}:$N${P[k]},1,{mi})"  # noqa: E731,B023
        per = lambda c: f'SUMIFS({rng(W, c)},{rng(W, "A")},"W",{rng(W, "B")},B{r})'  # noqa: E731,B023
        rate = f"IFERROR(({per('D')}-{per('G')})/{per('E')},0)"
        food = f"(({per('D')}-{per('G')})+MAX(0,{per('F')}-{per('E')})*IF({S['nofood']}<>\"\",{S['nofood']},{rate}))"
        lost = f"IF({mv('reliable')}=3,{per('H')}+{per('I')}-{per('J')},{per('H')})"
        ok = f"AND({mv('reliable')}>=3,{per('F')}>0)"
        span = f"(MIN(C{r},MAX({rng(D, 'A')}))-MAX(B{r},MIN({rng(D, 'A')}))+1)"
        for col, f, fmt in (
                ("D", span, "0"), ("E", f"{tot('F')}+{tot('G')}", INR), ("F", f'IF(OR(SUM(E{r + 1})=0,D{r}<>D{r + 1}),"",E{r}/E{r + 1}-1)' if n < 12 else '""', "+0.0%;-0.0%;0%"),
                ("G", tot("C"), "#,##0"), ("H", f"IFERROR(E{r}/G{r},0)", "#,##0"), ("I", f"IFERROR({tot('E')}/{tot('D')},0)", PCT),
                ("J", f"IFERROR(({tot('F')}-{g(GROUPS[0])})/{tot('F')},0)", "0%"), ("K", f"IFERROR(E{r}/D{r},0)", INR), ("L", mv("daily"), INR),
                ("M", f"{g('Zomato')}*({mv('r_zfee')}+{mv('r_zads')})+{g('Swiggy')}*({mv('r_sfee')}+{mv('r_sads')})+{g(GROUPS[3])}*{S['other']}", INR),
                ("N", f"IF({ok},{food}+{lost},E{r}*{mv('food_pct')})", INR), ("O", f"IF({ok},{lost},E{r}*SUM({mv('gap')})/{mv('sales')})", INR),
                ("P", f"E{r}-M{r}-N{r}-E{r}*{mv('pack_pct')}-({mv('full')}/{mv('dim')}-SUM({mv('income')})*{mv('contrib')}/{mv('days')})*D{r}", INR), ("Q", f"IFERROR(P{r}/E{r},0)", PCT)):
            put(ws, f"{col}{r}", f'=IF(B{r}="","",{f})', fmt, col in "EP", align="right")
    rule(ws, "K6:K18", "AND(ISNUMBER(K6),ISNUMBER(L6),K6<L6)", RED, "FBE4E4")
    lakhs(ws, "P6:P18")
    ws.conditional_formatting.add("E6:E18", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB4E0"))
    rule(ws, "F6:F18", "AND(ISNUMBER(F6),F6<0)", RED)
    rule(ws, "F6:F18", "AND(ISNUMBER(F6),F6>0)", GREEN)
    put(ws, "B20", "Monday, 30 minutes: 1) which week fell and why  2) Menu ranking: one dish to fix  3) Store room: the top line  4) ads that did not pay  5) who works Sunday", italic=True, color="555555")


def menu(wb):
    ws = page(wb, "Menu ranking", "Menu ranking", "Ranked by sales. Judge a dish by the rupees it leaves, not its food cost percentage. App charges are not taken off here",
              {"A": 2, "B": 5, "C": 40, "D": 22, "E": 10, "F": 13, "G": 13, "H": 13, "I": 13, "J": 16, "K": 46}, INK, "K")
    I = "Data_Items"
    put(ws, "B4", "Show", bold=True)
    put(ws, "C4", "ALL", unlock=True)
    dv = DataValidation(type="list", formula1='"ALL,PROTECT,FIX,PUSH,REMOVE,ADD RECIPE,CHECK RECIPE"')
    ws.add_data_validation(dv)
    dv.add("C4")
    ok = f'({rng(I, "A")}={SEL})*({rng(I, "F")}>0)*({rng(I, "F")}<{rng(I, "E")})'
    put(ws, "F4", "Sells well: plates sold from", color="777777")
    put(ws, "H4", f'=IFERROR(0.7*SUMPRODUCT({ok},{rng(I, "D")})/SUMPRODUCT({ok}),0)', "#,##0.0", True)
    put(ws, "F5", "Earns well: ₹ left a plate from", color="777777")
    put(ws, "H5", f'=IFERROR((SUMPRODUCT({ok},{rng(I, "E")})-SUMPRODUCT({ok},{rng(I, "F")}))/SUMPRODUCT({ok},{rng(I, "D")}),0)', "#,##0", True)
    head(ws, 7, ["#", "Dish", "Category", "Sold", "Sales", "₹ a plate", "Food cost", "₹ left a plate", "Do this", "How"])
    ws.freeze_panes = "D8"
    for n in range(150):
        r, i = 8 + n, f'MATCH(LARGE({rng(I, "I")},{n + 1}),{rng(I, "I")},0)'
        put(ws, f"B{r}", f'=IF({n + 1}>COUNT({rng(I, "I")}),"",{n + 1})', "0", color="999999")
        for col, src, fmt in (("C", "B", None), ("D", "C", None), ("E", "D", "#,##0.##"), ("F", "E", INR), ("J", "H", None)):
            put(ws, f"{col}{r}", f'=IF($B{r}="","",INDEX({rng(I, src)},{i}))', fmt, col == "J")
        put(ws, f"G{r}", f'=IF($B{r}="","",IFERROR(F{r}/E{r},0))', "#,##0", align="right")
        put(ws, f"I{r}", f'=IF($B{r}="","",INDEX({rng(I, "G")},{i}))', "#,##0", True, align="right")
        put(ws, f"H{r}", f'=IF(OR($B{r}="",I{r}=""),"",1-I{r}/G{r})', "0%", align="right")
        put(ws, f"K{r}", f'=IF($B{r}="","",IFERROR(VLOOKUP(J{r},$M$8:$N$13,2,FALSE),""))', color="555555")
    for n, (a, b, c) in enumerate((("PROTECT", "Sells and earns. Never run out. Don't discount it", "D9F0E1"), ("FIX", "Sells, earns little a plate. Raise the price, or sell it with a bigger dish", "FFE9B0"),
                                   ("PUSH", "Earns well, few order it. Photo, top of the menu, captain", "DCE7FB"), ("REMOVE", "Neither. Take it off for a month", "F9D7D7"),
                                   ("ADD RECIPE", "No recipe, so nobody knows if it earns", "E5E7EB"), ("CHECK RECIPE", "Costs more than it sells for. Often a wrong unit or price", "F6B8B8")), 8):
        ws[f"M{n}"], ws[f"N{n}"] = a, b
        rule(ws, "J8:J157", f'J8="{a}"', "222222", c, True)
    ws.conditional_formatting.add("F8:F157", DataBarRule(start_type="num", start_value=0, end_type="max", color="9DB4E0"))
    rule(ws, "B8:K157", "AND($B8<>\"\",MOD(ROW(),2)=1)", None, "F7F8FB")
    ws.column_dimensions["M"].hidden = ws.column_dimensions["N"].hidden = True


def stock_tab(wb):
    ws = page(wb, "Store room", "Store room: gap and wastage", "Ranked by rupees lost. Missing needs a stock count in Petpooja; without one it stays at zero",
              {"A": 2, "B": 5, "C": 40, "D": 22, "E": 8, "F": 12, "G": 13, "H": 12, "I": 12, "J": 12, "K": 13, "L": 13}, INK, "L")
    T, X = "Data_Stock", "Data_Periods"
    per = lambda c: f'SUMIFS({rng(X, c)},{rng(X, "A")},"M",{rng(X, "B")},{SEL})'  # noqa: E731
    for n, (t, f, fmt) in enumerate((("Used by recipes", per("K"), INR), ("Bought", per("L"), INR), ("Written off as wasted", per("H"), INR), ("Missing", per("I"), INR), ("Extra", per("J"), INR),
                                     ("Materials with a count difference", per("M"), "0"))):
        col = L(3 + n + (n > 0) * 0)
        put(ws, f"{'CDFGIK'[n]}4", t, color="777777", size=8)
        put(ws, f"{'CDFGIK'[n]}5", "=" + f, fmt, True, size=12, align="left")
    put(ws, "C6", (f'=IF({per("M")}=0,"No stock count for this month. The gap is unknown, not zero.",IF({at(P["noise"])}>{S["noise"]},'
                   f'"Counts and stock book are too far apart to trust. Fix units, recipes and missed purchases first, starting from the top line.","Counts look usable."))'), bold=True, color=RED)
    head(ws, 8, ["#", "Material", "Category", "Unit", "Bought", "Used by recipes", "Wasted", "Missing", "Extra", "Lost, share of use", "₹ lost"])
    ws.freeze_panes = "D9"
    for n in range(60):
        r, i = 9 + n, f'MATCH(LARGE({rng(T, "O")},{n + 1}),{rng(T, "O")},0)'
        put(ws, f"B{r}", f'=IF({n + 1}>COUNT({rng(T, "O")}),"",{n + 1})', "0", color="999999")
        for col, src, fmt in (("C", "B", None), ("D", "C", None), ("E", "D", None), ("F", "G", "#,##0.##"), ("G", "H", "#,##0.##"), ("H", "I", "#,##0.##"), ("J", "L", "#,##0.##"), ("L", "N", INR)):
            put(ws, f"{col}{r}", f'=IF($B{r}="","",INDEX({rng(T, src)},{i}))', fmt, col == "L")
        put(ws, f"I{r}", f'=IF($B{r}="","",INDEX({rng(T, "K")},{i})+INDEX({rng(T, "J")},{i}))', "#,##0.##")
        put(ws, f"K{r}", f'=IF($B{r}="","",IF(G{r}=0,"no use booked",(H{r}+I{r}-J{r})/G{r}))', "0%", align="right")


    # placed after the loop so the bars cover the whole list
    ws.conditional_formatting.add("L9:L68", DataBarRule(start_type="num", start_value=0, end_type="max", color="E57373"))
    rule(ws, "B9:L68", "AND($B9<>\"\",MOD(ROW(),2)=0)", None, "F7F8FB")


def count_tab(wb):
    ws = page(wb, "Nightly count", "Nightly count: five ingredients", "Same person, same scale, ten minutes. Type only the yellow column. The names come from Settings",
              {"A": 2, "B": 13, "C": 32, "D": 8, "E": 14, "F": 12, "G": 14, "H": 11, "I": 14, "J": 14, "K": 12, "L": 12}, GOLD, "L")
    put(ws, "B3", "First night, then every row follows", color="777777", italic=True)
    put(ws, "E3", None, "dd mmm yyyy", unlock=True)
    head(ws, 5, ["Night", "Ingredient", "Unit", "Last count", "Came in", "Used by recipes", "Written off", "Should be there", "COUNTED", "Missing", "₹ missing"])
    ws.freeze_panes = "D6"
    W = "Data_Watch"
    for n in range(5 * 366):
        r = 6 + n
        put(ws, f"B{r}", f'=IF($E$3="","",$E$3+{n // 5})', DAY)
        name = f"Settings!$C${WATCH_ROW + n % 5}"
        put(ws, f"C{r}", f'=IF({name}="","",{name})')
        any_ = f'COUNTIFS({rng(W, "A")},$B{r},{rng(W, "B")},$C{r})'
        get = lambda c: f'SUMIFS({rng(W, c)},{rng(W, "A")},$B{r},{rng(W, "B")},$C{r})'  # noqa: E731,B023
        put(ws, f"D{r}", f'=IFERROR(INDEX({rng(W, "C")},MATCH($C{r},{rng(W, "B")},0)),"")')
        put(ws, f"E{r}", "=\"\"" if n < 5 else f'=IF(J{r - 5}="","",J{r - 5})', "#,##0.##")
        for col, c in (("F", "D"), ("G", "E"), ("H", "F")):
            put(ws, f"{col}{r}", f'=IF(OR($B{r}="",{any_}=0),"",{get(c)})', "#,##0.##")
        put(ws, f"I{r}", f'=IF(OR(E{r}="",F{r}=""),"",E{r}+F{r}-G{r}-H{r})', "#,##0.##")
        put(ws, f"J{r}", None, "#,##0.##", unlock=True)
        put(ws, f"K{r}", f'=IF(OR(I{r}="",J{r}=""),"",I{r}-J{r})', "#,##0.##", True)
        put(ws, f"L{r}", f'=IF(K{r}="","",K{r}*{get("G")})', INR, True)
        if n % 5 == 4:
            for c in range(2, 13):
                b = ws.cell(r, c).border
                ws.cell(r, c).border = Border(left=b.left, right=b.right, top=b.top, bottom=Side(style="medium", color=LINE))
    rule(ws, f"K6:L{5 + 5 * 366}", "AND(ISNUMBER(K6),K6>0)", RED)


def payout(wb):
    ws = page(wb, "Payout check", "Payout check", "Did the apps pay what they should? Needs the statement figures and the bank figure in Monthly input", {"A": 2, "B": 44, **{m: 13 for m in MONTHS}}, INK, "N")
    head(ws, 5, [""] * 13)
    ws.freeze_panes = "C6"
    for m in MONTHS:
        put(ws, f"{m}5", f"='Monthly input'!{m}5", MON, True, "FFFFFF", "33415C", align="center")
        for top, k, fee, ads in ((6, "zomato", "z_fee", "z_ads"), (16, "swiggy", "s_fee", "s_ads")):
            x = lambda key: f"'Monthly input'!{m}{IN[key]}"  # noqa: E731,B023
            a, live = k[0], f"SUM({pl(P[k], m)})"
            f = [f"={live}+SUM({pl(P[a + '_extra'], m)})", f"=SUM({x(fee)})", f"=SUM({x(ads)})", f"=SUM({x(a + '_groc')})", f"={m}{top + 1}-{m}{top + 2}-{m}{top + 3}-{m}{top + 4}",
                 f'=IF({x(a + "_bank")}="","",{x(a + "_bank")})',
                 f'=IF(OR({m}{top + 6}="",{x(fee)}=""),"",{m}{top + 6}-{m}{top + 5})',
                 f'=IF({m}{top + 7}="","",IF({m}{top + 7}<-{S["l_pay"]}*{m}{top + 5},"ASK THEM","OK"))']
            for n, v in enumerate(f, 1):
                put(ws, f"{m}{top + n}", v, INR, n in (5, 7, 8), align="right")
    for top, k in ((6, "Zomato"), (16, "Swiggy")):
        put(ws, f"B{top}", k, bold=True, color="FFFFFF", bg="33415C")
        for n, t in enumerate(("Sales and packing charges, before GST", "Commission and charges", "Ads", "Groceries cut from the payout", "Should reach your bank", "Reached your bank", "Difference", "Result"), 1):
            put(ws, f"B{top + n}", t, bold=n in (5, 7, 8))
        rule(ws, f"C{top + 8}:N{top + 8}", f'C{top + 8}="ASK THEM"', "FFFFFF", RED, True)
        rule(ws, f"C{top + 8}:N{top + 8}", f'C{top + 8}="OK"', GREEN, "E3F4EA", True)
        lakhs(ws, f"C{top + 1}:N{top + 7}")
    put(ws, "B26", "Small differences are normal: refunds, tax deducted at source, and orders paid in the next cycle. Groceries are food you bought: they are not commission.", italic=True, color="777777")


def actions(wb):
    ws = page(wb, "Actions", "Actions", f'=TEXT({SEL},"mmmm yyyy")&" · a red line without a name is only decoration"',
              {"A": 2, "B": 46, "C": 14, "D": 14, "E": 12, "F": 22, "G": 62, "H": 3, "I": 8}, RED, "I")
    head(ws, 5, ["Check", "Now", "Limit", "Result", "Who fixes it", "Start here"])
    p = lambda k: at(P[k])  # noqa: E731
    rows = [
        ("Sales against your daily number", f"IFERROR({p('avg')}/{p('daily')},0)", 1, "low", "Make the daily number, or lower it by fixing the lines below"),
        ("Profit, share of sales", p("profit_pct"), 0, "low", "Below zero: work down this list, top to bottom"),
        ("Food gap and wastage, share of sales", f"SUM({p('gap')})/{p('sales')}", S["l_gap"], "high", "Store room tab. Ladle size, short deliveries, spoilage, remakes. Then theft"),
        ("All food, share of sales", p("food_pct"), S["l_food"], "high", "Menu ranking: fix price or portion on dishes marked FIX"),
        ("App ads, share of app sales", p("ads_pct"), S["l_ads"], "high", "Stop the ad with the fewest new customers for one week and watch orders"),
        ("App commission and charges, share of app sales", p("fee_pct"), S["l_apps"], "high", "Read the statement line by line. Take groceries out of it"),
        ("Discounts, share of menu value", p("disc_pct"), S["l_disc"], "high", "End one offer at a time, starting with dishes marked PROTECT"),
        ("Packaging, share of sales", p("pack_pct"), S["l_pack"], "high", "One box size less. Match the box to the portion"),
        ("People, share of sales", p("sal_pct"), S["l_sal"], "high", "Move hands from the slowest day to the best one before you hire"),
        ("Rent, share of sales", p("rent_pct"), S["l_rent"], "high", "Only more sales or a new deal changes this"),
        ("Power and gas, share of sales", p("pow_pct"), S["l_pow"], "high", "Meter reading at opening and closing for one week"),
        ("Cancelled orders, share of sales", p("canc_pct"), S["l_canc"], "high", "List the reasons for one week: out of stock, late, wrong item"),
        ("Zomato payout, short by", "IFERROR(MAX(0,-INDEX('Payout check'!$C$13:$N$13,1,Dashboard!$Q$4)/INDEX('Payout check'!$C$11:$N$11,1,Dashboard!$Q$4)),0)", S["l_pay"], "high", "Raise a ticket with the statement and the bank entry"),
        ("Swiggy payout, short by", "IFERROR(MAX(0,-INDEX('Payout check'!$C$23:$N$23,1,Dashboard!$Q$4)/INDEX('Payout check'!$C$21:$N$21,1,Dashboard!$Q$4)),0)", S["l_pay"], "high", "Raise a ticket with the statement and the bank entry"),
        ("Sales covered by a recipe", p("cover"), S["cover"], "low", "Menu ranking, show ADD RECIPE. Do the ten biggest sellers first"),
        ("Stock counts: missing + extra, share of use", p("noise"), S["noise"], "high", "Fix units, recipes and missed purchase bills, then count again"),
        ("Sales from dishes that cost more than they sell for", f'IFERROR(SUMIFS({rng("Data_Items", "E")},{rng("Data_Items", "H")},"CHECK RECIPE")/{p("sales")},0)', 0, "high", "Menu ranking, show CHECK RECIPE. Usually a wrong unit or an old price")]
    for n, (t, now, lim, way, how) in enumerate(rows):
        r = 6 + n
        put(ws, f"B{r}", t)
        put(ws, f"C{r}", f'=IF(SUM({p("days")})=0,"",IFERROR({now},""))', PCT, True, align="right")
        put(ws, f"D{r}", f"={lim}", PCT, align="right")
        bad = f"C{r}{'>' if way == 'high' else '<'}D{r}{'+' if way == 'high' else '-'}0.00001"
        put(ws, f"E{r}", f'=IF(C{r}="","",IF({bad},"FIX","OK"))', bold=True, align="center")
        put(ws, f"F{r}", None, unlock=True)
        put(ws, f"G{r}", how, color="555555")
        put(ws, f"I{r}", f'=IF(E{r}="FIX",COUNTIF(E$6:E{r},"FIX"),"")', color="FFFFFF")
    rule(ws, "E6:E22", 'E6="FIX"', "FFFFFF", RED, True)
    rule(ws, "E6:E22", 'E6="OK"', GREEN, "E3F4EA", True)
    rule(ws, "F6:F22", 'AND(E6="FIX",F6="")', None, "F9D7D7")


# ---------- reading Petpooja ----------

def num(r, *keys):
    for k in keys:
        if r.get(k) not in (None, ""):
            return float(str(r[k]).replace(",", ""))
    return 0.0


CHARGES = ("Delivery Charge", "Container Charge", "Service Charge", "Additional Charge")


def channel_days(p, cat, day):
    """One day's sales by channel."""
    out = []
    for r in rep.run(p, cat["58"], day, day):
        out.append({"date": day, "channel": str(r.get("sub_order_type") or r.get("Order Type") or "Unknown").strip(), "order_type": str(r.get("Order Type") or ""),
                    "orders": num(r, "Total no. of bills"), "menu": num(r, "My Amount (Rs.)"), "discount": num(r, "Total Discount (Rs.)"),
                    "net": num(r, "Net Sales (Rs.)"), "charges": sum(num(r, k) for k in CHARGES)})
    return out


def patiently(fn, *a):
    """A read, tried three times: long reports sometimes time out. Only reads go through here."""
    for wait in (3, 15, None):
        try:
            return fn(*a)
        except click.ClickException as e:
            if wait is None or "did not answer" not in e.message:
                raise
            time.sleep(wait)


def base_name(s):
    return re.sub(r"\s+", " ", str(s)).strip().lower()


def period(p, cat, held, packing, start, end):
    """Food, stock and cancellations between two dates: the Data_Periods figures, dishes and materials."""
    cost = {}
    for r in inv.food_cost(p, start, end):
        c = cost.setdefault(base_name(r["item"]), [0.0, 0.0])
        c[0] += r["cost"]
        c[1] += r["qty"]
    kind = {base_name(r.get("Item")): r.get("Category") or r.get("category") or "" for r in rep.run(p, cat["1"], start, end)}
    dishes = {}
    for r in rep.run(p, cat["66"], start, end):
        k = base_name(r["Item"])
        x = dishes.setdefault(k, [str(r["Item"]).strip(), kind.get(k, ""), 0.0, 0.0])
        x[2] += num(r, "Qty.")
        x[3] += num(r, "net_sales")
    rows = [[*x, round(cost.get(k, [0])[0], 2)] for k, x in dishes.items() if x[2]]
    good = [r for r in rows if 0 < r[4] < r[3]]
    lost = rep.run(p, cat["73"], start, end)
    mats, t = [], collections.Counter()
    for r in inv.movement(p, start, end):
        h = held.get(r["name"], {})
        price, group = h.get("avg_price", 0.0), h.get("category", "")
        if not any(r[k] for k in ("purchased", "used", "wasted", "normal_loss", "shortage", "excess", "produced")):
            continue
        mats.append([r["name"], group, r["unit"], price, *(r[k] for k in ("opening", "purchased", "used", "wasted", "normal_loss", "shortage", "excess", "closing"))])
        pack = group.lower() in packing
        t["pack"] += r["used"] * price if pack else 0
        for k in ("used", "purchased", "wasted", "shortage", "normal_loss", "excess"):
            t[k] += r[k] * price if not pack or k == "used" else 0
        t["counted"] += bool(r["shortage"] or r["excess"])
    line = [sum(r[4] for r in good), sum(r[3] for r in good), sum(r[3] for r in rows), t["pack"], t["wasted"], t["shortage"] + t["normal_loss"], t["excess"],
            t["used"], t["purchased"], t["counted"], sum(num(r, "cancel_t") for r in lost), sum(num(r, "comp_t") for r in lost), sum(r[4] >= r[3] > 0 for r in rows)]
    return [round(x, 2) for x in line], rows, mats


def month_of(d):
    return d.replace(day=1)


def next_month(d):
    return (d.replace(day=28) + dt.timedelta(days=4)).replace(day=1)


def swiggy_charges(file):
    """Charges by month from Swiggy's order-level annexure, with GST on the charges and refunds, without ads."""
    out = collections.Counter()
    with open(file, encoding="utf-8-sig", newline="") as fh:
        rd = csv.DictReader(fh)
        col = {}
        for key, start in (("day", "Order Date"), ("fee", "Total Swiggy fee (including taxes)"), ("adj", "Total of Order Level Adjustments"), ("gst", "GST Deduction")):
            col[key] = next((h for h in rd.fieldnames or [] if h.startswith(start)), None)
            if not col[key]:
                raise click.ClickException(f"This does not look like Swiggy's order annexure: no '{start}' column.")
        for r in rd:
            n = lambda k: num(r, col[k])  # noqa: E731,B023
            out[dt.date.fromisoformat(r[col["day"]][:10]).replace(day=1)] += n("fee") + n("adj") - n("gst")
    return out


def fill_book(p, wb, start, end, weeks, say):
    """Fill the Data tabs. If Petpooja stops answering, what was read is kept and the next run goes on from there."""
    stopped = None
    cat, st = rep.catalog(p), wb["Settings"]
    first = st[S["first"].split("!")[1].replace("$", "")].value
    first = first.date() if isinstance(first, dt.datetime) else first
    last = first
    for _ in range(12):
        last = next_month(last)
    if end >= last:
        raise click.ClickException(f"This file covers {first:%b %Y} to {last - dt.timedelta(days=1):%b %Y}. Start a new file for {end:%b %Y}.")
    if start < first:
        start = first
    yellow = lambda col, a, b: [st[f"{col}{r}"].value for r in range(a, b)]  # noqa: E731
    packing = {str(x).strip().lower() for x in yellow("F", PACK_ROW, PACK_ROW + 12) if x}
    # Days: fetch what is missing, and the last three again because bills are still edited
    ws = wb["Data_Days"]
    keep = [r for r in read_rows(ws) if r[0] < end - dt.timedelta(days=2)]
    cash = {r[0]: r[1] for r in read_rows(wb["Data_Cash"])}
    have, days, known = {r[0] for r in keep}, {}, {str(x).strip().lower() for x in yellow("F", MAP_ROW, MAP_ROW + 15) if x}
    portal = {}
    a = start
    while a <= end:         # a month at a time: Petpooja times out on long ranges
        b = min(next_month(a) - dt.timedelta(days=1), end)
        for r in patiently(rep.run, p, cat["5"], a, b):
            d = dt.date.fromisoformat(r["Date"])
            portal[d] = num(r, "net_sales")
            cash[d] = num(r, "cash")
        a = next_month(a)
    want = [start + dt.timedelta(n) for n in range((end - start).days + 1)]
    want = [d for d in want if d not in have and d in portal]
    say(f"Sales by channel: {len(want)} days to read")
    for n, d in enumerate(want, 1):
        try:
            days[d] = patiently(channel_days, p, cat, d)
        except click.ClickException as e:
            if not days:
                raise
            stopped = e.message
            break
        if n % 30 == 0:
            say(f"  {n} of {len(want)}")
    fresh = []
    for d, rows in days.items():
        for r in rows:
            fresh.append([d, r["channel"], r["orders"], r["menu"], r["discount"], r["net"], r["charges"]])
            low = r["channel"].lower()
            if low not in known and "delivery" in r["order_type"].lower() and "zomato" not in low and "swiggy" not in low:
                free = next((n for n in range(MAP_ROW, MAP_ROW + 15) if not st[f"F{n}"].value), None)
                if free:        # tell the owner how it was read; they can change it
                    st[f"F{free}"], st[f"G{free}"] = r["channel"], "Other delivery"
                    known.add(low)
    every = sorted(keep + fresh, key=lambda r: (r[0], r[1]))
    write_rows(ws, every, spare=1500)
    write_rows(wb["Data_Cash"], sorted([d, c] for d, c in cash.items()))
    ours = collections.Counter()
    for r in every:
        ours[r[0]] += r[5]
    off = [d for d in portal if abs(ours[d] - portal[d]) > 1] if not stopped else []
    # Periods
    stock = patiently(inv.stock, p)
    held = {r["name"]: r for r in stock}
    pw = wb["Data_Periods"]
    old = {(r[0], r[1]): r for r in read_rows(pw)}
    monday = end - dt.timedelta(days=end.weekday())
    jobs, m = [], month_of(start)
    while m <= end:
        jobs.append(("M", m, min(next_month(m) - dt.timedelta(days=1), end)))
        m = next_month(m)
    jobs += [("W", w, min(w + dt.timedelta(days=6), end)) for w in (monday - dt.timedelta(days=7 * n) for n in range(weeks)) if w + dt.timedelta(days=6) >= start]
    recent = end - dt.timedelta(days=10)        # counts and bills arrive late, so a closed period is read once more
    jobs = [j for j in jobs if (j[0], j[1]) not in old or j[2] >= recent or old[(j[0], j[1])][2] != j[2]]
    items, mats = read_rows(wb["Data_Items"]), read_rows(wb["Data_Stock"])
    hours = read_rows(wb["Data_Hours"])
    for kind, a, b in [] if stopped else jobs:
        say(f"Food and stock: {'month' if kind == 'M' else 'week'} from {a:%d %b %Y}")
        try:
            line, dishes, stuff = patiently(period, p, cat, held, packing, a, b)
            by_hour = patiently(rep.run, p, cat["14"], a, b) if kind == "M" else []
        except click.ClickException as e:
            stopped = e.message
            break
        old[(kind, a)] = [kind, a, b, *line]
        if kind == "M":
            items = [r for r in items if r[0] != a] + [[a, *r] for r in dishes]
            mats = [r for r in mats if r[0] != a] + [[a, *r] for r in stuff]
            box = collections.Counter()
            for r in by_hour:
                box[str(r["Hour"])] += num(r, "Net Sales (Rs.)")
            hours = [r for r in hours if r[0] != a] + [[a, h, round(v, 2)] for h, v in box.items()]
    write_rows(pw, sorted(old.values(), key=lambda r: (r[0], r[1])))
    write_rows(wb["Data_Items"], sorted(items, key=lambda r: (r[0], -r[4])), spare=600)
    write_rows(wb["Data_Stock"], sorted(mats, key=lambda r: (r[0], r[1])), spare=300)
    write_rows(wb["Data_Hours"], sorted(hours, key=lambda r: r[0]))
    # The five to count every night
    cells = [f"C{WATCH_ROW + n}" for n in range(5)]
    if not any(st[c].value for c in cells):
        now = [r for r in mats if r[0] == max(x[0] for x in mats)] if mats else []
        top = sorted((r for r in now if r[2].lower() not in packing), key=lambda r: -r[7] * r[4])[:5]
        for c, r in zip(cells, top):
            st[c] = r[1]
    names = [st[c].value for c in cells if st[c].value]
    seen = read_rows(wb["Data_Watch"])
    done = {r[0] for r in seen if r[0] < end - dt.timedelta(days=1)}
    todo = [d for d in (end - dt.timedelta(days=n) for n in range(7 if done else 3)) if d not in done and d >= first]
    for d in todo if names and not stopped else ():
        say(f"Nightly count: {d:%d %b}")
        try:
            got = {r["name"]: r for r in patiently(inv.movement, p, d, d)}
        except click.ClickException as e:
            stopped = e.message
            break
        seen = [r for r in seen if r[0] != d] + [[d, n, got[n]["unit"], got[n]["purchased"], got[n]["used"], got[n]["wasted"], held.get(n, {}).get("avg_price", 0)]
                                                for n in names if n in got]
    write_rows(wb["Data_Watch"], sorted(seen, key=lambda r: (r[0], r[1])))
    count = wb["Nightly count"]
    if not count["E3"].value and todo:
        count["E3"] = min(todo)
    wb["Dashboard"]["C4"] = month_of(end)
    wb["Start here"]["C4"] = f"{dt.datetime.now():%d %b %Y, %H:%M}. Sales up to {end:%d %b %Y}."
    wb["Start here"]["C5"] = (f"OK. Channels add up to Petpooja's own day totals on all {len(portal)} days read." if not off else
                              f"CHECK. Channels and Petpooja's day totals differ on {len(off)} days, first {min(off):%d %b %Y}.")
    if stopped:
        wb["Start here"]["C5"] = "CHECK. The last update stopped early. Run it again to finish."
    return {"off": off, "stopped": stopped}


def save_book(wb, file):
    """Keep the last version beside it, and never leave a half-written file."""
    charts(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index("Dashboard" if wb["Data_Days"]["A2"].value else "Start here")
    for ws in wb:
        ws.sheet_view.tabSelected = ws.title == wb.active.title
    part = file.with_name(f".{file.stem}.part.xlsx")
    wb.save(part)
    os.chmod(part, 0o600)
    if file.exists():
        shutil.copy2(file, file.with_name(f"{file.stem} (before last update).xlsx"))
    os.replace(part, file)


# ---------- commands ----------

@pp.cli.command("days")
@inv.dates
@click.option("--json", "as_json", is_flag=True)
def days_(start, end, as_json):
    """Sales for each day and channel between two dates (default today)."""
    if start > end:
        raise click.ClickException("--from is after --to")
    p = pp.Portal()
    cat = rep.catalog(p)
    rows = [{**r, "date": str(r["date"])} for n in range((end - start).days + 1) for r in channel_days(p, cat, start + dt.timedelta(n))]
    pp.out(rows, as_json, lambda r: f"{r['date']}  {r['channel'][:28]:<28}{r['orders']:>6,.0f} orders  {r['net']:>12,.0f} net  {r['discount']:>10,.0f} discount")


@pp.cli.command()
@click.argument("file", type=click.Path(dir_okay=False))
@click.option("--from", "start", help="First day to read, YYYY-MM-DD. Default: the first of last month, or what is missing")
@click.option("--to", "end", help="Last day to read. Default: yesterday")
@click.option("--weeks", default=5, show_default=True, type=click.IntRange(0, 13), help="How many weeks of food and wastage to read")
@click.option("--name", default=None, help="Restaurant name, for a new file")
@click.option("--cloud-kitchen", is_flag=True, help="Set a new file up for a cloud kitchen")
@click.option("--blank", is_flag=True, help="Only make an empty file. Reads nothing")
@click.option("--swiggy", type=click.Path(exists=True, dir_okay=False), help="Swiggy's order annexure (CSV): fills Swiggy's charges")
def sheet(file, start, end, weeks, name, cloud_kitchen, blank, swiggy):
    """Make or update the management workbook. Reads Petpooja, changes nothing there.

    What you typed in the yellow cells is kept."""
    file = Path(file).expanduser()
    if file.suffix.lower() != ".xlsx":
        raise click.ClickException("The file name must end in .xlsx")
    if file.with_name("~$" + file.name).exists():
        raise click.ClickException(f"{file.name} is open in Excel. Close it, then run this again.")
    fresh = not file.exists()
    a, b = (pp.day(None, None, x) if x else None for x in (start, end))
    b = b or dt.date.today() - dt.timedelta(days=1)
    if fresh:
        a = a or month_of(month_of(b) - dt.timedelta(days=1))
        april = dt.date(a.year if a.month >= 4 else a.year - 1, 4, 1)
        wb = new_book(april, name or "My restaurant", "Cloud kitchen" if cloud_kitchen else "Restaurant")
        wb["Dashboard"]["C4"] = month_of(b) if not blank else april
    else:
        if blank:
            raise click.ClickException(f"{file.name} is already there. Choose another name.")
        try:
            wb = load_workbook(file)
        except Exception as e:
            raise click.ClickException(f"{file.name} could not be opened: {e}")
        if not set(HEADS) <= set(wb.sheetnames):
            raise click.ClickException(f"{file.name} was not made by this command.")
        got = [r[0] for r in read_rows(wb["Data_Days"])]
        a = a or (min(max(got) - dt.timedelta(days=2), month_of(b), max(min(got), month_of(month_of(b) - dt.timedelta(days=1)))) if got
                  else month_of(month_of(b) - dt.timedelta(days=1)))
        cell = wb["Settings"][S["first"].split("!")[1].replace("$", "")]
        if not got and not 0 <= (a.year - cell.value.year) * 12 + a.month - cell.value.month < 12:
            cell.value = dt.date(a.year if a.month >= 4 else a.year - 1, 4, 1)      # an empty kit downloaded last year
        if not got:
            wb["Dashboard"]["C4"] = month_of(b)
    if a > b:
        raise click.ClickException("--from is after --to")
    if not blank:
        done = fill_book(pp.Portal(), wb, a, b, weeks, click.echo)
    if swiggy:
        ws = wb["Monthly input"]
        first = wb["Settings"][S["first"].split("!")[1].replace("$", "")].value
        for month, amount in sorted(swiggy_charges(swiggy).items()):
            n = (month.year - first.year) * 12 + month.month - first.month
            if not 0 <= n < 12:
                continue
            c = ws[f"{MONTHS[n]}{IN['s_fee']}"]
            if c.value in (None, ""):
                c.value = round(amount)
                click.echo(f"Swiggy charges for {month:%b %Y}: {amount:,.0f}")
            else:
                click.echo(f"Swiggy charges for {month:%b %Y} are already typed ({c.value:,.0f}); the annexure says {amount:,.0f}. Left as it is.")
    save_book(wb, file)
    click.echo(f"Saved {file}")
    if not blank and done["stopped"]:
        raise click.ClickException(f"Stopped early: {done['stopped']}\nWhat was read is saved. Run the same command again to go on from there.")
    if not blank and done["off"]:
        click.echo(f"Check: channels and day totals differ on {len(done['off'])} days, first {min(done['off'])}.", err=True)
