"""YoY report additions on top of the reference layout.

  * Unit-cost COGS: months that have per-SKU data and saved unit costs get
    COGS = units x unit cost (SKUs without a cost fall back to the header %).
  * "Products <Market>" sheets: one row per SKU for the report year vs the same months
    last year, with a unit-cost input column and monthly net sales.
  * "Summary" sheet (first tab): year-to-date vs last year vs budget, by marketplace,
    monthly charts and top products. Everything is formulas over the other tabs.

Cell styles are copied from the reference's own cells so the new tabs look the same.
"""

import calendar
from copy import copy

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

MONTHS = [calendar.month_name[i] for i in range(1, 13)]
# Total YoY metric groups: (label, first column = report year; next column = last year)
GROUPS = [("Gross Sales", "H"), ("Returns", "Q"), ("Net Product Sales", "Z"),
          ("Referral Fees", "AI"), ("FBA Fulfillment Fees", "AR"), ("Advertising Costs", "BA"),
          ("Storage + Inventory Fees", "BJ"), ("COGS", "BS"), ("Other Costs", "CB"),
          ("Total Net $", "CK")]


def _next(col):
    from openpyxl.utils import column_index_from_string as idx
    return L(idx(col) + 1)


def block_starts(n):
    return [2] + [41 + 39 * (i - 1) for i in range(1, n)]


_SYMS = {"USD": "$", "CAD": "$", "MXN": "$", "AUD": "$", "SGD": "$", "GBP": "£", "EUR": "€",
         "INR": "₹", "JPY": "¥", "BRL": "R$", "AED": "AED ", "SEK": "kr ", "PLN": "zł ",
         "TRY": "₺", "SAR": "SAR "}


def money_fmt(currency, cents=False):
    sym = _SYMS.get(currency, (currency or "") + " ")
    n = "#,##0.00" if cents else "#,##0"
    return f'"{sym}"{n};("{sym}"{n});"-"'


class _S:
    """One cell look: font, fill, border, alignment, number format."""

    def __init__(self, font, fill=None, align=None, fmt=None, border=None):
        self.font, self.fill, self.align, self.fmt, self.border = font, fill, align, fmt, border


class Styles:
    """Clean house style for the generated tables: dark header, thin grey grid on every
    cell, whole-number money, plain percentages, shaded bold total row."""

    def __init__(self, proto=None, currency_fmt=None):
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        fn = "Calibri"
        thin = Side(style="thin", color="BFBFBF")
        grid = Border(left=thin, right=thin, top=thin, bottom=thin)
        tot_b = Border(left=thin, right=thin, top=Side(style="thin", color="1F4E79"),
                       bottom=Side(style="medium", color="1F4E79"))
        money = currency_fmt or '"$"#,##0;("$"#,##0);"-"'
        self.money_fmt = money
        hfill = PatternFill("solid", fgColor="1F4E79")
        tfill = PatternFill("solid", fgColor="F2F2F2")
        self.title = _S(Font(name=fn, sz=14, b=True, color="1F4E79"),
                        align=Alignment(horizontal="left", vertical="center"))
        self.plain = _S(Font(name=fn, sz=9, i=True, color="7F7F7F"),
                        align=Alignment(horizontal="left", vertical="top", wrap_text=False))
        self.head = _S(Font(name=fn, sz=10, b=True, color="FFFFFF"), hfill,
                       Alignment(horizontal="center", vertical="center", wrap_text=True),
                       None, grid)
        self.label = _S(Font(name=fn, sz=10), None,
                        Alignment(horizontal="left", vertical="center"), None, grid)
        self.money = _S(Font(name=fn, sz=10), None,
                        Alignment(horizontal="right", vertical="center"), money, grid)
        self.pct = _S(Font(name=fn, sz=10), None,
                      Alignment(horizontal="right", vertical="center"), "0.0%;-0.0%;-", grid)
        self.t_label = _S(Font(name=fn, sz=10, b=True), tfill,
                          Alignment(horizontal="left", vertical="center"), None, tot_b)
        self.t_money = _S(Font(name=fn, sz=10, b=True), tfill,
                          Alignment(horizontal="right", vertical="center"), money, tot_b)
        self.t_pct = _S(Font(name=fn, sz=10, b=True), tfill,
                        Alignment(horizontal="right", vertical="center"), "0.0%;-0.0%;-", tot_b)


def _apply(c, style):
    c.font = copy(style.font)
    if style.fill is not None:
        c.fill = copy(style.fill)
    if style.align is not None:
        c.alignment = copy(style.align)
    if style.border is not None:
        c.border = copy(style.border)
    if style.fmt:
        c.number_format = style.fmt


def _put(ws, coord, value, style, fmt=None):
    c = ws[coord]
    c.value = value
    _apply(c, style)
    if fmt:
        c.number_format = fmt
    return c


# ------------------------------------------------------------- unit costs ---

def unit_cost_cogs(ws_market, mk, year, unit_costs, pct, block=17):
    """Overwrite P (COGS) with units x unit cost for months that have SKU data."""
    costs = (unit_costs or {}).get(mk["id"]) or {}
    if not costs:
        return 0
    pct = 84.0 if pct is None else float(pct)
    done = 0
    for k, y in enumerate((year, year - 1)):
        months = (mk.get("products") or {}).get(y) or {}
        for m, skus in months.items():
            r = 2 + block * k + 3 + (int(m) - 1)
            cogs = 0.0
            for sku, p in skus.items():
                if sku in costs:
                    cogs += p.get("units", 0) * costs[sku]
                else:
                    cogs += p.get("sales", 0) * (1 - pct / 100)
            ws_market.cell(row=r, column=16).value = round(cogs, 2)
            done += 1
        hdr = ws_market.cell(row=2 + block * k + 2, column=16)
        if months:
            hdr.comment = Comment("Months with product data use units x unit cost (Products "
                                  "tab); SKUs without a cost use this %.", "Amazon Ops")
    return done


# --------------------------------------------------------------- products ---

PROD_HEAD = ["SKU", "ASIN", "Product", "Units", "Sales", "Promos", "Returns", "Net Sales",
             "Return %", "Referral Fees", "FBA Fees", "Ad Spend", "Unit Cost", "COGS",
             "Contribution", "Margin %", "LY Units", "LY Net Sales", "YoY %"] + \
    [m[:3] for m in MONTHS]
# column letters of the products sheet (kept in one place for Summary / read-back)
PC = {"units": "E", "sales": "F", "net": "I", "ads": "M", "unit_cost": "N", "cogs": "O",
      "contribution": "P", "margin": "Q", "ly_units": "R", "ly_net": "S", "yoy": "T"}
MONTH_COL0 = 20            # column index before January (U = 21)


def _sum_products(months, only=None):
    out = {}
    for m, skus in (months or {}).items():
        if only is not None and int(m) not in only:
            continue
        for sku, p in skus.items():
            o = out.setdefault(sku, {"asin": p.get("asin", ""), "title": p.get("title", ""),
                                     "months": {}})
            for f, v in p.items():
                if isinstance(v, (int, float)):
                    o[f] = o.get(f, 0) + v
            if not o["title"] and p.get("title"):
                o["title"] = p["title"]
            o["months"][int(m)] = o["months"].get(int(m), 0) + p.get("sales", 0) + \
                p.get("promos", 0) + p.get("returns", 0)
    return out


def sku_ad_spend(mk, year, months_only=None):
    """{sku: ad spend} for a year: each ASIN's monthly spend split over its SKUs by sales."""
    ads = (mk.get("ads") or {}).get(year) or {}
    prods = (mk.get("products") or {}).get(year) or {}
    out = {}
    for m, by_asin in ads.items():
        if months_only is not None and int(m) not in months_only:
            continue
        skus = prods.get(m) or prods.get(int(m)) or prods.get(str(m)) or {}
        for asin, a in by_asin.items():
            owners = {s: p for s, p in skus.items() if (p.get("asin") or "").upper() == asin}
            if not owners:
                continue
            tot = sum(max(p.get("sales", 0), 0) for p in owners.values())
            for s, p in owners.items():
                share = (max(p.get("sales", 0), 0) / tot) if tot else 1 / len(owners)
                out[s] = out.get(s, 0) + a.get("spend", 0) * share
    return out


def products_sheet(wb, st, mk, year, unit_costs):
    st = Styles(currency_fmt=money_fmt(mk["currency"]))
    prods = mk.get("products") or {}
    this = prods.get(year) or {}
    if not this and not prods.get(year - 1):
        return None
    months_this = {int(m) for m in this}
    ty = _sum_products(this)
    ly = _sum_products(prods.get(year - 1), only=months_this or None)
    skus = sorted(set(ty) | set(ly), key=lambda s: -(ty.get(s, {}).get("sales", 0)))
    costs = (unit_costs or {}).get(mk["id"]) or {}
    ad = sku_ad_spend(mk, year)
    has_ads = bool((mk.get("ads") or {}).get(year))

    ws = wb.create_sheet(f"Products {mk['label']}")
    ws.sheet_view.showGridLines = False
    span = f"Jan–{calendar.month_abbr[max(months_this)]}" if months_this else "no data"
    _put(ws, "B2", f"{year} {mk['label'].upper()} – PRODUCTS  ({span}; LY = same months "
                   f"{year - 1})", st.title)
    ws.merge_cells(start_row=2, start_column=2, end_row=2, end_column=len(PROD_HEAD) + 1)
    for c in range(3, len(PROD_HEAD) + 2):
        _apply(ws.cell(row=2, column=c), st.title)
    for i, h in enumerate(PROD_HEAD):
        _put(ws, f"{L(2 + i)}4", h, st.head)
    ws.row_dimensions[4].height = 30
    first = 5
    for n, sku in enumerate(skus):
        r = first + n
        a, b = ty.get(sku, {}), ly.get(sku, {})
        title = a.get("title") or b.get("title") or ""
        vals = [sku, a.get("asin") or b.get("asin") or "", title]
        for i, v in enumerate(vals):
            _put(ws, f"{L(2 + i)}{r}", v, st.label)
        _put(ws, f"E{r}", int(a.get("units", 0)), st.money, "#,##0")
        _put(ws, f"F{r}", round(a.get("sales", 0), 2), st.money)
        _put(ws, f"G{r}", round(a.get("promos", 0), 2), st.money)
        _put(ws, f"H{r}", round(a.get("returns", 0), 2), st.money)
        _put(ws, f"I{r}", f"=SUM(F{r}:H{r})", st.money)
        _put(ws, f"J{r}", f'=IFERROR(ABS(H{r})/F{r},"")', st.pct)
        _put(ws, f"K{r}", round(a.get("referral", 0), 2), st.money)
        _put(ws, f"L{r}", round(a.get("fba", 0), 2), st.money)
        _put(ws, f"M{r}", round(ad.get(sku, 0), 2) if has_ads else None, st.money)
        uc = _put(ws, f"N{r}", costs.get(sku), st.money, money_fmt(mk["currency"], cents=True))
        f0 = uc.font
        uc.font = Font(name=f0.name, sz=f0.sz, color="FF0000FF")   # blue = input
        _put(ws, f"O{r}", f'=IF(N{r}="","",E{r}*N{r})', st.money)
        _put(ws, f"P{r}", f'=I{r}-K{r}-L{r}-N(M{r})-N(O{r})', st.money)
        _put(ws, f"Q{r}", f'=IFERROR(P{r}/I{r},"")', st.pct)
        _put(ws, f"R{r}", int(b.get("units", 0)), st.money, "#,##0")
        _put(ws, f"S{r}", round(b.get("sales", 0) + b.get("promos", 0) + b.get("returns", 0), 2),
             st.money)
        _put(ws, f"T{r}", f'=IFERROR(I{r}/S{r}-1,"")', st.pct)
        for m in range(1, 13):
            v = a.get("months", {}).get(m)
            _put(ws, f"{L(MONTH_COL0 + m)}{r}", round(v, 2) if v is not None else None, st.money)
    last = first + len(skus) - 1
    t = last + 1
    _put(ws, f"B{t}", "Total", st.t_label)
    for c in range(3, len(PROD_HEAD) + 2):
        _apply(ws.cell(row=t, column=c), st.t_money)
    for col in ["E", "F", "G", "H", "I", "K", "L", "M", "O", "P", "R", "S"] + \
            [L(MONTH_COL0 + m) for m in range(1, 13)]:
        ws[f"{col}{t}"] = f"=SUM({col}{first}:{col}{last})"
    for col in ("E", "R"):
        ws[f"{col}{t}"].number_format = "#,##0"
    for col, f in (("J", f'=IFERROR(ABS(H{t})/F{t},"")'), ("Q", f'=IFERROR(P{t}/I{t},"")'),
                   ("T", f'=IFERROR(I{t}/S{t}-1,"")')):
        _put(ws, f"{col}{t}", f, st.t_pct)
    widths = {"A": 2.5, "B": 22, "C": 13, "D": 44}
    for i in range(4, len(PROD_HEAD)):
        widths[L(2 + i)] = 11
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    ws.freeze_panes = "E5"
    note = t + 2
    ws[f"B{note}"] = ("Net Sales = Sales + Promos + Returns. Contribution = Net Sales − Referral − "
                      "FBA − Ad Spend − COGS (before storage and other account costs). Ad Spend is "
                      "AdLabs campaign spend per ASIN (Sponsored Brands split across its ASINs), "
                      "so it can differ from Amazon's monthly ad invoice"
                      + ("" if has_ads else "; no AdLabs profile is linked, so it is blank")
                      + ". Type unit costs in the blue column; 'Load from report' saves them.")
    _apply(ws[f"B{note}"], st.plain)
    return ws


# ----------------------------------------------------------------- summary ---

def summary_sheet(wb, st, markets, year, base, fx_cells, months_with_data, top_rows):
    ws = wb.create_sheet("Summary", 0)
    ws.sheet_view.showGridLines = False
    T = "'Amazon Total YoY'"
    starts = block_starts(len(markets))

    def fx(k):
        col = fx_cells.get(markets[k]["currency"])
        return f"*{T}!${col}$3" if col else ""

    def ytd(col_this, col_last, k):
        s = starts[k]
        r1, r2 = s + 4, s + 15
        this = f"SUM({T}!{col_this}{r1}:{col_this}{r2}){fx(k)}"
        last = f"SUMIF({T}!$H${r1}:$H${r2},\"<>0\",{T}!{col_last}{r1}:{col_last}{r2}){fx(k)}"
        return this, last

    upto = calendar.month_abbr[max(months_with_data)] if months_with_data else "—"
    _put(ws, "B2", f"AMAZON YoY SUMMARY – {year}", st.title)
    ws.merge_cells("B2:I2")
    for c in "CDEFGHI":
        _apply(ws[f"{c}2"], st.title)
    ws["B3"] = (f"Year to date Jan–{upto} {year} against the same months of {year - 1}, all "
                f"marketplaces in {base}. Every figure links to the Amazon Total YoY tab.")
    _apply(ws["B3"], st.plain)

    # --- KPI table ---
    head = ["", f"{year} YTD", f"{year - 1} YTD", "Change", "YoY %", "Budget YTD", "% to Budget"]
    for i, h in enumerate(head):
        _put(ws, f"{L(2 + i)}5", h, st.head)
    ws.row_dimensions[5].height = 26
    r = 6
    rows = {}
    for label, col in GROUPS:
        this = "+".join(ytd(col, _next(col), k)[0] for k in range(len(markets)))
        last = "+".join(ytd(col, _next(col), k)[1] for k in range(len(markets)))
        _put(ws, f"B{r}", label, st.label)
        _put(ws, f"C{r}", f"={this}", st.money)
        _put(ws, f"D{r}", f"={last}", st.money)
        _put(ws, f"E{r}", f"=C{r}-D{r}", st.money)
        _put(ws, f"F{r}", f'=IFERROR(C{r}/D{r}-1,"")', st.pct)
        _put(ws, f"G{r}", f"={T}!C19" if label == "Net Product Sales" else None, st.money)
        _put(ws, f"H{r}", f'=IFERROR(C{r}/G{r},"")' if label == "Net Product Sales" else None,
             st.pct)
        rows[label] = r
        r += 1
    g, n, net, ads, ret = (rows["Gross Sales"], rows["Net Product Sales"], rows["Total Net $"],
                           rows["Advertising Costs"], rows["Returns"])
    for label, f_this, f_last in (
            ("Total Net %", f"=IFERROR(C{net}/C{n},\"\")", f"=IFERROR(D{net}/D{n},\"\")"),
            ("Return %", f"=IFERROR(ABS(C{ret})/C{g},\"\")", f"=IFERROR(ABS(D{ret})/D{g},\"\")"),
            ("Advertising % of Sales", f"=IFERROR(C{ads}/C{g},\"\")",
             f"=IFERROR(D{ads}/D{g},\"\")")):
        _put(ws, f"B{r}", label, st.label)
        _put(ws, f"C{r}", f_this, st.pct)
        _put(ws, f"D{r}", f_last, st.pct)
        _put(ws, f"E{r}", f'=IFERROR((C{r}-D{r})*100,"")', st.pct, '0.0" pts";-0.0" pts"')
        for c in "FGH":
            _apply(ws[f"{c}{r}"], st.pct)
        r += 1
    kpi_end = r - 1

    # --- by marketplace ---
    r += 1
    mh = r
    for i, h in enumerate(["Marketplace", f"Net Sales {year}", f"Net Sales {year - 1}", "YoY %",
                           "Total Net $", "Total Net %", "Share of Net Sales"]):
        _put(ws, f"{L(2 + i)}{mh}", h, st.head)
    ws.row_dimensions[mh].height = 26
    for k, mk in enumerate(markets):
        rr = mh + 1 + k
        nt, nl = ytd("Z", "AA", k)
        tn, _ = ytd("CK", "CL", k)
        _put(ws, f"B{rr}", f"Amazon {mk['label']}" + (f" ({mk['currency']} → {base})"
                                                      if mk["currency"] != base else ""), st.label)
        _put(ws, f"C{rr}", f"={nt}", st.money)
        _put(ws, f"D{rr}", f"={nl}", st.money)
        _put(ws, f"E{rr}", f'=IFERROR(C{rr}/D{rr}-1,"")', st.pct)
        _put(ws, f"F{rr}", f"={tn}", st.money)
        _put(ws, f"G{rr}", f'=IFERROR(F{rr}/C{rr},"")', st.pct)
        _put(ws, f"H{rr}", f'=IFERROR(C{rr}/C${mh + 1 + len(markets)},"")', st.pct)
    tr = mh + 1 + len(markets)
    _put(ws, f"B{tr}", "Total", st.t_label)
    for c in "CDF":
        _put(ws, f"{c}{tr}", f"=SUM({c}{mh + 1}:{c}{tr - 1})", st.t_money)
    _put(ws, f"E{tr}", f'=IFERROR(C{tr}/D{tr}-1,"")', st.t_pct)
    _put(ws, f"G{tr}", f'=IFERROR(F{tr}/C{tr},"")', st.t_pct)
    _put(ws, f"H{tr}", f'=IFERROR(C{tr}/C{tr},"")', st.t_pct)

    # --- monthly series (feeds the charts) ---
    r = tr + 2
    sh = r
    for i, h in enumerate(["Month", f"Net Sales {year}", f"Net Sales {year - 1}",
                           f"Total Net $ {year}", f"Total Net $ {year - 1}"]):
        _put(ws, f"{L(2 + i)}{sh}", h, st.head)
    ws.row_dimensions[sh].height = 26
    for i in range(12):
        rr = sh + 1 + i
        _put(ws, f"B{rr}", MONTHS[i][:3], st.label)
        for col_letter, src in (("C", "Z"), ("D", "AA"), ("E", "CK"), ("F", "CL")):
            if col_letter in "CE" and months_with_data and i + 1 > max(months_with_data):
                _put(ws, f"{col_letter}{rr}", None, st.money)    # not happened yet: chart gap
                continue
            terms = [f"{T}!{src}{starts[k] + 4 + i}{fx(k)}" for k in range(len(markets))]
            _put(ws, f"{col_letter}{rr}", "=" + "+".join(terms), st.money)
    se = sh + 12
    line = LineChart()
    line.title = "Net product sales by month"
    line.add_data(Reference(ws, min_col=3, max_col=4, min_row=sh, max_row=se),
                  titles_from_data=True)
    line.set_categories(Reference(ws, min_col=2, min_row=sh + 1, max_row=se))
    line.y_axis.number_format = "#,##0"
    line.height, line.width = 7.5, 16
    for s, color in zip(line.series, ("1F4E79", "A6A6A6")):
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 22000
        s.smooth = False
    line.legend.position = "b"
    line.display_blanks = "gap"
    ws.add_chart(line, f"J5")
    bar = BarChart()
    bar.type, bar.grouping = "col", "clustered"
    bar.title = "Total net $ by month"
    bar.add_data(Reference(ws, min_col=5, max_col=6, min_row=sh, max_row=se),
                 titles_from_data=True)
    bar.set_categories(Reference(ws, min_col=2, min_row=sh + 1, max_row=se))
    bar.y_axis.number_format = "#,##0"
    bar.height, bar.width = 7.5, 16
    for s, color in zip(bar.series, ("548235", "C9C9C9")):
        s.graphicalProperties.solidFill = color
        s.graphicalProperties.line.noFill = True
    bar.legend.position = "b"
    bar.display_blanks = "gap"
    ws.add_chart(bar, f"J21")

    # --- top products ---
    if top_rows:
        r = se + 2
        th = r
        for i, h in enumerate(["Top products", "Marketplace", f"Net Sales {year}",
                               f"Net Sales {year - 1}", "YoY %", "Units", "Contribution"]):
            _put(ws, f"{L(2 + i)}{th}", h, st.head)
        ws.row_dimensions[th].height = 26
        for k, p in enumerate(top_rows):
            rr = th + 1 + k
            sheet = f"'Products {p['market']}'"
            _put(ws, f"B{rr}", p["name"], st.label)
            _put(ws, f"C{rr}", p["market"], st.label)
            _put(ws, f"D{rr}", f"={sheet}!{PC['net']}{p['row']}", st.money)
            _put(ws, f"E{rr}", f"={sheet}!{PC['ly_net']}{p['row']}", st.money)
            _put(ws, f"F{rr}", f'=IFERROR(D{rr}/E{rr}-1,"")', st.pct)
            _put(ws, f"G{rr}", f"={sheet}!{PC['units']}{p['row']}", st.money, "#,##0")
            _put(ws, f"H{rr}", f"={sheet}!{PC['contribution']}{p['row']}", st.money)
        ws[f"B{th + len(top_rows) + 1}"] = ("Top products are by net sales this year, in each "
                                            "marketplace's own currency.")
        _apply(ws[f"B{th + len(top_rows) + 1}"], st.plain)
    for k, w in {"A": 2.5, "B": 34, "C": 15, "D": 15, "E": 13, "F": 12, "G": 15, "H": 13,
                 "I": 3}.items():
        ws.column_dimensions[k].width = w
    ws.sheet_properties.tabColor = "1F4E79"
    return ws


def product_rows(ws, mk, n=10):
    """First rows of a products sheet (already sorted by sales) for the Summary."""
    out = []
    r = 5
    while len(out) < n:
        sku = ws[f"B{r}"].value
        if sku in (None, "Total"):
            break
        title = str(ws[f"D{r}"].value or sku)
        out.append({"name": title[:60], "market": mk["label"], "row": r,
                    "sales": float(ws[f"F{r}"].value or 0)})
        r += 1
    return out
