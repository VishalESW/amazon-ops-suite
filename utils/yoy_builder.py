"""Build the YoY Amazon Sales workbook from assets/yoy_report_template.xlsx.

The template is the reference workbook with its figures removed, so fonts, fills,
borders, number formats, widths, merges and formulas are exactly the reference's.

  * One market sheet per marketplace ("Amazon USA", "Amazon Canada", ...): ten year
    blocks of 17 rows (newest first). Raw columns are filled with values; every other
    column keeps the template formulas.
  * "Amazon Total YoY": one block per marketplace (38 rows, stride 39) comparing each
    month across the last 8 years, the budget table in the home currency, and the
    seasonality table. Blocks are copied from the template and re-pointed.
"""

import calendar
import os
import re
from copy import copy

from openpyxl import load_workbook
from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.utils import get_column_letter

TEMPLATE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        "assets", "yoy_report_template.xlsx")
TOTAL = "Amazon Total YoY"
PROTO = "Amazon USA"            # market-sheet prototype in the template
BLOCK_A = (1, 40)               # first market block + budget table (template rows)
BLOCK_B = (41, 79)              # block used for the 2nd..nth marketplace
STRIDE = 39
TAIL = (118, 163)               # seasonality table, 55 rows below the last block start
TAIL_GAP = 55
MKT_BLOCK = 17                  # rows per year block on a market sheet

# raw input columns on a market sheet -> data field
INPUT_COLS = {"C": "fbm_sales", "D": "fba_sales", "E": "other_sales", "F": "promos",
              "H": "fbm_returns", "I": "fba_returns", "L": "referral_fees", "M": "fba_fees",
              "N": "advertising", "O": "storage_fees", "Q": "other_costs"}
DASH_IF_ZERO = {"C", "H"}       # the reference shows '-' for no FBM activity

_SYM = {"USD": "$", "CAD": "$", "MXN": "$", "AUD": "$", "SGD": "$", "BRL": "R$",
        "GBP": "£", "EUR": "€", "SEK": "kr", "PLN": "zł", "TRY": "₺", "AED": "AED",
        "INR": "₹", "JPY": "¥", "SAR": "SAR"}
_REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")


# ------------------------------------------------------------------ helpers ---

def _money_fmt(currency):
    sym = _SYM.get(currency, currency)
    if sym == "$":
        return None                                  # keep the template's $ format
    return (f'_-[${sym}]* #,##0.00_-;\\-[${sym}]* #,##0.00_-;_-[${sym}]* "-"??_-;_-@_-')


def _is_money(fmt):
    return '"$"' in fmt or "[$£" in fmt or "[$" in fmt


def _shift(formula, lo, hi, delta, sheet_map):
    """Move in-sheet refs whose row is inside [lo, hi] by delta; rename sheet refs."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    tok = Tokenizer(formula)
    out = []
    for t in tok.items:
        v = t.value
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            if "!" in v:
                sheet, addr = v.rsplit("!", 1)
                name = sheet.strip("'")
                v = f"'{sheet_map.get(name, name)}'!{addr}"
            else:
                v = _REF_RE.sub(lambda m: f"{m.group(1)}{m.group(2)}{m.group(3)}"
                                f"{int(m.group(4)) + delta if lo <= int(m.group(4)) <= hi else m.group(4)}",
                                v)
        out.append(v)
    return "=" + "".join(out)


def _copy_rows(src, dst, r1, r2, to_row, sheet_map, max_col):
    delta = to_row - r1
    for r in range(r1, r2 + 1):
        for c in range(1, max_col + 1):
            s = src.cell(row=r, column=c)
            d = dst.cell(row=r + delta, column=c)
            d.value = _shift(s.value, r1, r2, delta, sheet_map)
            if s.has_style:
                d._style = copy(s._style)
        h = src.row_dimensions[r].height
        if h:
            dst.row_dimensions[r + delta].height = h
    for m in src.merged_cells.ranges:
        if r1 <= m.min_row and m.max_row <= r2:
            dst.merge_cells(start_row=m.min_row + delta, start_column=m.min_col,
                            end_row=m.max_row + delta, end_column=m.max_col)


def _retitle(ws, r1, r2, old, new):
    for r in range(r1, r2 + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v == old:
                ws.cell(row=r, column=c).value = new


def _set_money_format(ws, r1, r2, currency):
    fmt = _money_fmt(currency)
    if not fmt:
        return
    for row in ws.iter_rows(min_row=r1, max_row=r2):
        for c in row:
            if c.number_format and _is_money(c.number_format):
                c.number_format = fmt


# ------------------------------------------------------------ market sheets ---

def _market_sheet(wb, proto, mk, year, idx, cogs_pct=None):
    ws = wb.copy_worksheet(proto)
    ws.title = f"__mkt{idx}"                     # renamed once the template sheets are gone
    ws.sheet_properties.tabColor = copy(proto.sheet_properties.tabColor)
    ws.sheet_view.showGridLines = proto.sheet_view.showGridLines
    for k in range(10):
        r0 = 2 + MKT_BLOCK * k
        y = year - k
        ws.cell(row=r0, column=3).value = f"{y} {mk['label'].upper()}"
        hdr = r0 + 2
        if cogs_pct is not None:
            pct = f"{cogs_pct:g}"
            ws.cell(row=hdr, column=16).value = f"COGS ({pct}%)"
        for i in range(12):
            r = r0 + 3 + i
            # COGS reads the % in its own block's header
            # COGS = sales x (1 - the % in the header); reads any "nn" or "nn.n" before "%"
            ws.cell(row=r, column=16).value = (
                f'=SUM(C{r}:D{r})*(1-MID(P${hdr},FIND("(",P${hdr})+1,'
                f'FIND("%",P${hdr})-FIND("(",P${hdr})-1)/100)')
            data = (mk["years"].get(y) or {}).get(i + 1)
            for col, field in INPUT_COLS.items():
                cell = ws[f"{col}{r}"]
                if data is None:
                    cell.value = None
                    continue
                v = round(float(data.get(field, 0.0)), 2)
                cell.value = "-" if (col in DASH_IF_ZERO and abs(v) < 0.005) else v
    _set_money_format(ws, 1, ws.max_row, mk["currency"])
    return ws


# --------------------------------------------------------------- total sheet ---

def _total_sheet(wb, tpl, markets, year, base, fx_cells, fx_rates, budget=None):
    ws = wb.create_sheet("tmp_total", 0)
    max_col = tpl.max_column
    for key, dim in tpl.column_dimensions.items():
        lo, hi = (dim.min or 0), (dim.max or 0)
        cols = range(lo, hi + 1) if lo and hi >= lo else [None]
        for c in cols:
            k = get_column_letter(c) if c else key
            ws.column_dimensions[k].width = dim.width
            ws.column_dimensions[k].hidden = False     # set below from the data
    ws.sheet_properties.tabColor = copy(tpl.sheet_properties.tabColor)
    ws.sheet_view.showGridLines = tpl.sheet_view.showGridLines

    sheet_names = [f"Amazon {m['label']}" for m in markets]
    starts = []
    for i, mk in enumerate(markets):
        if i == 0:
            _copy_rows(tpl, ws, BLOCK_A[0], BLOCK_A[1], 1, {"Amazon USA": sheet_names[0]},
                       max_col)
            start = 2
            _retitle(ws, 1, 40, "AMAZON US", f"AMAZON {mk['code']}")
        else:
            to = BLOCK_B[0] + STRIDE * (i - 1)
            _copy_rows(tpl, ws, BLOCK_B[0], BLOCK_B[1], to, {"Amazon Canada": sheet_names[i]},
                       max_col)
            start = to
            _retitle(ws, to, to + 3, "AMAZON CA", f"AMAZON {mk['code']}")
        starts.append(start)
        _set_money_format(ws, start + 2, start + 37, mk["currency"])
    # years: H..O = year .. year-7 in every block header (template rows 5 / 44)
    for start in starts:
        hdr = start + 3
        for c in range(1, max_col + 1):
            v = ws.cell(row=hdr, column=c).value
            if isinstance(v, (str, int)) and str(v).isdigit() and 2000 <= int(v) <= 2100:
                ws.cell(row=hdr, column=c).value = str(year - (2025 - int(v)))
        yr_hdr = start + 22                       # % tables (template rows 24 / 63)
        for c in range(1, max_col + 1):
            v = ws.cell(row=yr_hdr, column=c).value
            if isinstance(v, (str, int)) and str(v).isdigit() and 2000 <= int(v) <= 2100:
                ws.cell(row=yr_hdr, column=c).value = str(year - (2025 - int(v)))

    # --- budget block (cols B-E): home currency, one FX cell per other currency ---
    ws["C2"] = ws["D2"] = ws["E2"] = ws["C3"] = ws["D3"] = ws["E3"] = None
    for (cur, col) in fx_cells.items():
        ws[f"{col}2"] = f"{cur} -> {base}"
        ws[f"{col}3"] = fx_rates.get(cur)         # ECB rate today; editable
        ws[f"{col}3"]._style = copy(tpl["C3"]._style)
        ws[f"{col}2"]._style = copy(tpl["C2"]._style)
    budget = budget or {}
    monthly = (budget.get("monthly") or []) + [None] * 12
    ws["C4"] = f"Sales Budget ({base})"
    ws["D4"] = f"Sales Actuals ({base})"
    for col in "BCDE":                            # budget vs actual is for the report year
        ws[f"{col}5"] = str(year)
    for i in range(12):
        r = 6 + i
        terms = []
        for k, mk in enumerate(markets):
            ref = f"Z{starts[k] + 4 + i}"           # net product sales, report year
            col = fx_cells.get(mk["currency"])
            terms.append(f"{ref}*{col}$3" if col else ref)
        ws[f"D{r}"] = "=SUM(" + ",".join(terms) + ")"
        ws[f"C{r}"] = monthly[i]
    bfmt = _money_fmt(base)
    if bfmt:
        for r in range(6, 22):
            for col in "CD":
                if ws[f"{col}{r}"].number_format and _is_money(ws[f"{col}{r}"].number_format):
                    ws[f"{col}{r}"].number_format = bfmt
    ws["C23"] = f"Budget {year}"
    ws["D23"] = base
    for r in range(24, 29):
        ws[f"C{r}"] = ws[f"D{r}"] = None
    mkt_budget = budget.get("markets") or {}
    for k, mk in enumerate(markets[:4]):
        ws[f"C{24 + k}"] = mk["code"] if mk["code"] != "US" else "USA"
        ws[f"D{24 + k}"] = mkt_budget.get(mk["id"])
    tot_r = 24 + min(len(markets), 4)
    ws[f"C{tot_r}"] = "Total"
    ws[f"D{tot_r}"] = f"=SUM(D24:D{tot_r - 1})"
    for r in range(24, tot_r + 1):
        for col in "CD":
            ws[f"{col}{r}"]._style = copy(tpl[f"{col}{24 if r < tot_r else 28}"]._style)

    # --- seasonality: gross sales by month for the last 8 years (+ budget) ---
    from utils import yoy_extras as X
    hs = X.Styles(currency_fmt=X.money_fmt(base))
    r0 = starts[-1] + 38
    year_cols = [get_column_letter(c) for c in range(8, 16)]        # H..O = year..year-7
    first_foreign = next((m for m in markets if m["currency"] in fx_cells), None)
    X._put(ws, f"E{r0}", f"Seasonality – gross sales by month ({base})", hs.title)
    ws.merge_cells(f"E{r0}:O{r0}")
    ws.row_dimensions[r0].height = 22
    fx_row = None
    if first_foreign:
        fx_row = r0 + 1
        X._put(ws, f"G{fx_row}", f"{first_foreign['currency']} → {base}", hs.label)
        for cl in year_cols:
            X._put(ws, f"{cl}{fx_row}", f"=${fx_cells[first_foreign['currency']]}$3", hs.money,
                   "0.0000")
    hdr = r0 + 2
    for cl, val in [("E", "Budget"), ("G", "Month")] + \
            [(cl, year - i) for i, cl in enumerate(year_cols)]:
        X._put(ws, f"{cl}{hdr}", val, hs.head, "0")
    ws.row_dimensions[hdr].height = 18
    m1 = hdr + 1
    tot = m1 + 12
    for i in range(12):
        r = m1 + i
        X._put(ws, f"G{r}", calendar.month_name[i + 1], hs.label)
        X._put(ws, f"E{r}", f'=IF(N($C${6 + i})=0,"",$C${6 + i})', hs.money)
        for cl in year_cols:
            terms = []
            for k, mk in enumerate(markets):
                ref = f"{cl}{starts[k] + 4 + i}"
                if first_foreign and mk["currency"] == first_foreign["currency"]:
                    terms.append(f"{ref}*{cl}${fx_row}")
                elif mk["currency"] in fx_cells:
                    terms.append(f"{ref}*${fx_cells[mk['currency']]}$3")
                else:
                    terms.append(ref)
            X._put(ws, f"{cl}{r}", "=SUM(" + ",".join(terms) + ")", hs.money)
    X._put(ws, f"G{tot}", "Total", hs.t_label)
    for cl in ["E"] + year_cols:
        X._put(ws, f"{cl}{tot}", f"=SUM({cl}{m1}:{cl}{tot - 1})", hs.t_money)
    sh = tot + 2
    for cl, val in [("E", "Budget"), ("G", "Share of year")] + \
            [(cl, year - i) for i, cl in enumerate(year_cols)]:
        X._put(ws, f"{cl}{sh}", val, hs.head, "0")
    ws.row_dimensions[sh].height = 18
    for i in range(12):
        r = sh + 1 + i
        X._put(ws, f"G{r}", calendar.month_name[i + 1], hs.label)
        for cl in ["E"] + year_cols:
            X._put(ws, f"{cl}{r}", f'=IF({cl}{m1 + i}="","",IFERROR({cl}{m1 + i}/{cl}${tot},""))', hs.pct)
    X._put(ws, f"G{sh + 13}", "Total", hs.t_label)
    for cl in ["E"] + year_cols:
        X._put(ws, f"{cl}{sh + 13}", f'=IFERROR({cl}{tot}/{cl}${tot},"")', hs.t_pct)

    # chart: this year vs last year vs budget, beside the table
    from openpyxl.chart import LineChart, Reference
    ch = LineChart()
    ch.title = f"Gross sales by month ({base})"
    for col in (5, 8, 9):                                     # Budget, this year, last year
        ch.add_data(Reference(ws, min_col=col, min_row=hdr, max_row=tot - 1), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=7, min_row=m1, max_row=tot - 1))
    for srs, color, dash in zip(ch.series, ("A6A6A6", "1F4E79", "ED7D31"), ("dash", None, None)):
        srs.graphicalProperties.line.solidFill = color
        srs.graphicalProperties.line.width = 22000
        if dash:
            srs.graphicalProperties.line.dashStyle = dash
        srs.smooth = False
    ch.y_axis.number_format = "#,##0"
    ch.y_axis.majorGridlines = None
    ch.legend.position = "b"
    ch.display_blanks = "gap"
    ch.height, ch.width = 8.5, 17
    ws.add_chart(ch, f"Q{hdr}")
    # current-year months that haven't happened: blank so the chart shows a gap
    last = max((int(m) for mk in markets for m in (mk["years"].get(year) or {})), default=12)
    for i in range(last, 12):
        ws[f"H{m1 + i}"].value = None

    # "Month" header over the label column of each % table
    for st0 in starts:
        c = ws[f"G{st0 + 22}"]
        c.value = "Month"
        c._style = copy(ws[f"Q{st0 + 22}"]._style)

    # --- budget box (C23:D..): bordered like the tables above it ---
    X._put(ws, "C23", f"Budget {year}", hs.head)
    X._put(ws, "D23", base, hs.head)
    for r in range(24, tot_r):
        X._put(ws, f"C{r}", ws[f"C{r}"].value, hs.label)
        X._put(ws, f"D{r}", ws[f"D{r}"].value, hs.money)
    X._put(ws, f"C{tot_r}", "Total", hs.t_label)
    X._put(ws, f"D{tot_r}", ws[f"D{tot_r}"].value, hs.t_money)
    return ws


_YOY_RE = re.compile(r'^=IFERROR\((\$?[A-Z]+\d+)/(\$?[A-Z]+\d+)-1,""\)$')


def _tidy(total, sheets, markets, year):
    """Collapse years with no data (grouped, so '+' re-opens them) and blank YoY % for
    months that haven't happened yet."""
    have = {year, year - 1}
    for mk in markets:
        for y, months in (mk.get("years") or {}).items():
            if any(months.values()):
                have.add(int(y))
    # Amazon Total YoY: 11 metric groups of 8 year columns + YoY, from H, every 9 columns
    for g in range(11):
        for i in range(8):
            dim = total.column_dimensions[get_column_letter(8 + 9 * g + i)]
            hide = (year - i) not in have
            dim.hidden, dim.outlineLevel = hide, (1 if hide else 0)
    total.sheet_format.outlineLevelCol = 1
    for row in total.iter_rows():
        for c in row:
            m = _YOY_RE.match(c.value) if isinstance(c.value, str) else None
            if m:
                c.value = f'=IF(N({m.group(1)})=0,"",IFERROR({m.group(1)}/{m.group(2)}-1,""))'
    # marketplace sheets: one 17-row block per year
    for ws in sheets:
        for k in range(10):
            hide = (year - k) not in have
            for r in range(2 + MKT_BLOCK * k, 2 + MKT_BLOCK * (k + 1)):
                rd = ws.row_dimensions[r]
                rd.hidden, rd.outlineLevel = hide, (1 if hide else 0)
        ws.sheet_format.outlineLevelRow = 1


def fx_rates(base, currencies):
    """{currency: rate to base} from the ECB reference rates (frankfurter.app); only the
    currency codes are sent. Missing rates stay blank for the user to type."""
    if not currencies:
        return {}
    try:
        import requests
        r = requests.get("https://api.frankfurter.app/latest",
                         params={"from": base, "to": ",".join(currencies)}, timeout=10)
        rates = r.json().get("rates", {}) if r.ok else {}
        return {c: round(1 / v, 4) for c, v in rates.items() if v}
    except Exception:  # noqa: BLE001 — offline / blocked: user types the rate
        return {}


# --------------------------------------------------------------------- build ---

def build_yoy_report(data, output_path):
    """data = utils.yoy_data.assemble(...) result."""
    wb = load_workbook(TEMPLATE)
    tpl, proto = wb[TOTAL], wb[PROTO]
    year = data["meta"]["year"]
    base = data["meta"]["base_currency"]
    markets = data["markets"] or [{"id": "", "label": "USA", "code": "US", "currency": base,
                                   "years": {}}]
    foreign = []
    for m in markets:
        if m["currency"] != base and m["currency"] not in foreign:
            foreign.append(m["currency"])
    fx_cells = {cur: col for cur, col in zip(foreign, "CDE")}

    inputs = data.get("inputs") or {}
    cogs = inputs.get("cogs_pct") or {}
    sheets = [_market_sheet(wb, proto, mk, year, i, cogs.get(mk["id"]))
              for i, mk in enumerate(markets)]
    rates = fx_rates(base, list(fx_cells))
    rates.update({k: v for k, v in (inputs.get("fx") or {}).items() if v})   # saved wins
    budget = (inputs.get("budget") or {}).get(str(year)) or {}
    new_total = _total_sheet(wb, tpl, markets, year, base, fx_cells, rates, budget)

    # additions: unit-cost COGS, product sheets, summary (styles from the reference)
    from utils import yoy_extras as X
    st = X.Styles(currency_fmt=X.money_fmt(base))
    unit_costs = inputs.get("unit_costs") or {}
    prod_sheets = []
    for ws_m, mk in zip(sheets, markets):
        X.unit_cost_cogs(ws_m, mk, year, unit_costs, cogs.get(mk["id"]))
        ps = X.products_sheet(wb, st, mk, year, unit_costs)
        if ps is not None:
            prod_sheets.append((ps, mk))
    months_with_data = {int(m) for mk in markets for m in (mk["years"].get(year) or {})}
    top = sorted((row for ps, mk in prod_sheets for row in X.product_rows(ps, mk)),
                 key=lambda r: -r["sales"])[:10]
    summary = X.summary_sheet(wb, st, markets, year, base, fx_cells, months_with_data, top)
    keep = {id(ws) for ws in sheets} | {id(new_total), id(summary)} | \
        {id(ps) for ps, _ in prod_sheets}
    for ws in list(wb.worksheets):                # drop the template's own sheets
        if id(ws) not in keep:
            wb.remove(ws)
    new_total.title = TOTAL
    for ws, mk in zip(sheets, markets):
        ws.title = f"Amazon {mk['label']}"
    _tidy(new_total, sheets, markets, year)
    # tab order: Summary, Total YoY, market sheets, product sheets
    order = [summary, new_total] + sheets + [ps for ps, _ in prod_sheets]
    wb._sheets = order
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(output_path)
    return output_path
