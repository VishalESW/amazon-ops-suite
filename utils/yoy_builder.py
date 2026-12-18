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
        ws.column_dimensions[key].width = dim.width
        ws.column_dimensions[key].hidden = dim.hidden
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

    # --- seasonality table below the last block ---
    tail_to = starts[-1] + TAIL_GAP - 17          # template tail starts 17 rows above 135
    _copy_rows(tpl, ws, TAIL[0], TAIL[1], tail_to, {}, max_col)
    d = tail_to - TAIL[0]
    fx_row, yrs_row, m1 = 135 + d, 136 + d, 137 + d
    first_foreign = next((m for m in markets if m["currency"] in fx_cells), None)
    for c in range(9, 16):                        # I..O
        col = get_column_letter(c)
        v = ws.cell(row=yrs_row, column=c).value
        if v is not None and str(v).isdigit():
            ws.cell(row=yrs_row, column=c).value = str(year - (2025 - int(v)))
        ws.cell(row=fx_row, column=c).value = (f"=${fx_cells[first_foreign['currency']]}$3"
                                               if first_foreign else None)
        if c == 9:                                # template leaves the prior year blank
            for r in range(fx_row, m1 + 27):
                ws.cell(row=r, column=9)._style = copy(ws.cell(row=r, column=10)._style)
            ws.cell(row=m1 + 12, column=9).value = f"=SUM(I{m1}:I{m1 + 11})"
            for i in range(12):
                ws.cell(row=m1 + 14 + i, column=9).value = f'=IFERROR(I{m1 + i}/I${m1 + 12},"")'
            ws.cell(row=m1 + 26, column=9).value = f'=IFERROR(I{m1 + 12}/I${m1 + 12},"")'
        for i in range(12):
            terms = []
            for k, mk in enumerate(markets):
                ref = f"{col}{starts[k] + 4 + i}"
                if first_foreign and mk["currency"] == first_foreign["currency"]:
                    terms.append(f"{ref}*{col}${fx_row}")
                elif mk["currency"] in fx_cells:
                    terms.append(f"{ref}*${fx_cells[mk['currency']]}$3")
                else:
                    terms.append(ref)
            ws.cell(row=m1 + i, column=c).value = "=SUM(" + ",".join(terms) + ")"
    for r in range(m1 + 14, m1 + 27):            # shares: blank instead of #DIV/0!
        for c in range(10, 16):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and v.startswith("=") and "IFERROR" not in v:
                ws.cell(row=r, column=c).value = f'=IFERROR({v[1:]},"")'
    # seasonality budget: yearly total = the monthly budget (or the market table), split
    # by the monthly budget's own shape
    ws.cell(row=149 + d, column=5).value = (f"=IF(SUM($C$6:$C$17)>0,SUM($C$6:$C$17),"
                                            f"D{tot_r})")
    for i in range(12):
        ws.cell(row=151 + d + i, column=5).value = (f'=IFERROR(C{6 + i}/SUM($C$6:$C$17),"")')
    return ws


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
    st = X.Styles(proto)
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
    # tab order: Summary, Total YoY, market sheets, product sheets
    order = [summary, new_total] + sheets + [ps for ps, _ in prod_sheets]
    wb._sheets = order
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True
    wb.save(output_path)
    return output_path
