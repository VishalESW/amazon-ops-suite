"""Build the 11-sheet Amazon Monthly Performance Report workbook (v1).

Mirrors the reference template ("Amazon Monthly Report Sample"):
  - Raw-data tabs (Sales by ASIN, Daily Trend, Advertising, Inventory, Subscribe &
    Save inputs, P&L inputs, Payout inputs) hold VALUES — blue text = typed/pulled.
  - Summary, Product Performance, Product P&L and Profit & Payout are LIVE FORMULAS
    linking to the raw tabs — green text = linked — so editing any raw cell
    recalculates the whole report.
  - Every product-keyed tab lists products in the SAME order, so rows line up
    (the template's own rule: "keep the same product order on every tab").

v1 has no Sellerise: Subscribe & Save, settlement lines, returns, FBA fees and COGS
are left as editable input cells (blue / yellow) with a note to fill or connect
Sellerise (v2). Input: the dict from utils.report_data.assemble_report.
"""

import calendar
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from utils.report_style import apply_reference_style

# ----------------------------------------------------------------- styling ---
NAVY, WHITE, GREY = "232F3E", "FFFFFF", "666666"
CARD_BG, ROW_BG, TOT_BG, YELLOW = "F7F9FC", "FAFAFA", "F2F2F2", "FFFF00"
GROUP = {"sales": NAVY, "ads": "C55A11", "sns": "2E75B6", "stock": "7030A0",
         "profit": "548235", "next": "FF9900"}
FN = "Arial"

F_TITLE = Font(name=FN, size=15, bold=True, color=WHITE)
F_SUB = Font(name=FN, size=9, color=GREY)
F_H = Font(name=FN, size=10, bold=True, color=WHITE)
F_SEC = Font(name=FN, size=12, bold=True, color=NAVY)
F_IN = Font(name=FN, size=10, color="0000FF")     # typed / pulled raw data
F_LINK = Font(name=FN, size=10, color="008000")   # linked from another tab
F_CALC = Font(name=FN, size=10)                   # formula
F_TOT = Font(name=FN, size=10, bold=True)
F_NOTE = Font(name=FN, size=9, italic=True, color=GREY)

_thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)

PCT = '0.0%;-0.0%;-'
CHG = '+0.0%;-0.0%;0.0%'
INT = '#,##0;-#,##0;-'
DEC = '#,##0.0;-#,##0.0;-'
PTS = '+0.0" pts";-0.0" pts";0.0" pts"'

SHEETS = ["Summary", "Product Performance", "Product P&L", "Subscribe & Save",
          "Sales by ASIN", "Daily Trend", "Advertising", "Inventory",
          "Profit & Payout", "Action Log", "Guide & Glossary"]

_SYM = {"INR": "₹", "USD": "$", "GBP": "£", "EUR": "€", "CAD": "$",
        "AUD": "$", "JPY": "¥", "MXN": "$", "AED": "AED "}
_REFERRAL = {"INR": 0.12}            # template default for Amazon.in; else 15%


NO_SKU = "No FBA SKU"


def stock_status(p, days, threshold=30):
    """Same rule as the Inventory tab's Status formula (so highlights/plan agree)."""
    if not p.get("sku"):
        return NO_SKU
    avail, inbound = p.get("available", 0) or 0, p.get("inbound", 0) or 0
    daily = (p.get("units", 0) or 0) / days
    cover = ((avail + inbound) / daily) if daily else (0 if avail + inbound == 0 else 999)
    if avail == 0:
        return "OUT OF STOCK"
    if cover < threshold:
        return "RESTOCK NOW"
    return "OVERSTOCK" if cover > 120 else "Healthy"


def _money(sym):
    return f'"{sym}"#,##0;-"{sym}"#,##0;-'


def _q(name):
    return f"'{name}'"


# ----------------------------------------------------------------- helpers ---

def _title(ws, text, last_col):
    ws.cell(row=1, column=1, value=text).font = F_TITLE
    for c in range(1, last_col + 1):
        ws.cell(row=1, column=c).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.row_dimensions[1].height = 24
    ws.cell(row=1, column=1).alignment = Alignment(vertical="center")


def _sub(ws, text, row=2):
    ws.cell(row=row, column=1, value=text).font = F_SUB


def _hdr(ws, row, headers, start=1, fill=NAVY):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start + i, value=h)
        c.font, c.border = F_H, BORDER
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30


def _put(ws, r, c, v, fmt=None, font=F_CALC, fill=None):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font, cell.border = font, BORDER
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    return cell


def _total_row(ws, r, last_col, label="TOTAL"):
    for c in range(1, last_col + 1):
        cell = ws.cell(row=r, column=c)
        cell.fill = PatternFill("solid", fgColor=TOT_BG)
        cell.border = BORDER
        cell.font = F_TOT
    ws.cell(row=r, column=1, value=label).font = F_TOT


def _widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _placeholder_products(asins):
    if asins:
        return asins
    return [{"asin": "—", "sku": "", "title": "No product data for this period",
             "sessions": 0, "page_views": 0, "units": 0, "orders": 0, "sales": 0.0,
             "conversion": 0.0, "buy_box": 0.0, "asp": 0.0, "last_sales": 0.0,
             "impressions": 0, "clicks": 0, "ad_spend": 0.0, "ad_sales": 0.0,
             "ad_orders": 0, "available": 0, "inbound": 0, "reserved": 0,
             "days_of_cover": 0, "aged_90": "", "stock_status": "", "avg_daily": 0}]


# ============================================================== raw tabs ====

def _sales_by_asin(ws, P, money, M):
    _title(ws, "Sales & Traffic by ASIN (raw data)", 13)
    _sub(ws, "Source: SP-API Business Report — Detail Page Sales and Traffic by Child "
             f"Item ({M['month_label']}). Pulled automatically; blue cells can be overwritten.")
    _hdr(ws, 4, ["ASIN", "SKU", "Product", "Sessions", "Page Views", "Units Ordered",
                 f"Ordered Sales ({M['sym'].strip()})", "Orders", "Conversion %",
                 "Buy Box %", f"Avg Selling Price ({M['sym'].strip()})",
                 f"Last Month Sales ({M['sym'].strip()})", "Sales Change vs Last Month"])
    for i, p in enumerate(P):
        r = 5 + i
        _put(ws, r, 1, p["asin"], font=F_IN)
        _put(ws, r, 2, p.get("sku", ""), font=F_IN)
        _put(ws, r, 3, p["title"], font=F_IN)
        _put(ws, r, 4, p["sessions"], INT, F_IN)
        _put(ws, r, 5, p["page_views"], INT, F_IN)
        _put(ws, r, 6, p["units"], INT, F_IN)
        _put(ws, r, 7, round(p["sales"], 2), money, F_IN)
        _put(ws, r, 8, p["orders"], INT, F_IN)
        _put(ws, r, 9, f"=IFERROR(H{r}/D{r},0)", PCT)
        _put(ws, r, 10, round(p["buy_box"], 4), PCT, F_IN)
        _put(ws, r, 11, f"=IFERROR(G{r}/F{r},0)", money)
        _put(ws, r, 12, round(p["last_sales"], 2), money, F_IN)
        _put(ws, r, 13, f"=IFERROR(G{r}/L{r}-1,0)", CHG)
    a, b, t = 5, 4 + len(P), 5 + len(P)
    _total_row(ws, t, 13)
    for col in "DEFGHL":
        _put(ws, t, ord(col) - 64, f"=SUM({col}{a}:{col}{b})",
             money if col in "GL" else INT, F_TOT, TOT_BG)
    _put(ws, t, 9, f"=IFERROR(H{t}/D{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 10, f"=IFERROR(SUMPRODUCT(J{a}:J{b},D{a}:D{b})/SUM(D{a}:D{b}),0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 11, f"=IFERROR(G{t}/F{t},0)", money, F_TOT, TOT_BG)
    _put(ws, t, 13, f"=IFERROR(G{t}/L{t}-1,0)", CHG, F_TOT, TOT_BG)
    _widths(ws, {"A": 13, "B": 16, "C": 34, "D": 10, "E": 11, "F": 10, "G": 14,
                 "H": 9, "I": 11, "J": 10, "K": 13, "L": 15, "M": 13})
    ws.freeze_panes = "D5"
    return t


def _daily(ws, D, money, M):
    _title(ws, "Daily Sales Trend", 8)
    _sub(ws, "Source: SP-API Business Report — Sales and Traffic by Date. "
             "Totals match the Sales by ASIN tab.")
    _hdr(ws, 4, ["Date", "Day", f"Ordered Sales ({M['sym'].strip()})", "Units", "Orders",
                 "Sessions", "Conversion %"])
    _hdr(ws, 4, ["What happened"], start=9)
    rows = D or [{"date": "", "day": "", "sales": 0, "units": 0, "orders": 0, "sessions": 0}]
    for i, d in enumerate(rows):
        r = 5 + i
        try:
            dv = date.fromisoformat(d["date"]) if d["date"] else ""
        except ValueError:
            dv = d["date"]
        _put(ws, r, 1, dv, "DD-MMM-YY", F_IN)
        _put(ws, r, 2, d["day"])
        _put(ws, r, 3, round(d["sales"], 2), money, F_IN)
        _put(ws, r, 4, d["units"], INT, F_IN)
        _put(ws, r, 5, d["orders"], INT, F_IN)
        _put(ws, r, 6, d["sessions"], INT, F_IN)
        _put(ws, r, 7, f"=IFERROR(E{r}/F{r},0)", PCT)
        _put(ws, r, 9, "", font=F_IN)
    a, b, t = 5, 4 + len(rows), 5 + len(rows)
    _total_row(ws, t, 7)
    for c, col in ((3, "C"), (4, "D"), (5, "E"), (6, "F")):
        _put(ws, t, c, f"=SUM({col}{a}:{col}{b})", money if c == 3 else INT, F_TOT, TOT_BG)
    _put(ws, t, 7, f"=IFERROR(E{t}/F{t},0)", PCT, F_TOT, TOT_BG)
    _widths(ws, {"A": 12, "B": 7, "C": 15, "D": 9, "E": 9, "F": 10, "G": 12, "H": 3, "I": 50})
    ws.freeze_panes = "A5"
    return len(rows)


def _ad_row(ws, r, label, sub, m, money):
    _put(ws, r, 1, label, font=F_IN)
    _put(ws, r, 2, sub, font=F_IN)
    _put(ws, r, 3, m.get("impressions", 0), INT, F_IN)
    _put(ws, r, 4, m.get("clicks", 0), INT, F_IN)
    _put(ws, r, 5, round(m.get("spend", m.get("ad_spend", 0)), 2), money, F_IN)
    _put(ws, r, 6, round(m.get("ad_sales", 0), 2), money, F_IN)
    _put(ws, r, 7, m.get("ad_orders", 0), INT, F_IN)
    _put(ws, r, 8, f"=IFERROR(D{r}/C{r},0)", '0.00%;-0.00%;-')
    _put(ws, r, 9, f"=IFERROR(E{r}/D{r},0)", money.replace("#,##0", "#,##0.00"))
    _put(ws, r, 10, f"=IFERROR(E{r}/F{r},0)", PCT)
    _put(ws, r, 11, f"=IFERROR(F{r}/E{r},0)", '0.00"x";-0.00"x";-')


def _ad_total(ws, t, a, b, money):
    _total_row(ws, t, 11)
    for c, col in ((3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G")):
        _put(ws, t, c, f"=SUM({col}{a}:{col}{b})", money if c in (5, 6) else INT, F_TOT, TOT_BG)
    _put(ws, t, 8, f"=IFERROR(D{t}/C{t},0)", '0.00%;-0.00%;-', F_TOT, TOT_BG)
    _put(ws, t, 9, f"=IFERROR(E{t}/D{t},0)", money.replace("#,##0", "#,##0.00"), F_TOT, TOT_BG)
    _put(ws, t, 10, f"=IFERROR(E{t}/F{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 11, f"=IFERROR(F{t}/E{t},0)", '0.00"x";-0.00"x";-', F_TOT, TOT_BG)


def _advertising(ws, P, C, S, money, M):
    _title(ws, "Advertising Performance", 11)
    _sub(ws, "Source: AdLabs (Amazon Ads — Sponsored Products / Brands / Display) for "
             f"{M['month_label']}. Pulled automatically.")
    s = M["sym"].strip()
    cols = ["Impressions", "Clicks", f"Spend ({s})", f"Ad Sales ({s})", "Ad Orders",
            "CTR", f"CPC ({s})", "ACoS", "ROAS"]
    # A. By campaign
    ws.cell(row=3, column=1, value="A. By Campaign").font = F_SEC
    _hdr(ws, 4, ["Campaign", "Type"] + cols)
    camps = C or [{"name": "No campaign data", "type": "", "impressions": 0, "clicks": 0,
                   "spend": 0, "ad_sales": 0, "ad_orders": 0}]
    if len(camps) > 15:   # keep the tab readable; the rest roll into one row so totals hold
        rest = camps[15:]
        other = {"name": f"All other campaigns ({len(rest)})", "type": "Mixed"}
        for k in ("impressions", "clicks", "spend", "ad_sales", "ad_orders"):
            other[k] = sum(c.get(k, 0) for c in rest)
        camps = camps[:15] + [other]
    for i, m in enumerate(camps):
        _ad_row(ws, 5 + i, m["name"], m.get("type", ""), m, money)
    a_tot = 5 + len(camps)
    _ad_total(ws, a_tot, 5, a_tot - 1, money)
    # B. By product — SAME product order as every other tab
    rb = a_tot + 3
    ws.cell(row=rb, column=1, value="B. By Product (Advertised Product report)").font = F_SEC
    _hdr(ws, rb + 1, ["Product", "ASIN"] + cols)
    p0 = rb + 2
    for i, p in enumerate(P):
        _ad_row(ws, p0 + i, p["title"], p["asin"], p, money)
    b_tot = p0 + len(P)
    _ad_total(ws, b_tot, p0, b_tot - 1, money)
    chk = b_tot + 1
    ws.cell(row=chk, column=1, value="Check: product spend should equal campaign spend →").font = F_NOTE
    _put(ws, chk, 5, f'=IF(ROUND(E{b_tot}-E{a_tot},0)=0,"OK","Differs — unadvertised/other spend")')
    # C. Top search terms
    rc = chk + 2
    ws.cell(row=rc, column=1, value="C. Top Search Terms").font = F_SEC
    _hdr(ws, rc + 1, ["Search Term", "Campaign"] + cols)
    terms = S or [{"term": "No search-term data", "campaign": "", "impressions": 0,
                   "clicks": 0, "spend": 0, "ad_sales": 0, "ad_orders": 0}]
    for i, m in enumerate(terms):
        _ad_row(ws, rc + 2 + i, m["term"], m.get("campaign", ""), m, money)
    _widths(ws, {"A": 38, "B": 26, "C": 12, "D": 9, "E": 12, "F": 13, "G": 10,
                 "H": 8, "I": 9, "J": 8, "K": 8})
    return a_tot, p0, b_tot, rc, len(terms)


def _inventory(ws, P, M):
    _title(ws, "FBA Inventory Health", 10)
    _sub(ws, f"Source: SP-API FBA Inventory (live snapshot, generated {M['generated']}). "
             "Units sold = this month's units from Sales by ASIN.")
    _hdr(ws, 4, ["SKU", "Product", "Available", "Inbound", "Reserved", "Units Sold (month)",
                 "Avg Daily Sales", "Days of Cover", "Aged 90+ Days", "Status"])
    ws.cell(row=4, column=12, value="Restock threshold (days)").font = F_TOT
    _put(ws, 4, 13, 30, font=F_IN, fill=YELLOW)
    days = M["days"]
    for i, p in enumerate(P):
        r = 5 + i
        _put(ws, r, 1, p.get("sku", ""), font=F_IN)
        _put(ws, r, 2, p["title"], font=F_IN)
        _put(ws, r, 3, p.get("available", 0), INT, F_IN)
        _put(ws, r, 4, p.get("inbound", 0), INT, F_IN)
        _put(ws, r, 5, p.get("reserved", 0), INT, F_IN)
        _put(ws, r, 6, f"={_q('Sales by ASIN')}!F{5 + i}", INT, F_LINK)
        _put(ws, r, 7, f"=F{r}/{days}", DEC)
        # No sales velocity: show 999 (effectively unlimited cover) when stock exists.
        _put(ws, r, 8, f"=IF(G{r}=0,IF(C{r}+D{r}=0,0,999),(C{r}+D{r})/G{r})", DEC)
        _put(ws, r, 9, p.get("aged_90", ""), INT, F_IN)
        if p.get("sku"):
            _put(ws, r, 10, f'=IF(C{r}=0,"OUT OF STOCK",IF(H{r}<$M$4,"RESTOCK NOW",'
                            f'IF(H{r}>120,"OVERSTOCK","Healthy")))')
        else:
            _put(ws, r, 10, NO_SKU)
    _widths(ws, {"A": 18, "B": 34, "C": 10, "D": 9, "E": 9, "F": 12, "G": 11, "H": 11,
                 "I": 11, "J": 14, "K": 3, "L": 22, "M": 8})
    ws.freeze_panes = "C5"


def _subscribe_save(ws, P, money, M, sales_tot_ref, prev_sales, SR=None, trend_sales=None):
    sns = (SR or {}).get("sns")
    trend = (SR or {}).get("sns_trend") or {}
    _title(ws, "Subscribe & Save (S&S) Performance", 14)
    if SR:
        _sub(ws, "Source: Sellerise Subscribe & Save dashboard (weekly data, may lag up to a week). "
                 "Active = subscribers at period end; New = new S&S buyers. Cancellations aren't "
                 "reported, so start-of-month and cancelled are left blank.")
    else:
        _sub(ws, "Source: Seller Central > Programs > Subscribe & Save > Performance. "
                 "Not available from SP-API/AdLabs — enter the blue cells, or connect "
                 "Sellerise to fill automatically.")
        ws.cell(row=3, column=1, value="⚠ S&S figures are blank until entered or Sellerise "
                                       "is connected.").font = F_NOTE
    s = M["sym"].strip()
    ws.cell(row=9, column=1, value="A. By Product").font = F_SEC
    _hdr(ws, 10, ["ASIN", "Product", "Enrolled in S&S?", "Seller Discount %",
                  "Active Subscriptions (start of month)", "New Subscriptions",
                  "Cancelled Subscriptions", "Active Subscriptions (end of month)", "Net Change",
                  "S&S Units Shipped", f"S&S Revenue ({s})", f"Discount Given ({s})",
                  "S&S Share of Product Units", "Cancellation Rate"])
    for i, p in enumerate(P):
        r = 11 + i
        _put(ws, r, 1, p["asin"])
        _put(ws, r, 2, p["title"])
        sn = (sns or {}).get(p["asin"])     # not `s` — that holds the currency symbol
        _put(ws, r, 3, ("Yes" if sn else "No") if sns is not None else "", font=F_IN)
        # Sellerise doesn't report the seller-funded discount: leave it for the user
        # rather than claim 0%.
        _put(ws, r, 4, None if sn else 0, PCT, F_IN)
        if sn:  # Sellerise gives end-of-period actives + new buyers (no cancellations)
            _put(ws, r, 5, None, INT, F_IN)
            _put(ws, r, 6, int(sn["new"]), INT, F_IN)
            _put(ws, r, 7, None, INT, F_IN)
            _put(ws, r, 8, int(sn["active"]), INT, F_IN)
            _put(ws, r, 9, None, '+#,##0;-#,##0;0')
            _put(ws, r, 10, int(sn["units"]), INT, F_IN)
            _put(ws, r, 11, round(sn["revenue"], 2), money, F_IN)
        else:
            for c in (5, 6, 7, 10):
                _put(ws, r, c, 0, INT, F_IN)
            _put(ws, r, 8, f"=E{r}+F{r}-G{r}", INT)
            _put(ws, r, 9, f"=H{r}-E{r}", '+#,##0;-#,##0;0')
            _put(ws, r, 11, 0, money, F_IN)
        _put(ws, r, 12, f"=IFERROR(K{r}*D{r}/(1-D{r}),0)", money)
        _put(ws, r, 13, f"=IFERROR(J{r}/{_q('Sales by ASIN')}!F{5 + i},0)", PCT)
        # Per-product cancellations aren't reported by Sellerise: no rate, not 0%.
        _put(ws, r, 14, None if sn else f"=IFERROR(G{r}/(E{r}+F{r}),0)", PCT)
    a, b, t = 11, 10 + len(P), 11 + len(P)
    _total_row(ws, t, 14)
    _put(ws, t, 3, f'=COUNTIF(C{a}:C{b},"Yes")&" of {len(P)} enrolled"', font=F_TOT, fill=TOT_BG)
    for c, col in ((5, "E"), (6, "F"), (7, "G"), (8, "H"), (9, "I"), (10, "J"), (11, "K"), (12, "L")):
        _put(ws, t, c, f"=SUM({col}{a}:{col}{b})", money if c in (11, 12) else INT, F_TOT, TOT_BG)
    _put(ws, t, 13, f"=IFERROR(J{t}/{_q('Sales by ASIN')}!F{sales_tot_ref},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 14, f"=IFERROR(G{t}/(E{t}+F{t}),0)", PCT, F_TOT, TOT_BG)
    y, mth = M["year"], M["month"]
    py_, pm_ = (y - 1, 12) if mth == 1 else (y, mth - 1)
    prev_tm = trend.get((py_, pm_))
    listed_active = sum(int(x["active"]) for a, x in (sns or {}).items()
                        if a in {p["asin"] for p in P})
    cur_tm = trend.get((y, mth))
    # Only when the account-wide trend agrees with this table (all S&S products are
    # listed) — otherwise start/cancelled would mix two different bases.
    implied = bool(sns) and bool(prev_tm) and (
        cur_tm is None or abs(int(cur_tm["active"]) - listed_active) <= max(2, 0.01 * listed_active))
    if implied:
        # Account level: start = last month's active subscribers; cancelled is implied
        # (start + new − end) because Sellerise has no cancellation data.
        _put(ws, t, 5, int(prev_tm["active"]), INT, F_TOT, TOT_BG)
        _put(ws, t, 7, f"=MAX(0,E{t}+F{t}-H{t})", INT, F_TOT, TOT_BG)
        _put(ws, t, 9, f"=H{t}-E{t}", '+#,##0;-#,##0;0', F_TOT, TOT_BG)
    elif sns:   # no start/cancel data: blank, not a misleading 0
        for c in (5, 7, 9, 14):
            _put(ws, t, c, None, INT, F_TOT, TOT_BG)
    ws.cell(row=t + 1, column=1, value="Note: S&S revenue is already included in Ordered Sales; "
                                       "'Discount Given' is informational and not deducted again "
                                       "in the P&L." + (" Start-of-month and cancelled are "
                                       "account totals (cancelled = start + new − end)."
                                       if implied else "")).font = F_NOTE
    # B. 6-month trend
    rt = t + 3
    ws.cell(row=rt, column=1, value="B. 6-Month Trend").font = F_SEC
    _hdr(ws, rt + 1, ["Month", "Active Subscriptions (end)", "New Subscriptions", "Cancelled",
                      "S&S Units", f"S&S Revenue ({s})", f"Total Ordered Sales ({s})",
                      "S&S % of Total Sales"])
    y, mth = M["year"], M["month"]
    months = []
    for k in range(5, -1, -1):
        mm, yy = mth - k, y
        while mm <= 0:
            mm += 12
            yy -= 1
        months.append((yy, mm))
    for i, (yy, mm) in enumerate(months):
        r = rt + 2 + i
        _put(ws, r, 1, f"{calendar.month_abbr[mm]} {yy}")
        if i == len(months) - 1:      # current month links the S&S table
            _put(ws, r, 2, f"=H{t}", INT, F_LINK)
            _put(ws, r, 3, f"=F{t}", INT, F_LINK)
            _put(ws, r, 4, f"=G{t}" if (implied or not sns) else "", INT, F_LINK)
            _put(ws, r, 5, f"=J{t}", INT, F_LINK)
            _put(ws, r, 6, f"=K{t}", money, F_LINK)
            _put(ws, r, 7, f"={_q('Sales by ASIN')}!G{sales_tot_ref}", money, F_LINK)
        else:
            tm = trend.get((yy, mm))
            prior = trend.get(months[i - 1]) if i else None
            _put(ws, r, 2, int(tm["active"]) if tm else "", INT, F_IN)
            _put(ws, r, 3, int(tm["new"]) if tm else "", INT, F_IN)
            # implied cancellations = prior month's actives + new − this month's actives
            _put(ws, r, 4, max(0, int(prior["active"] + tm["new"] - tm["active"]))
                 if (tm and prior) else "", INT, F_IN)
            _put(ws, r, 5, int(tm["units"]) if tm else "", INT, F_IN)
            _put(ws, r, 6, round(tm["revenue"], 2) if tm else "", money, F_IN)
            if i == len(months) - 2:      # previous month = Summary's prior-month sales
                _put(ws, r, 7, "=Summary!F12", money, F_LINK)
            else:
                ts = (trend_sales or {}).get(f"{yy:04d}-{mm:02d}")
                _put(ws, r, 7, round(ts, 2) if ts else "", money, F_IN)
        _put(ws, r, 8, f'=IFERROR(F{r}/G{r},"")', PCT)
    _widths(ws, {"A": 13, "B": 30, "C": 14, "D": 11, "E": 16, "F": 13, "G": 13, "H": 16,
                 "I": 10, "J": 12, "K": 14, "L": 14, "M": 13, "N": 12})
    return t, rt


def _product_pl(ws, P, money, M, ad_p0, SR=None):
    by_asin = (SR or {}).get("by_asin") or {}
    _title(ws, "Profit & Loss by Product", 16)
    _sub(ws, "Sales & units link from Sales by ASIN, ad spend from Advertising. "
             + ("Returns, refunds, referral & FBA fees and COGS are from Sellerise (blue/yellow "
                "cells stay editable)." if by_asin else
                "Blue/yellow cells (returns, FBA fees, product cost) are inputs — fill from "
                "your settlement report and cost sheet, or connect Sellerise."))
    ws.cell(row=3, column=1, value="Referral fee rate (assumed)").font = F_TOT
    _put(ws, 3, 3, M["referral"], PCT, F_IN, YELLOW)
    s = M["sym"].strip()
    _hdr(ws, 5, ["Product", "ASIN", "Units Sold", f"Sales ({s})", "Units Returned",
                 f"Refunds ({s})", f"Referral Fees ({s})", f"FBA + Closing Fee / Unit ({s})",
                 f"FBA + Closing Fees ({s})", f"Ad Spend ({s})", f"COGS / Unit ({s})",
                 f"COGS ({s})", f"Net Profit ({s})", "Net Margin %", f"Profit / Unit ({s})",
                 "Return Rate"])
    SA = _q("Sales by ASIN")
    for i, p in enumerate(P):
        r = 6 + i
        _put(ws, r, 1, p["title"])
        _put(ws, r, 2, p["asin"])
        s = by_asin.get(p["asin"])
        su = (s or {}).get("units") or 0
        _put(ws, r, 3, f"={SA}!F{5 + i}", INT, F_LINK)
        _put(ws, r, 4, f"={SA}!G{5 + i}", money, F_LINK)
        _put(ws, r, 5, int(s["refund_qty"]) if s else 0, INT, F_IN)
        _put(ws, r, 6, -round(s["refunds"], 2) if s else 0, money, F_IN)
        # Actual referral/closing fees from Sellerise; else the assumed-rate formula.
        _put(ws, r, 7, -round(s["fees"], 2) if s else f"=-D{r}*$C$3", money,
             F_IN if s else F_CALC)
        # Unrounded per-unit values so Units x per-unit reproduces Sellerise's totals.
        cents = money.replace("#,##0", "#,##0.00")
        _put(ws, r, 8, s["fba"] / su if s and su else 0, cents, F_IN, YELLOW)
        _put(ws, r, 9, f"=-C{r}*H{r}", money)
        _put(ws, r, 10, f"=-{_q('Advertising')}!E{ad_p0 + i}", money, F_LINK)
        _put(ws, r, 11, s["cog"] / su if s and su and s["cog"] else 0, cents, F_IN, YELLOW)
        _put(ws, r, 12, f"=-C{r}*K{r}", money)
        _put(ws, r, 13, f"=D{r}+F{r}+G{r}+I{r}+J{r}+L{r}", money)
        _put(ws, r, 14, f"=IFERROR(M{r}/D{r},0)", PCT)
        _put(ws, r, 15, f"=IFERROR(M{r}/C{r},0)", money)
        _put(ws, r, 16, f"=IFERROR(E{r}/C{r},0)", PCT)
    a, b, t = 6, 5 + len(P), 6 + len(P)
    _total_row(ws, t, 16)
    for c, col in ((3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G"), (9, "I"), (10, "J"),
                   (12, "L"), (13, "M")):
        _put(ws, t, c, f"=SUM({col}{a}:{col}{b})", INT if c in (3, 5) else money, F_TOT, TOT_BG)
    _put(ws, t, 14, f"=IFERROR(M{t}/D{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 15, f"=IFERROR(M{t}/C{t},0)", money, F_TOT, TOT_BG)
    _put(ws, t, 16, f"=IFERROR(E{t}/C{t},0)", PCT, F_TOT, TOT_BG)
    ws.cell(row=t + 1, column=1, value="Note: Product P&L excludes account-level costs (storage, promotions, "
                                       "tax adjustments, reimbursements) — see Profit & Payout. "
                                       "Negative numbers = costs. Net profit is overstated until "
                                       "FBA fees and COGS are entered.").font = F_NOTE
    _widths(ws, {"A": 32, "B": 13, "C": 10, "D": 13, "E": 10, "F": 11, "G": 13, "H": 13,
                 "I": 13, "J": 12, "K": 11, "L": 12, "M": 13, "N": 11, "O": 12, "P": 10})
    ws.freeze_panes = "C6"
    return t


def _payout(ws, money, M, pl_tot, SR=None, ad_tot=None):
    acc = (SR or {}).get("account") or {}
    _title(ws, "Account-level Profit & Settlement", 5)
    _sub(ws, "Product lines link from Product P&L. "
             + ("Promotions, storage fees and reimbursements are from Sellerise; blue lines stay "
                "editable." if acc else
                "Blue lines are inputs from your settlement report (or connect Sellerise)."))
    _hdr(ws, 4, [f"Line Item", f"Amount ({M['sym'].strip()})", "% of Sales", "Notes"])
    PL = _q("Product P&L")
    if M.get("currency") == "INR":
        tax_label, tax_note = "GST on Fees / TCS / TDS", "Tax adjustments – confirm with CA"
    else:
        tax_label, tax_note = ("Tax adjustments (sales tax / withholding)",
                               "Tax adjustments – confirm with accountant")
    lines = [
        ("Gross Product Sales", f"={PL}!D{pl_tot}", True, "From Product P&L"),
        ("Shipping / Gift-wrap Credits", 0, False, ""),
        ("Promotional Rebates", -round(acc.get("promos", 0), 2), False,
         "Coupons + Lightning Deal"),
        ("Refunds", f"={PL}!F{pl_tot}", True, "From Product P&L"),
        ("Amazon Referral Fees", f"={PL}!G{pl_tot}", True, "From Product P&L"),
        ("FBA + Closing Fees", f"={PL}!I{pl_tot}", True, "From Product P&L"),
        ("FBA Storage Fees", -round(acc.get("storage", 0), 2), False,
         "Monthly + aged inventory surcharge"),
        ("Advertising Spend", f"=-Advertising!E{ad_tot[0]}" if ad_tot else f"={PL}!J{pl_tot}",
         True, (f'="All campaigns – incl. "&TEXT(Advertising!E{ad_tot[0]}-Advertising!E{ad_tot[1]},'
                f'"{M["sym"].strip()}#,##0")&" not tied to a listed product"') if ad_tot
         else "From Product P&L"),
        ("Reimbursements", round(acc.get("reimbursements", 0), 2), False,
         "Lost / damaged inventory"),
        (tax_label, 0, False, tax_note),
    ]
    for i, (label, val, linked, note) in enumerate(lines):
        r = 5 + i
        _put(ws, r, 1, label)
        _put(ws, r, 2, val, money, F_LINK if linked else F_IN)
        _put(ws, r, 3, f"=IFERROR(B{r}/$B$5,0)", PCT)
        _put(ws, r, 4, note, font=F_NOTE)
    _total_row(ws, 15, 4, "NET AMAZON PAYOUT")
    _put(ws, 15, 2, "=SUM(B5:B14)", money, F_TOT, TOT_BG)
    _put(ws, 15, 3, "=IFERROR(B15/$B$5,0)", PCT, F_TOT, TOT_BG)
    _put(ws, 16, 1, "Less: Cost of Goods Sold")
    _put(ws, 16, 2, f"={PL}!L{pl_tot}", money, F_LINK)
    _put(ws, 16, 3, "=IFERROR(B16/$B$5,0)", PCT)
    _put(ws, 16, 4, "From Product P&L", font=F_NOTE)
    _total_row(ws, 17, 4, "NET PROFIT")
    _put(ws, 17, 2, "=B15+B16", money, F_TOT, TOT_BG)
    _put(ws, 17, 3, "=IFERROR(B17/$B$5,0)", PCT, F_TOT, TOT_BG)
    if acc:
        _put(ws, 19, 1, "Reference: actual settlement deposits this month (Sellerise)")
        _put(ws, 19, 2, round(acc.get("payout_deposits", 0), 2), money, F_IN)
        _put(ws, 19, 4, "By deposit date — settlement timing differs from order-date sales",
             font=F_NOTE)
        if acc.get("not_all_cog"):
            ws.cell(row=20, column=1, value="⚠ Sellerise flags COGS as incomplete for some "
                                            "products — check COGS / Unit in Product P&L."
                    ).font = F_NOTE
    _widths(ws, {"A": 42, "B": 16, "C": 11, "D": 38})


# ====================================================== derived (formulas) ===

def _product_performance(ws, P, money, M, ad_p0, sns_t):
    _title(ws, "Product Performance – everything about each product on one row", 24)
    _sub(ws, "All numbers link to the detail tabs. Read across a row to see a product's sales, "
             "ads, S&S, returns, stock and profit. Column X suggests the next action.")
    groups = [(3, 9, "SALES & TRAFFIC", "sales"), (10, 14, "ADVERTISING", "ads"),
              (15, 17, "SUBSCRIBE & SAVE", "sns"), (18, 21, "RETURNS & STOCK", "stock"),
              (22, 23, "PROFIT", "profit"), (24, 24, "NEXT STEP", "next")]
    for c1, c2, label, key in groups:
        for c in range(c1, c2 + 1):
            cell = ws.cell(row=4, column=c)
            cell.fill = PatternFill("solid", fgColor=GROUP[key])
            cell.border = BORDER
        ws.cell(row=4, column=c1, value=label).font = F_H
        ws.cell(row=4, column=c1).alignment = Alignment(horizontal="center")
        if c2 > c1:
            ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
    s = M["sym"].strip()
    _hdr(ws, 5, ["Product", "ASIN", f"Sales ({s})", f"Last Month ({s})", "Change", "Units",
                 "Sessions", "Conversion %", "Share of Total Sales", f"Ad Spend ({s})",
                 f"Ad Sales ({s})", "ACoS", "TACoS", "Organic Sales %", "S&S Units",
                 "S&S % of Units", "Active Subscribers", "Return Rate", "Stock Available",
                 "Days of Cover", "Stock Status", f"Net Profit ({s})", "Net Margin %",
                 "Suggested Action"])
    SA, AD, SS, PL, INV = (_q("Sales by ASIN"), _q("Advertising"), _q("Subscribe & Save"),
                           _q("Product P&L"), "Inventory")
    n = len(P)
    t = 6 + n
    for i, p in enumerate(P):
        r, sa, ad, ss, pl, iv = 6 + i, 5 + i, ad_p0 + i, 11 + i, 6 + i, 5 + i
        _put(ws, r, 1, p["title"])
        _put(ws, r, 2, p["asin"])
        _put(ws, r, 3, f"={SA}!G{sa}", money, F_LINK)
        _put(ws, r, 4, f"={SA}!L{sa}", money, F_LINK)
        _put(ws, r, 5, f"=IFERROR(C{r}/D{r}-1,0)", CHG)
        _put(ws, r, 6, f"={SA}!F{sa}", INT, F_LINK)
        _put(ws, r, 7, f"={SA}!D{sa}", INT, F_LINK)
        _put(ws, r, 8, f"={SA}!I{sa}", PCT, F_LINK)
        _put(ws, r, 9, f"=IFERROR(C{r}/C${t},0)", PCT)
        _put(ws, r, 10, f"={AD}!E{ad}", money, F_LINK)
        _put(ws, r, 11, f"={AD}!F{ad}", money, F_LINK)
        _put(ws, r, 12, f"=IFERROR(J{r}/K{r},0)", PCT)
        _put(ws, r, 13, f"=IFERROR(J{r}/C{r},0)", PCT)
        _put(ws, r, 14, f"=IFERROR(1-K{r}/C{r},0)", PCT)
        _put(ws, r, 15, f"={SS}!J{ss}", INT, F_LINK)
        _put(ws, r, 16, f"=IFERROR(O{r}/F{r},0)", PCT)
        _put(ws, r, 17, f"={SS}!H{ss}", INT, F_LINK)
        _put(ws, r, 18, f"={PL}!P{pl}", PCT, F_LINK)
        _put(ws, r, 19, f"={INV}!C{iv}", INT, F_LINK)
        _put(ws, r, 20, f"={INV}!H{iv}", DEC, F_LINK)
        _put(ws, r, 21, f"={INV}!J{iv}", None, F_LINK)
        _put(ws, r, 22, f"={PL}!M{pl}", money, F_LINK)
        _put(ws, r, 23, f"={PL}!N{pl}", PCT, F_LINK)
        _put(ws, r, 24, (f'=IF(U{r}="{NO_SKU}","Check listing – no FBA SKU",'
                         f'IF(U{r}="OUT OF STOCK","Restock urgently",IF(U{r}="RESTOCK NOW",'
                         f'"Send inbound shipment",IF(L{r}>0.35,"Cut ad bids – ACoS high",'
                         f'IF(R{r}>0.05,"Check returns / packaging",IF({SS}!C{ss}="No",'
                         f'"Enrol in Subscribe & Save",IF(E{r}<-0.05,"Investigate sales drop",'
                         f'"On track – scale up")))))))'))
    _total_row(ws, t, 24)
    a, b = 6, 5 + n
    for c, col, fmt in ((3, "C", money), (4, "D", money), (6, "F", INT), (7, "G", INT),
                        (10, "J", money), (11, "K", money), (15, "O", INT), (17, "Q", INT),
                        (19, "S", INT), (22, "V", money)):
        _put(ws, t, c, f"=SUM({col}{a}:{col}{b})", fmt, F_TOT, TOT_BG)
    _put(ws, t, 5, f"=IFERROR(C{t}/D{t}-1,0)", CHG, F_TOT, TOT_BG)
    _put(ws, t, 8, f"=IFERROR({SA}!H{5 + n}/G{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 9, f"=IFERROR(C{t}/C{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 12, f"=IFERROR(J{t}/K{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 13, f"=IFERROR(J{t}/C{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 14, f"=IFERROR(1-K{t}/C{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 16, f"=IFERROR(O{t}/F{t},0)", PCT, F_TOT, TOT_BG)
    _put(ws, t, 18, f"={PL}!P{6 + n}", PCT, F_TOT, TOT_BG)
    _put(ws, t, 23, f"=IFERROR(V{t}/C{t},0)", PCT, F_TOT, TOT_BG)
    _widths(ws, {"A": 30, "B": 13, "C": 13, "D": 13, "E": 9, "F": 8, "G": 9, "H": 11,
                 "I": 10, "J": 11, "K": 12, "L": 8, "M": 8, "N": 10, "O": 8, "P": 9, "Q": 11,
                 "R": 8, "S": 9, "T": 8, "U": 14, "V": 13, "W": 9, "X": 28})
    ws.freeze_panes = "C6"
    return t


def _scorecard_rows(M, sa_t, ad_a_tot, sns_t, pl_t, n_inv):
    """(label, current formula, fmt key, kind) — kind 'm'=money/count delta, 'p'=points."""
    SA, AD, SS, PL, PP = (_q("Sales by ASIN"), _q("Advertising"), _q("Subscribe & Save"),
                          _q("Product P&L"), _q("Profit & Payout"))
    s = M["sym"].strip()
    inv_rng = f"Inventory!J5:J{4 + n_inv}"
    return [
        (f"Ordered Sales ({s})", f"={SA}!G{sa_t}", "money", "m"),
        ("Units Ordered", f"={SA}!F{sa_t}", "int", "m"),
        ("Orders", f"={SA}!H{sa_t}", "int", "m"),
        ("Sessions (visits)", f"={SA}!D{sa_t}", "int", "m"),
        ("Conversion Rate", "=IFERROR(E14/E15,0)", "pct", "p"),
        (f"Avg Selling Price ({s})", "=IFERROR(E12/E13,0)", "money", "m"),
        ("Buy Box %", f"={SA}!J{sa_t}", "pct", "p"),
        (f"Ad Spend ({s})", f"={AD}!E{ad_a_tot}", "money", "m"),
        (f"Ad Sales ({s})", f"={AD}!F{ad_a_tot}", "money", "m"),
        ("ACoS (Ad Spend ÷ Ad Sales)", "=IFERROR(E19/E20,0)", "pct", "p"),
        ("TACoS (Ad Spend ÷ Total Sales)", "=IFERROR(E19/E12,0)", "pct", "p"),
        ("Organic Sales % (not from ads)", "=IFERROR(1-E20/E12,0)", "pct", "p"),
        (f"S&S Revenue ({s})", f"={SS}!K{sns_t}", "money", "m"),
        ("S&S Active Subscribers", f"={SS}!H{sns_t}", "int", "m"),
        ("S&S % of Total Sales", "=IFERROR(E24/E12,0)", "pct", "p"),
        ("Return Rate", f"={PL}!P{pl_t}", "pct", "p"),
        (f"Net Amazon Payout ({s})", f"={PP}!B15", "money", "m"),
        (f"Net Profit ({s})", f"={PP}!B17", "money", "m"),
        ("Net Margin %", "=IFERROR(E29/E12,0)", "pct", "p"),
        ("Products Out of Stock / Need Restock",
         f'=COUNTIF({inv_rng},"OUT OF STOCK")+COUNTIF({inv_rng},"RESTOCK NOW")', "int", "m"),
    ]


def _prev_values(data):
    """Prior-month comparison values aligned to the scorecard rows (None = not available)."""
    pv = data.get("prev", {})
    sales, units = pv.get("sales", 0), pv.get("units", 0)
    if not sales:
        return [None] * 20
    ad_sp, ad_sa = pv.get("ad_spend", 0), pv.get("ad_sales", 0)
    orders, sess = pv.get("orders", 0), pv.get("sessions", 0)
    return [sales, units, orders, sess,
            (orders / sess) if sess else None,
            (sales / units) if units else None,
            pv.get("buy_box") or None,
            ad_sp or None, ad_sa or None,
            (ad_sp / ad_sa) if ad_sa else None,
            (ad_sp / sales) if ad_sp else None,
            (1 - ad_sa / sales) if ad_sa else None,
            None, None, None, None, None, None, None, None]


# Prior-month column: derived KPIs are formulas over the prior-month inputs (as in the
# reference); S&S links to last month's row of the Subscribe & Save trend.
def _prev_formula(r, sns_prev_row):
    SS = _q("Subscribe & Save")
    ratio = lambda a, b: f'=IF(OR(N(F{a})=0,N(F{b})=0),"",F{a}/F{b})'
    return {16: ratio(14, 15), 17: ratio(12, 13), 21: ratio(19, 20), 22: ratio(19, 12),
            23: '=IF(OR(N(F20)=0,N(F12)=0),"",1-F20/F12)',
            24: f"={SS}!F{sns_prev_row}", 25: f"={SS}!B{sns_prev_row}",
            26: ratio(24, 12), 30: ratio(29, 12)}.get(r)


def _summary(wb, ws, data, money, M, P, D_len, refs):
    sa_t, ad_a_tot, sns_t, pl_t, pp_t, sns_rt = refs
    _title(ws, f"Amazon Monthly Performance Report – {M['month_label']}", 13)
    cur = M.get("currency") or "—"
    _sub(ws, f"Client: {M['client']}  |  Marketplace: {M['marketplace']}  |  Period: "
             f"{M['period']}  |  Currency: {cur}  |  Generated {M['generated']} by Amazon Ops")
    rows = _scorecard_rows(M, sa_t, ad_a_tot, sns_t, pl_t, len(P))
    prev = _prev_values(data)
    fmt = {"money": money, "int": INT, "pct": PCT}

    # --- scorecard (rows 11-31) ---
    ws.cell(row=10, column=2, value="Monthly Scorecard").font = F_SEC
    for c, h in ((2, "KPI"), (5, M["month_label"][:3] + " " + str(M["year"])),
                 (6, M["prev_label"]), (7, "Change"), (8, "% Change")):
        cell = ws.cell(row=11, column=c, value=h)
        cell.font, cell.fill, cell.border = F_H, PatternFill("solid", fgColor=NAVY), BORDER
    for c in (3, 4):
        ws.cell(row=11, column=c).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells("B11:D11")
    for i, (label, f_cur, fk, kind) in enumerate(rows):
        r = 12 + i
        _put(ws, r, 2, label, fill=ROW_BG)
        for c in (3, 4):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=ROW_BG)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        _put(ws, r, 5, f_cur, fmt[fk], F_LINK, ROW_BG)
        pvv = _prev_formula(r, sns_rt + 6) or prev[i]
        _put(ws, r, 6, pvv if pvv is not None else "", fmt[fk], F_IN, ROW_BG)
        if kind == "m":
            signed = (f'+"{M["sym"]}"#,##0;-"{M["sym"]}"#,##0;-' if fk == "money"
                      else '+#,##0;-#,##0;-')
            _put(ws, r, 7, f'=IF(N(F{r})=0,"",E{r}-F{r})', signed, None, ROW_BG)
            _put(ws, r, 8, f'=IF(N(F{r})=0,"",E{r}/F{r}-1)', CHG, None, ROW_BG)
        else:
            _put(ws, r, 7, f'=IF(F{r}="","",(E{r}-F{r})*100)', PTS, None, ROW_BG)
            _put(ws, r, 8, "", None, None, ROW_BG)
    ws.cell(row=32, column=2, value="Green = better than last month, red = worse. For ACoS, "
                                    "TACoS, returns and stockouts, lower is better. 'pts' = "
                                    "percentage points. Blank prior-month cells = not available "
                                    "in v1 (enter manually if needed).").font = F_NOTE

    # --- headline cards (rows 4-6) ---
    cards = [(2, "TOTAL SALES", "E12", "m", money), (4, "UNITS SOLD", "E13", "m", INT),
             (6, "NET PROFIT", "E29", "m", money), (8, "ACoS", "E21", "p_low", PCT),
             (10, "S&S REVENUE", "E24", "m", money), (12, "CONVERSION RATE", "E16", "p", PCT)]
    for col, label, ref, kind, f in cards:
        prow = ref[1:]
        for rr in (4, 5, 6):
            for cc in (col, col + 1):
                ws.cell(row=rr, column=cc).fill = PatternFill("solid", fgColor=CARD_BG)
            ws.merge_cells(start_row=rr, start_column=col, end_row=rr, end_column=col + 1)
        c4 = ws.cell(row=4, column=col, value=label)
        c4.font = Font(name=FN, size=9, bold=True, color=GREY)
        c5 = ws.cell(row=5, column=col, value=f"={ref}")
        c5.font, c5.number_format = Font(name=FN, size=18, bold=True, color=NAVY), f
        if kind == "m":
            d = (f'=IF(N(F{prow})=0,"",IF(E{prow}>=F{prow},"▲ ","▼ ")&'
                 f'TEXT(ABS(E{prow}/F{prow}-1),"0.0%")&" vs {M["prev_label"][:3]}")')
        elif kind == "p_low":
            d = (f'=IF(F{prow}="","",IF(E{prow}<=F{prow},"▼ ","▲ ")&'
                 f'TEXT(ABS(E{prow}-F{prow})*100,"0.0")&" pts vs {M["prev_label"][:3]}")')
        else:
            d = (f'=IF(F{prow}="","",IF(E{prow}>=F{prow},"▲ ","▼ ")&'
                 f'TEXT(ABS(E{prow}-F{prow})*100,"0.0")&" pts vs {M["prev_label"][:3]}")')
        c6 = ws.cell(row=6, column=col, value=d)
        c6.font = Font(name=FN, size=9, bold=True, color=GREY)
        for cc in (c4, c5, c6):
            cc.alignment = Alignment(horizontal="center")
    ws.cell(row=8, column=2, value="How to read this report: start with the cards and scorecard "
                                   "here, then open 'Product Performance' to see each product on "
                                   "one row. Terms are explained in 'Guide & Glossary'.").font = F_SUB

    # --- top 5 products by sales (J10:M16) ---
    PP = _q("Product Performance")
    n = len(P)
    ws.cell(row=10, column=10, value="Top 5 Products by Sales").font = F_SEC
    for c, h in ((10, "Product"), (12, f"Sales ({M['sym'].strip()})"), (13, "Share")):
        cell = ws.cell(row=11, column=c, value=h)
        cell.font, cell.fill, cell.border = F_H, PatternFill("solid", fgColor=NAVY), BORDER
    ws.cell(row=11, column=11).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells("J11:K11")
    rng_s, rng_a = f"{PP}!$C$6:$C${5 + n}", f"{PP}!$A$6:$A${5 + n}"
    for k in range(1, min(5, n) + 1):
        r = 11 + k
        _put(ws, r, 12, f"=LARGE({rng_s},{k})", money)
        _put(ws, r, 10, f"=IFERROR(INDEX({rng_a},MATCH(L{r},{rng_s},0)),\"\")")
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        _put(ws, r, 13, f"=IFERROR(L{r}/E12,0)", PCT)

    # --- products needing attention (J18:M27) ---
    ws.cell(row=18, column=10, value="Products Needing Attention").font = F_SEC
    for c, h in ((10, "Product"), (12, "Suggested Action")):
        cell = ws.cell(row=19, column=c, value=h)
        cell.font, cell.fill, cell.border = F_H, PatternFill("solid", fgColor=NAVY), BORDER
    for c in (11, 13):
        ws.cell(row=19, column=c).fill = PatternFill("solid", fgColor=NAVY)
    ws.merge_cells("J19:K19")
    ws.merge_cells("L19:M19")
    for k in range(min(8, n)):
        r = 20 + k
        _put(ws, r, 10, f"={PP}!A{6 + k}")
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        _put(ws, r, 12, f"={PP}!X{6 + k}", font=Font(name=FN, size=9))
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)

    ws.cell(row=34, column=2, value="Charts").font = F_SEC

    # --- key highlights (row 52+) — generated from the data ---
    ws.cell(row=52, column=2, value=f"Key Highlights – {M['month_label'].split()[0]}").font = F_SEC
    for i, text in enumerate(_highlights(data, M)):
        r = 53 + i
        ws.cell(row=r, column=2, value=f"{i + 1}. {text}").font = F_CALC
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13)
    _widths(ws, {"A": 2, **{c: 12.5 for c in "BCDEFGHIJKLM"}})
    ws.freeze_panes = "A3"


def _highlights(data, M):
    t, pv = data["totals"], data["prev"]
    P = data["asins"]
    sym = M["sym"]
    out = []
    if pv.get("sales"):
        ch = (t["sales"] / pv["sales"] - 1) if pv["sales"] else 0
        lead = P[0]["title"] if P else ""
        out.append(f"Sales {'grew' if ch >= 0 else 'fell'} {abs(ch):.1%} vs {M['prev_label']} "
                   f"to {sym}{t['sales']:,.0f}" + (f", led by {lead}." if lead else "."))
    elif t.get("sales"):
        out.append(f"Ordered sales of {sym}{t['sales']:,.0f} from {t['units']:,} units this month.")
    oos = [p["title"] for p in P if p.get("stock_status") == "OUT OF STOCK"]
    low = [p["title"] for p in P if p.get("stock_status") == "RESTOCK NOW"]
    if oos or low:
        bits = []
        if oos:
            bits.append(f"out of stock: {', '.join(oos[:3])}")
        if low:
            bits.append(f"low (restock now): {', '.join(low[:3])}")
        out.append("Inventory — " + "; ".join(bits) + ".")
    if t.get("ad_sales"):
        acos = t["ad_spend"] / t["ad_sales"]
        line = f"Ads: {sym}{t['ad_spend']:,.0f} spend → {sym}{t['ad_sales']:,.0f} ad sales (ACoS {acos:.1%})"
        if pv.get("ad_sales"):
            pacos = pv["ad_spend"] / pv["ad_sales"]
            line += f", {'down' if acos <= pacos else 'up'} {abs(acos - pacos) * 100:.1f} pts vs {M['prev_label']}"
        out.append(line + ".")
    hi = [p["title"] for p in P if p.get("ad_sales") and p["ad_spend"] / p["ad_sales"] > 0.35]
    if hi:
        out.append(f"High ACoS (>35%) on {', '.join(hi[:3])} — review bids.")
    sess, ords = sum(p["sessions"] for p in P), sum(p["orders"] for p in P)
    if pv.get("sessions") and pv.get("orders") and sess:
        c0, c1 = pv["orders"] / pv["sessions"], ords / sess
        out.append(f"Conversion {c1:.1%} ({'up' if c1 >= c0 else 'down'} "
                   f"{abs(c1 - c0) * 100:.1f} pts vs {M['prev_label']}).")
    if not M.get("has_spapi"):
        out.append("No SP-API seller account matched this ads profile — sales, traffic and "
                   "inventory are empty. Connect the seller account in Inventory to fill them.")
    SR = data.get("sellerise")
    if SR and SR.get("sns"):
        listed = [SR["sns"][p["asin"]] for p in P if p["asin"] in SR["sns"]]
        act = sum(int(x["active"]) for x in listed)
        rev = sum(x["revenue"] for x in listed)
        out.append(f"Subscribe & Save: {act:,.0f} active subscribers, {sym}{rev:,.0f} S&S revenue "
                   "(Sellerise).")
    if SR and (SR.get("account") or {}).get("not_all_cog"):
        out.append("COGS is incomplete in Sellerise for some products — net profit is "
                   "overstated until product costs are set.")
    if not SR:
        out.append("Subscribe & Save, settlement fees and product cost are not in SP-API/AdLabs "
                   "— enter them in the blue/yellow cells, or connect Sellerise.")
    return out[:6]


# ============================================================= static tabs ===

def _action_log(ws, data, M):
    _title(ws, "Actions Taken & Next Month Plan", 5)
    _sub(ws, f"Client: {M['client']}  |  Marketplace: {M['marketplace']}  |  Period: {M['period']}")
    _hdr(ws, 4, ["Date", "Area", "Action Taken", "Reason", "Result / Status"])
    for r in range(5, 11):
        for c in range(1, 6):
            _put(ws, r, c, "", "DD-MMM-YY" if c == 1 else None, F_IN)
    ws.cell(row=11, column=1, value="Add this month's actions above (agency notes).").font = F_NOTE
    ws.cell(row=13, column=1, value=f"Plan for {M['next_label']}").font = F_SEC
    _hdr(ws, 14, ["Priority", "Area", "Planned Action", "Goal", "Owner"])
    plan = []
    P = data["asins"]
    oos = [p["title"] for p in P if p.get("stock_status") in ("OUT OF STOCK", "RESTOCK NOW")]
    if oos:
        plan.append(("High", "Inventory", "Send restock for: " + ", ".join(oos[:4]),
                     "No stockouts", "Agency"))
    hi = [p["title"] for p in P if p.get("ad_sales") and p["ad_spend"] / p["ad_sales"] > 0.35]
    if hi:
        plan.append(("High", "Advertising", "Cut bids on ACoS > 35%: " + ", ".join(hi[:4]),
                     "Lower TACoS", "Agency"))
    drop = [p["title"] for p in P if p.get("last_sales") and p["sales"] < p["last_sales"] * 0.95]
    if drop:
        plan.append(("Medium", "Sales", "Investigate sales drop: " + ", ".join(drop[:4]),
                     "Recover sales", "Agency"))
    over = [p["title"] for p in P if p.get("stock_status") == "OVERSTOCK"]
    if over:
        plan.append(("Low", "Inventory", "Promote / clear slow stock: " + ", ".join(over[:4]),
                     "Avoid aged storage fees", "Client approval"))
    plan.append(("Medium", "Subscribe & Save", "Review S&S enrolment and discounts",
                 "Grow repeat revenue", "Agency + Client"))
    for i, row in enumerate(plan[:8]):
        for c, v in enumerate(row, start=1):
            _put(ws, 15 + i, c, v, font=F_IN)
    _widths(ws, {"A": 12, "B": 18, "C": 60, "D": 30, "E": 22})
    return min(len(plan), 8)


_GUIDE_TABS = [
    ("Summary", "Headline cards, scorecard vs last month, top products, products needing "
                "attention, charts, highlights", "Calculated from the other tabs"),
    ("Product Performance", "One row per product: sales, ads, S&S, returns, stock, profit and a "
                            "suggested action", "Calculated from the other tabs"),
    ("Product P&L", "Profit per product after Amazon fees, ads, returns and product cost",
     "Sellerise fees / refunds / COGS + client's cost sheet"),
    ("Subscribe & Save", "Subscriptions, S&S units and revenue by product, plus a 6-month trend",
     "Sellerise Subscribe & Save (Seller Central > Programs > Subscribe & Save)"),
    ("Sales by ASIN", "Raw sales and traffic by product",
     "SP-API Business Reports > Detail Page Sales and Traffic by Child Item"),
    ("Daily Trend", "Day-by-day sales and traffic", "SP-API Business Reports > Sales and Traffic by Date"),
    ("Advertising", "Ads by campaign, by product and top search terms",
     "AdLabs (Amazon Ads reports)"),
    ("Inventory", "Stock, days of cover and restock status", "SP-API FBA Inventory (live)"),
    ("Profit & Payout", "Account-level settlement: what Amazon paid out and net profit",
     "Linked + Sellerise settlement data"),
    ("Action Log", "What was done this month and the plan for next month",
     "Agency notes (plan pre-filled from the data)"),
]
_GLOSSARY = [
    ("Ordered Sales", "Value of all orders placed in the month (before fees and returns)", "Going up"),
    ("Sessions", "Number of visits to the product pages", "Going up"),
    ("Conversion Rate", "Orders ÷ Sessions – how many visitors buy", "Going up (8–12% is healthy here)"),
    ("Buy Box %", "Share of page views where our offer was the default 'Add to Cart'", "Above 90%"),
    ("Avg Selling Price (ASP)", "Sales ÷ Units", "Stable or rising"),
    ("ACoS", "Ad Spend ÷ Ad Sales – cost of ads for each {sym} of ad sales", "Lower (under 25%)"),
    ("TACoS", "Ad Spend ÷ Total Sales – how dependent the business is on ads", "Lower / stable"),
    ("ROAS", "Ad Sales ÷ Ad Spend – return per {sym}1 spent on ads", "Higher (above 4x)"),
    ("Organic Sales %", "Share of sales that did not come directly from ads", "Higher"),
    ("Subscribe & Save (S&S)", "Amazon programme where buyers subscribe to receive a product regularly at "
                               "a discount", "More subscribers"),
    ("Active Subscriptions", "Number of live S&S subscriptions at month end", "Growing"),
    ("Cancellation Rate", "Cancelled ÷ (Start + New) subscriptions", "Under 10%"),
    ("Seller Discount %", "S&S discount funded by the seller (Amazon may add extra)",
     "Balance growth vs margin"),
    ("Days of Cover", "(Available + Inbound stock) ÷ Avg daily sales", "Above restock threshold, below 120"),
    ("Return Rate", "Units returned ÷ Units sold", "Under 5%"),
    ("Referral Fee", "Amazon's commission on each sale (% by category)", "–"),
    ("FBA Fee", "Amazon's pick, pack and delivery fee per unit", "–"),
    ("COGS", "Cost of goods – what the client pays to make / buy each unit", "–"),
    ("Net Amazon Payout", "What Amazon pays out after all fees, refunds and ads", "Going up"),
    ("Net Profit / Margin", "Payout minus product cost; margin = profit ÷ sales", "Going up"),
]


def _guide(ws, sym=""):
    _title(ws, "Guide & Glossary", 3)
    _sub(ws, "How the workbook is organised, how to update it each month, and what the terms mean.")
    ws.cell(row=4, column=1, value="Tabs in this report").font = F_SEC
    _hdr(ws, 5, ["Tab", "What it shows", "Where the data comes from"])
    for i, row in enumerate(_GUIDE_TABS):
        for c, v in enumerate(row, start=1):
            _put(ws, 6 + i, c, v)
    ws.cell(row=17, column=1, value="Colour key").font = F_SEC
    for i, (label, desc, font, fill) in enumerate((
            ("Blue text", "Pulled automatically or typed in — can be overwritten", F_IN, None),
            ("Black text", "Formulas – don't type over them", F_CALC, None),
            ("Green text", "Linked from another tab", F_LINK, None),
            ("Yellow cell", "Assumption to check or update (fee %, product cost, thresholds)",
             F_CALC, YELLOW))):
        _put(ws, 18 + i, 1, label, font=font, fill=fill)
        _put(ws, 18 + i, 2, desc)
    ws.cell(row=23, column=1, value="Monthly update steps").font = F_SEC
    for i, step in enumerate((
            "1. In Amazon Ops → Monthly Report, pick the account and month, then Generate.",
            "2. Sales, traffic, ads and inventory fill automatically (SP-API + AdLabs); S&S, "
            "fees, returns and payout come from Sellerise when it is connected.",
            "3. Check the blue/yellow inputs: product cost (Product P&L) and any settlement "
            "lines Sellerise could not supply (Profit & Payout).",
            "4. Review the prior-month column on the Summary (auto-filled from last month's data).",
            "5. Update the Action Log and the Key Highlights on the Summary tab.")):
        ws.cell(row=24 + i, column=1, value=step).font = F_CALC
    ws.cell(row=31, column=1, value="Glossary").font = F_SEC
    _hdr(ws, 32, ["Term", "Meaning", "Good sign"])
    for i, row in enumerate(_GLOSSARY):
        for c, v in enumerate(row, start=1):
            _put(ws, 33 + i, c, v.replace("{sym}", sym.strip() or "1 unit") if c == 2 else v)
    _widths(ws, {"A": 24, "B": 70, "C": 40})


# ================================================================== build ====

def build_monthly_report(data, output_path):
    """Write the 11-sheet workbook for `data` (from report_data.assemble_report)."""
    M = dict(data["meta"])
    y, mth = M.get("year"), M.get("month")
    M["sym"] = _SYM.get(M.get("currency"), "")
    M["referral"] = _REFERRAL.get(M.get("currency"), 0.15)
    M["days"] = calendar.monthrange(y, mth)[1]
    nm, ny = (1, y + 1) if mth == 12 else (mth + 1, y)
    M["next_label"] = f"{calendar.month_name[nm]} {ny}"
    money = _money(M["sym"])
    P = _placeholder_products(data["asins"])
    for p in P:     # highlights / plan use the exact rule the Inventory tab shows
        p["stock_status"] = stock_status(p, M["days"])

    wb = Workbook()
    wb.remove(wb.active)
    ws = {name: wb.create_sheet(name) for name in SHEETS}

    # Raw tabs first (their row positions feed every formula).
    sa_t = _sales_by_asin(ws["Sales by ASIN"], P, money, M)
    d_len = _daily(ws["Daily Trend"], data["daily"], money, M)
    ad_a_tot, ad_p0, ad_b_tot, ad_rc, ad_terms = _advertising(
        ws["Advertising"], P, data["campaigns"], data["search_terms"], money, M)
    _inventory(ws["Inventory"], P, M)
    SR = data.get("sellerise")
    sns_t, sns_rt = _subscribe_save(ws["Subscribe & Save"], P, money, M, sa_t,
                            data.get("prev", {}).get("sales", 0), SR, data.get("trend_sales"))
    pl_t = _product_pl(ws["Product P&L"], P, money, M, ad_p0, SR)
    _payout(ws["Profit & Payout"], money, M, pl_t, SR, (ad_a_tot, ad_b_tot))
    pp_t = _product_performance(ws["Product Performance"], P, money, M, ad_p0, sns_t)
    _summary(wb, ws["Summary"], data, money, M, P, d_len,
             (sa_t, ad_a_tot, sns_t, pl_t, pp_t, sns_rt))
    plan_n = _action_log(ws["Action Log"], data, M)
    _guide(ws["Guide & Glossary"], M["sym"])

    for sh in wb.worksheets:
        sh.sheet_view.showGridLines = False
    # Fonts, fills, borders, number formats, heights, widths, tab colours, freeze panes,
    # conditional formatting and charts all come from the reference workbook.
    apply_reference_style(wb, {"n": len(P), "d_len": d_len, "sa_t": sa_t, "pp_t": pp_t,
                               "pl_t": pl_t, "sns_t": sns_t, "sns_rt": sns_rt,
                               "ad": (ad_a_tot, ad_p0, ad_b_tot, ad_rc, ad_terms),
                               "plan_n": plan_n}, M)
    # Formulas are written without cached values; force Excel to compute on open.
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(output_path)
    return output_path
