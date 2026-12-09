"""Build the 11-sheet Amazon Monthly Report workbook.

Raw tabs (Sales by ASIN, Daily Trend, Advertising, Inventory, S&S and P&L inputs)
hold values: blue figures were pulled from Amazon/Sellerise or typed in. Summary,
Product Performance, Product P&L and Profit & Payout are live formulas over the raw
tabs, so editing a raw cell recalculates the report. Every product-keyed tab lists
products in the same order. Input: the dict from utils.report_data.assemble_report.
"""

import calendar
from datetime import date

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from utils.report_style import apply_house_style

# ----------------------------------------------------------------- styling ---
# Restrained finance-report look: serif titles, plain sans figures, no colour fills,
# a ruled line under headers, hairlines between rows and a double rule under totals.
INK, MUTED, RULE_C = "1F2933", "6B7280", "E5E7EB"
INPUT_BLUE, PALE = "1F4E9A", "FBF3DB"
NAVY = INK                       # kept for older call sites
ROW_BG = CARD_BG = TOT_BG = None
YELLOW = PALE                    # assumption cells
FN, SERIF = "Arial", "Georgia"

F_TITLE = Font(name=SERIF, size=17, color=INK)
F_SUB = Font(name=FN, size=9, color=MUTED)
F_H = Font(name=FN, size=9, bold=True, color=INK)
F_GROUP = Font(name=FN, size=8, bold=True, color=MUTED)
F_SEC = Font(name=SERIF, size=12, color=INK)
F_IN = Font(name=FN, size=10, color=INPUT_BLUE)   # pulled / typed raw data
F_LINK = Font(name=FN, size=10, color=INK)        # linked from another tab
F_CALC = Font(name=FN, size=10, color=INK)        # formula
F_PREV = Font(name=FN, size=10, color=MUTED)      # prior-month comparison
F_TOT = Font(name=FN, size=10, bold=True, color=INK)
F_NOTE = Font(name=FN, size=8, italic=True, color=MUTED)

_hair = Side(style="thin", color=RULE_C)
_ink = Side(style="thin", color=INK)
BORDER = Border(bottom=_hair)
HEAD_BORDER = Border(bottom=Side(style="medium", color=INK))
TOTAL_BORDER = Border(top=_ink, bottom=Side(style="double", color=INK))

PCT = '0.0%;-0.0%;"–"'
CHG = '+0.0%;-0.0%;0.0%'
INT = '#,##0;-#,##0;"–"'
DEC = '#,##0.0;-#,##0.0;"–"'
PTS = '+0.0" pts";-0.0" pts";0.0" pts"'

SHEETS = ["Summary", "Product Performance", "Product P&L", "Subscribe & Save",
          "Sales by ASIN", "Daily Trend", "Advertising", "Inventory",
          "Profit & Payout", "Action Log", "Guide & Glossary"]

_SYM = {"INR": "₹", "USD": "$", "GBP": "£", "EUR": "€", "CAD": "$",
        "AUD": "$", "JPY": "¥", "MXN": "$", "AED": "AED "}
_REFERRAL = {"INR": 0.12}            # template default for Amazon.in; else 15%


NO_SKU = "No FBA SKU"


OUT, LOW, OVER, OK = "Out of stock", "Restock now", "Overstock", "Healthy"


def stock_status(p, days, threshold=30):
    """Same rule as the Inventory tab's Status formula (so highlights/plan agree)."""
    if not p.get("sku"):
        return NO_SKU
    avail, inbound = p.get("available", 0) or 0, p.get("inbound", 0) or 0
    daily = (p.get("units", 0) or 0) / days
    cover = ((avail + inbound) / daily) if daily else (0 if avail + inbound == 0 else 999)
    if avail == 0:
        return OUT
    if cover < threshold:
        return LOW
    return OVER if cover > 120 else OK


def _brand_prefix(titles):
    """Leading words most titles share (the brand, e.g. 'Oh Norman!'), as lowercase
    word tuples; stripped from the short names."""
    import re
    from collections import Counter
    words = [re.sub(r"[^\w\s]", "", t.lower()).split() for t in titles]
    for k in (3, 2, 1):
        c = Counter(tuple(w[:k]) for w in words if len(w) > k)
        if c:
            key, cnt = c.most_common(1)[0]
            if cnt >= max(2, 0.6 * len(titles)) and len(" ".join(key)) > 2:
                return key
    return ()


def short_names(P, client=""):
    """Readable product names for the report: brand dropped, cut at the first comma or
    dash, about 40 characters. Clashes get the next part of the title (or the ASIN)."""
    import re
    brand = _brand_prefix([p["title"] for p in P])
    if not brand and client:     # one product: fall back to the account name
        words = re.sub(r"[^\w\s]", "", client.lower()).split()
        words = [w for w in words if w not in {"pvt", "ltd", "llc", "inc", "co", "limited"}]
        if words and re.sub(r"[^\w\s]", "", P[0]["title"].lower()).split()[:len(words)] == words:
            brand = tuple(words)
    pat = re.compile(r"^\W*" + r"\W+".join(map(re.escape, brand)) + r"\b\W*", re.I) if brand else None

    def parts(title):
        rest = pat.sub("", title) if pat else title
        segs = [x.strip() for x in re.split(r",|\s[-–|]\s|\(", rest) if x.strip()]
        return segs or [title]

    def clip(text, n=40):
        if len(text) <= n:
            return text
        return text[:n].rsplit(" ", 1)[0].rstrip(" -,&") + "…"

    names = {}
    for p in P:
        segs = parts(p["title"])
        nm = clip(segs[0])
        names[p["asin"]] = (nm[:1].upper() + nm[1:], segs)
    counts = {}
    for nm, _ in names.values():
        counts[nm] = counts.get(nm, 0) + 1
    out, seen = {}, set()
    for p in P:
        nm, segs = names[p["asin"]]
        if counts[nm] > 1:
            nm = clip(f"{segs[0]}, {segs[1]}", 52) if len(segs) > 1 else nm
            nm = nm[:1].upper() + nm[1:]
            if nm in seen:
                nm = f"{nm} ({p['asin']})"
        seen.add(nm)
        out[p["asin"]] = nm
    return out


def _money(sym):
    return f'"{sym}"#,##0;("{sym}"#,##0);"–"'


def _q(name):
    return f"'{name}'"


# ----------------------------------------------------------------- helpers ---

_KEEP_CASE = {"Subscribe", "Save", "Buy", "Box", "Amazon", "Sellerise"}


def _sentence(h):
    """'Ordered Sales ($)' -> 'Ordered sales': sentence case, no currency suffix (the
    number format already shows it). Acronyms (ACoS, ASIN, S&S...) are left alone."""
    import re
    h = re.sub(r" \((?:[^\w\s]{1,3}|[A-Z]{3})\)$", "", h)
    words = h.split(" ")
    out = [words[0]] + [w.lower() if (w[:1].isupper() and w[1:].islower() and w not in _KEEP_CASE)
                        else w for w in words[1:]]
    return " ".join(out)


def _title(ws, text, last_col):
    c = ws.cell(row=1, column=1, value=text)
    c.font, c.alignment = F_TITLE, Alignment(vertical="bottom")
    ws.row_dimensions[1].height = 30


def _sub(ws, text, row=2):
    ws.cell(row=row, column=1, value=text).font = F_SUB


def _hdr(ws, row, headers, start=1, fill=None, left=2):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start + i, value=_sentence(h) if h else h)
        c.font, c.border = F_H, HEAD_BORDER
        c.alignment = Alignment(horizontal="left" if i < left else "right",
                                vertical="bottom", wrap_text=True)
    ws.row_dimensions[row].height = 30


def _put(ws, r, c, v, fmt=None, font=F_CALC, fill=None):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font
    cell.border = TOTAL_BORDER if font is F_TOT else BORDER
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    return cell


def _total_row(ws, r, last_col, label="Total"):
    for c in range(1, last_col + 1):
        cell = ws.cell(row=r, column=c)
        cell.border, cell.font = TOTAL_BORDER, F_TOT
    ws.cell(row=r, column=1, value=label[:1] + label[1:].lower()).font = F_TOT


def _widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def _placeholder_products(asins):
    if asins:
        return asins
    return [{"asin": "", "sku": "", "title": "No product data for this period",
             "sessions": 0, "page_views": 0, "units": 0, "orders": 0, "sales": 0.0,
             "conversion": 0.0, "buy_box": 0.0, "asp": 0.0, "last_sales": 0.0,
             "impressions": 0, "clicks": 0, "ad_spend": 0.0, "ad_sales": 0.0,
             "ad_orders": 0, "available": 0, "inbound": 0, "reserved": 0,
             "days_of_cover": 0, "aged_90": "", "stock_status": "", "avg_daily": 0}]


# ============================================================== raw tabs ====

def _sales_by_asin(ws, P, money, M):
    _title(ws, "Sales and traffic by ASIN", 13)
    _sub(ws, "Source: SP-API Business Reports, Detail Page Sales and Traffic by Child Item, "
             f"{M['month_label']}.")
    _hdr(ws, 4, ["ASIN", "SKU", "Product", "Sessions", "Page Views", "Units Ordered",
                 f"Ordered Sales ({M['sym'].strip()})", "Orders", "Conversion %",
                 "Buy Box %", f"Avg Selling Price ({M['sym'].strip()})",
                 f"Last Month Sales ({M['sym'].strip()})", "Change vs Last Month"], left=3)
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
    _title(ws, "Daily sales", 8)
    _sub(ws, "Source: SP-API Business Reports, Sales and Traffic by Date. Totals agree with "
             "Sales by ASIN.")
    _hdr(ws, 4, ["Date", "Day", f"Ordered Sales ({M['sym'].strip()})", "Units", "Orders",
                 "Sessions", "Conversion %"])
    _hdr(ws, 4, ["What happened"], start=9, left=1)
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
    _title(ws, "Advertising", 11)
    _sub(ws, f"Source: AdLabs (Sponsored Products, Brands and Display), {M['month_label']}.")
    s = M["sym"].strip()
    cols = ["Impressions", "Clicks", f"Spend ({s})", f"Ad Sales ({s})", "Ad Orders",
            "CTR", f"CPC ({s})", "ACoS", "ROAS"]
    # A. By campaign
    ws.cell(row=3, column=1, value="By campaign").font = F_SEC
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
    ws.cell(row=rb, column=1, value="By product").font = F_SEC
    _hdr(ws, rb + 1, ["Product", "ASIN"] + cols)
    p0 = rb + 2
    for i, p in enumerate(P):
        _ad_row(ws, p0 + i, p.get("name") or p["title"], p["asin"], p, money)
    b_tot = p0 + len(P)
    _ad_total(ws, b_tot, p0, b_tot - 1, money)
    chk = b_tot + 1
    ws.cell(row=chk, column=1, value="Product spend against campaign spend").font = F_NOTE
    c = _put(ws, chk, 5, f'=IF(ROUND(E{b_tot}-E{a_tot},0)=0,"Matches","Campaigns include spend '
                         f'not tied to a listed product")', font=F_NOTE)
    c.border = Border()
    # C. Top search terms
    rc = chk + 2
    ws.cell(row=rc, column=1, value="Top search terms").font = F_SEC
    _hdr(ws, rc + 1, ["Search Term", "Campaign"] + cols)
    terms = S or [{"term": "No search-term data", "campaign": "", "impressions": 0,
                   "clicks": 0, "spend": 0, "ad_sales": 0, "ad_orders": 0}]
    for i, m in enumerate(terms):
        _ad_row(ws, rc + 2 + i, m["term"], m.get("campaign", ""), m, money)
    _widths(ws, {"A": 38, "B": 26, "C": 12, "D": 9, "E": 12, "F": 13, "G": 10,
                 "H": 8, "I": 9, "J": 8, "K": 8})
    return a_tot, p0, b_tot, rc, len(terms)


def _inventory(ws, P, M):
    _title(ws, "FBA inventory", 10)
    _sub(ws, f"Source: SP-API FBA inventory, snapshot taken {M['generated']}. Units sold are "
             "this month's, from Sales by ASIN.")
    _hdr(ws, 4, ["SKU", "Product", "Available", "Inbound", "Reserved", "Units Sold (month)",
                 "Avg Daily Sales", "Days of Cover", "Aged 90+ Days", "Status"])
    ws.cell(row=4, column=12, value="Restock below (days of cover)").font = F_SUB
    _put(ws, 4, 13, 30, font=F_IN, fill=YELLOW)
    days = M["days"]
    for i, p in enumerate(P):
        r = 5 + i
        _put(ws, r, 1, p.get("sku", ""), font=F_IN)
        _put(ws, r, 2, p.get("name") or p["title"], font=F_IN)
        _put(ws, r, 3, p.get("available", 0), INT, F_IN)
        _put(ws, r, 4, p.get("inbound", 0), INT, F_IN)
        _put(ws, r, 5, p.get("reserved", 0), INT, F_IN)
        _put(ws, r, 6, f"={_q('Sales by ASIN')}!F{5 + i}", INT, F_LINK)
        _put(ws, r, 7, f"=F{r}/{days}", DEC)
        # No sales velocity: show 999 (effectively unlimited cover) when stock exists.
        _put(ws, r, 8, f"=IF(G{r}=0,IF(C{r}+D{r}=0,0,999),(C{r}+D{r})/G{r})", DEC)
        _put(ws, r, 9, p.get("aged_90", ""), INT, F_IN)
        if p.get("sku"):
            _put(ws, r, 10, f'=IF(C{r}=0,"{OUT}",IF(H{r}<$M$4,"{LOW}",'
                            f'IF(H{r}>120,"{OVER}","{OK}")))')
        else:
            _put(ws, r, 10, NO_SKU)
    _widths(ws, {"A": 18, "B": 34, "C": 10, "D": 9, "E": 9, "F": 12, "G": 11, "H": 11,
                 "I": 11, "J": 14, "K": 3, "L": 22, "M": 8})
    ws.freeze_panes = "C5"


def _subscribe_save(ws, P, money, M, sales_tot_ref, prev_sales, SR=None, trend_sales=None):
    sns = (SR or {}).get("sns")
    trend = (SR or {}).get("sns_trend") or {}
    _title(ws, "Subscribe & Save", 14)
    if SR:
        _sub(ws, "Source: Sellerise Subscribe & Save (weekly data, can lag by up to a week). "
                 "Active is subscribers at month end; new is first-time S&S buyers.")
    else:
        _sub(ws, "Source: Seller Central > Programs > Subscribe & Save. Connect Sellerise to "
                 "fill this tab automatically, or type the figures into the blue cells.")
    s = M["sym"].strip()
    ws.cell(row=9, column=1, value="By product").font = F_SEC
    _hdr(ws, 10, ["ASIN", "Product", "Enrolled in S&S?", "Seller Discount %",
                  "Active Subscriptions (start of month)", "New Subscriptions",
                  "Cancelled Subscriptions", "Active Subscriptions (end of month)", "Net Change",
                  "S&S Units Shipped", f"S&S Revenue ({s})", f"Discount Given ({s})",
                  "S&S Share of Product Units", "Cancellation Rate"])
    for i, p in enumerate(P):
        r = 11 + i
        _put(ws, r, 1, p["asin"])
        _put(ws, r, 2, p.get("name") or p["title"])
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
    ws.cell(row=t + 1, column=1, value="S&S revenue is already part of ordered sales; the discount "
                                       "column is for information and is not deducted again."
                                       + (" Start of month and cancelled are account totals "
                                          "(cancelled = start + new - end)." if implied else "")
            ).font = F_NOTE
    # B. 6-month trend
    rt = t + 3
    ws.cell(row=rt, column=1, value="Last six months").font = F_SEC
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
    _title(ws, "Profit by product", 16)
    _sub(ws, "Sales and units come from Sales by ASIN and ad spend from Advertising. "
             + ("Refunds, fees and product cost come from Sellerise." if by_asin else
                "Refunds, fees and product cost are inputs from the settlement report and cost "
                "sheet."))
    ws.cell(row=3, column=1, value="Referral fee rate (assumed)").font = F_SUB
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
        _put(ws, r, 1, p.get("name") or p["title"])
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
    ws.cell(row=t + 1, column=1, value="Costs are shown in brackets. Account-level costs (storage, "
                                       "promotions, tax, reimbursements) are in Profit & Payout."
            ).font = F_NOTE
    _widths(ws, {"A": 32, "B": 13, "C": 10, "D": 13, "E": 10, "F": 11, "G": 13, "H": 13,
                 "I": 13, "J": 12, "K": 11, "L": 12, "M": 13, "N": 11, "O": 12, "P": 10})
    ws.freeze_panes = "C6"
    return t


def _payout(ws, money, M, pl_tot, SR=None, ad_tot=None):
    acc = (SR or {}).get("account") or {}
    _title(ws, "Profit and payout", 5)
    _sub(ws, "Product lines come from Product P&L. "
             + ("Promotions, storage and reimbursements come from Sellerise." if acc else
                "Blue lines are inputs from the settlement report."))
    _hdr(ws, 4, ["", f"Amount ({M['sym'].strip()})", "% of sales", "Notes"], left=1)
    ws.cell(row=4, column=4).alignment = Alignment(horizontal="left", vertical="bottom")
    PL = _q("Product P&L")
    if M.get("currency") == "INR":
        tax_label, tax_note = "GST on fees, TCS and TDS", "Confirm with the CA"
    else:
        tax_label, tax_note = "Tax adjustments", "Sales tax or withholding; confirm with the accountant"
    lines = [
        ("Product sales", f"={PL}!D{pl_tot}", True, "From Product P&L"),
        ("Shipping and gift-wrap credits", 0, False, ""),
        ("Promotions", -round(acc.get("promos", 0), 2), False, "Coupons and deals"),
        ("Refunds", f"={PL}!F{pl_tot}", True, "From Product P&L"),
        ("Referral fees", f"={PL}!G{pl_tot}", True, "From Product P&L"),
        ("FBA and closing fees", f"={PL}!I{pl_tot}", True, "From Product P&L"),
        ("Storage fees", -round(acc.get("storage", 0), 2), False,
         "Monthly and aged-stock storage"),
        ("Advertising", f"=-Advertising!E{ad_tot[0]}" if ad_tot else f"={PL}!J{pl_tot}",
         True, (f'="All campaigns, including "&TEXT(Advertising!E{ad_tot[0]}-Advertising!E{ad_tot[1]},'
                f'"{M["sym"].strip()}#,##0")&" not tied to a listed product"') if ad_tot
         else "From Product P&L"),
        ("Reimbursements", round(acc.get("reimbursements", 0), 2), False,
         "Lost or damaged stock"),
        (tax_label, 0, False, tax_note),
    ]
    for i, (label, val, linked, note) in enumerate(lines):
        r = 5 + i
        _put(ws, r, 1, label)
        _put(ws, r, 2, val, money, F_LINK if linked else F_IN)
        _put(ws, r, 3, f"=IFERROR(B{r}/$B$5,0)", PCT)
        _put(ws, r, 4, note, font=F_NOTE)
    _total_row(ws, 15, 4, "Net payout from Amazon")
    _put(ws, 15, 2, "=SUM(B5:B14)", money, F_TOT, TOT_BG)
    _put(ws, 15, 3, "=IFERROR(B15/$B$5,0)", PCT, F_TOT, TOT_BG)
    _put(ws, 16, 1, "Cost of goods")
    _put(ws, 16, 2, f"={PL}!L{pl_tot}", money, F_LINK)
    _put(ws, 16, 3, "=IFERROR(B16/$B$5,0)", PCT)
    _put(ws, 16, 4, "From Product P&L", font=F_NOTE)
    _total_row(ws, 17, 4, "Net profit")
    _put(ws, 17, 2, "=B15+B16", money, F_TOT, TOT_BG)
    _put(ws, 17, 3, "=IFERROR(B17/$B$5,0)", PCT, F_TOT, TOT_BG)
    if acc:
        _put(ws, 19, 1, "Settlement deposits this month, for reference")
        _put(ws, 19, 2, round(acc.get("payout_deposits", 0), 2), money, F_IN)
        _put(ws, 19, 4, "By deposit date, so timing differs from order-date sales", font=F_NOTE)
        if acc.get("not_all_cog"):
            ws.cell(row=20, column=1, value="Sellerise is missing product costs for some items, so "
                                            "cost of goods is understated. Check COGS per unit in "
                                            "Product P&L.").font = F_NOTE
    _widths(ws, {"A": 34, "B": 15, "C": 11, "D": 52})


# ====================================================== derived (formulas) ===

def _product_performance(ws, P, money, M, ad_p0, sns_t):
    _title(ws, "Product performance", 24)
    _sub(ws, "Every figure links to the detail tabs. The last column suggests a next step.")
    groups = [(3, 9, "Sales and traffic"), (10, 14, "Advertising"), (15, 17, "Subscribe & Save"),
              (18, 21, "Returns and stock"), (22, 23, "Profit"), (24, 24, "")]
    for c1, c2, label in groups:
        for c in range(c1, c2 + 1):
            ws.cell(row=4, column=c).border = Border(bottom=_hair)
        ws.cell(row=4, column=c1, value=label or None).font = F_GROUP
        if c2 > c1:
            ws.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
    s = M["sym"].strip()
    _hdr(ws, 5, ["Product", "ASIN", f"Sales ({s})", f"Last Month ({s})", "Change", "Units",
                 "Sessions", "Conversion %", "Share of Total Sales", f"Ad Spend ({s})",
                 f"Ad Sales ({s})", "ACoS", "TACoS", "Organic Sales %", "S&S Units",
                 "S&S % of Units", "Active Subscribers", "Return Rate", "Stock Available",
                 "Days of Cover", "Stock Status", f"Net Profit ({s})", "Net Margin %",
                 "Next Step"])
    SA, AD, SS, PL, INV = (_q("Sales by ASIN"), _q("Advertising"), _q("Subscribe & Save"),
                           _q("Product P&L"), "Inventory")
    n = len(P)
    t = 6 + n
    for i, p in enumerate(P):
        r, sa, ad, ss, pl, iv = 6 + i, 5 + i, ad_p0 + i, 11 + i, 6 + i, 5 + i
        _put(ws, r, 1, p.get("name") or p["title"])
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
        _put(ws, r, 24, (f'=IF(U{r}="{NO_SKU}","Check the listing (no FBA SKU)",'
                         f'IF(U{r}="{OUT}","Restock urgently",IF(U{r}="{LOW}",'
                         f'"Send an inbound shipment",IF(L{r}>0.35,"Trim bids, ACoS is high",'
                         f'IF(R{r}>0.05,"Look at returns and packaging",IF({SS}!C{ss}="No",'
                         f'"Enrol in Subscribe & Save",IF(E{r}<-0.05,"Find the cause of the drop",'
                         f'"On track")))))))'))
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
        ("Sales", f"={SA}!G{sa_t}", "money", "m"),
        ("Units", f"={SA}!F{sa_t}", "int", "m"),
        ("Orders", f"={SA}!H{sa_t}", "int", "m"),
        ("Sessions", f"={SA}!D{sa_t}", "int", "m"),
        ("Conversion", "=IFERROR(E14/E15,0)", "pct", "p"),
        ("Average price", "=IFERROR(E12/E13,0)", "money", "m"),
        ("Buy Box", f"={SA}!J{sa_t}", "pct", "p"),
        ("Ad spend", f"={AD}!E{ad_a_tot}", "money", "m"),
        ("Ad sales", f"={AD}!F{ad_a_tot}", "money", "m"),
        ("ACoS", "=IFERROR(E19/E20,0)", "pct", "p"),
        ("TACoS", "=IFERROR(E19/E12,0)", "pct", "p"),
        ("Organic share of sales", "=IFERROR(1-E20/E12,0)", "pct", "p"),
        ("S&S revenue", f"={SS}!K{sns_t}", "money", "m"),
        ("S&S subscribers", f"={SS}!H{sns_t}", "int", "m"),
        ("S&S share of sales", "=IFERROR(E24/E12,0)", "pct", "p"),
        ("Return rate", f"={PL}!P{pl_t}", "pct", "p"),
        ("Net payout", f"={PP}!B15", "money", "m"),
        ("Net profit", f"={PP}!B17", "money", "m"),
        ("Net margin", "=IFERROR(E29/E12,0)", "pct", "p"),
        ("Products out of stock or low",
         f'=COUNTIF({inv_rng},"{OUT}")+COUNTIF({inv_rng},"{LOW}")', "int", "m"),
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
    _title(ws, M["client"], 13)
    bits = ["Amazon monthly report", M["month_label"], M.get("marketplace") or "",
            M.get("currency") or "", f"Prepared {M['generated']}"]
    _sub(ws, "   ·   ".join(b for b in bits if b))
    rows = _scorecard_rows(M, sa_t, ad_a_tot, sns_t, pl_t, len(P))
    prev = _prev_values(data)
    fmt = {"money": money, "int": INT, "pct": PCT}
    pm = M["prev_label"][:3]
    sym = M["sym"]

    # --- headline figures (rows 4-6): label, figure, change vs last month ---
    cards = [(2, "Sales", "E12", "m", money), (4, "Units", "E13", "m", INT),
             (6, "Net profit", "E29", "m", money), (8, "ACoS", "E21", "p", PCT),
             (10, "S&S revenue", "E24", "m", money), (12, "Conversion", "E16", "p", PCT)]
    for col, label, ref, kind, f in cards:
        prow = ref[1:]
        for rr in (4, 5, 6):
            ws.merge_cells(start_row=rr, start_column=col, end_row=rr, end_column=col + 1)
        for cc in (col, col + 1):
            ws.cell(row=4, column=cc).border = Border(top=_ink)
        c4 = ws.cell(row=4, column=col, value=label)
        c4.font = F_GROUP
        c5 = ws.cell(row=5, column=col, value=f"={ref}")
        c5.font, c5.number_format = Font(name=SERIF, size=20, color=INK), f
        if kind == "m":
            d = (f'=IF(N(F{prow})=0,"",TEXT(E{prow}/F{prow}-1,"+0.0%;-0.0%;0.0%")'
                 f'&" vs {pm}")')
        else:
            d = (f'=IF(F{prow}="","",TEXT((E{prow}-F{prow})*100,"+0.0;-0.0;0.0")'
                 f'&" pts vs {pm}")')
        c6 = ws.cell(row=6, column=col, value=d)
        c6.font = Font(name=FN, size=9, color=MUTED)
        for cc in (c4, c5, c6):
            cc.alignment = Alignment(horizontal="left", vertical="bottom", indent=0)
    ws.row_dimensions[4].height = 16
    ws.row_dimensions[5].height = 30

    # --- scorecard (rows 10-31) ---
    ws.cell(row=10, column=2, value="Scorecard").font = F_SEC
    for c, h, al in ((2, "", "left"), (5, M["month_label"][:3] + " " + str(M["year"]), "right"),
                     (6, M["prev_label"], "right"), (7, "Change", "right"),
                     (8, "% change", "right")):
        cell = ws.cell(row=11, column=c, value=h or None)
        cell.font, cell.border = F_H, HEAD_BORDER
        cell.alignment = Alignment(horizontal=al, vertical="bottom")
    for c in (3, 4):
        ws.cell(row=11, column=c).border = HEAD_BORDER
    ws.merge_cells("B11:D11")
    for i, (label, f_cur, fk, kind) in enumerate(rows):
        r = 12 + i
        _put(ws, r, 2, label)
        for c in (3, 4):
            ws.cell(row=r, column=c).border = BORDER
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        _put(ws, r, 5, f_cur, fmt[fk], F_CALC)
        pvv = _prev_formula(r, sns_rt + 6) or prev[i]
        _put(ws, r, 6, pvv if pvv is not None else "", fmt[fk], F_PREV)
        if kind == "m":
            signed = (f'+"{sym}"#,##0;-"{sym}"#,##0;"–"' if fk == "money"
                      else '+#,##0;-#,##0;"–"')
            _put(ws, r, 7, f'=IF(N(F{r})=0,"",E{r}-F{r})', signed)
            _put(ws, r, 8, f'=IF(N(F{r})=0,"",E{r}/F{r}-1)', CHG)
        else:
            _put(ws, r, 7, f'=IF(F{r}="","",(E{r}-F{r})*100)', PTS)
            _put(ws, r, 8, "")
    ws.cell(row=32, column=2, value="Green is better than last month and red is worse. For ACoS, "
                                    "TACoS, return rate and stock-outs, lower is better. Blank "
                                    "cells in the last-month column had no source data."
            ).font = F_NOTE

    # --- top products (J10:M16) ---
    PP = _q("Product Performance")
    n = len(P)
    ws.cell(row=10, column=10, value="Top products").font = F_SEC
    for c, h, al in ((10, "", "left"), (12, "Sales", "right"), (13, "Share", "right")):
        cell = ws.cell(row=11, column=c, value=h or None)
        cell.font, cell.border = F_H, HEAD_BORDER
        cell.alignment = Alignment(horizontal=al, vertical="bottom")
    ws.cell(row=11, column=11).border = HEAD_BORDER
    ws.merge_cells("J11:K11")
    rng_s, rng_a = f"{PP}!$C$6:$C${5 + n}", f"{PP}!$A$6:$A${5 + n}"
    for k in range(1, min(5, n) + 1):
        r = 11 + k
        _put(ws, r, 12, f"=LARGE({rng_s},{k})", money)
        _put(ws, r, 10, f"=IFERROR(INDEX({rng_a},MATCH(L{r},{rng_s},0)),\"\")")
        ws.cell(row=r, column=11).border = BORDER
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        _put(ws, r, 13, f"=IFERROR(L{r}/E12,0)", PCT)

    # --- needs attention (J18:M27) ---
    ws.cell(row=18, column=10, value="Next steps").font = F_SEC
    for c in (10, 11, 12, 13):
        ws.cell(row=19, column=c).border = HEAD_BORDER
    for c, h in ((10, "Product"), (12, "Suggested")):
        cell = ws.cell(row=19, column=c, value=h)
        cell.font, cell.alignment = F_H, Alignment(horizontal="left", vertical="bottom")
    ws.merge_cells("J19:K19")
    ws.merge_cells("L19:M19")
    for k in range(min(8, n)):
        r = 20 + k
        _put(ws, r, 10, f"={PP}!A{6 + k}")
        _put(ws, r, 11, None)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        _put(ws, r, 12, f"={PP}!X{6 + k}", font=Font(name=FN, size=9, color=INK))
        _put(ws, r, 13, None)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)

    # --- notes on the month (row 52+) ---
    ws.cell(row=52, column=2, value=f"Notes on {M['month_label'].split()[0]}").font = F_SEC
    for i, text in enumerate(_highlights(data, M)):
        r = 53 + i
        c = ws.cell(row=r, column=2, value=f"{i + 1}.  {text}")
        c.font, c.alignment = F_CALC, Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13)
        ws.row_dimensions[r].height = 15 if len(text) < 120 else 28
    _widths(ws, {"A": 2, **{c: 12.5 for c in "BCDEFGHIJKLM"}})


def _join(items, limit=3):
    items = list(items)
    if len(items) > limit:
        rest = len(items) - limit
        items = items[:limit] + [f"{rest} other{'s' if rest > 1 else ''}"]
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " and " + items[-1]


def _highlights(data, M):
    """Plain-English notes on the month, in the voice of an account manager."""
    t, pv = data["totals"], data["prev"]
    P = data["asins"]
    sym, pm = M["sym"], M["prev_label"].split()[0]
    nm = lambda p: p.get("name") or p["title"]
    out = []
    if pv.get("sales"):
        ch = t["sales"] / pv["sales"] - 1
        line = (f"Sales were {sym}{t['sales']:,.0f}, {'up' if ch >= 0 else 'down'} "
                f"{abs(ch):.1%} on {pm}.")
        if P and P[0].get("sales"):
            line += f" {nm(P[0])} sold the most at {sym}{P[0]['sales']:,.0f}."
        out.append(line)
    elif t.get("sales"):
        out.append(f"Sales were {sym}{t['sales']:,.0f} from {t['units']:,} units.")
    oos = [nm(p) for p in P if p.get("stock_status") == OUT]
    low = [nm(p) for p in P if p.get("stock_status") == LOW]
    if oos or low:
        parts = []
        if oos:
            parts.append(f"{_join(oos)} {'is' if len(oos) == 1 else 'are'} out of stock")
        if low:
            parts.append(f"{_join(low)} {'needs' if len(low) == 1 else 'need'} restocking soon")
        text = "; ".join(parts)
        out.append(text[:1].upper() + text[1:] + ".")
    if t.get("ad_sales"):
        acos = t["ad_spend"] / t["ad_sales"]
        line = (f"Ads cost {sym}{t['ad_spend']:,.0f} and brought in {sym}{t['ad_sales']:,.0f}, "
                f"an ACoS of {acos:.1%}")
        if pv.get("ad_sales"):
            pacos = pv["ad_spend"] / pv["ad_sales"]
            line += f" ({abs(acos - pacos) * 100:.1f} pts {'lower' if acos <= pacos else 'higher'} than {pm})"
        out.append(line + ".")
    hi = [nm(p) for p in P if p.get("ad_sales") and p["ad_spend"] / p["ad_sales"] > 0.35]
    if hi:
        out.append(f"ACoS is above 35% on {_join(hi)}; bids there need trimming.")
    sess, ords = sum(p["sessions"] for p in P), sum(p["orders"] for p in P)
    if pv.get("sessions") and pv.get("orders") and sess:
        c0, c1 = pv["orders"] / pv["sessions"], ords / sess
        out.append(f"Conversion was {c1:.1%}, {abs(c1 - c0) * 100:.1f} pts "
                   f"{'up' if c1 >= c0 else 'down'} on {pm}.")
    if not M.get("has_spapi"):
        out.append("This ads profile isn't linked to a seller account yet, so sales, traffic and "
                   "stock are empty.")
    SR = data.get("sellerise")
    if SR and SR.get("sns"):
        listed = [SR["sns"][p["asin"]] for p in P if p["asin"] in SR["sns"]]
        act = sum(int(x["active"]) for x in listed)
        rev = sum(x["revenue"] for x in listed)
        out.append(f"Subscribe & Save brought in {sym}{rev:,.0f} from {act:,} active subscribers.")
    if SR and (SR.get("account") or {}).get("not_all_cog"):
        out.append("Product costs are missing in Sellerise for some items, so profit is shown "
                   "before those costs.")
    if not SR:
        out.append("Subscribe & Save, fees and product costs come from Sellerise; until it is "
                   "connected they are left as inputs.")
    return out[:6]


# ============================================================= static tabs ===

def _action_log(ws, data, M):
    _title(ws, "Actions and plan", 5)
    _sub(ws, "   ·   ".join(b for b in (M["client"], M.get("marketplace"), M["period"]) if b))
    ws.cell(row=3, column=1, value=f"Work done in {M['month_label'].split()[0]}").font = F_SEC
    _hdr(ws, 4, ["Date", "Area", "What was done", "Why", "Result"], left=5)
    for r in range(5, 11):
        for c in range(1, 6):
            _put(ws, r, c, "", "d mmm" if c == 1 else None, F_IN)
    ws.cell(row=13, column=1, value=f"Plan for {M['next_label']}").font = F_SEC
    _hdr(ws, 14, ["Priority", "Area", "Action", "Aim", "Owner"], left=5)
    plan = []
    P = data["asins"]
    nm = lambda p: p.get("name") or p["title"]
    need = [nm(p) for p in P if p.get("stock_status") in (OUT, LOW)]
    if need:
        plan.append(("High", "Inventory", f"Send stock for {_join(need, 4)}",
                     "No stock-outs next month", "Agency"))
    hi = [nm(p) for p in P if p.get("ad_sales") and p["ad_spend"] / p["ad_sales"] > 0.35]
    if hi:
        plan.append(("High", "Advertising", f"Trim bids on {_join(hi, 4)}",
                     "Bring ACoS under 35%", "Agency"))
    drop = [nm(p) for p in P if p.get("last_sales") and p["sales"] < p["last_sales"] * 0.95]
    if drop:
        plan.append(("Medium", "Sales", f"Find out why sales fell on {_join(drop, 4)}",
                     "Win the sales back", "Agency"))
    over = [nm(p) for p in P if p.get("stock_status") == OVER]
    if over:
        plan.append(("Low", "Inventory", f"Run a deal to clear {_join(over, 4)}",
                     "Avoid aged-stock fees", "Client to approve"))
    plan.append(("Medium", "Subscribe & Save", "Review which products are enrolled and the "
                 "discount on each", "More repeat orders", "Agency and client"))
    for i, row in enumerate(plan[:8]):
        for c, v in enumerate(row, start=1):
            cell = _put(ws, 15 + i, c, v, font=F_CALC)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    _widths(ws, {"A": 11, "B": 18, "C": 62, "D": 28, "E": 18})
    return min(len(plan), 8)


_GUIDE_TABS = [
    ("Summary", "Headline figures, the scorecard against last month, top products, next steps, "
                "charts and notes", "Worked out from the other tabs"),
    ("Product Performance", "One row per product: sales, ads, S&S, returns, stock, profit and a "
                            "suggested next step", "Worked out from the other tabs"),
    ("Product P&L", "Profit per product after fees, ads, refunds and product cost",
     "Sellerise, plus the client's cost sheet"),
    ("Subscribe & Save", "Subscriptions, S&S units and revenue by product, and the last six months",
     "Sellerise"),
    ("Sales by ASIN", "Sales and traffic for each product", "SP-API Business Reports"),
    ("Daily Trend", "Sales and traffic day by day", "SP-API Business Reports"),
    ("Advertising", "Ads by campaign, by product and by search term", "AdLabs"),
    ("Inventory", "Stock on hand, days of cover and restock status", "SP-API FBA inventory"),
    ("Profit & Payout", "What Amazon paid out and the profit after product cost",
     "Product P&L and Sellerise"),
    ("Action Log", "Work done this month and the plan for next month",
     "Agency notes; the plan is drafted from the data"),
]
_GLOSSARY = [
    ("Ordered sales", "Value of everything ordered in the month, before fees and refunds",
     "Rising"),
    ("Sessions", "Visits to the product pages", "Rising"),
    ("Conversion", "Orders divided by sessions: the share of visitors who buy", "Rising"),
    ("Buy Box", "Share of page views where our offer was the default 'Add to Cart'",
     "Above 90%"),
    ("Average price", "Sales divided by units", "Steady or rising"),
    ("ACoS", "Ad spend divided by ad sales: what each {sym} of ad sales cost", "Under 25%"),
    ("TACoS", "Ad spend divided by all sales: how much the business leans on ads",
     "Low and steady"),
    ("ROAS", "Ad sales divided by ad spend: sales for each {sym}1 spent", "Above 4x"),
    ("Organic share", "Share of sales that did not come straight from an ad", "Rising"),
    ("Subscribe & Save", "Amazon programme where buyers get a product on a schedule at a "
                         "discount", "More subscribers"),
    ("Active subscriptions", "Live S&S subscriptions at month end", "Growing"),
    ("Cancellation rate", "Cancelled divided by start of month plus new", "Under 10%"),
    ("Seller discount", "S&S discount the seller funds; Amazon may add more",
     "Weighed against margin"),
    ("Days of cover", "Stock on hand plus inbound, divided by average daily sales",
     "Above the restock line, under 120"),
    ("Return rate", "Units returned divided by units sold", "Under 5%"),
    ("Referral fee", "Amazon's commission on each sale, set by category", ""),
    ("FBA fee", "Amazon's fee to pick, pack and deliver each unit", ""),
    ("COGS", "What each unit costs the client to make or buy", ""),
    ("Net payout", "What Amazon pays out after fees, refunds and ads", "Rising"),
    ("Net profit and margin", "Payout less product cost; margin is profit divided by sales",
     "Rising"),
]


def _guide(ws, sym=""):
    _title(ws, "Notes and glossary", 3)
    _sub(ws, "What each tab holds, where the figures come from, and what the terms mean.")
    ws.cell(row=4, column=1, value="The tabs").font = F_SEC
    _hdr(ws, 5, ["Tab", "What it shows", "Source"], left=3)
    r = 6
    for row in _GUIDE_TABS:
        for c, v in enumerate(row, start=1):
            _put(ws, r, c, v)
        r += 1
    r += 1
    ws.cell(row=r, column=1, value="Reading the figures").font = F_SEC
    for label, desc, font, fill in (
            ("1,234", "Blue figures were pulled from Amazon or Sellerise, or typed in", F_IN, None),
            ("1,234", "Black figures are calculated; edit the blue ones instead", F_CALC, None),
            ("1,234", "Shaded cells are assumptions worth checking", F_CALC, PALE),
            ("(1,234)", "Brackets mean a cost or a fall", F_CALC, None)):
        r += 1
        _put(ws, r, 1, label, font=font, fill=fill).alignment = Alignment(horizontal="right")
        _put(ws, r, 2, desc)
    r += 2
    ws.cell(row=r, column=1, value="Each month").font = F_SEC
    for step in ("1. Pick the account and month in Amazon Ops and generate the report.",
                 "2. Sales, traffic, ads and stock come from Amazon; S&S, fees, refunds and "
                 "payout come from Sellerise.",
                 "3. Fill in product costs and check the shaded assumptions.",
                 "4. Add the month's work to the Action Log and edit the notes on the Summary."):
        r += 1
        ws.cell(row=r, column=1, value=step).font = F_CALC
    r += 2
    ws.cell(row=r, column=1, value="Glossary").font = F_SEC
    r += 1
    _hdr(ws, r, ["Term", "Meaning", "Good sign"], left=3)
    for row in _GLOSSARY:
        r += 1
        for c, v in enumerate(row, start=1):
            _put(ws, r, c, v.replace("{sym}", sym.strip() or "1 unit") if c == 2 else v)
    _widths(ws, {"A": 22, "B": 74, "C": 32})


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
    names = short_names(P, M.get("client", "")) if data["asins"] else {}
    for p in P:     # highlights / plan use the exact rule the Inventory tab shows
        p["stock_status"] = stock_status(p, M["days"])
        p["name"] = names.get(p["asin"], p["title"])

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
    apply_house_style(wb, {"n": len(P), "d_len": d_len, "sa_t": sa_t, "pp_t": pp_t,
                               "pl_t": pl_t, "sns_t": sns_t, "sns_rt": sns_rt,
                               "ad": (ad_a_tot, ad_p0, ad_b_tot, ad_rc, ad_terms),
                               "plan_n": plan_n}, M)
    # Formulas are written without cached values; force Excel to compute on open.
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    wb.save(output_path)
    return output_path
