"""Client-ready 2-page PDF of the YoY report (from utils.yoy_summary.compute output).

Page 1: headline figures (YTD vs same months last year, budget), monthly net sales
(this year vs last year) and monthly total net $.
Page 2: where the money goes (cost mix), marketplaces, top products.
"""

from datetime import date

from reportlab.graphics.charts.barcharts import HorizontalBarChart, VerticalBarChart
from reportlab.graphics.charts.lineplots import LinePlot
from reportlab.graphics.shapes import Drawing, String
from reportlab.graphics.widgets.markers import makeMarker
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

INK = colors.HexColor("#1F2933")
MUTED = colors.HexColor("#6B7280")
RULE = colors.HexColor("#E5E7EB")
ACCENT = colors.HexColor("#1F4E79")
LAST = colors.HexColor("#A6A6A6")
GOOD = colors.HexColor("#1E7B4F")
BAD = colors.HexColor("#B42318")
PROFIT = colors.HexColor("#548235")

H1 = ParagraphStyle("h1", fontName="Helvetica-Bold", fontSize=18, leading=22, textColor=INK)
H2 = ParagraphStyle("h2", fontName="Helvetica-Bold", fontSize=11, leading=14, textColor=INK,
                    spaceBefore=4, spaceAfter=4)
SMALL = ParagraphStyle("small", fontName="Helvetica", fontSize=8, leading=10, textColor=MUTED)
CELL = ParagraphStyle("cell", fontName="Helvetica", fontSize=8, leading=10, textColor=INK)
BIG = ParagraphStyle("big", fontName="Helvetica-Bold", fontSize=17, leading=21, textColor=INK)

_SYM = {"USD": "$", "CAD": "C$", "GBP": "£", "EUR": "€", "MXN": "MX$", "AUD": "A$", "INR": "₹",
        "JPY": "¥", "AED": "AED ", "SEK": "kr ", "PLN": "zł ", "BRL": "R$", "SGD": "S$"}


def _money(v, cur, zero_dash=False):
    if v is None or (zero_dash and abs(v) < 0.5):
        return "–"
    sym = _SYM.get(cur, cur + " ")
    s = f"{sym}{abs(v):,.0f}"
    return f"({s})" if v < 0 else s


def _pct(v, signed=False):
    if v is None:
        return "–"
    return f"{v:+.1%}" if signed else f"{v:.1%}"


def _kpi_table(s):
    cur = s["base"]
    by = {k["key"]: k for k in s["kpis"]}
    rates = {r["label"]: r for r in s["rates"]}

    def card(label, value, sub, sub_color=MUTED):
        return [Paragraph(f'<font size="8" color="#6B7280">{label.upper()}</font>', CELL),
                Paragraph(value, BIG),
                Paragraph(f'<font size="8" color="#{sub_color.hexval()[2:]}">{sub}</font>', CELL)]

    def yoy_sub(k, lower_better=False):
        y = k.get("yoy")
        if y is None:
            return "no last-year data", MUTED
        good = (y < 0) if lower_better else (y >= 0)
        return f"{y:+.1%} vs last year", GOOD if good else BAD

    cards = []
    net = by["net"]
    sub, col = yoy_sub(net)
    cards.append(card("Net product sales", _money(net["this"], cur), sub, col))
    tn = by["total_net"]
    sub, col = yoy_sub(tn)
    cards.append(card("Total net $", _money(tn["this"], cur), sub, col))
    m = rates["Net margin"]
    d = (m["this"] - m["last"]) * 100 if m["this"] is not None and m["last"] is not None else None
    cards.append(card("Net margin", _pct(m["this"]),
                      f"{d:+.1f} pts vs last year" if d is not None else "no last-year data",
                      (GOOD if d >= 0 else BAD) if d is not None else MUTED))
    a = rates["Advertising % of sales"]
    d = (a["this"] - a["last"]) * 100 if a["this"] is not None and a["last"] is not None else None
    cards.append(card("Advertising % of sales", _pct(a["this"]),
                      f"{d:+.1f} pts vs last year" if d is not None else "no last-year data",
                      (GOOD if d <= 0 else BAD) if d is not None else MUTED))
    b = s["budget"]
    if b.get("ytd"):
        cards.append(card("vs budget", _pct(b["pct"]),
                          f"{_money(b['actual'], cur)} of {_money(b['ytd'], cur)}",
                          GOOD if (b["pct"] or 0) >= 1 else BAD))
    else:
        cards.append(card("vs budget", "–", "no budget saved"))
    cols = [[c[i] for c in cards] for i in range(3)]
    t = Table(cols, colWidths=[52 * mm] * len(cards))
    t.setStyle(TableStyle([("LINEABOVE", (0, 0), (-1, 0), 1.2, ACCENT),
                           ("VALIGN", (0, 0), (-1, -1), "TOP"),
                           ("LEFTPADDING", (0, 0), (-1, -1), 2),
                           ("BOTTOMPADDING", (0, 1), (-1, 1), 4)]))
    return t


def _line_chart(s, width, height):
    d = Drawing(width, height)
    mo = s["monthly"]
    upto = max(s["months_with_data"]) if s["months_with_data"] else 0
    this = [(i + 1, v) for i, v in enumerate(mo["net_this"]) if i < upto]
    last = [(i + 1, v) for i, v in enumerate(mo["net_last"]) if v]
    lp = LinePlot()
    lp.x, lp.y, lp.width, lp.height = 40, 22, width - 60, height - 44
    lp.data = [last or [(1, 0)], this or [(1, 0)]]
    lp.lines[0].strokeColor, lp.lines[0].strokeWidth = LAST, 1.5
    lp.lines[1].strokeColor, lp.lines[1].strokeWidth = ACCENT, 2.2
    lp.lines[1].symbol = makeMarker("FilledCircle", size=3)
    lp.xValueAxis.valueMin, lp.xValueAxis.valueMax, lp.xValueAxis.valueStep = 1, 12, 1
    lp.xValueAxis.labelTextFormat = lambda v: mo["labels"][int(v) - 1] if 1 <= v <= 12 else ""
    lp.xValueAxis.labels.fontSize = lp.yValueAxis.labels.fontSize = 7
    lp.xValueAxis.labels.fontName = lp.yValueAxis.labels.fontName = "Helvetica"
    lp.xValueAxis.labels.fillColor = lp.yValueAxis.labels.fillColor = MUTED
    lp.yValueAxis.valueMin = 0
    lp.yValueAxis.labelTextFormat = lambda v: f"{v / 1000:,.0f}k" if abs(v) >= 1000 else f"{v:,.0f}"
    lp.yValueAxis.visibleGrid, lp.yValueAxis.gridStrokeColor = True, RULE
    lp.xValueAxis.strokeColor = lp.yValueAxis.strokeColor = RULE
    d.add(lp)
    d.add(String(40, height - 12, f"Net product sales by month ({s['base']})", fontName="Helvetica-Bold",
                 fontSize=9, fillColor=INK))
    d.add(String(width - 150, height - 12, f"— {s['year']}", fontName="Helvetica-Bold", fontSize=8,
                 fillColor=ACCENT))
    d.add(String(width - 95, height - 12, f"— {s['year'] - 1}", fontName="Helvetica", fontSize=8,
                 fillColor=LAST))
    return d


def _bar_chart(s, width, height):
    d = Drawing(width, height)
    mo = s["monthly"]
    bc = VerticalBarChart()
    bc.x, bc.y, bc.width, bc.height = 40, 22, width - 60, height - 44
    bc.data = [mo["tn_last"], mo["tn_this"]]
    bc.categoryAxis.categoryNames = mo["labels"]
    bc.bars[0].fillColor, bc.bars[1].fillColor = colors.HexColor("#D9D9D9"), PROFIT
    bc.bars.strokeColor = None
    bc.groupSpacing, bc.barSpacing = 4, 1
    bc.categoryAxis.labels.fontSize = bc.valueAxis.labels.fontSize = 7
    bc.categoryAxis.labels.fontName = bc.valueAxis.labels.fontName = "Helvetica"
    bc.categoryAxis.labelAxisMode = "low"          # month names under the chart, not on 0
    bc.categoryAxis.labels.fillColor = bc.valueAxis.labels.fillColor = MUTED
    bc.valueAxis.labelTextFormat = lambda v: f"{v / 1000:,.0f}k" if abs(v) >= 1000 else f"{v:,.0f}"
    bc.valueAxis.visibleGrid, bc.valueAxis.gridStrokeColor = True, RULE
    bc.categoryAxis.strokeColor = bc.valueAxis.strokeColor = RULE
    d.add(bc)
    d.add(String(40, height - 12, f"Total net $ by month ({s['base']})", fontName="Helvetica-Bold",
                 fontSize=9, fillColor=INK))
    return d


def _cost_chart(s, width, height):
    d = Drawing(width, height)
    items = [c for c in s["cost_mix"]]
    hb = HorizontalBarChart()
    hb.x, hb.y, hb.width, hb.height = 110, 10, width - 130, height - 34
    hb.data = [[max(c["value"], 0) for c in items]]
    hb.categoryAxis.categoryNames = [c["label"] for c in items]
    hb.categoryAxis.reverseDirection = 1
    hb.bars[0].fillColor = ACCENT
    hb.bars.strokeColor = None
    hb.categoryAxis.labels.fontSize = hb.valueAxis.labels.fontSize = 7
    hb.categoryAxis.labels.fontName = hb.valueAxis.labels.fontName = "Helvetica"
    hb.categoryAxis.labels.fillColor = hb.valueAxis.labels.fillColor = MUTED
    hb.valueAxis.valueMin = 0
    hb.valueAxis.labelTextFormat = lambda v: f"{v / 1000:,.0f}k" if abs(v) >= 1000 else f"{v:,.0f}"
    hb.valueAxis.visibleGrid, hb.valueAxis.gridStrokeColor = True, RULE
    hb.categoryAxis.strokeColor = hb.valueAxis.strokeColor = RULE
    d.add(hb)
    d.add(String(0, height - 12, f"Where the money goes, {s['period']} ({s['base']})",
                 fontName="Helvetica-Bold", fontSize=9, fillColor=INK))
    return d


def _table(rows, widths, money_cols=(), align_right_from=1):
    t = Table(rows, colWidths=widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8), ("FONT", (0, 1), (-1, -1), "Helvetica", 8),
        ("TEXTCOLOR", (0, 0), (-1, 0), INK), ("TEXTCOLOR", (0, 1), (-1, -1), INK),
        ("LINEBELOW", (0, 0), (-1, 0), 1, INK), ("LINEBELOW", (0, 1), (-1, -1), 0.3, RULE),
        ("ALIGN", (align_right_from, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
    return t


def build_pdf(s, path):
    cur = s["base"]
    doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=14 * mm, rightMargin=14 * mm,
                            topMargin=12 * mm, bottomMargin=12 * mm,
                            title=f"{s['client']} – Amazon YoY {s['year']}")
    W = landscape(A4)[0] - 28 * mm
    el = [Paragraph(f"{s['client']} · Amazon year over year", H1),
          Paragraph(f"{s['period']} against the same months of {s['year'] - 1}. All marketplaces "
                    f"in {cur}. Prepared {date.today().day} {date.today():%b %Y}.", SMALL),
          Spacer(1, 6 * mm), _kpi_table(s), Spacer(1, 6 * mm)]
    charts = Table([[_line_chart(s, W / 2 - 4, 100 * mm), _bar_chart(s, W / 2 - 4, 100 * mm)]],
                   colWidths=[W / 2, W / 2])
    charts.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    el += [charts]
    if s.get("missing_fx"):
        el.append(Paragraph("Not included (no exchange rate): " + ", ".join(s["missing_fx"]), SMALL))
    el.append(PageBreak())

    # page 2
    left = [_cost_chart(s, W * 0.45, 56 * mm)]
    mrows = [["Marketplace", f"Net sales {s['year']}", f"Net sales {s['year'] - 1}", "YoY",
              "Total net $", "Net margin"]]
    for m in s["markets"]:
        yoy = (m["net_this"] / m["net_last"] - 1) if m["net_last"] else None
        mrows.append([m["label"] + (f" ({m['currency']})" if m["currency"] != cur else ""),
                      _money(m["net_this"], cur), _money(m["net_last"], cur, True), _pct(yoy, True),
                      _money(m["total_net_this"], cur),
                      _pct(m["total_net_this"] / m["net_this"]) if m["net_this"] else "–"])
    right = [Paragraph("Marketplaces", H2),
             _table(mrows, [40 * mm, 27 * mm, 27 * mm, 16 * mm, 25 * mm, 20 * mm])]
    top = Table([[left, right]], colWidths=[W * 0.45, W * 0.55])
    top.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0)]))
    el += [top, Spacer(1, 5 * mm), Paragraph("Top products", H2)]
    prows = [["Product", "Marketplace", f"Net sales {s['year']}", f"Net sales {s['year'] - 1}", "YoY",
              "Units", "Ad spend", "Contribution"]]
    for p in s["top_products"][:8]:
        name = (p["title"] or p["sku"])[:70]
        prows.append([Paragraph(f"{name}<br/><font color='#6B7280'>{p['sku']}</font>", CELL),
                      p["market"], _money(p["net"], cur), _money(p["net_ly"], cur, True),
                      _pct(p["yoy"], True), f"{p['units']:,}",
                      _money(p["ad_spend"], cur) if s.get("has_ads") else "–",
                      _money(p["contribution"], cur)])
    el.append(_table(prows, [W - 7 * 24 * mm, 24 * mm, 24 * mm, 24 * mm, 24 * mm, 24 * mm, 24 * mm,
                             24 * mm], align_right_from=2))
    el.append(Spacer(1, 3 * mm))
    el.append(Paragraph("Net sales = product sales + other income + promotions + returns. Total net $ "
                        "= net sales less referral and FBA fees, advertising, storage, COGS and other "
                        "costs. Contribution per product is before storage and other account costs"
                        + ("; ad spend per product comes from AdLabs." if s.get("has_ads") else ".")
                        + " Figures come from Amazon's settlement transactions.", SMALL))

    def footer(canvas, _doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(MUTED)
        canvas.drawString(14 * mm, 7 * mm, f"{s['client']} · Amazon YoY {s['year']}")
        canvas.drawRightString(landscape(A4)[0] - 14 * mm, 7 * mm, f"Page {_doc.page}")
        canvas.restoreState()

    doc.build(el, onFirstPage=footer, onLaterPages=footer)
    return path
