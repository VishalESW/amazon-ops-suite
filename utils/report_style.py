"""House style for the Monthly Report: conditional formatting, charts, panes, print.

Cell typography/borders are set by report_builder's helpers (serif titles, plain
sans figures, ruled headers, hairline rows, double-ruled totals, no colour fills).
This module adds what depends on the finished layout: restrained conditional
formatting (coloured text only), quiet charts, frozen panes and print settings.
"""

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import (CharacterProperties, Font as DrawFont, Paragraph,
                                   ParagraphProperties, RegularTextRun)
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Font

INK, MUTED, RULE = "1F2933", "6B7280", "E5E7EB"
ACCENT, ACCENT_SOFT = "0B5563", "A8C5C9"
GOOD, BAD, WARN, CALM = "1E7B4F", "B42318", "9A6700", "52606D"

FREEZE = {"Summary": "A3", "Product Performance": "C6", "Product P&L": "C6",
          "Sales by ASIN": "D5", "Daily Trend": "A5", "Advertising": "A5", "Inventory": "C5"}

OUT, LOW, OVER, OK = "Out of stock", "Restock now", "Overstock", "Healthy"


# --------------------------------------------------------------- formatting ---

def _txt(color, bold=False):
    return Font(color=color, bold=bold)


def _pos_neg(ws, rng, invert=False):
    up, down = (BAD, GOOD) if invert else (GOOD, BAD)
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"],
                                                  font=_txt(up)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"],
                                                  font=_txt(down)))


def _sign_text(ws, cell, invert=False):
    """Card deltas are text like '+3.4% vs Sep'."""
    up, down = (BAD, GOOD) if invert else (GOOD, BAD)
    ws.conditional_formatting.add(cell, FormulaRule(formula=[f'LEFT({cell},1)="+"'],
                                                    font=_txt(up)))
    ws.conditional_formatting.add(cell, FormulaRule(formula=[f'LEFT({cell},1)="-"'],
                                                    font=_txt(down)))


def _acos(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0.35"],
                                                  font=_txt(BAD)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0.0001", "0.2"],
                                                  font=_txt(GOOD)))


def _above(ws, rng, limit):
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=[str(limit)],
                                                  font=_txt(BAD)))


def _status(ws, rng):
    for text, color in ((OUT, BAD), (LOW, WARN), (OVER, CALM), (OK, GOOD)):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{text}"'],
                                                      font=_txt(color)))


def _next_step(ws, rng, ref):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{ref}="On track"'],
                                                   font=_txt(GOOD)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND({ref}<>"",{ref}<>"On track")'],
                                                   font=_txt(WARN)))


def _bars(ws, rng):
    ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0,
                                                   end_type="max", color=ACCENT_SOFT))


# ------------------------------------------------------------------- charts ---

def _cp(size, color=MUTED, bold=False, face=None):
    cp = CharacterProperties(sz=size, b=bold, solidFill=color)
    if face:
        cp.latin = DrawFont(typeface=face)
    return cp


def _rich(size, color=MUTED, face=None):
    cp = _cp(size, color, face=face)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _title(text):
    cp = _cp(1050, INK, face="Georgia")
    para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=text)])
    return Title(tx=Text(rich=RichText(p=[para])), overlay=False)


def _quiet(ch):
    """No border, square corners, small grey axis text, faint gridlines, no legend."""
    ch.width, ch.legend = 15, None
    ch.roundedCorners = False
    ch.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    for ax in (ch.x_axis, ch.y_axis):
        ax.delete = False
        ax.majorTickMark = ax.minorTickMark = "none"
        ax.title = None
        ax.txPr = _rich(800)
        ax.spPr = GraphicalProperties(ln=LineProperties(solidFill=RULE))
    ch.y_axis.number_format = "#,##0"
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=RULE))
    ch.x_axis.majorGridlines = None


def _bar(ws, data_col, hdr_row, first, last, cat_col, title, anchor, horizontal=True,
         src_ws=None, color=ACCENT):
    src = src_ws or ws
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.grouping, ch.gapWidth = "clustered", 60
    ch.add_data(Reference(src, min_col=data_col, min_row=hdr_row, max_row=last),
                titles_from_data=True)
    ch.set_categories(Reference(src, min_col=cat_col, min_row=first, max_row=last))
    s = ch.series[0]
    s.graphicalProperties.solidFill = color
    s.graphicalProperties.line.noFill = True
    s.invertIfNegative = False
    _quiet(ch)
    ch.title = _title(title)
    ch.height = 7.5
    ch.x_axis.tickLblSkip = 1
    ch.x_axis.tickLblPos = "low"
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"   # first (biggest) product on top
        ch.x_axis.crosses = "max"                  # keeps the value axis at the bottom
        ch.height = max(7.5, 0.55 * (last - first + 1) + 2)
    ws.add_chart(ch, anchor)


def _line(ws, data_col, hdr_row, first, last, cat_col, title, anchor, date_axis=False,
          src_ws=None, color=ACCENT):
    src = src_ws or ws
    ch = LineChart()
    ch.add_data(Reference(src, min_col=data_col, min_row=hdr_row, max_row=last),
                titles_from_data=True)
    ch.set_categories(Reference(src, min_col=cat_col, min_row=first, max_row=last))
    s = ch.series[0]
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width = 22000
    s.marker.symbol = "none"
    s.smooth = False
    _quiet(ch)
    ch.title = _title(title)
    ch.height = 7.5
    if date_axis:
        ch.x_axis.number_format = "d mmm"
    ws.add_chart(ch, anchor)


# -------------------------------------------------------------------- apply ---

def apply_house_style(wb, L, M):
    """L = layout positions reported by report_builder; M = report meta."""
    sym = M["sym"].strip() if M.get("sym") else ""
    s = f" ({sym})" if sym else ""
    month = M["month_label"].split()[0]
    n = L["n"]

    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = None
        ws.freeze_panes = FREEZE.get(ws.title)
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.oddFooter.left.text = M.get("client", "")
        ws.oddFooter.right.text = "&P / &N"

    # Summary
    ws = wb["Summary"]
    inverted = {21, 22, 27, 31}          # ACoS, TACoS, return rate, stock-outs
    for r in range(12, 32):
        if r != 19:          # ad spend up or down is neither good nor bad
            _pos_neg(ws, f"G{r}:H{r}", invert=r in inverted)
    for col in "BDFJL":
        _sign_text(ws, f"{col}6")
    _sign_text(ws, "H6", invert=True)
    _bars(ws, "M12:M16")
    _next_step(ws, "L20:M27", "$L20")
    pp = wb["Product Performance"]
    top = min(n, 10)
    _bar(ws, 3, 5, 6, 5 + top, 1, (f"Top {top} products by sales{s}" if n > 10
                                   else f"Sales by product{s}"), "B35", src_ws=pp)
    _line(ws, 3, 4, 5, 4 + L["d_len"], 1, f"Daily sales, {month}{s}", "H35",
          date_axis=True, src_ws=wb["Daily Trend"])

    # Product Performance
    ws, t = pp, L["pp_t"]
    a, b = 6, t - 1
    _bars(ws, f"C{a}:C{b}")
    _pos_neg(ws, f"E{a}:E{b}")
    _acos(ws, f"L{a}:L{b}")
    _above(ws, f"R{a}:R{b}", 0.05)
    _status(ws, f"U{a}:U{b}")
    _pos_neg(ws, f"V{a}:W{b}")
    _next_step(ws, f"X{a}:X{b}", f"X{a}")
    _bar(ws, 3, 5, a, b, 1, f"Sales by product{s}", f"A{t + 3}")
    _bar(ws, 22, 5, a, b, 1, f"Net profit by product{s}", f"H{t + 3}", color="3E4C59")

    # Product P&L
    ws, t = wb["Product P&L"], L["pl_t"]
    _pos_neg(ws, f"M6:N{t - 1}")
    _above(ws, f"P6:P{t - 1}", 0.05)

    # Subscribe & Save
    ws, t, rt = wb["Subscribe & Save"], L["sns_t"], L["sns_rt"]
    ws.conditional_formatting.add(f"C11:C{t - 1}", CellIsRule(
        operator="equal", formula=['"No"'], font=_txt(WARN)))
    _pos_neg(ws, f"I11:I{t}")
    _above(ws, f"N11:N{t}", 0.12)
    _bar(ws, 6, rt + 1, rt + 2, rt + 7, 1, f"S&S revenue, last six months{s}",
         f"J{rt + 1}", horizontal=False)
    _line(ws, 2, rt + 1, rt + 2, rt + 7, 1, "Active subscriptions, last six months",
          f"A{rt + 10}", color="3E4C59")

    # Sales by ASIN
    ws, t = wb["Sales by ASIN"], L["sa_t"]
    ws.conditional_formatting.add(f"J5:J{t - 1}", CellIsRule(
        operator="lessThan", formula=["0.9"], font=_txt(BAD)))
    _pos_neg(ws, f"M5:M{t}")

    # Daily Trend
    ws = wb["Daily Trend"]
    t = 5 + L["d_len"]
    _bars(ws, f"C5:C{t - 1}")
    _line(ws, 3, 4, 5, t - 1, 1, f"Daily ordered sales{s}", "K4", date_axis=True)

    # Advertising
    ws = wb["Advertising"]
    a_tot, p0, b_tot, rc, n_terms = L["ad"]
    for r1, r2 in ((5, a_tot - 1), (p0, b_tot - 1), (rc + 2, rc + 1 + n_terms)):
        _acos(ws, f"J{r1}:J{r2}")

    # Inventory
    _status(wb["Inventory"], f"J5:J{4 + n}")

    # Action Log
    ws = wb["Action Log"]
    last = 14 + max(L["plan_n"], 5)
    ws.conditional_formatting.add(f"A15:A{last}", CellIsRule(
        operator="equal", formula=['"High"'], font=_txt(BAD, True)))
    ws.conditional_formatting.add(f"A15:A{last}", CellIsRule(
        operator="equal", formula=['"Medium"'], font=_txt(WARN, True)))
