"""Make a generated Monthly Report look exactly like the reference workbook.

The reference ("Amazon Monthly Report Sample", shipped as
assets/monthly_report_template.xlsx) is the single source of truth for the look:
cell fonts / fills / borders / alignment / number formats, row heights, column
widths, tab colours, freeze panes, conditional-formatting rules and charts.

report_builder writes values + formulas; `apply_reference_style` then clones the
style of the matching template row onto every generated row. Product-keyed tables
have a variable length, so their data rows cycle the template's first two data
rows (keeps any zebra striping) and the TOTAL row maps to the template TOTAL row.
"""

import os
from copy import copy

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Font, PatternFill

TEMPLATE = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                        "assets", "monthly_report_template.xlsx")

TAB = {"Summary": "FF9900", "Product Performance": "FF9900", "Product P&L": "FF9900",
       "Subscribe & Save": "2E75B6", "Guide & Glossary": "7F7F7F"}   # rest: 232F3E
FREEZE = {"Summary": "A3", "Product Performance": "C6", "Product P&L": "C6",
          "Sales by ASIN": "D5", "Daily Trend": "A5", "Advertising": "A5", "Inventory": "A5"}

GOOD, BAD, WARN, OVER = "006100", "C00000", "9C5700", "1F4E78"
GOOD_BG, BAD_BG, WARN_BG, OVER_BG = "E2EFDA", "FDE9E7", "FFF2CC", "DDEBF7"


def _font(color, bold=True):
    return Font(color=color, bold=bold)


def _fill(color):
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


# ------------------------------------------------------------- cell cloning ---

def _clone(src, dst, sym):
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)
    fmt = src.number_format or "General"
    if "₹" in fmt:
        fmt = fmt.replace("₹", sym) if sym else fmt.replace('"₹"', "")
    dst.number_format = fmt


def _map_rows(ws, tws, segments, sym, max_col=None):
    """segments: [(gen_first, gen_last, tpl_first, tpl_last)]; a longer generated
    range cycles the template range."""
    cols = max_col or tws.max_column
    for g1, g2, t1, t2 in segments:
        span = t2 - t1 + 1
        for g in range(g1, g2 + 1):
            t = t1 + (g - g1) % span
            for c in range(1, cols + 1):
                _clone(tws.cell(row=t, column=c), ws.cell(row=g, column=c), sym)
            ws.row_dimensions[g].height = tws.row_dimensions[t].height


def _sheet_basics(ws, tws):
    for key, dim in tws.column_dimensions.items():
        if dim.width:
            ws.column_dimensions[key].width = dim.width
    ws.sheet_properties.tabColor = TAB.get(ws.title, "232F3E")
    ws.freeze_panes = FREEZE.get(ws.title)
    ws.sheet_view.showGridLines = False


# ------------------------------------------------------------------ charts ---

def _bar(ws, data_col, hdr_row, first, last, cat_col, title, color, anchor,
         horizontal=True, gap=50, cats_ws=None):
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.grouping = "clustered"
    ch.gapWidth = gap
    ch.title = title
    src = cats_ws or ws
    ch.add_data(Reference(src, min_col=data_col, min_row=hdr_row, max_row=last),
                titles_from_data=True)
    ch.set_categories(Reference(src, min_col=cat_col, min_row=first, max_row=last))
    ch.series[0].graphicalProperties.solidFill = color
    ch.series[0].graphicalProperties.line.prstDash = "solid"
    ch.series[0].invertIfNegative = False   # losses stay coloured, not hollow
    _axes(ch)
    ch.x_axis.tickLblSkip = 1               # label every product
    ch.x_axis.tickLblPos = "low"            # names at the left edge, clear of negative bars
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"     # first product at the top...
        # Excel stores "vertical axis crosses at maximum category" on the CATEGORY
        # axis; with the reversed order that puts the value axis at the bottom.
        ch.x_axis.crosses = "max"
        ch.height = max(7.5, 0.55 * (last - first + 1) + 2)   # room for every label
    ws.add_chart(ch, anchor)


def _line(ws, data_col, hdr_row, first, last, cat_col, title, color, anchor,
          date_axis=False, src_ws=None):
    ch = LineChart()
    ch.title = title
    src = src_ws or ws
    ch.add_data(Reference(src, min_col=data_col, min_row=hdr_row, max_row=last),
                titles_from_data=True)
    ch.set_categories(Reference(src, min_col=cat_col, min_row=first, max_row=last))
    s = ch.series[0]
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.prstDash = "solid"
    s.marker.symbol = "none"
    s.smooth = False
    if date_axis:
        ch.x_axis.number_format = "DD-MMM"
    _axes(ch)
    ws.add_chart(ch, anchor)


def _axes(ch):
    ch.width, ch.height, ch.legend = 15, 7.5, None
    ch.y_axis.number_format = "#,##0"
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.x_axis.majorTickMark = ch.y_axis.majorTickMark = "none"
    ch.x_axis.minorTickMark = ch.y_axis.minorTickMark = "none"
    ch.x_axis.title = ch.y_axis.title = None
    ch.x_axis.majorGridlines = None


# --------------------------------------------------------- conditional fmt ---

def _pos_neg(ws, rng, invert=False):
    up, down = (BAD, GOOD) if invert else (GOOD, BAD)
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"],
                                                  font=_font(up)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"],
                                                  font=_font(down)))


def _acos(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0.35"],
                                                  font=_font(BAD), fill=_fill(BAD_BG)))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0.2"],
                                                  font=_font(GOOD), fill=_fill(GOOD_BG)))


def _above(ws, rng, limit):
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=[str(limit)],
                                                  font=_font(BAD), fill=_fill(BAD_BG)))


def _status(ws, rng):
    for text, fc, bg in (("OUT OF STOCK", BAD, BAD_BG), ("RESTOCK NOW", WARN, WARN_BG),
                         ("OVERSTOCK", OVER, OVER_BG), ("Healthy", GOOD, GOOD_BG)):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{text}"'],
                                                      font=_font(fc), fill=_fill(bg)))


def _on_track(ws, rng, ref, bold_good=True):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({ref},8)="On track"'],
                                                   font=_font(GOOD, bold_good),
                                                   fill=_fill(GOOD_BG)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({ref},8)<>"On track"'],
                                                   font=_font(WARN), fill=_fill(WARN_BG)))


def _databar(ws, rng):
    ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0,
                                                   end_type="max", color="FF9900"))


def _scale(ws, rng):
    ws.conditional_formatting.add(rng, ColorScaleRule(
        start_type="num", start_value=0, start_color="F8696B", mid_type="num",
        mid_value=0.15, mid_color="FFEB84", end_type="num", end_value=0.35,
        end_color="63BE7B"))


# ------------------------------------------------------------------- apply ---

def apply_reference_style(wb, L, M):
    """L = layout positions reported by report_builder; M = report meta."""
    if not os.path.exists(TEMPLATE):
        return
    tpl = load_workbook(TEMPLATE)
    sym = M["sym"].strip() if M.get("sym") else ""
    s = f" ({sym})" if sym else ""
    month = M["month_label"].split()[0]
    n = L["n"]

    for ws in wb.worksheets:
        if ws.title in tpl.sheetnames:
            _sheet_basics(ws, tpl[ws.title])

    # ---- Summary: fixed layout, cell-for-cell ----
    ws, tws = wb["Summary"], tpl["Summary"]
    _map_rows(ws, tws, [(1, 58, 1, 58)], sym)
    inverted = {21, 22, 27, 31}          # ACoS, TACoS, return rate, stockouts
    for r in range(12, 32):
        if r != 19:
            _pos_neg(ws, f"G{r}:H{r}", invert=r in inverted)
    for col in "BDFJL":
        _pos_neg_arrow(ws, f"{col}6")
    _pos_neg_arrow(ws, "H6", invert=True)
    _databar(ws, "M12:M16")
    _on_track(ws, "J20:M27", "$L20", bold_good=False)
    pp = wb["Product Performance"]
    # The Summary chart sits above Key Highlights (row 52): show at most the top 10
    # products (the list is sorted by sales) so it never grows into them.
    top = min(n, 10)
    _bar(ws, 3, 5, 6, 5 + top, 1, (f"Top {top} Products by Sales{s}" if n > 10
                                   else f"Sales by Product{s}"), "FF9900", "B35", cats_ws=pp)
    _line(ws, 3, 4, 5, 4 + L["d_len"], 1, f"Daily Sales – {month}{s}", "232F3E", "H35",
          date_axis=True, src_ws=wb["Daily Trend"])

    # ---- Product Performance ----
    ws, tws = pp, tpl["Product Performance"]
    t = L["pp_t"]
    _map_rows(ws, tws, [(1, 5, 1, 5), (6, t - 1, 6, 7), (t, t, 14, 14)], sym)
    a, b = 6, t - 1
    _databar(ws, f"C{a}:C{b}")
    _pos_neg(ws, f"E{a}:E{b}")
    _acos(ws, f"L{a}:L{b}")
    _above(ws, f"R{a}:R{b}", 0.05)
    _status(ws, f"U{a}:U{b}")
    _scale(ws, f"W{a}:W{b}")
    _on_track(ws, f"X{a}:X{b}", f"X{a}")
    _bar(ws, 3, 5, a, b, 1, f"Sales by Product{s}", "FF9900", f"A{t + 3}")
    _bar(ws, 22, 5, a, b, 1, f"Net Profit by Product{s}", "548235", f"H{t + 3}")

    # ---- Product P&L ----
    ws, tws = wb["Product P&L"], tpl["Product P&L"]
    t = L["pl_t"]
    _map_rows(ws, tws, [(1, 5, 1, 5), (6, t - 1, 6, 7), (t, t, 14, 14), (t + 1, t + 1, 15, 15)],
              sym)
    cents = f'"{sym}"#,##0.00' if sym else "#,##0.00"
    for r in range(6, t):                 # per-unit fee / COGS keep their cents
        ws.cell(row=r, column=8).number_format = cents
        ws.cell(row=r, column=11).number_format = cents
    _scale(ws, f"N6:N{t - 1}")
    _above(ws, f"P6:P{t - 1}", 0.05)

    # ---- Subscribe & Save ----
    ws, tws = wb["Subscribe & Save"], tpl["Subscribe & Save"]
    t, rt = L["sns_t"], L["sns_rt"]
    _map_rows(ws, tws, [(1, 2, 1, 2), (9, 10, 9, 10), (11, t - 1, 11, 12), (t, t, 19, 19),
                        (t + 1, t + 1, 20, 20), (rt, rt + 7, 22, 29)], sym)
    ws.conditional_formatting.add(f"C11:C{t - 1}", CellIsRule(
        operator="equal", formula=['"No"'], font=_font(WARN), fill=_fill(WARN_BG)))
    _pos_neg(ws, f"I11:I{t - 1}")
    _above(ws, f"N11:N{t - 1}", 0.12)
    _bar(ws, 6, rt + 1, rt + 2, rt + 7, 1, f"S&S Revenue{s} – last 6 months", "FF9900",
         f"J{rt + 1}", horizontal=False, gap=60)
    _line(ws, 2, rt + 1, rt + 2, rt + 7, 1, "Active Subscriptions – last 6 months", "232F3E",
          f"A{rt + 10}")

    # ---- Sales by ASIN ----
    ws, tws = wb["Sales by ASIN"], tpl["Sales by ASIN"]
    t = L["sa_t"]
    _map_rows(ws, tws, [(1, 4, 1, 4), (5, t - 1, 5, 6), (t, t, 13, 13)], sym)
    ws.conditional_formatting.add(f"J5:J{t - 1}", CellIsRule(
        operator="lessThan", formula=["0.9"], font=_font(BAD), fill=_fill(BAD_BG)))
    _pos_neg(ws, f"M5:M{t}")

    # ---- Daily Trend ----
    ws, tws = wb["Daily Trend"], tpl["Daily Trend"]
    t = 5 + L["d_len"]
    _map_rows(ws, tws, [(1, 4, 1, 4), (5, t - 1, 5, 6), (t, t, 35, 35)], sym)
    _databar(ws, f"C5:C{t - 1}")
    _line(ws, 3, 4, 5, t - 1, 1, f"Daily Ordered Sales{s}", "FF9900", "I9", date_axis=True)

    # ---- Advertising ----
    ws, tws = wb["Advertising"], tpl["Advertising"]
    a_tot, p0, b_tot, rc, n_terms = L["ad"]
    _map_rows(ws, tws, [(1, 4, 1, 4), (5, a_tot - 1, 5, 6), (a_tot, a_tot, 12, 12),
                        (p0 - 2, p0 - 1, 15, 16), (p0, b_tot - 1, 17, 18),
                        (b_tot, b_tot + 1, 25, 26), (rc, rc + 1, 28, 29),
                        (rc + 2, rc + 1 + n_terms, 30, 31)], sym)
    for r1, r2 in ((5, a_tot - 1), (p0, b_tot - 1), (rc + 2, rc + 1 + n_terms)):
        _acos(ws, f"J{r1}:J{r2}")

    # ---- Inventory ----
    ws, tws = wb["Inventory"], tpl["Inventory"]
    _map_rows(ws, tws, [(1, 4, 1, 4), (5, 4 + n, 5, 6)], sym)
    _status(ws, f"J5:J{4 + n}")

    # ---- Profit & Payout: fixed rows 1-17 ----
    _map_rows(wb["Profit & Payout"], tpl["Profit & Payout"], [(1, 17, 1, 17)], sym)

    # ---- Action Log ----
    ws, tws = wb["Action Log"], tpl["Action Log"]
    plan_n = max(L["plan_n"], 1)
    _map_rows(ws, tws, [(1, 10, 1, 10), (13, 14, 13, 14), (15, 14 + plan_n, 15, 16)], sym)
    last = 14 + max(plan_n, 5)
    ws.conditional_formatting.add(f"A15:A{last}", CellIsRule(
        operator="equal", formula=['"High"'], font=_font(BAD), fill=_fill(BAD_BG)))
    ws.conditional_formatting.add(f"A15:A{last}", CellIsRule(
        operator="equal", formula=['"Medium"'], font=_font(WARN), fill=_fill(WARN_BG)))

    # ---- Guide & Glossary: fixed layout ----
    _map_rows(wb["Guide & Glossary"], tpl["Guide & Glossary"], [(1, 52, 1, 52)], sym)


def _pos_neg_arrow(ws, cell, invert=False):
    up, down = (BAD, GOOD) if invert else (GOOD, BAD)
    ws.conditional_formatting.add(cell, FormulaRule(formula=[f'LEFT({cell},1)="▲"'],
                                                    font=_font(up)))
    ws.conditional_formatting.add(cell, FormulaRule(formula=[f'LEFT({cell},1)="▼"'],
                                                    font=_font(down)))
