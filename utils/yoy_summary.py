"""YoY figures computed in Python (same logic as the workbook), for the live page and PDF.

Per marketplace and month:
  gross  = FBM + FBA + other sales + promos          (sheet column G)
  net    = gross + FBM returns + FBA returns          (K)
  costs  = referral + FBA + ads + storage + COGS + other   (L..Q)
  total net $ = net - costs                           (S)
COGS = units x unit cost for months with product data and saved costs (SKUs without a
cost use the COGS %), else (FBM + FBA sales) x (1 - COGS %), default 84% like the template.
Year to date = months of the report year that have data; last year uses the same months.
Everything is converted to the home currency with the saved / ECB FX rates.
"""

import calendar

COST_KEYS = ["referral_fees", "fba_fees", "advertising", "storage_fees", "cogs", "other_costs"]
COST_LABELS = {"referral_fees": "Referral fees", "fba_fees": "FBA fees", "advertising": "Advertising",
               "storage_fees": "Storage & inventory", "cogs": "COGS", "other_costs": "Other costs"}
DEFAULT_COGS_PCT = 84.0


def _month(d):
    d = d or {}
    g = lambda k: float(d.get(k) or 0)
    gross = g("fbm_sales") + g("fba_sales") + g("other_sales") + g("promos")
    net = gross + g("fbm_returns") + g("fba_returns")
    return {"gross": gross, "returns": g("fbm_returns") + g("fba_returns"), "net": net,
            "referral_fees": g("referral_fees"), "fba_fees": g("fba_fees"),
            "advertising": g("advertising"), "storage_fees": g("storage_fees"),
            "other_costs": g("other_costs"), "product_sales": g("fbm_sales") + g("fba_sales")}


def _cogs(mk, y, m, product_sales, unit_costs, pct):
    costs = (unit_costs or {}).get(mk["id"]) or {}
    skus = ((mk.get("products") or {}).get(y) or {}).get(m)
    if costs and skus:
        return sum(p.get("units", 0) * costs[s] if s in costs
                   else p.get("sales", 0) * (1 - pct / 100) for s, p in skus.items())
    return product_sales * (1 - pct / 100)


def compute(data, fx=None):
    """data = yoy_data.assemble(...) (client=None is fine: saved data only)."""
    meta, inputs = data["meta"], data.get("inputs") or {}
    year, base = meta["year"], meta["base_currency"]
    fx = fx or {}
    unit_costs = inputs.get("unit_costs") or {}
    cogs_pct = inputs.get("cogs_pct") or {}
    markets = data["markets"]
    months_this = sorted({int(m) for mk in markets for m in (mk["years"].get(year) or {})})

    def rate(mk):
        return 1.0 if mk["currency"] == base else float(fx.get(mk["currency"]) or 0) or None

    monthly = {k: [0.0] * 12 for k in ("net_this", "net_last", "tn_this", "tn_last")}
    tot = {y: {} for y in (year, year - 1)}
    by_market = []
    missing_fx = []
    for mk in markets:
        r = rate(mk)
        if r is None:
            missing_fx.append(mk["currency"])
            continue
        pct = float(cogs_pct.get(mk["id"]) or DEFAULT_COGS_PCT)
        mrow = {"label": mk["label"], "currency": mk["currency"], "net_this": 0.0,
                "net_last": 0.0, "total_net_this": 0.0}
        for y in (year, year - 1):
            for m in range(1, 13):
                d = (mk["years"].get(y) or {}).get(m)
                if d is None:
                    continue
                v = _month(d)
                v["cogs"] = _cogs(mk, y, m, v["product_sales"], unit_costs, pct)
                v["total_net"] = v["net"] - sum(v[k] for k in COST_KEYS)
                key = "this" if y == year else "last"
                monthly[f"net_{key}"][m - 1] += v["net"] * r
                monthly[f"tn_{key}"][m - 1] += v["total_net"] * r
                if y == year or m in months_this:          # YTD: same months last year
                    t = tot[y]
                    for k in ("gross", "returns", "net", "total_net", *COST_KEYS):
                        t[k] = t.get(k, 0.0) + v[k] * r
                    if y == year:
                        mrow["net_this"] += v["net"] * r
                        mrow["total_net_this"] += v["total_net"] * r
                    else:
                        mrow["net_last"] += v["net"] * r
        by_market.append(mrow)
    t, l = tot[year], tot[year - 1]

    def kpi(key, label, kind="money", lower_better=False):
        a, b = t.get(key, 0.0), l.get(key, 0.0)
        return {"key": key, "label": label, "this": a, "last": b, "kind": kind,
                "change": a - b, "yoy": (a / b - 1) if b else None, "lower_better": lower_better}

    kpis = [kpi("gross", "Gross sales"), kpi("returns", "Returns", lower_better=True),
            kpi("net", "Net product sales")] + \
        [kpi(k, COST_LABELS[k], lower_better=True) for k in COST_KEYS] + \
        [kpi("total_net", "Total net $")]
    ratio = lambda a, b: (a / b) if b else None
    rates = [
        {"label": "Net margin", "this": ratio(t.get("total_net", 0), t.get("net", 0)),
         "last": ratio(l.get("total_net", 0), l.get("net", 0))},
        {"label": "Return rate", "this": ratio(abs(t.get("returns", 0)), t.get("gross", 0)),
         "last": ratio(abs(l.get("returns", 0)), l.get("gross", 0)), "lower_better": True},
        {"label": "Advertising % of sales", "this": ratio(t.get("advertising", 0), t.get("gross", 0)),
         "last": ratio(l.get("advertising", 0), l.get("gross", 0)), "lower_better": True},
    ]
    budget = ((inputs.get("budget") or {}).get(str(year)) or {})
    monthly_budget = [(b or 0) for b in (budget.get("monthly") or [])] + [0] * 12
    budget_ytd = sum(monthly_budget[m - 1] for m in months_this) if any(monthly_budget) else None

    top = []
    from utils.yoy_extras import sku_ad_spend
    for mk in markets:
        r = rate(mk)
        if r is None:
            continue
        prods = mk.get("products") or {}
        ads_this = sku_ad_spend(mk, year)
        costs = unit_costs.get(mk["id"]) or {}
        agg = {}
        for y in (year, year - 1):
            for m, skus in (prods.get(y) or {}).items():
                if y != year and int(m) not in months_this:
                    continue
                for s, p in skus.items():
                    a = agg.setdefault(s, {"sku": s, "title": p.get("title") or "", "market": mk["label"],
                                           "net": 0.0, "net_ly": 0.0, "units": 0, "fees": 0.0,
                                           "cogs": 0.0, "currency": mk["currency"]})
                    net = p.get("sales", 0) + p.get("promos", 0) + p.get("returns", 0)
                    if y == year:
                        a["net"] += net * r
                        a["units"] += int(p.get("units", 0))
                        a["fees"] += (p.get("referral", 0) + p.get("fba", 0)) * r
                        if s in costs:
                            a["cogs"] += p.get("units", 0) * costs[s] * r
                    else:
                        a["net_ly"] += net * r
                    if not a["title"] and p.get("title"):
                        a["title"] = p["title"]
        for s, a in agg.items():
            a["ad_spend"] = ads_this.get(s, 0) * r
            a["contribution"] = a["net"] - a["fees"] - a["ad_spend"] - a["cogs"]
            a["yoy"] = (a["net"] / a["net_ly"] - 1) if a["net_ly"] else None
            top.append(a)
    top.sort(key=lambda a: -a["net"])

    upto = calendar.month_abbr[months_this[-1]] if months_this else ""
    return {
        "client": meta.get("client"), "year": year, "base": base,
        "period": f"Jan–{upto} {year}" if months_this else f"{year} (no data yet)",
        "months_with_data": months_this, "missing_fx": sorted(set(missing_fx)),
        "kpis": kpis, "rates": rates,
        "budget": {"ytd": budget_ytd, "actual": t.get("net", 0.0),
                   "pct": (t.get("net", 0.0) / budget_ytd) if budget_ytd else None,
                   "monthly": monthly_budget[:12]},
        "markets": by_market,
        "monthly": {"labels": [calendar.month_abbr[i] for i in range(1, 13)], **monthly},
        "cost_mix": [{"label": COST_LABELS[k], "value": t.get(k, 0.0)} for k in COST_KEYS],
        "top_products": top[:15],
        "has_ads": any((mk.get("ads") or {}).get(year) for mk in markets),
    }


def fx_for(data):
    """Saved FX wins, else today's ECB rate (same as the workbook)."""
    from utils.yoy_builder import fx_rates
    base = data["meta"]["base_currency"]
    foreign = sorted({m["currency"] for m in data["markets"] if m["currency"] != base})
    rates = fx_rates(base, foreign) if foreign else {}
    rates.update({k: v for k, v in ((data.get("inputs") or {}).get("fx") or {}).items() if v})
    return rates
