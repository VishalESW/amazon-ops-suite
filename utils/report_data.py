"""Assemble the data for the Amazon Monthly Report workspace (v1).

Sources (no Sellerise yet — v2):
  - SP-API  GET_SALES_AND_TRAFFIC_REPORT  (selected month + prior month) → per-ASIN
    sales/traffic, the daily trend, and the month-over-month scorecard deltas.
  - SP-API  FBA inventory summaries                                      → stock sheet.
  - AdLabs  advertised_product / campaign / search_term (selected month) → advertising.

The AdLabs profile is picked by the user; its matching SP-API account is auto-linked
by name (same matcher the dashboard uses). Returns one plain dict the workbook
builder consumes — see `assemble_report`.
"""

import calendar
import re
from datetime import date, datetime, timedelta, timezone

_PROFILE_ID_RE = re.compile(r"Profile ID:\s*(\d+)")
_MARKETS = {  # marketplace id -> (display name, currency)
    "ATVPDKIKX0DER": ("Amazon.com", "USD"), "A2EUQ1WTGCTBG2": ("Amazon.ca", "CAD"),
    "A1AM78C64UM0Y8": ("Amazon.com.mx", "MXN"), "A2Q3Y263D00KWC": ("Amazon.com.br", "BRL"),
    "A1F83G8C2ARO7P": ("Amazon.co.uk", "GBP"), "A1PA6795UKMFR9": ("Amazon.de", "EUR"),
    "A13V1IB3VIYZZH": ("Amazon.fr", "EUR"), "APJ6JRA9NG5V4": ("Amazon.it", "EUR"),
    "A1RKKUPIHCS9HS": ("Amazon.es", "EUR"), "A21TJRUUN4KGV": ("Amazon.in", "INR"),
    "A39IBJ37TRP1C6": ("Amazon.com.au", "AUD"), "A1VC38T7YXB528": ("Amazon.co.jp", "JPY"),
}
_MONTHS = ["", "January", "February", "March", "April", "May", "June", "July",
           "August", "September", "October", "November", "December"]


def _f(v, d=0.0):
    try:
        return float(str(v).replace(",", "").replace("$", "").replace("%", "").replace("₹", "").strip())
    except (TypeError, ValueError):
        return d


def _g(row, *keys):
    """First present, non-empty value among candidate column names (defensive against
    AdLabs/report column-name drift)."""
    for k in keys:
        if k in row and row[k] not in (None, ""):
            return row[k]
    return ""


def _month_bounds(year, month):
    last = calendar.monthrange(year, month)[1]
    return date(year, month, 1), date(year, month, last)


def _prev_month(year, month):
    return (year - 1, 12) if month == 1 else (year, month - 1)


def _adlabs_filters(cur_start, cur_end, cmp_start, cmp_end):
    def block(key, a, b):
        return {"key": key, "conditions": [
            {"operator": ">=", "values": [a.isoformat()]},
            {"operator": "<=", "values": [b.isoformat()]}], "logical_operator": "AND"}
    return [block("DATE", cur_start, cur_end), block("COMPARE_DATE", cmp_start, cmp_end)]


# ----------------------------------------------------------- SP-API parsing ---

def _parse_sales_by_asin(st_json):
    """{asin: {sessions, page_views, units, orders, sales, buy_box, conversion, asp}}"""
    out = {}
    for e in (st_json.get("salesAndTrafficByAsin") or []):
        asin = (e.get("childAsin") or e.get("parentAsin") or "").strip().upper()
        if not asin:
            continue
        s = e.get("salesByAsin", {}) or {}
        t = e.get("trafficByAsin", {}) or {}
        units = int(s.get("unitsOrdered", 0) or 0)
        sales = _f((s.get("orderedProductSales") or {}).get("amount", 0))
        sessions = int(t.get("sessions", 0) or 0)
        orders = int(s.get("totalOrderItems", 0) or 0)
        row = out.setdefault(asin, {"sessions": 0, "page_views": 0, "units": 0,
                                    "orders": 0, "sales": 0.0, "buy_box": 0.0})
        row["sessions"] += sessions
        row["page_views"] += int(t.get("pageViews", 0) or 0)
        row["units"] += units
        row["orders"] += orders
        row["sales"] += sales
        row["buy_box"] = _f(t.get("buyBoxPercentage", 0)) / 100.0   # API gives 97.5 for 97.5%
    for asin, r in out.items():
        r["conversion"] = (r["orders"] / r["sessions"]) if r["sessions"] else 0.0
        r["asp"] = (r["sales"] / r["units"]) if r["units"] else 0.0
    return out


def _parse_daily(st_json):
    out = []
    for e in (st_json.get("salesAndTrafficByDate") or []):
        s = e.get("salesByDate", {}) or {}
        t = e.get("trafficByDate", {}) or {}
        d = (e.get("date") or "").strip()
        try:
            dow = datetime.strptime(d, "%Y-%m-%d").strftime("%a")
        except ValueError:
            dow = ""
        sessions = int(t.get("sessions", 0) or 0)
        orders = int(s.get("totalOrderItems", 0) or 0)
        out.append({
            "date": d, "day": dow,
            "sales": _f((s.get("orderedProductSales") or {}).get("amount", 0)),
            "units": int(s.get("unitsOrdered", 0) or 0),
            "orders": orders, "sessions": sessions,
            "conversion": (orders / sessions) if sessions else 0.0,
        })
    out.sort(key=lambda r: r["date"])
    return out


def _totals(asin_rows):
    t = {"sales": 0.0, "units": 0, "orders": 0, "sessions": 0, "page_views": 0}
    for r in asin_rows.values():
        t["sales"] += r.get("sales", 0)
        t["units"] += r.get("units", 0)
        t["orders"] += r.get("orders", 0)
        t["sessions"] += r.get("sessions", 0)
        t["page_views"] += r.get("page_views", 0)
    t["conversion"] = (t["orders"] / t["sessions"]) if t["sessions"] else 0.0
    t["asp"] = (t["sales"] / t["units"]) if t["units"] else 0.0
    # Session-weighted, the same way the Sales by ASIN TOTAL row computes it.
    bb = sum(r.get("buy_box", 0) * r.get("sessions", 0) for r in asin_rows.values())
    t["buy_box"] = (bb / t["sessions"]) if t["sessions"] else 0.0
    return t


# ----------------------------------------------------------- AdLabs parsing ---

def _ad_metrics(row):
    return {
        "impressions": int(_f(_g(row, "impressions"))),
        "clicks": int(_f(_g(row, "clicks"))),
        "spend": _f(_g(row, "spend", "cost")),
        "ad_sales": _f(_g(row, "sales", "ad_sales", "sales_1d", "sales_7d")),
        "ad_orders": int(_f(_g(row, "orders", "ad_orders", "conversions"))),
    }


def _derive(m):
    imp, clk, sp, sa = m["impressions"], m["clicks"], m["spend"], m["ad_sales"]
    m["ctr"] = (clk / imp) if imp else 0.0
    m["cpc"] = (sp / clk) if clk else 0.0
    m["acos"] = (sp / sa) if sa else 0.0
    m["roas"] = (sa / sp) if sp else 0.0
    return m


def _ad_products(rows):
    """{asin: {impressions,clicks,spend,ad_sales,ad_orders,title}} + prev spend/sales."""
    out = {}
    for r in rows:
        asin = (_g(r, "asin", "product_asin") or "").strip().upper()
        if not asin:
            continue
        m = out.setdefault(asin, {"impressions": 0, "clicks": 0, "spend": 0.0,
                                  "ad_sales": 0.0, "ad_orders": 0, "title": "",
                                  "prev_spend": 0.0, "prev_sales": 0.0})
        am = _ad_metrics(r)
        for k in ("impressions", "clicks", "spend", "ad_sales", "ad_orders"):
            m[k] += am[k]
        m["prev_spend"] += _f(_g(r, "spend_comparison"))
        m["prev_sales"] += _f(_g(r, "sales_comparison"))
        if not m["title"]:
            m["title"] = _g(r, "title", "product_title")
    return out


def _campaign_type(row):
    t = str(_g(row, "campaign_ad_type", "campaign_ad_type_raw", "campaign_cost_type")).upper()
    if "SB" in t or "BRAND" in t:
        return "SB"
    if "SD" in t or "DISPLAY" in t:
        return "SD"
    name = str(_g(row, "campaign_name")).upper()
    for tag in ("SB", "SD", "SP"):
        if name.startswith(tag):
            return tag
    return "SP"


def _campaigns(rows):
    out = []
    for r in rows:
        name = _g(r, "campaign_name", "name")
        if not name:
            continue
        m = _derive(_ad_metrics(r))
        m["name"] = name
        m["type"] = _campaign_type(r)
        m["prev_spend"] = _f(_g(r, "spend_comparison"))
        m["prev_sales"] = _f(_g(r, "sales_comparison"))
        out.append(m)
    out.sort(key=lambda x: x["spend"], reverse=True)
    return out


def _search_terms(rows, limit=15):
    out = []
    for r in rows:
        term = _g(r, "search_term", "customer_search_term", "query")
        if not term:
            continue
        m = _derive(_ad_metrics(r))
        m["term"] = term
        m["campaign"] = _g(r, "campaign_name")
        out.append(m)
    out.sort(key=lambda x: x["ad_sales"], reverse=True)
    return out[:limit]


# ----------------------------------------------------------- inventory -------

def _inventory(fba_rows, units_by_asin, restock_days=30, sku_by_asin=None):
    """Per-ASIN stock sheet rows from FBA summaries + month units for velocity.
    Stock is summed across an ASIN's SKUs, deduped by FNSKU (an '-FBM' duplicate
    listing shares the FNSKU and must not double-count)."""
    sku_by_asin = sku_by_asin or {}
    agg, seen = {}, set()
    for r in fba_rows:
        asin = (r.get("asin") or "").strip().upper()
        if not asin:
            continue
        key = r.get("fnsku") or r.get("sku")
        if key in seen:
            continue
        seen.add(key)
        a = agg.setdefault(asin, {"available": 0, "inbound": 0, "reserved": 0,
                                  "sku": r.get("sku", ""), "product": r.get("product-name", "")})
        a["available"] += int(_f(r.get("afn-fulfillable-quantity")))
        a["inbound"] += int(_f(r.get("afn-inbound-working-quantity"))
                            + _f(r.get("afn-inbound-shipped-quantity"))
                            + _f(r.get("afn-inbound-receiving-quantity")))
        a["reserved"] += int(_f(r.get("afn-reserved-quantity")))
    out = {}
    for asin, a in agg.items():
        avail, inbound, reserved = a["available"], a["inbound"], a["reserved"]
        sold30 = int(units_by_asin.get(asin, 0))
        ads = (sold30 / 30.0) if sold30 else 0.0
        doc = ((avail + inbound) / ads) if ads else (0.0 if (avail + inbound) == 0 else 999.0)
        if avail == 0:
            status = "Out of stock"
        elif doc < restock_days:
            status = "Restock now"
        elif doc > 120:
            status = "Overstock"
        else:
            status = "Healthy"
        out[asin] = {"sku": sku_by_asin.get(asin) or a["sku"], "product": a["product"],
                     "available": avail, "inbound": inbound, "reserved": reserved,
                     "units_sold_30d": sold30, "avg_daily": round(ads, 2),
                     "days_of_cover": round(doc, 1), "aged_90": "",
                     "status": status}
    return out


# ----------------------------------------------------------- assemble --------

def assemble_report(team_id, slug, profile_name, year, month, brand="", progress=None):
    """Pull every v1 source for one AdLabs profile + month and return the report dict."""
    from blueprints.ads import _adlabs
    from blueprints.dashboard import _match_spapi_account
    import db
    from config import cfg
    from utils import spapi_client

    def note(m):
        if progress:
            progress(m)

    m_start, m_end = _month_bounds(year, month)
    py, pm = _prev_month(year, month)
    p_start, p_end = _month_bounds(py, pm)

    note("Resolving advertising profile…")
    res = _adlabs.read_resource(f"adlabs://profiles/{slug}")
    mm = _PROFILE_ID_RE.search(res or "")
    if not mm:
        raise ValueError("Could not resolve AdLabs profile_id")
    profile_id = mm.group(1)
    filters = _adlabs_filters(m_start, m_end, p_start, p_end)

    note("Loading advertising (AdLabs)…")
    ap = _adlabs.download_rows(_adlabs.first_reference(_adlabs.get_entity_data(
        "advertised_product", team_id=int(team_id), profile_id=profile_id, filters=filters)))
    camp = _adlabs.download_rows(_adlabs.first_reference(_adlabs.get_entity_data(
        "campaign", team_id=int(team_id), profile_id=profile_id, filters=filters)))
    try:
        st_rows = _adlabs.download_rows(_adlabs.first_reference(_adlabs.get_entity_data(
            "search_term", team_id=int(team_id), profile_id=profile_id, filters=filters)))
    except Exception:  # noqa: BLE001 — search terms are optional
        st_rows = []

    ad_products = _ad_products(ap)
    campaigns = _campaigns(camp)
    search_terms = _search_terms(st_rows)

    # --- SP-API (sales/traffic + inventory) via the matched account ---------
    acct = _match_spapi_account(profile_name, brand)
    cur_asins, prev_asins, daily, fba_rows, sku_by_asin = {}, {}, [], [], {}
    trend_sales = {}      # "YYYY-MM" -> ordered sales, for the S&S 6-month trend
    meta_store, marketplace, currency = profile_name, "", ""
    if acct:
        note(f"Matched SP-API account: {acct.get('name')}")
        rt = db.get_account_refresh_token(acct["id"])
        if rt:
            endpoint, mkt, region, _mname, store = spapi_client.resolve_endpoint_and_marketplace(
                rt, cfg.SPAPI_REGION)
            meta_store = store or acct.get("name") or profile_name
            marketplace = mkt or acct.get("marketplace_id") or ""
            client = spapi_client.SpApiClient(rt, endpoint=endpoint, marketplace_id=mkt)
            note("Loading sales & traffic (SP-API)…")
            cur_json = client.fetch_sales_traffic_range(m_start, m_end)
            cur_asins = _parse_sales_by_asin(cur_json)
            daily = _parse_daily(cur_json)
            note("Loading last month for comparison…")
            try:
                prev_asins = _parse_sales_by_asin(client.fetch_sales_traffic_range(p_start, p_end))
            except Exception:  # noqa: BLE001 — comparison is best-effort
                prev_asins = {}
            # Months 2-5 back (one by-date report) so the S&S trend has total sales.
            ty, tm = py, pm
            for _ in range(4):
                ty, tm = _prev_month(ty, tm)
            note("Loading earlier months for the S&S trend…")
            try:
                t_start = _month_bounds(ty, tm)[0]
                t_end = p_start - timedelta(days=1)
                for d in _parse_daily(client.fetch_sales_traffic_range(t_start, t_end)):
                    key = (d.get("date") or "")[:7]
                    if key:
                        trend_sales[key] = trend_sales.get(key, 0.0) + d.get("sales", 0.0)
            except Exception:  # noqa: BLE001 — trend sales are best-effort
                trend_sales = {}
            note("Loading listings + FBA inventory (SP-API)…")
            try:
                listings = client.fetch_tsv_report(spapi_client.RT_OPEN_LISTINGS)
            except Exception:  # noqa: BLE001 — fall back to an unfiltered inventory call
                listings = []
            skus = []
            for row in listings:
                sku = (row.get("seller-sku") or "").strip()
                asin = (row.get("asin1") or "").strip().upper()
                if not sku:
                    continue
                skus.append(sku)
                # Display SKU: prefer the FBA listing over an "-FBM"/"_FBM" duplicate.
                is_fbm = bool(re.search(r"[-_\s]FBM$", sku, re.I))   # "-FBM", "_FBM", " - FBM"
                if asin and (asin not in sku_by_asin or not is_fbm):
                    sku_by_asin[asin] = sku
            try:
                fba_rows, _ = spapi_client.fetch_live_fba(client, listings)
            except Exception:  # noqa: BLE001
                fba_rows = []
    else:
        note("No matching SP-API account — ads only; connect the seller account for sales/inventory.")

    units_by_asin = {a: r["units"] for a, r in cur_asins.items()}
    inventory = _inventory(fba_rows, units_by_asin, sku_by_asin=sku_by_asin)

    # --- merge per-ASIN (sales + ads + inventory) ---------------------------
    all_asins = set(cur_asins) | set(ad_products) | set(inventory)
    asins = []
    for a in all_asins:
        s = cur_asins.get(a, {})
        ad = ad_products.get(a, {})
        inv = inventory.get(a, {})
        prev = prev_asins.get(a, {})
        title = s.get("title") or ad.get("title") or inv.get("product") or a
        # Only products with activity this or last month (drops dormant variants).
        if not (s.get("sales") or s.get("units") or ad.get("spend") or prev.get("sales")):
            continue
        asins.append({
            "asin": a, "sku": inv.get("sku") or sku_by_asin.get(a, ""), "title": title,
            "sessions": s.get("sessions", 0), "page_views": s.get("page_views", 0),
            "units": s.get("units", 0), "orders": s.get("orders", 0),
            "sales": s.get("sales", 0.0), "conversion": s.get("conversion", 0.0),
            "buy_box": s.get("buy_box", 0.0), "asp": s.get("asp", 0.0),
            "last_sales": prev.get("sales", 0.0),
            "impressions": ad.get("impressions", 0), "clicks": ad.get("clicks", 0),
            "ad_spend": ad.get("spend", 0.0), "ad_sales": ad.get("ad_sales", 0.0),
            "ad_orders": ad.get("ad_orders", 0),
            "available": inv.get("available", 0), "inbound": inv.get("inbound", 0),
            "reserved": inv.get("reserved", 0), "days_of_cover": inv.get("days_of_cover", 0),
            "aged_90": inv.get("aged_90", ""), "stock_status": inv.get("status", ""),
            "units_sold_30d": inv.get("units_sold_30d", s.get("units", 0)),
            "avg_daily": inv.get("avg_daily", 0),
        })
    asins.sort(key=lambda r: r["sales"], reverse=True)

    cur_tot = _totals(cur_asins)
    prev_tot = _totals(prev_asins)
    # Account ad totals on ONE basis — campaign totals (they include Sponsored Brands /
    # Display spend not tied to a product), matching the Advertising tab and scorecard.
    src = campaigns or list(ad_products.values())
    ad_spend = sum(c.get("spend", 0) for c in src)
    ad_sales = sum(c.get("ad_sales", 0) for c in src)
    prev_ad_spend = sum(c.get("prev_spend", 0) for c in src)
    prev_ad_sales = sum(c.get("prev_sales", 0) for c in src)

    mk_name, currency = _MARKETS.get(marketplace, (marketplace or "Amazon", ""))
    marketplace_name = mk_name

    # --- Sellerise (S&S, fees/COGS/refunds, payout lines) if connected ------
    sellerise = None
    try:
        from utils.sellerise_data import fetch_sellerise
        sellerise = fetch_sellerise(meta_store or re.sub(r"\s*\(.*\)$", "", profile_name),
                                    marketplace or "ATVPDKIKX0DER", currency or "USD",
                                    year, month, progress=progress)
    except Exception as e:  # noqa: BLE001 — Sellerise is enrichment; never fail the report
        note(f"Sellerise skipped: {e}")

    return {
        "meta": {
            "client": meta_store, "marketplace": marketplace_name, "currency": currency,
            "month_label": f"{_MONTHS[month]} {year}",
            "period": f"1–{_month_bounds(year, month)[1].day} {_MONTHS[month][:3]} {year}",
            "prev_label": f"{_MONTHS[pm][:3]} {py}",
            "generated": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            "has_spapi": bool(acct), "year": year, "month": month,
        },
        "asins": asins, "daily": daily,
        "campaigns": campaigns, "ad_products": ad_products, "search_terms": search_terms,
        "sellerise": sellerise,
        "trend_sales": trend_sales,
        "totals": {**cur_tot, "ad_spend": ad_spend, "ad_sales": ad_sales},
        "prev": {**prev_tot, "ad_spend": prev_ad_spend, "ad_sales": prev_ad_sales},
    }
