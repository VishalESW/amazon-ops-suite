"""Pull the Monthly Report's Sellerise-backed data (Subscribe & Save, fees/COGS/
returns per ASIN, account-level payout lines) via the Sellerise MCP.

Sellerise tools return compact tables: {"columns": [...], "rows": [[...]], "entities":
{"products": {pid: [name, sku, asin, ...]}, "accounts": {aid: [name, shared]}}}.
Every call is scoped by accountSearch + marketplaces + an explicit date range, and
rows are filtered to the matched account (accountSearch is a fuzzy search).
"""

import calendar
import re
from datetime import date

from utils import sellerise_client as sr

MARKET_CODE = {"ATVPDKIKX0DER": "US", "A2EUQ1WTGCTBG2": "CA", "A1AM78C64UM0Y8": "MX",
               "A2Q3Y263D00KWC": "BR", "A1F83G8C2ARO7P": "GB", "A1PA6795UKMFR9": "DE",
               "A13V1IB3VIYZZH": "FR", "APJ6JRA9NG5V4": "IT", "A1RKKUPIHCS9HS": "ES",
               "A21TJRUUN4KGV": "IN", "A39IBJ37TRP1C6": "AU", "A1VC38T7YXB528": "JP",
               "A2NODRKZP88ZB9": "SE", "A1805IZSGTT6HS": "NL", "A1C3SOZRARQ6R3": "PL",
               "A2VIGQ35RCS4UG": "AE", "AMEN7PMS3EDWL": "BE", "A28R8C7NBKEWEA": "IE"}


def _norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def _table(parsed, block=None):
    """Rows of a {columns, rows} table as dicts; resolves `pid` to asin/sku/name and
    `aid` to the account name using the response's entities."""
    src = (parsed or {}).get(block) if block else parsed
    if not isinstance(src, dict):
        return []
    cols, rows = src.get("columns") or [], src.get("rows") or []
    ent = (parsed or {}).get("entities") or src.get("entities") or {}
    pcols = (ent.get("entityColumns") or {}).get("products") or ["name", "sku", "asin"]
    prods, accts = ent.get("products") or {}, ent.get("accounts") or {}
    out = []
    for r in rows:
        if not isinstance(r, list):
            continue
        d = dict(zip(cols, r))
        if d.get("pid") in prods:
            for k, v in zip(pcols, prods[d["pid"]]):
                d.setdefault(k, v)
        if d.get("aid") in accts:
            d["account"] = accts[d["aid"]][0]
        out.append(d)
    return out


def _mine(rows, account):
    """Keep rows belonging to `account` (rows without an account tag are kept)."""
    want = _norm(account)
    keep = [r for r in rows if not r.get("account") or _norm(r["account"]) == want]
    if keep or not want:
        return keep
    return [r for r in rows if not r.get("account")
            or want in _norm(r["account"]) or _norm(r["account"]) in want]


def _currency_totals(parsed, currency):
    for t in (parsed or {}).get("totalsByCurrency") or \
            ((parsed or {}).get("summary") or {}).get("totalsByCurrency") or []:
        if t.get("currency") == currency:
            return t.get("metrics") or t
    return {}


def _f(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def fetch_sellerise(account, marketplace_id, currency, year, month, progress=None):
    """Returns {"by_asin", "account", "sns", "sns_trend", "warnings"} or None when
    Sellerise isn't connected."""
    if not sr.is_connected():
        return None

    def note(m):
        if progress:
            progress(m)

    c = sr.SelleriseClient()
    start = date(year, month, 1)
    end = date(year, month, calendar.monthrange(year, month)[1])
    scope = {"accountSearch": account, "marketplaces": MARKET_CODE.get(marketplace_id, "US"),
             "start": start.isoformat(), "end": end.isoformat()}
    out = {"by_asin": {}, "account": {}, "sns": {}, "sns_trend": {}, "warnings": []}

    def call(name, **extra):
        try:
            return c.call_tool(name, {**scope, **extra})[1] or {}
        except sr.SelleriseError as e:
            out["warnings"].append(f"Sellerise {name}: {str(e)[:160]}")
            return {}

    # --- per-ASIN fees / COGS / refunds (paginated; summary rows can repeat) ---
    note("Loading fees, COGS & refunds (Sellerise)…")
    offset = 0
    for _ in range(40):
        # activeOnly=false: Sellerise otherwise drops products it marks inactive even
        # when they sold this month (their fees would fall back to the assumed rate).
        p = call("get_products", mode="top", metric="revenue", include="finance",
                 limit=100, offset=offset, activeOnly=False)
        summary = _mine(_table(p, "salesProfitSummaryByAsin"), account)
        for r in summary:
            asin = (r.get("asin") or "").upper()
            if asin and asin not in out["by_asin"]:
                out["by_asin"][asin] = {
                    "units": _f(r.get("units")), "fees": _f(r.get("fees")),
                    "fba": _f(r.get("fba")), "cog": _f(r.get("cog")),
                    "refunds": _f(r.get("refunds")), "refund_qty": _f(r.get("refundAmount")),
                    "promos": _f(r.get("promos"))}
        page = p.get("page") or {}
        more = (page.get("hasMore")
                or ((p.get("salesProfitSummaryByAsin") or {}).get("coverage") or {}).get("pageHasMore"))
        # Advance by what the server actually returned (it may cap `limit`).
        step = int(page.get("returned") or len((p.get("rows") or [])) or 0)
        if not more or step <= 0:
            break
        offset += step

    # --- account-level payout lines ---
    note("Loading settlement & reimbursements (Sellerise)…")
    m = _currency_totals(call("get_account_metrics", groupBy="none"), currency)
    reimb = _currency_totals(call("get_reimbursement_insights", mode="summary"), currency)
    payout = 0.0
    for r in _mine(_table(call("get_payout_insights", mode="summary")), account):
        if r.get("currency") == currency:
            payout += _f(r.get("totalPayout"))
    out["account"] = {"promos": _f(m.get("promos")), "storage": _f(m.get("storageFee")),
                      "refunds": _f(m.get("refunds")), "fees": _f(m.get("fees")),
                      "fba": _f(m.get("fba")), "cog": _f(m.get("cog")),
                      "not_all_cog": bool(m.get("notAllCog")),
                      "reimbursements": _f(reimb.get("cash")), "payout_deposits": payout}

    # --- Subscribe & Save per product + 6-month trend ---
    note("Loading Subscribe & Save (Sellerise)…")
    for r in _mine(_table(call("get_sns_insights", mode="products", limit=200)), account):
        asin = (r.get("asin") or "").upper()
        if asin:
            out["sns"][asin] = {"active": _f(r.get("activeSubs")), "new": _f(r.get("newBuyers")),
                                "units": _f(r.get("snsUnits")),
                                "revenue": _f(r.get("snsOrderSales"))}
    for k in range(6):
        mm, yy = month - k, year
        while mm <= 0:
            mm += 12
            yy -= 1
        s = date(yy, mm, 1)
        e = date(yy, mm, calendar.monthrange(yy, mm)[1])
        rows = _mine(_table(call("get_sns_insights", mode="summary", start=s.isoformat(),
                                 end=e.isoformat())), account)
        tot = {"active": 0.0, "new": 0.0, "units": 0.0, "revenue": 0.0}
        for r in rows:
            if r.get("currency") == currency:
                tot["active"] += _f(r.get("activeSubs"))
                tot["new"] += _f(r.get("newBuyers"))
                tot["units"] += _f(r.get("snsUnits"))
                tot["revenue"] += _f(r.get("snsOrderSales"))
        out["sns_trend"][(yy, mm)] = tot
    return out
