"""Data for the YoY Amazon Sales report: settlement-style monthly totals per marketplace.

Columns (same as the reference workbook's market sheets):
    fbm_sales, fba_sales, other_sales, promos, fbm_returns, fba_returns,
    referral_fees, fba_fees, advertising, storage_fees, other_costs

Sources, by age of the month:
  * last 2 years  -> SP-API Finances listTransactions (2024-06-19). One pass per month
                     for the whole seller account, split by each transaction's marketplace.
  * older         -> months already saved in the app (yoy_months table), or imported from a
                     Seller Central "Date Range Report" transaction CSV (upload_csv).
Amazon keeps finance transactions for 730 days and won't let the API request the Date
Range report, so older history has to come from saved months or a CSV.

Sign convention (matches the reference): sales and other income positive; promos and
returns negative; every cost column positive (an amount that reduces the payout).
"""

import calendar
import csv
import io
import json
import re
import time
from datetime import date, datetime, timedelta, timezone

import requests

FIELDS = ["fbm_sales", "fba_sales", "other_sales", "promos", "fbm_returns", "fba_returns",
          "referral_fees", "fba_fees", "advertising", "storage_fees", "other_costs"]

# Marketplace id -> (sheet label, short code, currency)
MARKETS = {
    "ATVPDKIKX0DER": ("USA", "US", "USD"), "A2EUQ1WTGCTBG2": ("Canada", "CA", "CAD"),
    "A1AM78C64UM0Y8": ("Mexico", "MX", "MXN"), "A2Q3Y263D00KWC": ("Brazil", "BR", "BRL"),
    "A1F83G8C2ARO7P": ("UK", "UK", "GBP"), "A1PA6795UKMFR9": ("Germany", "DE", "EUR"),
    "A13V1IB3VIYZZH": ("France", "FR", "EUR"), "APJ6JRA9NG5V4": ("Italy", "IT", "EUR"),
    "A1RKKUPIHCS9HS": ("Spain", "ES", "EUR"), "A1805IZSGTT6HS": ("Netherlands", "NL", "EUR"),
    "A2NODRKZP88ZB9": ("Sweden", "SE", "SEK"), "A1C3SOZRARQ6R3": ("Poland", "PL", "PLN"),
    "AMEN7PMS3EDWL": ("Belgium", "BE", "EUR"), "A33AVAJ2PDY3EV": ("Turkey", "TR", "TRY"),
    "A2VIGQ35RCS4UG": ("UAE", "AE", "AED"), "A21TJRUUN4KGV": ("India", "IN", "INR"),
    "A1VC38T7YXB528": ("Japan", "JP", "JPY"), "A39IBJ37TRP1C6": ("Australia", "AU", "AUD"),
    "A19VAU5U5O7RUS": ("Singapore", "SG", "SGD"), "A17E79C6D8DWNP": ("Saudi Arabia", "SA", "SAR"),
}
# Seller Central CSV "marketplace" column -> marketplace id
_DOMAIN = {"amazon.com": "ATVPDKIKX0DER", "amazon.ca": "A2EUQ1WTGCTBG2",
           "amazon.com.mx": "A1AM78C64UM0Y8", "amazon.com.br": "A2Q3Y263D00KWC",
           "amazon.co.uk": "A1F83G8C2ARO7P", "amazon.de": "A1PA6795UKMFR9",
           "amazon.fr": "A13V1IB3VIYZZH", "amazon.it": "APJ6JRA9NG5V4",
           "amazon.es": "A1RKKUPIHCS9HS", "amazon.nl": "A1805IZSGTT6HS",
           "amazon.se": "A2NODRKZP88ZB9", "amazon.pl": "A1C3SOZRARQ6R3",
           "amazon.com.be": "AMEN7PMS3EDWL", "amazon.com.tr": "A33AVAJ2PDY3EV",
           "amazon.ae": "A2VIGQ35RCS4UG", "amazon.in": "A21TJRUUN4KGV",
           "amazon.co.jp": "A1VC38T7YXB528", "amazon.com.au": "A39IBJ37TRP1C6",
           "amazon.sg": "A19VAU5U5O7RUS", "amazon.sa": "A17E79C6D8DWNP"}

API_DAYS = 728          # Finances API retention is 730 days; keep a small margin
_STORAGE = re.compile(r"storage|longterm|long.term|inbound|placement|removal|disposal|"
                      r"inventory|awd|liquidat|capacity|lowinventory|low-inventory", re.I)
# Date Range report: 'fba fees' = fulfilment fee + shipping/gift-wrap chargebacks
_FBA_FEE = re.compile(r"^fba|fulfil|fulfill|pick|pack|weighthandling|perunit|perorder|"
                      r"chargeback", re.I)
_REFERRAL = re.compile(r"commission|closingfee|referral|digitalservices|"
                       r"salestaxcollectionfee", re.I)
# Multi-Channel Fulfillment / non-Amazon channel ids that belong to a storefront
_ALIAS = {"A2ZV50J4W1RKNI": "ATVPDKIKX0DER", "A3H6HPSLHAK3XG": "A2EUQ1WTGCTBG2"}
_SKIP_TYPES = {"Transfer", "Disbursement", "FundTransfer", "ReserveDebit", "ReserveCredit",
               "FailedDisbursement", "PaymentsTransfer", "Tax", "DebtRecovery",
               "LoanServicing", "CapacityReservationBilling"}


# Bump when classification changes: months saved with an older version are re-read.
CLASSIFIER_VERSION = 5   # 4: local-time months; 5: per-SKU product totals
# Breakdown leaves that only move money (reserve held/released, payouts, debt repayment)
_MONEY_MOVE = re.compile(r"reserve|fundtransfer|disbursement|debtpayment|debtrecovery|"
                         r"failedtransfer|paymentstransfer", re.I)


def empty():
    return {f: 0.0 for f in FIELDS}


def _leaves_pl(breakdowns):
    """Leaves that affect profit: no tax, no money movement."""
    for path, v in _leaves(breakdowns):
        if path.split("/")[0].startswith("Tax") or _MONEY_MOVE.search(path):
            continue
        yield path, v


# ------------------------------------------------------- Finances API -------

def _leaves(breakdowns, path=""):
    for b in breakdowns or []:
        name = b.get("breakdownType") or ""
        p = f"{path}/{name}" if path else name
        if b.get("breakdowns"):
            yield from _leaves(b["breakdowns"], p)
        else:
            yield p, float((b.get("breakdownAmount") or {}).get("currencyAmount") or 0)


def _related(tx, name):
    for r in tx.get("relatedIdentifiers") or []:
        if r.get("relatedIdentifierName") == name:
            return r.get("relatedIdentifierValue")
    return None


def _network(tx, order_net):
    """'FBA' or 'FBM' for a transaction: item ProductContext, else the order seen
    shipping earlier, else None (caller decides)."""
    for it in tx.get("items") or []:
        for c in it.get("contexts") or []:
            n = (c.get("fulfillmentNetwork") or "").upper()
            if n in ("AFN", "MFN"):
                return "FBA" if n == "AFN" else "FBM"
    for c in tx.get("contexts") or []:
        n = (c.get("channel") or "").upper()
        if n in ("AFN", "MFN"):
            return "FBA" if n == "AFN" else "FBM"
    return order_net.get(_related(tx, "ORDER_ID"))


def classify(tx, acc, order_net, default_net="FBA"):
    """Add one Finances transaction into acc (dict of FIELDS)."""
    ttype = tx.get("transactionType") or ""
    if (ttype in _SKIP_TYPES or _related(tx, "DEFERRED_TRANSACTION_ID")
            or _MONEY_MOVE.search(tx.get("description") or "")):
        return          # money movement, or the release copy of a deferred sale
    total = float((tx.get("totalAmount") or {}).get("currencyAmount") or 0)
    desc = (tx.get("description") or "")
    net = _network(tx, order_net)
    if ttype == "Shipment" and net:
        oid = _related(tx, "ORDER_ID")
        if oid:
            order_net[oid] = net
    net = net or default_net

    if ttype == "ProductAdsPayment":
        acc["advertising"] += -total
        return
    if ttype in ("ServiceFee", "FBAInventoryFee") or ttype.endswith("Fee") and ttype not in (
            "Shipment", "Refund"):
        key = "storage_fees" if _STORAGE.search(desc + " " + ttype) else "other_costs"
        for path, v in _leaves_pl(tx.get("breakdowns")):
            if path.startswith("Tax"):
                continue
            k = "storage_fees" if _STORAGE.search(path) else key
            acc[k] += -v
        return
    if "Reimbursement" in ttype:
        # reimbursements and their clawbacks net into other income
        for path, v in _leaves_pl(tx.get("breakdowns")):
            if not path.startswith("Tax"):
                acc["other_sales"] += v
        return
    if ttype not in ("Shipment", "Refund"):
        # adjustments, chargebacks, guarantee claims, retrocharges ...
        for path, v in _leaves_pl(tx.get("breakdowns")):
            if path.split("/")[0] == "Tax":
                continue
            if v >= 0:
                acc["other_sales"] += v
            else:
                acc["other_costs"] += -v
        return

    for path, v in _leaves_pl(tx.get("breakdowns")):
        parts = path.split("/")
        top = parts[0]
        if top.startswith("Tax") or "Tax" in parts[:2]:
            continue
        leaf_names = "/".join(parts[1:])
        if top in ("Sales", "Refunded Sales"):
            if parts[1:2] == ["ProductCharges"]:
                if top == "Sales":
                    acc["fba_sales" if net == "FBA" else "fbm_sales"] += v
                else:
                    acc["fba_returns" if net == "FBA" else "fbm_returns"] += v
            else:                       # shipping, gift wrap, other credits
                acc["other_sales"] += v
        elif top in ("Expenses", "Refunded Expenses"):
            if parts[1:2] == ["PromoRebates"] or "Promo" in leaf_names.split("/")[0]:
                acc["promos"] += v
            elif _REFERRAL.search(leaf_names) or leaf_names == "AmazonFees":
                # bare AmazonFees on a refund = commission refunded less the refund fee
                acc["referral_fees"] += -v
            elif _FBA_FEE.search(leaf_names.replace("AmazonFees/", "")):
                acc["fba_fees"] += -v
            else:
                acc["other_costs"] += -v
        else:
            if v >= 0:
                acc["other_sales"] += v
            else:
                acc["other_costs"] += -v


# Seller Central reports each marketplace in its own time zone (all of North America in
# Pacific time). Months are cut at local midnight so totals line up with Seller Central.
MARKET_TZ = {
    "ATVPDKIKX0DER": "America/Los_Angeles", "A2EUQ1WTGCTBG2": "America/Los_Angeles",
    "A1AM78C64UM0Y8": "America/Los_Angeles", "A2Q3Y263D00KWC": "America/Sao_Paulo",
    "A1F83G8C2ARO7P": "Europe/London", "A1PA6795UKMFR9": "Europe/Berlin",
    "A13V1IB3VIYZZH": "Europe/Paris", "APJ6JRA9NG5V4": "Europe/Rome",
    "A1RKKUPIHCS9HS": "Europe/Madrid", "A1805IZSGTT6HS": "Europe/Amsterdam",
    "A2NODRKZP88ZB9": "Europe/Stockholm", "A1C3SOZRARQ6R3": "Europe/Warsaw",
    "AMEN7PMS3EDWL": "Europe/Brussels", "A33AVAJ2PDY3EV": "Europe/Istanbul",
    "A2VIGQ35RCS4UG": "Asia/Dubai", "A21TJRUUN4KGV": "Asia/Kolkata",
    "A1VC38T7YXB528": "Asia/Tokyo", "A39IBJ37TRP1C6": "Australia/Sydney",
    "A19VAU5U5O7RUS": "Asia/Singapore", "A17E79C6D8DWNP": "Asia/Riyadh",
}
_TZ_CACHE = {}


def _tz(mk):
    from zoneinfo import ZoneInfo
    name = MARKET_TZ.get(mk, "UTC")
    if name not in _TZ_CACHE:
        try:
            _TZ_CACHE[name] = ZoneInfo(name)
        except Exception:  # noqa: BLE001 — no tz database: fall back to UTC
            _TZ_CACHE[name] = timezone.utc
    return _TZ_CACHE[name]


def _local_month(tx, mk):
    d = tx.get("postedDate") or ""
    try:
        t = datetime.fromisoformat(d.replace("Z", "+00:00"))
    except ValueError:
        return None
    if t.tzinfo is None:
        t = t.replace(tzinfo=timezone.utc)
    t = t.astimezone(_tz(mk))
    return t.year, t.month


PRODUCT_FIELDS = ["units", "sales", "other", "promos", "return_units", "returns",
                  "referral", "fba"]


def _product_ctx(item):
    for c in item.get("contexts") or []:
        if c.get("contextType") == "ProductContext" and c.get("sku"):
            return c
    return None


def classify_items(tx, prods):
    """Per-SKU totals from a Shipment / Refund's item lines (they add up to the
    transaction). prods: {sku: {asin, title, units, sales, ...}}."""
    ttype = tx.get("transactionType")
    if ttype not in ("Shipment", "Refund") or _related(tx, "DEFERRED_TRANSACTION_ID"):
        return
    for it in tx.get("items") or []:
        ctx = _product_ctx(it)
        if not ctx:
            continue
        p = prods.setdefault(ctx["sku"], {"asin": ctx.get("asin") or "", "title": "",
                                          **{f: 0.0 for f in PRODUCT_FIELDS}})
        if not p["title"] and it.get("description"):
            p["title"] = it["description"][:200]
        if not p["asin"] and ctx.get("asin"):
            p["asin"] = ctx["asin"]
        qty = int(ctx.get("quantityShipped") or 0)
        p["units" if ttype == "Shipment" else "return_units"] += qty
        for path, v in _leaves_pl(it.get("breakdowns")):
            top = path.split("/")[0]
            sub = "/".join(path.split("/")[1:])
            if top == "ProductCharges":
                p["sales" if ttype == "Shipment" else "returns"] += v
            elif top == "PromoRebates":
                p["promos"] += v
            elif top == "AmazonFees":
                if _REFERRAL.search(sub) or not sub:
                    p["referral"] += -v
                elif _FBA_FEE.search(sub):
                    p["fba"] += -v
                else:
                    p["referral"] += -v
            else:                       # shipping / gift wrap credits
                p["other"] += v


def _month_bounds(y, m):
    start = datetime(y, m, 1, tzinfo=timezone.utc)
    end = datetime(y + (m == 12), (m % 12) + 1, 1, tzinfo=timezone.utc)
    return start, end


_PAD = timedelta(hours=14)      # widest local offset from UTC


class _Limiter:
    """Shared pacing for listTransactions (0.5 requests/second per seller account)."""

    def __init__(self, interval=2.1):
        import threading
        self.interval, self.lock, self.last = interval, threading.Lock(), 0.0

    def wait(self):
        with self.lock:
            now = time.monotonic()
            delay = self.last + self.interval - now
            if delay > 0:
                time.sleep(delay)
            self.last = time.monotonic()


def _fetch_window(client, a, b, limiter, sink, progress=None, label=""):
    params = {"postedAfter": a.strftime("%Y-%m-%dT%H:%M:%SZ"),
              "postedBefore": b.strftime("%Y-%m-%dT%H:%M:%SZ")}
    token = None
    while True:
        p = dict(params)
        if token:
            p["nextToken"] = token
        r = None
        for attempt in range(8):
            limiter.wait()
            try:
                r = requests.get(client.endpoint + "/finances/2024-06-19/transactions",
                                 headers=client._headers(), params=p, timeout=120)
            except requests.RequestException:
                time.sleep(3 + 3 * attempt)
                continue
            if r.status_code in (429, 500, 502, 503, 504):
                time.sleep(3 + 3 * attempt)
                continue
            break
        if r is None or r.status_code != 200:
            raise RuntimeError(f"Finances API {label}: "
                               f"{getattr(r, 'status_code', '?')} {getattr(r, 'text', '')[:300]}")
        pl = r.json().get("payload") or {}
        sink(pl.get("transactions") or [])
        token = pl.get("nextToken")
        if not token:
            return


def fetch_month(client, y, m, order_net, default_net="FBA", progress=None, workers=4):
    """All marketplaces for one month -> ({marketplace_id: totals}, {mkt: currency}, complete).
    The month is read as parallel date windows (Amazon serves ~500 rows per ~5 s page)."""
    import threading
    from concurrent.futures import ThreadPoolExecutor
    start, end = _month_bounds(y, m)
    cap = datetime.now(timezone.utc) - timedelta(minutes=3)
    complete = end + _PAD <= cap - timedelta(days=2)   # settled enough to keep
    # read a little either side of the UTC month, then keep only transactions whose
    # posted time falls in this month in their own marketplace's time zone
    start, end = start - _PAD, min(end + _PAD, cap)
    out, cur, later, prods = {}, {}, [], {}
    lock = threading.Lock()
    seen = [0]

    def sink(txs):
        with lock:
            for tx in txs:
                mk = ((tx.get("marketplaceDetails") or {}).get("marketplaceId")
                      or (tx.get("sellingPartnerMetadata") or {}).get("marketplaceId"))
                mk = _ALIAS.get(mk, mk)
                if not mk or mk not in MARKETS or _local_month(tx, mk) != (y, m):
                    continue
                cc = (tx.get("totalAmount") or {}).get("currencyCode")
                if cc:
                    cur.setdefault(mk, cc)
                classify_items(tx, prods.setdefault(mk, {}))
                if tx.get("transactionType") == "Refund" and not _network(tx, order_net):
                    later.append((mk, tx))         # wait until every shipment is known
                    continue
                classify(tx, out.setdefault(mk, empty()), order_net, default_net)
            seen[0] += len(txs)
            if progress:
                progress(f"{calendar.month_name[m]} {y}: {seen[0]:,} transactions read…")

    if end <= start:
        return out, cur, complete, prods
    n = max(1, min(workers * 2, (end - start).days or 1))
    step = (end - start) / n
    windows = [(start + step * i, start + step * (i + 1) if i < n - 1 else end) for i in range(n)]
    limiter = _Limiter()
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [ex.submit(_fetch_window, client, a, b, limiter, sink, progress,
                          f"{y}-{m:02d}") for a, b in windows]
        for f in futs:
            f.result()
    for mk, tx in later:
        classify(tx, out.setdefault(mk, empty()), order_net, default_net)
    return out, cur, complete, prods


def sync_api(account_id, client, months_back=24, progress=None, refresh_recent=2):
    """Fill yoy_months from the Finances API for the last `months_back` months.
    Complete months already stored are skipped; the newest `refresh_recent` are re-read."""
    import db
    have = db.yoy_get(account_id)
    today = date.today()
    oldest = today - timedelta(days=API_DAYS)
    months = []
    y, m = today.year, today.month
    for _ in range(months_back + 1):
        if date(y, m, calendar.monthrange(y, m)[1]) < oldest:
            break
        months.append((y, m))
        y, m = (y - 1, 12) if m == 1 else (y, m - 1)
    months.reverse()                               # oldest first: builds the order map
    recent = set(months[-refresh_recent:])
    order_net = {}
    done_keys = {(k[1], k[2]) for k, v in have.items() if v["complete"] and v["source"] == "api"
                 and v["data"].get("_v") == CLASSIFIER_VERSION}
    for (y, m) in months:
        if (y, m) in done_keys and (y, m) not in recent:
            continue
        if progress:
            progress(f"Reading Amazon finances for {calendar.month_name[m]} {y}…")
        if date(y, m, 1) < oldest:                  # partial month at the 2-year edge
            continue
        totals, cur, complete, prods = fetch_month(client, y, m, order_net, progress=progress)
        for mk, data in totals.items():
            data["_v"] = CLASSIFIER_VERSION
            db.yoy_put(account_id, mk, y, m, data, cur.get(mk) or MARKETS[mk][2], "api", complete)
        for mk, pdata in prods.items():
            db.yoy_products_put(account_id, mk, y, m, pdata, "api")


# ----------------------------------------------------- Seller Central CSV ---

def _num(s):
    s = (s or "").strip().replace(",", "").replace(" ", "")
    if not s or s in ("-", "--"):
        return 0.0
    neg = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        v = float(s)
    except ValueError:
        return 0.0
    return -v if neg else v


_MONTHS = {m.lower(): i for i, m in enumerate(calendar.month_abbr) if m}
_MONTHS.update({m.lower(): i for i, m in enumerate(calendar.month_name) if m})


def _csv_date(s):
    """'Jan 1, 2024 12:15:30 AM PST' / '1 Jan 2024 00:15:30 UTC' / '2024-01-01...' -> (y, m)."""
    s = (s or "").strip()
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.match(r"([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{4})", s)
    if m and m.group(1).lower() in _MONTHS:
        return int(m.group(3)), _MONTHS[m.group(1).lower()]
    m = re.match(r"(\d{1,2})[ .]([A-Za-z]{3,9})\.? (\d{4})", s)
    if m and m.group(2).lower() in _MONTHS:
        return int(m.group(3)), _MONTHS[m.group(2).lower()]
    m = re.match(r"(\d{1,2})[/.](\d{1,2})[/.](\d{4})", s)
    if m:
        return int(m.group(3)), int(m.group(2)) if int(m.group(1)) > 12 else int(m.group(1))
    return None


def _col(header, *names):
    for i, h in enumerate(header):
        hl = h.strip().lower()
        if any(hl == n or hl.startswith(n) for n in names):
            return i
    return None


def parse_csv(text, default_marketplace=None):
    """Seller Central Payments > Reports Repository > Date Range Report (Transaction)
    CSV -> {(marketplace_id, year, month): totals}. Preamble lines are skipped."""
    rows = list(csv.reader(io.StringIO(text.lstrip("﻿"))))
    hi = next((i for i, r in enumerate(rows) if r and r[0].strip().lower().startswith("date")
               and any("type" == c.strip().lower() for c in r)), None)
    if hi is None:
        raise ValueError("This doesn't look like a Date Range transaction report "
                         "(no 'date/time ... type' header row).")
    h = [c.strip().lower() for c in rows[hi]]
    ix = {k: _col(h, *v) for k, v in {
        "date": ("date/time", "date"), "type": ("type",), "desc": ("description",),
        "market": ("marketplace",), "ful": ("fulfillment", "fulfilment"),
        "product": ("product sales",), "ship": ("shipping credits", "postage credits"),
        "gift": ("gift wrap credits", "giftwrap credits"), "promo": ("promotional rebates",),
        "selling": ("selling fees",), "fba": ("fba fees",),
        "other_fee": ("other transaction fees",), "other": ("other",), "total": ("total",),
    }.items()}
    # 'promotional rebates' must not match its tax column; 'other' must be exact
    ix["other"] = next((i for i, c in enumerate(h) if c == "other"), None)
    ix["promo"] = next((i for i, c in enumerate(h) if c == "promotional rebates"), ix["promo"])
    out, prods = {}, {}
    ix["sku"] = _col(h, "sku")
    ix["qty"] = _col(h, "quantity")
    for r in rows[hi + 1:]:
        if not r or len(r) < len(h) // 2:
            continue
        g = lambda k: r[ix[k]] if ix.get(k) is not None and ix[k] < len(r) else ""
        ym = _csv_date(g("date"))
        if not ym:
            continue
        dom = (g("market") or "").strip().lower()
        mk = _DOMAIN.get(dom) or default_marketplace
        if not mk:
            continue
        acc = out.setdefault((mk, ym[0], ym[1]), empty())
        typ = (g("type") or "").strip().lower()
        desc = (g("desc") or "").strip().lower()
        fba = (g("ful") or "").strip().lower() in ("amazon", "amazon fulfillment", "afn")
        product, ship, gift = _num(g("product")), _num(g("ship")), _num(g("gift"))
        promo, selling, fbafee = _num(g("promo")), _num(g("selling")), _num(g("fba"))
        ofee, other, total = _num(g("other_fee")), _num(g("other")), _num(g("total"))
        if typ in ("transfer", "debt payment", "debt recovery") or "reserve" in typ \
                or "reserve" in desc:
            continue                    # money moving to the bank, not sales or costs
        if typ in ("order", "refund") and (g("sku") or "").strip():
            p = prods.setdefault((mk, ym[0], ym[1]), {}).setdefault(
                g("sku").strip(), {"asin": "", "title": (g("desc") or "")[:200],
                                   **{f: 0.0 for f in PRODUCT_FIELDS}})
            q = abs(_num(g("qty")))
            if typ == "order":
                p["units"] += q
                p["sales"] += product
            else:
                p["return_units"] += q
                p["returns"] += product
            p["other"] += ship + gift
            p["promos"] += promo
            p["referral"] += -selling
            p["fba"] += -fbafee
        if typ == "order":
            acc["fba_sales" if fba else "fbm_sales"] += product
        elif typ == "refund":
            acc["fba_returns" if fba else "fbm_returns"] += product
        elif "advertis" in desc or "advertis" in typ:
            acc["advertising"] += -total
            continue
        elif typ in ("fba inventory fee", "service fee", "fba customer return fee") or "storage" in desc:
            key = "storage_fees" if (_STORAGE.search(desc) or typ == "fba inventory fee") \
                else "other_costs"
            acc[key] += -total
            continue
        else:
            # adjustments, reimbursements, chargebacks, guarantee claims ...
            if total >= 0:
                acc["other_sales"] += total
            else:
                acc["other_costs"] += -total
            continue
        acc["other_sales"] += ship + gift + other
        acc["promos"] += promo
        acc["referral_fees"] += -selling
        acc["fba_fees"] += -fbafee
        acc["other_costs"] += -ofee
    parse_csv.products = prods          # per-SKU totals of the last parse
    return out


def import_csv(account_id, text, default_marketplace=None):
    """Store a Date Range CSV's months (never overwrites API months, which are exact).
    Returns [(marketplace_id, year, month)] imported."""
    import db
    have = db.yoy_get(account_id)
    done = []
    totals = parse_csv(text, default_marketplace)
    prods = getattr(parse_csv, "products", {})
    for (mk, y, m), data in sorted(totals.items()):
        cur = have.get((mk, y, m))
        if cur and cur["source"] == "api":
            continue
        db.yoy_put(account_id, mk, y, m, data, MARKETS.get(mk, ("", "", ""))[2], "csv", True)
        if prods.get((mk, y, m)):
            db.yoy_products_put(account_id, mk, y, m, prods[(mk, y, m)], "csv")
        done.append((mk, y, m))
    return done


# ------------------------------------------------------ AdLabs ad spend ------
# Ad spend / ad sales per ASIN per month from AdLabs (entity "product": Sponsored
# Products, Display and Brands, with each SB ad's spend split across its ASINs). This is
# the campaign-attributed spend, so it can differ from Amazon's monthly ad invoice.

_CC_ALIAS = {"UK": ("UK", "GB"), "GB": ("UK", "GB")}


def _nm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def match_ad_profiles(account_name, market_ids, saved=None):
    """{marketplace_id: {team_id, slug, name, country}} — saved choice wins, else the
    AdLabs profile whose name matches the seller account and whose country matches."""
    from utils import campaign_adlabs as ca
    out = dict(saved or {})
    need = [m for m in market_ids if m not in out]
    if not need:
        return out
    try:
        profiles = ca.list_profiles()
    except Exception:  # noqa: BLE001 — AdLabs down: no ad data this run
        return out
    an = _nm(account_name)
    for mk in need:
        code = MARKETS.get(mk, ("", "", ""))[1]
        codes = _CC_ALIAS.get(code, (code,))
        cands = [p for p in profiles if (p.get("country") or "").upper() in codes]
        best = None
        for p in cands:
            pn = _nm(p.get("name"))
            score = 3 if pn == an else 2 if (an and (an in pn or pn in an)) else 0
            if score and (best is None or score > best[0]):
                best = (score, p)
        if best:
            p = best[1]
            out[mk] = {"team_id": p.get("team_id"), "slug": p.get("slug"),
                       "name": p.get("name"), "country": p.get("country")}
    return out


def sync_ads(account_id, account_name, market_ids, progress=None, months_back=24,
             refresh_recent=2):
    """Fill yoy_ads for each marketplace that has an AdLabs profile. Returns the profiles."""
    import db
    from utils import campaign_adlabs as ca
    from utils.adlabs_client import AdLabsClient
    inputs = get_inputs(account_id)
    profiles = match_ad_profiles(account_name, market_ids, inputs.get("ad_profiles"))
    if not profiles:
        return profiles
    have = db.yoy_ads_get(account_id)
    client = AdLabsClient()
    today = date.today()
    months, y, m = [], today.year, today.month
    for _ in range(months_back):
        months.append((y, m))
        y, m = (y - 1, 12) if m == 1 else (y, m - 1)
    recent = set(months[:refresh_recent])
    for mk, prof in profiles.items():
        if not prof.get("slug"):
            continue
        try:
            pid = ca.resolve_profile_id(prof["slug"])
        except Exception:  # noqa: BLE001
            continue
        for (yy, mm) in sorted(months):
            row = have.get((mk, yy, mm))
            if row and row["complete"] and (yy, mm) not in recent:
                continue
            if progress:
                progress(f"Ad spend per product: {MARKETS[mk][0]} "
                         f"{calendar.month_abbr[mm]} {yy}…")
            last = calendar.monthrange(yy, mm)[1]
            end = min(date(yy, mm, last), today - timedelta(days=1))
            if end < date(yy, mm, 1):
                continue
            f = json.dumps([{"key": "DATE", "conditions": [
                {"operator": ">=", "values": [date(yy, mm, 1).isoformat()]},
                {"operator": "<=", "values": [end.isoformat()]}], "logical_operator": "AND"}])
            try:
                text = client.get_entity_data("product", team_id=int(prof["team_id"]),
                                              profile_id=pid, filters=f)
                ref = client.first_reference(text)
                rows = client.download_rows(ref) if ref else []
            except Exception:  # noqa: BLE001 — skip a month, keep going
                continue
            data = {}
            for r in rows:
                asin = (r.get("asin") or "").upper()
                sp, sa = float(r.get("spend") or 0), float(r.get("sales") or 0)
                if asin and (sp or sa):
                    d = data.setdefault(asin, {"spend": 0.0, "sales": 0.0})
                    d["spend"] += sp
                    d["sales"] += sa
            complete = date(yy, mm, last) < today - timedelta(days=3)
            db.yoy_ads_put(account_id, mk, yy, mm, data, complete)
    return profiles


# ------------------------------------------------- saved report inputs ------
# Budget, COGS % and FX are kept per account in the app, so every new download of the
# report carries them (the workbook is rebuilt from scratch each time).
#   {"budget": {"2026": {"monthly": [12 x number|None], "markets": {mkt_id: number}}},
#    "cogs_pct": {mkt_id: 84}, "fx": {"CAD": 0.7312}}

def get_inputs(account_id):
    import db
    v = db.get_setting(f"yoy:{account_id}", "inputs", None) or {}
    v.setdefault("budget", {})
    v.setdefault("cogs_pct", {})
    v.setdefault("fx", {})
    v.setdefault("unit_costs", {})
    v.setdefault("ad_profiles", {})
    return v


def parse_unit_costs(text, default_marketplace=None):
    """CSV 'sku,unit_cost[,marketplace]' (header optional) -> {mkt_id: {sku: cost}}."""
    rows = [r for r in csv.reader(io.StringIO(text.lstrip("\ufeff"))) if r and any(c.strip() for c in r)]
    out = {}
    by_code = {v[1].lower(): k for k, v in MARKETS.items()}
    by_code.update({v[0].lower(): k for k, v in MARKETS.items()})
    by_code.update({k.lower(): k for k in MARKETS})
    by_code.update({d: k for d, k in _DOMAIN.items()})
    for r in rows:
        if len(r) < 2:
            continue
        sku, cost = r[0].strip(), _clean_num(r[1])
        if not sku or cost is None:
            continue                         # header row or blank cost
        mk = by_code.get(r[2].strip().lower()) if len(r) > 2 and r[2].strip() else default_marketplace
        if mk:
            out.setdefault(mk, {})[sku] = cost
    return out


def _clean_num(v):
    if v in (None, ""):
        return None
    try:
        return round(float(str(v).replace(",", "").strip()), 4)
    except ValueError:
        return None


def save_inputs(account_id, year=None, monthly=None, markets=None, cogs_pct=None, fx=None,
                unit_costs=None, ad_profiles=None):
    """Merge new values into the saved inputs. None leaves a part unchanged; an empty
    value inside a part clears that entry."""
    import db
    cur = get_inputs(account_id)
    if year is not None and (monthly is not None or markets is not None):
        b = cur["budget"].setdefault(str(int(year)), {})
        if monthly is not None:
            vals = [_clean_num(x) for x in list(monthly)[:12]]
            b["monthly"] = vals + [None] * (12 - len(vals))
        if markets is not None:
            b["markets"] = {k: _clean_num(v) for k, v in markets.items()
                            if _clean_num(v) is not None}
    if cogs_pct is not None:
        cur["cogs_pct"] = {k: _clean_num(v) for k, v in cogs_pct.items()
                           if _clean_num(v) is not None and 0 <= _clean_num(v) <= 100}
    if fx is not None:
        cur["fx"] = {k.upper(): _clean_num(v) for k, v in fx.items()
                     if _clean_num(v) not in (None, 0)}
    if ad_profiles is not None:             # {mkt_id: {team_id, slug, name} or None}
        ap = cur.setdefault("ad_profiles", {})
        for mk, prof in ad_profiles.items():
            if prof and prof.get("slug"):
                ap[mk] = {k: prof.get(k) for k in ("team_id", "slug", "name", "country")}
            else:
                ap.pop(mk, None)
    if unit_costs is not None:              # {mkt_id: {sku: cost}}; merged per marketplace
        uc = cur.setdefault("unit_costs", {})
        for mk, costs in unit_costs.items():
            m = uc.setdefault(mk, {})
            for sku, v in (costs or {}).items():
                n = _clean_num(v)
                if n is None or n < 0:
                    m.pop(sku, None)
                else:
                    m[sku] = n
        cur["unit_costs"] = {k: v for k, v in uc.items() if v}
    db.set_setting(f"yoy:{account_id}", "inputs", cur)
    return cur


def inputs_from_workbook(path):
    """Read budget / COGS % / FX typed into a previously downloaded report."""
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=False)
    if "Amazon Total YoY" not in wb.sheetnames:
        raise ValueError("Not a YoY report (no 'Amazon Total YoY' sheet).")
    t = wb["Amazon Total YoY"]
    m = re.search(r"(\d{4})", str(t["C23"].value or ""))
    year = int(m.group(1)) if m else None
    num = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
    monthly = [num(t[f"C{r}"].value) for r in range(6, 18)]
    by_code = {v[1]: k for k, v in MARKETS.items()}
    by_code["USA"] = "ATVPDKIKX0DER"
    markets = {}
    for r in range(24, 30):
        code = str(t[f"C{r}"].value or "").strip().upper()
        if code in by_code and num(t[f"D{r}"].value) is not None:
            markets[by_code[code]] = num(t[f"D{r}"].value)
    fx = {}
    for col in "CDE":
        lab = str(t[f"{col}2"].value or "")
        mm = re.match(r"\s*([A-Z]{3})\s*->", lab)
        if mm and num(t[f"{col}3"].value):
            fx[mm.group(1)] = num(t[f"{col}3"].value)
    by_label = {f"Amazon {v[0]}": k for k, v in MARKETS.items()}
    cogs = {}
    for ws in wb.worksheets:
        mk = by_label.get(ws.title)
        mm = re.search(r"\((\d+(?:\.\d+)?)\s*%\)", str(ws["P4"].value or "")) if mk else None
        if mm:
            cogs[mk] = float(mm.group(1))
    unit_costs = {}
    by_prod = {f"Products {v[0]}": k for k, v in MARKETS.items()}
    for ws in wb.worksheets:
        mk = by_prod.get(ws.title)
        if not mk:
            continue
        for r in range(5, ws.max_row + 1):
            sku = ws[f"B{r}"].value
            if sku in (None, "Total"):
                break
            hdr = {str(ws.cell(4, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
            cost = num(ws.cell(r, hdr.get("Unit Cost", 13)).value)
            if cost is not None:
                unit_costs.setdefault(mk, {})[str(sku)] = cost
    return {"year": year, "monthly": monthly, "markets": markets, "fx": fx, "cogs_pct": cogs,
            "unit_costs": unit_costs}


# ------------------------------------------------------------- assemble ---

def assemble(account_id, account_name, year, home_marketplace=None, progress=None,
             client=None, years=10):
    """-> {meta, markets: [{id, label, code, currency, years: {y: {m: totals}}}]}"""
    import db
    if client is not None:
        sync_api(account_id, client, progress=progress)
        try:
            mks = sorted({mk for (mk, _y, _m) in db.yoy_get(account_id)} & set(MARKETS))
            sync_ads(account_id, account_name, mks, progress=progress)
        except Exception:  # noqa: BLE001 — ad spend per product is optional
            pass
    have = db.yoy_get(account_id)
    first_year = year - years + 1
    by_mkt = {}
    for (mk, y, m), row in have.items():
        if first_year <= y <= year and mk in MARKETS:
            by_mkt.setdefault(mk, {}).setdefault(y, {})[m] = row["data"]
    order = list(MARKETS)
    mkts = sorted(by_mkt, key=lambda k: (k != home_marketplace, order.index(k)))
    markets = [{"id": mk, "label": MARKETS[mk][0], "code": MARKETS[mk][1],
                "currency": MARKETS[mk][2], "years": by_mkt[mk]} for mk in mkts
               if any(any(abs(v) > 0.005 for v in mo.values())
                      for yr in by_mkt[mk].values() for mo in yr.values())]
    base = MARKETS.get(home_marketplace, ("", "", markets[0]["currency"] if markets else "USD"))[2]
    prods = {}
    for (mk, y, m), row in db.yoy_products_get(account_id).items():
        if y in (year, year - 1):
            prods.setdefault(mk, {}).setdefault(y, {})[m] = row["data"]
    ads = {}
    for (mk, y, m), row in db.yoy_ads_get(account_id).items():
        if y in (year, year - 1):
            ads.setdefault(mk, {}).setdefault(y, {})[m] = row["data"]
    for mkd in markets:
        mkd["products"] = prods.get(mkd["id"], {})       # {year: {month: {sku: {...}}}}
        mkd["ads"] = ads.get(mkd["id"], {})              # {year: {month: {asin: {spend, sales}}}}
    return {"inputs": get_inputs(account_id),
            "meta": {"client": account_name, "year": year, "base_currency": base,
                     "generated": f"{date.today().day} {date.today():%b %Y}"},
            "markets": markets}
