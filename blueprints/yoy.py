"""YoY Sales workspace: the multi-year Amazon sales & P&L workbook, one sheet per marketplace.

  /yoy                       -> page (seller account + year)
  /yoy/coverage?account_id=  -> months stored per marketplace/year
  /yoy/import  (POST, file)  -> Seller Central Date Range transaction CSV(s) for older years
  /yoy/generate (POST)       -> job: sync last 2 years from the Finances API, build xlsx
  /yoy/generate/<job>[/data] -> poll / result; download via the shared /download route
"""

import os
import re
from datetime import date

from flask import Blueprint, jsonify, render_template, request

from config import cfg
from utils import jobs
from utils.jsonutil import convert_numpy

bp = Blueprint("yoy", __name__, url_prefix="/yoy")


def _account(account_id):
    import db
    a = db.get_account(account_id) if account_id else None
    return a if a and a.get("kind") == "spapi" else None


def _filename(name, year):
    name = re.sub(r'[<>:"/\\|?*]', "", name or "").strip() or "Account"
    return f"{name} - YoY Amazon Sales - {year}.xlsx"


@bp.route("")
def page():
    return render_template("yoy.html", this_year=date.today().year)


def _summary_for(acct, year, market=None):
    """Saved data only (no Amazon calls) -> yoy_summary.compute(...)"""
    from utils.yoy_data import assemble
    from utils import yoy_summary as S
    data = assemble(acct["id"], acct.get("name") or "Account", year,
                    home_marketplace=acct.get("marketplace_id"))
    all_markets = [{"id": m["id"], "label": m["label"]} for m in data["markets"]]
    if market:
        data["markets"] = [m for m in data["markets"] if m["id"] == market]
    out = S.compute(data, S.fx_for(data))
    out["all_markets"] = all_markets
    out["market"] = market or ""
    return out


@bp.route("/view")
def view():
    return render_template("yoy_view.html", this_year=date.today().year)


@bp.route("/summary")
def summary():
    acct = _account(request.args.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    try:
        year = int(request.args.get("year") or date.today().year)
    except ValueError:
        return jsonify({"success": False, "error": "Year must be a number."}), 400
    out = _summary_for(acct, year, request.args.get("market") or None)
    return jsonify(convert_numpy({"success": True, **out}))


@bp.route("/pdf")
def pdf():
    """Client PDF summary from saved data (no Amazon calls)."""
    from utils.yoy_pdf import build_pdf
    acct = _account(request.args.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    try:
        year = int(request.args.get("year") or date.today().year)
    except ValueError:
        return jsonify({"success": False, "error": "Year must be a number."}), 400
    summ = _summary_for(acct, year, request.args.get("market") or None)
    os.makedirs(cfg.OUTPUT_FOLDER, exist_ok=True)
    name = _filename(acct.get("name"), year).replace(".xlsx", " - Summary.pdf")
    build_pdf(summ, os.path.join(cfg.OUTPUT_FOLDER, name))
    return jsonify({"success": True, "filename": name})


@bp.route("/coverage")
def coverage():
    import db
    from utils.yoy_data import MARKETS
    acct = _account(request.args.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    cov = {}
    for (mk, y, m), row in db.yoy_get(acct["id"]).items():
        label = MARKETS.get(mk, (mk,))[0]
        cov.setdefault(label, {}).setdefault(str(y), {"api": 0, "csv": 0})[row["source"]] += 1
    return jsonify({"success": True, "coverage": cov})


def _known_markets(acct):
    """Marketplaces saved for the account (home first) -> [{id, label, currency}]."""
    import db
    from utils.yoy_data import MARKETS
    ids = sorted({mk for (mk, _y, _m) in db.yoy_get(acct["id"])} & set(MARKETS),
                 key=lambda k: (k != acct.get("marketplace_id"), list(MARKETS).index(k)))
    return [{"id": k, "label": MARKETS[k][0], "currency": MARKETS[k][2]} for k in ids]


@bp.route("/inputs")
def get_inputs():
    """Saved budget / COGS % / FX for an account, plus what the form needs."""
    from utils.yoy_data import get_inputs as load, MARKETS
    acct = _account(request.args.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    markets = _known_markets(acct)
    base = MARKETS.get(acct.get("marketplace_id"), ("", "", markets[0]["currency"] if markets
                                                    else "USD"))[2]
    foreign = sorted({m["currency"] for m in markets if m["currency"] != base})
    return jsonify({"success": True, "inputs": load(acct["id"]), "markets": markets,
                    "base_currency": base, "foreign_currencies": foreign})


@bp.route("/inputs", methods=["POST"])
def save_inputs():
    from utils.yoy_data import save_inputs as save
    body = request.get_json(silent=True) or {}
    acct = _account(body.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    try:
        year = int(body.get("year"))
    except (TypeError, ValueError):
        return jsonify({"success": False, "error": "Year must be a number."}), 400
    saved = save(acct["id"], year=year, monthly=body.get("monthly"),
                 markets=body.get("markets"), cogs_pct=body.get("cogs_pct"), fx=body.get("fx"))
    return jsonify({"success": True, "inputs": saved})


@bp.route("/inputs/from-report", methods=["POST"])
def inputs_from_report():
    """Pull budget / COGS % / FX back out of a downloaded report the user edited."""
    import tempfile
    from utils.yoy_data import inputs_from_workbook, save_inputs as save
    acct = _account(request.form.get("account_id"))
    f = request.files.get("file")
    if not acct or not f:
        return jsonify({"success": False, "error": "Pick an account and a report file."}), 400
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        f.save(tmp.name)
        path = tmp.name
    try:
        got = inputs_from_workbook(path)
    except Exception as e:  # noqa: BLE001 — bad / foreign file
        return jsonify({"success": False, "error": f"Couldn't read that file: {e}"}), 400
    finally:
        try:
            os.remove(path)
        except OSError:
            pass
    year = got["year"] or int(request.form.get("year") or date.today().year)
    has_budget = any(v is not None for v in got["monthly"]) or got["markets"]
    saved = save(acct["id"], year=year if has_budget else None,
                 monthly=got["monthly"] if has_budget else None,
                 markets=got["markets"] if has_budget else None,
                 cogs_pct=got["cogs_pct"] or None, fx=got["fx"] or None,
                 unit_costs=got.get("unit_costs") or None)
    return jsonify({"success": True, "year": year, "inputs": saved,
                    "found": {"monthly": sum(v is not None for v in got["monthly"]),
                              "markets": len(got["markets"]), "cogs": len(got["cogs_pct"]),
                              "fx": len(got["fx"]),
                              "unit_costs": sum(len(v) for v in
                                                (got.get("unit_costs") or {}).values())}})


@bp.route("/products")
def products():
    """SKUs seen per marketplace (last 2 years) with their saved unit cost."""
    import db
    from utils.yoy_data import get_inputs as load, MARKETS
    acct = _account(request.args.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    costs = load(acct["id"]).get("unit_costs") or {}
    seen = {}
    for (mk, _y, _m), row in db.yoy_products_get(acct["id"]).items():
        for sku, p in row["data"].items():
            o = seen.setdefault(mk, {}).setdefault(sku, {"sku": sku, "title": "", "units": 0,
                                                         "sales": 0.0})
            o["title"] = o["title"] or (p.get("title") or "")[:90]
            o["units"] += int(p.get("units", 0))
            o["sales"] += float(p.get("sales", 0))
    out = []
    for mk, skus in seen.items():
        if mk not in MARKETS:
            continue
        rows = sorted(skus.values(), key=lambda r: -r["sales"])
        for r in rows:
            r["unit_cost"] = (costs.get(mk) or {}).get(r["sku"])
            r["sales"] = round(r["sales"], 2)
        out.append({"id": mk, "label": MARKETS[mk][0], "currency": MARKETS[mk][2],
                    "skus": rows})
    return jsonify({"success": True, "markets": out})


@bp.route("/unit-costs", methods=["POST"])
def unit_costs():
    """JSON {account_id, unit_costs: {mkt: {sku: cost}}} or multipart CSV upload
    (sku,unit_cost[,marketplace]) with account_id + marketplace_id."""
    from utils.yoy_data import save_inputs as save, parse_unit_costs
    if request.files.get("file"):
        acct = _account(request.form.get("account_id"))
        if not acct:
            return jsonify({"success": False, "error": "Pick a seller account."}), 400
        raw = request.files["file"].read()
        text = raw.decode("utf-8-sig", errors="replace")
        costs = parse_unit_costs(text, request.form.get("marketplace_id")
                                 or acct.get("marketplace_id"))
    else:
        body = request.get_json(silent=True) or {}
        acct = _account(body.get("account_id"))
        if not acct:
            return jsonify({"success": False, "error": "Pick a seller account."}), 400
        costs = body.get("unit_costs") or {}
    saved = save(acct["id"], unit_costs=costs)
    return jsonify({"success": True, "saved": sum(len(v) for v in costs.values()),
                    "inputs": saved})


@bp.route("/import", methods=["POST"])
def import_csv():
    from utils.yoy_data import import_csv as do_import, MARKETS
    acct = _account(request.form.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    files = request.files.getlist("files")
    if not files:
        return jsonify({"success": False, "error": "Choose one or more CSV files."}), 400
    done, errors = [], []
    for f in files:
        raw = f.read()
        text = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        try:
            done += do_import(acct["id"], text or "", acct.get("marketplace_id"))
        except ValueError as e:
            errors.append(f"{f.filename}: {e}")
    months = sorted({f"{MARKETS.get(mk, (mk,))[0]} {y}-{m:02d}" for mk, y, m in done})
    return jsonify({"success": True, "imported": len(done), "months": months, "errors": errors})


@bp.route("/generate", methods=["POST"])
def generate():
    body = request.get_json(silent=True) or {}
    acct = _account(body.get("account_id"))
    if not acct:
        return jsonify({"success": False, "error": "Pick a seller account."}), 400
    try:
        year = int(body.get("year") or date.today().year)
    except ValueError:
        return jsonify({"success": False, "error": "Year must be a number."}), 400
    if not (2010 <= year <= date.today().year):
        return jsonify({"success": False, "error": "Pick a year up to this one."}), 400
    skip_sync = bool(body.get("skip_sync"))

    def work(progress):
        import db
        from utils import spapi_client
        from utils.yoy_data import assemble
        from utils.yoy_builder import build_yoy_report

        client = None
        if not skip_sync:
            progress("Connecting to Amazon…")
            rt = db.get_account_refresh_token(acct["id"])
            endpoint, mkt, _r, _n, _s = spapi_client.resolve_endpoint_and_marketplace(
                rt, cfg.SPAPI_REGION)
            client = spapi_client.SpApiClient(rt, endpoint=endpoint, marketplace_id=mkt)
        data = assemble(acct["id"], acct.get("name") or "Account", year,
                        home_marketplace=acct.get("marketplace_id"), progress=progress,
                        client=client)
        progress("Building the workbook…")
        filename = _filename(acct.get("name"), year)
        os.makedirs(cfg.OUTPUT_FOLDER, exist_ok=True)
        build_yoy_report(data, os.path.join(cfg.OUTPUT_FOLDER, filename))
        pdf_name = None
        try:
            from utils import yoy_summary as S
            from utils.yoy_pdf import build_pdf
            progress("Building the client PDF…")
            pdf_name = filename.replace(".xlsx", " - Summary.pdf")
            build_pdf(S.compute(data, S.fx_for(data)), os.path.join(cfg.OUTPUT_FOLDER, pdf_name))
        except Exception:  # noqa: BLE001 — the Excel is the main deliverable
            pdf_name = None
        summary = []
        for mk in data["markets"]:
            yrs = sorted(mk["years"])
            months = sum(len(v) for v in mk["years"].values())
            sales = sum(d.get("fba_sales", 0) + d.get("fbm_sales", 0)
                        for d in (mk["years"].get(year) or {}).values())
            summary.append({"market": mk["label"], "currency": mk["currency"],
                            "first_year": yrs[0] if yrs else None, "months": months,
                            "sales_this_year": round(sales, 2)})
        warnings = []
        if not data["markets"]:
            warnings.append("No finance data found for this account.")
        oldest = min((m["first_year"] for m in summary if m["first_year"]), default=year)
        if oldest > year - 9:
            warnings.append(f"Years before {oldest} are empty: Amazon's API only keeps 2 years "
                            "of finance data. Upload Seller Central Date Range CSVs to fill them.")
        return {"filename": filename, "pdf": pdf_name, "markets": summary, "warnings": warnings,
                "base_currency": data["meta"]["base_currency"]}

    return jsonify({"success": True, "job_id": jobs.start(work)})


@bp.route("/generate/<job_id>")
def generate_status(job_id):
    s = jobs.public_status(job_id)
    if not s:
        return jsonify({"success": False, "error": "Unknown job"}), 404
    return jsonify({"success": True, **s})


@bp.route("/generate/<job_id>/data")
def generate_data(job_id):
    job = jobs.get(job_id)
    if not job:
        return jsonify({"success": False, "error": "Unknown job"}), 404
    if job["state"] != "done":
        return jsonify({"success": False, "error": "Not ready"}), 409
    return jsonify(convert_numpy({"success": True, **job["result"]}))
