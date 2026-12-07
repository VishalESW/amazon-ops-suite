"""Monthly Report workspace — the 11-sheet Amazon Monthly Performance Report.

Flow:
  /report                        -> page (AdLabs profile + month picker)
  /report/generate               -> background job: pull SP-API + AdLabs, build xlsx
  /report/generate/<job>         -> poll status
  /report/generate/<job>/data    -> result (filename + headline stats)
  download                       -> shared /download/<filename> (app.py)

v1 sources: SP-API (sales & traffic, FBA inventory) + AdLabs (ads). Subscribe &
Save, settlement and product cost are editable input cells until Sellerise (v2).
"""

import os
import re
from datetime import date

from flask import Blueprint, render_template, request, jsonify, redirect, session

from config import cfg
from utils import jobs
from utils.jsonutil import convert_numpy

bp = Blueprint("report", __name__, url_prefix="/report")

_MONTH_RE = re.compile(r"^(\d{4})-(\d{2})$")


def _filename(client, month_label):
    """'<Client> - Amazon Monthly Report - Nov 2026.xlsx' (Windows-safe)."""
    name = re.sub(r'[<>:"/\\|?*]', "", client or "").strip()
    name = re.sub(r"\s+", " ", name) or "Account"
    mon, yr = month_label.split()[0][:3], month_label.split()[-1]
    return f"{name} - Amazon Monthly Report - {mon} {yr}.xlsx"


@bp.route("")
def page():
    today = date.today()
    py, pm = (today.year - 1, 12) if today.month == 1 else (today.year, today.month - 1)
    return render_template("report.html", default_month=f"{py}-{pm:02d}",
                           max_month=f"{today.year}-{today.month:02d}")


# ---------------------------------------------------------- Sellerise (v2) ---

@bp.route("/sellerise/status")
def sellerise_status():
    from utils import sellerise_client as sr
    return jsonify({"success": True, "connected": sr.is_connected()})


@bp.route("/sellerise/connect")
def sellerise_connect():
    from utils import sellerise_client as sr
    try:
        return redirect(sr.authorize_url(session))
    except sr.SelleriseError as e:
        return render_template("oauth_result.html", ok=False, back="/report",
                               message=f"Couldn't start Sellerise login: {e}")


@bp.route("/sellerise/callback")
def sellerise_callback():
    from utils import sellerise_client as sr
    if request.args.get("error"):
        return render_template("oauth_result.html", ok=False, back="/report",
                               message=f"Sellerise authorization denied: {request.args['error']}")
    state = request.args.get("state")
    if not state or state != session.get("sellerise_state"):
        return render_template("oauth_result.html", ok=False, back="/report",
                               message="State mismatch — please try connecting again.")
    code = request.args.get("code")
    if not code:
        return render_template("oauth_result.html", ok=False, back="/report",
                               message="Sellerise returned no authorization code.")
    try:
        sr.exchange_code(code, session.pop("sellerise_verifier", ""))
    except sr.SelleriseError as e:
        return render_template("oauth_result.html", ok=False, back="/report",
                               message=f"Sellerise token exchange failed: {e}")
    session.pop("sellerise_state", None)
    return render_template("oauth_result.html", ok=True, back="/report",
                           message="Sellerise connected.")


@bp.route("/sellerise/disconnect", methods=["POST"])
def sellerise_disconnect():
    from utils import sellerise_client as sr
    sr.disconnect()
    return jsonify({"success": True})


@bp.route("/sellerise/tools")
def sellerise_tools():
    """Diagnostic: the Sellerise MCP tool catalog (names + input schemas)."""
    from utils import sellerise_client as sr
    try:
        tools = sr.SelleriseClient().list_tools()
    except sr.SelleriseError as e:
        return jsonify({"success": False, "error": str(e)}), 400
    return jsonify({"success": True, "tools": [
        {"name": t.get("name"), "description": (t.get("description") or "")[:300],
         "input_schema": t.get("inputSchema")} for t in tools]})


_PROBE_HINTS = ("account", "sns", "subscribe", "payout", "settlement", "fee", "profit",
                "metric", "product", "reimburse", "order", "ppc", "sales")


def _probe_args(schema, account_id, start, end):
    """Best-effort arguments from a tool's JSON schema for a read-only sample call.
    Returns None when a required argument can't be filled sensibly."""
    props = (schema or {}).get("properties") or {}
    required = set((schema or {}).get("required") or [])
    args = {}
    for name, spec in props.items():
        n = name.lower()
        enum = (spec or {}).get("enum")
        if "account" in n or n in ("seller_id", "store_id", "marketplace_account"):
            val = account_id
        elif any(k in n for k in ("start", "from", "since", "begin")):
            val = start.isoformat()
        elif any(k in n for k in ("end", "to", "until")) and "total" not in n:
            val = end.isoformat()
        elif "month" in n:
            val = start.strftime("%Y-%m")
        elif enum:
            val = enum[0]
        else:
            val = None
        if val is not None:
            args[name] = val
        elif name in required:
            return None
    return args


@bp.route("/sellerise/probe", methods=["POST"])
def sellerise_probe():
    """One-off discovery job: list Sellerise tools and sample-call the relevant
    read-only ones for the chosen month; result is saved as a JSON file to attach
    to the developer so the S&S / payout / fee sheets can be mapped exactly."""
    import calendar as _cal
    import json as _json
    from utils import sellerise_client as sr

    m = _MONTH_RE.match(((request.get_json(silent=True) or {}).get("month") or "").strip())
    if not m:
        return jsonify({"success": False, "error": "Pick a month first."}), 400
    y, mo = int(m.group(1)), int(m.group(2))
    start, end = date(y, mo, 1), date(y, mo, _cal.monthrange(y, mo)[1])

    def work(progress):
        c = sr.SelleriseClient()
        progress("Listing Sellerise tools…")
        tools = c.list_tools()
        out = {"month": f"{y}-{mo:02d}", "tools": [
            {"name": t.get("name"), "description": t.get("description"),
             "input_schema": t.get("inputSchema")} for t in tools], "calls": {}}
        account_id = None
        for t in tools:                       # find an account id to scope other calls
            if "account" in (t.get("name") or "").lower() and \
                    not ((t.get("inputSchema") or {}).get("required")):
                try:
                    text, parsed = c.call_tool(t["name"], {})
                    out["calls"][t["name"]] = {"args": {}, "result": text[:6000]}
                    ids = re.findall(r'"(?:account_?id|id)"\s*:\s*"?([\w-]+)', text)
                    account_id = account_id or (ids[0] if ids else None)
                except sr.SelleriseError as e:
                    out["calls"][t["name"]] = {"args": {}, "error": str(e)[:500]}
        for t in tools:
            name = t.get("name") or ""
            if name in out["calls"] or not any(h in name.lower() for h in _PROBE_HINTS):
                continue
            args = _probe_args(t.get("inputSchema"), account_id, start, end)
            if args is None:
                out["calls"][name] = {"skipped": "required argument not inferable"}
                continue
            progress(f"Sampling {name}…")
            try:
                text, _ = c.call_tool(name, args)
                out["calls"][name] = {"args": args, "result": text[:6000]}
            except sr.SelleriseError as e:
                out["calls"][name] = {"args": args, "error": str(e)[:500]}
        filename = f"Sellerise Probe {y}-{mo:02d}.json"
        os.makedirs(cfg.OUTPUT_FOLDER, exist_ok=True)
        with open(os.path.join(cfg.OUTPUT_FOLDER, filename), "w", encoding="utf-8") as f:
            _json.dump(out, f, indent=2, default=str)
        return {"filename": filename, "tools": len(tools), "calls": len(out["calls"])}

    return jsonify({"success": True, "job_id": jobs.start(work)})


@bp.route("/generate", methods=["POST"])
def generate():
    body = request.get_json(silent=True) or {}
    team_id, slug = body.get("team_id"), (body.get("slug") or "").strip()
    profile_name, brand = body.get("profile_name") or "", body.get("brand") or ""
    m = _MONTH_RE.match((body.get("month") or "").strip())
    if not team_id or not slug:
        return jsonify({"success": False, "error": "Pick an advertising profile."}), 400
    if not m:
        return jsonify({"success": False, "error": "Pick a month (YYYY-MM)."}), 400
    year, month = int(m.group(1)), int(m.group(2))
    today = date.today()
    if not (1 <= month <= 12) or (year, month) > (today.year, today.month):
        return jsonify({"success": False, "error": "Month can't be in the future."}), 400

    def work(progress):
        from utils.report_data import assemble_report
        from utils.report_builder import build_monthly_report

        data = assemble_report(team_id, slug, profile_name, year, month, brand=brand,
                               progress=progress)
        progress("Building the 11-sheet workbook…")
        filename = _filename(data["meta"]["client"], data["meta"]["month_label"])
        os.makedirs(cfg.OUTPUT_FOLDER, exist_ok=True)
        build_monthly_report(data, os.path.join(cfg.OUTPUT_FOLDER, filename))

        t = data["totals"]
        warnings = []
        if not data["meta"]["has_spapi"]:
            warnings.append("No SP-API seller account matched this ads profile — sales, traffic "
                            "and inventory sheets are empty. Connect the seller account in "
                            "Inventory, using a name that matches the ads profile.")
        if (year, month) == (today.year, today.month):
            warnings.append("Current month is partial — data runs to 2 days ago.")
        if not data["campaigns"]:
            warnings.append("AdLabs returned no campaign data for this month.")
        return {
            "filename": filename, "meta": data["meta"], "warnings": warnings,
            "stats": {
                "sales": round(t.get("sales", 0), 2), "units": t.get("units", 0),
                "orders": t.get("orders", 0), "ad_spend": round(t.get("ad_spend", 0), 2),
                "ad_sales": round(t.get("ad_sales", 0), 2),
                "acos": (t["ad_spend"] / t["ad_sales"]) if t.get("ad_sales") else 0,
                "products": len(data["asins"]), "campaigns": len(data["campaigns"]),
                "days": len(data["daily"]),
            },
        }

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
