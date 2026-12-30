"""N-Gram Analyzer blueprint.

This is the original single-purpose tool, unchanged in behaviour: upload a PPC
search-term CSV/Excel, run the N-gram pipeline, return result JSON + downloadable
Excel reports, plus the archive endpoints. Only the routing moved into a blueprint.
"""

import json
import os
import re
import uuid
from datetime import datetime

from flask import Blueprint, render_template, request, jsonify, current_app
from werkzeug.utils import secure_filename

from utils.csv_parser import (
    parse_csv, filter_asins, group_by_campaign, get_data_summary,
    validate_csv, filter_active_campaigns,
)
from utils.ngram_generator import generate_ngrams, get_ngram_summary
from utils.metrics import aggregate_ngram_metrics, get_campaign_summary
from utils.excel_writer import (
    create_excel_output, generate_output_filename, create_asin_report,
)
from utils.jsonutil import convert_numpy
from utils.archive_store import load_archive, save_archive

bp = Blueprint("ngram", __name__)


def allowed_file(filename: str) -> bool:
    return "." in filename and \
        filename.rsplit(".", 1)[1].lower() in current_app.config["ALLOWED_EXTENSIONS"]


def process_csv_file(filepath: str) -> dict:
    """Run a CSV/Excel file through the full N-gram analysis pipeline."""
    return process_dataframe(parse_csv(filepath))


def drop_inactive_rows(df):
    """AdLabs exports list every search term, including ones with no impressions,
    clicks, spend or sales in the period; Amazon reports don't. Drop those."""
    cols = [c for c in ("impressions", "clicks", "spend", "sales", "orders") if c in df.columns]
    if not cols:
        return df
    return df[(df[cols].fillna(0) != 0).any(axis=1)].copy()


def process_dataframe(df, prefill=None, meta=None, output_folder=None) -> dict:
    """Full N-gram pipeline on an already-standardised DataFrame (see csv_parser)."""
    output_folder = output_folder or current_app.config["OUTPUT_FOLDER"]
    is_valid, missing_cols = validate_csv(df)
    if not is_valid:
        return {
            "success": False,
            "error": f"Missing required columns: {', '.join(missing_cols)}",
            "missing_columns": missing_cols,
        }

    df = drop_inactive_rows(df)
    initial_summary = get_data_summary(df)
    df = filter_active_campaigns(df)
    df_filtered, df_asins, asin_count = filter_asins(df)
    campaigns = group_by_campaign(df_filtered)

    processed_data = {}
    campaign_details = {}
    total_orders = 0

    for campaign_name, campaign_df in campaigns.items():
        ngrams = generate_ngrams(campaign_df)

        for ngram_type in ["monograms", "bigrams", "trigrams"]:
            if ngram_type in ngrams and not ngrams[ngram_type].empty:
                ngrams[ngram_type] = aggregate_ngram_metrics(ngrams[ngram_type])

        if "search_terms" in ngrams and not ngrams["search_terms"].empty:
            ngrams["search_terms"] = aggregate_ngram_metrics(ngrams["search_terms"])

        ngram_summary = get_ngram_summary(ngrams)
        campaign_metrics = get_campaign_summary(campaign_df)

        processed_data[campaign_name] = {
            "ngrams": ngrams,
            "summary": {**ngram_summary, **campaign_metrics},
        }
        campaign_details[campaign_name] = {
            "monograms": ngram_summary.get("monogram_count", 0),
            "bigrams": ngram_summary.get("bigram_count", 0),
            "trigrams": ngram_summary.get("trigram_count", 0),
            "search_terms": ngram_summary.get("search_term_count", 0),
            "spend": campaign_metrics.get("total_spend", 0),
            "sales": campaign_metrics.get("total_sales", 0),
            "orders": campaign_metrics.get("total_orders", 0),
            "impressions": campaign_metrics.get("total_impressions", 0),
            "clicks": campaign_metrics.get("total_clicks", 0),
        }
        total_orders += campaign_metrics.get("total_orders", 0)

    output_filename = generate_output_filename()
    output_path = os.path.join(output_folder, output_filename)
    create_excel_output(processed_data, output_path, prefill=prefill, meta=meta)

    asin_filename = None
    if asin_count > 0 and not df_asins.empty:
        asin_filename = generate_output_filename(prefix="ASIN_Report")
        asin_output_path = os.path.join(output_folder, asin_filename)
        create_asin_report(df_asins, asin_output_path)

    result = {
        "success": True,
        "output_file": output_filename,
        "asin_file": asin_filename,
        "summary": {
            "original_rows": initial_summary["total_rows"],
            "asins_removed": asin_count,
            "campaigns_processed": len(campaigns),
            "total_search_terms": initial_summary["total_search_terms"],
            "total_spend": initial_summary["total_spend"],
            "total_sales": initial_summary["total_sales"],
            "total_orders": total_orders,
        },
        "campaigns": list(campaigns.keys()),
        "campaign_details": campaign_details,
    }
    return convert_numpy(result)


@bp.route("/ngram")
def page():
    return render_template("ngram.html")


@bp.route("/upload", methods=["POST"])
def upload_file():
    try:
        if "file" not in request.files:
            return jsonify({"success": False, "error": "No file uploaded"}), 400
        file = request.files["file"]
        if file.filename == "":
            return jsonify({"success": False, "error": "No file selected"}), 400
        if not allowed_file(file.filename):
            return jsonify({"success": False, "error": "Invalid file type. Please upload a CSV or Excel file (.csv, .xlsx, .xls)."}), 400

        filename = secure_filename(file.filename)
        unique_filename = f"{uuid.uuid4().hex}_{filename}"
        filepath = os.path.join(current_app.config["UPLOAD_FOLDER"], unique_filename)
        file.save(filepath)

        result = process_csv_file(filepath)

        try:
            os.remove(filepath)
        except OSError:
            pass

        if result["success"]:
            return jsonify(convert_numpy(result))
        return jsonify(convert_numpy(result)), 400
    except Exception as e:  # noqa: BLE001 — surface processing errors to the client
        return jsonify({"success": False, "error": f"Processing error: {str(e)}"}), 500


@bp.route("/archive", methods=["GET", "POST"])
def archive():
    if request.method == "GET":
        return jsonify({"success": True, "archives": load_archive()})

    try:
        data = request.get_json()
        if not data or "filename" not in data:
            return jsonify({"success": False, "error": "No filename provided"}), 400

        archive_entry = {
            "id": str(uuid.uuid4()),
            "filename": data.get("filename"),
            "originalFilename": data.get("originalFilename", "Unknown"),
            "summary": data.get("summary", {}),
            "processedAt": data.get("processedAt", datetime.now().isoformat()),
        }
        archives = load_archive()
        archives.insert(0, archive_entry)
        save_archive(archives)
        return jsonify({"success": True, "archive": archive_entry})
    except Exception as e:  # noqa: BLE001
        return jsonify({"success": False, "error": f"Failed to archive: {str(e)}"}), 500


@bp.route("/archive/<archive_id>", methods=["GET", "DELETE"])
def archive_item(archive_id):
    archives = load_archive()
    archive_entry = None
    archive_index = None
    for i, item in enumerate(archives):
        if item.get("id") == archive_id:
            archive_entry = item
            archive_index = i
            break

    if archive_entry is None:
        return jsonify({"success": False, "error": "Archive not found"}), 404

    if request.method == "GET":
        return jsonify({"success": True, "archive": archive_entry})

    try:
        archives.pop(archive_index)
        save_archive(archives)
        return jsonify({"success": True, "message": "Archive deleted successfully"})
    except Exception as e:  # noqa: BLE001
        return jsonify({"success": False, "error": f"Failed to delete: {str(e)}"}), 500


# ============================================================ negation flow ===
# 2) upload the marked n-gram file -> plan (no writes)
# 3) apply the plan in AdLabs (campaign-level NE/NP; SB -> every ad group)
# 4) pull a fresh search-term report from AdLabs, n-gram it, pre-filled with what is
#    already negated

def _plans_dir():
    from config import cfg
    d = os.path.join(cfg.OUTPUT_FOLDER, "negation_plans")
    os.makedirs(d, exist_ok=True)
    return d


def _profile_ids(team_id, slug=None, profile_id=None):
    from utils import campaign_adlabs as ca
    if not profile_id:
        profile_id = ca.resolve_profile_id(slug)
    return int(team_id), str(profile_id)


@bp.route("/ngram/negation/plan", methods=["POST"])
def negation_plan():
    """Upload the marked n-gram workbook; returns a job that builds the plan."""
    from config import cfg
    from utils import jobs
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify({"success": False, "error": "Upload the n-gram .xlsx you marked."}), 400
    path = os.path.join(cfg.UPLOAD_FOLDER, f"neg_{uuid.uuid4().hex}.xlsx")
    os.makedirs(cfg.UPLOAD_FOLDER, exist_ok=True)
    f.save(path)
    form = dict(request.form)
    fname = f.filename

    def work(progress):
        from utils import ngram_negation as N
        from utils.adlabs_client import AdLabsClient
        try:
            progress("Reading your selections…")
            sel = N.parse_selection(path)
        finally:
            try:
                os.remove(path)
            except OSError:
                pass
        meta = sel["meta"]
        team_id = form.get("team_id") or meta.get("team_id")
        slug = form.get("slug") or meta.get("slug")
        if not team_id or not (slug or meta.get("profile_id")):
            raise RuntimeError("Pick the AdLabs account this file belongs to.")
        if not sel["campaigns"]:
            raise RuntimeError("No NE/NP marks or Monogram/Bigram/Trigram keywords found in "
                               "the file.")
        progress("Matching campaigns in AdLabs…")
        tid, pid = _profile_ids(team_id, slug,
                                meta.get("profile_id") if not form.get("slug") else None)
        client = AdLabsClient()
        ref, by_name = N.fetch_campaigns(client, tid, pid)
        progress("Checking negatives already live…")
        plan = N.build_plan(sel, by_name, N.existing_negatives(client, tid, pid))
        token = uuid.uuid4().hex
        profile_name = form.get("profile_name") or meta.get("profile_name") or ""
        with open(os.path.join(_plans_dir(), f"{token}.json"), "w", encoding="utf-8") as fh:
            json.dump({"plan": plan, "team_id": tid, "profile_id": pid,
                       "profile_name": profile_name, "file": fname,
                       "created": datetime.now().isoformat(timespec="seconds")}, fh)
        return {"token": token, "plan": plan, "profile_name": profile_name}

    return jsonify({"success": True, "job_id": jobs.start(work)})


@bp.route("/ngram/negation/apply", methods=["POST"])
def negation_apply():
    from config import cfg
    from utils import jobs
    body = request.get_json(silent=True) or {}
    token = re.sub(r"[^0-9a-f]", "", body.get("token") or "")
    p = os.path.join(_plans_dir(), f"{token}.json")
    if not token or not os.path.exists(p):
        return jsonify({"success": False, "error": "Plan expired — upload the file again."}), 400
    with open(p, encoding="utf-8") as fh:
        saved = json.load(fh)
    if saved.get("applied"):
        return jsonify({"success": False, "error": "This plan was already applied."}), 400
    saved["applied"] = datetime.now().isoformat(timespec="seconds")
    with open(p, "w", encoding="utf-8") as fh:
        json.dump(saved, fh)

    def work(progress):
        from utils import ngram_negation as N
        from utils.adlabs_client import AdLabsClient
        client = AdLabsClient()
        progress("Loading campaigns…")
        ref, _ = N.fetch_campaigns(client, saved["team_id"], saved["profile_id"])
        note = (f"N-gram negation from {saved.get('file') or 'n-gram file'} "
                f"via Amazon Ops ({saved['created'][:10]})")
        results = N.apply_plan(client, saved["team_id"], saved["profile_id"], saved["plan"],
                               ref, note, progress=progress)
        summary = N.summarize(results)
        fname = _negation_results_xlsx(saved, results)
        saved["results"] = results
        saved["summary"] = summary
        with open(p, "w", encoding="utf-8") as fh:
            json.dump(saved, fh)
        return {"summary": summary, "file": fname,
                "campaigns": [{"campaign": r["campaign"], "status": r["status"],
                               "error": r.get("error"), "level": r["level"],
                               "count": sum(len(b["keywords"]) for b in r["batches"])}
                              for r in results]}

    return jsonify({"success": True, "job_id": jobs.start(work)})


def _negation_results_xlsx(saved, results):
    from config import cfg
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    head = ["Campaign", "Level", "Match type", "Keyword", "Outcome", "Reason"]
    ws.append(head)
    for r in results:
        if r["status"] == "error":
            ws.append([r["campaign"], r["level"], "", "", "error", r.get("error", "")])
        for b in r["batches"]:
            outs = {(o["keyword"] or "").lower(): o for o in b["outcomes"]}
            for kw in b["keywords"]:
                o = outs.get(kw, {})
                ws.append([r["campaign"], r["level"], b["match_type"], kw,
                           o.get("outcome") or ("see receipt" if not b["outcomes"] else ""),
                           o.get("reason") or ""])
    ws2 = wb.create_sheet("Not sent")
    ws2.append(["Campaign", "Keyword", "Marked", "Note"])
    for item in saved["plan"]["items"]:
        for n in item["notes"]:
            ws2.append([item["campaign"], n["keyword"], n["type"], n["note"]])
        if item["status"] not in ("ready",):
            ws2.append([item["campaign"], "", "", item.get("reason", item["status"])])
    for sh in (ws, ws2):
        for c in sh[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="7030A0")
        sh.freeze_panes = "A2"
        for col, w in zip("ABCDEF", (48, 18, 28, 40, 16, 50)):
            sh.column_dimensions[col].width = w
    name = f"Negation_Results_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(os.path.join(cfg.OUTPUT_FOLDER, name))
    return name


@bp.route("/ngram/adlabs-report", methods=["POST"])
def adlabs_report():
    """Pull search terms from AdLabs for a date range and build the n-gram file,
    pre-filled with negatives that are already live - plus, optionally, the marks the
    user made in a previous n-gram file (multipart field "previous")."""
    from config import cfg
    from utils import jobs
    body = request.get_json(silent=True) or request.form.to_dict() or {}
    previous = None
    up = request.files.get("previous")
    if up and up.filename:
        if not up.filename.lower().endswith(".xlsx"):
            return jsonify({"success": False,
                            "error": "The previous n-gram file must be an .xlsx file."}), 400
        from utils import ngram_negation as N
        tmp = os.path.join(cfg.UPLOAD_FOLDER, f"prev_{uuid.uuid4().hex}.xlsx")
        up.save(tmp)
        try:
            previous = N.parse_selection(tmp)["campaigns"]
        except Exception:  # noqa: BLE001
            return jsonify({"success": False, "error": "Couldn't read the previous n-gram "
                            "file. Upload the .xlsx this app built."}), 400
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass
        if not previous:
            return jsonify({"success": False, "error": "No NE/NP marks or Monogram/Bigram/"
                            "Trigram keywords found in the previous file."}), 400
    team_id, slug = body.get("team_id"), (body.get("slug") or "").strip()
    start, end = (body.get("start") or "").strip(), (body.get("end") or "").strip()
    if not team_id or not slug:
        return jsonify({"success": False, "error": "Pick an AdLabs account."}), 400
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", start) or not re.match(r"^\d{4}-\d{2}-\d{2}$", end) \
            or start > end:
        return jsonify({"success": False, "error": "Pick a valid date range."}), 400
    profile_name = body.get("profile_name") or ""

    def work(progress):
        from utils import ngram_negation as N
        from utils.adlabs_client import AdLabsClient
        client = AdLabsClient()
        tid, pid = _profile_ids(team_id, slug)
        progress("Downloading search terms from AdLabs…")
        df, raw = N.fetch_search_terms(client, tid, pid, start, end)
        if df.empty:
            raise RuntimeError("AdLabs returned no search terms for these dates.")
        progress("Reading negatives already live…")
        negs = N.existing_negatives(client, tid, pid)
        terms = df.groupby("campaign")["search_term"].apply(list).to_dict()
        prefill = N.prefill_for(terms, negs)
        carried = 0
        if previous:
            progress("Copying your marks from the previous file…")
            carried = N.carry_forward(prefill, previous, terms)
        progress("Building the n-gram file…")
        meta = {"team_id": tid, "profile_id": pid, "slug": slug, "profile_name": profile_name,
                "start": start, "end": end, "source": "AdLabs"}
        res = process_dataframe(df.copy(), prefill=prefill, meta=meta,
                                output_folder=cfg.OUTPUT_FOLDER)
        if not res.get("success"):
            raise RuntimeError(res.get("error") or "N-gram processing failed.")
        res["raw_file"] = _raw_export(df, prefill, profile_name, start, end)
        res["prefilled"] = {"campaigns": len(prefill),
                            "terms": sum(len(v["terms"]) for v in prefill.values()),
                            "carried": carried,
                            "previous_campaigns": len(previous or {}),
                            "previous_matched": len(set(previous or {}) & set(terms))}
        return res

    return jsonify({"success": True, "job_id": jobs.start(work)})


def _raw_export(df, prefill, profile_name, start, end):
    """The search-term report itself (AdLabs columns), with a Negated column."""
    from config import cfg
    out = df.copy()
    out["negated"] = [((prefill.get(c) or {}).get("terms") or {}).get(str(t).strip().lower(), "")
                      for c, t in zip(out["campaign"], out["search_term"])]
    out = out.rename(columns={
        "search_term": "Search Term", "campaign": "Campaign", "ad_group": "Ad Group",
        "campaign_ad_type": "Campaign Ad Type", "match_type": "Match Type", "targeting": "Target",
        "impressions": "Impressions", "clicks": "Clicks", "spend": "Spend", "sales": "Sales",
        "orders": "Orders", "units": "Units", "ctr": "CTR %", "cpc": "CPC", "acos": "ACOS %",
        "conversion_rate": "CVR %", "negated": "Already negated"})
    safe = re.sub(r"[^A-Za-z0-9]+", "_", profile_name or "AdLabs").strip("_") or "AdLabs"
    name = f"Search_Terms_{safe}_{start}_{end}.xlsx"
    out.to_excel(os.path.join(cfg.OUTPUT_FOLDER, name), index=False, sheet_name="AdLabs Export")
    return name


@bp.route("/ngram/job/<job_id>")
def ngram_job(job_id):
    from utils import jobs
    s = jobs.public_status(job_id)
    if not s:
        return jsonify({"success": False, "error": "Unknown job"}), 404
    return jsonify({"success": True, **s})


@bp.route("/ngram/job/<job_id>/data")
def ngram_job_data(job_id):
    from utils import jobs
    job = jobs.get(job_id)
    if not job:
        return jsonify({"success": False, "error": "Unknown job"}), 404
    if job["state"] != "done":
        return jsonify({"success": False, "error": "Not ready"}), 409
    return jsonify(convert_numpy({"success": True, **job["result"]}))
