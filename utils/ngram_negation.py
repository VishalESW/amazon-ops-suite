"""N-gram negation: read a user's edited n-gram workbook, plan the negatives, apply them in
AdLabs, and pre-fill the next n-gram file with what is already negated.

Selection file (the n-gram workbook after the user marked it):
  * each campaign sheet: A1 = "Campaign: <full name>"; every search term marked in the
    NE/NP column (NE or NP) -> negative EXACT for that campaign;
  * the Monogram / Bigram / Trigram lists on the right -> negative PHRASE.

Rules (Amazon limits): keyword <= 80 chars; negative exact <= 10 words; negative phrase
<= 4 words, so a longer NP is negated as exact instead (flagged). Sponsored Products get
campaign-level negatives; Sponsored Brands only allow ad-group negatives, so the keyword
goes to every ad group of the campaign; Sponsored Display is skipped (not supported).
"""

import json
import re
import time
from datetime import date, timedelta

from openpyxl import load_workbook

NE, NP = "NE", "NP"
REF_HEADERS = ("Monogram", "Bigram", "Trigram")
_WS = re.compile(r"\s+")


def norm(kw):
    return _WS.sub(" ", str(kw or "").strip()).lower()


# --------------------------------------------------------- selection file ---

def parse_selection(path):
    """-> {"meta": {...}, "campaigns": {name: {"NE": set, "NP": set, "sheet": title}}}"""
    wb = load_workbook(path, data_only=True)
    meta = {}
    if "_meta" in wb.sheetnames:
        ms = wb["_meta"]
        for r in range(1, ms.max_row + 1):
            k, v = ms.cell(r, 1).value, ms.cell(r, 2).value
            if k:
                meta[str(k)] = "" if v is None else str(v)
    out = {}
    for ws in wb.worksheets:
        a1 = str(ws["A1"].value or "")
        if not a1.startswith("Campaign:"):
            continue
        name = a1[len("Campaign:"):].strip()
        ne, np_ = set(), set()
        flags, lists = {}, {"mono": [], "bi": [], "tri": []}
        # Search Term table: header row holds "Search Term" ... "NE/NP"
        hdr = term_col = flag_col = None
        for r in range(1, min(ws.max_row, 20) + 1):
            vals = {str(ws.cell(r, c).value or "").strip(): c for c in range(1, ws.max_column + 1)}
            if "Search Term" in vals and "NE/NP" in vals:
                hdr, term_col = r, vals["Search Term"]
                flag_col = next(c for c in range(term_col, ws.max_column + 1)
                                if str(ws.cell(r, c).value or "").strip() == "NE/NP")
                break
        if hdr:
            for r in range(hdr + 1, ws.max_row + 1):
                term = ws.cell(r, term_col).value
                if term in (None, ""):
                    continue
                flag = str(ws.cell(r, flag_col).value or "").strip().upper().replace(" ", "")
                if flag in (NE, NP):          # any marked search term -> negative exact
                    ne.add(norm(term))
                    flags[norm(term)] = flag
        # Monogram / Bigram / Trigram lists (far right). The n-gram TABLES carry the same
        # titles but have an "N-gram" header row just below them; a list never does. The
        # "(Add keywords to negate)" hint row is NOT required: users often type the first
        # keyword over it, so reading starts right under the title and skips the hint.
        for r in range(1, min(ws.max_row, 20) + 1):
            for c in range(1, ws.max_column + 1):
                if str(ws.cell(r, c).value or "").strip() in REF_HEADERS and not any(
                        str(ws.cell(r + k, c).value or "").strip() == "N-gram"
                        for k in (1, 2, 3)):
                    for rr in range(r + 1, ws.max_row + 1):
                        v = ws.cell(rr, c).value
                        if v in (None, "") or str(v).strip().startswith("("):
                            continue
                        if str(v).strip().lower().startswith("keyword (will go"):
                            continue          # the example placeholder text
                        np_.add(norm(v))
                        key = {"monogram": "mono", "bigram": "bi", "trigram": "tri"}.get(
                            str(ws.cell(r, c).value).strip().lower())
                        if key and norm(v) not in lists[key]:
                            lists[key].append(norm(v))
        ne.discard("")
        np_.discard("")
        if ne or np_:
            out[name] = {"NE": ne, "NP": np_, "sheet": ws.title, "flags": flags, "lists": lists}
    return {"meta": meta, "campaigns": out}


def plan_keywords(ne, np_):
    """Apply Amazon's limits. -> (exact[], phrase[], notes[{keyword, note}])"""
    exact, phrase, notes = set(), set(), []
    for kw in sorted(np_):
        words = len(kw.split())
        if len(kw) > 80:
            notes.append({"keyword": kw, "type": NP, "note": "Refused: longer than 80 characters"})
        elif words > 4:
            if words > 10:
                notes.append({"keyword": kw, "type": NP,
                              "note": "Refused: more than 10 words (too long even for exact)"})
            else:
                exact.add(kw)
                notes.append({"keyword": kw, "type": NP,
                              "note": "Phrase over 4 words: negated as exact instead"})
        else:
            phrase.add(kw)
    for kw in sorted(ne):
        if len(kw) > 80:
            notes.append({"keyword": kw, "type": NE, "note": "Refused: longer than 80 characters"})
        elif len(kw.split()) > 10:
            notes.append({"keyword": kw, "type": NE, "note": "Refused: more than 10 words"})
        else:
            exact.add(kw)
    return sorted(exact), sorted(phrase), notes


# ------------------------------------------------------------- AdLabs side ---

def _date_filter(days=60):
    end = date.today()
    start = end - timedelta(days=days)
    return json.dumps([{"key": "DATE", "conditions": [
        {"operator": ">=", "values": [start.isoformat()]},
        {"operator": "<=", "values": [end.isoformat()]}], "logical_operator": "AND"}])


def fetch_campaigns(client, team_id, profile_id):
    """-> (reference, {lower name: [row,...]}) for every campaign of the profile."""
    text = client.get_entity_data("campaign", team_id=team_id, profile_id=profile_id,
                                  filters=_date_filter())
    ref = client.first_reference(text)
    rows = client.download_rows(ref) if ref else []
    by_name = {}
    for r in rows:
        by_name.setdefault(norm(r.get("campaign_name")), []).append(r)
    return ref, by_name


def build_plan(selection, campaigns_by_name, existing=None):
    """Match sheets to AdLabs campaigns and apply the rules (no writes). Keywords that
    are already negated in that campaign (campaign level; for Sponsored Brands, its ad-group
    negatives) are left out. Ad-group-only negatives in SP campaigns are sent campaign-wide."""
    items, unmatched = [], []
    existing = existing or {}
    for name, sel in selection["campaigns"].items():
        rows = campaigns_by_name.get(norm(name)) or []
        exact, phrase, notes = plan_keywords(sel["NE"], sel["NP"])
        live = existing.get(rows[0].get("campaign_name") if len(rows) == 1 else name) or {}
        live_ne, live_np = live.get("NE_live", set()), live.get("NP_live", set())
        # already negated in this campaign: same exact negative, or a phrase negative it contains
        covered = lambda k: k in live_ne or any(_contains_phrase(k, p) for p in live_np)
        already = [k for k in exact if covered(k)] + [k for k in phrase if k in live_np]
        exact = [k for k in exact if not covered(k)]
        phrase = [k for k in phrase if k not in live_np]
        item = {"campaign": name, "sheet": sel["sheet"], "exact": exact, "phrase": phrase,
                "notes": notes, "already": already, "status": "ready"}
        if not rows:
            item["status"] = "not_found"
            item["reason"] = "No campaign with this name in the selected AdLabs account."
            unmatched.append(name)
        elif len(rows) > 1:
            item["status"] = "ambiguous"
            item["reason"] = "More than one campaign has this name; negate it in AdLabs by hand."
        else:
            r = rows[0]
            ad_type = (r.get("campaign_ad_type_raw") or "").upper()
            item.update(campaign_id=str(r.get("campaign_id")), ad_type=ad_type,
                        campaign_state=r.get("campaign_state"))
            if ad_type == "DISPLAY":
                item["status"] = "skipped"
                item["reason"] = "Sponsored Display doesn't support negative keywords."
            elif ad_type == "BRANDS":
                item["level"] = "ad group (all ad groups)"
            else:
                item["level"] = "campaign"
        if not (exact or phrase) and item["status"] == "ready":
            item["status"] = "nothing"
            item["reason"] = ("Everything marked here is already negated in this campaign." if already
                              else "No keywords left after Amazon's limits.")
        items.append(item)
    totals = {"campaigns": sum(1 for i in items if i["status"] == "ready"),
              "exact": sum(len(i["exact"]) for i in items if i["status"] == "ready"),
              "phrase": sum(len(i["phrase"]) for i in items if i["status"] == "ready"),
              "already": sum(len(i["already"]) for i in items),
              "problems": sum(1 for i in items if i["status"] not in ("ready", "nothing"))}
    items.sort(key=lambda i: i["status"] == "nothing")          # nothing-to-do rows last
    return {"items": items, "totals": totals, "unmatched": unmatched}


def _outcomes(client, text):
    """Per-negative outcome rows from an apply receipt (flexible on column names)."""
    out = []
    for ref in client.references(text):
        try:
            rows = client.download_rows(ref)
        except Exception:  # noqa: BLE001
            continue
        if rows and any("outcome" in k for k in rows[0]):
            for r in rows:
                kw = next((r[k] for k in ("keyword_text", "keyword", "targeting", "expression",
                                          "search_term") if r.get(k)), "")
                oc = next((r[k] for k in r if "outcome" in k), "")
                reason = next((r[k] for k in r if "reason" in k), "")
                mt = next((r[k] for k in ("match_type", "match_type_raw") if r.get(k)), "")
                out.append({"keyword": kw, "outcome": oc, "reason": reason, "match_type": mt,
                            "ad_group_id": r.get("ad_group_id")})
            break
    return out


def apply_plan(client, team_id, profile_id, plan, campaign_ref, note, progress=None):
    """Create + apply AdLabs negative previews per campaign and match type. Returns results."""
    ag_ref = None
    results = []
    ready = [i for i in plan["items"] if i["status"] == "ready"]
    for n, item in enumerate(ready, start=1):
        if progress:
            progress(f"Negating {n}/{len(ready)}: {item['campaign'][:60]}…")
        cid = item["campaign_id"].replace("'", "")
        if item["ad_type"] == "BRANDS":
            if ag_ref is None:
                t = client.get_entity_data("ad_group", team_id=team_id, profile_id=profile_id,
                                           filters=_date_filter())
                ag_ref = client.first_reference(t)
            base, level = ag_ref, "AD_GROUP"
        else:
            base, level = campaign_ref, "CAMPAIGN"
        res = {"campaign": item["campaign"], "campaign_id": item["campaign_id"],
               "level": level.lower().replace("_", " "), "batches": []}
        try:
            q = client.query(base, "SELECT * FROM reference_data WHERE "
                                   f"CAST(campaign_id AS VARCHAR) = '{cid}'")
            ref = client.first_reference(q)
            if not ref:
                raise RuntimeError("Couldn't select the campaign in AdLabs.")
            for kws, kind in ((item["exact"], "EXACT"), (item["phrase"], "PHRASE")):
                if not kws:
                    continue
                for chunk_start in range(0, len(kws), 200):
                    chunk = kws[chunk_start:chunk_start + 200]
                    mt = f"{level}_NEGATIVE_{kind}"
                    pv = client.create_entities(entity_type="negative_targeting", team_id=team_id,
                                                profile_id=profile_id, reference=ref,
                                                keywords=chunk, match_types=[mt])
                    m = re.search(r"preview[_ ]id\D{0,5}(\d+)", pv or "", re.I)
                    if not m:
                        raise RuntimeError(f"AdLabs gave no preview id: {(pv or '')[:200]}")
                    ap = client.create_entities(entity_type="negative_targeting_apply",
                                                team_id=team_id, profile_id=profile_id,
                                                preview_id=int(m.group(1)), note=note)
                    outs = _outcomes(client, ap)
                    res["batches"].append({"match_type": mt, "keywords": chunk,
                                           "receipt": (ap or "")[:1500], "outcomes": outs})
            res["status"] = "done"
        except Exception as e:  # noqa: BLE001 — keep going with other campaigns
            res["status"] = "error"
            res["error"] = str(e)[:400]
        results.append(res)
        time.sleep(0.3)
    return results


def summarize(results):
    created = exists = refused = unknown = 0
    for r in results:
        for b in r.get("batches", []):
            if not b["outcomes"]:
                unknown += len(b["keywords"])
            for o in b["outcomes"]:
                oc = (o["outcome"] or "").lower()
                if oc.startswith("created"):
                    created += 1
                elif "exist" in oc:
                    exists += 1
                elif "refus" in oc:
                    refused += 1
                else:
                    unknown += 1
    return {"created": created, "already_existed": exists, "refused": refused,
            "unconfirmed": unknown, "errors": sum(1 for r in results if r["status"] == "error")}


# ------------------------------------------------- pre-negation for step 4 ---

def existing_negatives(client, team_id, profile_id):
    """{campaign name: {"NE": set, "NP": set}} of enabled negative keywords, at campaign
    or ad-group level, live in AdLabs/Amazon."""
    text = client.get_entity_data("negative_targeting", team_id=team_id, profile_id=profile_id)
    ref = client.first_reference(text)
    rows = client.download_rows(ref) if ref else []
    out = {}
    for r in rows:
        if (r.get("target_state") or "").lower() not in ("enabled", ""):
            continue
        raw = (r.get("match_type_raw") or "").upper()
        kw = norm(r.get("targeting"))
        if not kw or "PRODUCT" in raw or kw.startswith("asin=") or kw.startswith("category="):
            continue
        kind = NE if raw.endswith("EXACT") else NP if raw.endswith("PHRASE") else None
        if kind:
            d = out.setdefault(r.get("campaign_name") or "",
                               {NE: set(), NP: set(), "NE_campaign": set(), "NP_campaign": set(),
                                "NE_live": set(), "NP_live": set()})
            d[kind].add(kw)
            if raw.startswith("CAMPAIGN_"):
                d[f"{kind}_campaign"].add(kw)
            # "negated in this campaign": campaign-level for Sponsored Products; Sponsored
            # Brands has no campaign level, so its (all-ad-group) negatives count
            brands = (r.get("campaign_ad_type_raw") or "").upper() == "BRANDS"
            if raw.startswith("CAMPAIGN_") or brands:
                d[f"{kind}_live"].add(kw)
    return out


def _contains_phrase(term, phrase):
    t, p = f" {term} ", f" {phrase} "
    return p in t


def prefill_for(campaign_terms, negatives):
    """campaign_terms: {campaign: [search terms]} -> excel_writer prefill dict."""
    out = {}
    for camp, terms in campaign_terms.items():
        neg = negatives.get(camp)
        if not neg:
            continue
        marks = {}
        phrases = sorted(neg["NP_live"], key=len)
        for t in terms:
            tl = norm(t)
            if tl in neg["NE_live"]:
                marks[tl] = NE
            elif any(_contains_phrase(tl, p) for p in phrases):
                marks[tl] = NP
        lists = {"mono": [], "bi": [], "tri": []}
        for p in sorted(neg["NP_live"]):
            n = len(p.split())
            if n in (1, 2, 3):
                lists[("mono", "bi", "tri")[n - 1]].append(p)
        out[camp] = {"terms": marks, **lists}
    return out


def carry_forward(prefill, previous, campaign_terms):
    """Merge the user's marks from a previously negated n-gram file into the new
    file's pre-fill. previous: parse_selection(...)["campaigns"].

    - search terms marked NE/NP before keep their mark when they appear again
    - Monogram/Bigram/Trigram keywords are carried into the same lists
    Only exact terms and keywords are copied; nothing new is inferred from them.
    Returns the number of (term marks + list keywords) added."""
    added = 0
    for camp, terms in campaign_terms.items():
        prev = previous.get(camp)
        if not prev:
            continue
        dst = prefill.setdefault(camp, {"terms": {}, "mono": [], "bi": [], "tri": []})
        for key in ("mono", "bi", "tri"):
            dst.setdefault(key, [])
            for kw in prev.get("lists", {}).get(key, []):
                if kw not in dst[key]:
                    dst[key].append(kw)
                    added += 1
        flags = prev.get("flags") or {}
        for t in terms:
            tl = norm(t)
            if tl in flags and tl not in dst["terms"]:
                dst["terms"][tl] = flags[tl]
                added += 1
    return added


# ------------------------------------------------ search terms from AdLabs ---

def fetch_search_terms(client, team_id, profile_id, start, end):
    """Search-term rows for [start, end] in the n-gram parser's standard columns."""
    import pandas as pd
    f = json.dumps([{"key": "DATE", "conditions": [
        {"operator": ">=", "values": [start]}, {"operator": "<=", "values": [end]}],
        "logical_operator": "AND"}])
    text = client.get_entity_data("search_term", team_id=team_id, profile_id=profile_id, filters=f)
    ref = client.first_reference(text)
    rows = client.download_rows(ref) if ref else []
    num = lambda v: float(v) if v not in (None, "") else 0.0
    recs = [{"search_term": r.get("search_term", ""), "campaign": r.get("campaign_name", ""),
             "ad_group": r.get("ad_group_name", ""), "match_type": r.get("match_types", ""),
             "targeting": r.get("targeting", ""), "campaign_ad_type": r.get("campaign_ad_type", ""),
             "impressions": num(r.get("impressions")), "clicks": num(r.get("clicks")),
             "spend": num(r.get("spend")), "sales": num(r.get("sales")),
             "orders": num(r.get("orders")), "units": num(r.get("units")),
             "ctr": num(r.get("ctr")) * 100, "cpc": num(r.get("cpc")),
             "acos": num(r.get("acos")) * 100, "conversion_rate": num(r.get("cvr")) * 100}
            for r in rows]
    return pd.DataFrame(recs), rows
