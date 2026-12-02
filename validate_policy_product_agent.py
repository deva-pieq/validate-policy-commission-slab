#!/usr/bin/env python3
"""
Policy product + writing agent check (read-only)
=================================================
Same input, normalization and policy lookup as validate_policy_commission_db.py, but instead of
comparing commission rules it checks three policy-master fields for every policy in the sheet:

  1. Product:        the sheet product, normalized with the product normalization table,
                     against the ICM policy's product (policies.product_id -> products.name).
  2. Writing agent:  the sheet's writing agent (highest-order person in the policy's split:
                     Sub Agent / Agent before Sales Leader; Agency never) against
                     policies.writing_agent_user_id.
  3. Pay-to agent:   the same sheet writing agent against policies.pay_to_agent_user_id.

Month bands are normalized first (same functions as the validator), and a band that is missing a
person found in the policy's other bands is not used to pick the writing agent.

Each field is Yes / No / Review / Duplicate user / Not checked:
  Review          the sheet gives the policy more than one product, or different writing agents
                  in different bands. Each one is compared with ICM; no SQL (pick the right one).
  Duplicate user  same person by name or agent code, but a different user uuid than ICM
                  (two user records for one person). Its fix goes to a separate SQL file.

Policies are found the same way as the validator: only through commission_statement_records
(contains-match on the file number, then its suffix candidates), checked against policies
(same uuid, same carrier).

Outputs (pipeline_output/policy_product_agent_check/v<ts>/output/):
  policy_product_agent_check_<ts>.xlsx
      Summary, All policies, Matched, Product unmatched, Writing agent unmatched,
      Pay-to agent unmatched, Both unmatched, Needs review, Duplicate user, Not checked
  policy_product_agent_update_<ts>.sql
      UPDATE policies for the unmatched fields (No). Never executed by this script.
      Policies with the same old and new values share one UPDATE (uuid IN (...)). When the writing
      agent changes, pay_to_agent_user_id is set to the same user.
  policy_duplicate_user_update_<ts>.sql
      UPDATE policies for the Duplicate user fields, kept apart for a separate review.

Usage:
  python validate_policy_product_agent.py --file /path/to/upload.xlsx
  python validate_policy_product_agent.py --env-file .env --agency-id 5 --norm-file norm.xlsx
"""

import argparse
import datetime
import os
import sys
from collections import defaultdict
from typing import Dict, List, Optional, Tuple

import pandas as pd

from validate_policy_commission_db import (
    DatabaseManager,
    RealDictCursor,
    _find_col,
    archive_upload_input,
    build_file_commission_split,
    clean_agent_code,
    clean_name_ignoring_id,
    fix_inclusive_month_band_overlaps,
    is_override_product,
    load_agent_roster,
    load_env_file,
    load_file,
    load_product_normalization,
    normalize_product_str,
    normalize_year_bands,
    pick_policy_by_product,
    policy_suffix_candidates,
)
from import_policy_commission import _person_name_key

POLICY_COLS = ("policy no", "policy number", "policy", "policyno", "policy_number")
PRODUCT_COLS = ("product", "product name", "product_description", "product_name")

RESULT_MATCHED = "Matched"
RESULT_PRODUCT = "Product unmatched"
RESULT_AGENT = "Writing agent unmatched"
RESULT_PAY_TO = "Pay-to agent unmatched"
RESULT_BOTH = "Both unmatched"
RESULT_REVIEW = "Needs review"
RESULT_NOT_CHECKED = "Not checked"
RESULT_UNMATCHED = (RESULT_PRODUCT, RESULT_AGENT, RESULT_PAY_TO, RESULT_BOTH)
# Result is one per policy. "Needs review" and "Duplicate user" sheets are flag sheets: every
# policy with that flag, whatever its Result.
SHEET_DUPLICATE = "Duplicate user"
RESULT_SHEETS = (RESULT_MATCHED, RESULT_PRODUCT, RESULT_AGENT, RESULT_PAY_TO, RESULT_BOTH,
                 RESULT_REVIEW, SHEET_DUPLICATE, RESULT_NOT_CHECKED)

ST_YES, ST_NO, ST_REVIEW, ST_DUP, ST_NA = "Yes", "No", "Review", "Duplicate user", "Not checked"

REPORT_COLS = [
    "Policy No (file)", "Searched number", "ICM Policy Number", "Policy UUID",
    "APL Product (file)", "Normalized Product", "ICM Product", "ICM product_id", "Product match",
    "File Writing Agent", "File Agent Code", "File Agent UUID",
    "ICM Writing Agent", "ICM Writing Agent Code", "ICM writing_agent_user_id", "Writing agent match",
    "ICM Pay-to Agent", "ICM Pay-to Code", "ICM pay_to_agent_user_id", "Pay-to agent match",
    "Result", "Review", "Duplicate user", "Reason", "Target product_id", "SQL",
]
HIDDEN_COLS = ["_target_wa", "_target_pt", "_dup_wa", "_dup_pt", "_old_product"]


# --------------------------------------------------------------------------------------------
# Sheet helpers
# --------------------------------------------------------------------------------------------
def _cell(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none", "null") else s


def normalize_product(raw: str, norm_dict: Dict[str, str]) -> str:
    """Same lookup as Stage 1: exact lowercase key first, then the punctuation-free key."""
    clean = " ".join(str(raw or "").lower().split())
    if clean in norm_dict:
        return norm_dict[clean]
    key = normalize_product_str(raw)
    if key in norm_dict:
        return norm_dict[key]
    return str(raw or "").strip()


def _highest_order_person(splits: list) -> Optional[dict]:
    """Highest order in Agency -> ... -> Sub Agent = writing agent on the sheet (as in Stage 2)."""
    best, best_order = None, -1
    for s in splits or []:
        if not isinstance(s, dict):
            continue
        role = str(s.get("role") or "").strip().casefold()
        if role == "agency":
            continue
        if role == "sub agent" and not _cell(s.get("user_name")) and not _cell(s.get("user_code")):
            continue
        try:
            order = int(s.get("order"))
        except (TypeError, ValueError):
            continue
        if order > best_order:
            best_order, best = order, s
    return best


def _person_key(split: dict) -> str:
    name = _person_name_key(clean_name_ignoring_id(_cell(split.get("user_name"))))
    return name or _cell(split.get("user_code")).lower()


def file_writing_agents(rows: pd.DataFrame, cols: dict) -> List[dict]:
    """Writing agent of each (product, from month) band of the policy; distinct by person.

    A band that lacks a person found in another band of the same product is skipped (the validator
    drops it as INCONSISTENT_SLAB_PEOPLE). If every band lacks someone, no band can be trusted over
    the others, so all are used and the policy goes to Review when they disagree."""
    by_product: Dict[str, List[Tuple[set, dict]]] = defaultdict(list)
    group_keys = [c for c in (cols["product"], cols["from_month"]) if c]
    bands = rows.groupby(group_keys, sort=False, dropna=False) if group_keys else [(None, rows)]
    for _, band in bands:
        splits = build_file_commission_split(
            band, cols["seq"], cols["agent_id"], cols["agent_name"], cols["contract"], None
        )
        top = _highest_order_person(splits)
        if not top:
            continue
        band_people = {
            _person_key(s) for s in splits
            if isinstance(s, dict) and str(s.get("role") or "").strip().casefold() != "agency"
        } - {""}
        product = _cell(band.iloc[0][cols["product"]]) if cols["product"] else ""
        by_product[product].append((band_people, top))

    people: Dict[str, dict] = {}
    for product_bands in by_product.values():
        everyone = set().union(*(band_people for band_people, _ in product_bands))
        complete = [b for b in product_bands if b[0] == everyone]
        for _, top in complete or product_bands:
            key = _person_key(top)
            if key and key not in people:
                people[key] = {"name": _cell(top.get("user_name")), "code": _cell(top.get("user_code"))}
    return list(people.values())


# --------------------------------------------------------------------------------------------
# DB helpers (read-only)
# --------------------------------------------------------------------------------------------
def fetch_agency_products(db_mgr: DatabaseManager, agency_id: int) -> Dict[str, List[Tuple[str, str]]]:
    """{normalize_product_str(name): [(uuid, name), ...]} for every product of the agency."""
    out: Dict[str, List[Tuple[str, str]]] = defaultdict(list)
    with db_mgr.conn.cursor(cursor_factory=RealDictCursor) as cur:
        cur.execute("SELECT uuid::text AS uuid, name FROM products WHERE agency_id = %s;", (agency_id,))
        for r in cur.fetchall():
            name = _cell(r.get("name"))
            if name:
                out[normalize_product_str(name)].append((str(r["uuid"]), name))
    return out


def resolve_user_uuid(db_mgr: DatabaseManager, agency_id: int, user_map: Dict[str, str],
                      name: str, code: str) -> str:
    code_raw = code.strip().lower()
    code_clean = clean_agent_code(code).lower() if code else ""
    name_key = " ".join(clean_name_ignoring_id(name).lower().split())
    for k in (code_clean, code_raw, name_key):
        if k and user_map.get(k):
            return str(user_map[k])
    found = db_mgr.get_user_uuid(agency_id, user_code=code or None, user_name=name or None)
    return str(found or "")


def resolve_policy(rows_by_search: Dict[str, List[dict]], pol: str, is_mapped: bool,
                   norm_prod: str, raw_prod: str) -> Tuple[Optional[dict], str, str]:
    """Stage 2 order: the file number, then its suffix candidates. Returns (row, searched key,
    problem). Several policies on one key are narrowed by product, else ambiguous."""
    keys = [pol] + ([] if is_mapped else policy_suffix_candidates(pol))
    for key in keys:
        rows = rows_by_search.get(key) or []
        uuids = {_cell(r.get("policy_uuid")) for r in rows} - {""}
        if not uuids:
            continue
        if len(uuids) == 1:
            return rows[0], key, ""
        picked, reason = pick_policy_by_product(rows, norm_prod, raw_prod)
        if picked:
            return picked[0], key, ""
        icm = sorted({_cell(r.get("policy_number")) for r in rows} - {""})
        via = "" if key == pol else f" after removing the suffix ('{key}')"
        return None, key, (f"Policy number matched {len(uuids)} policies in commission statement records"
                           f"{via} ({', '.join(icm[:5])}); {reason}")
    return None, "", ""


# --------------------------------------------------------------------------------------------
# Check
# --------------------------------------------------------------------------------------------
def _agent_label(name: str, code: str) -> str:
    return f"'{name or '(no name)'}'" + (f" (code {code})" if code else "")


def compare_agent(label: str, agents: List[dict], icm_uid: str, display: Dict[str, dict]) -> dict:
    """Compare the sheet writing agent(s) with one ICM user field.
    Returns {status, reason, target (fix for No), dup_target (fix for Duplicate user)}."""
    info = display.get(icm_uid.lower(), {}) if icm_uid else {}
    icm_name, icm_code = _cell(info.get("name")), _cell(info.get("code"))
    icm_txt = _agent_label(icm_name, icm_code) if icm_uid else "(none)"

    def how_same(a: dict) -> str:
        if a["uuid"] and icm_uid and a["uuid"].lower() == icm_uid.lower():
            return "uuid"
        if icm_name and _person_name_key(clean_name_ignoring_id(a["name"])) == _person_name_key(icm_name):
            return "name"
        if a["code"] and icm_code and clean_agent_code(a["code"]).lower() == clean_agent_code(icm_code).lower():
            return "code"
        return ""

    res = {"status": ST_NA, "reason": "", "target": "", "dup_target": ""}
    if not agents:
        res["reason"] = f"{label}: file has no writing agent (only Agency / empty Sub Agent); not checked"
        return res
    if len(agents) > 1:
        same = [a for a in agents if how_same(a)]
        names = ", ".join(_agent_label(a["name"], a["code"]) for a in agents)
        hit = ", ".join(_agent_label(a["name"], a["code"]) for a in same) or "none of them"
        res["status"] = ST_REVIEW
        res["reason"] = (f"{label}: file has {len(agents)} different writing agents across bands ({names}); "
                         f"ICM {icm_txt} matches {hit}. Review which one is right; no SQL")
        return res
    a = agents[0]
    if not icm_uid:
        res.update(status=ST_NO, target=a["uuid"],
                   reason=f"{label}: ICM has none; file {_agent_label(a['name'], a['code'])}")
    else:
        how = how_same(a)
        if how == "uuid":
            res["status"] = ST_YES
        elif how and a["uuid"]:
            res.update(status=ST_DUP, dup_target=a["uuid"],
                       reason=(f"{label}: same person by {how} ({_agent_label(a['name'], a['code'])}) but a "
                               f"different user: file user {a['uuid']} vs ICM user {icm_uid}. Check which user "
                               f"record is right; fix is in the duplicate user SQL"))
        elif how:
            res["status"] = ST_YES  # same name / code; the file agent has no user to compare uuids
        else:
            res.update(status=ST_NO, target=a["uuid"],
                       reason=f"{label} differs: file {_agent_label(a['name'], a['code'])} vs ICM {icm_txt}")
    if res["status"] == ST_NO and not res["target"]:
        res["reason"] += "; the file agent has no user in ICM, so no SQL"
    return res


def check_policies(df: pd.DataFrame, cols: dict, norm_dict: Dict[str, str],
                   db_mgr: DatabaseManager, agency_id: int) -> pd.DataFrame:
    pol_col = cols["policy"]
    df = df.copy()
    df["_pol"] = df[pol_col].astype(str).str.replace("'", "", regex=False).str.strip()
    df = df[~df["_pol"].str.lower().isin(("", "nan", "none"))]

    # Every file number and its suffix candidates, looked up in one pass (same as Stage 2).
    search_numbers: List[str] = []
    seen = set()
    for pol, g in df.groupby("_pol", sort=False):
        is_mapped = bool(g["_is_mapped"].any()) if "_is_mapped" in g.columns else False
        for k in [pol] + ([] if is_mapped else policy_suffix_candidates(pol)):
            if k not in seen:
                seen.add(k)
                search_numbers.append(k)
    print(f" ⚡ Looking up {len(search_numbers):,} policy number(s) in commission statement records...", flush=True)
    stmt_rows = db_mgr.fetch_policies_via_statement_records(agency_id, search_numbers)
    rows_by_search: Dict[str, List[dict]] = defaultdict(list)
    for r in stmt_rows:
        rows_by_search[_cell(r.get("search_number"))].append(r)
    issues_map = getattr(db_mgr, "statement_policy_issues", {}) or {}

    print(" 👥 Loading agency users...", flush=True)
    user_map = db_mgr.fetch_all_users_map(agency_id)
    display = getattr(db_mgr, "user_display_by_uuid", {}) or {}
    print(" 📦 Loading agency products...", flush=True)
    products = fetch_agency_products(db_mgr, agency_id)

    out = []
    for pol, g in df.groupby("_pol", sort=True):
        is_mapped = bool(g["_is_mapped"].any()) if "_is_mapped" in g.columns else False
        raw_prods = list(dict.fromkeys(_cell(v) for v in g[cols["product"]])) if cols["product"] else []
        raw_prods = [p for p in raw_prods if p]
        norm_prods = list(dict.fromkeys(normalize_product(p, norm_dict) for p in raw_prods))
        raw_prod = raw_prods[0] if raw_prods else ""
        norm_prod = norm_prods[0] if norm_prods else ""
        agents = file_writing_agents(g, cols)
        for a in agents:
            a["uuid"] = resolve_user_uuid(db_mgr, agency_id, user_map, a["name"], a["code"])

        rec = {c: "" for c in REPORT_COLS + HIDDEN_COLS}
        rec.update({
            "Policy No (file)": pol,
            "APL Product (file)": "; ".join(raw_prods),
            "Normalized Product": "; ".join(norm_prods),
            "File Writing Agent": "; ".join(a["name"] for a in agents),
            "File Agent Code": "; ".join(a["code"] for a in agents),
            "File Agent UUID": "; ".join(a["uuid"] or "(no user)" for a in agents),
        })

        row, key, problem = resolve_policy(rows_by_search, pol, is_mapped, norm_prod, raw_prod)
        rec["Searched number"] = key if key == pol or not key else f"{key} (suffix removed)"
        if row is None:
            if not problem:
                issue_keys = [k for k in [pol] + policy_suffix_candidates(pol) if issues_map.get(k)]
                if issue_keys:
                    first = issues_map[issue_keys[0]][0]
                    problem = (f"Statement record check failed: {first.get('problem')} "
                               f"(statement number {first.get('statement_policy_number')}, "
                               f"policy_uuid {first.get('policy_uuid') or '-'})")
                elif len(pol) < 6:
                    problem = "Policy number is shorter than 6 characters, so it is not searched"
                else:
                    problem = "Not found: no commission statement record with a policy_uuid contains this number"
            rec.update({"Result": RESULT_NOT_CHECKED, "Reason": problem + ". No update."})
            out.append(rec)
            continue

        pol_uuid = _cell(row.get("policy_uuid"))
        bad = {i.get("policy_uuid") for k in (key, pol) for i in issues_map.get(k, [])}
        icm_prod = _cell(row.get("product_name"))
        wa_uid = _cell(row.get("writing_agent_user_id"))
        pt_uid = _cell(row.get("pay_to_agent_user_id"))
        wa_info = display.get(wa_uid.lower(), {}) if wa_uid else {}
        pt_info = display.get(pt_uid.lower(), {}) if pt_uid else {}
        rec.update({
            "ICM Policy Number": _cell(row.get("policy_number")),
            "Policy UUID": pol_uuid,
            "ICM Product": icm_prod,
            "ICM product_id": _cell(row.get("product_uuid")),
            "ICM Writing Agent": _cell(wa_info.get("name")),
            "ICM Writing Agent Code": _cell(wa_info.get("code")),
            "ICM writing_agent_user_id": wa_uid,
            "ICM Pay-to Agent": _cell(pt_info.get("name")),
            "ICM Pay-to Code": _cell(pt_info.get("code")),
            "ICM pay_to_agent_user_id": pt_uid,
            "_old_product": _cell(row.get("product_uuid")),
        })
        if pol_uuid in bad:
            rec.update({"Result": RESULT_NOT_CHECKED,
                        "Reason": "This policy also failed the statement record check (policy uuid not in "
                                  "policies, or carrier differs). No update."})
            out.append(rec)
            continue

        reasons: List[str] = []
        # ---- product ----
        icm_key = normalize_product_str(icm_prod) if icm_prod else ""
        if not norm_prods:
            p_status = ST_NA
            reasons.append("Product: file has no product; not checked")
        elif len(norm_prods) > 1:
            p_status = ST_REVIEW
            hits = [n for n, r in zip(norm_prods, raw_prods)
                    if icm_key and icm_key in (normalize_product_str(n), normalize_product_str(r))]
            reasons.append(f"Product: file has {len(norm_prods)} products for this policy ({'; '.join(norm_prods)}); "
                           f"ICM '{icm_prod or '(none)'}' matches {', '.join(repr(h) for h in hits) or 'none of them'}. "
                           f"Review which one is right; no SQL")
        else:
            file_keys = {normalize_product_str(norm_prod), normalize_product_str(raw_prod)}
            if icm_key and icm_key in file_keys:
                p_status = ST_YES
            else:
                p_status = ST_NO
                cands = products.get(normalize_product_str(norm_prod), [])
                msg = f"Product differs: file '{norm_prod}' vs ICM '{icm_prod or '(none)'}'"
                if len(cands) == 1:
                    rec["Target product_id"] = cands[0][0]
                elif not cands:
                    msg += f"; no product named '{norm_prod}' in products, so no SQL"
                else:
                    msg += f"; {len(cands)} products are named '{norm_prod}', so no SQL"
                reasons.append(msg)
        rec["Product match"] = p_status

        # ---- writing agent / pay-to agent ----
        wa = compare_agent("Writing agent", agents, wa_uid, display)
        pt = compare_agent("Pay-to agent", agents, pt_uid, display)
        for res in (wa, pt):
            if res["reason"]:
                reasons.append(res["reason"])
        rec.update({
            "Writing agent match": wa["status"], "_target_wa": wa["target"], "_dup_wa": wa["dup_target"],
            "Pay-to agent match": pt["status"], "_target_pt": pt["target"], "_dup_pt": pt["dup_target"],
        })

        statuses = {"Product": p_status, "Writing agent": wa["status"], "Pay-to agent": pt["status"]}
        rec["Review"] = ", ".join(k for k, v in statuses.items() if v == ST_REVIEW)
        rec["Duplicate user"] = ", ".join(k for k, v in statuses.items() if v == ST_DUP)
        agent_no = wa["status"] == ST_NO or pt["status"] == ST_NO
        if p_status == ST_NO and agent_no:
            result = RESULT_BOTH
        elif p_status == ST_NO:
            result = RESULT_PRODUCT
        elif wa["status"] == ST_NO:
            result = RESULT_AGENT
        elif pt["status"] == ST_NO:
            result = RESULT_PAY_TO
        elif rec["Review"]:
            result = RESULT_REVIEW
        elif all(v == ST_NA for v in statuses.values()):
            result = RESULT_NOT_CHECKED
        else:
            result = RESULT_MATCHED
        rec["Result"] = result
        rec["Reason"] = "; ".join(reasons) + ("." if reasons else "")
        out.append(rec)

    report = pd.DataFrame(out)
    for c in REPORT_COLS + HIDDEN_COLS:
        if c not in report.columns:
            report[c] = ""
    return report


# --------------------------------------------------------------------------------------------
# SQL
# --------------------------------------------------------------------------------------------
# (status column, target column, policies column, old value column, label)
_SQL_FIELDS = {
    "product": ("Product match", "Target product_id", "product_id", "_old_product", "product"),
    "wa": ("Writing agent match", "_target_wa", "writing_agent_user_id", "ICM writing_agent_user_id", "writing agent"),
    "pt": ("Pay-to agent match", "_target_pt", "pay_to_agent_user_id", "ICM pay_to_agent_user_id", "pay-to agent"),
}


def _sql_header(title: str, agency_id: int, extra: List[str]) -> List[str]:
    return [
        f"-- {title}",
        f"-- agency_id = {int(agency_id)}",
        f"-- Generated {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} by validate_policy_product_agent.py",
        *[f"-- {e}" for e in extra],
        "-- Review before running. This script does NOT execute these statements.",
        "-- One UPDATE per old -> new value, with its policy uuids. Each policy is in one UPDATE only.",
        "-- The WHERE also has the current value, so a policy changed since this check is left alone.",
        "-- When the writing agent changes, pay_to_agent_user_id is set to the same user (not in the WHERE).",
        "-- Compare each row count with its 'expect' line.",
        "",
        "BEGIN;",
        "",
    ]


def _write_updates(rows: pd.DataFrame, fields: Dict[str, Tuple[str, str]], header: List[str],
                   agency_id: int, out_path: str) -> Tuple[str, int, int, int]:
    """fields: {key in _SQL_FIELDS: (status that needs a fix, target column)}. Policies with the same
    SET and old values share one UPDATE. Returns (path, policies updated, UPDATE statements,
    policies that need a fix but got no UPDATE)."""
    def _txt(val) -> str:
        return " ".join(_cell(val).split()) or "(none)"  # one line: it goes into a SQL comment

    groups: Dict[tuple, dict] = {}
    skipped_lines: List[str] = []
    written = skipped = 0
    for pol_uuid, g in rows.groupby("Policy UUID", sort=True):
        r = g.iloc[0]
        nums = ", ".join(sorted(set(g["Policy No (file)"])))
        sets: Dict[str, str] = {}
        where: List[str] = []
        labels: List[str] = []
        notes: List[str] = []
        for key, (want_status, target_col) in fields.items():
            status_col, _t, db_col, old_col, label = _SQL_FIELDS[key]
            if key == "pt" and "writing_agent_user_id" in sets:
                continue  # set together with the writing agent below
            need = g[g[status_col] == want_status]
            if need.empty:
                continue
            targets = {t for t in need[target_col] if _cell(t)}
            if len(targets) != 1:
                notes.append(f"{label} skipped (" + ("no target in ICM" if not targets
                                                      else "file numbers point at different targets") + ")")
                continue
            old, new = _cell(r[old_col]), next(iter(targets))
            sets[db_col] = new
            where.append(f"{db_col} = '{old}'" if old else f"{db_col} IS NULL")
            n = need.iloc[0]
            if key == "product":
                labels.append(f"product '{_txt(r['ICM Product'])}' -> '{_txt(n['Normalized Product'])}'")
            else:
                icm_name = r["ICM Writing Agent"] if key == "wa" else r["ICM Pay-to Agent"]
                labels.append(f"{label} '{_txt(icm_name)}' -> '{_txt(n['File Writing Agent'])}'")
        if notes:
            skipped_lines.append(f"-- Policy {nums} (uuid {pol_uuid}): {'; '.join(notes)}")
        if not sets:
            skipped += 1 if notes else 0
            continue
        comment = nums
        if "writing_agent_user_id" in sets:
            sets["pay_to_agent_user_id"] = sets["writing_agent_user_id"]
            labels.append("pay-to agent = the new writing agent")
            comment += f" (previous pay_to_agent_user_id {_cell(r['ICM pay_to_agent_user_id']) or 'NULL'})"
        grp = groups.setdefault((tuple(sets.items()), tuple(where)), {"labels": labels, "policies": []})
        grp["policies"].append((pol_uuid, comment))
        written += 1

    lines = list(header)
    # Product-only changes first, then the ones with an agent; largest first
    ordered = sorted(groups.items(), key=lambda kv: (any(c != "product_id" for c, _ in kv[0][0]),
                                                     -len(kv[1]["policies"])))
    for i, ((sets_key, where_key), grp) in enumerate(ordered, start=1):
        policies = grp["policies"]
        lines.append(f"-- {i}. {'; '.join(grp['labels'])} ({len(policies)} {'policy' if len(policies) == 1 else 'policies'})")
        lines.append("UPDATE policies")
        lines.append("SET " + ",\n    ".join(f"{col} = '{val}'" for col, val in sets_key))
        lines.append(f"WHERE agency_id = {int(agency_id)}")
        lines.extend(f"  AND {w}" for w in where_key)
        lines.append("  AND uuid IN (")
        for j, (pol_uuid, comment) in enumerate(policies, start=1):
            lines.append(f"    '{pol_uuid}'{',' if j < len(policies) else ''}  -- {comment}")
        lines.append("  );")
        lines.append(f"-- expect: UPDATE {len(policies)}")
        lines.append("")
    if skipped_lines:
        lines += ["-- Not in the UPDATEs above (fix by hand, see the Reason column in the Excel):", *skipped_lines, ""]
    lines += ["-- Check the row counts above, then:", "-- COMMIT;   (or ROLLBACK;)", ""]
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return os.path.abspath(out_path), written, len(groups), skipped


def write_update_sql(report: pd.DataFrame, agency_id: int, out_path: str) -> Tuple[str, int, int, int]:
    """Fixes for the unmatched (No) fields: product_id, writing_agent_user_id, pay_to_agent_user_id."""
    rows = report[report["Result"].isin(RESULT_UNMATCHED)]
    header = _sql_header(
        "Policy master corrections from the commission upload file (product / writing agent / pay-to agent)",
        agency_id,
        ["Source of truth: the sheet (normalized product; highest-order person = writing agent and pay-to agent).",
         "Review and Duplicate user policies are not here (see the Excel / duplicate user SQL)."],
    )
    fields = {"product": (ST_NO, "Target product_id"), "wa": (ST_NO, "_target_wa"), "pt": (ST_NO, "_target_pt")}
    return _write_updates(rows, fields, header, agency_id, out_path)


def _writing_agent_in_update_sql(rows: pd.DataFrame) -> pd.Series:
    """True where the update SQL changes the writing agent (and so pay-to as well)."""
    return (rows["Writing agent match"] == ST_NO) & (rows["_target_wa"].astype(str).str.strip() != "")


def write_duplicate_user_sql(report: pd.DataFrame, agency_id: int, out_path: str) -> Tuple[str, int, int, int]:
    """Fixes for Duplicate user fields: point the policy at the file agent's user record."""
    rows = report[report["Duplicate user"].astype(str).str.strip() != ""].copy()
    # The update SQL already sets pay-to on policies whose writing agent it changes
    rows.loc[_writing_agent_in_update_sql(rows), "Pay-to agent match"] = ST_YES
    header = _sql_header(
        "Duplicate user records: same person by name / agent code, but ICM points at another user uuid",
        agency_id,
        ["Each UPDATE points the policy at the user record found for the sheet's agent code / name.",
         "Before running, confirm that user record is the right one (the other may need merging or deactivating)."],
    )
    fields = {"wa": (ST_DUP, "_dup_wa"), "pt": (ST_DUP, "_dup_pt")}
    return _write_updates(rows, fields, header, agency_id, out_path)


def sql_status(report: pd.DataFrame) -> pd.Series:
    def _one(r) -> str:
        parts = []
        wa_changes = r["Writing agent match"] == ST_NO and bool(_cell(r["_target_wa"]))
        for key, (status_col, target_col, db_col, _old, label) in _SQL_FIELDS.items():
            st = r[status_col]
            if key == "pt" and wa_changes:
                parts.append(f"{db_col} (update SQL, set with the writing agent)")
                continue
            if st == ST_NO and r["Result"] in RESULT_UNMATCHED:
                parts.append(f"{db_col} (update SQL)" if _cell(r[target_col]) else f"{label}: no SQL")
            elif st == ST_DUP:
                dup_col = "_dup_wa" if key == "wa" else "_dup_pt"
                parts.append(f"{db_col} (duplicate user SQL)" if _cell(r[dup_col]) else f"{label}: no SQL")
        return "; ".join(parts)
    return report.apply(_one, axis=1) if not report.empty else pd.Series(dtype=str)


# --------------------------------------------------------------------------------------------
# Excel
# --------------------------------------------------------------------------------------------
def sheet_rows(report: pd.DataFrame, sheet: str) -> pd.DataFrame:
    if report.empty:
        return pd.DataFrame(columns=REPORT_COLS)
    if sheet == RESULT_REVIEW:
        mask = report["Review"].astype(str).str.strip() != ""
    elif sheet == SHEET_DUPLICATE:
        mask = report["Duplicate user"].astype(str).str.strip() != ""
    else:
        mask = report["Result"] == sheet
    return report[mask][REPORT_COLS]


def write_excel(report: pd.DataFrame, out_path: str, extra_summary: List[Tuple[str, object]]) -> str:
    notes = {
        RESULT_MATCHED: "Product, writing agent and pay-to agent match ICM (or could not be compared).",
        RESULT_PRODUCT: "Only the product differs. See the update SQL.",
        RESULT_AGENT: "The writing agent differs (pay-to may too); product matches. See the update SQL.",
        RESULT_PAY_TO: "Only the pay-to agent differs. See the update SQL.",
        RESULT_BOTH: "The product and an agent (writing and/or pay-to) differ. See the update SQL.",
        RESULT_REVIEW: "Every policy with several products, or different writing agents across bands, "
                       "in the file (any result). Each was compared with ICM; no SQL.",
        SHEET_DUPLICATE: "Every policy whose agent is the same person in ICM but under another user uuid "
                         "(any result). See the duplicate user SQL.",
        RESULT_NOT_CHECKED: "Not found, ambiguous, failed the statement check, or nothing to compare.",
    }
    summary = [{"Sheet": s, "Policies": len(sheet_rows(report, s)), "Note": notes[s]} for s in RESULT_SHEETS]
    summary += [{"Sheet": k, "Policies": v, "Note": ""} for k, v in extra_summary]
    sheets = {"Summary": pd.DataFrame(summary), "All policies": report[REPORT_COLS]}
    for s in RESULT_SHEETS:
        sheets[s] = sheet_rows(report, s)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        for name, frame in sheets.items():
            frame.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            ws.freeze_panes = "A2"
            if not frame.empty:
                ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(frame.columns, start=1):
                width = 80 if col in ("Reason", "Note") else min(42, max(14, len(str(col)) + 2))
                ws.column_dimensions[ws.cell(1, i).column_letter].width = width
    return os.path.abspath(out_path)


# --------------------------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TRUTH_SHEETS_DIR = os.path.join(SCRIPT_DIR, "Truth+Sheets")


def resolve_norm_path(given: Optional[str]) -> Optional[str]:
    """The given path (as is, then relative to this script), else the newest
    'Normalised Product Name*.xlsx' in Truth+Sheets. Says which one is used when it falls back."""
    if given:
        for cand in (given, os.path.join(SCRIPT_DIR, given)):
            if os.path.isfile(cand):
                return cand
        print(f"⚠️ Normalization file not found: '{given}'")
    if os.path.isdir(TRUTH_SHEETS_DIR):
        found = sorted(
            (os.path.join(TRUTH_SHEETS_DIR, f) for f in os.listdir(TRUTH_SHEETS_DIR)
             if f.lower().startswith(("normalised product name", "normalized product name"))
             and f.lower().endswith((".xlsx", ".xls", ".csv")) and not f.startswith("~$")),
            key=os.path.getmtime,
        )
        if found:
            print(f"   ↪ Using '{found[-1]}' from Truth+Sheets instead.")
            return found[-1]
    return None


def apply_policy_mapping(df: pd.DataFrame, pol_col: str, path: str) -> int:
    """Replace file numbers with 'Processed Policy Number' from the mapping file (as the validator)."""
    df_map = pd.read_excel(path) if path.endswith((".xlsx", ".xls")) else pd.read_csv(path)
    map_pol = _find_col(df_map, ("policy no", "policy number", "policy", "policyno"))
    map_proc = _find_col(df_map, ("processed policy number", "processed_policy_number"))
    if not map_pol or not map_proc:
        print("   ⚠️ Mapping file needs 'Policy No' and 'Processed Policy Number'. Skipped.")
        return 0
    m = df_map[[map_pol, map_proc]].astype(str).apply(lambda s: s.str.replace("'", "", regex=False).str.strip())
    m = m[~m[map_proc].isin(("", "nan"))]
    mapped = df[pol_col].map(dict(zip(m[map_pol], m[map_proc])))
    mask = mapped.notna()
    df.loc[mask, pol_col] = mapped[mask]
    df.loc[mask, "_is_mapped"] = True
    return int(mask.sum())


def main() -> int:
    parser = argparse.ArgumentParser(description="Check policy product and writing agent against ICM (read-only).")
    parser.add_argument("file_path", nargs="?", default=None, help="Upload file or folder (same as --file)")
    parser.add_argument("--file", type=str, help="Commission upload file or folder (CSV/Excel)")
    parser.add_argument("--norm-file", type=str, help="Product normalization table (default NORM_FILE_PATH)")
    parser.add_argument("--agent-roster", type=str, help="Agent roster to fill blank Agent IDs (default AGENT_ROSTER_PATH)")
    parser.add_argument("--policy-mapping", type=str, help="Recovered policies mapping file (applied without asking)")
    parser.add_argument("--env-file", type=str, default=".env")
    parser.add_argument("--output-dir", type=str, default="pipeline_output/policy_product_agent_check")
    parser.add_argument("--agency-id", type=int, default=5)
    args = parser.parse_args()

    load_env_file(args.env_file, override=True)
    agency_id = int(os.getenv("AGENCY_ID", args.agency_id))
    input_file = args.file or args.file_path or os.getenv("UPLOAD_FILE_PATH")
    if not input_file or not os.path.exists(input_file):
        print("❌ Input file not found. Pass --file or set UPLOAD_FILE_PATH in .env.")
        return 1

    print("==========================================================")
    print("   POLICY PRODUCT + WRITING AGENT CHECK (read-only)       ")
    print("==========================================================")
    print(f"📖 Input: {input_file}")
    print(f"🏢 Agency ID: {agency_id}")

    db_mgr = DatabaseManager()
    if not db_mgr.connect():
        print("❌ Database connection failed; nothing to check.")
        return 1

    norm_path = resolve_norm_path(args.norm_file or os.getenv("NORM_FILE_PATH"))
    if not norm_path:
        print("❌ Product normalization table not found. Pass --norm-file, fix NORM_FILE_PATH in .env, "
              f"or put 'Normalised Product Name*.xlsx' in '{TRUTH_SHEETS_DIR}'. Without it every sheet "
              "product (e.g. 'Humana MAPD 2026*') would be compared un-normalized.")
        db_mgr.close()
        return 1
    norm_dict = load_product_normalization(norm_path)
    if not norm_dict:
        print(f"❌ No mappings read from '{norm_path}'. It needs a 'Product' column and a "
              "'New Product Name' column.")
        db_mgr.close()
        return 1
    print(f"📖 Product normalization: {len(norm_dict):,} mappings from '{norm_path}'")

    df = load_file(input_file)
    print(f"📄 Loaded {len(df):,} rows.")
    cols = {
        "policy": _find_col(df, POLICY_COLS),
        "product": _find_col(df, PRODUCT_COLS),
        "from_month": _find_col(df, ("from month", "from_month", "month", "month from", "month_from")),
        "seq": _find_col(df, ("sequence", "seq")),
        "agent_id": _find_col(df, ("agent id", "agent_id", "agentid")),
        "agent_name": next((c for c in df.columns if "agent name" in str(c).strip().lower()
                            or str(c).strip().lower() == "agent_name"), None),
        "contract": _find_col(df, ("contract", "level", "role")),
    }
    if not cols["policy"]:
        print("❌ No policy number column in the file.")
        return 1
    df[cols["policy"]] = df[cols["policy"]].astype(str).str.replace("'", "", regex=False).str.strip()
    df["_is_mapped"] = False

    map_path = args.policy_mapping or os.getenv("POLICY_MAPPING_PATH")
    if args.policy_mapping and os.path.exists(map_path):
        n = apply_policy_mapping(df, cols["policy"], map_path)
        print(f"🔄 Policy mapping: {n:,} row(s) replaced from '{map_path}'")

    roster_path = args.agent_roster or os.getenv("AGENT_ROSTER_PATH")
    if roster_path and os.path.exists(roster_path) and cols["agent_name"]:
        roster = load_agent_roster(roster_path)
        if not cols["agent_id"]:
            df["Agent ID"] = ""
            cols["agent_id"] = "Agent ID"
        blank = df[cols["agent_id"]].apply(lambda v: not _cell(v))
        keys = df[cols["agent_name"]].apply(lambda v: " ".join(_cell(v).lower().split()))
        filled = blank & keys.isin(roster.keys())
        df.loc[filled, cols["agent_id"]] = keys[filled].map(roster)
        print(f"📖 Agent roster: filled {int(filled.sum()):,} blank Agent ID(s)")

    df = df.drop_duplicates().reset_index(drop=True)
    held = 0
    if cols["product"]:
        ovr = df[cols["product"]].apply(is_override_product)
        held = int(df.loc[ovr, cols["policy"]].nunique())
        df = df[~ovr].reset_index(drop=True)
        if held:
            print(f"⏸️  Override (OVR) rows set aside: {held:,} policy(ies) (not checked, same as the validator).")

    # Same month bands for everyone on a policy (as the validator does before Stage 1). Without it a
    # person with one 13-0 row next to others with 13-72 and 73-0 looks missing from month 73.
    if cols["product"]:
        df[cols["product"]] = df[cols["product"]].fillna("")  # a blank product must not drop the row
    rows_before = len(df)
    df, _ = fix_inclusive_month_band_overlaps(df)
    df, band_summary = normalize_year_bands(df)
    print(f"📐 Month bands normalized: {band_summary.get('groups_touched', 0):,} policy group(s) re-sliced "
          f"({rows_before:,} -> {len(df):,} rows)")

    run_ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = os.path.join(args.output_dir, f"v{run_ts}")
    os.makedirs(os.path.join(run_dir, "input"), exist_ok=True)
    out_dir = os.path.join(run_dir, "output")
    os.makedirs(out_dir, exist_ok=True)
    archive_upload_input(input_file, os.path.join(run_dir, "input"))

    try:
        report = check_policies(df, cols, norm_dict, db_mgr, agency_id)
    finally:
        db_mgr.close()
    report["SQL"] = sql_status(report)

    sql_path, n_sql, n_stmt, n_skip = write_update_sql(
        report, agency_id, os.path.join(out_dir, f"policy_product_agent_update_{run_ts}.sql"))
    dup_path, n_dup, n_dup_stmt, n_dup_skip = write_duplicate_user_sql(
        report, agency_id, os.path.join(out_dir, f"policy_duplicate_user_update_{run_ts}.sql"))
    xlsx_path = write_excel(
        report,
        os.path.join(out_dir, f"policy_product_agent_check_{run_ts}.xlsx"),
        [("Override policies set aside", held),
         ("Update SQL: policies updated", n_sql),
         ("Update SQL: UPDATE statements", n_stmt),
         ("Update SQL: unmatched policies with no SQL", n_skip),
         ("Duplicate user SQL: policies updated", n_dup),
         ("Duplicate user SQL: UPDATE statements", n_dup_stmt),
         ("Duplicate user SQL: policies with no SQL", n_dup_skip)],
    )

    print("\n----------------------------------------------------------")
    print("RESULT (policies)")
    print("----------------------------------------------------------")
    for s in RESULT_SHEETS:
        print(f"   {s:<30} - {len(sheet_rows(report, s)):,}")
    print(f"   {'Update SQL policies':<30} - {n_sql:,} in {n_stmt:,} UPDATE(s) (no SQL: {n_skip:,})")
    print(f"   {'Duplicate user SQL policies':<30} - {n_dup:,} in {n_dup_stmt:,} UPDATE(s) (no SQL: {n_dup_skip:,})")
    print(f"\n 📁 Excel             : {xlsx_path}")
    print(f" 📁 Update SQL        : {sql_path} (not executed)")
    print(f" 📁 Duplicate user SQL: {dup_path} (not executed)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
