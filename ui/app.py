"""
Commission Validators UI

One command:
    streamlit run ui/app.py

Wraps validate_policy_commission_db.py and validate_apl_vs_db_after_import.py.
Uses .env for DB/API secrets (never edited in the UI).
"""

from __future__ import annotations

import html
import os
import time
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from dotenv import dotenv_values

from runner import (
    APL_ARTIFACT_PATTERNS,
    DB_ARTIFACT_PATTERNS,
    PRODUCT_AGENT_ARTIFACT_PATTERNS,
    PRODUCT_AGENT_OUTPUT_ROOT,
    REPO_ROOT,
    build_apl_argv,
    build_db_post_argv,
    build_db_validate_argv,
    build_product_agent_argv,
    gate_has_work,
    list_artifacts,
    parse_gate_hints,
    run_command,
    save_uploaded_file,
    stdin_decline_post,
)

st.set_page_config(
    page_title="Commission Validators",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _inject_layout_css() -> None:
    """Page padding and log styling. Scrolling is left to Streamlit: forcing height / overflow
    on several nested containers made the page stop scrolling."""
    st.markdown(
        """
<style>
  .block-container {
    padding-top: 1.25rem !important;
    padding-bottom: 4rem !important;
    max-width: 1100px !important;
    overflow: visible !important;
  }
  /* Scrollable run logs — keep the rest of the UI reachable without browser zoom */
  pre.ui-log-scroll {
    max-height: min(55vh, 560px) !important;
    overflow: auto !important;
    /* pre: honour \n line breaks; word-break so long paths wrap instead of scroll */
    white-space: pre-wrap !important;
    word-break: break-all !important;
    font-family: "SFMono-Regular", Consolas, "Liberation Mono", Menlo, monospace !important;
    font-size: 0.78rem !important;
    line-height: 1.5 !important;
    background: #0d1117 !important;
    color: #e6edf3 !important;
    padding: 0.9rem 1.1rem !important;
    border-radius: 0.5rem !important;
    border: 1px solid #30363d !important;
    margin: 0 !important;
    tab-size: 4 !important;
  }
  /* Section divider lines (====, ----) render lighter so they don't dominate */
  pre.ui-log-scroll {
    letter-spacing: 0.01em !important;
  }
</style>
        """,
        unsafe_allow_html=True,
    )


def _env_defaults() -> dict:
    env_path = REPO_ROOT / ".env"
    if env_path.is_file():
        return {k: (v or "") for k, v in dotenv_values(env_path).items()}
    return {}


def _init_state():
    defaults = {
        "db_log": "",
        "db_result": None,
        "db_output_dir": None,
        "db_file_path": None,
        "db_cancel": False,
        "db_running": False,
        "post_log": "",
        "post_result": None,
        "apl_log": "",
        "apl_result": None,
        "apl_output_dir": None,
        "apl_file_path": None,
        "apl_cancel": False,
        "apl_running": False,
        "pa_log": "",
        "pa_result": None,
        "pa_cancel": False,
        "pa_running": False,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _download_buttons(artifacts: List[Path], key_prefix: str):
    if not artifacts:
        st.info("No report files found yet.")
        return
    cols = st.columns(2)
    for i, path in enumerate(artifacts):
        try:
            data = path.read_bytes()
        except OSError as e:
            cols[i % 2].warning(f"Could not read {path.name}: {e}")
            continue
        cols[i % 2].download_button(
            label=f"⬇️ {path.name}",
            data=data,
            file_name=path.name,
            mime="application/octet-stream",
            key=f"{key_prefix}_{path.name}_{i}",
        )


def _save_optional_upload(uploaded, label: str) -> Optional[str]:
    if uploaded is None:
        return None
    path = save_uploaded_file(uploaded, run_id=f"opt_{label}_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
    return str(path)


def _sidebar_common(env: dict) -> dict:
    st.sidebar.header("Shared settings")
    st.sidebar.caption("Secrets come from `.env` (not shown here).")
    agency_id = st.sidebar.number_input(
        "Agency ID",
        min_value=1,
        value=int(env.get("AGENCY_ID") or 5),
        step=1,
    )
    env_file = st.sidebar.text_input("Env file", value=".env")
    st.sidebar.markdown("---")
    st.sidebar.markdown(
        "**Safety**\n\n"
        "- Mismatch delete uses API `DELETE /api/v1/policy/commission/{uuid}` after confirm.\n"
        "- POST recreate only runs after you confirm in Tab 1.\n"
        "- Use Tab 2 after updates are complete."
    )
    return {"agency_id": int(agency_id), "env_file": env_file}


LOG_MAX_CHARS = 80000
# Kept short: the log is an iframe, and the mouse wheel over it scrolls the log, not the page.
LOG_BOX_HEIGHT = 360


def _log_tail(text: str) -> str:
    """Last LOG_MAX_CHARS of the log, cut at a line start so no line is half shown."""
    if not text or len(text) <= LOG_MAX_CHARS:
        return text or ""
    tail = text[-LOG_MAX_CHARS:]
    nl = tail.find("\n")
    return "… (earlier lines trimmed)\n" + (tail[nl + 1:] if nl >= 0 else tail)


def _render_log(placeholder, text: str):
    """Show the log in a scrolling dark box that stays pinned to the newest line.

    Rendered in a components iframe, not st.markdown: markdown ends an HTML block at
    the first blank line (the rest of the log was parsed as markdown, so ==== became
    headings and | became tables) and strips <script>, so auto-scroll never ran.
    """
    body = html.escape(_log_tail(text) or "(waiting for output…)")
    doc = f"""<!doctype html><html><head><meta charset="utf-8"><style>
html,body{{margin:0;height:100%;background:#0d1117;}}
pre{{box-sizing:border-box;height:100%;margin:0;overflow:auto;white-space:pre-wrap;
word-break:break-word;font-family:SFMono-Regular,Consolas,"Liberation Mono",Menlo,monospace;
font-size:12.5px;line-height:1.5;color:#e6edf3;background:#0d1117;padding:12px 16px;
border:1px solid #30363d;border-radius:8px;tab-size:4;}}
</style></head><body><pre id="log">{body}</pre><script>
var el=document.getElementById("log");el.scrollTop=el.scrollHeight;
</script></body></html>"""
    with placeholder.container():
        components.html(doc, height=LOG_BOX_HEIGHT, scrolling=False)


def _make_throttled_on_line(buf: List[str], state_key: str, log_box, every_n: int = 25, every_s: float = 0.75):
    """Append lines always; refresh the UI log only periodically (keeps UI responsive).

    replace=True (Stage 2 progress bar) overwrites the last line instead of adding one.
    """
    state = {"n": 0, "last": 0.0}

    def on_line(line: str, replace: bool = False):
        if replace and buf:
            buf[-1] = line
        else:
            buf.append(line)
        st.session_state[state_key] = "\n".join(buf)
        state["n"] += 1
        now = time.time()
        if state["n"] == 1 or state["n"] % every_n == 0 or (now - state["last"]) >= every_s:
            state["last"] = now
            _render_log(log_box, st.session_state[state_key])

    return on_line


def tab_db_validation(shared: dict, env: dict):
    st.subheader("1 · Validate against DB")
    st.markdown(
        "Upload a commission sheet, run Stage 1 + Stage 2 validation, review reports, "
        "then optionally POST recreate (after manual DELETE if needed)."
    )

    uploaded = st.file_uploader(
        "Commission upload (CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        key="db_upload",
    )

    with st.expander("Optional mapping files", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            rate_upload = st.file_uploader("Rate sheet", type=["xlsx", "xls", "csv"], key="rate_up")
            rate_path = st.text_input("Rate sheet path", value=env.get("RATE_SHEET_PATH") or "", key="rate_path")
            norm_upload = st.file_uploader("Norm file", type=["xlsx", "xls", "csv"], key="norm_up")
            norm_path = st.text_input("Norm file path", value=env.get("NORM_FILE_PATH") or "", key="norm_path")
        with c2:
            roster_upload = st.file_uploader("Agent roster", type=["xlsx", "xls", "csv"], key="roster_up")
            roster_path = st.text_input(
                "Agent roster path", value=env.get("AGENT_ROSTER_PATH") or "", key="roster_path"
            )
            mapping_upload = st.file_uploader("Policy mapping", type=["xlsx", "xls", "csv"], key="map_up")
            mapping_path = st.text_input(
                "Policy mapping path", value=env.get("POLICY_MAPPING_PATH") or "", key="map_path"
            )

    oc1, oc2, oc3 = st.columns(3)
    with oc1:
        dry_run = st.checkbox("Dry run (no live DB)", value=False, key="db_dry")
    with oc2:
        skip_normalize = st.checkbox("Skip normalize", value=False, key="db_skip_norm")
    with oc3:
        tolerance = st.number_input("Tolerance", min_value=0.0, value=0.02, step=0.01, key="db_tol")

    log_box = st.empty()
    status_box = st.empty()

    run_col, cancel_col = st.columns([3, 1])
    run_clicked = run_col.button("▶ Run validation", type="primary", use_container_width=True, key="db_run")
    cancel_clicked = cancel_col.button("⏹ Cancel", use_container_width=True, key="db_cancel_btn")

    if cancel_clicked:
        st.session_state.db_cancel = True

    if run_clicked:
        if uploaded is None:
            st.error("Upload a commission CSV or Excel file.")
        else:
            saved = save_uploaded_file(uploaded)
            file_path = str(saved)
            st.session_state.db_file_path = file_path
            st.session_state.db_cancel = False
            st.session_state.db_running = True
            st.session_state.db_log = ""
            st.session_state.db_result = None
            st.session_state.post_result = None
            st.session_state.post_log = ""

            rate = _save_optional_upload(rate_upload, "rate") or (rate_path.strip() or None)
            norm = _save_optional_upload(norm_upload, "norm") or (norm_path.strip() or None)
            roster = _save_optional_upload(roster_upload, "roster") or (roster_path.strip() or None)
            mapping = _save_optional_upload(mapping_upload, "mapping") or (mapping_path.strip() or None)

            argv = build_db_validate_argv(
                file_path,
                agency_id=shared["agency_id"],
                tolerance=float(tolerance),
                dry_run=dry_run,
                skip_normalize=skip_normalize,
                rate_sheet=rate,
                norm_file=norm,
                agent_roster=roster,
                policy_mapping=mapping,
                env_file=shared["env_file"],
            )

            status_box.info(
                "Running validation (writes delete SQL; answers n to skip POST)…"
            )
            buf: List[str] = []
            on_line = _make_throttled_on_line(buf, "db_log", log_box)

            result = run_command(
                argv,
                on_line=on_line,
                cancel_check=lambda: bool(st.session_state.get("db_cancel")),
                stdin_text=stdin_decline_post(),
            )
            _render_log(log_box, st.session_state.get("db_log") or "\n".join(buf))
            st.session_state.db_result = result
            st.session_state.db_output_dir = result.output_dir
            st.session_state.db_running = False
            if result.exit_code == 0:
                status_box.success(f"Validation finished (exit 0). Output: `{result.output_dir}`")
            elif result.exit_code == -1:
                status_box.warning("Run cancelled.")
            else:
                status_box.error(f"Validation exited with code {result.exit_code}.")

    if st.session_state.db_log:
        # Keep the last log in the same box after reruns (download clicks etc.)
        if not run_clicked:
            _render_log(log_box, st.session_state.db_log)
        with st.expander("Copy full console log", expanded=False):
            st.code(_log_tail(st.session_state.db_log), language="text")

    result = st.session_state.db_result
    if result and result.output_dir:
        st.markdown("### Reports")
        st.caption(f"Output folder: `{result.output_dir}`")
        artifacts = list_artifacts(result.output_dir, DB_ARTIFACT_PATTERNS)
        # Collapsed so the update gate below stays close to the log.
        with st.expander(f"Download reports ({len(artifacts)} files)", expanded=False):
            _download_buttons(artifacts, "db_art")

        hints = parse_gate_hints(result.log_text or "")
        st.markdown("---")
        st.markdown("### Update gate (optional API DELETE + POST recreate)")
        if gate_has_work(hints) is False:
            blocked = hints.get("blocked") or 0
            st.success(
                "Nothing to delete or post: every rule in the file already matches the DB, "
                "or was set aside in the reports."
            )
            if blocked:
                st.warning(
                    f"{blocked} rule(s) were held back because their split failed the checks. "
                    "See rejected_missing_user_uuid_payloads_*.json in the reports."
                )
            return
        st.info(
            "Mismatch delete uses `DELETE /api/v1/policy/commission/{uuid}`. "
            "`delete_commission_agency5.sql` is still generated with the UUID list."
        )
        delete_count = hints.get("mismatch_delete")
        if hints.get("missing") is not None or delete_count is not None:
            m1, m2, m3 = st.columns(3)
            m1.metric("Missing (no delete)", hints.get("missing") if hints.get("missing") is not None else "—")
            m2.metric(
                "Lines that will be deleted",
                delete_count if delete_count is not None else "—",
            )
            m3.metric(
                "Left in place (invalid)",
                hints.get("invalid_left_in_place") if hints.get("invalid_left_in_place") is not None else "—",
            )
        else:
            st.caption("Gate counts not found in log — check unmatched report / delete SQL below.")

        post_mode = st.radio(
            "Update action",
            options=["skip", "missing_only", "with_mismatches"],
            format_func=lambda x: {
                "skip": "Skip update",
                "missing_only": "POST missing-in-DB only (no API delete)",
                "with_mismatches": (
                    f"API-DELETE {delete_count} line(s), then POST missing + mismatches"
                    if delete_count is not None
                    else "API-DELETE mismatches, then POST missing + mismatches"
                ),
            }[x],
            key="post_mode",
        )

        confirm_delete = False
        if post_mode == "with_mismatches":
            confirm_label = (
                f"I confirm API DELETE of {delete_count} line(s), then POST recreate"
                if delete_count is not None
                else "I confirm API DELETE of mismatch rules, then POST recreate"
            )
            confirm_delete = st.checkbox(confirm_label, key="confirm_delete_zero")

        post_log_box = st.empty()
        post_status = st.empty()
        post_clicked = st.button("Confirm update", type="primary", disabled=post_mode == "skip", key="post_go")
        if post_clicked:
            if post_mode == "with_mismatches" and not confirm_delete:
                st.error("Confirm API DELETE + POST before continuing.")
            elif not st.session_state.db_file_path:
                st.error("No input file from the validation run.")
            else:
                st.session_state.db_cancel = False
                rate = (st.session_state.get("rate_path") or "").strip() or None
                norm = (st.session_state.get("norm_path") or "").strip() or None
                roster = (st.session_state.get("roster_path") or "").strip() or None
                mapping = (st.session_state.get("map_path") or "").strip() or None
                argv = build_db_post_argv(
                    st.session_state.db_file_path,
                    mode=post_mode,
                    agency_id=shared["agency_id"],
                    # 0 is a valid tolerance: fall back to 0.02 only when no value was set
                    tolerance=float(0.02 if st.session_state.get("db_tol") is None else st.session_state["db_tol"]),
                    dry_run=bool(st.session_state.get("db_dry")),
                    skip_normalize=bool(st.session_state.get("db_skip_norm")),
                    rate_sheet=rate,
                    norm_file=norm,
                    agent_roster=roster,
                    policy_mapping=mapping,
                    env_file=shared["env_file"],
                )
                post_status.info(f"Running POST recreate ({post_mode})…")
                buf: List[str] = []
                on_line = _make_throttled_on_line(buf, "post_log", post_log_box)

                post_result = run_command(
                    argv,
                    on_line=on_line,
                    cancel_check=lambda: bool(st.session_state.get("db_cancel")),
                )
                _render_log(post_log_box, st.session_state.get("post_log") or "\n".join(buf))
                st.session_state.post_result = post_result
                if post_result.output_dir:
                    st.session_state.db_output_dir = post_result.output_dir
                if post_result.exit_code == 0:
                    post_status.success(f"POST run finished. Output: `{post_result.output_dir}`")
                elif post_result.exit_code == -1:
                    post_status.warning("POST run cancelled.")
                else:
                    post_status.error(f"POST run exited with code {post_result.exit_code}.")

        if st.session_state.post_log:
            if not post_clicked:
                _render_log(post_log_box, st.session_state.post_log)
            with st.expander("Copy full POST console log", expanded=False):
                st.code(_log_tail(st.session_state.post_log), language="text")
            if st.session_state.post_result and st.session_state.post_result.output_dir:
                st.markdown("#### Post-run reports")
                _download_buttons(
                    list_artifacts(st.session_state.post_result.output_dir, DB_ARTIFACT_PATTERNS),
                    "post_art",
                )


def tab_apl_validation(shared: dict, env: dict):
    st.subheader("2 · Post-import APL vs DB")
    st.markdown(
        "Use **after** DB updates / POSTs are complete. "
        "Read-only check that DB commission values match the original APL file."
    )

    uploaded = st.file_uploader(
        "APL / commission file (CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        key="apl_upload",
    )
    exec_report = st.text_input("Optional execution report path", value="", key="apl_exec")

    c1, c2 = st.columns(2)
    with c1:
        dry_run = st.checkbox("Dry run", value=False, key="apl_dry")
    with c2:
        verbose = st.checkbox("Verbose", value=False, key="apl_verbose")

    log_box = st.empty()
    status_box = st.empty()
    run_col, cancel_col = st.columns([3, 1])
    run_clicked = run_col.button("▶ Run post-import validation", type="primary", use_container_width=True, key="apl_run")
    cancel_clicked = cancel_col.button("⏹ Cancel", use_container_width=True, key="apl_cancel_btn")

    if cancel_clicked:
        st.session_state.apl_cancel = True

    if run_clicked:
        if uploaded is None:
            st.error("Upload an APL / commission CSV or Excel file.")
        else:
            saved = save_uploaded_file(uploaded, run_id=f"apl_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
            file_path = str(saved)
            st.session_state.apl_file_path = file_path
            st.session_state.apl_cancel = False
            st.session_state.apl_running = True
            st.session_state.apl_log = ""
            st.session_state.apl_result = None

            argv = build_apl_argv(
                file_path,
                agency_id=shared["agency_id"],
                dry_run=dry_run,
                verbose=verbose,
                execution_report=(exec_report.strip() or None),
                env_file=shared["env_file"],
            )
            status_box.info("Running post-import APL validation…")
            buf: List[str] = []
            on_line = _make_throttled_on_line(buf, "apl_log", log_box)

            result = run_command(
                argv,
                on_line=on_line,
                cancel_check=lambda: bool(st.session_state.get("apl_cancel")),
            )
            _render_log(log_box, st.session_state.get("apl_log") or "\n".join(buf))
            st.session_state.apl_result = result
            st.session_state.apl_output_dir = result.output_dir
            st.session_state.apl_running = False
            if result.exit_code == 0:
                status_box.success(f"APL validation finished. Output: `{result.output_dir}`")
            elif result.exit_code == -1:
                status_box.warning("Run cancelled.")
            else:
                status_box.error(f"APL validation exited with code {result.exit_code}.")

    if st.session_state.apl_log:
        if not run_clicked:
            _render_log(log_box, st.session_state.apl_log)
        with st.expander("Copy full console log", expanded=False):
            st.code(_log_tail(st.session_state.apl_log), language="text")

    result = st.session_state.apl_result
    if result and result.output_dir:
        st.markdown("### Reports")
        st.caption(f"Output folder: `{result.output_dir}`")
        artifacts = list_artifacts(result.output_dir, APL_ARTIFACT_PATTERNS)
        if not artifacts:
            # APL may write under run_* folders — show any xlsx/csv in that dir
            artifacts = list_artifacts(result.output_dir, ["*.xlsx", "*.csv"])
        _download_buttons(artifacts, "apl_art")


PA_RESULT_SHEETS = (
    "Matched",
    "Product unmatched",
    "Writing agent unmatched",
    "Pay-to agent unmatched",
    "Both unmatched",
    "Needs review",
    "Duplicate user",
    "Not checked",
)


def _read_product_agent_report(output_dir: Optional[str]):
    """(sheets dict, xlsx path, [sql paths]) of the newest product/agent report in output_dir."""
    xlsx = list_artifacts(output_dir, ["policy_product_agent_check_*.xlsx"])
    sql = [
        found[-1]
        for found in (
            list_artifacts(output_dir, ["policy_product_agent_update_*.sql"]),
            list_artifacts(output_dir, ["policy_duplicate_user_update_*.sql"]),
        )
        if found
    ]
    if not xlsx:
        return None, None, sql
    try:
        sheets = pd.read_excel(xlsx[-1], sheet_name=None, dtype=str).copy()
    except Exception as e:  # file still open / damaged
        st.warning(f"Could not read {xlsx[-1].name}: {e}")
        sheets = None
    return sheets, xlsx[-1], sql


def tab_product_agent(shared: dict, env: dict):
    st.subheader("3 · Policy product + writing agent check")
    st.markdown(
        "Read-only. Normalizes each sheet product and checks that the ICM policy has the same "
        "**product**, **writing agent** and **pay-to agent** (both compared with the highest-order "
        "person on the sheet). Policies with several products or writing agents in the file are "
        "compared and flagged **Needs review**; same person under another user uuid is flagged "
        "**Duplicate user**. Writes an Excel, an update SQL for the unmatched fields and a separate "
        "duplicate user SQL. **The SQL is never run from here.**"
    )

    uploaded = st.file_uploader(
        "Commission upload (CSV / Excel)",
        type=["csv", "xlsx", "xls"],
        key="pa_upload",
    )
    with st.expander("Normalization / roster / mapping", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            norm_upload = st.file_uploader("Norm file", type=["xlsx", "xls", "csv"], key="pa_norm_up")
            norm_path = st.text_input("Norm file path", value=env.get("NORM_FILE_PATH") or "", key="pa_norm_path")
            roster_upload = st.file_uploader("Agent roster", type=["xlsx", "xls", "csv"], key="pa_roster_up")
            roster_path = st.text_input(
                "Agent roster path", value=env.get("AGENT_ROSTER_PATH") or "", key="pa_roster_path"
            )
        with c2:
            mapping_upload = st.file_uploader("Policy mapping", type=["xlsx", "xls", "csv"], key="pa_map_up")
            mapping_path = st.text_input("Policy mapping path (applied when set)", value="", key="pa_map_path")
        _np = norm_path.strip()
        if not norm_upload and _np and not (Path(_np).is_file() or (REPO_ROOT / _np).is_file()):
            st.warning(
                f"Norm file path not found: `{_np}`. The check will use `Truth+Sheets/Normalised Product "
                "Name*.xlsx` if present, otherwise it stops. Upload the sheet or fix NORM_FILE_PATH in `.env`."
            )
        elif not (norm_upload or _np):
            st.info("No norm file set: the check will use `Truth+Sheets/Normalised Product Name*.xlsx`.")

    log_box = st.empty()
    status_box = st.empty()
    run_col, cancel_col = st.columns([3, 1])
    run_clicked = run_col.button("▶ Run product + writing agent check", type="primary",
                                 use_container_width=True, key="pa_run")
    cancel_clicked = cancel_col.button("⏹ Cancel", use_container_width=True, key="pa_cancel_btn")
    if cancel_clicked:
        st.session_state.pa_cancel = True

    if run_clicked:
        if uploaded is None:
            st.error("Upload a commission CSV or Excel file.")
        else:
            saved = save_uploaded_file(uploaded, run_id=f"pa_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
            st.session_state.pa_cancel = False
            st.session_state.pa_running = True
            st.session_state.pa_log = ""
            st.session_state.pa_result = None

            norm = _save_optional_upload(norm_upload, "pa_norm") or (norm_path.strip() or None)
            roster = _save_optional_upload(roster_upload, "pa_roster") or (roster_path.strip() or None)
            mapping = _save_optional_upload(mapping_upload, "pa_mapping") or (mapping_path.strip() or None)
            argv = build_product_agent_argv(
                str(saved),
                agency_id=shared["agency_id"],
                norm_file=norm,
                agent_roster=roster,
                policy_mapping=mapping,
                env_file=shared["env_file"],
            )
            status_box.info("Running product + writing agent check (read-only)…")
            buf: List[str] = []
            on_line = _make_throttled_on_line(buf, "pa_log", log_box)
            result = run_command(
                argv,
                on_line=on_line,
                cancel_check=lambda: bool(st.session_state.get("pa_cancel")),
                output_root=PRODUCT_AGENT_OUTPUT_ROOT,
            )
            _render_log(log_box, st.session_state.get("pa_log") or "\n".join(buf))
            st.session_state.pa_result = result
            st.session_state.pa_running = False
            if result.exit_code == 0:
                status_box.success(f"Check finished. Output: `{result.output_dir}`")
            elif result.exit_code == -1:
                status_box.warning("Run cancelled.")
            else:
                status_box.error(f"Check exited with code {result.exit_code}. See the log.")

    if st.session_state.pa_log:
        if not run_clicked:
            _render_log(log_box, st.session_state.pa_log)
        with st.expander("Copy full console log", expanded=False):
            st.code(_log_tail(st.session_state.pa_log), language="text")

    result = st.session_state.pa_result
    if not (result and result.output_dir and result.exit_code == 0):
        return

    sheets, xlsx_path, sql_paths = _read_product_agent_report(result.output_dir)
    st.markdown("### Results")
    st.caption(f"Output folder: `{result.output_dir}`")
    if sheets:
        st.caption("Needs review and Duplicate user are flags: a policy there also has its own result.")
        metric_cols = st.columns(4) + st.columns(4)
        for col, name in zip(metric_cols, PA_RESULT_SHEETS):
            df = sheets.get(name)
            n = 0 if df is None else int(df["Policy No (file)"].nunique()) if "Policy No (file)" in df.columns else len(df)
            col.metric(name, f"{n:,}")

        view_tabs = st.tabs(list(PA_RESULT_SHEETS) + ["All policies", "Summary"])
        for vt, name in zip(view_tabs, list(PA_RESULT_SHEETS) + ["All policies", "Summary"]):
            with vt:
                df = sheets.get(name)
                if df is None or df.empty:
                    st.info("No policies in this group.")
                    continue
                query = st.text_input("Filter (policy no, product, agent…)", key=f"pa_filter_{name}")
                if query.strip():
                    q = query.strip().lower()
                    mask = df.fillna("").astype(str).apply(lambda r: q in " ".join(r).lower(), axis=1)
                    df = df[mask]
                st.caption(f"{len(df):,} row(s)")
                st.dataframe(df, use_container_width=True, hide_index=True)

    for sql_path in sql_paths:
        try:
            sql_text = sql_path.read_text(encoding="utf-8")
        except OSError as e:
            sql_text = f"-- could not read {sql_path.name}: {e}"
        n_updates = sql_text.count("UPDATE policies")
        title = "Duplicate user SQL" if "duplicate_user" in sql_path.name else "Update SQL"
        with st.expander(f"{title} ({n_updates:,} UPDATE statement(s), not executed)", expanded=False):
            st.caption("Review before running. Each UPDATE also checks the current value in its WHERE clause.")
            st.code(_log_tail(sql_text), language="sql")

    st.markdown("### Downloads")
    _download_buttons(list_artifacts(result.output_dir, PRODUCT_AGENT_ARTIFACT_PATTERNS), "pa_art")


def main():
    _init_state()
    _inject_layout_css()
    env = _env_defaults()
    st.title("Commission Validators")
    st.caption(
        "Local UI for `validate_policy_commission_db.py`, `validate_apl_vs_db_after_import.py` "
        "and `validate_policy_product_agent.py`. "
        f"Repo: `{REPO_ROOT}`"
    )

    shared = _sidebar_common(env)
    tab1, tab2, tab3 = st.tabs(
        ["DB validation + POST gate", "Post-import APL validation", "Product + writing agent check"]
    )
    with tab1:
        tab_db_validation(shared, env)
    with tab2:
        tab_apl_validation(shared, env)
    with tab3:
        tab_product_agent(shared, env)


if __name__ == "__main__":
    main()
