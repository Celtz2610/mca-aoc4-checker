"""Streamlit web app for checking MCA Master Data & AOC-4 filing status.

Two modes built in:
  1. Free MCA V3 Guided Tracker (₹0 cost) — works side-by-side with your own
     normal (non-CA) MCA login. Copy CIN -> complete CAPTCHA on MCA -> paste
     the results table -> auto-parses AOC-4/MGT-7/7A status by FY -> downloads
     a formatted Excel (.xlsx) workbook with Resume support.
  2. Optional Licensed API Mode (FileSure) — paid pay-per-call automation for
     very large bulk batches.

Run locally:
    streamlit run streamlit_app.py

Deploy on Streamlit Community Cloud:
    Push to GitHub -> share.streamlit.io -> pick streamlit_app.py
"""

from __future__ import annotations

import os
import re
import tempfile
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st

import fetch_aoc4_status as core
import mca_parser as mca


DEFAULT_TARGET_FYS = ["FY 2023-24", "FY 2024-25", "FY 2025-26"]
FY_OPTIONS = [
    "FY 2020-21",
    "FY 2021-22",
    "FY 2022-23",
    "FY 2023-24",
    "FY 2024-25",
    "FY 2025-26",
    "FY 2026-27",
]

st.set_page_config(
    page_title="MCA AOC-4 Filing Status Tracker",
    page_icon="📊",
    layout="wide",
)


def _get_default_api_key() -> str:
    try:
        secret_key = st.secrets.get("FILESURE_API_KEY", "")
        if secret_key:
            return str(secret_key).strip()
    except Exception:
        pass
    core.load_dotenv(Path(__file__).resolve().parent / ".env")
    return os.environ.get("FILESURE_API_KEY", "").strip()


def _parse_pasted_cins(raw_text: str) -> tuple[list[str], list[dict[str, str]]]:
    tokens = [t.strip() for t in re.split(r"[\r\n,;]+", raw_text) if t.strip()]
    valid_cins: list[str] = []
    seen: set[str] = set()
    issues: list[dict[str, str]] = []

    for idx, token in enumerate(tokens, start=1):
        cleaned = re.sub(r"\s+", "", token).upper()
        if cleaned in seen:
            issues.append({
                "Row": str(idx),
                "Input Value": cleaned,
                "Issue Type": "Duplicate",
                "Details": "Skipped duplicate CIN.",
            })
            continue
        if core.LLPIN_REGEX.match(cleaned):
            issues.append({
                "Row": str(idx),
                "Input Value": cleaned,
                "Issue Type": "LLPIN (Not CIN)",
                "Details": "LLPs file Form 8/Form 11 rather than AOC-4; skipped.",
            })
            continue
        if not core.CIN_REGEX.match(cleaned):
            if core.CIN_LOOSE_REGEX.match(cleaned):
                issues.append({
                    "Row": str(idx),
                    "Input Value": cleaned,
                    "Issue Type": "Warning - Uncommon CIN",
                    "Details": "Matches 21-char pattern with uncommon company type code; kept in queue.",
                })
            else:
                issues.append({
                    "Row": str(idx),
                    "Input Value": cleaned,
                    "Issue Type": "Invalid CIN",
                    "Details": f"Expected 21-character Indian CIN (got length {len(cleaned)}).",
                })
                continue
        seen.add(cleaned)
        valid_cins.append(cleaned)

    return valid_cins, issues


def _read_uploaded_cins(uploaded_file) -> tuple[list[str], list[dict[str, str]], list[str]]:
    suffix = Path(uploaded_file.name).suffix.lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = Path(tmp.name)
    try:
        headers: list[str] = []
        if suffix == ".csv":
            headers = [str(c) for c in pd.read_csv(tmp_path, nrows=0).columns]
        elif suffix in {".xlsx", ".xlsm", ".xls"}:
            headers = [str(c) for c in pd.read_excel(tmp_path, nrows=0).columns]
        cins, issues = core.read_cin_input(tmp_path)
        return cins, issues, headers
    except ValueError:
        if suffix == ".csv":
            headers = [str(c) for c in pd.read_csv(tmp_path, nrows=0).columns]
        else:
            headers = [str(c) for c in pd.read_excel(tmp_path, nrows=0).columns]
        return [], [], headers
    finally:
        tmp_path.unlink(missing_ok=True)


def _read_uploaded_cins_col(uploaded_file, column_name: str) -> tuple[list[str], list[dict[str, str]]]:
    suffix = Path(uploaded_file.name).suffix.lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = Path(tmp.name)
    try:
        return core.read_cin_input(tmp_path, cin_column=column_name)
    finally:
        tmp_path.unlink(missing_ok=True)


def _build_api_excel_bytes(
    summaries: list[dict[str, Any]],
    history: list[dict[str, Any]],
    issues: list[dict[str, str]],
    demo: bool,
) -> bytes:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        out_path = Path(tmp.name)
    try:
        core.write_excel_report(out_path, summaries, history, issues, demo=demo)
        return out_path.read_bytes()
    finally:
        out_path.unlink(missing_ok=True)


def _init_tracker_state() -> None:
    st.session_state.setdefault("mca_queue", [])
    st.session_state.setdefault("mca_summaries", [])
    st.session_state.setdefault("mca_filings", [])
    st.session_state.setdefault("mca_issues", [])
    st.session_state.setdefault("mca_target_fys", list(DEFAULT_TARGET_FYS))


def _save_company_entry(
    cin: str,
    company_name: str,
    state: str,
    mca_status: str,
    filings: list[dict[str, str]],
    target_fys: list[str],
    record_status: str,
    notes: str,
) -> None:
    # Remove any prior record for this CIN if user re-saved it
    st.session_state["mca_summaries"] = [
        r for r in st.session_state["mca_summaries"] if r.get("CIN") != cin
    ]
    st.session_state["mca_filings"] = [
        r for r in st.session_state["mca_filings"] if r.get("CIN") != cin
    ]

    summary = mca.build_mca_summary_row(
        cin=cin,
        company_name=company_name,
        state=state,
        mca_status=mca_status,
        filings=filings,
        target_fys=target_fys,
        record_status=record_status,
        notes=notes,
    )
    st.session_state["mca_summaries"].append(summary)

    for f in filings:
        st.session_state["mca_filings"].append({
            "CIN": cin,
            "Company Name": company_name,
            "Financial Year": f["Financial Year"],
            "FY End / Event Date": f["FY End / Event Date"],
            "Form": f["Form"],
            "SRN": f["SRN"],
        })

    if cin in st.session_state["mca_queue"]:
        st.session_state["mca_queue"].remove(cin)


def render_free_mca_tracker() -> None:
    _init_tracker_state()

    st.success(
        "**₹0 Cost Mode** — Works with your normal (non-CA) MCA V3 login. "
        "No paid API key needed. Copy each CIN → solve the CAPTCHA on MCA → paste the results table here → download Excel!"
    )

    with st.sidebar:
        st.subheader("Financial Years to Track")
        selected_fys = st.multiselect(
            "Show AOC-4 status columns for:",
            options=FY_OPTIONS,
            default=st.session_state["mca_target_fys"],
        )
        if selected_fys:
            st.session_state["mca_target_fys"] = sorted(selected_fys)
        st.divider()
        st.link_button(
            "Open MCA Check Annual Filing Status V3",
            mca.MCA_ANNUAL_FILING_URL,
            width="stretch",
        )
        st.caption(
            "Log in once on mca.gov.in (40-min session). Searching a CIN has no CAPTCHA; "
            "clicking the company row pops up the Enter Captcha box."
        )
        if st.button("Clear All Tracker Data", width="stretch"):
            st.session_state["mca_queue"] = []
            st.session_state["mca_summaries"] = []
            st.session_state["mca_filings"] = []
            st.session_state["mca_issues"] = []
            st.rerun()

    target_fys = st.session_state["mca_target_fys"]

    # --- Step 1: Load CIN Queue (or Resume saved Excel) ---
    with st.expander(
        f"1. Load Your CIN List (or Resume Saved Excel) — {len(st.session_state['mca_queue'])} pending",
        expanded=not st.session_state["mca_queue"] and not st.session_state["mca_summaries"],
    ):
        t_upload, t_paste, t_resume = st.tabs([
            "Upload CSV / Excel",
            "Paste CINs",
            "Resume Previous Report (.xlsx)",
        ])

        with t_upload:
            up = st.file_uploader(
                "Upload a `.csv`, `.xlsx`, or `.xls` with your company CINs",
                type=["csv", "xlsx", "xlsm", "xls"],
                key="mca_cin_upload",
            )
            if up is not None:
                cins, issues, headers = _read_uploaded_cins(up)
                if not cins and not issues and headers:
                    col = st.selectbox("Select CIN column", options=headers, key="mca_cin_col")
                    if col:
                        cins, issues = _read_uploaded_cins_col(up, col)
                st.caption(f"Detected **{len(cins)}** unique valid CIN(s), **{len(issues)}** note(s).")
                if st.button("Load Uploaded CINs into Queue", type="primary", disabled=not cins):
                    done_set = {r.get("CIN") for r in st.session_state["mca_summaries"]}
                    st.session_state["mca_queue"] = [c for c in cins if c not in done_set]
                    st.session_state["mca_issues"] = issues
                    st.rerun()

        with t_paste:
            pasted = st.text_area(
                "Paste CINs (one per line or comma-separated)",
                height=120,
                placeholder="U17099GJ2023PTC146062\nL74110KA2013PLC096530",
                key="mca_cin_paste",
            )
            if st.button("Load Pasted CINs into Queue", type="primary", disabled=not pasted.strip()):
                cins, issues = _parse_pasted_cins(pasted)
                done_set = {r.get("CIN") for r in st.session_state["mca_summaries"]}
                st.session_state["mca_queue"] = [c for c in cins if c not in done_set]
                st.session_state["mca_issues"] = issues
                st.rerun()

        with t_resume:
            prev = st.file_uploader(
                "Upload a report downloaded from this app to continue where you left off",
                type=["xlsx"],
                key="mca_resume_upload",
            )
            if prev is not None and st.button("Resume From Workbook", type="primary"):
                sums, fils, f_years, pend = mca.load_resume_workbook(prev.getvalue())
                st.session_state["mca_summaries"] = sums
                st.session_state["mca_filings"] = fils
                if f_years:
                    st.session_state["mca_target_fys"] = sorted(f_years)
                done_set = {r.get("CIN") for r in sums}
                st.session_state["mca_queue"] = [c for c in pend if c not in done_set]
                st.success(f"Restored {len(sums)} completed company record(s) and {len(pend)} pending CIN(s).")
                st.rerun()

    # --- Step 2: Guided Entry Card ---
    queue: list[str] = st.session_state["mca_queue"]
    completed_count = len(st.session_state["mca_summaries"])
    total_count = completed_count + len(queue)

    if total_count > 0:
        pct = completed_count / total_count
        st.progress(pct, text=f"Progress: {completed_count} of {total_count} companies checked ({len(queue)} remaining)")

    st.subheader("2. Check Company & Paste MCA Table")

    current_cin = queue[0] if queue else ""
    if current_cin:
        top_l, top_r = st.columns([3, 1])
        with top_l:
            st.markdown(f"**Next CIN in queue ({completed_count + 1}/{total_count})** — click the copy icon:")
            st.code(current_cin, language=None)
        with top_r:
            st.write("")
            st.link_button("Open MCA V3", mca.MCA_ANNUAL_FILING_URL, width="stretch")
    else:
        st.info("Queue is empty — you can still add a company manually below, or load a list in Step 1.")

    with st.form("mca_entry_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns([2, 2, 1, 1])
        cin_input = c1.text_input("CIN", value=current_cin, placeholder="U17099GJ2023PTC146062")
        name_input = c2.text_input("Company Name (optional — auto-filled if copied)", placeholder="Auto-filled from paste")
        state_input = c3.text_input("State (optional)", placeholder="e.g. Gujarat")
        status_input = c4.selectbox("MCA Status", ["Active", "Active - Non-compliant", "Strike Off", "Under Liquidation", "Unknown"])

        raw_table = st.text_area(
            "Paste the results table from MCA V3 'Annual Filing Status' (Ctrl+A / select table → Ctrl+C → Ctrl+V)",
            height=150,
            placeholder=(
                "AB7966086\tAOC-4\t31/03/2025\n"
                "AC8600289\tAOC-4\t31/03/2026\n"
                "AB9193443\tMGT-7A\t31/03/2025\n"
                "N00946830\tAOC-4\t31/03/2024"
            ),
        )
        notes_input = st.text_input("Notes (optional)", placeholder="e.g. Extended AGM, pending processing...")

        b1, b2, b3 = st.columns(3)
        save_btn = b1.form_submit_button("Parse & Save Filing Status", type="primary", width="stretch")
        norec_btn = b2.form_submit_button("Mark: No Records / Not Filed", width="stretch")
        skip_btn = b3.form_submit_button("Skip This CIN", width="stretch")

    if save_btn or norec_btn or skip_btn:
        clean_cin = re.sub(r"\s+", "", cin_input).upper()
        if not clean_cin:
            st.error("Please enter a CIN first.")
        else:
            parsed_name = name_input.strip() or mca.extract_company_name_from_paste(raw_table)
            if skip_btn:
                _save_company_entry(
                    clean_cin, parsed_name, state_input.strip(), status_input,
                    [], target_fys, record_status="Skipped", notes=notes_input.strip(),
                )
                st.warning(f"Skipped `{clean_cin}`.")
                st.rerun()
            elif norec_btn:
                _save_company_entry(
                    clean_cin, parsed_name, state_input.strip(), status_input,
                    [], target_fys, record_status="No Records", notes=notes_input.strip(),
                )
                st.info(f"Marked `{clean_cin}` as No Records / Not Filed.")
                st.rerun()
            else:
                parsed_rows = mca.parse_mca_filing_table(raw_table)
                if not parsed_rows:
                    st.error(
                        "Couldn't detect any `(SRN, Form, DD/MM/YYYY)` rows in what you pasted. "
                        "Make sure you copied the SRN, EformName, and Financial Year End Date columns "
                        "— or click **Mark: No Records / Not Filed** if the company has no filings."
                    )
                else:
                    _save_company_entry(
                        clean_cin, parsed_name, state_input.strip(), status_input,
                        parsed_rows, target_fys, record_status="Checked", notes=notes_input.strip(),
                    )
                    aoc4_cnt = sum(1 for r in parsed_rows if mca.AOC4_FORM_REGEX.match(r["Form"]))
                    st.success(f"Saved `{clean_cin}`: **{len(parsed_rows)}** total filing(s), **{aoc4_cnt}** AOC-4 filing(s).")
                    st.rerun()

    # Quick Sample Demo button when empty
    if not st.session_state["mca_summaries"]:
        if st.button("Load 1 Sample Paste (Preview Only — Fake Data)"):
            sample_paste = (
                "Company/ LLP Name: SAMPLE PACKAGING PRIVATE LIMITED\n"
                "XY1234567\tAOC-4\t31/03/2026\n"
                "XY1234566\tAOC-4\t31/03/2025\n"
                "XY1234565\tMGT-7A\t31/03/2025\n"
                "XY1234564\tAOC-4\t31/03/2024\n"
            )
            sample_rows = mca.parse_mca_filing_table(sample_paste)
            _save_company_entry(
                "U99999MH2023PTC000001",
                "SAMPLE PACKAGING PRIVATE LIMITED [DEMO]",
                "Maharashtra",
                "Active",
                sample_rows,
                target_fys,
                record_status="Checked",
                notes="Sample preview row — click Clear All Tracker Data before real batch.",
            )
            st.rerun()

    # --- Step 3: Live Results & Excel Download ---
    summaries = st.session_state["mca_summaries"]
    all_filings = st.session_state["mca_filings"]
    issues = st.session_state["mca_issues"]

    if summaries or issues:
        st.divider()
        st.subheader("3. Results & Excel Download")

        aoc4_only = [f for f in all_filings if mca.AOC4_FORM_REGEX.match(f.get("Form", ""))]
        with_aoc4 = sum(1 for r in summaries if str(r.get("AOC-4 Overall", "")).startswith("Filed"))
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Companies Saved", len(summaries))
        m2.metric("With AOC-4 Filed", with_aoc4)
        m3.metric("Total AOC-4 Records", len(aoc4_only))
        m4.metric("Pending in Queue", len(queue))

        excel_bytes = mca.build_mca_excel_bytes(summaries, all_filings, target_fys, pending_cins=queue)
        st.download_button(
            label="Download Excel Report (.xlsx) — Includes Pending Queue for Resume",
            data=excel_bytes,
            file_name="mca_aoc4_status_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        tab_sum, tab_aoc4, tab_all, tab_pend = st.tabs([
            f"Summary ({len(summaries)})",
            f"AOC-4 Filings ({len(aoc4_only)})",
            f"All Filings ({len(all_filings)})",
            f"Pending ({len(queue)})",
        ])
        with tab_sum:
            if summaries:
                st.dataframe(pd.DataFrame(summaries), width="stretch", hide_index=True)
        with tab_aoc4:
            if aoc4_only:
                st.dataframe(pd.DataFrame(aoc4_only), width="stretch", hide_index=True)
            else:
                st.write("No AOC-4 filings saved yet.")
        with tab_all:
            if all_filings:
                st.dataframe(pd.DataFrame(all_filings), width="stretch", hide_index=True)
            else:
                st.write("No filings saved yet.")
        with tab_pend:
            if queue:
                st.dataframe(pd.DataFrame([{"Pending CIN": c} for c in queue]), width="stretch", hide_index=True)
            else:
                st.success("All queued CINs are complete!")

        if issues:
            with st.expander(f"Input Validation Notes ({len(issues)})"):
                st.dataframe(pd.DataFrame(issues), width="stretch", hide_index=True)


def render_api_mode() -> None:
    with st.sidebar:
        st.divider()
        mode = st.radio(
            "API Mode",
            options=["Demo Mode (Mock Data)", "FileSure Live / Sandbox Key"],
            index=0,
        )
        is_demo = mode.startswith("Demo")
        api_key = ""
        base_url = core.DEFAULT_BASE_URL
        delay_seconds = 0.3
        use_cache = True
        force_refresh = False

        if not is_demo:
            api_key = st.text_input(
                "FileSure API Key",
                value=_get_default_api_key(),
                type="password",
                placeholder="fsk_test_... or fsk_live_...",
            ).strip()
            base_url = st.text_input("Base URL", value=core.DEFAULT_BASE_URL).strip() or core.DEFAULT_BASE_URL
            delay_seconds = st.slider("Delay between calls (seconds)", 0.0, 2.0, 0.3, 0.1)
            use_cache = st.checkbox("Cache JSON locally", value=True)
            force_refresh = st.checkbox("Force refresh", value=False, disabled=not use_cache)
        st.caption("Estimated FileSure live cost: ~₹10 + 18% GST per CIN.")

    st.info("Optional automated mode via the paid **FileSure REST API** (for very large batches of hundreds/thousands of CINs).")
    tab_u, tab_p = st.tabs(["Upload CSV / Excel", "Paste CIN List"])
    cins: list[str] = []
    issues: list[dict[str, str]] = []

    with tab_u:
        uploaded = st.file_uploader("Upload `.csv`, `.xlsx`, or `.xls`", type=["csv", "xlsx", "xlsm", "xls"], key="api_up")
        if uploaded is not None:
            parsed_cins, parsed_issues, headers = _read_uploaded_cins(uploaded)
            if not parsed_cins and not parsed_issues and headers:
                chosen = st.selectbox("Select CIN column", options=headers, key="api_col")
                if chosen:
                    parsed_cins, parsed_issues = _read_uploaded_cins_col(uploaded, chosen)
            cins, issues = parsed_cins, parsed_issues

    with tab_p:
        pasted = st.text_area(
            "Paste CINs (one per line or comma-separated)",
            value="L74110KA2013PLC096530\nU74999DL2018PTC123456" if is_demo and uploaded is None else "",
            height=120,
            key="api_paste",
        )
        if uploaded is None and pasted.strip():
            cins, issues = _parse_pasted_cins(pasted)

    can_run = bool(cins) and (is_demo or bool(api_key))
    if st.button("Generate Demo Report" if is_demo else "Fetch via FileSure API", type="primary", disabled=not can_run):
        summaries: list[dict[str, Any]] = []
        history: list[dict[str, Any]] = []
        run_issues = list(issues)
        prog = st.progress(0)
        if is_demo:
            for idx, cin in enumerate(cins, start=1):
                master, filings = core.build_demo_response(cin, idx - 1)
                s, h = core.normalize_company(cin, master, filings)
                summaries.append(s)
                history.extend(h)
                prog.progress(idx / len(cins))
        else:
            cache_dir = Path(__file__).resolve().parent / "cache" if use_cache else None
            client = core.FileSureClient(api_key=api_key, base_url=base_url, cache_dir=cache_dir, refresh=force_refresh, delay_seconds=delay_seconds)
            for idx, cin in enumerate(cins, start=1):
                try:
                    master = client.get_company_master(cin)
                    all_filings = client.get_all_filings(cin)
                    s, h = core.normalize_company(cin, master, all_filings)
                    summaries.append(s)
                    history.extend(h)
                except Exception as exc:
                    summaries.append({"CIN": cin, "Fetch Status": "ERROR", "Error": str(exc), "Total AOC-4 Filings": 0})
                    run_issues.append({"Row": "-", "Input Value": cin, "Issue Type": "API Error", "Details": str(exc)})
                prog.progress(idx / len(cins))

        st.session_state["api_result"] = {
            "summaries": summaries,
            "history": history,
            "issues": run_issues,
            "bytes": _build_api_excel_bytes(summaries, history, run_issues, demo=is_demo),
            "demo": is_demo,
        }

    res = st.session_state.get("api_result")
    if res:
        st.download_button(
            "Download API Excel Report (.xlsx)",
            data=res["bytes"],
            file_name="demo_api_report.xlsx" if res["demo"] else "api_aoc4_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
        st.dataframe(pd.DataFrame(res["summaries"]), width="stretch", hide_index=True)


def main() -> None:
    st.title("MCA AOC-4 Filing Status Tracker")
    with st.sidebar:
        st.header("Workflow")
        workflow = st.radio(
            "Choose Mode",
            options=[
                "Free MCA V3 Tracker (Recommended)",
                "Paid API Mode (FileSure)",
            ],
            index=0,
        )

    if workflow.startswith("Free"):
        render_free_mca_tracker()
    else:
        render_api_mode()


if __name__ == "__main__":
    main()
