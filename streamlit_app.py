"""Streamlit web app for checking MCA Master Data & AOC-4 filing status
via the licensed FileSure REST API.

Run locally:
    streamlit run streamlit_app.py

Deploy on Streamlit Community Cloud:
    Push this repo to GitHub -> share.streamlit.io -> pick streamlit_app.py
    (Optional: add FILESURE_API_KEY in App Settings -> Secrets)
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


st.set_page_config(
    page_title="MCA AOC-4 Filing Status Checker",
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
                "Details": "Skipped duplicate CIN to avoid double API billing.",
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
                    "Details": "Matches 21-char pattern with uncommon company type code; will still query API.",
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


def _read_uploaded_file(uploaded_file) -> tuple[list[str], list[dict[str, str]], list[str]]:
    suffix = Path(uploaded_file.name).suffix.lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = Path(tmp.name)

    try:
        headers: list[str] = []
        if suffix == ".csv":
            df = pd.read_csv(tmp_path, nrows=0)
            headers = [str(c) for c in df.columns]
        elif suffix in {".xlsx", ".xlsm", ".xls"}:
            df = pd.read_excel(tmp_path, nrows=0)
            headers = [str(c) for c in df.columns]

        cins, issues = core.read_cin_input(tmp_path)
        return cins, issues, headers
    except ValueError:
        # Column couldn't be auto-detected; return headers so user can pick one
        if suffix == ".csv":
            df = pd.read_csv(tmp_path, nrows=0)
        else:
            df = pd.read_excel(tmp_path, nrows=0)
        return [], [], [str(c) for c in df.columns]
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass


def _read_uploaded_file_with_column(uploaded_file, column_name: str) -> tuple[list[str], list[dict[str, str]]]:
    suffix = Path(uploaded_file.name).suffix.lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = Path(tmp.name)
    try:
        return core.read_cin_input(tmp_path, cin_column=column_name)
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass


def _build_excel_bytes(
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
        try:
            out_path.unlink(missing_ok=True)
        except OSError:
            pass


def main() -> None:
    st.title("MCA AOC-4 Filing Status Checker")
    st.caption(
        "Fetch Company Master Data and full AOC-4 filing history from the MCA registry "
        "via the licensed **FileSure REST API** and export a formatted Excel report."
    )

    with st.sidebar:
        st.header("Configuration")
        mode = st.radio(
            "Mode",
            options=["Demo Mode (Free Mock Data)", "FileSure API (Sandbox / Live)"],
            index=0,
            help="Use Demo Mode to preview the app & Excel output without an API key.",
        )
        is_demo = mode.startswith("Demo")

        api_key = ""
        base_url = core.DEFAULT_BASE_URL
        delay_seconds = 0.3
        use_cache = True
        force_refresh = False

        if not is_demo:
            default_key = _get_default_api_key()
            api_key = st.text_input(
                "FileSure API Key",
                value=default_key,
                type="password",
                placeholder="fsk_test_... or fsk_live_...",
                help="Stored only in session memory. Never committed to GitHub.",
            ).strip()
            base_url = st.text_input("Base URL", value=core.DEFAULT_BASE_URL).strip() or core.DEFAULT_BASE_URL
            delay_seconds = st.slider("Delay between calls (seconds)", 0.0, 2.0, 0.3, 0.1)
            use_cache = st.checkbox("Cache JSON locally to avoid double billing", value=True)
            force_refresh = st.checkbox("Force refresh (ignore cache)", value=False, disabled=not use_cache)

            if api_key.startswith("fsk_test_"):
                st.success("Sandbox key detected — calls are free.")
            elif api_key.startswith("fsk_live_"):
                st.warning("Live key detected — read calls bill ~₹5 each (+18% GST).")
            elif api_key:
                st.info("Custom key entered.")
            else:
                st.info("Enter your FileSure API key above or switch to Demo Mode.")

        st.divider()
        st.markdown(
            "**Estimated Live Cost**\n"
            "- Master Data: ₹5 + GST / CIN\n"
            "- Filings List (all AOC-4 variants in 1 pass): ₹5 + GST / CIN\n"
            "- **Total**: ~₹10 + GST per CIN"
        )

    # --- Input Section ---
    st.subheader("1. Provide Company CINs")
    tab_upload, tab_paste = st.tabs(["Upload CSV / Excel", "Paste CIN List"])

    cins: list[str] = []
    issues: list[dict[str, str]] = []

    with tab_upload:
        uploaded = st.file_uploader(
            "Upload a `.csv`, `.xlsx`, or `.xls` file containing CINs",
            type=["csv", "xlsx", "xlsm", "xls"],
        )
        if uploaded is not None:
            parsed_cins, parsed_issues, headers = _read_uploaded_file(uploaded)
            if not parsed_cins and not parsed_issues and headers:
                chosen_col = st.selectbox("Select the column containing CINs", options=headers)
                if chosen_col:
                    parsed_cins, parsed_issues = _read_uploaded_file_with_column(uploaded, chosen_col)
            cins, issues = parsed_cins, parsed_issues

    with tab_paste:
        default_sample = "L74110KA2013PLC096530\nU74999DL2018PTC123456\nU72900KA2020PTC999999"
        pasted = st.text_area(
            "Paste CINs (one per line, or comma-separated)",
            value=default_sample if is_demo and uploaded is None else "",
            height=130,
            placeholder="L74110KA2013PLC096530\nU74999DL2018PTC123456",
        )
        if uploaded is None and pasted.strip():
            cins, issues = _parse_pasted_cins(pasted)

    if cins or issues:
        est_cost = len(cins) * (core.EST_MASTER_COST_INR + core.EST_FILINGS_COST_INR)
        c1, c2, c3 = st.columns(3)
        c1.metric("Unique Valid CINs", len(cins))
        c2.metric("Validation Notes", len(issues))
        if is_demo or api_key.startswith("fsk_test_"):
            c3.metric("Estimated API Cost", "Free")
        else:
            c3.metric("Estimated Max Cost", f"~₹{est_cost:,.2f} + GST")

    # --- Action Section ---
    st.subheader("2. Fetch AOC-4 Status")
    is_live_key = (not is_demo) and bool(api_key) and not api_key.startswith("fsk_test_")
    confirm_live = True
    if is_live_key and cins:
        est_cost = len(cins) * (core.EST_MASTER_COST_INR + core.EST_FILINGS_COST_INR)
        confirm_live = st.checkbox(
            f"I confirm running live API calls for {len(cins)} CIN(s) (~₹{est_cost:,.2f} + GST max).",
            value=False,
        )

    button_label = "Generate Demo Report" if is_demo else "Fetch AOC-4 Status"
    can_run = bool(cins) and (is_demo or (bool(api_key) and confirm_live))

    if st.button(button_label, type="primary", disabled=not can_run):
        summaries: list[dict[str, Any]] = []
        history: list[dict[str, Any]] = []
        run_issues = list(issues)

        progress = st.progress(0, text="Starting...")
        status_box = st.empty()

        if is_demo:
            for idx, cin in enumerate(cins, start=1):
                status_box.info(f"[{idx}/{len(cins)}] Building demo data for `{cin}`...")
                master, filings = core.build_demo_response(cin, idx - 1)
                summary, aoc4_rows = core.normalize_company(cin, master, filings)
                summaries.append(summary)
                history.extend(aoc4_rows)
                progress.progress(idx / len(cins), text=f"Processed {idx}/{len(cins)}")
        else:
            cache_dir = Path(__file__).resolve().parent / "cache" if use_cache else None
            client = core.FileSureClient(
                api_key=api_key,
                base_url=base_url,
                cache_dir=cache_dir,
                refresh=force_refresh,
                delay_seconds=delay_seconds,
            )
            auth_failed = False
            for idx, cin in enumerate(cins, start=1):
                status_box.info(f"[{idx}/{len(cins)}] Fetching `{cin}` from FileSure...")
                try:
                    master = client.get_company_master(cin)
                    all_filings = client.get_all_filings(cin)
                    summary, aoc4_rows = core.normalize_company(cin, master, all_filings)
                    summaries.append(summary)
                    history.extend(aoc4_rows)
                except PermissionError as exc:
                    st.error(str(exc))
                    auth_failed = True
                    break
                except Exception as exc:
                    summaries.append({
                        "CIN": cin,
                        "Fetch Status": "ERROR",
                        "Error": str(exc),
                        "Total AOC-4 Filings": 0,
                        "Total All Filings Indexed": 0,
                    })
                    run_issues.append({
                        "Row": "-",
                        "Input Value": cin,
                        "Issue Type": "API Error",
                        "Details": str(exc),
                    })
                progress.progress(idx / len(cins), text=f"Processed {idx}/{len(cins)}")

            if auth_failed:
                status_box.empty()
                return

        status_box.success(f"Done! Processed {len(summaries)} CIN(s) and found {len(history)} AOC-4 filing(s).")
        excel_bytes = _build_excel_bytes(summaries, history, run_issues, demo=is_demo)
        st.session_state["last_result"] = {
            "summaries": summaries,
            "history": history,
            "issues": run_issues,
            "excel_bytes": excel_bytes,
            "demo": is_demo,
        }

    # --- Results Section ---
    result = st.session_state.get("last_result")
    if result:
        st.divider()
        st.subheader("3. Results & Download")
        if result["demo"]:
            st.info("Showing **DEMO** mock data. Switch to **FileSure API** in the sidebar with your API key for live MCA records.")

        summaries = result["summaries"]
        history = result["history"]
        run_issues = result["issues"]

        ok_count = sum(1 for r in summaries if r.get("Fetch Status") == "OK")
        with_aoc4 = sum(1 for r in summaries if (r.get("Total AOC-4 Filings") or 0) > 0)
        err_count = sum(1 for r in summaries if r.get("Fetch Status") != "OK")

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Companies Processed", len(summaries))
        m2.metric("With AOC-4 Filings", with_aoc4)
        m3.metric("Total AOC-4 Records", len(history))
        m4.metric("API Errors", err_count)

        filename = "demo_aoc4_report.xlsx" if result["demo"] else "aoc4_report.xlsx"
        st.download_button(
            label="Download Excel Report (.xlsx)",
            data=result["excel_bytes"],
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        res_sum, res_hist, res_err = st.tabs([
            f"Summary ({len(summaries)})",
            f"AOC-4 History ({len(history)})",
            f"Validation & Errors ({len(run_issues)})",
        ])

        with res_sum:
            if summaries:
                st.dataframe(pd.DataFrame(summaries), width="stretch", hide_index=True)
            else:
                st.write("No summary records.")

        with res_hist:
            if history:
                hist_df = pd.DataFrame(history).drop(columns=["_sort_dt"], errors="ignore")
                search = st.text_input("Filter history by CIN, Company Name, Form Type, or FY", key="hist_filter")
                if search.strip():
                    q = search.strip().lower()
                    mask = hist_df.apply(lambda row: q in " ".join(row.astype(str)).lower(), axis=1)
                    hist_df = hist_df[mask]
                st.dataframe(hist_df, width="stretch", hide_index=True)
            else:
                st.write("No AOC-4 filings found.")

        with res_err:
            if run_issues:
                st.dataframe(pd.DataFrame(run_issues), width="stretch", hide_index=True)
            else:
                st.success("No validation issues or API errors.")


if __name__ == "__main__":
    main()
