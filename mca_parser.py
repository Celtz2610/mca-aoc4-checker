"""Parser and Excel exporter for copy-pasted MCA V3 'Check Annual Filing Status V3'
results — works 100% free with a user's normal (non-CA) MCA login.

Handles:
  - Tab-separated rows pasted straight from the MCA V3 results table
  - Multi-line / cell-by-cell wrapped pastes (e.g. narrow browser panes)
  - Optional header lines ('SRN', 'EformName', 'All Forms', etc.)
  - AOC-4, AOC-4 XBRL, AOC-4 NBFC, AOC-4 CFS, AOC-4 CFS NBFC,
    MGT-7, MGT-7A, ADT-1 / ADT - 1, Form 23AC, Form 20B, LLP Form 8/11, etc.
"""

from __future__ import annotations

import re
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MCA_ANNUAL_FILING_URL = (
    "https://www.mca.gov.in/content/mca/global/en/mca/fo-llp-services/check-annual-filing-status.html"
)

# Typical MCA SRN format: 1-2 uppercase letters followed by 7-8 digits (e.g. AC8600289, N00946830)
SRN_PATTERN = re.compile(r"\b([A-Z]{1,2}[0-9]{7,9})\b")
DATE_PATTERN = re.compile(r"\b(\d{2}/\d{2}/\d{4})\b")

# Ordered longest-first so e.g. 'AOC-4 CFS NBFC' matches before 'AOC-4'
KNOWN_FORMS = [
    "AOC-4 CFS NBFC",
    "AOC-4 XBRL",
    "AOC-4 NBFC",
    "AOC-4 CFS",
    "AOC-4",
    "MGT-7A",
    "MGT-7",
    "ADT - 1",
    "ADT-1",
    "Form 23AC XBRL",
    "Form 23AC",
    "Form 23B",
    "Form 20B",
    "Form 21A",
    "Form 66",
    "FC-3",
    "FC-4",
    "LLP Form 11",
    "LLP Form 8",
]

FORM_REGEX = re.compile(
    r"(?<!\w)("
    + "|".join(re.escape(f).replace(r"\ ", r"\s*").replace(r"\-", r"\s*-\s*") for f in KNOWN_FORMS)
    + r")(?!\w)",
    re.IGNORECASE,
)

AOC4_FORM_REGEX = re.compile(r"^AOC[\s\-]*4", re.IGNORECASE)


def normalize_form_name(raw: str) -> str:
    compact = re.sub(r"\s*-\s*", "-", raw.strip())
    compact = re.sub(r"\s+", " ", compact).upper()
    if compact == "ADT-1":
        return "ADT-1"
    if compact.startswith("FORM "):
        return "Form " + compact[5:]
    if compact.startswith("LLP FORM "):
        return "LLP Form " + compact[9:]
    return compact


def fy_from_end_date(date_str: str) -> str:
    """Convert '31/03/2026' -> 'FY 2025-26' (Indian financial year ends 31 March)."""
    try:
        dt = datetime.strptime(date_str.strip(), "%d/%m/%Y")
    except ValueError:
        return ""
    if dt.month >= 4:
        return f"FY {dt.year}-{str(dt.year + 1)[2:]}"
    return f"FY {dt.year - 1}-{str(dt.year)[2:]}"


def parse_date_obj(date_str: str) -> datetime | None:
    try:
        return datetime.strptime(date_str.strip(), "%d/%m/%Y")
    except ValueError:
        return None


def extract_company_name_from_paste(raw_text: str) -> str:
    """Pull company name if user copied the 'Company/ LLP Name: ...' header too."""
    m = re.search(
        r"Company\s*/?\s*LLP\s*Name\s*:\s*(.+?)(?:\r?\n|$)",
        raw_text,
        re.IGNORECASE,
    )
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()
    return ""


def parse_mca_filing_table(raw_text: str) -> list[dict[str, str]]:
    """Parse pasted MCA V3 Annual Filing Status table text into structured rows.

    Returns list of dicts:
      {'SRN': ..., 'Form': ..., 'FY End / Event Date': ..., 'Financial Year': ...}
    """
    if not raw_text or not raw_text.strip():
        return []

    rows: list[dict[str, str]] = []
    seen_keys: set[tuple[str, str, str]] = set()

    # Pass 1: Line-by-line match (works great for tab-separated / space-separated browser pastes)
    unmatched_lines: list[str] = []
    for raw_line in raw_text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        # Ignore known header/filter chrome
        if line.lower() in {
            "srn",
            "eformname",
            "all forms",
            "back",
            "download_icon",
            "copy of challan/receipt(pdf)",
            "financial year end date/event date",
        }:
            continue
        if line.lower().startswith("company/") or line.lower().startswith("annual filing status"):
            continue

        srn_m = SRN_PATTERN.search(line)
        form_m = FORM_REGEX.search(line)
        date_m = DATE_PATTERN.search(line)

        if srn_m and form_m and date_m:
            srn = srn_m.group(1).upper()
            form = normalize_form_name(form_m.group(1))
            dt_str = date_m.group(1)
            key = (srn, form, dt_str)
            if key not in seen_keys:
                seen_keys.add(key)
                rows.append({
                    "SRN": srn,
                    "Form": form,
                    "FY End / Event Date": dt_str,
                    "Financial Year": fy_from_end_date(dt_str),
                })
        else:
            unmatched_lines.append(line)

    # Pass 2: Fallback stream parser for wrapped / cell-per-line pastes
    if not rows and unmatched_lines:
        stream = " ".join(unmatched_lines)
        srns = list(SRN_PATTERN.finditer(stream))
        for i, srn_m in enumerate(srns):
            start = srn_m.end()
            end = srns[i + 1].start() if i + 1 < len(srns) else len(stream)
            chunk = stream[start:end]
            form_m = FORM_REGEX.search(chunk)
            date_m = DATE_PATTERN.search(chunk)
            if form_m and date_m:
                srn = srn_m.group(1).upper()
                form = normalize_form_name(form_m.group(1))
                dt_str = date_m.group(1)
                key = (srn, form, dt_str)
                if key not in seen_keys:
                    seen_keys.add(key)
                    rows.append({
                        "SRN": srn,
                        "Form": form,
                        "FY End / Event Date": dt_str,
                        "Financial Year": fy_from_end_date(dt_str),
                    })

    # Sort newest FY End Date first, then Form
    rows.sort(
        key=lambda r: (parse_date_obj(r["FY End / Event Date"]) or datetime.min, r["Form"]),
        reverse=True,
    )
    return rows


def build_mca_summary_row(
    cin: str,
    company_name: str,
    state: str,
    mca_status: str,
    filings: list[dict[str, str]],
    target_fys: list[str],
    record_status: str = "Checked",
    notes: str = "",
) -> dict[str, Any]:
    aoc4_filings = [f for f in filings if AOC4_FORM_REGEX.match(f.get("Form", ""))]
    mgt_filings = [
        f for f in filings if re.match(r"^MGT[\s\-]*7", f.get("Form", ""), re.IGNORECASE)
    ]

    aoc4_by_fy: dict[str, list[dict[str, str]]] = {}
    for f in aoc4_filings:
        fy = f.get("Financial Year") or ""
        if fy:
            aoc4_by_fy.setdefault(fy, []).append(f)

    latest_aoc4 = aoc4_filings[0] if aoc4_filings else None
    latest_mgt = mgt_filings[0] if mgt_filings else None

    if record_status == "No Records":
        overall_aoc4 = "Not Filed / No Records"
    elif record_status == "Skipped":
        overall_aoc4 = "Skipped"
    elif aoc4_filings:
        overall_aoc4 = f"Filed ({len(aoc4_filings)} FY record{'s' if len(aoc4_filings) != 1 else ''})"
    else:
        overall_aoc4 = "No AOC-4 Found"

    row: dict[str, Any] = {
        "CIN": cin,
        "Company Name": company_name,
        "State": state,
        "MCA Status": mca_status,
        "Record Status": record_status,
        "AOC-4 Overall": overall_aoc4,
        "Latest AOC-4 FY": latest_aoc4["Financial Year"] if latest_aoc4 else "",
        "Latest AOC-4 Date": latest_aoc4["FY End / Event Date"] if latest_aoc4 else "",
        "Latest AOC-4 Form": latest_aoc4["Form"] if latest_aoc4 else "",
        "Latest AOC-4 SRN": latest_aoc4["SRN"] if latest_aoc4 else "",
    }

    for fy in target_fys:
        matches = aoc4_by_fy.get(fy, [])
        if matches:
            srns = ", ".join(m["SRN"] for m in matches)
            forms = "/".join(sorted({m["Form"] for m in matches}))
            row[f"AOC-4 {fy}"] = f"Filed ({forms}: {srns})"
        elif record_status == "Skipped":
            row[f"AOC-4 {fy}"] = "Skipped"
        else:
            row[f"AOC-4 {fy}"] = "Not Filed"

    row["Latest MGT-7/7A FY"] = latest_mgt["Financial Year"] if latest_mgt else ""
    row["Latest MGT-7/7A SRN"] = latest_mgt["SRN"] if latest_mgt else ""
    row["Total Filings Captured"] = len(filings)
    row["Notes"] = notes
    row["Checked At"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    return row


def write_mca_excel_report(
    output_path: Path,
    summaries: list[dict[str, Any]],
    all_filings: list[dict[str, Any]],
    target_fys: list[str],
    pending_cins: list[str] | None = None,
) -> None:
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    filed_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    missing_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    base_cols = [
        "CIN",
        "Company Name",
        "State",
        "MCA Status",
        "Record Status",
        "AOC-4 Overall",
        "Latest AOC-4 FY",
        "Latest AOC-4 Date",
        "Latest AOC-4 Form",
        "Latest AOC-4 SRN",
    ]
    fy_cols = [f"AOC-4 {fy}" for fy in target_fys]
    tail_cols = [
        "Latest MGT-7/7A FY",
        "Latest MGT-7/7A SRN",
        "Total Filings Captured",
        "Notes",
        "Checked At",
    ]
    sum_cols = base_cols + fy_cols + tail_cols
    _write_styled_table(ws_sum, sum_cols, summaries, header_fill, header_font)

    # Color-code FY AOC-4 cells and overall cell
    for r_idx, row in enumerate(summaries, start=2):
        for col_name in ["AOC-4 Overall"] + fy_cols:
            c_idx = sum_cols.index(col_name) + 1
            val = str(row.get(col_name, ""))
            cell = ws_sum.cell(row=r_idx, column=c_idx)
            if val.startswith("Filed"):
                cell.fill = filed_fill
            elif val.startswith("Not Filed") or val.startswith("No AOC-4"):
                cell.fill = missing_fill
            elif val.startswith("Skipped"):
                cell.fill = warn_fill

    # Sheet 2: AOC-4 Filings
    aoc4_only = [f for f in all_filings if AOC4_FORM_REGEX.match(f.get("Form", ""))]
    ws_aoc4 = wb.create_sheet("AOC-4 Filings")
    filing_cols = ["CIN", "Company Name", "Financial Year", "FY End / Event Date", "Form", "SRN"]
    _write_styled_table(ws_aoc4, filing_cols, aoc4_only, header_fill, header_font)

    # Sheet 3: All Annual Filings
    ws_all = wb.create_sheet("All Annual Filings")
    _write_styled_table(ws_all, filing_cols, all_filings, header_fill, header_font)

    # Sheet 4: Pending Queue (lets user resume later by re-uploading this workbook!)
    ws_pend = wb.create_sheet("Pending Queue")
    pend_rows = [{"CIN": c} for c in (pending_cins or [])]
    _write_styled_table(ws_pend, ["CIN"], pend_rows, header_fill, header_font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def build_mca_excel_bytes(
    summaries: list[dict[str, Any]],
    all_filings: list[dict[str, Any]],
    target_fys: list[str],
    pending_cins: list[str] | None = None,
) -> bytes:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        out_path = Path(tmp.name)
    try:
        write_mca_excel_report(out_path, summaries, all_filings, target_fys, pending_cins)
        return out_path.read_bytes()
    finally:
        try:
            out_path.unlink(missing_ok=True)
        except OSError:
            pass


def load_resume_workbook(file_bytes: bytes) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[str], list[str]]:
    """Reload a previously exported MCA tracker workbook to resume progress."""
    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(file_bytes)
        tmp_path = Path(tmp.name)
    try:
        wb = openpyxl.load_workbook(tmp_path, data_only=True)
        summaries: list[dict[str, Any]] = []
        target_fys: list[str] = []
        if "Summary" in wb.sheetnames:
            ws = wb["Summary"]
            rows = list(ws.iter_rows(values_only=True))
            if rows:
                headers = [str(h or "").strip() for h in rows[0]]
                for h in headers:
                    if h.startswith("AOC-4 FY "):
                        target_fys.append(h.replace("AOC-4 ", "", 1))
                for r in rows[1:]:
                    if not any(r):
                        continue
                    summaries.append({headers[i]: ("" if r[i] is None else r[i]) for i in range(len(headers))})

        all_filings: list[dict[str, Any]] = []
        if "All Annual Filings" in wb.sheetnames:
            ws = wb["All Annual Filings"]
            rows = list(ws.iter_rows(values_only=True))
            if rows:
                headers = [str(h or "").strip() for h in rows[0]]
                for r in rows[1:]:
                    if not any(r):
                        continue
                    all_filings.append({headers[i]: ("" if r[i] is None else str(r[i])) for i in range(len(headers))})

        pending_cins: list[str] = []
        if "Pending Queue" in wb.sheetnames:
            ws = wb["Pending Queue"]
            rows = list(ws.iter_rows(values_only=True))
            for r in rows[1:]:
                if r and r[0]:
                    pending_cins.append(str(r[0]).strip().upper())

        wb.close()
        return summaries, all_filings, target_fys, pending_cins
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except OSError:
            pass


def _write_styled_table(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    columns: list[str],
    records: list[dict[str, Any]],
    header_fill: PatternFill,
    header_font: Font,
) -> None:
    for c_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 24

    for r_idx, rec in enumerate(records, start=2):
        for c_idx, col_name in enumerate(columns, start=1):
            val = rec.get(col_name, "")
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.alignment = Alignment(vertical="center")

    last_row = max(1, len(records) + 1)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_row}"
    ws.freeze_panes = "A2"

    for c_idx, col_name in enumerate(columns, start=1):
        max_len = len(col_name)
        for rec in records[:250]:
            max_len = max(max_len, len(str(rec.get(col_name, ""))))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 3, 12), 42)
