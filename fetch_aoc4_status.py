"""Fetch Company Master Data and full AOC-4 filing history from the MCA registry
via the licensed FileSure REST API (https://api.filesure.in) and export a
formatted Excel (.xlsx) report.

Quick start:
  1. Test the report format without an API key:
       python fetch_aoc4_status.py --input sample_cins.csv --output demo_report.xlsx --demo

  2. With a FileSure API key (sandbox fsk_test_... or live fsk_live_...):
       Copy .env.example to .env, set FILESURE_API_KEY, then run:
       python fetch_aoc4_status.py --input sample_cins.csv --output aoc4_report.xlsx
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests

# Standard 21-character Indian CIN pattern (Companies registered under MCA).
# Example: L74110KA2013PLC096530
CIN_REGEX = re.compile(
    r"^[LU][0-9]{5}[A-Z]{2}[0-9]{4}(?:PLC|PTC|FTC|ULL|GAP|NPL|OPC|SGC|GOI|FLC)[0-9]{6}$"
)
# Broader fallback for valid-length CINs with uncommon class codes
CIN_LOOSE_REGEX = re.compile(r"^[LU][0-9]{5}[A-Z]{2}[0-9]{4}[A-Z]{3}[0-9]{6}$")
# LLPIN format (detected only to give a helpful message)
LLPIN_REGEX = re.compile(r"^[A-Z]{3}-[0-9]{4}$")

AOC4_REGEX = re.compile(r"\bAOC[\s\-_]*4\b", re.IGNORECASE)

DEFAULT_BASE_URL = "https://api.filesure.in"
EST_MASTER_COST_INR = 5.0
EST_FILINGS_COST_INR = 5.0


# ---------------------------------------------------------------------------
# Configuration & .env loading
# ---------------------------------------------------------------------------

def load_dotenv(env_path: Path) -> None:
    """Minimal zero-dependency .env loader. Existing env vars take precedence."""
    if not env_path.is_file():
        return
    for raw_line in env_path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


# ---------------------------------------------------------------------------
# Input loading & CIN validation
# ---------------------------------------------------------------------------

def read_cin_input(
    input_path: Path, cin_column: str | None = None
) -> tuple[list[str], list[dict[str, str]]]:
    """Read CINs from CSV or Excel (.xlsx/.xlsm/.xls).

    Returns (unique_valid_cins, validation_issues).
    """
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    suffix = input_path.suffix.lower()
    headers: list[str] = []
    rows: list[list[Any]] = []

    if suffix == ".csv":
        with input_path.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = list(csv.reader(fh))
        if not reader:
            return [], [{"Row": "1", "Input Value": "", "Issue Type": "Empty File", "Details": "CSV file has no rows."}]
        headers = [str(h or "").strip() for h in reader[0]]
        rows = reader[1:]
    elif suffix in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
        ws = wb.active
        all_rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not all_rows:
            return [], [{"Row": "1", "Input Value": "", "Issue Type": "Empty File", "Details": "Excel sheet has no rows."}]
        headers = [str(h or "").strip() for h in all_rows[0]]
        rows = [list(r) for r in all_rows[1:]]
    elif suffix == ".xls":
        import xlrd  # optional, installed in this environment
        book = xlrd.open_workbook(str(input_path))
        sheet = book.sheet_by_index(0)
        if sheet.nrows == 0:
            return [], [{"Row": "1", "Input Value": "", "Issue Type": "Empty File", "Details": "Excel sheet has no rows."}]
        headers = [str(sheet.cell_value(0, c) or "").strip() for c in range(sheet.ncols)]
        rows = [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(1, sheet.nrows)]
    else:
        raise ValueError(f"Unsupported input file type '{suffix}'. Use .csv, .xlsx, or .xls.")

    col_idx = _find_cin_column(headers, cin_column)
    if col_idx is None:
        raise ValueError(
            f"Could not find a CIN column in {headers}. Pass --cin-column <ColumnName>."
        )

    valid_cins: list[str] = []
    seen: set[str] = set()
    issues: list[dict[str, str]] = []

    for row_num, row in enumerate(rows, start=2):
        raw_val = row[col_idx] if col_idx < len(row) else None
        cleaned = re.sub(r"\s+", "", str(raw_val or "")).upper()
        if not cleaned:
            continue

        if cleaned in seen:
            issues.append({
                "Row": str(row_num),
                "Input Value": cleaned,
                "Issue Type": "Duplicate",
                "Details": "Skipped duplicate CIN to avoid double API billing.",
            })
            continue

        if LLPIN_REGEX.match(cleaned):
            issues.append({
                "Row": str(row_num),
                "Input Value": cleaned,
                "Issue Type": "LLPIN (Not CIN)",
                "Details": "LLPs file Form 8/Form 11 rather than AOC-4; skipped.",
            })
            continue

        if not CIN_REGEX.match(cleaned):
            if CIN_LOOSE_REGEX.match(cleaned):
                issues.append({
                    "Row": str(row_num),
                    "Input Value": cleaned,
                    "Issue Type": "Warning - Uncommon CIN",
                    "Details": "Matches 21-char pattern with uncommon company type code; will still query API.",
                })
            else:
                issues.append({
                    "Row": str(row_num),
                    "Input Value": cleaned,
                    "Issue Type": "Invalid CIN",
                    "Details": f"Expected 21-character Indian CIN (got length {len(cleaned)}).",
                })
                continue

        seen.add(cleaned)
        valid_cins.append(cleaned)

    return valid_cins, issues


def _find_cin_column(headers: list[str], explicit: str | None) -> int | None:
    if explicit:
        target = explicit.strip().lower()
        for idx, h in enumerate(headers):
            if h.strip().lower() == target:
                return idx
        return None

    for idx, h in enumerate(headers):
        norm = re.sub(r"[^a-z0-9]", "", h.lower())
        if norm in {"cin", "companycin", "cinnumber", "cinno", "corporateidentificationnumber"}:
            return idx
    for idx, h in enumerate(headers):
        if "cin" in h.lower():
            return idx
    return 0 if len(headers) == 1 else None


# ---------------------------------------------------------------------------
# Flexible field extraction helpers
# ---------------------------------------------------------------------------

def pick(obj: dict[str, Any], *keys: str, default: Any = "") -> Any:
    """Return the first non-empty value found across candidate keys (case-insensitive fallback)."""
    for key in keys:
        if key in obj and obj[key] not in (None, ""):
            return obj[key]
    lower_map = {k.lower(): v for k, v in obj.items()}
    for key in keys:
        val = lower_map.get(key.lower())
        if val not in (None, ""):
            return val
    return default


def parse_date_safe(value: Any) -> datetime | None:
    if not value:
        return None
    text = str(value).strip()
    for fmt in (
        "%d/%m/%Y",
        "%Y-%m-%d",
        "%d-%m-%Y",
        "%m/%d/%Y",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M:%S.%fZ",
        "%Y-%m-%dT%H:%M:%SZ",
    ):
        try:
            return datetime.strptime(text[: len(fmt) + 6] if "T" in text else text, fmt)
        except ValueError:
            continue
    # Try ISO prefix YYYY-MM-DD
    m = re.match(r"^(\d{4}-\d{2}-\d{2})", text)
    if m:
        try:
            return datetime.strptime(m.group(1), "%Y-%m-%d")
        except ValueError:
            return None
    return None


def infer_fy_from_text_or_date(record: dict[str, Any], filing_dt: datetime | None) -> str:
    explicit = pick(record, "financialYear", "financial_year", "fy", "year")
    if explicit:
        return str(explicit)
    # Check description/title for e.g. FY 2024-25 or 31/03/2025
    blob = " ".join(
        str(record.get(k, ""))
        for k in ("description", "title", "documentName", "document_name", "remarks", "period")
    )
    m = re.search(r"(?:FY\s*)?(20\d{2})\s*[-/]\s*(\d{2,4})", blob, re.IGNORECASE)
    if m:
        start_yr = int(m.group(1))
        end_yr = m.group(2)
        if len(end_yr) == 4:
            end_yr = end_yr[2:]
        return f"FY {start_yr}-{end_yr}"
    m2 = re.search(r"31[\s/\-]03[\s/\-](20\d{2})", blob)
    if m2:
        yr = int(m2.group(1))
        return f"FY {yr - 1}-{str(yr)[2:]}"
    if filing_dt:
        # Approximate hint only; marked with '~' so user knows it's inferred from filing date
        yr = filing_dt.year
        return f"~FY {yr - 1}-{str(yr)[2:]}"
    return ""


def is_aoc4_filing(record: dict[str, Any]) -> bool:
    for key in ("formId", "form_id", "formType", "form_type", "formName", "form_name", "form", "title", "documentName"):
        val = record.get(key)
        if val and AOC4_REGEX.search(str(val)):
            return True
    return False


# ---------------------------------------------------------------------------
# FileSure API client with local caching and retry
# ---------------------------------------------------------------------------

class FileSureClient:
    def __init__(
        self,
        api_key: str,
        base_url: str = DEFAULT_BASE_URL,
        cache_dir: Path | None = None,
        refresh: bool = False,
        delay_seconds: float = 0.3,
        max_retries: int = 3,
        timeout: int = 30,
    ) -> None:
        self.base_url = base_url.rstrip("/")
        self.cache_dir = cache_dir
        self.refresh = refresh
        self.delay_seconds = delay_seconds
        self.max_retries = max_retries
        self.timeout = timeout
        self.session = requests.Session()
        self.session.headers.update({
            "Authorization": f"Bearer {api_key}",
            "Accept": "application/json",
            "User-Agent": "mca-aoc4-checker/1.0",
        })
        if self.cache_dir:
            self.cache_dir.mkdir(parents=True, exist_ok=True)

    def _cache_path(self, cin: str, kind: str) -> Path | None:
        if not self.cache_dir:
            return None
        return self.cache_dir / f"{cin}_{kind}.json"

    def _get_json(self, url: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        last_err: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            try:
                resp = self.session.get(url, params=params, timeout=self.timeout)
                if resp.status_code == 200:
                    return resp.json()
                if resp.status_code in (429, 500, 502, 503, 504):
                    wait = min(2 ** attempt, 15)
                    retry_after = resp.headers.get("Retry-After")
                    if retry_after and retry_after.isdigit():
                        wait = int(retry_after)
                    time.sleep(wait)
                    last_err = RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")
                    continue
                if resp.status_code == 401:
                    raise PermissionError("Unauthorized (HTTP 401): Check FILESURE_API_KEY in .env.")
                if resp.status_code == 402:
                    raise RuntimeError("Payment Required (HTTP 402): FileSure wallet balance is insufficient.")
                if resp.status_code == 404:
                    raise LookupError(f"Not found (HTTP 404): {url}")
                raise RuntimeError(f"HTTP {resp.status_code}: {resp.text[:300]}")
            except (requests.ConnectionError, requests.Timeout) as exc:
                last_err = exc
                time.sleep(min(2 ** attempt, 10))
        raise RuntimeError(f"Request failed after {self.max_retries} attempts: {last_err}")

    def get_company_master(self, cin: str) -> dict[str, Any]:
        cache_file = self._cache_path(cin, "master")
        if cache_file and cache_file.is_file() and not self.refresh:
            return json.loads(cache_file.read_text(encoding="utf-8"))

        payload = self._get_json(f"{self.base_url}/v1/companies/{cin}")
        if cache_file:
            cache_file.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        if self.delay_seconds > 0:
            time.sleep(self.delay_seconds)
        return payload

    def get_all_filings(self, cin: str, max_pages: int = 10) -> list[dict[str, Any]]:
        """Fetch all filings in paginated batches (limit=200) so we catch AOC-4,
        AOC-4 XBRL, AOC-4 CFS, AOC-4 NBFC in a single pass per company."""
        cache_file = self._cache_path(cin, "filings")
        if cache_file and cache_file.is_file() and not self.refresh:
            return json.loads(cache_file.read_text(encoding="utf-8"))

        collected: list[dict[str, Any]] = []
        limit = 200
        for page in range(1, max_pages + 1):
            payload = self._get_json(
                f"{self.base_url}/v1/companies/{cin}/filings",
                params={"page": page, "limit": limit},
            )
            items = _extract_filings_list(payload)
            collected.extend(items)
            if self.delay_seconds > 0:
                time.sleep(self.delay_seconds)

            has_more = _has_more_pages(payload, len(items), page, limit)
            if not has_more:
                break

        if cache_file:
            cache_file.write_text(json.dumps(collected, indent=2), encoding="utf-8")
        return collected


def _extract_filings_list(payload: Any) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        data = payload.get("data")
        if isinstance(data, list):
            return data
        if isinstance(data, dict):
            for key in ("filings", "items", "results", "records"):
                if isinstance(data.get(key), list):
                    return data[key]
        for key in ("filings", "items", "results", "records"):
            if isinstance(payload.get(key), list):
                return payload[key]
    return []


def _has_more_pages(payload: Any, batch_len: int, page: int, limit: int) -> bool:
    if batch_len == 0:
        return False
    if isinstance(payload, dict):
        meta = payload.get("pagination") or payload.get("meta") or {}
        if isinstance(meta, dict):
            if "hasMore" in meta:
                return bool(meta["hasMore"])
            if "has_more" in meta:
                return bool(meta["has_more"])
            total_pages = meta.get("totalPages") or meta.get("total_pages")
            if isinstance(total_pages, int):
                return page < total_pages
            total = meta.get("total") or meta.get("totalCount") or meta.get("total_count")
            if isinstance(total, int):
                return page * limit < total
    return batch_len >= limit


# ---------------------------------------------------------------------------
# Demo data generator (so user can preview Excel output before getting a key)
# ---------------------------------------------------------------------------

def build_demo_response(cin: str, idx: int) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    demo_companies = [
        ("EXAMPLE TECH PRIVATE LIMITED", "Active", "14/05/2018", "28/09/2026", "31/03/2026", "RoC-Delhi", [
            ("AOC-4", "15/10/2026", "Annual Return & Balance Sheet", "DEMO-F-1003", "FY 2025-26"),
            ("AOC-4", "20/10/2025", "Annual Return & Balance Sheet", "DEMO-F-1002", "FY 2024-25"),
            ("AOC-4", "25/10/2024", "Annual Return & Balance Sheet", "DEMO-F-1001", "FY 2023-24"),
        ]),
        ("SAMPLE MANUFACTURING LIMITED", "Active", "02/03/2013", "30/09/2025", "31/03/2025", "RoC-Mumbai", [
            ("AOC-4 XBRL", "28/10/2025", "Annual Return & Balance Sheet", "DEMO-F-2002", "FY 2024-25"),
            ("AOC-4 XBRL", "29/10/2024", "Annual Return & Balance Sheet", "DEMO-F-2001", "FY 2023-24"),
            ("AOC-4 CFS", "29/10/2024", "Annual Return & Balance Sheet", "DEMO-F-2000", "FY 2023-24"),
        ]),
        ("MOCK HOLDINGS PRIVATE LIMITED", "Active - Non-compliant", "11/11/2020", "30/09/2023", "31/03/2023", "RoC-Bangalore", [
            ("AOC-4", "29/10/2023", "Annual Return & Balance Sheet", "DEMO-F-3001", "FY 2022-23"),
        ]),
    ]
    name, status, inc_date, agm, bs_date, roc, filings = demo_companies[idx % len(demo_companies)]
    master = {
        "data": {
            "cin": cin,
            "company_name": f"{name} [DEMO]",
            "status": status,
            "incorporation_date": inc_date,
            "lastAgmDate": agm,
            "dateOfBalanceSheet": bs_date,
            "roc": roc,
        }
    }
    filing_rows = [
        {
            "filingId": fid,
            "formId": form_id,
            "dateOfFiling": dt,
            "category": cat,
            "financialYear": fy,
        }
        for form_id, dt, cat, fid, fy in filings
    ]
    return master, filing_rows


# ---------------------------------------------------------------------------
# Record normalization
# ---------------------------------------------------------------------------

def normalize_company(
    cin: str,
    master_payload: dict[str, Any],
    all_filings: list[dict[str, Any]],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    data = master_payload.get("data", master_payload) if isinstance(master_payload, dict) else {}
    if not isinstance(data, dict):
        data = {}

    company_name = pick(data, "companyName", "company_name", "name", "legalName")
    status = pick(data, "companyStatus", "company_status", "status")
    inc_date = pick(data, "dateOfIncorporation", "date_of_incorporation", "incorporationDate", "incorporation_date")
    last_agm = pick(data, "lastAgmDate", "last_agm_date", "dateOfLastAgm", "date_of_last_agm", "lastAgm")
    last_bs = pick(
        data,
        "dateOfBalanceSheet",
        "date_of_balance_sheet",
        "lastBalanceSheetDate",
        "last_balance_sheet_date",
        "dateOfLastBalanceSheet",
        "balanceSheetDate",
    )
    roc = pick(data, "rocCode", "roc_code", "roc")

    aoc4_rows: list[dict[str, Any]] = []
    for item in all_filings:
        if not isinstance(item, dict) or not is_aoc4_filing(item):
            continue
        form_id = str(pick(item, "formId", "form_id", "formType", "form_type", "formName", "form_name", "form"))
        filing_date_raw = str(pick(item, "dateOfFiling", "date_of_filing", "filingDate", "filing_date"))
        filing_dt = parse_date_safe(filing_date_raw)
        category = str(pick(item, "category", "documentCategory", "document_category"))
        filing_id = str(pick(item, "filingId", "filing_id", "id"))
        srn = str(pick(item, "srn", "SRN"))
        pages = str(pick(item, "pages", "pageCount", "page_count"))
        fy = infer_fy_from_text_or_date(item, filing_dt)

        aoc4_rows.append({
            "CIN": cin,
            "Company Name": company_name,
            "Form ID / Type": form_id,
            "Filing Date": filing_date_raw,
            "Financial Year": fy,
            "Category": category,
            "SRN": srn,
            "Filing ID": filing_id,
            "Pages": pages,
            "_sort_dt": filing_dt or datetime.min,
        })

    aoc4_rows.sort(key=lambda r: r["_sort_dt"], reverse=True)

    latest_date = aoc4_rows[0]["Filing Date"] if aoc4_rows else ""
    latest_form = aoc4_rows[0]["Form ID / Type"] if aoc4_rows else ""
    variants = sorted({r["Form ID / Type"] for r in aoc4_rows if r["Form ID / Type"]})

    # Determine a quick human-readable AOC-4 status label
    if aoc4_rows:
        aoc4_status = f"Filed ({len(aoc4_rows)} record{'s' if len(aoc4_rows) != 1 else ''})"
    elif all_filings:
        aoc4_status = "No AOC-4 Found in Filings"
    else:
        aoc4_status = "No Filings Returned"

    summary = {
        "CIN": cin,
        "Company Name": company_name,
        "MCA Status": status,
        "RoC": roc,
        "Date of Incorporation": inc_date,
        "Last AGM Date": last_agm,
        "Latest Balance Sheet Date": last_bs,
        "AOC-4 Status": aoc4_status,
        "Total AOC-4 Filings": len(aoc4_rows),
        "Latest AOC-4 Filing Date": latest_date,
        "Latest AOC-4 Form Type": latest_form,
        "AOC-4 Variants Filed": ", ".join(variants),
        "Total All Filings Indexed": len(all_filings),
        "Fetch Status": "OK",
        "Error": "",
    }
    return summary, aoc4_rows


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def write_excel_report(
    output_path: Path,
    summaries: list[dict[str, Any]],
    history: list[dict[str, Any]],
    issues: list[dict[str, str]],
    demo: bool = False,
) -> None:
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    ok_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    warn_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    err_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    demo_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    demo_font = Font(color="1F4E78", bold=True)

    # Sheet 1: Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    summary_cols = [
        "CIN",
        "Company Name",
        "MCA Status",
        "RoC",
        "Date of Incorporation",
        "Last AGM Date",
        "Latest Balance Sheet Date",
        "AOC-4 Status",
        "Total AOC-4 Filings",
        "Latest AOC-4 Filing Date",
        "Latest AOC-4 Form Type",
        "AOC-4 Variants Filed",
        "Total All Filings Indexed",
        "Fetch Status",
        "Error",
    ]
    start_row = 1
    if demo:
        ws_sum.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(summary_cols))
        banner = ws_sum.cell(
            row=1,
            column=1,
            value="DEMO REPORT — Sample mock data. Set FILESURE_API_KEY in .env and run without --demo for live MCA data.",
        )
        banner.fill = demo_fill
        banner.font = demo_font
        banner.alignment = Alignment(horizontal="center", vertical="center")
        ws_sum.row_dimensions[1].height = 24
        start_row = 2

    _write_table(ws_sum, start_row, summary_cols, summaries, header_fill, header_font)

    # Highlight Fetch Status / AOC-4 Status cells
    status_col_idx = summary_cols.index("Fetch Status") + 1
    aoc4_col_idx = summary_cols.index("AOC-4 Status") + 1
    for r_idx, row_data in enumerate(summaries, start=start_row + 1):
        fetch_cell = ws_sum.cell(row=r_idx, column=status_col_idx)
        aoc4_cell = ws_sum.cell(row=r_idx, column=aoc4_col_idx)
        if row_data.get("Fetch Status") != "OK":
            fetch_cell.fill = err_fill
        elif row_data.get("Total AOC-4 Filings", 0) > 0:
            fetch_cell.fill = ok_fill
            aoc4_cell.fill = ok_fill
        else:
            aoc4_cell.fill = warn_fill

    # Sheet 2: AOC-4 History
    ws_hist = wb.create_sheet("AOC-4 History")
    hist_cols = [
        "CIN",
        "Company Name",
        "Form ID / Type",
        "Filing Date",
        "Financial Year",
        "Category",
        "SRN",
        "Filing ID",
        "Pages",
    ]
    clean_history = [{k: row.get(k, "") for k in hist_cols} for row in history]
    _write_table(ws_hist, 1, hist_cols, clean_history, header_fill, header_font)

    # Sheet 3: Validation & Errors
    ws_err = wb.create_sheet("Validation & Errors")
    err_cols = ["Row", "Input Value", "Issue Type", "Details"]
    _write_table(ws_err, 1, err_cols, issues, header_fill, header_font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def _write_table(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    header_row: int,
    columns: list[str],
    records: list[dict[str, Any]],
    header_fill: PatternFill,
    header_font: Font,
) -> None:
    for c_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 24

    for r_offset, rec in enumerate(records, start=1):
        row_idx = header_row + r_offset
        for c_idx, col_name in enumerate(columns, start=1):
            val = rec.get(col_name, "")
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            cell.alignment = Alignment(vertical="center")

    last_row = max(header_row, header_row + len(records))
    last_col_letter = get_column_letter(len(columns))
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{last_row}"
    ws.freeze_panes = f"A{header_row + 1}"

    # Auto-fit column widths (clamped for readability)
    for c_idx, col_name in enumerate(columns, start=1):
        max_len = len(col_name)
        for rec in records[:200]:
            max_len = max(max_len, len(str(rec.get(col_name, ""))))
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 3, 12), 48)


# ---------------------------------------------------------------------------
# CLI entrypoint
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Fetch MCA Master Data & AOC-4 filing history via FileSure API and export to Excel."
    )
    parser.add_argument("--input", "-i", required=True, help="Input CSV or Excel (.xlsx/.xls) containing CINs.")
    parser.add_argument("--output", "-o", default="aoc4_report.xlsx", help="Output Excel (.xlsx) path.")
    parser.add_argument("--cin-column", help="Optional exact column name containing CINs (auto-detected if omitted).")
    parser.add_argument("--cache-dir", default="cache", help="Directory for cached API JSON responses.")
    parser.add_argument("--no-cache", action="store_true", help="Disable reading/writing JSON cache.")
    parser.add_argument("--refresh", action="store_true", help="Ignore existing cache and re-fetch from API.")
    parser.add_argument("--delay", type=float, default=0.3, help="Seconds between API requests (default: 0.3).")
    parser.add_argument("--estimate-only", action="store_true", help="Validate CINs and print estimated API cost only.")
    parser.add_argument("--demo", action="store_true", help="Generate a mock Excel report without calling any API.")
    parser.add_argument("--yes", "-y", action="store_true", help="Skip live API cost confirmation prompt.")
    return parser.parse_args()


def main() -> int:
    load_dotenv(Path(".env"))
    load_dotenv(Path(__file__).resolve().parent / ".env")
    args = parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    cins, issues = read_cin_input(input_path, cin_column=args.cin_column)
    print(f"Loaded {len(cins)} unique CIN(s) from {input_path} ({len(issues)} validation note(s)).")

    if not cins:
        print("No valid CINs to process. Writing validation report only.")
        write_excel_report(output_path, [], [], issues, demo=args.demo)
        print(f"Saved report to {output_path.resolve()}")
        return 0

    est_per_cin = EST_MASTER_COST_INR + EST_FILINGS_COST_INR
    est_total = len(cins) * est_per_cin
    print(
        f"Estimated FileSure live cost (assuming 1 filings page per CIN, no cache hits): "
        f"~₹{est_total:,.2f} + GST ({len(cins)} × ₹{est_per_cin:.2f}). "
        f"Sandbox keys (fsk_test_...) are free."
    )

    if args.estimate_only:
        return 0

    summaries: list[dict[str, Any]] = []
    history: list[dict[str, Any]] = []

    if args.demo:
        print("Running in --demo mode (mock data, no API calls).")
        for idx, cin in enumerate(cins):
            master, filings = build_demo_response(cin, idx)
            summary, aoc4_rows = normalize_company(cin, master, filings)
            summaries.append(summary)
            history.extend(aoc4_rows)
    else:
        api_key = os.environ.get("FILESURE_API_KEY", "").strip()
        base_url = os.environ.get("FILESURE_BASE_URL", DEFAULT_BASE_URL).strip()
        if not api_key:
            print(
                "Error: FILESURE_API_KEY is not set.\n"
                "  • Copy .env.example to .env and add your FileSure key, OR\n"
                "  • Run with --demo to preview the Excel report using mock data.",
                file=sys.stderr,
            )
            return 2

        is_test_key = api_key.startswith("fsk_test_")
        if not is_test_key and not args.yes:
            reply = input(
                f"Proceed with LIVE API calls for {len(cins)} CIN(s) (~₹{est_total:,.2f} + GST max)? [y/N]: "
            ).strip().lower()
            if reply not in {"y", "yes"}:
                print("Aborted by user.")
                return 0

        cache_dir = None if args.no_cache else Path(args.cache_dir)
        client = FileSureClient(
            api_key=api_key,
            base_url=base_url,
            cache_dir=cache_dir,
            refresh=args.refresh,
            delay_seconds=args.delay,
        )

        for idx, cin in enumerate(cins, start=1):
            print(f"[{idx}/{len(cins)}] Fetching {cin} ...", end=" ", flush=True)
            try:
                master = client.get_company_master(cin)
                all_filings = client.get_all_filings(cin)
                summary, aoc4_rows = normalize_company(cin, master, all_filings)
                summaries.append(summary)
                history.extend(aoc4_rows)
                print(f"OK ({len(aoc4_rows)} AOC-4 filing(s))")
            except PermissionError as exc:
                print(f"FAILED ({exc})")
                raise
            except Exception as exc:
                print(f"ERROR ({exc})")
                summaries.append({
                    "CIN": cin,
                    "Fetch Status": "ERROR",
                    "Error": str(exc),
                    "Total AOC-4 Filings": 0,
                    "Total All Filings Indexed": 0,
                })
                issues.append({
                    "Row": "-",
                    "Input Value": cin,
                    "Issue Type": "API Error",
                    "Details": str(exc),
                })

    write_excel_report(output_path, summaries, history, issues, demo=args.demo)
    print(f"\nReport saved to: {output_path.resolve()}")
    print(f"  • Summary rows : {len(summaries)}")
    print(f"  • AOC-4 filings: {len(history)}")
    print(f"  • Notes/Errors : {len(issues)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
