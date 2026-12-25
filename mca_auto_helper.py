"""Local Desktop Auto-Helper for MCA V3 'Check Annual Filing Status V3'.

₹0 cost, works with your normal (non-CA) MCA V3 login, ZERO copy-pasting!

How it works:
  1. Opens a real, visible Chrome/Chromium window on your desktop.
  2. You log in to MCA V3 personally (script NEVER reads or stores passwords).
  3. Reads your Excel/CSV list of CINs and/or Company Names (skips any sheet
     named 'MCA ID Pass' or password sheets).
  4. For each company:
       - Automatically types the CIN (or Company Name) and clicks Search.
       - Automatically clicks the exact matching row so the 'Enter Captcha'
         popup appears on screen.
       - PAUSES while YOU type the CAPTCHA and click Submit.
       - The moment the Annual Filing Status table loads, automatically reads
         every SRN / Form / FY End Date, saves straight to Excel (.xlsx),
         clicks Back, and moves to the next company!

Never solves, guesses, clicks through, OCRs, or bypasses any CAPTCHA.

Usage:
  Double-click Run_MCA_Auto_Helper.bat
  (or run: python mca_auto_helper.py --input companies.xlsx --output mca_aoc4_results.xlsx)
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from playwright.sync_api import Page, sync_playwright

import mca_parser as mca

DEFAULT_TARGET_FYS = ["FY 2023-24", "FY 2024-25", "FY 2025-26"]
DEFAULT_OUTPUT = "mca_aoc4_results.xlsx"

CIN_EXACT_RE = re.compile(r"^[LU][0-9]{5}[A-Z]{2}[0-9]{4}[A-Z]{3}[0-9]{6}$")
LLPIN_RE = re.compile(r"^[A-Z]{3}-[0-9]{4}$")
SKIP_SHEET_WORDS = ("pass", "password", "credential", "login", "secret")


# ---------------------------------------------------------------------------
# Input reader (handles simple CIN CSVs AND 'ROC Status Master' workbooks)
# ---------------------------------------------------------------------------

def _pick_data_sheet(wb: openpyxl.Workbook, requested: str | None) -> str:
    if requested:
        if requested not in wb.sheetnames:
            raise ValueError(f"Sheet '{requested}' not found. Available: {wb.sheetnames}")
        return requested
    # Prefer 'ROC Status Master' if present, while explicitly skipping password sheets
    for name in wb.sheetnames:
        if name.strip().lower() == "roc status master":
            return name
    for name in wb.sheetnames:
        low = name.strip().lower()
        if any(w in low for w in SKIP_SHEET_WORDS):
            continue
        return name
    raise ValueError("No non-password data sheet found in workbook.")


def _detect_header_row(rows: list[tuple[Any, ...]]) -> tuple[int, list[str]]:
    """Find the header row (scans first 10 rows so merged title banners are skipped)."""
    best_idx = 0
    best_score = -1
    best_headers: list[str] = []
    for idx, row in enumerate(rows[:10]):
        headers = [str(c or "").strip() for c in row]
        score = 0
        for h in headers:
            hl = re.sub(r"[^a-z0-9]", "", h.lower())
            if hl in {"cin", "companycin", "cinno", "cinnumber"}:
                score += 10
            elif "company" in hl or "llpname" in hl or "entityname" in hl:
                score += 8
            elif "aoc4" in hl or "status" in hl or "srn" in hl:
                score += 3
        if score > best_score:
            best_score = score
            best_idx = idx
            best_headers = headers
    return best_idx, best_headers


def _find_col(headers: list[str], candidates: tuple[str, ...]) -> int | None:
    norm_headers = [re.sub(r"[^a-z0-9]", "", h.lower()) for h in headers]
    for cand in candidates:
        for i, nh in enumerate(norm_headers):
            if nh == cand:
                return i
    for cand in candidates:
        for i, nh in enumerate(norm_headers):
            if cand in nh:
                return i
    return None


def load_company_list(input_path: Path, sheet_name: str | None = None) -> list[dict[str, str]]:
    """Return list of items: {'cin': ..., 'company_name': ..., 'notes': ...}."""
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    suffix = input_path.suffix.lower()
    raw_rows: list[tuple[Any, ...]] = []

    if suffix == ".csv":
        with input_path.open("r", encoding="utf-8-sig", newline="") as fh:
            raw_rows = [tuple(r) for r in csv.reader(fh)]
    elif suffix in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
        try:
            chosen = _pick_data_sheet(wb, sheet_name)
            ws = wb[chosen]
            raw_rows = list(ws.iter_rows(values_only=True))
            print(f"Reading sheet: '{chosen}' ({len(raw_rows)} row(s))")
        finally:
            wb.close()
    elif suffix == ".xls":
        import xlrd
        book = xlrd.open_workbook(str(input_path))
        sheet_names = book.sheet_names()
        chosen = sheet_name or next(
            (n for n in sheet_names if n.strip().lower() == "roc status master"),
            next(n for n in sheet_names if not any(w in n.lower() for w in SKIP_SHEET_WORDS)),
        )
        sh = book.sheet_by_name(chosen)
        raw_rows = [tuple(sh.cell_value(r, c) for c in range(sh.ncols)) for r in range(sh.nrows)]
        print(f"Reading sheet: '{chosen}' ({len(raw_rows)} row(s))")
    else:
        raise ValueError(f"Unsupported file type: {suffix}. Use .xlsx, .xls, or .csv.")

    if not raw_rows:
        return []

    hdr_idx, headers = _detect_header_row(raw_rows)
    cin_col = _find_col(headers, ("cin", "companycin", "cinnumber", "cinno", "corporateidentificationnumber"))
    name_col = _find_col(headers, ("companyllpname", "companyname", "llpname", "entityname", "name"))
    type_col = _find_col(headers, ("entitytype", "type"))

    if cin_col is None and name_col is None:
        if len(headers) == 1:
            cin_col = 0
        else:
            raise ValueError(f"Could not find CIN or Company Name column in headers: {headers}")

    items: list[dict[str, str]] = []
    seen_keys: set[str] = set()

    for r in raw_rows[hdr_idx + 1 :]:
        raw_cin = str(r[cin_col] or "").strip() if cin_col is not None and cin_col < len(r) else ""
        raw_name = str(r[name_col] or "").strip() if name_col is not None and name_col < len(r) else ""
        raw_type = str(r[type_col] or "").strip() if type_col is not None and type_col < len(r) else ""

        clean_cin = re.sub(r"\s+", "", raw_cin).upper()
        clean_name = re.sub(r"\s+", " ", raw_name).strip()

        if not clean_cin and not clean_name:
            continue
        if clean_cin and not CIN_EXACT_RE.match(clean_cin) and not LLPIN_RE.match(clean_cin):
            # Ignore non-CIN junk if we don't have a company name either
            if not clean_name:
                continue
            clean_cin = ""

        dedup_key = clean_cin or clean_name.upper()
        if dedup_key in seen_keys:
            continue
        seen_keys.add(dedup_key)

        items.append({
            "cin": clean_cin,
            "company_name": clean_name,
            "entity_type": raw_type,
        })

    return items


# ---------------------------------------------------------------------------
# Resume helper (loads prior output workbook so progress is never lost)
# ---------------------------------------------------------------------------

def load_existing_progress(output_path: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], set[str]]:
    if not output_path.is_file():
        return [], [], set()
    summaries, all_filings, _, _ = mca.load_resume_workbook(output_path.read_bytes())
    done_keys: set[str] = set()
    for s in summaries:
        status = str(s.get("Record Status", ""))
        if status in {"Checked", "No Records"}:
            cin = str(s.get("CIN", "")).strip().upper()
            name = str(s.get("Company Name", "")).strip().upper()
            if cin:
                done_keys.add(cin)
            if name:
                done_keys.add(name)
    return summaries, all_filings, done_keys


def save_progress(
    output_path: Path,
    summaries: list[dict[str, Any]],
    all_filings: list[dict[str, Any]],
    target_fys: list[str],
    pending_items: list[dict[str, str]],
) -> None:
    pending_labels = [p["cin"] or p["company_name"] for p in pending_items]
    mca.write_mca_excel_report(output_path, summaries, all_filings, target_fys, pending_cins=pending_labels)


# ---------------------------------------------------------------------------
# Playwright page inspection & interaction helpers (NO CAPTCHA solving!)
# ---------------------------------------------------------------------------

def _normalize_name(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", (name or "").lower()).strip()


def _dismiss_language_prompt(page: Page) -> bool:
    """Auto-click 'English' if MCA shows its language selector splash page."""
    try:
        lang_btn = page.evaluate(
            """() => {
                const body = (document.body.innerText || '').toLowerCase();
                const looksLikeLang = body.includes('select language') ||
                    body.includes('choose your preferred language') ||
                    (body.includes('english') && body.includes('हिन्दी'));
                if (!looksLikeLang) return false;
                const candidates = Array.from(document.querySelectorAll('button, a, div[role="button"], input[type="button"], span'));
                for (const el of candidates) {
                    const txt = (el.innerText || el.value || '').trim();
                    if (txt.toLowerCase() === 'english' && el.offsetParent !== null) {
                        el.click();
                        return true;
                    }
                }
                return false;
            }"""
        )
        if lang_btn:
            page.wait_for_timeout(1500)
            return True
    except Exception:
        pass
    return False


def _is_on_login_page(page: Page) -> bool:
    url = (page.url or "").lower()
    if "fologin" in url or "login.html" in url:
        return True
    try:
        return page.locator("input[type='password']").count() > 0
    except Exception:
        return False


def _has_search_box(page: Page) -> bool:
    try:
        return page.locator("#masterdata-search-box").count() > 0 and page.locator("#masterdata-search-box").first.is_visible()
    except Exception:
        return False


def _navigate_via_menu_to_annual_filing(page: Page) -> bool:
    """Use MCA's own navigation menu instead of hard page.goto (avoids language splash)."""
    try:
        _dismiss_language_prompt(page)
        # If mobile/hamburger menu button is visible, open it
        for menu_sel in ("button:has-text('Open menu')", "[aria-label*='Open menu' i]", "button.navbar-toggler"):
            loc = page.locator(menu_sel)
            if loc.count() > 0 and loc.first.is_visible():
                loc.first.click(timeout=3000)
                page.wait_for_timeout(500)
                break
        # Click MCA Services -> FO Services -> Check Annual Filing Status V3
        for label in ("MCA Services", "FO Services", "Check Annual Filing Status V3"):
            item = page.get_by_text(label, exact=True)
            if item.count() > 0 and item.first.is_visible():
                item.first.click(timeout=4000)
                page.wait_for_timeout(800)
        page.wait_for_timeout(1000)
        return _has_search_box(page)
    except Exception:
        return False


def _ensure_on_search_page(page: Page) -> None:
    """Wait until the user is logged in and on Check Annual Filing Status V3."""
    _dismiss_language_prompt(page)

    if not _has_search_box(page):
        print("\n" + "=" * 68)
        print("  1. In the Chrome window, make sure English is selected.")
        print("  2. Log in with your own MCA V3 ID & Password.")
        print("  3. Go to: MCA Services -> FO Services -> Check Annual Filing Status V3")
        print("     (Keep that page open with the search box visible!)")
        print("=" * 68)
        while True:
            input("  Press ENTER here once the search box is visible in Chrome... ")
            _dismiss_language_prompt(page)
            if _has_search_box(page):
                break
            if _is_on_login_page(page):
                print("  [!] Still on the login page — please finish logging in inside Chrome first.")
                continue
            print("  [!] Search box not detected yet — trying MCA menu...")
            if _navigate_via_menu_to_annual_filing(page):
                break
            print("  [!] Please open 'MCA Services -> FO Services -> Check Annual Filing Status V3' in Chrome.")

    page.locator("#masterdata-search-box").first.wait_for(state="visible", timeout=60000)


def _search_query(page: Page, query: str) -> None:
    box = page.locator("#masterdata-search-box").first
    box.wait_for(state="visible", timeout=20000)
    box.click()
    box.fill("")
    box.fill(query)
    page.wait_for_timeout(300)

    # Click the search magnifying glass icon next to the input
    icon_clicked = False
    for sel in (
        "img[alt*='Check Annual Filing Status Search' i]",
        "img[alt*='Search' i]",
        ".search-icon",
        "button[type='submit']",
    ):
        loc = page.locator(sel)
        if loc.count() > 0:
            try:
                loc.first.click(timeout=3000)
                icon_clicked = True
                break
            except Exception:
                continue
    if not icon_clicked:
        box.press("Enter")


def _extract_visible_search_matches(page: Page) -> list[dict[str, Any]]:
    """Read visible rows from the search match table (after search, before clicking row)."""
    return page.evaluate(
        """() => {
            const tables = Array.from(document.querySelectorAll('table')).filter(t => {
                const style = window.getComputedStyle(t);
                return style.display !== 'none' && style.visibility !== 'hidden' && t.offsetParent !== null;
            });
            for (const table of tables) {
                const headers = Array.from(table.querySelectorAll('th')).map(th => (th.innerText || '').trim().toLowerCase());
                const isSearchTable = headers.some(h => h.includes('company') || h.includes('cin')) &&
                                      !headers.some(h => h.includes('srn'));
                if (!isSearchTable) continue;
                const rows = Array.from(table.querySelectorAll('tbody tr'));
                const results = [];
                rows.forEach((tr, idx) => {
                    const tds = Array.from(tr.querySelectorAll('td'));
                    if (tds.length < 3) return;
                    const text = tds.map(td => (td.innerText || '').trim());
                    // Handle optional leading Sr. No. column
                    const offset = /^\\d+$/.test(text[0]) ? 1 : 0;
                    results.push({
                        rowIndex: idx,
                        name: text[offset] || '',
                        cin: text[offset + 1] || '',
                        state: text[offset + 2] || '',
                        status: text[offset + 3] || '',
                        raw: text,
                    });
                });
                if (results.length > 0) return results;
            }
            return [];
        }"""
    )


def _is_annual_filing_table_visible(page: Page) -> bool:
    return page.evaluate(
        """() => {
            const tables = Array.from(document.querySelectorAll('table')).filter(t => {
                const style = window.getComputedStyle(t);
                return style.display !== 'none' && style.visibility !== 'hidden' && t.offsetParent !== null;
            });
            for (const t of tables) {
                const thText = Array.from(t.querySelectorAll('th')).map(th => (th.innerText || '').trim().toLowerCase()).join(' ');
                if (thText.includes('srn') && (thText.includes('eform') || thText.includes('form'))) {
                    return true;
                }
            }
            return false;
        }"""
    )


def _is_captcha_modal_visible(page: Page) -> bool:
    return page.evaluate(
        """() => {
            const body = (document.body.innerText || '').toLowerCase();
            return body.includes('enter captcha') || body.includes('enter the value');
        }"""
    )


def _extract_filing_table_data(page: Page) -> tuple[str, list[dict[str, str]]]:
    """Read Company Name and every SRN/Form/FY End row from the visible results table."""
    data = page.evaluate(
        """() => {
            let companyName = '';
            const bodyText = document.body.innerText || '';
            const m = bodyText.match(/Company\\s*\\/?\\s*LLP\\s*Name\\s*:\\s*(.+)/i);
            if (m) companyName = m[1].split('\\n')[0].trim();

            const tables = Array.from(document.querySelectorAll('table')).filter(t => {
                const style = window.getComputedStyle(t);
                return style.display !== 'none' && style.visibility !== 'hidden' && t.offsetParent !== null;
            });
            for (const t of tables) {
                const thText = Array.from(t.querySelectorAll('th')).map(th => (th.innerText || '').trim().toLowerCase()).join(' ');
                if (!(thText.includes('srn') && (thText.includes('eform') || thText.includes('form')))) continue;
                const rows = [];
                for (const tr of Array.from(t.querySelectorAll('tbody tr'))) {
                    const tds = Array.from(tr.querySelectorAll('td')).map(td => (td.innerText || '').trim());
                    if (tds.length >= 3 && tds[0]) {
                        rows.push(tds.join('\\t'));
                    }
                }
                return { companyName, rawRows: rows };
            }
            return { companyName, rawRows: [] };
        }"""
    )
    comp_name = data.get("companyName", "")
    raw_text = "\n".join(data.get("rawRows", []))
    parsed = mca.parse_mca_filing_table(raw_text)
    return comp_name, parsed


def _click_match_cin_link(page: Page, target_cin: str) -> bool:
    """Click the exact underlined CIN link in the search results table."""
    clicked = page.evaluate(
        """(cin) => {
            const tables = Array.from(document.querySelectorAll('table')).filter(t => {
                const style = window.getComputedStyle(t);
                return style.display !== 'none' && style.visibility !== 'hidden' && t.offsetParent !== null;
            });
            for (const table of tables) {
                const rows = Array.from(table.querySelectorAll('tbody tr'));
                for (const tr of rows) {
                    if ((tr.innerText || '').toUpperCase().includes(cin.toUpperCase())) {
                        const target = Array.from(tr.querySelectorAll('a, span, td')).find(
                            el => (el.innerText || '').trim().toUpperCase() === cin.toUpperCase()
                        );
                        if (target) {
                            target.click();
                            return true;
                        }
                    }
                }
            }
            return false;
        }""",
        target_cin,
    )
    return bool(clicked)


def _click_back_to_search(page: Page) -> None:
    """Click the Back button after capturing results so we stay inside the logged-in SPA
    without triggering MCA's language splash redirect."""
    if _has_search_box(page):
        return
    try:
        # Scroll to bottom where MCA's Back button lives and click it
        clicked = page.evaluate(
            """() => {
                const btns = Array.from(document.querySelectorAll('button, a, input[type="button"]'));
                for (const el of btns) {
                    const txt = (el.innerText || el.value || '').trim().toLowerCase();
                    if (txt === 'back' && el.offsetParent !== null) {
                        el.scrollIntoView({ block: 'center' });
                        el.click();
                        return true;
                    }
                }
                return false;
            }"""
        )
        if clicked:
            for _ in range(16):
                page.wait_for_timeout(500)
                if _has_search_box(page):
                    return
                if _dismiss_language_prompt(page):
                    break
    except Exception:
        pass

    # Fallback: use MCA's own menu navigation rather than hard page.goto
    if _navigate_via_menu_to_annual_filing(page):
        return

    # Last resort: ask user cleanly instead of bouncing them back to language splash
    print("  [!] Please click 'Back' (or open 'Check Annual Filing Status V3') in Chrome.")
    _ensure_on_search_page(page)


# ---------------------------------------------------------------------------
# Interactive Windows file picker when launched by double-click
# ---------------------------------------------------------------------------

def pick_input_file_dialog() -> Path | None:
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        chosen = filedialog.askopenfilename(
            title="Select your Excel or CSV file of Companies / CINs",
            filetypes=[("Excel or CSV files", "*.xlsx *.xlsm *.xls *.csv"), ("All files", "*.*")],
        )
        root.destroy()
        return Path(chosen) if chosen else None
    except Exception:
        return None


# ---------------------------------------------------------------------------
# Main workflow
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="MCA V3 Desktop Auto-Helper (human solves CAPTCHA).")
    p.add_argument("--input", "-i", help="Excel/CSV path containing CINs and/or Company Names.")
    p.add_argument("--sheet", help="Optional Excel sheet name (auto-picks 'ROC Status Master' if present).")
    p.add_argument("--output", "-o", default=DEFAULT_OUTPUT, help=f"Output Excel report (default: {DEFAULT_OUTPUT}).")
    p.add_argument("--fys", nargs="+", default=DEFAULT_TARGET_FYS, help="Financial years to track (e.g. 'FY 2024-25' 'FY 2025-26').")
    p.add_argument("--captcha-timeout", type=int, default=300, help="Seconds to wait for human CAPTCHA entry (default: 300).")
    p.add_argument("--recheck", action="store_true", help="Do not skip companies already saved in output Excel.")
    return p.parse_args()


def main() -> int:
    args = parse_args()

    input_path: Path | None = Path(args.input) if args.input else None
    if input_path is None:
        print("Select your Excel/CSV company list in the file picker...")
        input_path = pick_input_file_dialog()
        if input_path is None:
            typed = input("Or type/drag-drop the full path to your .xlsx/.csv file here: ").strip().strip('"')
            if not typed:
                print("No file selected. Exiting.")
                return 0
            input_path = Path(typed)

    output_path = Path(args.output)
    if not output_path.is_absolute():
        output_path = Path(__file__).resolve().parent / output_path

    items = load_company_list(input_path, sheet_name=args.sheet)
    print(f"Loaded {len(items)} unique company/CIN item(s) from {input_path.name}")
    if not items:
        print("Nothing to process.")
        return 0

    summaries, all_filings, done_keys = ([], [], set()) if args.recheck else load_existing_progress(output_path)
    queue: list[dict[str, str]] = []
    for item in items:
        if (item["cin"] and item["cin"] in done_keys) or (
            item["company_name"] and item["company_name"].upper() in done_keys
        ):
            continue
        queue.append(item)

    if done_keys:
        print(f"Resuming: {len(summaries)} already saved in {output_path.name}, {len(queue)} remaining.")
    if not queue:
        print(f"All companies are already saved in {output_path}!")
        return 0

    target_fys = list(args.fys)
    print(f"Output Excel (auto-saved after every company): {output_path}")
    print(f"Target FY columns: {', '.join(target_fys)}")
    print("\nLaunching visible Chrome window...")

    profile_dir = Path(__file__).resolve().parent / "browser_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as pw:
        # Persistent profile keeps English language choice & login cookies across runs
        context = pw.chromium.launch_persistent_context(
            user_data_dir=str(profile_dir),
            headless=False,
            no_viewport=True,
            args=["--start-maximized"],
        )
        page = context.pages[0] if context.pages else context.new_page()

        try:
            page.goto("https://www.mca.gov.in", wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2000)
            _dismiss_language_prompt(page)
            _ensure_on_search_page(page)

            total = len(queue)
            for idx, item in enumerate(queue, start=1):
                query = item["cin"] or item["company_name"]
                label = item["company_name"] or item["cin"]
                print(f"\n[{idx}/{total}] Searching: {label} ({query})")

                # Re-check session / language prompt hasn't redirected
                _dismiss_language_prompt(page)
                if _is_on_login_page(page):
                    print("  Session expired — please log back in inside Chrome.")
                    _ensure_on_search_page(page)

                if not _has_search_box(page):
                    _click_back_to_search(page)
                    if _is_on_login_page(page):
                        _ensure_on_search_page(page)

                _search_query(page, query)

                # Wait up to 10s for search results table to appear
                matches: list[dict[str, Any]] = []
                deadline = time.time() + 10
                while time.time() < deadline:
                    matches = _extract_visible_search_matches(page)
                    if matches:
                        break
                    page.wait_for_timeout(400)

                matched_cin = item["cin"]
                matched_name = item["company_name"]
                matched_state = ""
                matched_status = ""

                if not matches:
                    print("  [!] No match found automatically.")
                    ans = input("      Press ENTER to mark 'Not Found' and continue (or type 'r' to wait/retry after clicking manually): ").strip().lower()
                    if ans != "r":
                        summary = mca.build_mca_summary_row(
                            cin=matched_cin,
                            company_name=matched_name,
                            state="",
                            mca_status="",
                            filings=[],
                            target_fys=target_fys,
                            record_status="No Records",
                            notes="No match returned on MCA search.",
                        )
                        summaries.append(summary)
                        save_progress(output_path, summaries, all_filings, target_fys, queue[idx:])
                        continue
                else:
                    # Try exact CIN or exact normalized name auto-click
                    chosen = None
                    if item["cin"]:
                        for m in matches:
                            if m["cin"].strip().upper() == item["cin"]:
                                chosen = m
                                break
                    if chosen is None and item["company_name"]:
                        norm_target = _normalize_name(item["company_name"])
                        exact_matches = [m for m in matches if _normalize_name(m["name"]) == norm_target]
                        if len(exact_matches) == 1:
                            chosen = exact_matches[0]
                    if chosen is None and len(matches) == 1:
                        chosen = matches[0]

                    if chosen is not None:
                        matched_cin = chosen["cin"].strip().upper() or matched_cin
                        matched_name = chosen["name"].strip() or matched_name
                        matched_state = chosen["state"].strip()
                        matched_status = chosen["status"].strip()
                        print(f"  -> Matched: {matched_name} | {matched_cin} | {matched_state} | {matched_status}")
                        _click_match_cin_link(page, matched_cin)
                    else:
                        print(f"  -> Multiple matches ({len(matches)}) found:")
                        for m_i, m in enumerate(matches[:10], start=1):
                            print(f"     {m_i}. {m['name']} | {m['cin']} | {m['state']} | {m['status']}")
                        print("  >>> Please CLICK the exact right company's CIN link directly in Chrome...")

                # Now wait (read-only!) for the HUMAN to solve the CAPTCHA and submit
                print("  >>> Please type the CAPTCHA in Chrome and click Submit...")
                wait_deadline = time.time() + args.captcha_timeout
                loaded = False
                while time.time() < wait_deadline:
                    if _is_annual_filing_table_visible(page):
                        loaded = True
                        break
                    if _is_on_login_page(page):
                        print("  Session expired during wait. Please log back in.")
                        _ensure_on_search_page(page)
                        break
                    page.wait_for_timeout(500)

                if not loaded:
                    print("  [!] Timed out waiting for Annual Filing Status table; marking as Skipped.")
                    summary = mca.build_mca_summary_row(
                        cin=matched_cin,
                        company_name=matched_name,
                        state=matched_state,
                        mca_status=matched_status,
                        filings=[],
                        target_fys=target_fys,
                        record_status="Skipped",
                        notes="Timed out waiting for CAPTCHA / filing table.",
                    )
                    summaries.append(summary)
                    save_progress(output_path, summaries, all_filings, target_fys, queue[idx:])
                    _click_back_to_search(page)
                    continue

                # Give table rows a brief moment to settle
                page.wait_for_timeout(600)
                page_comp_name, parsed_rows = _extract_filing_table_data(page)
                final_name = page_comp_name or matched_name

                summary = mca.build_mca_summary_row(
                    cin=matched_cin,
                    company_name=final_name,
                    state=matched_state,
                    mca_status=matched_status,
                    filings=parsed_rows,
                    target_fys=target_fys,
                    record_status="Checked" if parsed_rows else "No Records",
                    notes=f"Auto-captured from MCA V3 on {datetime.now().strftime('%Y-%m-%d %H:%M')}",
                )
                summaries = [s for s in summaries if not (matched_cin and s.get("CIN") == matched_cin)]
                summaries.append(summary)
                all_filings = [f for f in all_filings if not (matched_cin and f.get("CIN") == matched_cin)]
                for r in parsed_rows:
                    all_filings.append({
                        "CIN": matched_cin,
                        "Company Name": final_name,
                        "Financial Year": r["Financial Year"],
                        "FY End / Event Date": r["FY End / Event Date"],
                        "Form": r["Form"],
                        "SRN": r["SRN"],
                    })

                save_progress(output_path, summaries, all_filings, target_fys, queue[idx:])

                aoc4_cnt = sum(1 for r in parsed_rows if mca.AOC4_FORM_REGEX.match(r["Form"]))
                latest_fy = summary.get("Latest AOC-4 FY") or "-"
                latest_srn = summary.get("Latest AOC-4 SRN") or "-"
                print(f"  [SAVED] {final_name} ({matched_cin}) | Filings: {len(parsed_rows)} | AOC-4: {aoc4_cnt} | Latest: {latest_fy} ({latest_srn})")

                _click_back_to_search(page)

            print("\n" + "=" * 68)
            print(f"  ALL DONE! Saved {len(summaries)} company record(s) to:")
            print(f"  {output_path}")
            print("=" * 68)
        except KeyboardInterrupt:
            print(f"\nStopped by user. All completed companies are already saved in: {output_path}")
        finally:
            try:
                context.close()
            except Exception:
                pass

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
