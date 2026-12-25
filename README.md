# MCA AOC-4 Filing Status Tracker

A Streamlit web app (plus optional CLI) to track **Form AOC-4** (and MGT-7/7A) filing status from the Indian Ministry of Corporate Affairs (MCA V3) and export a color-coded **Excel (`.xlsx`)** report.

## Three Ways to Use This Project

### 1. Desktop Auto-Helper — Zero Copy-Paste, ₹0 Cost (Best for 10–200 Companies!)
Double-click **`Run_MCA_Auto_Helper.bat`** (Windows) or run:
```powershell
pip install playwright
playwright install chromium
python mca_auto_helper.py
```
1. Pick your Excel/CSV company list (automatically supports **`ROC Status Master`** sheets with merged title banners and **both CIN and blank-CIN Company Name lookups**; skips any password/credential sheet).
2. A visible Chrome window opens — **log in to MCA V3 once** personally.
3. For every company automatically: the script **types the CIN/Name → clicks Search → clicks the matching row** (and saves the discovered CIN if it was blank!).
4. **You only type the CAPTCHA & click Submit.**
5. The moment the filing table loads, it **reads every SRN / Form / FY End Date automatically, saves straight into `mca_aoc4_results.xlsx`, clicks Back, and moves to the next company!**
   - Stop anytime with `Ctrl+C` and re-run later — it automatically resumes where you left off.

### 2. Free MCA V3 Guided Tracker (Streamlit Web App — ₹0 Cost)
Works side-by-side with your own normal (non-CA) MCA V3 login:
1. Upload a CSV/Excel list of CINs (or paste them) to build your queue.
2. Click the copy icon on the current CIN and open **MCA Check Annual Filing Status V3** (`mca.gov.in`).
3. Search the CIN, click the company row, and complete the **Enter Captcha** prompt yourself on MCA.
4. Select and copy the results table from MCA V3 → paste it into the app → click **Parse & Save Filing Status**.
   - Automatically parses `SRN`, `EformName` (`AOC-4`, `AOC-4 XBRL`, `AOC-4 CFS`, `AOC-4 NBFC`, `MGT-7`, `MGT-7A`, `ADT-1`, etc.), and `Financial Year End Date`.
   - Builds **FY-by-FY columns** (`AOC-4 FY 2023-24`, `FY 2024-25`, `FY 2025-26`, etc.) with green/orange Excel formatting.
   - **Resume anytime:** every downloaded `.xlsx` report includes a `Pending Queue` sheet — re-upload it tomorrow to pick up right where you left off!

### 2. Optional Paid API Mode (FileSure)
For huge bulk batches (hundreds/thousands of CINs) where you prefer automated pay-per-call lookups.

| Provider | Master Data (Latest BS Date) | Year-by-Year AOC-4 History | Public Pricing | Free Sandbox |
| --- | --- | --- | --- | --- |
| **FileSure** (`api.filesure.in`) | Yes (`GET /v1/companies/{cin}`) | **Yes** (`GET /v1/companies/{cin}/filings`) | **₹5/call** (+18% GST) for master & filings list | Yes (free) |
| **Sandbox** (`sandbox.co.in`) | Yes (`POST /kyc/mca/company/master-data`) | Via consent-based EntityLocker | Custom / wallet | Yes |
| **API Setu** (`apisetu.gov.in`) | Yes (org partner approval required) | Limited / master-data focused | Free (govt approval) | Approval needed |
| **Surepass** (`surepass.io`) | Yes | Yes (Filed Documents Pull API) | Sales quote | Yes |
| **Decentro** (`decentro.tech`) | Yes | Yes (Company Financials API) | Sales quote | Yes |

> **Cost optimization built into this script:** Instead of calling the API separately for `AOC-4`, `AOC-4 XBRL`, `AOC-4 CFS`, and `AOC-4 NBFC`, the script fetches all filings once per company (`limit=200`) and filters for every `AOC-4` variant locally. It also caches JSON responses in `cache/` so re-running never bills the same CIN twice.
>
> Estimated live cost: **~₹10 + GST per CIN** (₹5 master data + ₹5 filings list for companies with ≤200 total filings). No ₹330 "Company Unlock" is needed unless you also want to download raw PDFs or extract P&L/Balance Sheet line items.

---

## Setup & Running the Streamlit Web App

### Run locally
```powershell
pip install -r requirements.txt
streamlit run streamlit_app.py
```
Then open the printed `http://localhost:8501` URL in your browser.
- Start in **Demo Mode (Free Mock Data)** to preview the UI and download the Excel report immediately.
- Switch to **FileSure API (Sandbox / Live)** in the sidebar and enter your `fsk_test_...` or `fsk_live_...` key.

### Deploy on Streamlit Community Cloud (from GitHub)
1. Go to [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub (`Celtz2610`).
2. Click **Create app** → select the repository `Celtz2610/mca-aoc4-checker` → branch `main` → main file path `streamlit_app.py`.
3. *(Optional)* In **Advanced settings → Secrets**, paste:
   ```toml
   FILESURE_API_KEY = "fsk_test_your_key_here"
   ```
   *(Or leave Secrets blank and type your key in the app sidebar per session.)*
4. Click **Deploy!**

---

## Setup (CLI Alternative)

1. Install dependencies (if not already installed):
   ```powershell
   pip install -r requirements.txt
   ```
2. Copy `.env.example` to `.env`:
   ```powershell
   Copy-Item .env.example .env
   ```
3. Sign up at [filesure.in](https://www.filesure.in) to get your API key:
   - Start with a **free sandbox key** (`fsk_test_...`) to verify the flow.
   - Switch to a **live key** (`fsk_live_...`) and add prepaid wallet balance when ready.
4. Put your key in `.env`:
   ```env
   FILESURE_API_KEY=fsk_test_your_key_here
   ```
   *(Do not commit `.env` or paste your key into chat.)*

---

## Usage

### 1. Preview the Excel report format right now (no API key needed)
```powershell
python fetch_aoc4_status.py --input sample_cins.csv --output demo_report.xlsx --demo
```

### 2. Validate your CIN list & estimate API cost (no API calls)
```powershell
python fetch_aoc4_status.py --input your_companies.xlsx --estimate-only
```

### 3. Run live (or sandbox) fetch
```powershell
python fetch_aoc4_status.py --input your_companies.xlsx --output aoc4_report.xlsx
```

Optional flags:
- `--cin-column "Company CIN"` — if auto-detection doesn't match your header name.
- `--refresh` — ignore local `cache/` and re-fetch fresh data from the API.
- `--no-cache` — don't save or read JSON cache files.
- `--delay 0.5` — adjust delay between requests (seconds).
- `--yes` — skip live cost confirmation prompt.

---

## Output Excel Workbook (`aoc4_report.xlsx`)

1. **`Summary`** — One row per unique CIN: Company Name, MCA Status, RoC, Date of Incorporation, Last AGM Date, Latest Balance Sheet Date, AOC-4 Status, Total AOC-4 Filings, Latest AOC-4 Filing Date, Latest AOC-4 Form Type, AOC-4 Variants Filed, Fetch Status, Error.
2. **`AOC-4 History`** — One row per AOC-4 filing across all companies, sorted by filing date (newest first), including Form ID/Type, Filing Date, Financial Year (parsed when present, prefixed with `~` if approximated from filing date), Category, SRN, Filing ID, and Pages.
3. **`Validation & Errors`** — Duplicate CINs skipped, LLPINs detected, malformed CINs, and any API errors for easy re-running.

---

## Notes on Live Field Mapping

If FileSure returns slightly different JSON field names in your live response, check one cached file inside `cache/<CIN>_master.json` or `cache/<CIN>_filings.json` — the script already supports common camelCase/snake_case keys and can be adjusted in seconds.
