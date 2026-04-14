"""
ICED — ICE Deportations (Office of Homeland Security Statistics)

Dataset:   ICED
Source:    https://ohss.dhs.gov/topics/immigration/immigration-enforcement/
           immigration-enforcement-and-legal-processes-monthly
Table:     "ICE ERO R&R by Citizenship" sheet →
           "ICE ERO Removals and Returns by Selected Citizenship"
Frequency: Monthly
Period:    YYYY-MM  (US fiscal-year months converted to calendar months)
           Oct–Dec listed under FY X  →  calendar year X-1
           Jan–Sep listed under FY X  →  calendar year X

# Assumption: ICED.BRA.M (Brazil) is present in the reference file but has no
# dedicated column in the source table — it is left empty in all output rows.

Usage:
    python main.py          # latest release only, last 2 years of data
    python main.py --all    # backfill all available releases
"""

import argparse
import io
import json
import logging
import os
import re
import zipfile
from datetime import datetime, timedelta

import openpyxl
import pandas as pd
import requests
from bs4 import BeautifulSoup

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

OUTPUT_DIR    = "output"
TIMEOUT       = 60          # seconds for HTTP requests
BASE_URL      = "https://ohss.dhs.gov"
INDEX_URL     = (
    "https://ohss.dhs.gov/topics/immigration/immigration-enforcement/"
    "immigration-enforcement-and-legal-processes-monthly"
)
DATASET_CODE  = "ICED"
OUTPUT_PREFIX = "ICED"
SHEET_NAME    = "ICE ERO R&R by Citizenship"

# Column headers derived verbatim from reference file _ICED_DATA_20250122.xlsx
# Row 0 = timeseries CODEs, Row 1 = timeseries DESCRIPTIONs
COLUMN_HEADERS = {
    "codes": [
        None,
        "ICED.TOTAL.M",
        "ICED.MEX.M",
        "ICED.HND.M",
        "ICED.GTM.M",
        "ICED.COL.M",
        "ICED.SLV.M",
        "ICED.ECU.M",
        "ICED.PER.M",
        "ICED.DOM.M",
        "ICED.NIC.M",
        "ICED.BRA.M",
        "ICED.VEN.M",
        "ICED.OTHER.M",
    ],
    "descriptions": [
        None,
        "Removals and Returns by Selected Citizenship: Total",
        "Removals and Returns by Selected Citizenship: Mexico",
        "Removals and Returns by Selected Citizenship: Honduras",
        "Removals and Returns by Selected Citizenship: Guatemala",
        "Removals and Returns by Selected Citizenship: Colombia",
        "Removals and Returns by Selected Citizenship: El Salvador",
        "Removals and Returns by Selected Citizenship: Ecuador",
        "Removals and Returns by Selected Citizenship: Peru",
        "Removals and Returns by Selected Citizenship: Dominican Republic",
        "Removals and Returns by Selected Citizenship: Nicaragua",
        "Removals and Returns by Selected Citizenship: Brazil",
        "Removals and Returns by Selected Citizenship: Venezuela",
        "Removals and Returns by Selected Citizenship: Other",
    ],
}

# Mapping: source column header → ICED timeseries code
# ICED.BRA.M is absent from the source table and is always left empty.
SOURCE_COL_MAP = {
    "Total":              "ICED.TOTAL.M",
    "Mexico":             "ICED.MEX.M",
    "Honduras":           "ICED.HND.M",
    "Guatemala":          "ICED.GTM.M",
    "Colombia":           "ICED.COL.M",
    "El Salvador":        "ICED.SLV.M",
    "Ecuador":            "ICED.ECU.M",
    "Peru":               "ICED.PER.M",
    "Dominican Republic": "ICED.DOM.M",
    "Nicaragua":          "ICED.NIC.M",
    "Venezuela":          "ICED.VEN.M",
    "Other":              "ICED.OTHER.M",
}

MONTH_TO_NUM = {
    "January": 1,  "February": 2,  "March": 3,    "April": 4,
    "May": 5,      "June": 6,      "July": 7,      "August": 8,
    "September": 9, "October": 10, "November": 11, "December": 12,
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

os.makedirs(OUTPUT_DIR, exist_ok=True)


# ===========================================================================
# SCRAPER — fetch data from OHSS
# ===========================================================================

def _fetch_release_list():
    """
    Scrape the OHSS index page and return a list of releases:
        [(xlsx_url, date_posted_str, label), ...]
    Ordered most-recent first.  date_posted_str format: 'MM/DD/YYYY'.
    """
    r = requests.get(INDEX_URL, headers={"User-Agent": "Mozilla/5.0"}, timeout=TIMEOUT)
    r.raise_for_status()
    soup = BeautifulSoup(r.text, "html.parser")

    releases = []
    for table in soup.find_all("table"):
        headers = [th.get_text(strip=True) for th in table.find_all("th")]
        if "Date Posted" not in headers:
            continue
        date_col = headers.index("Date Posted")
        for row in table.find_all("tr")[1:]:
            cells = row.find_all("td")
            if not cells:
                continue
            link = cells[0].find("a", href=True)
            if not link or ".xlsx" not in link["href"].lower():
                continue
            href = link["href"]
            if not href.startswith("http"):
                href = BASE_URL + href
            date_posted = cells[date_col].get_text(strip=True)
            label = link.get_text(strip=True)
            releases.append((href, date_posted, label))
        break  # found the right table

    if not releases:
        raise RuntimeError("[ERROR] Could not find releases table on OHSS index page.")
    return releases


def _fetch_excel(url):
    """Download an XLSX file and return an openpyxl Workbook (data_only)."""
    log.info("Downloading %s", url)
    r = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=TIMEOUT)
    r.raise_for_status()
    return openpyxl.load_workbook(io.BytesIO(r.content), data_only=True)


# ===========================================================================
# MAPPER — parse source Excel and map to ICED codes
# ===========================================================================

def _parse_period(fiscal_year, month_name):
    """
    Convert (fiscal_year_int, 'October') → '2013-10'.
    US fiscal year runs Oct–Sep, so:
        Oct, Nov, Dec under FY X  →  calendar year X-1
        Jan … Sep under FY X      →  calendar year X
    """
    month_num = MONTH_TO_NUM.get(month_name)
    if month_num is None:
        return None
    cal_year = int(fiscal_year) - 1 if month_num >= 10 else int(fiscal_year)
    return f"{cal_year}-{month_num:02d}"


def _parse_value(v):
    """Return float or None; strips commas and non-numeric symbols."""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def _extract_data(wb, keep_last_n_years=None):
    """
    Parse the SHEET_NAME tab and return sorted data rows.

    Returns:
        list of [period_str, val1, val2, ...] matching COLUMN_HEADERS order.

    keep_last_n_years:
        None  → return all available periods
        2     → return only periods within the last 2 full calendar years
    """
    if SHEET_NAME not in wb.sheetnames:
        raise RuntimeError(
            f"[ERROR] Sheet '{SHEET_NAME}' not found. "
            f"Available sheets: {wb.sheetnames}"
        )

    ws = wb[SHEET_NAME]

    # ---- Locate the header row (contains 'Fiscal Year' in col A, 'Month' in col B)
    header_row_idx = None
    col_name_to_idx = {}
    for i in range(1, 20):
        if (ws.cell(i, 1).value == "Fiscal Year" and
                ws.cell(i, 2).value == "Month"):
            header_row_idx = i
            for c in range(1, ws.max_column + 1):
                v = ws.cell(i, c).value
                if v is not None:
                    col_name_to_idx[str(v).strip()] = c
            break

    if header_row_idx is None:
        raise RuntimeError("[ERROR] Could not locate header row in sheet.")

    log.info("Header row %d, columns: %s", header_row_idx, list(col_name_to_idx.keys()))

    # ---- Output codes (no None placeholder)
    output_codes = [c for c in COLUMN_HEADERS["codes"] if c is not None]

    # ---- Iterate data rows
    records = {}          # {period_str: {code: value}}
    current_fy = None

    for row_i in range(header_row_idx + 1, ws.max_row + 1):
        fy_cell  = ws.cell(row_i, 1).value
        mon_cell = ws.cell(row_i, 2).value

        # Track fiscal year; "2025 YTD" → 2025
        if fy_cell is not None:
            fy_str = str(fy_cell).split()[0]
            if fy_str.isdigit():
                current_fy = int(fy_str)

        month_str = str(mon_cell).strip() if mon_cell else ""

        # Skip "Total" rows and any non-month rows (notes, blank, etc.)
        if month_str not in MONTH_TO_NUM or current_fy is None:
            continue

        period = _parse_period(current_fy, month_str)
        if period is None:
            continue

        row_data = {}
        for src_col, code in SOURCE_COL_MAP.items():
            src_idx = col_name_to_idx.get(src_col)
            row_data[code] = _parse_value(ws.cell(row_i, src_idx).value) if src_idx else None

        row_data["ICED.BRA.M"] = None   # Brazil not separately reported in source

        # Later rows for the same period overwrite earlier ones (handles updates)
        records[period] = row_data

    if not records:
        raise RuntimeError("[ERROR] No monthly data rows extracted.")

    sorted_periods = sorted(records.keys())

    # ---- Filter to last N years if requested
    if keep_last_n_years is not None:
        latest_year = int(sorted_periods[-1][:4])
        cutoff = f"{latest_year - keep_last_n_years}-{sorted_periods[-1][5:]}"
        sorted_periods = [p for p in sorted_periods if p >= cutoff]

    rows = []
    for period in sorted_periods:
        row = [period] + [records[period].get(code) for code in output_codes]
        rows.append(row)

    log.info(
        "Extracted %d monthly rows  (%s → %s)",
        len(rows), rows[0][0], rows[-1][0],
    )
    return rows


# ===========================================================================
# OUTPUT WRITERS
# ===========================================================================

def _save_data(rows, run_date):
    """
    Write DATA .xlsx file.
    Row 0 = codes, Row 1 = descriptions, Row 2+ = data (period + floats).
    Numeric cells get '#,##0.##' format so values display with commas.
    Returns file path.
    """
    filename = f"{OUTPUT_PREFIX}_DATA_{run_date}.xlsx"
    filepath = os.path.join(OUTPUT_DIR, filename)

    all_rows = [COLUMN_HEADERS["codes"], COLUMN_HEADERS["descriptions"]] + rows
    pd.DataFrame(all_rows).to_excel(filepath, index=False, header=False)

    # Apply comma number format to all numeric cells (skip header rows + period col)
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    for excel_row in ws.iter_rows(min_row=3, min_col=2):
        for cell in excel_row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.##"
    wb.save(filepath)

    log.info("DATA → %s  (%d periods)", filepath, len(rows))
    return filepath


def _save_metadata(run_date, last_release_date, next_release_date=""):
    """
    Write META .xlsx file with one row per timeseries.
    Returns file path.
    """
    filename = f"{OUTPUT_PREFIX}_META_{run_date}.xlsx"
    filepath = os.path.join(OUTPUT_DIR, filename)

    codes = COLUMN_HEADERS["codes"][1:]
    descs = COLUMN_HEADERS["descriptions"][1:]

    meta_rows = []
    for code, desc in zip(codes, descs):
        meta_rows.append({
            "CODE":              code,
            "DESCRIPTION":       desc,
            "FREQUENCY":         "Monthly",
            "UNIT":              "Persons",
            "SOURCE_NAME":       "Office of Homeland Security Statistics - OHSS",
            "SOURCE_URL":        INDEX_URL,
            "DATASET":           DATASET_CODE,
            "LAST_RELEASE_DATE": last_release_date,
            "NEXT_RELEASE_DATE": next_release_date,
        })

    pd.DataFrame(meta_rows).to_excel(filepath, index=False)
    log.info("META → %s", filepath)
    return filepath


def _create_zip(data_path, meta_path, run_date):
    """Package DATA + META xlsx files into a single ZIP. Returns zip path."""
    zip_name = f"{OUTPUT_PREFIX}_{run_date}.ZIP"
    zip_path = os.path.join(OUTPUT_DIR, zip_name)
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.write(data_path, os.path.basename(data_path))
        zf.write(meta_path, os.path.basename(meta_path))
    log.info("ZIP  → %s", zip_path)
    return zip_path


def _save_headers_json():
    """
    Save ICED_headers.json containing both header rows plus the source column mapping.

    JSON structure:
    {
      "codes":        ["ICED.TOTAL.M", ...],
      "descriptions": ["Removals and Returns by Selected Citizenship: Total", ...],
      "mapping": [
        {
          "code":          "ICED.TOTAL.M",
          "description":   "Removals and Returns by Selected Citizenship: Total",
          "source_column": "Total"
        },
        ...
        {
          "code":          "ICED.BRA.M",
          "description":   "Removals and Returns by Selected Citizenship: Brazil",
          "source_column": null   <- not present in source table
        },
        ...
      ]
    }
    """
    codes = COLUMN_HEADERS["codes"][1:]
    descs = COLUMN_HEADERS["descriptions"][1:]

    # Invert SOURCE_COL_MAP: code → source column name
    code_to_src = {v: k for k, v in SOURCE_COL_MAP.items()}

    mapping = [
        {
            "code":          code,
            "description":   desc,
            "source_column": code_to_src.get(code),   # None for ICED.BRA.M
        }
        for code, desc in zip(codes, descs)
    ]

    payload = {
        "codes":        codes,
        "descriptions": descs,
        "mapping":      mapping,
    }

    json_path = os.path.join(OUTPUT_DIR, f"{OUTPUT_PREFIX}_headers.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)

    log.info("Headers JSON → %s", json_path)
    return json_path


# ===========================================================================
# HELPERS
# ===========================================================================

def _date_posted_to_iso(date_str):
    """'01/16/2025' → '2025-01-16T11:00:00'"""
    dt = datetime.strptime(date_str, "%m/%d/%Y")
    return dt.strftime("%Y-%m-%dT11:00:00")


def _estimate_next_release(date_str):
    """Estimate next release date as ~30 days after last posted date."""
    dt = datetime.strptime(date_str, "%m/%d/%Y")
    nxt = dt + timedelta(days=30)
    return nxt.strftime("%Y-%m-%dT11:00:00")


# ===========================================================================
# ORCHESTRATION
# ===========================================================================

def scrape(process_all=False):
    """
    Main pipeline.

    process_all=False (default):
        Download the most-recent release only.
        Keep last 2 years of data in the DATA file.

    process_all=True (--all flag):
        Download every available release.
        Oldest release gets full history; all others keep last 2 years.
        Produces one DATA/META/ZIP set per release.
    """
    releases = _fetch_release_list()
    log.info("Found %d releases on index page.", len(releases))

    if not process_all:
        releases = releases[:1]

    # Write the headers JSON once (same for all releases)
    _save_headers_json()

    total = len(releases)
    for idx, (url, date_posted, label) in enumerate(releases):
        log.info(
            "=== Release %d/%d : %s  (posted %s) ===",
            idx + 1, total, label, date_posted,
        )

        run_date = datetime.strptime(date_posted, "%m/%d/%Y").strftime("%Y%m%d")

        # Earliest release (last in list, newest-first) gets full history
        is_oldest = process_all and (idx == total - 1)
        keep_years = None if is_oldest else 2

        try:
            wb   = _fetch_excel(url)
            rows = _extract_data(wb, keep_last_n_years=keep_years)
        except Exception as exc:
            log.warning("[WARN] Skipping release %s: %s", label, exc)
            debug_path = os.path.join(OUTPUT_DIR, f"debug_{run_date}.txt")
            with open(debug_path, "w", encoding="utf-8") as f:
                f.write(f"URL: {url}\nLabel: {label}\nError: {exc}\n")
            continue

        last_release = _date_posted_to_iso(date_posted)
        next_release = _estimate_next_release(date_posted)

        data_path = _save_data(rows, run_date)
        meta_path = _save_metadata(run_date, last_release, next_release)
        _create_zip(data_path, meta_path, run_date)

    log.info("All done.")


def main():
    parser = argparse.ArgumentParser(
        description="ICED scraper — OHSS ICE Deportations monthly data"
    )
    parser.add_argument(
        "--all",
        dest="all_releases",
        action="store_true",
        help="Backfill all available releases (not just the latest)",
    )
    args = parser.parse_args()
    scrape(process_all=args.all_releases)


if __name__ == "__main__":
    main()
