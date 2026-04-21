"""
CFTC COT Legacy Data Scraper
=============================
Downloads all CFTC Commitments of Traders (Legacy Futures Only) data
from 1986 to present and outputs a single consolidated CSV.

Source: https://www.cftc.gov/MarketReports/CommitmentsofTraders/HistoricalCompressed/index.htm
Report type: Legacy Futures Only (NonCommercial / Commercial / NonReportable)

Usage:
    pip install requests pandas openpyxl xlrd
    python cftc_cot_scraper.py

Output:
    cftc_cot_legacy_1986_present.csv
"""

import io
import time
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

# ─────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────

BASE_URL = "https://www.cftc.gov/files/dea/history"
OUTPUT_FILE = "cftc_cot_legacy_1986_present.csv"
START_YEAR = 1986
CURRENT_YEAR = datetime.now().year
SLEEP_BETWEEN_REQUESTS = 1.0  # seconds — be polite with CFTC servers

# URL patterns by year range (CFTC changed naming conventions over time)
def get_url(year: int) -> str:
    if year >= 2004:
        return f"{BASE_URL}/dea_fut_xls_{year}.zip"
    else:
        # Older files use a different naming convention
        return f"{BASE_URL}/deafut_xls_{year}.zip"

# Columns we want to keep (Legacy format)
COLUMNS_OF_INTEREST = [
    "Market_and_Exchange_Names",
    "Report_Date_as_MM_DD_YYYY",
    "CFTC_Contract_Market_Code",
    "CFTC_Market_Code",
    "CFTC_Region_Code",
    "CFTC_Commodity_Code",
    "Open_Interest_All",
    "NonComm_Positions_Long_All",
    "NonComm_Positions_Short_All",
    "NonComm_Postions_Spread_All",   # CFTC typo kept as-is
    "Comm_Positions_Long_All",
    "Comm_Positions_Short_All",
    "Tot_Rept_Positions_Long_All",
    "Tot_Rept_Positions_Short_All",
    "NonRept_Positions_Long_All",
    "NonRept_Positions_Short_All",
    "Change_in_Open_Interest_All",
    "Change_in_NonComm_Long_All",
    "Change_in_NonComm_Short_All",
    "Change_in_Comm_Long_All",
    "Change_in_Comm_Short_All",
    "Change_in_NonRept_Long_All",
    "Change_in_NonRept_Short_All",
    "Pct_of_OI_NonComm_Long_All",
    "Pct_of_OI_NonComm_Short_All",
    "Pct_of_OI_Comm_Long_All",
    "Pct_of_OI_Comm_Short_All",
    "Pct_of_OI_NonRept_Long_All",
    "Pct_of_OI_NonRept_Short_All",
    "Traders_Tot_All",
    "Traders_NonComm_Long_All",
    "Traders_NonComm_Short_All",
    "Traders_NonComm_Spread_All",
    "Traders_Comm_Long_All",
    "Traders_Comm_Short_All",
    "Traders_Tot_Rept_Long_All",
    "Traders_Tot_Rept_Short_All",
    "Conc_Gross_LE_4_TDR_Long_All",
    "Conc_Gross_LE_4_TDR_Short_All",
    "Conc_Gross_LE_8_TDR_Long_All",
    "Conc_Gross_LE_8_TDR_Short_All",
    "Conc_Net_LE_4_TDR_Long_All",
    "Conc_Net_LE_4_TDR_Short_All",
    "Conc_Net_LE_8_TDR_Long_All",
    "Conc_Net_LE_8_TDR_Short_All",
]


# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def download_year(year: int, session: requests.Session) -> pd.DataFrame | None:
    """Download and parse one year of CFTC COT Legacy data."""
    url = get_url(year)
    try:
        resp = session.get(url, timeout=120)
        if resp.status_code == 404:
            print(f"  [{year}] 404 — skipping")
            return None
        resp.raise_for_status()
    except requests.RequestException as e:
        print(f"  [{year}] Request error: {e}")
        return None

    try:
        with zipfile.ZipFile(io.BytesIO(resp.content)) as z:
            xls_files = [n for n in z.namelist() if n.lower().endswith(('.xls', '.xlsx'))]
            if not xls_files:
                print(f"  [{year}] No XLS file found in zip")
                return None
            with z.open(xls_files[0]) as f:
                df = pd.read_excel(f)
    except Exception as e:
        print(f"  [{year}] Parse error: {e}")
        return None

    # Normalize date column
    if "Report_Date_as_MM_DD_YYYY" in df.columns:
        df["Report_Date_as_MM_DD_YYYY"] = pd.to_datetime(
            df["Report_Date_as_MM_DD_YYYY"], errors="coerce"
        ).dt.date

    # Keep only columns that exist in this file
    available = [c for c in COLUMNS_OF_INTEREST if c in df.columns]
    missing = [c for c in COLUMNS_OF_INTEREST if c not in df.columns]
    if missing:
        print(f"  [{year}] Missing columns (will be NaN): {missing[:5]}{'...' if len(missing) > 5 else ''}")

    df = df[available].copy()

    # Add any missing columns as NaN for consistent schema
    for col in COLUMNS_OF_INTEREST:
        if col not in df.columns:
            df[col] = None

    df = df[COLUMNS_OF_INTEREST]
    print(f"  [{year}] OK — {len(df):,} rows, {df['Report_Date_as_MM_DD_YYYY'].min()} → {df['Report_Date_as_MM_DD_YYYY'].max()}")
    return df


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    print("=" * 60)
    print("CFTC COT Legacy Scraper")
    print(f"Downloading {START_YEAR} → {CURRENT_YEAR}")
    print("=" * 60)

    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (compatible; CFTC-COT-Scraper/1.0)"
    })

    all_frames = []
    failed_years = []

    for year in range(START_YEAR, CURRENT_YEAR + 1):
        print(f"\n[{year}] Downloading...")
        df = download_year(year, session)
        if df is not None:
            all_frames.append(df)
        else:
            failed_years.append(year)
        time.sleep(SLEEP_BETWEEN_REQUESTS)

    if not all_frames:
        print("\n❌ No data downloaded.")
        return

    print("\n" + "=" * 60)
    print("Concatenating all years...")
    full_df = pd.concat(all_frames, ignore_index=True)

    # Sort by date then contract
    full_df = full_df.sort_values(
        ["Report_Date_as_MM_DD_YYYY", "CFTC_Contract_Market_Code"],
        ascending=[True, True]
    ).reset_index(drop=True)

    print(f"Total rows : {len(full_df):,}")
    print(f"Date range : {full_df['Report_Date_as_MM_DD_YYYY'].min()} → {full_df['Report_Date_as_MM_DD_YYYY'].max()}")
    print(f"Contracts  : {full_df['CFTC_Contract_Market_Code'].nunique():,} unique")

    # Save to CSV
    output_path = "../cftc.csv"
    full_df.to_csv(output_path, index=False)
    print(f"\n✅ Saved → {output_path}")

    if failed_years:
        print(f"\n⚠️  Failed years: {failed_years}")

    print("\nDone.")


if __name__ == "__main__":
    main()