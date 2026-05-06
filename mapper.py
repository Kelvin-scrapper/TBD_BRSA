"""
TBD_BRSA mapper — Turkey Bank Deposits (BRSA Weekly Bulletin)

Raw source: BRSA Advanced Report form (www.bddk.org.tr), 4 separate queries.
Append model: load existing xlsx, deduplicate by YYYY-WW period, sort ascending.

Output format: AfricaAI 2-header-row, weekly-append model.
  Row 0: timeseries CODEs
  Row 1: timeseries descriptions
  Row 2+: YYYY-WW | state_try | state_fx | priv_try | priv_fx

Column order:
  [0] date                              (YYYY-WW)
  [1] TBD.TURRETTRYDEPOSITINSTATEBANK.W  — Retail TRY Deposits in State Banks
  [2] TBD.TURRETFXDEPOSITSINSTATEBANK.W  — Retail FX Deposits in State Banks
  [3] TBD.TURRETTRYDEPOSITINDOMPRIVBANK.W — Retail TRY Deposits in Domestic Private Banks
  [4] TBD.TURRETFXDEPOSITINDOMPRIVBANK.W  — Retail FX Deposits in Domestic Private Banks
"""

import sys

import openpyxl
import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

COLUMN_HEADERS = {
    "codes": [
        None,
        "TBD.TURRETTRYDEPOSITINSTATEBANK.W",
        "TBD.TURRETFXDEPOSITSINSTATEBANK.W",
        "TBD.TURRETTRYDEPOSITINDOMPRIVBANK.W",
        "TBD.TURRETFXDEPOSITINDOMPRIVBANK.W",
    ],
    "descriptions": [
        None,
        "Retail TRY Deposits in State Banks",
        "Retail FX Deposits in State Banks",
        "Retail TRY Deposits in Domestic Private Banks",
        "Retail FX Deposits in Domestic Private Banks",
    ],
}


def _load_existing(existing_path: str) -> list[list]:
    """Load data rows (row 2+) from an existing xlsx."""
    wb = openpyxl.load_workbook(existing_path)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row[0] is not None:
            rows.append(list(row[:5]))
    return rows


def map_to_output(scraped: dict, existing_path: str = None) -> pd.DataFrame:
    """
    Merge scraped records into existing history and return a sorted DataFrame
    in AfricaAI 2-header-row format.

    scraped: {"records": [{"date": "YYYY-WW", "state_try", "state_fx",
                           "priv_try", "priv_fx"}, ...]}
    """
    rows = []

    if existing_path:
        rows = _load_existing(existing_path)
        print(f"[mapper] Loaded {len(rows)} existing rows")

    existing_dates = {str(r[0]) for r in rows}
    new_count = 0

    if scraped and scraped.get("records"):
        for rec in scraped["records"]:
            d = rec["date"]
            if d not in existing_dates:
                rows.append([
                    d,
                    rec.get("state_try"),
                    rec.get("state_fx"),
                    rec.get("priv_try"),
                    rec.get("priv_fx"),
                ])
                existing_dates.add(d)
                new_count += 1

    if new_count:
        rows.sort(key=lambda r: str(r[0]))
        print(f"[mapper] Appended {new_count} new row(s)")
    else:
        print("[mapper] No new rows to append")

    out_rows = [COLUMN_HEADERS["codes"], COLUMN_HEADERS["descriptions"]] + rows
    return pd.DataFrame(out_rows)


def build_metadata_rows() -> list[dict]:
    meta = []
    for code, desc in zip(COLUMN_HEADERS["codes"][1:], COLUMN_HEADERS["descriptions"][1:]):
        meta.append({
            "CODE": code,
            "DESCRIPTION": desc,
            "FREQUENCY": "W",
            "UNIT": "Percent",
            "SOURCE": "Banking Regulation and Supervision Agency (BRSA)",
            "SOURCE_URL": "https://www.bddk.org.tr/BultenHaftalik/en/Gelismis",
            "NEXT_RELEASE_DATE": "",
        })
    return meta
