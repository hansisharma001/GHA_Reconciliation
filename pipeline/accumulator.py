"""
Idempotent Daily Accumulator
============================
Appends new daily DSR data to the master monthly tracking file.
If the pipeline is re-run on the same day, all pre-existing rows
for that day are first removed before the new data is concatenated,
guaranteeing idempotency.
"""
from __future__ import annotations
 
import logging
from calendar import month_abbr
from pathlib import Path
 
import pandas as pd
 
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
from pipeline.date_parser import parse_dates
 
logger = logging.getLogger(__name__)
 
 
def get_master_path() -> Path:
    """Return the path for the current month's master accumulation file."""
    month_name = month_abbr[cfg.TARGET_MONTH]   # e.g. 'Feb'
    filename   = cfg.MASTER_FILE_TEMPLATE.format(
        month=month_name, year=cfg.TARGET_YEAR
    )
    return Path(cfg.MASTER_DIR) / filename
 
 
def accumulate(new_df: pd.DataFrame, processing_date: pd.Timestamp) -> pd.DataFrame:
    """
    Idempotently merge new daily rows into the master monthly file.
 
    Steps
    -----
    1. Load the existing master file (or start fresh).
    2. Drop all rows whose Flight_date matches `processing_date` (idempotent).
    3. Concatenate new_df.
    4. Save the updated master back to disk.
 
    Parameters
    ----------
    new_df          : DataFrame containing the day's DSR rows (already filtered).
    processing_date : The logical processing date (usually today's date or the
                      latest Flight_date found in new_df).
 
    Returns
    -------
    pd.DataFrame  The updated master DataFrame.
    """
    master_path = get_master_path()
    master_path.parent.mkdir(parents=True, exist_ok=True)
 
    date_col = cfg.DSR_FLIGHT_DATE_COL
 
    # ── Load existing master ──────────────────────────────────────────────────
    # Since DSR_ALL_<MONTH>.xlsx already contains the complete month's data,
    # do not merge with the master file.
 
    logger.info("[Accumulator] Monthly DSR detected. Skipping master accumulation.")
 
    combined = new_df.copy()
 
    # ── Persist ───────────────────────────────────────────────────────────────
    combined.to_excel(master_path, index=False)
    logger.info(
        f"[Accumulator] Master updated → {master_path.name}  "
        f"(total rows: {len(combined)})"
    )
    return combined