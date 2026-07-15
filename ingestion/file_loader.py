"""
Multi-Tab Safe File Loader
==========================
Loads Excel / CSV files, combining all sheets into one DataFrame,
then filters rows to the TARGET_MONTH / TARGET_YEAR window.
"""
from __future__ import annotations
 
import logging
from pathlib import Path
from typing import Optional
 
import pandas as pd
 
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
from pipeline.date_parser import parse_dates
 
logger = logging.getLogger(__name__)
 
def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalize column names from different finance exports.
    """
 
    rename_map = {
        "Approval Date": "ApprovalDate",
        "Approval Date ": "ApprovalDate",
        "Payment Time": "PaymentTime",
        "Authorization Time": "AuthorizationTime",
        "Display Digits": "DisplayDigits",
        "Payment Amount": "PaymentAmount",
        "Requested Amount": "RequestedAmount",
        "Currency Code": "CurrencyCode",
        "Item Count": "ItemCount",
        "Bank Authorization": "BankAuthorization",
    }
 
    df.columns = [str(c).strip() for c in df.columns]
    df.rename(columns=rename_map, inplace=True)
 
    return df
 

def read_csv_auto(filepath):
    """
    Automatically detect the header row in CSV files.
    Works for April, May and future PBC formats.
    """
    with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
        for i, line in enumerate(f):
            if "RowType" in line:
                return pd.read_csv(
                    filepath,
                    dtype=str,
                    skiprows=i
                )
 
    # Normal CSV
    return pd.read_csv(filepath, dtype=str)

def load_file(
    filepath: Path,
    date_col: Optional[str] = None,
    filter_by_month: bool = True,
) -> pd.DataFrame:
    """
    Load Excel or CSV into a single DataFrame.
    Automatically supports both April-style and May-style CSVs.
    """
 
    filepath = Path(filepath)
    suffix = filepath.suffix.lower()
 
    logger.info(f"[FileLoader] Loading '{filepath.name}' ...")
 
    frames = []
 
    # ---------------- Excel ----------------
    if suffix in (".xlsx", ".xls", ".xlsm", ".xlsb"):
        frames = _load_excel_all_sheets(
            filepath,
            date_col,
            filter_by_month,
        )
 
    # ---------------- CSV ----------------
    elif suffix == ".csv":
 
        # Detect header automatically
        header_row = 0
        with open(filepath, "r", encoding="utf-8", errors="ignore") as f:
            for i, line in enumerate(f):
                if "RowType" in line:
                    header_row = i
                    break
 
        df = pd.read_csv(
            filepath,
            dtype=str,
            skiprows=header_row,
        )
        df = normalize_columns(df)
        df=df.dropna(how="all")
 
        # Remove completely blank rows
        df = df.dropna(how="all")
        if "RowType" in df.columns:
            df = df[df["RowType"].fillna("").astype(str).str.strip() == ""]
        # ---------------- Month Filter ----------------
        actual_date_col = None
 
        possible_dates = [
           "ApprovalDate",
           "Approval Date",
           "Flight Date",
           "FlightDate",
           "Date"
]
 
        for c in possible_dates:
           if c in df.columns:
             actual_date_col = c
             break     
        if filter_by_month and actual_date_col is not None:
 
                parsed_dates = parse_dates(df[actual_date_col])
 
                mask = (
                    (parsed_dates.dt.month == cfg.TARGET_MONTH)
                    &
                    (parsed_dates.dt.year == cfg.TARGET_YEAR)
                )
 
                before = len(df)
 
                df = df[mask].reset_index(drop=True)
 
                df[actual_date_col] = parsed_dates[mask].reset_index(drop=True)
 
                logger.info(
                    f"[FileLoader] CSV '{filepath.name}' "
                    f"filtered {before} -> {len(df)} rows "
                    f"for {cfg.TARGET_MONTH:02d}/{cfg.TARGET_YEAR}"
                )
 
        frames = [df]
 
    else:
        raise ValueError(
            f"[FileLoader] Unsupported file format '{suffix}'"
        )
 
    # ---------------- Combine ----------------
    frames = [f for f in frames if not f.empty]
 
    if not frames:
        raise ValueError(
            f"[FileLoader] No usable target-month data found in '{filepath.name}'"
        )
 
    combined = pd.concat(frames, ignore_index=True)
 
    logger.info(
        f"[FileLoader] Combined shape for '{filepath.name}': {combined.shape}"
    )
 
    return combined

 
def _load_excel_all_sheets(
    filepath: Path,
    date_col: Optional[str] = None,
    filter_by_month: bool = True,
) -> list[pd.DataFrame]:
    """
    Read sheets from an Excel workbook that match the data layout schema.
 
    Auto-detects header offsets (row 0 vs row 1) dynamically by looking for 'PNR'.
    Performs row-by-row date validation and filtering.
    """
    frames: list[pd.DataFrame] = []
    try:
        xl = pd.ExcelFile(filepath)
    except Exception as exc:
        raise IOError(f"Cannot open Excel file '{filepath.name}': {exc}") from exc
 
    for sheet in xl.sheet_names:
        logger.info(f"==== Processing Sheet=====")
        print(f"\n====== Reading Sheet : {sheet}")
        try:
            # -- First attempt: standard header on row 0
            header_found = False
 
            for header_row in range(25):
 
                df = xl.parse(
                    sheet,
                    dtype=str,
                    header=header_row
                )
 
                if df.empty:
                    continue
            
                    # Normalize column names
                df.columns = [str(c).strip() for c in df.columns]
                df = normalize_columns(df)
                
                cols_lower = [c.lower() for c in df.columns]
                
                if "pnr" in cols_lower and "location" in cols_lower:
                
                        logger.info(
                            f"[FileLoader] Sheet '{sheet}' -> Header found at row {header_row + 1}"
                        )
                
                        header_found = True
                        break
 
                if not header_found:
                    logger.warning(f"[FileLoader] Skipping sheet '{sheet}' (Header not found)"
    )
        
                continue
            # Skip sheet if it does not match the PNR column footprint
            if "pnr" not in cols_lower:
                print(f" Skipped Sheet : {sheet} (no PNR column found)")
                continue
 
            # Find matching date column
            actual_date_col = None
 
            possible_dates = [
                "ApprovalDate",
                "Approval Date",
                "Flight Date",
                "FlightDate",
                "Date",
]
 
            for c in possible_dates:
                if c in df.columns:
                    actual_date_col = c
                    break
 
            # Perform row-level target-period filtering
            if filter_by_month and actual_date_col:
                parsed_dates = parse_dates(df[actual_date_col])
                mask = (
                    (parsed_dates.dt.month == cfg.TARGET_MONTH) &
                    (parsed_dates.dt.year  == cfg.TARGET_YEAR)
                )
                before_count = len(df)
                df = df[mask].reset_index(drop=True)
                # Overwrite with clean datetimes
                df[actual_date_col] = parsed_dates[mask].reset_index(drop=True)
 
                logger.info(
                    f"[FileLoader] Sheet '{sheet}' in '{filepath.name}': "
                    f"filtered {before_count} -> {len(df)} rows for {cfg.TARGET_MONTH:02d}/{cfg.TARGET_YEAR}"
                )
 
            if not df.empty:
                df["_source_sheet"] = sheet
                logger.info(f"Loaded {sheet} : {len(df)} rows")
                frames.append(df)
                print(f" Loaded Sheet : {sheet} | Rows: {len(df)}")
            else:
                print(f" Empty after filtering : {sheet}")
                if len(df) == 0:
                    continue
                frames.append(df)
        except Exception as exc:
            logger.warning(f"[FileLoader] Could not parse sheet '{sheet}' in '{filepath.name}': {exc}")
 
    return frames