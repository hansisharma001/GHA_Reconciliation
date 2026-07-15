"""
Enterprise Automated Reconciliation & Exception Management System
=================================================================
Main Orchestrator — run this file to execute the full pipeline.
 
Usage
-----
  python main.py                              # Full auto mode
  python main.py --nav path/to/pbc.xlsx      # Supply NAV file manually
  python main.py --dsr path/to/dsr.xlsx --nav path/to/pbc.xlsx  # Fully manual
 
Configuration
-------------
All parameters live in config.py.  Set MANUAL_OVERRIDE=True to skip
Outlook and place input files in data/input/ manually.
 
Token-Safe Architecture
-----------------------
No data is ever transmitted to an external AI/LLM API.
100 % of calculation, merging, and math is performed locally via Pandas.
"""
from __future__ import annotations
 
import argparse
import logging
import sys
from pathlib import Path
from datetime import datetime
 
import pandas as pd
 
# ── Ensure project root is on sys.path ──────────────────────────────────────
ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
 
import config as cfg
 
# ── Sub-package imports ──────────────────────────────────────────────────────
from ingestion.outlook_fetcher import fetch_dsr_attachments
from ingestion.classifier      import classify_file, FileType
from ingestion.file_loader     import load_file
from pipeline.date_parser      import parse_dates
from pipeline.accumulator      import accumulate, get_master_path
from pipeline.matcher          import match_pnrs
from output.excel_writer       import write_report
from pipeline.matcher          import match_nav_pnrs
from pipeline.matcher          import build_nav_mapping
from output.summary_report      import build_summary
# ════════════════════════════════════════════════════════════════════════════
# LOGGING SETUP
# ════════════════════════════════════════════════════════════════════════════
 
def _setup_logging() -> None:
    cfg.LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_file = cfg.LOG_DIR / "reconciliation.log"
 
    fmt = "%(asctime)s  %(levelname)-8s  %(name)s — %(message)s"
    logging.basicConfig(
        level=logging.INFO,
        format=fmt,
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )
 
 
logger = logging.getLogger("main")
 
 
# ════════════════════════════════════════════════════════════════════════════
# HELPER: COLLECT INPUT FILES
# ════════════════════════════════════════════════════════════════════════════
 
def _collect_input_files(
    manual_dsr: list[Path] | None,
    manual_nav: list[Path] | None,
) -> tuple[list[Path], list[Path]]:
    """
    Gather DSR and NAV file paths from all available sources:
      1. CLI-supplied paths (highest priority)
      2. Outlook (DSR only, when MANUAL_OVERRIDE=False)
      3. INPUT_DIR scan (for files placed manually)
 
    Returns
    -------
    (dsr_files, nav_files)
    """
    dsr_files: list[Path] = []
    nav_files: list[Path] = []
 
    # ── CLI overrides ────────────────────────────────────────────────────────
    if manual_dsr:
        for p in manual_dsr:
            fp = Path(p)
            if fp.exists():
                dsr_files.append(fp)
                logger.info(f"[Main] CLI DSR file: {fp.name}")
            else:
                logger.warning(f"[Main] CLI DSR path not found: {fp}")
 
    if manual_nav:
        for p in manual_nav:
            fp = Path(p)
            if fp.exists():
                nav_files.append(fp)
                logger.info(f"[Main] CLI NAV file: {fp.name}")
            else:
                logger.warning(f"[Main] CLI NAV path not found: {fp}")
 
    # ── Outlook DSR fetch (skipped when MANUAL_OVERRIDE=True) ───────────────
    if not cfg.MANUAL_OVERRIDE:
        outlook_files = fetch_dsr_attachments()
        dsr_files.extend(outlook_files)
 
    # ── INPUT_DIR scan ───────────────────────────────────────────────────────
    cfg.INPUT_DIR.mkdir(parents=True, exist_ok=True)
    scanned_paths = {p.resolve() for p in dsr_files + nav_files}
 
    for fp in cfg.INPUT_DIR.rglob("*"):
        if not fp.is_file():
            continue
        if fp.suffix.lower() not in {".xlsx", ".xls", ".xlsm", ".csv"}:
            continue
        if fp.resolve() in scanned_paths:
            continue   # Already added via CLI or Outlook
 
        file_type = classify_file(fp)
        if file_type == FileType.DSR:
            dsr_files.append(fp)
            scanned_paths.add(fp.resolve())
            logger.info(f"[Main] Discovered DSR file: {fp.name}")
        elif file_type == FileType.NAVITAIRE:
            nav_files.append(fp)
            scanned_paths.add(fp.resolve())
            logger.info(f"[Main] Discovered NAV file: {fp.name}")
        else:
            logger.debug(f"[Main] Unclassified file skipped: {fp.name}")
 
    return dsr_files, nav_files
 
 
# ════════════════════════════════════════════════════════════════════════════
# HELPER: LOAD & MERGE ALL DSR FILES
# ════════════════════════════════════════════════════════════════════════════
 
def _load_and_merge_dsr(dsr_files: list[Path]) -> pd.DataFrame:
    """Load all DSR files, concatenate, filter to TARGET_MONTH/YEAR."""
    frames: list[pd.DataFrame] = []
    for fp in dsr_files:
        try:
            df = load_file(
                fp,
                date_col=cfg.DSR_FLIGHT_DATE_COL,
                filter_by_month=True,
            )
            df["_source_file"] = fp.name
            frames.append(df)
            logger.info(f"[Main] DSR loaded: {fp.name}  ({len(df)} rows)")
        except Exception as exc:
            logger.error(f"[Main] Failed to load DSR '{fp.name}': {exc}")
 
    if not frames:
        raise RuntimeError(
            "[Main] No DSR data could be loaded.  "
            "Check that files exist in data/input/ and match TARGET_MONTH/YEAR."
        )
 
    combined = pd.concat(frames, ignore_index=True)
    logger.info(f"[Main] Total DSR rows after merge: {len(combined)}")
    return combined
 
 
# ════════════════════════════════════════════════════════════════════════════
# HELPER: LOAD & MERGE ALL NAV FILES
# ════════════════════════════════════════════════════════════════════════════
 
def _load_and_merge_nav(nav_files: list[Path]) -> pd.DataFrame:
    """Load all Navitaire/PBC files and concatenate."""
    frames: list[pd.DataFrame] = []
    for fp in nav_files:
        try:
            # NAV files: no date filtering (provided as-is per user requirement)
            df = load_file(fp, date_col=None, filter_by_month=False)
            df["_source_file"] = fp.name
            frames.append(df)
            logger.info(f"[Main] NAV loaded: {fp.name}  ({len(df)} rows)")
        except Exception as exc:
            logger.error(f"[Main] Failed to load NAV '{fp.name}': {exc}")
 
    if not frames:
        raise RuntimeError(
            "[Main] No NAV/PBC data could be loaded.  "
            "Place the PBC file in data/input/ and retry."
        )
 
     # 1. Concatenate all loaded dataframes
    combined = pd.concat(frames, ignore_index=True)
    
    # 2. Filter for blank RowTypes (if the column exists)
    if "RowType" in combined.columns:
        # Convert to string, strip whitespace, and lowercase for a safe, robust check
        row_type_str = combined["RowType"].astype(str).str.strip().str.lower()
        
        # Create a mask: True if NaN, empty string, or the literal word "nan"
        blank_mask = combined["RowType"].isna() | (row_type_str == "") | (row_type_str == "nan")
        
        # Apply the filter to keep only those blank rows
        combined = combined[blank_mask]
 
    # 3. Log and return
    logger.info(f"[Main] Total NAV rows after merge and filter: {len(combined)}")
    output_file = cfg.OUTPUT_DIR / f"NAV_Consolidated_{cfg.TARGET_MONTH:02d}_{cfg.TARGET_YEAR}.xlsx"

    combined.to_excel(
    output_file,
    index=False
)

    logger.info(
    f"[Main] NAV Consolidated saved to {output_file}"
)
    return combined
 
 
# ════════════════════════════════════════════════════════════════════════════
# HELPER: DETERMINE PROCESSING DATE
# ════════════════════════════════════════════════════════════════════════════
 
def _get_processing_date(dsr_df: pd.DataFrame) -> pd.Timestamp:
    """
    Derive the logical processing date from the loaded DSR data.
    Falls back to today's date if the flight date column is absent or all NaT.
    """
    if cfg.DSR_FLIGHT_DATE_COL in dsr_df.columns:
        dates = parse_dates(dsr_df[cfg.DSR_FLIGHT_DATE_COL]).dropna()
        if not dates.empty:
            return dates.max()
 
    proc_date = pd.Timestamp(datetime.now().date())
    logger.warning(
        f"[Main] Could not derive date from DSR data; "
        f"using today: {proc_date.date()}"
    )
    return proc_date
 
 
# ════════════════════════════════════════════════════════════════════════════
# MAIN PIPELINE
# ════════════════════════════════════════════════════════════════════════════
 
def run_pipeline(
    manual_dsr: list[Path] | None = None,
    manual_nav: list[Path] | None = None,
) -> Path:
    """
    Execute the full reconciliation pipeline.
 
    Steps
    -----
    1. Collect DSR files (Outlook + manual + INPUT_DIR scan)
    2. Collect NAV/PBC files (manual + INPUT_DIR scan)
    3. Load & merge DSR → filter to TARGET_MONTH/YEAR → accumulate to master
    4. Load & merge NAV
    5. Run PNR matching engine (4-strategy cascade)
    6. Write Excel report (PNR Mapping + Detailed Summary)
 
    Returns
    -------
    Path  Path to the saved output Excel workbook.
    """
    logger.info("=" * 72)
    logger.info(
        f"  RECONCILIATION PIPELINE STARTED  "
        f"[{cfg.TARGET_MONTH:02d}/{cfg.TARGET_YEAR}]  "
        f"MANUAL_OVERRIDE={cfg.MANUAL_OVERRIDE}"
    )
    logger.info("=" * 72)
 
    # ── Step 1 & 2: Collect files ─────────────────────────────────────────────
    dsr_files, nav_files = _collect_input_files(manual_dsr, manual_nav)
    logger.info(
        f"[Main] Files found — DSR: {len(dsr_files)}, NAV: {len(nav_files)}"
    )
 
    if not dsr_files:
        raise RuntimeError("[Main] No DSR files found.  Nothing to reconcile.")
    if not nav_files:
        raise RuntimeError("[Main] No NAV/PBC files found.  Nothing to reconcile.")
 
    # ── Step 3: Load & accumulate DSR ────────────────────────────────────────
    
    dsr_original = _load_and_merge_dsr(dsr_files)
   
    if "_source_file" in dsr_original.columns:
     print(dsr_original["_source_file"].value_counts())
    print("DSR FILES:")
    for f in dsr_files:
        print(f)
    print("\nDSR COLUMNS:")
    print(dsr_original.columns.tolist())
    
    processing_date = _get_processing_date(dsr_original)
    
    # Master accumulation should always use ORIGINAL data
    master_df = accumulate(dsr_original, processing_date)
    

    if "_source_file" in master_df.columns:
        print("\nMASTER DF SOURCE FILES")
    print(master_df["_source_file"].value_counts())

    # Clubbed DSR only for matching
    from pipeline.matcher import aggregate_dsr
  
    
    dsr_clubbed = aggregate_dsr(master_df)
    
    # -----------------------------
    # STEP 4 : LOAD NAV
    # -----------------------------
    nav_original = _load_and_merge_nav(nav_files)
    
    for f in nav_files:
        print(f)
    
    # Keep only original NAV rows
    if "RowType" in nav_original.columns:
        nav_original = nav_original[
            nav_original["RowType"].isna() |
            (nav_original["RowType"].astype(str).str.strip() == "")
        ].copy()
    
    # nav_original = filter_nav_fop(nav_original)
    # Club NAV after filtering
    from pipeline.matcher import aggregate_nav
    nav_clubbed = aggregate_nav(nav_original)
    # -----------------------------
    # STEP 5 : MATCHING
    # -----------------------------
    mapping_df = match_pnrs(
        
        dsr_clubbed,
        nav_clubbed
    )

    nav_mapping_df = build_nav_mapping(nav_clubbed, mapping_df)
    
    # Combined Mapping
    # -------------------------------
    
    
    # Pick only DSR Only rows
    dsr_only_df = mapping_df[
        mapping_df["Amount_Source"].astype(str).str.strip() == "DSR Only"
    ].copy()
 
    

    combined_mapping_df = pd.concat(
    [
        nav_mapping_df,
        dsr_only_df,
        ],
    ignore_index=True
)
    combined_mapping_df["PaymentAmount"] = (
    combined_mapping_df["PaymentAmount"]
    .astype(str)
    .str.replace(",", "", regex=False)
)
 
    combined_mapping_df["PaymentAmount"] = pd.to_numeric(
    combined_mapping_df["PaymentAmount"],
    errors="coerce"
)
 
    
    matched = combined_mapping_df[
        combined_mapping_df["Amount_Source"] == "DSR & NAV"
]
 
   
 

    summary_df = build_summary(combined_mapping_df)
    
    # -----------------------------
    # STEP 6 : REPORT
    # -----------------------------
    dsr_only = mapping_df[mapping_df["Amount_Source"] == "DSR"]
    nav_only = nav_mapping_df[nav_mapping_df["Amount_Source"] == "NAV Only"].copy()
 
    
    
    output_path = write_report(
        mapping_df=mapping_df,
        combined_mapping_df=combined_mapping_df,
        dsr_df=master_df,
        nav_df=nav_original,
        nav_mapping_df=nav_mapping_df,
        summary_df=summary_df,
    )
    
 
# ════════════════════════════════════════════════════════════════════════════
# CLI ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════

def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Enterprise Automated Reconciliation & Exception Management System.\n"
            "Runs the full DSR ↔ NAV reconciliation pipeline and produces an\n"
            "Excel report in data/output/."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument(
        "--dsr",
        nargs="+",
        metavar="FILE",
        help="One or more DSR file paths to process (overrides INPUT_DIR scan).",
    )
    parser.add_argument(
        "--nav",
        nargs="+",
        metavar="FILE",
        help="One or more NAV/PBC file paths (required when not in INPUT_DIR).",
    )
    parser.add_argument(
        "--month",
        type=int,
        metavar="1-12",
        help="Override TARGET_MONTH from config.py (e.g. --month 3 for March).",
    )
    parser.add_argument(
        "--year",
        type=int,
        metavar="YYYY",
        help="Override TARGET_YEAR from config.py (e.g. --year 2026).",
    )
    parser.add_argument(
        "--no-accumulate",
        action="store_true",
        help="Skip writing to the master accumulation file (useful for dry runs).",
    )
    return parser.parse_args()
 
 
if __name__ == "__main__":
    # Reconfigure stdout/stderr to use UTF-8 to prevent encoding errors on Windows terminal
    for stream in (sys.stdout, sys.stderr):
        if stream and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
 
    _setup_logging()
 
    args = _parse_args()
 
    # Allow CLI overrides of TARGET_MONTH / TARGET_YEAR
    if args.month:
        cfg.TARGET_MONTH = args.month
        logger.info(f"[CLI] TARGET_MONTH overridden to {cfg.TARGET_MONTH}")
    if args.year:
        cfg.TARGET_YEAR = args.year
        logger.info(f"[CLI] TARGET_YEAR overridden to {cfg.TARGET_YEAR}")
 
    dsr_paths = [Path(p) for p in args.dsr] if args.dsr else None
    nav_paths = [Path(p) for p in args.nav] if args.nav else None
 
    try:
        output = run_pipeline(manual_dsr=dsr_paths, manual_nav=nav_paths)
        print(f"\n[OK] Report saved to: {output}\n")
        sys.exit(0)
    except RuntimeError as err:
        logger.error(str(err))
        print(f"\n[ERROR] Pipeline failed: {err}\n")
        sys.exit(1)
    except Exception as exc:
        logger.exception(f"Unexpected error: {exc}")
        print(f"\n[ERROR] Unexpected error: {exc}\n")
        sys.exit(2)