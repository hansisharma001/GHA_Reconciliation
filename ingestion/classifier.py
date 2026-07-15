"""
Zero-Trust File Classifier
==========================
Classifies a file as DSR, NAVITAIRE/PBC, or UNKNOWN using a two-stage approach:
  Stage 1 — Filename regex pattern matching (fast path)
  Stage 2 — Schema fingerprinting: opens the file and checks for required columns
"""
from __future__ import annotations
 
import logging
import re
from enum import Enum
from pathlib import Path
 
import pandas as pd
 
# Lazy import config to avoid circular issues
import sys, os
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
 
logger = logging.getLogger(__name__)
 
 
class FileType(Enum):
    DSR       = "DSR"
    NAVITAIRE = "NAVITAIRE"
    UNKNOWN   = "UNKNOWN"
 
 
def classify_file(filepath: Path) -> FileType:
    """
    Classify a single file as DSR, NAVITAIRE, or UNKNOWN.
 
    Parameters
    ----------
    filepath : Path
        Absolute or relative path to the file.
 
    Returns
    -------
    FileType
        Classification result.
    """
    filepath = Path(filepath)
    stem = filepath.stem.lower().strip()
 
    # ── Stage 1: Filename regex ───────────────────────────────────────────────
    if re.search(cfg.DSR_NAME_PATTERN, stem, re.IGNORECASE):
        logger.debug(f"[Classifier] '{filepath.name}' → DSR  (filename match)")
        return FileType.DSR
 
    if re.search(cfg.NAV_NAME_PATTERN, stem, re.IGNORECASE):
        logger.debug(f"[Classifier] '{filepath.name}' → NAVITAIRE  (filename match)")
        return FileType.NAVITAIRE
 
    # ── Stage 2: Schema fingerprinting ───────────────────────────────────────
    logger.info(
        f"[Classifier] '{filepath.name}' did not match filename pattern. "
        "Attempting schema fingerprinting…"
    )
    try:
        cols = _peek_columns(filepath)
        normalized = [c.strip().lower() for c in cols]
 
        dsr_required  = [c.lower() for c in cfg.DSR_REQUIRED_COLS]
        nav_required  = [c.lower() for c in cfg.NAV_REQUIRED_COLS]
 
        if all(req in normalized for req in dsr_required):
            # Prefer DSR if it has cash/credit indicators
            cash_col   = cfg.DSR_CASH_COL.lower()
            credit_col = cfg.DSR_CREDIT_COL.lower()
            if cash_col in normalized or credit_col in normalized:
                logger.info(f"[Classifier] '{filepath.name}' → DSR  (schema match with cash cols)")
                return FileType.DSR
 
        if all(req in normalized for req in nav_required):
            logger.info(f"[Classifier] '{filepath.name}' → NAVITAIRE  (schema match)")
            return FileType.NAVITAIRE
 
        # Broader DSR fallback
        if all(req in normalized for req in dsr_required):
            logger.info(f"[Classifier] '{filepath.name}' → DSR  (schema fallback)")
            return FileType.DSR
 
    except Exception as exc:
        logger.warning(f"[Classifier] Schema fingerprinting failed for '{filepath.name}': {exc}")
 
    logger.warning(f"[Classifier] '{filepath.name}' → UNKNOWN — file will be skipped")
    return FileType.UNKNOWN
 
 
def _peek_columns(filepath: Path) -> list[str]:
    """Read only the header row to extract column names, checking both header=0 and header=1 across all sheets."""
    suffix = filepath.suffix.lower()
    if suffix in (".xlsx", ".xls", ".xlsm", ".xlsb"):
        xl = pd.ExcelFile(filepath)
        for sheet in xl.sheet_names:
            for hdr in [0, 1]:
                try:
                    df = xl.parse(sheet, nrows=0, header=hdr)
                    cols = [str(c).strip().lower() for c in df.columns]
                    # If we find the PNR column, return these column headers
                    if "pnr" in cols:
                        return df.columns.tolist()
                except Exception:
                    pass
        # Fallback to the first sheet's row 0 if PNR is not found explicitly
        first_sheet = xl.sheet_names[0]
        df = xl.parse(first_sheet, nrows=0, header=0)
        return df.columns.tolist()
    elif suffix == ".csv":
        df = pd.read_csv(filepath, nrows=0)
        return df.columns.tolist()
    else:
        raise ValueError(f"Unsupported extension: {suffix}")