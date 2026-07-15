"""
Core PNR Matching Engine
========================
Executes a 4-strategy cascade to reconcile DSR and Navitaire (PBC) records:
 
  1. Exact match      — PNR found in both files (after sanitization)
  2. Clubbing         — Multiple rows per PNR → grouped & summed before matching
  3. Fuzzy match      — difflib similarity ≥ FUZZY_MATCH_CUTOFF (typo correction)
  4. Isolation        — PNRs unique to one file → marked NIL on the other side
 
Token-Safe Architecture
-----------------------
All computation is performed in-memory via pandas.
No data is serialized or transmitted externally.
"""
from __future__ import annotations
 
import difflib
import logging
from pathlib import Path
from typing import Optional
 
import pandas as pd
 
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
 
logger = logging.getLogger(__name__)
 
 
# ─────────────────────────────────────────────────────────────────────────────
# SECTION 1 — PNR SANITIZATION
# ─────────────────────────────────────────────────────────────────────────────
 
def sanitize_pnr(series: pd.Series) -> pd.Series:
    """Strip whitespace and force uppercase on all PNR values."""
    return series.astype(str).str.strip().str.upper()
 
 
# ─────────────────────────────────────────────────────────────────────────────
# SECTION 2 — PER-FILE AGGREGATION  (Clubbing Multi-Payments)
# ─────────────────────────────────────────────────────────────────────────────
 
def _to_numeric_col(series: pd.Series) -> pd.Series:
    """Coerce a column to float, treating blanks and non-numeric as 0."""
    return pd.to_numeric(series.astype(str).str.replace(",", "", regex=False), errors="coerce").fillna(0.0)
 
 
def aggregate_dsr(dsr_df: pd.DataFrame) -> pd.DataFrame:
    """
    Group DSR rows by Location and PNR, sum financial columns, flag clubbed PNRs.
 
    Returns a DataFrame with one row per unique (Location, PNR) plus a boolean
    '_dsr_clubbed' column indicating multi-row grouping.
    """
    df = dsr_df.copy()
    df[cfg.DSR_PNR_COL] = sanitize_pnr(df[cfg.DSR_PNR_COL])
    
    df[cfg.DSR_LOCATION_COL] = df[cfg.DSR_LOCATION_COL].astype(str).str.strip().str.upper()

    # Remove rows having blank PNR
    df= df[df[cfg.DSR_PNR_COL].notna()]
    df= df[df[cfg.DSR_PNR_COL].astype(str).str.strip()!=""]
 
    # Numeric columns to sum
    sum_cols: list[str] = []
    for col in [cfg.DSR_CASH_COL, cfg.DSR_CREDIT_COL, cfg.DSR_TOTAL_COL]:
        if col in df.columns:
            df[col] = _to_numeric_col(df[col])
            sum_cols.append(col)
 
    # Non-numeric first-value columns (excluding Location and PNR)
    first_cols = [
        c for c in df.columns
        if c not in [cfg.DSR_PNR_COL, cfg.DSR_LOCATION_COL] + sum_cols + ["_source_sheet"]
    ]
 
    agg_dict = {c: "sum" for c in sum_cols}
    agg_dict.update({c: "first" for c in first_cols if c in df.columns})
 
    # Group by both Location and PNR to count duplicates
    pnr_counts   = df.groupby([cfg.DSR_LOCATION_COL, cfg.DSR_PNR_COL]).size()
    clubbed_keys = set(pnr_counts[pnr_counts > 1].index)
 
    agg = df.groupby([cfg.DSR_LOCATION_COL, cfg.DSR_PNR_COL], as_index=False).agg(agg_dict)
    agg["_dsr_clubbed"] = agg.apply(
        lambda r: (r[cfg.DSR_LOCATION_COL], r[cfg.DSR_PNR_COL]) in clubbed_keys,
        axis=1
    )
    logger.info(
        f"[Matcher] DSR aggregation: {len(dsr_df)} raw rows -> {len(agg)} unique Location+PNR keys "
        f"({len(clubbed_keys)} clubbed)"
    )
    return agg
 
 
def aggregate_nav(nav_df: pd.DataFrame) -> pd.DataFrame:
    """
    Group NAV rows by Location and PNR, sum financial columns, flag clubbed PNRs.
    """
    df = nav_df.copy()
    df[cfg.NAV_PNR_COL] = sanitize_pnr(df[cfg.NAV_PNR_COL])
 
    # Find and standardize Location column
    nav_loc_col = None
    for col in ["Location", "LocationCode", "location"]:
        if col in df.columns:
            nav_loc_col = col
            break
    if nav_loc_col and nav_loc_col != "Location":
        df = df.rename(columns={nav_loc_col: "Location"})
    elif not nav_loc_col:
        df["Location"] = "N/A"
 
    df["Location"] = df["Location"].astype(str).str.strip().str.upper()
 
    # Detect numeric columns automatically, excluding PNR, Location and known string cols
    skip_cols  = {cfg.NAV_PNR_COL, "Location", cfg.NAV_CURRENCY_COL, "_source_sheet", "ApprovalDate","FOP"}
    sum_cols   = []
    first_cols = []
 
    for col in df.columns:
        if col in skip_cols:
            continue
        df[col] = _to_numeric_col(df[col])
        if df[col].sum() != 0 or pd.api.types.is_numeric_dtype(nav_df[col]):
            sum_cols.append(col)
        else:
            first_cols.append(col)
 
    # Always keep currency as first
    if cfg.NAV_CURRENCY_COL in df.columns:
        first_cols.append(cfg.NAV_CURRENCY_COL)
 
    agg_dict = {c: "sum" for c in sum_cols}
    agg_dict.update({c: "first" for c in first_cols if c in df.columns})
    if "ApprovalDate" in df.columns:
        agg_dict["ApprovalDate"] = "first"
    if "FOP" in df.columns:
        agg_dict["FOP"] = "first"
 
    # Group by Location and PNR
    pnr_counts   = df.groupby(["Location", cfg.NAV_PNR_COL]).size()
    clubbed_keys = set(pnr_counts[pnr_counts > 1].index)
 
    agg = df.groupby(["Location", cfg.NAV_PNR_COL], as_index=False).agg(agg_dict)
    agg["_nav_clubbed"] = agg.apply(
        lambda r: (r["Location"], r[cfg.NAV_PNR_COL]) in clubbed_keys,
        axis=1
    )
    logger.info(
        f"[Matcher] NAV aggregation: {len(nav_df)} raw rows -> {len(agg)} unique Location+PNR keys "
        f"({len(clubbed_keys)} clubbed)"
    )
    return agg
 
 
# ─────────────────────────────────────────────────────────────────────────────
# SECTION 3 — MAIN MATCHING ORCHESTRATOR
# ─────────────────────────────────────────────────────────────────────────────
 
def match_pnrs(dsr_df: pd.DataFrame, nav_df: pd.DataFrame) -> pd.DataFrame:
    """
    Run the full 4-strategy PNR reconciliation grouped by Location and PNR.
 
    Output columns
    --------------
    Location, Flight_date, PNR_dsr, PNR_Nav, FOP, Cash Amount,
    Credit Card Amount, Amount_nav, Amount_dsr, PNR_Matched,
    Amount_Source, Remarks
    """
    dsr_agg = aggregate_dsr(dsr_df)
    nav_agg = aggregate_nav(nav_df)
 
    dsr_pnr_col = cfg.DSR_PNR_COL
    dsr_loc_col = cfg.DSR_LOCATION_COL
    nav_pnr_col = cfg.NAV_PNR_COL
    nav_loc_col = "Location"
 
    dsr_keys = set(zip(dsr_agg[dsr_loc_col], dsr_agg[dsr_pnr_col]))
    nav_keys = set(zip(nav_agg[nav_loc_col], nav_agg[nav_pnr_col]))
 
    matched_dsr = set()
    matched_nav = set()
    output_rows = []
 
    # ── Strategy 1 & 2: Exact matches (PNR and Location match exactly) ──────
    exact_hits = dsr_keys & nav_keys
    logger.info(f"[Matcher] Exact matches (Location + PNR): {len(exact_hits)}")
 
    for loc, pnr in sorted(exact_hits):
        dsr_row = dsr_agg[(dsr_agg[dsr_loc_col] == loc) & (dsr_agg[dsr_pnr_col] == pnr)].iloc[0]
        nav_row = nav_agg[(nav_agg[nav_loc_col] == loc) & (nav_agg[nav_pnr_col] == pnr)].iloc[0]
        remarks = _build_remarks(dsr_row, nav_row, base="Matched")
        output_rows.append(_build_row(dsr_row, nav_row, pnr, pnr, True, remarks))
        matched_dsr.add((loc, pnr))
        matched_nav.add((loc, pnr))
 
    # ── Strategy 3: Fuzzy typo matching (restricted to the same location) ───
    unmatched_dsr = sorted(list(dsr_keys - matched_dsr))
    unmatched_nav = list(nav_keys - matched_nav)
    fuzzy_count   = 0
 
    # Pre-group unmatched NAV PNRs by location for O(1) lookup
    nav_pool_by_loc = {}
    for loc, nav_pnr in unmatched_nav:
        nav_pool_by_loc.setdefault(loc, []).append(nav_pnr)
 
    for loc, dsr_pnr in unmatched_dsr:
        nav_pool = nav_pool_by_loc.get(loc, [])
        if not nav_pool:
            continue
 
        # Performance optimization: pre-filter candidates by length and character overlap
        len_dsr = len(dsr_pnr)
        set_dsr = set(dsr_pnr)
        # At 0.75 cutoff, matching PNRs must be of similar length and share at least 3 characters
        candidates = [
            p for p in nav_pool
            if abs(len(p) - len_dsr) <= 1 and len(set_dsr & set(p)) >= 3
        ]
        if not candidates:
            continue
 
        close = difflib.get_close_matches(
            dsr_pnr, candidates, n=1, cutoff=cfg.FUZZY_MATCH_CUTOFF
        )
        if not close:
            continue
        nav_pnr = close[0]
        
        dsr_row = dsr_agg[(dsr_agg[dsr_loc_col] == loc) & (dsr_agg[dsr_pnr_col] == dsr_pnr)].iloc[0]
        

        nav_row = nav_agg[(nav_agg[nav_loc_col] == loc) & (nav_agg[nav_pnr_col] == nav_pnr)].iloc[0]
        remarks = _build_remarks(dsr_row, nav_row, base="PNR Mismatched")
        output_rows.append(_build_row(dsr_row, nav_row, dsr_pnr, nav_pnr, False, remarks))
        matched_dsr.add((loc, dsr_pnr))
        matched_nav.add((loc, nav_pnr))
        nav_pool.remove(nav_pnr)
        fuzzy_count += 1
 
    logger.info(f"[Matcher] Fuzzy matches (Location + PNR): {fuzzy_count}")
 
    # ── Strategy 4a: DSR-only PNRs ───────────────────────────────────────────
    dsr_only = dsr_keys - matched_dsr
    logger.info(f"[Matcher] DSR-only PNRs: {len(dsr_only)}")
    for loc, pnr in sorted(dsr_only):
        dsr_row = dsr_agg[(dsr_agg[dsr_loc_col] == loc) & (dsr_agg[dsr_pnr_col] == pnr)].iloc[0]
        output_rows.append(_build_row(dsr_row, None, pnr, "NIL", False, "only dsr pnr"))
 
   
 
    result = pd.DataFrame(output_rows)
 
    logger.info(f"[Matcher] Total output rows: {len(result)}")
 
    return result
 
def match_nav_pnrs(dsr_df: pd.DataFrame, nav_df: pd.DataFrame) -> pd.DataFrame:
    """
    Run the full 4-strategy PNR reconciliation grouped by Location and PNR.
 
    Output columns
    --------------
    Location, Flight_date, PNR_dsr, PNR_Nav, FOP, Cash Amount,
    Credit Card Amount, Amount_nav, Amount_dsr, PNR_Matched,
    Amount_Source, Remarks
    """
    dsr_agg = aggregate_dsr(dsr_df)
    nav_agg = aggregate_nav(nav_df)
 
    dsr_pnr_col = cfg.DSR_PNR_COL
    dsr_loc_col = cfg.DSR_LOCATION_COL
    nav_pnr_col = cfg.NAV_PNR_COL
    nav_loc_col = "Location"
 
    dsr_keys = set(zip(dsr_agg[dsr_loc_col], dsr_agg[dsr_pnr_col]))
    nav_keys = set(zip(nav_agg[nav_loc_col], nav_agg[nav_pnr_col]))
 
    matched_nav = set()
    matched_dsr = set()

    output_rows = []
 
    # ── Strategy 1 & 2: Exact matches (PNR and Location match exactly) ──────
    exact_hits = nav_keys & dsr_keys 
    logger.info(f"[Matcher] Exact matches (Location + PNR): {len(exact_hits)}")
 
    for loc, pnr in sorted(exact_hits):
        dsr_row = dsr_agg[(dsr_agg[dsr_loc_col] == loc) & (dsr_agg[dsr_pnr_col] == pnr)].iloc[0]
        nav_row = nav_agg[(nav_agg[nav_loc_col] == loc) & (nav_agg[nav_pnr_col] == pnr)].iloc[0]
        remarks = _build_remarks(dsr_row, nav_row, base="Matched")
        output_rows.append(_build_nav_row(nav_row, dsr_row, pnr, pnr, True, remarks))
        matched_dsr.add((loc, pnr))
        matched_nav.add((loc, pnr))
 
    # ── Strategy 3: Fuzzy typo matching (restricted to the same location) ───
    unmatched_dsr = sorted(list(dsr_keys - matched_dsr))
    unmatched_nav = list(nav_keys - matched_nav)
    fuzzy_count   = 0
 
    # Pre-group unmatched NAV PNRs by location for O(1) lookup
    nav_pool_by_loc = {}
    for loc, nav_pnr in unmatched_nav:
        nav_pool_by_loc.setdefault(loc, []).append(nav_pnr)
 
    for loc, dsr_pnr in unmatched_dsr:
        nav_pool = nav_pool_by_loc.get(loc, [])
        if not nav_pool:
            continue
 
        # Performance optimization: pre-filter candidates by length and character overlap
        len_dsr = len(dsr_pnr)
        set_dsr = set(dsr_pnr)
        # At 0.75 cutoff, matching PNRs must be of similar length and share at least 3 characters
        candidates = [
            p for p in nav_pool
            if abs(len(p) - len_dsr) <= 1 and len(set_dsr & set(p)) >= 3
        ]
        if not candidates:
            continue
 
        close = difflib.get_close_matches(
            dsr_pnr, candidates, n=1, cutoff=cfg.FUZZY_MATCH_CUTOFF
        )
        if not close:
            continue
        nav_pnr = close[0]
        
        dsr_row = dsr_agg[(dsr_agg[dsr_loc_col] == loc) & (dsr_agg[dsr_pnr_col] == dsr_pnr)].iloc[0]
        

        nav_row = nav_agg[(nav_agg[nav_loc_col] == loc) & (nav_agg[nav_pnr_col] == nav_pnr)].iloc[0]
        remarks = _build_remarks(dsr_row, nav_row, base="PNR Mismatched")
        output_rows.append(_build_nav_row(nav_row, dsr_row, nav_pnr, dsr_pnr, False, remarks))
        matched_dsr.add((loc, dsr_pnr))
        matched_nav.add((loc, nav_pnr))
        nav_pool.remove(nav_pnr)
        fuzzy_count += 1
 
    logger.info(f"[Matcher] Fuzzy matches (Location + PNR): {fuzzy_count}")
 
    # ── Strategy 4a: NAV-only PNRs ───────────────────────────────────────────
    
    nav_only = nav_keys - matched_nav
    logger.info(f"[Matcher] NAV-only PNRs: {len(nav_only)}")
    for loc, pnr in sorted(nav_only):
        nav_row = nav_agg[(nav_agg[nav_loc_col] == loc) & (nav_agg[nav_pnr_col] == pnr)].iloc[0]
        output_rows.append(_build_nav_row(nav_row, None, pnr, "NIL", False, "only NAV pnr"))
 
    
    result = pd.DataFrame(output_rows)
 
    logger.info(f"[Matcher] Total output rows: {len(result)}")
 
    return result

def _is_valid_row(row) -> bool:
    """Check if the row is a valid pandas Series/dict (not None, float, or nan)."""
    return row is not None and not isinstance(row, float) and hasattr(row, "index")

# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4 — HELPER BUILDERS
# ─────────────────────────────────────────────────────────────────────────────
 
def _build_remarks(
    dsr_row: pd.Series,
    nav_row: Optional[pd.Series],
    base: str,
) -> str:
    """Compose a remarks string from the base and any clubbing flags."""
    parts = [base]
    if _is_valid_row(dsr_row) and dsr_row.get("_dsr_clubbed", False):
        parts.append("clubbed amounts for DSR file")
    if _is_valid_row(nav_row) and nav_row.get("_nav_clubbed", False):
        parts.append("clubbed amounts for NAV file")
    return " | ".join(parts)
 
 
def _safe_float(value) -> float:
    """Safely coerce a value to float."""
    if value is None or pd.isna(value) or str(value).strip() in ("", "NIL", "nan", "NaN"):
        return 0.0
    try:
        return float(str(value).replace(",", ""))
    except (ValueError, TypeError):
        return 0.0
 
 
def _get_nav_amount(nav_row: pd.Series) -> float:
    """Extract the primary amount from a NAV row."""
    if not _is_valid_row(nav_row):
        return 0.0
    if cfg.NAV_AMOUNT_COL in nav_row.index:
        return _safe_float(nav_row[cfg.NAV_AMOUNT_COL])
    # Fallback: sum all numeric-looking columns that are not PNR or currency
    total = 0.0
    skip  = {cfg.NAV_PNR_COL, cfg.NAV_CURRENCY_COL, "_nav_clubbed", "_source_sheet"}
    for col in nav_row.index:
        if col not in skip:
            total += _safe_float(nav_row[col])
    return total
 
 
def _build_row(
    dsr_row: Optional[pd.Series],
    nav_row: Optional[pd.Series],
    pnr_dsr: str,
    pnr_nav: str,
    matched: bool,
    remarks: str,
    output_type = "DSR"
) -> dict:
    """
    Build one output dictionary with all required mapping columns.
    NAV PNR is always used as the canonical PNR_Nav value.
    """
    if _is_valid_row(dsr_row):
        cash_amt   = _safe_float(dsr_row[cfg.DSR_CASH_COL])   if cfg.DSR_CASH_COL   in dsr_row.index else 0.0
        credit_amt = _safe_float(dsr_row[cfg.DSR_CREDIT_COL]) if cfg.DSR_CREDIT_COL in dsr_row.index else 0.0
        if cfg.DSR_TOTAL_COL in dsr_row.index:
            dsr_total = _safe_float(dsr_row[cfg.DSR_TOTAL_COL])
        else:
            dsr_total = cash_amt + credit_amt
    else:
        cash_amt   = None
        credit_amt = None
        dsr_total  = None
 
    if _is_valid_row(nav_row):
        nav_total = _get_nav_amount(nav_row)
    else:
        nav_total = None
 
    # Determine currency from either DSR or NAV row
    currency = ""
    if _is_valid_row(dsr_row):
        for col in [cfg.DSR_CURRENCY_COL, cfg.DSR_CURRENCY_COL + " ", "Currency", "Currency "]:
            if col in dsr_row.index:
                val = str(dsr_row[col]).strip()
                if val and val.upper() != "NIL" and not pd.isna(dsr_row[col]):
                    currency = val.upper()
                    break
    if not currency and _is_valid_row(nav_row):
        for col in [cfg.NAV_CURRENCY_COL, "CurrencyCode", "Currency", "currency"]:
            if col in nav_row.index:
                val = str(nav_row[col]).strip()
                if val and val.upper() != "NIL" and not pd.isna(nav_row[col]):
                    currency = val.upper()
                    break
    if not currency:
        currency = "N/A"
 
    # Determine Location (DSR first, fallback to NAV)
    location = ""
    if _is_valid_row(dsr_row) and cfg.DSR_LOCATION_COL in dsr_row.index:
        location = str(dsr_row[cfg.DSR_LOCATION_COL]).strip()
    if not location and _is_valid_row(nav_row):
        for col in ["Location", "LocationCode", "location"]:
            if col in nav_row.index:
                val = str(nav_row[col]).strip()
                if val:
                    location = val
                    break
 
    # Determine Flight Date (DSR first, fallback to NAV ApprovalDate/RowType)
    flight_date = ""
    if _is_valid_row(dsr_row) and cfg.DSR_FLIGHT_DATE_COL in dsr_row.index:
        val = dsr_row[cfg.DSR_FLIGHT_DATE_COL]
        if pd.notna(val):
            flight_date = val
    if not flight_date and _is_valid_row(nav_row):
        for col in ["ApprovalDate", "RowType", "Date", "date"]:
            if col in nav_row.index:
                val = nav_row[col]
                if pd.notna(val):
                    flight_date = val
                    break
 
    return {
        "Location":            location,
        "ApprovalDate":         flight_date,
        "PNR_DSR":             pnr_dsr,
        "PNR_Nav":             pnr_nav,
        "FOP":                 dsr_row[cfg.DSR_FOP_COL]         if _is_valid_row(dsr_row) and cfg.DSR_FOP_COL         in dsr_row.index else "",
        "Cash Amount":         cash_amt,
        "Credit Card Amount":  credit_amt,
        "PaymentAmount":          nav_total,
        "Amount_DSR":          dsr_total,
        "PNR_Matched":         "YES" if matched else "NO",
        "Amount_Source":       _determine_source(dsr_row, nav_row),
        "Remarks":             remarks,
        "Currency":            currency,
    }
 
 # =====================================
# NAV Mapping Row Builder
# =====================================
def _build_nav_row(
    nav_row: pd.Series,
    dsr_row: Optional[pd.Series],
    nav_pnr: str,
    dsr_pnr: str,
    matched: bool,
    remarks: str,
):
    

    approval_date = nav_row.get("ApprovalDate", "")
 
    if pd.notna(approval_date):
        approval_date = pd.to_datetime(approval_date).date()
    
    return {
        "Location": nav_row.get("Location"),
        "ApprovalDate": nav_row.get("ApprovalDate", ""),
        "PNR_Nav": nav_pnr,
        "PNR_DSR": dsr_pnr,
        "FOP": nav_row.get("FOP"),
        "PaymentAmount": _get_nav_amount(nav_row),
        "Cash Amount": (
        dsr_row.get("Cash Amount")
        if dsr_row is not None else None
    ),
    
        "Credit Card Amount": (
    dsr_row.get("Credit Card Amount")
    if dsr_row is not None else None
),
        "Amount_DSR": ( dsr_row.get(cfg.DSR_TOTAL_COL) if dsr_row is not None and cfg.DSR_TOTAL_COL in dsr_row.index else None),
        "Currency": nav_row.get("CurrencyCode"),
        "PNR_Matched": "YES" if matched else "NO",
        "Amount_Source": _determine_source(dsr_row, nav_row),
        "Remarks": remarks,
    }
 


def _determine_source(
    dsr_row: Optional[pd.Series],
    nav_row: Optional[pd.Series],
) -> str:
    """Label where the amount data came from."""
    has_dsr = dsr_row is not None
    has_nav = nav_row is not None
    if has_dsr and has_nav:
        return "DSR & NAV"
    elif has_dsr:
        return "DSR Only"
    elif has_nav:
        return "NAV Only"
    return "Unknown"

import pandas as pd
import config as cfg
 

def build_nav_mapping(nav_df: pd.DataFrame, mapping_df: pd.DataFrame) -> pd.DataFrame:
    """
    Build NAV Mapping from NAV_Consolidated using existing DSR mapping.
    No re-matching is performed.
    """
 
    # Build lookup from existing mapping
    lookup = {}
 
    for _, row in mapping_df.iterrows():
        key = (
            str(row["PNR_Nav"]).strip().upper(),
            str(row["Location"]).strip().upper()
        )
        lookup[key] = row
        
    output = []

    for _, nav in nav_df.iterrows():
 
        nav_pnr = str(nav.get(cfg.NAV_PNR_COL, "")).strip().upper()
        location = str(nav.get("Location", "")).strip().upper()
 
        key = (nav_pnr, location)
 
        if key in lookup:
            m = lookup[key]
            

            
 

#             output.append({
#             "Location": location,
#             "ApprovalDate": nav.get("ApprovalDate"),
#             "PNR_Nav": nav_pnr,
#             "PNR_DSR": m.get("PNR_DSR"),   # <-- use the correct case
        
#             "FOP": nav.get("FOP"),
        
#             "Cash Amount": m.get("Cash Amount"),
#             "Credit Card Amount": m.get("Credit Card Amount"),
        
#             "PaymentAmount": nav.get("PaymentAmount"),
#             "Amount_DSR": m.get("Amount_DSR"),
        
#             "Currency": nav.get("CurrencyCode"),
#             "PNR_Matched": m.get("PNR_Matched"),
#             "Amount_Source": m.get("Amount_Source"),
#             "Remarks": m.get("Remarks"),
# })

            row = {
        "Location": location,
        "ApprovalDate": nav.get("ApprovalDate"),
        "PNR_Nav": nav_pnr,
        "PNR_DSR": m.get("PNR_DSR"),
        "FOP": nav.get("FOP"),
    
        "Cash Amount": m.get("Cash Amount"),
        "Credit Card Amount": m.get("Credit Card Amount"),
        "PaymentAmount": float(str(nav.get("PaymentAmount")).replace(",", "")) if pd.notna(nav.get("PaymentAmount"))  else None,
        "Amount_DSR": m.get("Amount_DSR"),
    
        "Currency": nav.get("CurrencyCode"),
        "PNR_Matched": m.get("PNR_Matched"),
        "Amount_Source": m.get("Amount_Source"),
        "Remarks": m.get("Remarks"),
    }
    
            
    
            output.append(row)
 
 
   
        else:
   
            output.append({
            "Location": location,
            "ApprovalDate": nav.get("ApprovalDate"),
            "PNR_Nav": nav_pnr,
            "PNR_DSR": "",
            "FOP": nav.get("FOP"),
        
            "Cash Amount": None,
            "Credit Card Amount": None,
        
            "PaymentAmount": nav.get("PaymentAmount"),
            "Amount_DSR": None,
        
            "Currency": nav.get("CurrencyCode"),
            "PNR_Matched": "NO",
            "Amount_Source": "NAV Only",
            "Remarks": "Only NAV PNR",
})
 
    return pd.DataFrame(output)
 