"""
Safe Date Parser
================
Enforces day-first parsing to prevent the classic date-trap where
"05.02.2026" could be misread as May 2 instead of February 5.
 
All date parsing throughout the system must route through this module.
"""
from __future__ import annotations
 
import logging
 
import pandas as pd
 
logger = logging.getLogger(__name__)
 
# Date formats tried in order (most specific first)
_DATE_FORMATS = [
    "%d.%m.%Y",    # 05.02.2026
    "%d/%m/%Y",    # 05/02/2026
    "%d-%m-%Y",    # 05-02-2026
    "%d %m %Y",    # 05 02 2026
    "%d-%b-%Y",    # 05-Feb-2026
    "%d %b %Y",    # 05 Feb 2026
    "%d.%m.%y",    # 05.02.26
    "%d-%b-%y",    # 05-Feb-26
    "%Y-%m-%d",    # 2026-02-05  (ISO — safe because year is first)
    "%Y-%m-%d %H:%M:%S",  # 2026-02-05 00:00:00
]
 
 
def parse_dates(series: pd.Series) -> pd.Series:
    """
    Parse a Series of date strings safely with dayfirst=True.
 
    Strategy
    --------
    1. Preprocess short date formats (e.g. '5-Feb' -> '5-Feb-2026') to ensure correct year.
    2. Try each explicit format in _DATE_FORMATS to get fast, unambiguous results.
    3. Fall back to pandas inference with dayfirst=True, caught in try-except block.
    4. Element-by-element fallback to prevent OutOfBoundsDatetime crashes.
    """
    if pd.api.types.is_datetime64_any_dtype(series):
        return series  # Already parsed — return as-is
 
    import re
    import config as cfg
    year_str = str(cfg.TARGET_YEAR)
 
    # Convert to string and clean
    s = series.astype(str).str.strip()
 
    # Preprocess: append target year to short month abbreviation strings like "5-Feb" -> "5-Feb-2026"
    def _fix_date_str(val: str) -> str:
        val_clean = val.strip()
        if re.match(r"^\d{1,2}-[A-Za-z]{3}$", val_clean):
            return f"{val_clean}-{year_str}"
        return val_clean
 
    s_clean = s.apply(_fix_date_str)
 
    result = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    remaining_mask = result.isna()
 
    # ── Attempt each explicit format ─────────────────────────────────────────
    for fmt in _DATE_FORMATS:
        if not remaining_mask.any():
            break
        try:
            parsed = pd.to_datetime(
                s_clean[remaining_mask],
                format=fmt,
                errors="coerce",
            )
            result[remaining_mask] = parsed
            remaining_mask = result.isna()
        except Exception:
            pass
 
    # ── Pandas inference fallback ─────────────────────────────────────────────
    if remaining_mask.any():
        try:
            parsed = pd.to_datetime(
                s_clean[remaining_mask],
                dayfirst=True,
                errors="coerce",
            )
            result[remaining_mask] = parsed
            remaining_mask = result.isna()
        except Exception:
            # Fall back to element-by-element parsing to isolate out-of-bounds values
            for idx in s_clean[remaining_mask].index:
                val = s_clean.loc[idx]
                try:
                    parsed_val = pd.to_datetime(val, dayfirst=True, errors="coerce")
                    result.loc[idx] = parsed_val
                except Exception:
                    result.loc[idx] = pd.NaT
            remaining_mask = result.isna()
 
    # ── Report any still-unparseable values ───────────────────────────────────
    n_failed = remaining_mask.sum()
    if n_failed:
        bad_samples = series[remaining_mask].dropna().unique()[:5]
        logger.warning(
            f"[DateParser] {n_failed} date value(s) could not be parsed and are set to NaT. "
            f"Samples: {bad_samples.tolist()}"
        )
 
    return result
 