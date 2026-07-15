"""
Excel Report Generator
======================
Produces a two-sheet formatted Excel workbook:
 
  Sheet 1 — "PNR Mapping"      (row-by-row reconciliation detail)
  Sheet 2 — "Detailed Summary" (aggregated pivot by Currency with
                                 hierarchical merged headers in columns D–K)
 
All styling is applied via openpyxl.  No data is ever sent to an
external service — 100 % local, token-safe computation.
"""
from __future__ import annotations
 
import logging
from datetime import datetime
from pathlib import Path
from typing import Optional
 
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    GradientFill,
    PatternFill,
    Side,
)
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from output.validation_report import create_validation_report
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
 
logger = logging.getLogger(__name__)
 
# ─── Colour helpers ─────────────────────────────────────────────────────────
 
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(fill_type="solid", fgColor=hex_color)
 
 
def _font(bold: bool = False, color: str = "000000", size: int = 10) -> Font:
    return Font(bold=bold, color=color, size=size, name="Calibri")
 
 
def _border() -> Border:
    thin = Side(style="thin", color="AAAAAA")
    return Border(left=thin, right=thin, top=thin, bottom=thin)
 
 
def _center() -> Alignment:
    return Alignment(horizontal="center", vertical="center", wrap_text=True)
 
 
def _left() -> Alignment:
    return Alignment(horizontal="left", vertical="center")
 
 
# ─── Column auto-fit ────────────────────────────────────────────────────────
 
def _autofit_columns(ws) -> None:
    """Estimate and set column widths based on cell content length."""
    for col_cells in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            if cell.value is not None:
                try:
                    cell_len = len(str(cell.value))
                    if cell_len > max_len:
                        max_len = cell_len
                except Exception:
                    pass
        # Add padding; cap at 60 to avoid absurdly wide columns
        adjusted = min(max_len + 4, 60)
        ws.column_dimensions[col_letter].width = max(adjusted, 10)
 
 
# ════════════════════════════════════════════════════════════════════════════
# SHEET 1 — PNR MAPPING
# ════════════════════════════════════════════════════════════════════════════
 
_MAPPING_COLUMNS = [
    "Location",
    "ApprovalDate",
    "PNR_Nav",
    "PNR_DSR",
    "FOP",
    "PaymentAmount",
    "Amount_DSR",
    "Currency",
    
    "Amount_Source",
    "Remarks",
]
 
_FINANCIAL_COLS = {"Cash Amount", "Credit Card Amount", "Amount_nav", "Amount_dsr"}
 
 
def _write_mapping_sheet(ws, mapping_df: pd.DataFrame, sheet_name) -> None:
    """Write the PNR Mapping detail sheet."""
    if sheet_name:
        ws.title = sheet_name
    else:
        ws.title = cfg.MAPPING_SHEET
 
    # Ensure all required columns exist (fill missing with empty string)
    for col in _MAPPING_COLUMNS:
        if col not in mapping_df.columns:
            mapping_df[col] = ""
    
    
    df = mapping_df[_MAPPING_COLUMNS].copy()
    if "ApprovalDate" in df.columns:
        df["ApprovalDate"] = (pd.to_datetime(df["ApprovalDate"], errors="coerce").dt.strftime("%d-%m-%Y"))
 
    # ── Header row ──────────────────────────────────────────────────────────
    header_fill = _fill(cfg.HEADER_FILL_COLOR)
    header_font = _font(bold=True, color=cfg.HEADER_FONT_COLOR, size=10)
 
    for col_idx, col_name in enumerate(_MAPPING_COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill   = header_fill
        cell.font   = header_font
        cell.border = _border()
        cell.alignment = _center()
 
    ws.row_dimensions[1].height = 28
 
    # ── Data rows ────────────────────────────────────────────────────────────
    
 
    col_to_idx = {col_name: idx for idx, col_name in enumerate(_MAPPING_COLUMNS)}
 
    for row_idx, row_vals in enumerate(df.values, start=2):
        
        is_matched = False
 
        for col_idx, col_name in enumerate(_MAPPING_COLUMNS, start=1):
            value = row_vals[col_idx - 1]
 
            # Convert NaT / NaN to empty string, format dates cleanly
            if pd.isna(value) if not isinstance(value, str) else False:
                value = ""
            elif isinstance(value, (datetime, pd.Timestamp)):
                value = value.date()
            elif isinstance(value, str) and " 00:00:00" in value:
                value = value.replace(" 00:00:00", "")
 
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if col_name == "ApprovalDate":
                cell.number_format = "dd/mm/yyyy"
            cell.border    = _border()
            cell.alignment = _center() if col_name in {"PNR_Matched", "FOP"} else _left()
 
            # Financial number format
            if col_name in _FINANCIAL_COLS:
                cell.number_format = '#,##0.00'
                cell.alignment     = Alignment(horizontal="right", vertical="center")
            
            #FOP should always be text
            if col_name == "FOP":
                cell.number_format = "@"
            # PNR_Matched colour coding
            
 
    ws.freeze_panes = "A2"   # Freeze header row
    _autofit_columns(ws)
    logger.info(f"[ExcelWriter] '{cfg.MAPPING_SHEET}' sheet written: {len(df)} rows")
 
 
# ════════════════════════════════════════════════════════════════════════════
# RAW CONSOLIDATED DATA SHEET WRITER
# ════════════════════════════════════════════════════════════════════════════
 
def _write_raw_data_sheet(ws, df: pd.DataFrame, title: str) -> None:
    """Write raw unconsolidated DataFrame rows to a sheet with standard styling."""
    ws.title = title
 
    df = df.copy()
    df = df.drop(columns=["PaymentText"], errors="ignore")
    # Drop internal tracker columns (but keep source trace columns initially to allow filtering)
    internal_drops = [c for c in df.columns if str(c).startswith("_") and c not in ("_source_file", "_source_sheet")]
    if internal_drops:
        df = df.drop(columns=internal_drops, errors="ignore")
 
    # Rename tracking columns to cleaner headers before exclusion filtering
    rename_dict = {}
    if "_source_file" in df.columns:
        rename_dict["_source_file"] = "Source File"
    if "_source_sheet" in df.columns:
        rename_dict["_source_sheet"] = "Source Sheet"
    if rename_dict:
        df = df.rename(columns=rename_dict)
 
    # Exclude columns per user requirements for DSR_Consolidated
    if title == "DSR_Consolidated":
        drop_patterns = ["ebt slip number", "flight number", "flight no", "remarks", "source sheet", "source file"]
        cols_to_drop = []
        for c in df.columns:
            c_str = str(c).strip().lower()
            if any(p in c_str for p in drop_patterns):
                cols_to_drop.append(c)
            elif c_str.startswith("currency"):
                if c_str != "currency":
                    cols_to_drop.append(c)
        if cols_to_drop:
            df = df.drop(columns=cols_to_drop, errors="ignore")
 
    # Exclude columns per user requirements for NAV_Consolidated
    elif title == "NAV_Consolidated":
        drop_patterns = [
            "department", "agent", "requestedamount", "paymentamountabs",
            "itemcount", "bankauthcode", "paymenttype", "authorizationcode",
            "displaydigits", "source sheet", "source file"
        ]
        cols_to_drop = []
        for c in df.columns:
            c_str = str(c).strip().lower()
            if any(p == c_str for p in drop_patterns):
                cols_to_drop.append(c)
        if cols_to_drop:
            df = df.drop(columns=cols_to_drop, errors="ignore")
 
    # Ensure all column headers are strings
    df.columns = [str(c) if pd.notna(c) and str(c).strip() != "" else f"Col_{i}" for i, c in enumerate(df.columns)]
 
    # Header styling
    header_fill = _fill(cfg.HEADER_FILL_COLOR)
    header_font = _font(bold=True, color=cfg.HEADER_FONT_COLOR, size=10)
 
    for col_idx, col_name in enumerate(df.columns, start=1):
        
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        
        cell.fill   = header_fill
        cell.font   = header_font
        cell.border = _border()
        cell.alignment = _center()
 
    ws.row_dimensions[1].height = 28
 
    # Data rows styling (Optimized: skip cell borders and background fills for faster execution)
    if title == "NAV_Consolidated":
        print(df[["ApprovalDate", "PaymentAmount", "CurrencyCode", "FOP"]].head(10))
    for row_idx, row_data in enumerate(dataframe_to_rows(df, index=False, header=False), start=2):
        for col_idx, val in enumerate(row_data, start=1):
            if isinstance(val, str):
                temp= val.replace(",", "").strip()
                try:
                    val = float(temp)
                except ValueError:
                    pass
            if pd.isna(val) if not isinstance(val, str) else False:
                val = ""
            elif isinstance(val, (datetime, pd.Timestamp)):
                val = val.strftime("%d-%m-%Y")
            elif isinstance(val,str) and " " in val:
                val = val.split(" ")[0]
            if row_idx == 2:
                print(type(val), val)
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
            cell.font = _font(size=10)
            cell.alignment = _left()
 
    ws.freeze_panes = "A2"
    _autofit_columns(ws)
    logger.info(f"[ExcelWriter] Raw data sheet '{title}' written: {len(df)} rows")



 
# ════════════════════════════════════════════════════════════════════════════
# PUBLIC ENTRY POINT
# ════════════════════════════════════════════════════════════════════════════
 
def write_report(
    mapping_df: pd.DataFrame,
    nav_mapping_df: pd.DataFrame,
    dsr_df: pd.DataFrame,
    nav_df: pd.DataFrame,
    combined_mapping_df: None,
    summary_df: None,
    output_path: Optional[Path] = None,
) -> Path:
    """
    Build and save the complete reconciliation workbook.
 
    Parameters
    ----------
    mapping_df   : Output DataFrame from pipeline.matcher.match_pnrs().
    dsr_df       : Raw consolidated DSR DataFrame.
    nav_df       : Raw consolidated NAV DataFrame.
    output_path  : Full path to save the .xlsx file.  If None, a
                   timestamped filename is generated inside OUTPUT_DIR.
 
    Returns
    -------
    Path  Absolute path to the saved workbook.
    """
    if output_path is None:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"Reconciliation_{cfg.TARGET_MONTH:02d}_{cfg.TARGET_YEAR}_{ts}.xlsx"
        output_path = Path(cfg.OUTPUT_DIR) / filename
 
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
 
    wb = Workbook()
    wb.remove(wb.active)   # Remove the default empty sheet
 
    # ws_mapping  = wb.create_sheet("DSR_Mapping")
    # ws_nav_mapping = wb.create_sheet("NAV_Mapping")
    ws_dsr      = wb.create_sheet("DSR_Consolidated")
    print(nav_df.columns.tolist())
    
    ws_nav      = wb.create_sheet("NAV_Consolidated")
    
    
    # _write_mapping_sheet(ws_mapping,  mapping_df, "DSR_Mapping")
    # _write_mapping_sheet(ws_nav_mapping, nav_mapping_df, "NAV_Mapping")
    if combined_mapping_df is not None:
        ws = wb.create_sheet("Final_Mapping")
        combined_mapping_df = combined_mapping_df.drop(columns=["PNR_Matched"], errors="ignore")
        _write_mapping_sheet(ws, combined_mapping_df, "Final_Mapping")
    
    if summary_df is not None:
        ws_summary = wb.create_sheet("Summary")
        _write_raw_data_sheet(ws_summary, summary_df, "Summary")
    _write_raw_data_sheet(ws_dsr,     dsr_df, "DSR_Consolidated")
    _write_raw_data_sheet(ws_nav,     nav_df, "NAV_Consolidated")
    
    

    missing_df = create_validation_report(master_df=dsr_df, mapping_df=mapping_df)
 
    # ws_validation = wb.create_sheet("Validation_Missing_DSR")
    # _write_raw_data_sheet(ws_validation, missing_df, "Validation_Missing_DSR")

    wb.save(str(output_path))
    logger.info(f"[ExcelWriter] Workbook saved -> {output_path}")
    return output_path
 