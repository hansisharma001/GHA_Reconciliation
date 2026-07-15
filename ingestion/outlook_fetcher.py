"""
Outlook DSR Attachment Fetcher
==============================
Connects to the local Outlook client via COM automation and downloads
Excel/CSV attachments from emails received within TARGET_MONTH / TARGET_YEAR.
 
Only DSR-classified attachments are saved.  Navitaire/PBC files must be
provided manually in INPUT_DIR.
 
When MANUAL_OVERRIDE = True this module is bypassed entirely; the loader
will instead scan INPUT_DIR for files placed there manually.
"""
from __future__ import annotations
 
import logging
from datetime import datetime
from pathlib import Path
from typing import Optional
 
import sys
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config as cfg
from ingestion.classifier import classify_file, FileType
 
logger = logging.getLogger(__name__)
 
_SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".csv"}
 
 
def fetch_dsr_attachments() -> list[Path]:
    """
    Entry point for the Outlook ingestion layer.
 
    Returns a list of Paths pointing to downloaded DSR files saved in
    OUTLOOK_STAGING_DIR.  Returns an empty list when MANUAL_OVERRIDE=True.
    """
    if cfg.MANUAL_OVERRIDE:
        logger.info(
            "[OutlookFetcher] MANUAL_OVERRIDE=True — skipping Outlook. "
            f"Place DSR files in: {cfg.INPUT_DIR}"
        )
        return []
 
    try:
        import win32com.client  # type: ignore
    except ImportError:
        logger.error(
            "[OutlookFetcher] 'pywin32' is not installed.  "
            "Install it with: pip install pywin32  "
            "OR set MANUAL_OVERRIDE=True in config.py"
        )
        return []
 
    return _fetch_via_com(win32com)
 
 
def _fetch_via_com(win32com) -> list[Path]:  # noqa: ANN001
    """Internal: use win32com to iterate Outlook inbox and pull attachments."""
    staging: Path = cfg.OUTLOOK_STAGING_DIR
    staging.mkdir(parents=True, exist_ok=True)
 
    start_dt = datetime(cfg.TARGET_YEAR, cfg.TARGET_MONTH, 1)
    if cfg.TARGET_MONTH == 12:
        end_dt = datetime(cfg.TARGET_YEAR + 1, 1, 1)
    else:
        end_dt = datetime(cfg.TARGET_YEAR, cfg.TARGET_MONTH + 1, 1)
 
    logger.info(
        f"[OutlookFetcher] Searching Outlook inbox for attachments between "
        f"{start_dt.date()} and {end_dt.date()} …"
    )
 
    downloaded: list[Path] = []
    try:
        outlook   = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        inbox     = outlook.GetDefaultFolder(cfg.OUTLOOK_FOLDER_INDEX)
        messages  = inbox.Items
        messages.Sort("[ReceivedTime]", True)   # newest first
 
        for msg in messages:
            try:
                # Isolate individual message property read errors
                try:
                    received: datetime = msg.ReceivedTime.replace(tzinfo=None)
                except Exception:
                    continue
 
                # Stop iterating once we go past the target window
                if received < start_dt:
                    break
                if received >= end_dt:
                    continue
 
                # Access attachments safely
                try:
                    atts = msg.Attachments
                except Exception as exc:
                    logger.warning(f"[OutlookFetcher] Could not access attachments for message: {exc}")
                    continue
 
                for att in atts:
                    try:
                        saved = _maybe_save_attachment(att, staging)
                        if saved:
                            downloaded.append(saved)
                    except Exception as exc:
                        logger.warning(f"[OutlookFetcher] Failed to process attachment: {exc}")
            except Exception as msg_exc:
                logger.warning(f"[OutlookFetcher] Skipped processing message due to unexpected error: {msg_exc}")
 
    except Exception as exc:
        logger.error(f"[OutlookFetcher] COM connection error: {exc}")
 
    logger.info(f"[OutlookFetcher] Downloaded {len(downloaded)} DSR attachment(s)")
    return downloaded
 
 
def _maybe_save_attachment(att, staging: Path) -> Optional[Path]:
    """Save attachment if it is an Excel/CSV and classifies as DSR."""
    try:
        filename = att.FileName
    except Exception:
        return None
 
    if Path(filename).suffix.lower() not in _SUPPORTED_EXTENSIONS:
        return None
 
    save_path = staging / filename
    try:
        att.SaveAsFile(str(save_path))
    except Exception as exc:
        logger.warning(f"[OutlookFetcher] Could not save '{filename}': {exc}")
        return None
 
    # Classify the saved file
    file_type = classify_file(save_path)
    if file_type == FileType.DSR:
        logger.info(f"[OutlookFetcher] Saved DSR attachment: {filename}")
        return save_path
    else:
        # Not a DSR — delete and skip
        save_path.unlink(missing_ok=True)
        logger.debug(f"[OutlookFetcher] Skipped non-DSR attachment: {filename} ({file_type.value})")
        return None
 