"""Core extraction and export logic (no direct Outlook dependency)."""

from __future__ import annotations

import logging
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Optional

import pandas as pd

from .config import ExportConfig
from .outlook_client import MAIL_ITEM_CLASS, resolve_smtp_address

log = logging.getLogger(__name__)

# Characters Excel (openpyxl) refuses to write.
_ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

COLUMNS = [
    "Date",
    "Original_Outlook_Timestamp",
    "Sender",
    "Email",
    "Subject",
    "Body",
    "Attachments",
]


def build_restrict_filter(start: datetime, end: Optional[datetime] = None) -> str:
    """Build an Outlook ``Items.Restrict`` filter string.

    Outlook expects ``MM/DD/YYYY HH:MM AM/PM`` regardless of system locale.
    """
    fmt = "%m/%d/%Y %I:%M %p"
    clause = f"[ReceivedTime] >= '{start.strftime(fmt)}'"
    if end is not None:
        clause += f" AND [ReceivedTime] < '{end.strftime(fmt)}'"
    return clause


def sanitize_text(value: Any, limit: Optional[int] = None) -> str:
    """Strip characters Excel can't store and truncate to the cell limit."""
    text = "" if value is None else str(value)
    text = _ILLEGAL_XML_CHARS.sub("", text)
    if limit is not None and len(text) > limit:
        text = text[:limit] + " ...[truncated]"
    return text


def to_naive_datetime(value: Any):
    """Convert an Outlook/pywintypes datetime to a timezone-naive Timestamp."""
    try:
        ts = pd.Timestamp(value)
        if ts.tzinfo is not None:
            ts = ts.tz_localize(None)
        return ts
    except Exception:
        return pd.NaT


def mail_to_record(mail, include_body: bool = True, max_body_chars: int = 32_000) -> dict:
    received = mail.ReceivedTime
    return {
        "Date": to_naive_datetime(received),
        "Original_Outlook_Timestamp": str(received),
        "Sender": sanitize_text(mail.SenderName),
        "Email": sanitize_text(resolve_smtp_address(mail)),
        "Subject": sanitize_text(mail.Subject, max_body_chars),
        "Body": sanitize_text(mail.Body, max_body_chars) if include_body else "",
        "Attachments": mail.Attachments.Count,
    }


def collect_emails(
    items: Iterable,
    include_body: bool = True,
    max_body_chars: int = 32_000,
    total: Optional[int] = None,
    progress: Optional[Callable[[int, Optional[int]], None]] = None,
) -> pd.DataFrame:
    """Turn an iterable of Outlook items into a DataFrame of mail records."""
    records = []
    skipped = 0
    for i, item in enumerate(items, start=1):
        try:
            if getattr(item, "Class", None) == MAIL_ITEM_CLASS:
                records.append(mail_to_record(item, include_body, max_body_chars))
        except Exception as exc:
            skipped += 1
            log.warning("Skipping item %d: %s", i, exc)
        if progress and i % 100 == 0:
            progress(i, total)
    if skipped:
        log.warning("%d item(s) could not be processed.", skipped)
    return pd.DataFrame(records, columns=COLUMNS)


def fetch_items(folder, start: datetime, end: Optional[datetime] = None):
    """Return a filtered, newest-first Outlook Items collection."""
    items = folder.Items
    items.Sort("[ReceivedTime]", True)
    return items.Restrict(build_restrict_filter(start, end))


def write_excel(df: pd.DataFrame, path: Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl", datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        df.to_excel(writer, index=False, sheet_name="Emails")
        ws = writer.sheets["Emails"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        widths = {"A": 20, "B": 34, "C": 24, "D": 32, "E": 50, "F": 80, "G": 12}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
    return path


def run_export(config: ExportConfig, namespace=None) -> pd.DataFrame:
    """Full pipeline: connect, filter, extract, write."""
    from . import outlook_client

    namespace = namespace or outlook_client.connect()
    folder = outlook_client.get_folder(namespace, config.folder)
    items = fetch_items(folder, config.start_date, config.end_date)
    total = items.Count
    log.info("Found %d matching item(s) in %s", total, config.folder)

    df = collect_emails(
        items,
        include_body=config.include_body,
        max_body_chars=config.max_body_chars,
        total=total,
        progress=lambda done, tot: log.info("Processed %d of %s", done, tot),
    )
    write_excel(df, config.output_file)
    return df
