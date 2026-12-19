"""Configuration for an export run."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

# Excel hard limit is 32,767 characters per cell.
EXCEL_CELL_LIMIT = 32_000


@dataclass(frozen=True)
class ExportConfig:
    start_date: datetime
    output_file: Path
    end_date: Optional[datetime] = None
    folder: str = "inbox"
    include_body: bool = True
    max_body_chars: int = EXCEL_CELL_LIMIT
