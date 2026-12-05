"""Simple, fixed-option filters for Crizac application data."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any, Optional

from .config import AppConfig
from .excel_parser import ParsedTable

DEFAULT_INTAKES = [
    "January/February 2027",
    "November/December 2026",
    "September/October 2026",
    "July/August 2026",
    "May/June 2026",
    "Spring 2026",
    "March/April 2026",
    "January/February 2026",
]

DEFAULT_PRIMARY_STATUSES = [
    "Offer Issued",
    "Application Processed",
    "Application Not Processed",
    "With CAS Team/Payment Team",
    "Full and Final Payment Done",
    "Commission In Process",
    "Enquiry",
    "Suggested Alternate Institution",
    "Case Closed",
    "Non Commissionable Cases",
    "Refund Required",
]

VALID_DATE_COLUMNS = ("", "Last Updated", "Date Added")

_DATE_FORMATS = (
    "%d-%m-%Y",
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%Y/%m/%d",
    "%d-%m-%Y %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
)


@dataclass
class FilterSettings:
    """Fixed filter options configured via UI checkboxes and date pickers."""

    excluded_intakes: list[str] = field(default_factory=list)
    excluded_statuses: list[str] = field(default_factory=list)
    exclude_duplicates: bool = False
    date_column: str = ""
    date_from: str = ""
    date_to: str = ""

    @classmethod
    def from_config(cls, config: AppConfig) -> "FilterSettings":
        return cls(
            excluded_intakes=list(config.filter_exclude_intakes),
            excluded_statuses=list(config.filter_exclude_statuses),
            exclude_duplicates=bool(config.filter_exclude_duplicates),
            date_column=config.filter_date_column.strip(),
            date_from=config.filter_date_from.strip(),
            date_to=config.filter_date_to.strip(),
        )

    def is_active(self) -> bool:
        return bool(
            self.excluded_intakes
            or self.excluded_statuses
            or self.exclude_duplicates
            or (self.date_column and (self.date_from or self.date_to))
        )


@dataclass
class FilterResult:
    """Filtered table plus per-filter exclusion counts."""

    table: ParsedTable
    total_rows: int
    kept_rows: int
    excluded_rows: int
    excluded_by_intake: int
    excluded_by_status: int
    excluded_by_duplicate: int
    excluded_by_date: int


def parse_date_value(raw: Any) -> Optional[date]:
    """Parse common Crizac / ISO date strings into a Python date."""
    if raw is None:
        return None
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    text = str(raw).strip()
    if not text:
        return None
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _get_cell(row: list[Any], header_index: dict[str, int], col_name: str) -> str:
    idx = header_index.get(col_name.lower())
    if idx is None or idx >= len(row):
        return ""
    val = row[idx]
    return "" if val is None else str(val).strip()


def extract_available_options(headers: list[str], rows: list[list[Any]]) -> dict[str, list[str]]:
    """Collect unique Intake and Primary Status values seen in an Excel or Google Sheet table."""
    header_index = {str(h).strip().lower(): i for i, h in enumerate(headers)}
    intakes: list[str] = []
    seen_intakes: set[str] = set()
    statuses: list[str] = []
    seen_statuses: set[str] = set()

    for row in rows:
        intake = _get_cell(row, header_index, "Intake")
        if intake and intake.lower() not in seen_intakes:
            seen_intakes.add(intake.lower())
            intakes.append(intake)

        status = _get_cell(row, header_index, "Primary Status")
        if status and status.lower() not in seen_statuses:
            seen_statuses.add(status.lower())
            statuses.append(status)

    return {"intakes": intakes, "statuses": statuses}


def apply_filters(table: ParsedTable, settings: FilterSettings) -> FilterResult:
    """Filter parsed rows according to the user's fixed Intake, Status, Duplicate, and Date options."""
    if not settings.is_active():
        return FilterResult(
            table=table,
            total_rows=len(table.rows),
            kept_rows=len(table.rows),
            excluded_rows=0,
            excluded_by_intake=0,
            excluded_by_status=0,
            excluded_by_duplicate=0,
            excluded_by_date=0,
        )

    header_index = {h.strip().lower(): i for i, h in enumerate(table.headers)}
    blocked_intakes = {v.strip().lower() for v in settings.excluded_intakes if v.strip()}
    blocked_statuses = {v.strip().lower() for v in settings.excluded_statuses if v.strip()}

    from_date: Optional[date] = None
    to_date: Optional[date] = None
    date_col = settings.date_column.strip()
    if date_col:
        if settings.date_from:
            from_date = parse_date_value(settings.date_from)
            if from_date is None:
                raise ValueError(f"Invalid From Date '{settings.date_from}'. Use DD-MM-YYYY or YYYY-MM-DD.")
        if settings.date_to:
            to_date = parse_date_value(settings.date_to)
            if to_date is None:
                raise ValueError(f"Invalid To Date '{settings.date_to}'. Use DD-MM-YYYY or YYYY-MM-DD.")

    kept: list[list[Any]] = []
    ex_intake = 0
    ex_status = 0
    ex_dup = 0
    ex_date = 0

    for row in table.rows:
        if blocked_intakes:
            row_intake = _get_cell(row, header_index, "Intake").lower()
            if row_intake in blocked_intakes:
                ex_intake += 1
                continue

        if blocked_statuses:
            row_status = _get_cell(row, header_index, "Primary Status").lower()
            if row_status in blocked_statuses:
                ex_status += 1
                continue

        if settings.exclude_duplicates:
            sec_status = _get_cell(row, header_index, "Secondary Status").lower()
            if sec_status == "duplicate entry":
                ex_dup += 1
                continue

        if date_col and (from_date is not None or to_date is not None):
            cell_raw = _get_cell(row, header_index, date_col)
            cell_date = parse_date_value(cell_raw)
            if cell_date is None:
                ex_date += 1
                continue
            if from_date is not None and cell_date < from_date:
                ex_date += 1
                continue
            if to_date is not None and cell_date > to_date:
                ex_date += 1
                continue

        kept.append(row)

    filtered_table = ParsedTable(
        headers=list(table.headers),
        rows=kept,
        source_file=table.source_file,
        sheet_name=table.sheet_name,
    )
    return FilterResult(
        table=filtered_table,
        total_rows=len(table.rows),
        kept_rows=len(kept),
        excluded_rows=len(table.rows) - len(kept),
        excluded_by_intake=ex_intake,
        excluded_by_status=ex_status,
        excluded_by_duplicate=ex_dup,
        excluded_by_date=ex_date,
    )
