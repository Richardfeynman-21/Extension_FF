"""End-to-end sync orchestration between Crizac portal and Google Sheets."""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Optional

from .config import AppConfig
from .excel_parser import ParsedTable, parse_excel_file
from .filters import FilterResult, FilterSettings, apply_filters, extract_available_options
from .sheets_updater import SyncSummary, update_google_sheet

LogCallback = Callable[[str], None]


def _noop_log(_: str) -> None:
    return


def _apply_configured_filters(config: AppConfig, table: ParsedTable, log: LogCallback) -> FilterResult:
    settings = FilterSettings.from_config(config)
    result = apply_filters(table, settings)
    if settings.is_active():
        log(
            f"Filters applied: {result.total_rows} total -> {result.excluded_rows} skipped "
            f"(intake={result.excluded_by_intake}, status={result.excluded_by_status}, "
            f"duplicates={result.excluded_by_duplicate}, date={result.excluded_by_date}) "
            f"-> {result.kept_rows} kept."
        )
    else:
        log(f"No filters enabled; keeping all {result.total_rows} row(s).")
    return result


def fetch_excel_filter_options(
    file_path: Path,
    sheet_name: Optional[str] = None,
    log: LogCallback = _noop_log,
) -> dict[str, list[str]]:
    """Read available Intake and Primary Status values from an Excel/CSV file."""
    table = parse_excel_file(file_path, sheet_name=sheet_name or None)
    options = extract_available_options(table.headers, table.rows)
    log(
        f"Loaded {len(options['intakes'])} intake(s) and {len(options['statuses'])} status(es) "
        f"from {file_path.name}."
    )
    return options


def preview_local_filters(config: AppConfig, file_path: Path, log: LogCallback = _noop_log) -> FilterResult:
    """Parse a local Excel/CSV file and preview filter counts without updating Google Sheets."""
    log(f"Previewing filters on: {file_path}")
    table = parse_excel_file(file_path, sheet_name=config.excel_sheet_name or None)
    log(f"Parsed sheet '{table.sheet_name}': {len(table.headers)} column(s), {len(table.rows)} row(s).")
    return _apply_configured_filters(config, table, log)


def sync_local_file(config: AppConfig, file_path: Path, log: LogCallback = _noop_log) -> SyncSummary:
    """Parse an already-downloaded Excel/CSV file, apply filters, and incrementally update Google Sheets."""
    log(f"Parsing export file: {file_path}")
    table = parse_excel_file(file_path, sheet_name=config.excel_sheet_name or None)
    log(
        f"Parsed sheet '{table.sheet_name}': {len(table.headers)} column(s), {len(table.rows)} row(s)."
    )
    filtered = _apply_configured_filters(config, table, log)
    summary = update_google_sheet(config, filtered.table, log=log)
    log(
        f"Sync complete ({summary.sync_mode}): '{summary.spreadsheet_title}' -> "
        f"'{summary.worksheet_title}' (modified={summary.rows_updated}, "
        f"new_added={summary.rows_appended}, unchanged={summary.rows_unchanged})."
    )
    return summary


def run_full_sync(config: AppConfig, log: LogCallback = _noop_log) -> tuple[Path, SyncSummary]:
    """Download the latest Excel sheet from Crizac and incrementally sync it to Google Sheets."""
    from .portal_client import download_portal_excel

    sheet_errors = config.validate_sheets()
    if sheet_errors:
        raise ValueError("Invalid Google Sheets configuration:\n- " + "\n- ".join(sheet_errors))

    downloaded_file: Optional[Path] = download_portal_excel(config, log=log)
    if downloaded_file is None:
        raise RuntimeError("Portal download returned no file.")
    summary = sync_local_file(config, downloaded_file, log=log)
    return downloaded_file, summary
