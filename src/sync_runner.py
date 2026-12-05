"""End-to-end sync orchestration between Crizac portal and Google Sheets."""

from __future__ import annotations

from pathlib import Path
from typing import Callable, Optional

from .config import AppConfig
from .excel_parser import ParsedTable, parse_excel_file
from .filters import FilterResult, apply_filters, load_filter_rules
from .sheets_updater import SyncSummary, update_google_sheet

LogCallback = Callable[[str], None]


def _noop_log(_: str) -> None:
    return


def _apply_configured_filters(config: AppConfig, table: ParsedTable, log: LogCallback) -> FilterResult:
    rules = load_filter_rules(config.filter_rules_file)
    result = apply_filters(table, rules)
    enabled_count = sum(1 for r in rules if r.enabled and r.conditions)
    if enabled_count > 0:
        log(
            f"Applied {enabled_count} filter rule(s) from {config.filter_rules_file.name}: "
            f"{result.total_rows} total -> {result.excluded_rows} excluded -> {result.kept_rows} kept."
        )
        for rule_name, hits in result.rule_hits.items():
            log(f"  - Rule '{rule_name}': matched {hits} row(s)")
    else:
        log("No enabled filter rules; keeping all parsed rows.")
    return result


def preview_local_filters(config: AppConfig, file_path: Path, log: LogCallback = _noop_log) -> FilterResult:
    """Parse a local Excel/CSV file and preview filter counts without updating Google Sheets."""
    log(f"Previewing filters on: {file_path}")
    table = parse_excel_file(file_path, sheet_name=config.excel_sheet_name or None)
    log(f"Parsed sheet '{table.sheet_name}': {len(table.headers)} column(s), {len(table.rows)} row(s).")
    return _apply_configured_filters(config, table, log)


def sync_local_file(config: AppConfig, file_path: Path, log: LogCallback = _noop_log) -> SyncSummary:
    """Parse an already-downloaded Excel/CSV file, apply filters, and update Google Sheets."""
    log(f"Parsing export file: {file_path}")
    table = parse_excel_file(file_path, sheet_name=config.excel_sheet_name or None)
    log(
        f"Parsed sheet '{table.sheet_name}': {len(table.headers)} column(s), {len(table.rows)} row(s)."
    )
    filtered = _apply_configured_filters(config, table, log)
    summary = update_google_sheet(config, filtered.table, log=log)
    log(
        f"Sync complete ({summary.sync_mode}): '{summary.spreadsheet_title}' -> "
        f"'{summary.worksheet_title}' (written={summary.rows_written}, "
        f"updated={summary.rows_updated}, appended={summary.rows_appended})."
    )
    return summary


def run_full_sync(config: AppConfig, log: LogCallback = _noop_log) -> tuple[Path, SyncSummary]:
    """Download the latest Excel sheet from Crizac and sync it to Google Sheets."""
    from .portal_client import download_portal_excel

    sheet_errors = config.validate_sheets()
    if sheet_errors:
        raise ValueError("Invalid Google Sheets configuration:\n- " + "\n- ".join(sheet_errors))

    downloaded_file: Optional[Path] = download_portal_excel(config, log=log)
    if downloaded_file is None:
        raise RuntimeError("Portal download returned no file.")
    summary = sync_local_file(config, downloaded_file, log=log)
    return downloaded_file, summary
