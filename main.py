"""Entry point supporting both the desktop GUI app and CLI testing modes."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from src.config import AppConfig
from src.sheets_updater import test_sheets_connection
from src.sync_runner import preview_local_filters, run_full_sync, sync_local_file


def _cli_log(msg: str) -> None:
    print(msg, flush=True)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Local Crizac portal Excel downloader & Google Sheets updater."
    )
    parser.add_argument(
        "--cli",
        action="store_true",
        help="Run the full portal-download -> filter -> Google Sheets sync without opening the GUI.",
    )
    parser.add_argument(
        "--download-only",
        action="store_true",
        help="Test logging into the portal and downloading the Excel file only.",
    )
    parser.add_argument(
        "--test-sheets",
        action="store_true",
        help="Test Google Service Account authentication and target Google Sheet access.",
    )
    parser.add_argument(
        "--local-file",
        type=Path,
        default=None,
        help="Sync an existing local .xlsx/.xls/.csv file to Google Sheets (skip portal login).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Used with --local-file: preview filter counts without updating Google Sheets.",
    )
    parser.add_argument(
        "--filters-file",
        type=Path,
        default=None,
        help="Optional path to a filter rules JSON file.",
    )
    parser.add_argument(
        "--env-file",
        type=Path,
        default=None,
        help="Optional path to a custom .env file.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    run_cli_mode = any(
        [args.cli, args.download_only, args.test_sheets, args.local_file is not None]
    )
    if not run_cli_mode:
        from src.gui import launch_gui

        return launch_gui()

    config = AppConfig.load(env_path=args.env_file)
    if args.filters_file is not None:
        config.filter_rules_file = args.filters_file.expanduser().resolve()

    if args.test_sheets:
        test_sheets_connection(config, log=_cli_log)
        return 0

    if args.download_only:
        from src.portal_client import download_portal_excel

        path = download_portal_excel(config, log=_cli_log)
        _cli_log(f"Download test succeeded: {path}")
        return 0

    if args.local_file is not None:
        target = args.local_file.expanduser().resolve()
        if args.dry_run:
            preview_local_filters(config, target, log=_cli_log)
        else:
            sync_local_file(config, target, log=_cli_log)
        return 0

    run_full_sync(config, log=_cli_log)
    return 0


if __name__ == "__main__":
    sys.exit(main())
