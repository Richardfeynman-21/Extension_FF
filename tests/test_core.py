"""Unit tests for config, Excel parsing, fixed filters, and incremental Google Sheets sync."""

from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd

from src.config import AppConfig, extract_sheet_id
from src.excel_parser import ParsedTable, parse_excel_file
from src.filters import FilterSettings, apply_filters, extract_available_options
from src.sheets_updater import update_google_sheet


class TestConfig(unittest.TestCase):
    def test_extract_sheet_id_from_url_and_raw(self) -> None:
        url = "https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz/edit#gid=0"
        self.assertEqual(extract_sheet_id(url), "1AbCdEfGhIjKlMnOpQrStUvWxYz")
        self.assertEqual(extract_sheet_id("1AbCdEfGhIjKlMnOpQrStUvWxYz"), "1AbCdEfGhIjKlMnOpQrStUvWxYz")
        self.assertEqual(extract_sheet_id(""), "")

    def test_save_and_load_env(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            env_path = Path(tmp) / ".env"
            cfg = AppConfig(
                portal_url="https://www.crizac.com/authentication/login",
                portal_username="user@example.com",
                portal_password="p@ss#word$123",
                google_sheet_id="https://docs.google.com/spreadsheets/d/TEST_SHEET_ID/edit",
                google_worksheet_name="Applications",
                sync_mode="smart_top",
                upsert_key_column="CAMS ID",
                filter_exclude_intakes=["September/October 2026"],
                filter_exclude_statuses=["Case Closed"],
                filter_exclude_duplicates=True,
                filter_date_column="Last Updated",
                filter_date_from="01-10-2026",
                filter_date_to="31-12-2026",
                headless=True,
                env_file=env_path,
            )
            cfg.save()
            loaded = AppConfig.load(env_path=env_path)
            self.assertEqual(loaded.portal_username, "user@example.com")
            self.assertEqual(loaded.portal_password, "p@ss#word$123")
            self.assertEqual(loaded.google_sheet_id, "TEST_SHEET_ID")
            self.assertEqual(loaded.google_worksheet_name, "Applications")
            self.assertEqual(loaded.sync_mode, "smart_top")
            self.assertEqual(loaded.upsert_key_column, "CAMS ID")
            self.assertEqual(loaded.filter_exclude_intakes, ["September/October 2026"])
            self.assertEqual(loaded.filter_exclude_statuses, ["Case Closed"])
            self.assertTrue(loaded.filter_exclude_duplicates)
            self.assertEqual(loaded.filter_date_column, "Last Updated")
            self.assertEqual(loaded.filter_date_from, "01-10-2026")
            self.assertEqual(loaded.filter_date_to, "31-12-2026")
            self.assertTrue(loaded.headless)

    def test_bundled_service_account_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            bundle_dir = Path(tmp) / "bundle"
            sa_dir = bundle_dir / "credentials"
            sa_dir.mkdir(parents=True)
            bundled_sa = sa_dir / "service_account.json"
            bundled_sa.write_text('{"client_email": "bot@example.com"}', encoding="utf-8")

            missing_env = Path(tmp) / "nonexistent.env"
            app_dir = Path(tmp) / "appdata"
            app_dir.mkdir()
            with (
                patch("src.config.get_base_dir", return_value=app_dir),
                patch("src.config.get_bundle_dir", return_value=bundle_dir),
            ):
                cfg = AppConfig.load(env_path=missing_env)
                self.assertEqual(cfg.service_account_file, bundled_sa)
                self.assertTrue(bool(cfg.google_sheet_id))


class TestExcelParser(unittest.TestCase):
    def test_parse_xlsx_normalizes_types(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = Path(tmp) / "sample.xlsx"
            df = pd.DataFrame(
                {
                    "ID": [101, 102],
                    "Student Name": ["Alice", None],
                    "Created At": [datetime(2026, 12, 5, 0, 0, 0), datetime(2026, 12, 5, 14, 30, 0)],
                    "Score": [95.0, 88.5],
                }
            )
            df.to_excel(xlsx_path, index=False)

            table = parse_excel_file(xlsx_path)
            self.assertEqual(table.headers, ["ID", "Student Name", "Created At", "Score"])
            self.assertEqual(
                table.rows,
                [
                    [101, "Alice", "2026-12-05", 95],
                    [102, "", "2026-12-05 14:30:00", 88.5],
                ],
            )


class TestSheetsUpdater(unittest.TestCase):
    def _mock_client(self, existing_rows: list[list[object]]) -> MagicMock:
        mock_client = MagicMock()
        mock_client.get_metadata.return_value = {
            "properties": {"title": "Test Sheet"},
            "sheets": [
                {
                    "properties": {
                        "sheetId": 0,
                        "title": "Sheet1",
                        "gridProperties": {"rowCount": 100, "columnCount": 26},
                    }
                }
            ],
        }
        mock_client.get_values.return_value = existing_rows
        return mock_client

    def test_smart_bottom_skips_unchanged_updates_modified_and_appends_new(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sa_path = Path(tmp) / "sa.json"
            sa_path.write_text(
                '{"client_email": "bot@example.iam.gserviceaccount.com", "private_key": "dummy"}',
                encoding="utf-8",
            )
            table = ParsedTable(
                headers=["CAMS ID", "Name", "Status"],
                rows=[
                    [1, "Alice", "Offer Issued"],   # unchanged vs existing ["1", "Alice", "Offer Issued"]
                    [2, "Bob", "Case Closed"],      # modified vs existing ["2", "Bob", "Pending"]
                    [3, "Cara", "Enquiry"],         # new row
                ],
                source_file=Path("dummy.xlsx"),
                sheet_name="Applications",
            )
            existing = [
                ["CAMS ID", "Name", "Status"],
                ["1", "Alice", "Offer Issued"],
                ["2", "Bob", "Pending"],
            ]
            mock_client = self._mock_client(existing)
            cfg = AppConfig(
                service_account_file=sa_path,
                google_sheet_id="SHEET123",
                google_worksheet_name="Sheet1",
                sync_mode="smart_bottom",
                upsert_key_column="CAMS ID",
            )

            with patch("src.sheets_updater._authorize_client", return_value=mock_client):
                summary = update_google_sheet(cfg, table)
                self.assertEqual(summary.rows_unchanged, 1)
                self.assertEqual(summary.rows_updated, 1)
                self.assertEqual(summary.rows_appended, 1)
                mock_client.batch_update_values.assert_called_once_with(
                    "SHEET123",
                    [{"range": "'Sheet1'!A3:C3", "values": [[2, "Bob", "Case Closed"]]}],
                )
                mock_client.append_values.assert_called_once_with(
                    "SHEET123",
                    "Sheet1",
                    [[3, "Cara", "Enquiry"]],
                )

    def test_smart_top_inserts_new_rows_below_header(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sa_path = Path(tmp) / "sa.json"
            sa_path.write_text(
                '{"client_email": "bot@example.iam.gserviceaccount.com", "private_key": "dummy"}',
                encoding="utf-8",
            )
            table = ParsedTable(
                headers=["CAMS ID", "Name", "Status"],
                rows=[
                    [1, "Alice", "Offer Issued"],
                    [3, "Cara", "Enquiry"],
                    [4, "Dan", "Enquiry"],
                ],
                source_file=Path("dummy.xlsx"),
                sheet_name="Applications",
            )
            existing = [
                ["CAMS ID", "Name", "Status"],
                ["1", "Alice", "Offer Issued"],
            ]
            mock_client = self._mock_client(existing)
            cfg = AppConfig(
                service_account_file=sa_path,
                google_sheet_id="SHEET123",
                google_worksheet_name="Sheet1",
                sync_mode="smart_top",
                upsert_key_column="CAMS ID",
            )

            with patch("src.sheets_updater._authorize_client", return_value=mock_client):
                summary = update_google_sheet(cfg, table)
                self.assertEqual(summary.rows_unchanged, 1)
                self.assertEqual(summary.rows_updated, 0)
                self.assertEqual(summary.rows_appended, 2)
                mock_client.insert_rows.assert_called_once_with("SHEET123", 0, start_index=1, count=2)
                mock_client.update_values.assert_called_once_with(
                    "SHEET123",
                    "'Sheet1'!A2",
                    [[3, "Cara", "Enquiry"], [4, "Dan", "Enquiry"]],
                )


class TestFilters(unittest.TestCase):
    def test_fixed_intake_status_duplicate_and_date_range_filters(self) -> None:
        table = ParsedTable(
            headers=["CAMS ID", "Intake", "Primary Status", "Secondary Status", "Last Updated"],
            rows=[
                [1, "September/October 2026", "Offer Issued", "Conditional Offer", "18-10-2026"],
                [2, "January/February 2027", "Case Closed", "Any Other Reason", "18-10-2026"],
                [3, "January/February 2027", "Offer Issued", "Duplicate Entry", "18-10-2026"],
                [4, "January/February 2027", "Offer Issued", "Conditional Offer", "01-09-2026"],
                [5, "August 2027", "Offer Issued", "Conditional Offer", "25-10-2026"],
                [6, "May 2027", "Offer Issued", "Conditional Offer", "26-10-2026"],
            ],
            source_file=Path("dummy.xlsx"),
            sheet_name="Applications",
        )
        opts = extract_available_options(table.headers, table.rows)
        self.assertEqual(
            opts["intakes"],
            ["September/October 2026", "January/February 2027", "August 2027", "May 2027"],
        )
        self.assertEqual(opts["statuses"], ["Offer Issued", "Case Closed"])

        settings = FilterSettings(
            excluded_intakes=["September/October 2026"],
            excluded_statuses=["Case Closed"],
            exclude_duplicates=True,
            date_column="Last Updated",
            date_from="01-10-2026",
            date_to="31-10-2026",
        )
        result = apply_filters(table, settings)
        self.assertEqual(result.total_rows, 6)
        self.assertEqual(result.excluded_by_intake, 1)
        self.assertEqual(result.excluded_by_status, 1)
        self.assertEqual(result.excluded_by_duplicate, 1)
        self.assertEqual(result.excluded_by_date, 1)
        self.assertEqual(result.kept_rows, 2)
        self.assertEqual([r[0] for r in result.table.rows], [5, 6])


if __name__ == "__main__":
    unittest.main()
