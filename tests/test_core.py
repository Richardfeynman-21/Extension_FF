"""Unit tests for config, Excel parsing, and Google Sheets sync logic."""

from __future__ import annotations

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd

from src.config import AppConfig, extract_sheet_id
from src.excel_parser import ParsedTable, parse_excel_file
from src.filters import FilterCondition, FilterRule, apply_filters, load_filter_rules, save_filter_rules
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
                sync_mode="upsert",
                upsert_key_column="ID",
                headless=True,
                env_file=env_path,
            )
            cfg.save()
            loaded = AppConfig.load(env_path=env_path)
            self.assertEqual(loaded.portal_username, "user@example.com")
            self.assertEqual(loaded.portal_password, "p@ss#word$123")
            self.assertEqual(loaded.google_sheet_id, "TEST_SHEET_ID")
            self.assertEqual(loaded.google_worksheet_name, "Applications")
            self.assertEqual(loaded.sync_mode, "upsert")
            self.assertEqual(loaded.upsert_key_column, "ID")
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
    def test_replace_and_upsert_modes(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sa_path = Path(tmp) / "sa.json"
            sa_path.write_text(
                '{"client_email": "bot@example.iam.gserviceaccount.com", "private_key": "dummy"}',
                encoding="utf-8",
            )

            csv_path = Path(tmp) / "data.csv"
            csv_path.write_text("ID,Name,Status\n1,Alice,Approved\n2,Bob,Pending\n", encoding="utf-8")
            table = parse_excel_file(csv_path)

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
            mock_client.get_values.return_value = [
                ["ID", "Name", "Status"],
                ["1", "Alice", "New"],
            ]

            cfg = AppConfig(
                service_account_file=sa_path,
                google_sheet_id="SHEET123",
                google_worksheet_name="Sheet1",
                sync_mode="replace",
            )

            with patch("src.sheets_updater._authorize_client", return_value=mock_client):
                summary = update_google_sheet(cfg, table)
                self.assertEqual(summary.rows_written, 2)
                mock_client.clear_worksheet.assert_called_once_with("SHEET123", "Sheet1")
                mock_client.update_values.assert_called_once()

                cfg.sync_mode = "upsert"
                cfg.upsert_key_column = "ID"
                summary_upsert = update_google_sheet(cfg, table)
                self.assertEqual(summary_upsert.rows_updated, 1)
                self.assertEqual(summary_upsert.rows_appended, 1)
                mock_client.batch_update_values.assert_called_once()
                mock_client.append_values.assert_called_once()


class TestFilters(unittest.TestCase):
    def test_exclude_completed_in_september_and_date_month(self) -> None:
        table = ParsedTable(
            headers=["CAMS ID", "Intake", "Primary Status", "Last Updated"],
            rows=[
                [1, "September/October 2026", "Case Closed", "18-09-2026"],
                [2, "September/October 2026", "Offer Issued", "18-10-2026"],
                [3, "January/February 2027", "Case Closed", "05-12-2026"],
                [4, "January/February 2027", "Offer Issued", "02-09-2026"],
            ],
            source_file=Path("dummy.xlsx"),
            sheet_name="Applications",
        )
        rules = [
            FilterRule(
                name="Ignore completed in September intake",
                action="exclude",
                enabled=True,
                conditions=[
                    FilterCondition("Intake", "contains", "September"),
                    FilterCondition("Primary Status", "in_list", "Case Closed, Full and Final Payment Done"),
                ],
            ),
            FilterRule(
                name="Ignore Last Updated in September",
                action="exclude",
                enabled=True,
                conditions=[FilterCondition("Last Updated", "month_is", "September")],
            ),
        ]
        result = apply_filters(table, rules)
        self.assertEqual(result.total_rows, 4)
        self.assertEqual(result.excluded_rows, 2)
        self.assertEqual(result.kept_rows, 2)
        self.assertEqual([r[0] for r in result.table.rows], [2, 3])

        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "filters.json"
            save_filter_rules(p, rules)
            reloaded = load_filter_rules(p)
            self.assertEqual(len(reloaded), 2)
            self.assertEqual(reloaded[0].conditions[1].operator, "in_list")


if __name__ == "__main__":
    unittest.main()
