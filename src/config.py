"""Configuration management for local-only Crizac -> Google Sheets sync."""

from __future__ import annotations

import os
import re
import stat
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from dotenv import dotenv_values, set_key

DEFAULT_PORTAL_URL = "https://www.crizac.com/authentication/login"
DEFAULT_SHEET_ID = "1PVm1MGdbMbGKJH9EY9FotVW53J-9UhXEbO0pVJKzwcw"
DEFAULT_KEY_COLUMN = "CAMS ID"
VALID_SYNC_MODES = ("smart_bottom", "smart_top")
_SHEET_URL_RE = re.compile(r"/spreadsheets/d/([a-zA-Z0-9-_]+)")


def get_bundle_dir() -> Path:
    """Return the read-only bundle directory (PyInstaller _MEIPASS or repo root)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent.parent


def get_base_dir() -> Path:
    """Return the writable base directory for config, credentials, and downloads."""
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        if (exe_dir / ".env").exists():
            return exe_dir
        app_dir = Path.home() / ".crizac_sheet_sync"
        app_dir.mkdir(parents=True, exist_ok=True)
        try:
            os.chmod(app_dir, stat.S_IRWXU)
        except OSError:
            pass
        return app_dir
    return Path(__file__).resolve().parent.parent


def extract_sheet_id(raw_value: str) -> str:
    """Accept either a raw Google Sheet ID or a full Google Sheets URL."""
    value = raw_value.strip()
    if not value:
        return ""
    match = _SHEET_URL_RE.search(value)
    if match:
        return match.group(1)
    return value


def _parse_bool(value: Optional[str], default: bool = False) -> bool:
    if value is None or value == "":
        return default
    return value.strip().lower() in ("1", "true", "yes", "on")


def _parse_int(value: Optional[str], default: int) -> int:
    if value is None or value.strip() == "":
        return default
    try:
        parsed = int(value.strip())
        return parsed if parsed > 0 else default
    except ValueError:
        return default


def _parse_csv_list(value: Optional[str]) -> list[str]:
    if not value or not value.strip():
        return []
    return [item.strip() for item in value.split(",") if item.strip()]


def _resolve_path(raw_path: str, base_dir: Path) -> Path:
    expanded = Path(raw_path.strip()).expanduser() if raw_path.strip() else Path()
    if not raw_path.strip():
        return base_dir
    return expanded if expanded.is_absolute() else (base_dir / expanded)


@dataclass
class AppConfig:
    """Runtime settings loaded strictly from local environment / .env."""

    portal_url: str = DEFAULT_PORTAL_URL
    portal_username: str = ""
    portal_password: str = ""
    username_selector: str = ""
    password_selector: str = ""
    submit_selector: str = ""
    export_page_url: str = ""
    export_button_selector: str = ""
    headless: bool = False
    login_timeout_sec: int = 120
    download_timeout_sec: int = 90
    download_dir: Path = Path("downloads")
    excel_sheet_name: str = ""
    service_account_file: Path = Path("credentials/service_account.json")
    google_sheet_id: str = DEFAULT_SHEET_ID
    google_worksheet_name: str = "Sheet1"
    sync_mode: str = "smart_bottom"
    upsert_key_column: str = DEFAULT_KEY_COLUMN
    filter_exclude_intakes: list[str] = field(default_factory=list)
    filter_exclude_statuses: list[str] = field(default_factory=list)
    filter_exclude_duplicates: bool = False
    filter_date_column: str = ""
    filter_date_from: str = ""
    filter_date_to: str = ""
    env_file: Path = Path(".env")

    @classmethod
    def load(cls, env_path: Optional[Path] = None) -> "AppConfig":
        """Load configuration from local .env without leaking secrets into logs."""
        base_dir = get_base_dir()
        target_env = env_path if env_path is not None else (base_dir / ".env")
        values = dotenv_values(target_env) if target_env.exists() else {}

        def get(key: str, default: str = "") -> str:
            env_val = os.environ.get(key)
            if env_val is not None:
                return env_val
            val = values.get(key)
            return val if val is not None else default

        sync_mode = get("SYNC_MODE", "smart_bottom").strip().lower()
        if sync_mode not in VALID_SYNC_MODES:
            sync_mode = "smart_bottom"

        raw_download = get("DOWNLOAD_DIR", "downloads") or "downloads"
        raw_sa = get("GOOGLE_SERVICE_ACCOUNT_FILE", "credentials/service_account.json") or "credentials/service_account.json"
        sa_path = _resolve_path(raw_sa, base_dir)
        if not sa_path.exists():
            bundled_sa = get_bundle_dir() / "credentials" / "service_account.json"
            if bundled_sa.exists():
                sa_path = bundled_sa

        return cls(
            portal_url=get("PORTAL_URL", DEFAULT_PORTAL_URL).strip() or DEFAULT_PORTAL_URL,
            portal_username=get("PORTAL_USERNAME", "").strip(),
            portal_password=get("PORTAL_PASSWORD", ""),
            username_selector=get("USERNAME_SELECTOR", "").strip(),
            password_selector=get("PASSWORD_SELECTOR", "").strip(),
            submit_selector=get("SUBMIT_SELECTOR", "").strip(),
            export_page_url=get("EXPORT_PAGE_URL", "").strip(),
            export_button_selector=get("EXPORT_BUTTON_SELECTOR", "").strip(),
            headless=_parse_bool(get("HEADLESS", "false"), default=False),
            login_timeout_sec=_parse_int(get("LOGIN_TIMEOUT_SEC", "120"), default=120),
            download_timeout_sec=_parse_int(get("DOWNLOAD_TIMEOUT_SEC", "90"), default=90),
            download_dir=_resolve_path(raw_download, base_dir),
            excel_sheet_name=get("EXCEL_SHEET_NAME", "").strip(),
            service_account_file=sa_path,
            google_sheet_id=extract_sheet_id(get("GOOGLE_SHEET_ID", DEFAULT_SHEET_ID)) or DEFAULT_SHEET_ID,
            google_worksheet_name=get("GOOGLE_WORKSHEET_NAME", "Sheet1").strip() or "Sheet1",
            sync_mode=sync_mode,
            upsert_key_column=get("UPSERT_KEY_COLUMN", DEFAULT_KEY_COLUMN).strip() or DEFAULT_KEY_COLUMN,
            filter_exclude_intakes=_parse_csv_list(get("FILTER_EXCLUDE_INTAKES", "")),
            filter_exclude_statuses=_parse_csv_list(get("FILTER_EXCLUDE_STATUSES", "")),
            filter_exclude_duplicates=_parse_bool(get("FILTER_EXCLUDE_DUPLICATES", "false"), default=False),
            filter_date_column=get("FILTER_DATE_COLUMN", "").strip(),
            filter_date_from=get("FILTER_DATE_FROM", "").strip(),
            filter_date_to=get("FILTER_DATE_TO", "").strip(),
            env_file=target_env,
        )

    def save(self, env_path: Optional[Path] = None) -> Path:
        """Persist configuration locally with restrictive file permissions (0600)."""
        target = env_path if env_path is not None else self.env_file
        target.parent.mkdir(parents=True, exist_ok=True)
        if not target.exists():
            target.touch()
        try:
            os.chmod(target, stat.S_IRUSR | stat.S_IWUSR)
        except OSError:
            pass

        fields = {
            "PORTAL_URL": self.portal_url.strip() or DEFAULT_PORTAL_URL,
            "PORTAL_USERNAME": self.portal_username.strip(),
            "PORTAL_PASSWORD": self.portal_password,
            "USERNAME_SELECTOR": self.username_selector.strip(),
            "PASSWORD_SELECTOR": self.password_selector.strip(),
            "SUBMIT_SELECTOR": self.submit_selector.strip(),
            "EXPORT_PAGE_URL": self.export_page_url.strip(),
            "EXPORT_BUTTON_SELECTOR": self.export_button_selector.strip(),
            "HEADLESS": "true" if self.headless else "false",
            "LOGIN_TIMEOUT_SEC": str(self.login_timeout_sec),
            "DOWNLOAD_TIMEOUT_SEC": str(self.download_timeout_sec),
            "DOWNLOAD_DIR": str(self.download_dir),
            "EXCEL_SHEET_NAME": self.excel_sheet_name.strip(),
            "GOOGLE_SERVICE_ACCOUNT_FILE": str(self.service_account_file),
            "GOOGLE_SHEET_ID": extract_sheet_id(self.google_sheet_id),
            "GOOGLE_WORKSHEET_NAME": self.google_worksheet_name.strip() or "Sheet1",
            "SYNC_MODE": self.sync_mode if self.sync_mode in VALID_SYNC_MODES else "smart_bottom",
            "UPSERT_KEY_COLUMN": self.upsert_key_column.strip() or DEFAULT_KEY_COLUMN,
            "FILTER_EXCLUDE_INTAKES": ", ".join(self.filter_exclude_intakes),
            "FILTER_EXCLUDE_STATUSES": ", ".join(self.filter_exclude_statuses),
            "FILTER_EXCLUDE_DUPLICATES": "true" if self.filter_exclude_duplicates else "false",
            "FILTER_DATE_COLUMN": self.filter_date_column.strip(),
            "FILTER_DATE_FROM": self.filter_date_from.strip(),
            "FILTER_DATE_TO": self.filter_date_to.strip(),
        }
        for key, value in fields.items():
            set_key(str(target), key, value, quote_mode="auto")

        try:
            os.chmod(target, stat.S_IRUSR | stat.S_IWUSR)
        except OSError:
            pass
        self.env_file = target
        return target

    def validate_portal(self) -> list[str]:
        """Return validation errors for portal download settings."""
        errors: list[str] = []
        if not self.portal_url.startswith(("http://", "https://")):
            errors.append("PORTAL_URL must start with http:// or https://")
        if not self.portal_username:
            errors.append("PORTAL_USERNAME is required.")
        if not self.portal_password:
            errors.append("PORTAL_PASSWORD is required.")
        return errors

    def validate_sheets(self) -> list[str]:
        """Return validation errors for Google Sheets update settings."""
        errors: list[str] = []
        if not self.service_account_file.exists() or not self.service_account_file.is_file():
            errors.append(f"Service account JSON not found at: {self.service_account_file}")
        if not self.google_sheet_id:
            errors.append("GOOGLE_SHEET_ID (or full Google Sheet URL) is required.")
        if not self.upsert_key_column.strip():
            errors.append("UPSERT_KEY_COLUMN (e.g. CAMS ID) is required for incremental sync.")
        return errors
