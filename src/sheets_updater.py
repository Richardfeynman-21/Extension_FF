"""Pure-Python Google Service Account authentication and Google Sheets v4 sync."""

from __future__ import annotations

import base64
import json
import time
import urllib.parse
from dataclasses import dataclass
from typing import Any, Callable, Optional

import requests
import rsa
from pyasn1.codec.der import decoder as der_decoder

from .config import AppConfig
from .excel_parser import ParsedTable

SHEETS_SCOPE = "https://www.googleapis.com/auth/spreadsheets"
SHEETS_API_BASE = "https://sheets.googleapis.com/v4/spreadsheets"
DEFAULT_TOKEN_URI = "https://oauth2.googleapis.com/token"
CHUNK_SIZE = 4000

LogCallback = Callable[[str], None]


@dataclass
class SyncSummary:
    """Result summary returned after updating a Google Sheet."""

    spreadsheet_title: str
    worksheet_title: str
    sync_mode: str
    rows_written: int
    rows_updated: int
    rows_appended: int


def _noop_log(_: str) -> None:
    return


def _b64url(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _load_rsa_private_key(pem_text: str) -> rsa.PrivateKey:
    """Load a Google Service Account PEM key (PKCS#8 or PKCS#1) in pure Python."""
    normalized = pem_text.strip()
    if "BEGIN RSA PRIVATE KEY" in normalized:
        return rsa.PrivateKey.load_pkcs1(normalized.encode("utf-8"), format="PEM")

    lines = [
        line.strip()
        for line in normalized.splitlines()
        if line.strip() and not line.strip().startswith("-----")
    ]
    der_bytes = base64.b64decode("".join(lines))
    # PKCS#8 PrivateKeyInfo: SEQUENCE { version, algorithmIdentifier, privateKey OCTET STRING }
    pkcs8_seq, _ = der_decoder.decode(der_bytes)
    pkcs1_der = bytes(pkcs8_seq[2])
    return rsa.PrivateKey.load_pkcs1(pkcs1_der, format="DER")


def _read_service_account_json(config: AppConfig) -> dict[str, Any]:
    errors = config.validate_sheets()
    if errors:
        raise ValueError("Invalid Google Sheets configuration:\n- " + "\n- ".join(errors))
    data = json.loads(config.service_account_file.read_text(encoding="utf-8"))
    for req_key in ("client_email", "private_key"):
        if not str(data.get(req_key, "")).strip():
            raise ValueError(f"Service account JSON is missing required field '{req_key}'.")
    return data


def _read_service_account_email(config: AppConfig) -> str:
    try:
        data = json.loads(config.service_account_file.read_text(encoding="utf-8"))
        return str(data.get("client_email", "")).strip()
    except Exception:
        return ""


def _mint_access_token(sa_data: dict[str, Any], timeout_sec: int = 30) -> str:
    """Exchange a self-signed RS256 JWT for a Google OAuth2 access token."""
    now = int(time.time())
    token_uri = str(sa_data.get("token_uri", "")).strip() or DEFAULT_TOKEN_URI
    header = {"alg": "RS256", "typ": "JWT"}
    if sa_data.get("private_key_id"):
        header["kid"] = str(sa_data["private_key_id"])

    payload = {
        "iss": str(sa_data["client_email"]),
        "scope": SHEETS_SCOPE,
        "aud": token_uri,
        "iat": now,
        "exp": now + 3600,
    }

    signing_input = (
        f"{_b64url(json.dumps(header, separators=(',', ':')).encode('utf-8'))}."
        f"{_b64url(json.dumps(payload, separators=(',', ':')).encode('utf-8'))}"
    ).encode("ascii")

    priv_key = _load_rsa_private_key(str(sa_data["private_key"]))
    signature = rsa.sign(signing_input, priv_key, "SHA-256")
    assertion = f"{signing_input.decode('ascii')}.{_b64url(signature)}"

    resp = requests.post(
        token_uri,
        data={
            "grant_type": "urn:ietf:params:oauth:grant-type:jwt-bearer",
            "assertion": assertion,
        },
        timeout=timeout_sec,
    )
    if not resp.ok:
        raise RuntimeError(f"Google OAuth2 token exchange failed ({resp.status_code}): {resp.text}")
    token = resp.json().get("access_token")
    if not token:
        raise RuntimeError("Google OAuth2 response did not include an access_token.")
    return str(token)


def _quote_sheet_title(title: str) -> str:
    escaped = title.replace("'", "''")
    return f"'{escaped}'"


def _encode_range(a1_range: str) -> str:
    return urllib.parse.quote(a1_range, safe="")


class _SheetsClient:
    """Minimal pure-Python Google Sheets REST v4 client."""

    def __init__(self, access_token: str, sa_email: str = "", timeout_sec: int = 60) -> None:
        self._session = requests.Session()
        self._session.headers.update({"Authorization": f"Bearer {access_token}"})
        self._sa_email = sa_email
        self._timeout = timeout_sec

    def _request(self, method: str, url: str, **kwargs: Any) -> dict[str, Any]:
        resp = self._session.request(method, url, timeout=self._timeout, **kwargs)
        if not resp.ok:
            hint = ""
            if resp.status_code in (403, 404) and self._sa_email:
                hint = (
                    f" Make sure the Google Sheet is shared (Editor) with your "
                    f"service account email: {self._sa_email}"
                )
            raise RuntimeError(
                f"Google Sheets API error ({resp.status_code}): {resp.text}.{hint}"
            )
        return resp.json() if resp.text.strip() else {}

    def get_metadata(self, sheet_id: str) -> dict[str, Any]:
        url = f"{SHEETS_API_BASE}/{sheet_id}"
        params = {
            "fields": "properties.title,sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))"
        }
        return self._request("GET", url, params=params)

    def add_worksheet(self, sheet_id: str, title: str, rows: int, cols: int) -> dict[str, Any]:
        url = f"{SHEETS_API_BASE}/{sheet_id}:batchUpdate"
        body = {
            "requests": [
                {
                    "addSheet": {
                        "properties": {
                            "title": title,
                            "gridProperties": {"rowCount": rows, "columnCount": cols},
                        }
                    }
                }
            ]
        }
        res = self._request("POST", url, json=body)
        return res["replies"][0]["addSheet"]["properties"]

    def resize_worksheet(self, sheet_id: str, ws_id: int, rows: int, cols: int) -> None:
        url = f"{SHEETS_API_BASE}/{sheet_id}:batchUpdate"
        body = {
            "requests": [
                {
                    "updateSheetProperties": {
                        "properties": {
                            "sheetId": ws_id,
                            "gridProperties": {"rowCount": rows, "columnCount": cols},
                        },
                        "fields": "gridProperties(rowCount,columnCount)",
                    }
                }
            ]
        }
        self._request("POST", url, json=body)

    def clear_worksheet(self, sheet_id: str, title: str) -> None:
        encoded = _encode_range(_quote_sheet_title(title))
        url = f"{SHEETS_API_BASE}/{sheet_id}/values/{encoded}:clear"
        self._request("POST", url, json={})

    def get_values(self, sheet_id: str, a1_range: str) -> list[list[Any]]:
        encoded = _encode_range(a1_range)
        url = f"{SHEETS_API_BASE}/{sheet_id}/values/{encoded}"
        data = self._request("GET", url)
        return list(data.get("values", []))

    def update_values(self, sheet_id: str, a1_range: str, values: list[list[Any]]) -> None:
        encoded = _encode_range(a1_range)
        url = f"{SHEETS_API_BASE}/{sheet_id}/values/{encoded}"
        self._request(
            "PUT",
            url,
            params={"valueInputOption": "RAW"},
            json={"range": a1_range, "majorDimension": "ROWS", "values": values},
        )

    def append_values(self, sheet_id: str, title: str, values: list[list[Any]]) -> None:
        encoded = _encode_range(_quote_sheet_title(title))
        url = f"{SHEETS_API_BASE}/{sheet_id}/values/{encoded}:append"
        self._request(
            "POST",
            url,
            params={"valueInputOption": "RAW", "insertDataOption": "INSERT_ROWS"},
            json={"values": values},
        )

    def batch_update_values(self, sheet_id: str, data: list[dict[str, Any]]) -> None:
        url = f"{SHEETS_API_BASE}/{sheet_id}/values:batchUpdate"
        self._request(
            "POST",
            url,
            json={"valueInputOption": "RAW", "data": data},
        )


def _authorize_client(config: AppConfig) -> _SheetsClient:
    sa_data = _read_service_account_json(config)
    access_token = _mint_access_token(sa_data)
    return _SheetsClient(
        access_token=access_token,
        sa_email=str(sa_data.get("client_email", "")).strip(),
    )


def _col_index_to_a1(col_idx_1based: int) -> str:
    """Convert 1-based column index to A1 column letters (1->A, 27->AA)."""
    letters: list[str] = []
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _ensure_worksheet(
    client: _SheetsClient,
    sheet_id: str,
    metadata: dict[str, Any],
    title: str,
    min_rows: int,
    min_cols: int,
    log: LogCallback,
) -> dict[str, Any]:
    for sheet in metadata.get("sheets", []):
        props = sheet.get("properties", {})
        if props.get("title") == title:
            grid = props.get("gridProperties", {})
            cur_rows = int(grid.get("rowCount", 0))
            cur_cols = int(grid.get("columnCount", 0))
            if cur_rows < min_rows or cur_cols < min_cols:
                new_rows = max(cur_rows, min_rows, 100)
                new_cols = max(cur_cols, min_cols, 26)
                client.resize_worksheet(sheet_id, int(props["sheetId"]), new_rows, new_cols)
                props["gridProperties"] = {"rowCount": new_rows, "columnCount": new_cols}
            return props

    log(f"Worksheet '{title}' not found; creating it...")
    return client.add_worksheet(
        sheet_id=sheet_id,
        title=title,
        rows=max(min_rows, 100),
        cols=max(min_cols, 26),
    )


def _write_in_chunks(
    client: _SheetsClient,
    sheet_id: str,
    title: str,
    all_values: list[list[Any]],
    start_row: int = 1,
) -> None:
    """Upload values in bounded row chunks so large exports do not exceed request limits."""
    if not all_values:
        return
    quoted_title = _quote_sheet_title(title)
    for offset in range(0, len(all_values), CHUNK_SIZE):
        chunk = all_values[offset : offset + CHUNK_SIZE]
        row_num = start_row + offset
        client.update_values(sheet_id, f"{quoted_title}!A{row_num}", chunk)


def test_sheets_connection(config: AppConfig, log: LogCallback = _noop_log) -> dict[str, Any]:
    """Verify local service account credentials and access to the target Google Sheet."""
    sa_email = _read_service_account_email(config)
    log(f"Authenticating locally with service account: {sa_email or '(unknown email)'}")
    client = _authorize_client(config)
    metadata = client.get_metadata(config.google_sheet_id)
    title = str(metadata.get("properties", {}).get("title", ""))
    worksheets = [str(s["properties"]["title"]) for s in metadata.get("sheets", [])]
    log(f"Connected to '{title}'. Worksheets: {', '.join(worksheets)}")
    return {
        "service_account_email": sa_email,
        "spreadsheet_title": title,
        "worksheets": worksheets,
    }


def update_google_sheet(config: AppConfig, table: ParsedTable, log: LogCallback = _noop_log) -> SyncSummary:
    """Write parsed Excel data to the target Google Sheet using the configured sync mode."""
    if not table.headers:
        raise ValueError("The downloaded Excel file has no column headers.")

    client = _authorize_client(config)
    metadata = client.get_metadata(config.google_sheet_id)
    spreadsheet_title = str(metadata.get("properties", {}).get("title", ""))
    log(f"Opened Google Sheet: '{spreadsheet_title}'")

    needed_rows = max(len(table.rows) + 1, 1)
    needed_cols = max(len(table.headers), 1)
    ws_props = _ensure_worksheet(
        client=client,
        sheet_id=config.google_sheet_id,
        metadata=metadata,
        title=config.google_worksheet_name,
        min_rows=needed_rows,
        min_cols=needed_cols,
        log=log,
    )
    ws_title = str(ws_props["title"])
    quoted_title = _quote_sheet_title(ws_title)
    mode = config.sync_mode

    if mode == "replace":
        log(f"Replacing contents of worksheet '{ws_title}' ({len(table.rows)} data rows)...")
        client.clear_worksheet(config.google_sheet_id, ws_title)
        _write_in_chunks(client, config.google_sheet_id, ws_title, [table.headers] + table.rows, start_row=1)
        return SyncSummary(
            spreadsheet_title=spreadsheet_title,
            worksheet_title=ws_title,
            sync_mode=mode,
            rows_written=len(table.rows),
            rows_updated=0,
            rows_appended=0,
        )

    if mode == "append":
        existing_first_row = client.get_values(config.google_sheet_id, f"{quoted_title}!1:1")
        if not existing_first_row or not existing_first_row[0]:
            log(f"Worksheet '{ws_title}' is empty; writing headers and {len(table.rows)} rows...")
            _write_in_chunks(client, config.google_sheet_id, ws_title, [table.headers] + table.rows, start_row=1)
        else:
            log(f"Appending {len(table.rows)} rows to worksheet '{ws_title}'...")
            for offset in range(0, len(table.rows), CHUNK_SIZE):
                chunk = table.rows[offset : offset + CHUNK_SIZE]
                client.append_values(config.google_sheet_id, ws_title, chunk)
        return SyncSummary(
            spreadsheet_title=spreadsheet_title,
            worksheet_title=ws_title,
            sync_mode=mode,
            rows_written=len(table.rows),
            rows_updated=0,
            rows_appended=len(table.rows),
        )

    if mode == "upsert":
        key_col = config.upsert_key_column.strip()
        if key_col not in table.headers:
            raise ValueError(
                f"UPSERT_KEY_COLUMN '{key_col}' not found in Excel headers: {', '.join(table.headers)}"
            )
        src_key_idx = table.headers.index(key_col)

        existing = client.get_values(config.google_sheet_id, quoted_title)
        if not existing:
            log(f"Worksheet '{ws_title}' is empty; writing headers and {len(table.rows)} rows...")
            _write_in_chunks(client, config.google_sheet_id, ws_title, [table.headers] + table.rows, start_row=1)
            return SyncSummary(
                spreadsheet_title=spreadsheet_title,
                worksheet_title=ws_title,
                sync_mode=mode,
                rows_written=len(table.rows),
                rows_updated=0,
                rows_appended=len(table.rows),
            )

        existing_headers = [str(h).strip() for h in existing[0]]
        if key_col not in existing_headers:
            raise ValueError(
                f"UPSERT_KEY_COLUMN '{key_col}' not found in existing worksheet headers: {', '.join(existing_headers)}"
            )
        dst_key_idx = existing_headers.index(key_col)

        key_to_row_num: dict[str, int] = {}
        for idx, existing_row in enumerate(existing[1:], start=2):
            key_val = str(existing_row[dst_key_idx]).strip() if dst_key_idx < len(existing_row) else ""
            if key_val:
                key_to_row_num[key_val] = idx

        end_col_a1 = _col_index_to_a1(len(table.headers))
        batch_updates: list[dict[str, Any]] = []
        rows_to_append: list[list[Any]] = []

        for row in table.rows:
            key_val = str(row[src_key_idx]).strip() if src_key_idx < len(row) else ""
            if key_val and key_val in key_to_row_num:
                row_num = key_to_row_num[key_val]
                batch_updates.append(
                    {
                        "range": f"{quoted_title}!A{row_num}:{end_col_a1}{row_num}",
                        "values": [row],
                    }
                )
            else:
                rows_to_append.append(row)

        if batch_updates:
            log(f"Updating {len(batch_updates)} existing row(s) in '{ws_title}'...")
            for offset in range(0, len(batch_updates), 500):
                client.batch_update_values(config.google_sheet_id, batch_updates[offset : offset + 500])

        if rows_to_append:
            log(f"Appending {len(rows_to_append)} new row(s) to '{ws_title}'...")
            for offset in range(0, len(rows_to_append), CHUNK_SIZE):
                client.append_values(
                    config.google_sheet_id,
                    ws_title,
                    rows_to_append[offset : offset + CHUNK_SIZE],
                )

        return SyncSummary(
            spreadsheet_title=spreadsheet_title,
            worksheet_title=ws_title,
            sync_mode=mode,
            rows_written=len(batch_updates) + len(rows_to_append),
            rows_updated=len(batch_updates),
            rows_appended=len(rows_to_append),
        )

    raise ValueError(f"Unsupported SYNC_MODE: '{mode}'")
