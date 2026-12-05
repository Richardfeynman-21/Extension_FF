"""Parse downloaded Excel/CSV exports into Google Sheets-safe tabular values."""

from __future__ import annotations

import math
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd


@dataclass
class ParsedTable:
    """Normalized table extracted from an Excel or CSV file."""

    headers: list[str]
    rows: list[list[Any]]
    source_file: Path
    sheet_name: str


def _normalize_cell(value: Any) -> Any:
    """Convert pandas/numpy/datetime cell values into JSON-serializable Sheets values."""
    if value is None:
        return ""
    if pd.isna(value):
        return ""

    # Check bool before int because bool is a subclass of int in Python.
    if isinstance(value, bool):
        return value
    if hasattr(value, "item") and callable(value.item):
        value = value.item()
        if isinstance(value, bool):
            return value

    if isinstance(value, pd.Timestamp):
        value = value.to_pydatetime()

    if isinstance(value, datetime):
        if value.hour == 0 and value.minute == 0 and value.second == 0 and value.microsecond == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H:%M:%S")

    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")

    if isinstance(value, int):
        return value

    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return ""
        if value.is_integer():
            return int(value)
        return value

    return str(value)


def parse_excel_file(file_path: Path, sheet_name: Optional[str] = None) -> ParsedTable:
    """Read an .xlsx/.xlsm/.xls/.csv file and normalize headers and rows."""
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(f"Export file not found: {file_path}")

    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        df = pd.read_csv(file_path, keep_default_na=True)
        resolved_sheet = "csv"
    elif suffix in (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"):
        target_sheet: Any = sheet_name.strip() if sheet_name and sheet_name.strip() else 0
        engine = "openpyxl" if suffix != ".xls" else None
        with pd.ExcelFile(file_path, engine=engine) as excel:
            if isinstance(target_sheet, int):
                resolved_sheet = str(excel.sheet_names[target_sheet])
            else:
                if target_sheet not in excel.sheet_names:
                    raise ValueError(
                        f"Sheet '{target_sheet}' not found in {file_path.name}. "
                        f"Available sheets: {', '.join(map(str, excel.sheet_names))}"
                    )
                resolved_sheet = target_sheet
            df = pd.read_excel(excel, sheet_name=resolved_sheet)
    else:
        raise ValueError(f"Unsupported file format '{suffix}'. Expected .xlsx, .xls, or .csv.")

    # Drop completely empty rows and unnamed trailing empty columns if any.
    df = df.dropna(how="all")
    headers = [str(col).strip() for col in df.columns.tolist()]
    rows = [[_normalize_cell(cell) for cell in row] for row in df.itertuples(index=False, name=None)]

    return ParsedTable(
        headers=headers,
        rows=rows,
        source_file=file_path,
        sheet_name=resolved_sheet,
    )
