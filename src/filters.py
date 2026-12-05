"""Configurable row-filtering rules applied before syncing Excel data to Google Sheets."""

from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .excel_parser import ParsedTable

VALID_ACTIONS = ("exclude", "include")
VALID_OPERATORS = (
    "equals",
    "not_equals",
    "contains",
    "not_contains",
    "starts_with",
    "ends_with",
    "in_list",
    "not_in_list",
    "month_is",
    "month_not_is",
    "is_empty",
    "is_not_empty",
)

_MONTH_MAP = {
    "jan": 1, "january": 1, "1": 1, "01": 1,
    "feb": 2, "february": 2, "2": 2, "02": 2,
    "mar": 3, "march": 3, "3": 3, "03": 3,
    "apr": 4, "april": 4, "4": 4, "04": 4,
    "may": 5, "5": 5, "05": 5,
    "jun": 6, "june": 6, "6": 6, "06": 6,
    "jul": 7, "july": 7, "7": 7, "07": 7,
    "aug": 8, "august": 8, "8": 8, "08": 8,
    "sep": 9, "sept": 9, "september": 9, "9": 9, "09": 9,
    "oct": 10, "october": 10, "10": 10,
    "nov": 11, "november": 11, "11": 11,
    "dec": 12, "december": 12, "12": 12,
}

_DATE_FORMATS = (
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d-%m-%Y %H:%M:%S",
    "%Y-%m-%d %H:%M:%S",
    "%d %b %Y",
    "%d %B %Y",
)

_MONTH_NAME_RE = re.compile(r"[a-zA-Z]+")


@dataclass
class FilterCondition:
    """Single column condition inside a filter rule."""

    column: str
    operator: str
    value: str = ""

    def __post_init__(self) -> None:
        self.column = self.column.strip()
        self.operator = self.operator.strip().lower()
        if self.operator not in VALID_OPERATORS:
            raise ValueError(
                f"Unsupported filter operator '{self.operator}'. "
                f"Valid operators: {', '.join(VALID_OPERATORS)}"
            )


@dataclass
class FilterRule:
    """Rule matching rows when ALL of its conditions hold (logical AND)."""

    name: str
    action: str = "exclude"
    enabled: bool = True
    conditions: list[FilterCondition] = field(default_factory=list)

    def __post_init__(self) -> None:
        self.name = self.name.strip() or "Unnamed Rule"
        self.action = self.action.strip().lower()
        if self.action not in VALID_ACTIONS:
            raise ValueError(f"Unsupported filter action '{self.action}'. Use 'exclude' or 'include'.")


@dataclass
class FilterResult:
    """Result returned after applying FilterRules to a ParsedTable."""

    table: ParsedTable
    total_rows: int
    kept_rows: int
    excluded_rows: int
    rule_hits: dict[str, int]


def _parse_target_month(raw_value: str) -> int | None:
    cleaned = raw_value.strip().lower()
    return _MONTH_MAP.get(cleaned)


def _extract_cell_month(cell_value: Any) -> int | None:
    if cell_value is None:
        return None
    if isinstance(cell_value, (datetime, date)):
        return cell_value.month
    text = str(cell_value).strip()
    if not text:
        return None
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).month
        except ValueError:
            continue
    for token in _MONTH_NAME_RE.findall(text.lower()):
        if token in _MONTH_MAP:
            return _MONTH_MAP[token]
    return None


def _split_list(raw_value: str) -> list[str]:
    return [item.strip().lower() for item in raw_value.split(",") if item.strip()]


def _matches_condition(cell_value: Any, condition: FilterCondition) -> bool:
    text = "" if cell_value is None else str(cell_value).strip()
    lower_text = text.lower()
    target = condition.value.strip()
    lower_target = target.lower()
    op = condition.operator

    if op == "is_empty":
        return text == ""
    if op == "is_not_empty":
        return text != ""
    if op == "equals":
        return lower_text == lower_target
    if op == "not_equals":
        return lower_text != lower_target
    if op == "contains":
        return lower_target in lower_text
    if op == "not_contains":
        return lower_target not in lower_text
    if op == "starts_with":
        return lower_text.startswith(lower_target)
    if op == "ends_with":
        return lower_text.endswith(lower_target)
    if op == "in_list":
        return lower_text in _split_list(target)
    if op == "not_in_list":
        return lower_text not in _split_list(target)
    if op in ("month_is", "month_not_is"):
        target_month = _parse_target_month(target)
        if target_month is None:
            raise ValueError(f"Invalid month value '{condition.value}' for '{op}'.")
        cell_month = _extract_cell_month(cell_value)
        matched = cell_month == target_month
        return matched if op == "month_is" else (cell_month is not None and not matched)

    raise ValueError(f"Unsupported filter operator: {op}")


def _matches_rule(
    row: list[Any],
    header_index: dict[str, int],
    rule: FilterRule,
) -> bool:
    if not rule.conditions:
        return False
    for cond in rule.conditions:
        col_key = cond.column.lower()
        if col_key not in header_index:
            raise KeyError(
                f"Filter rule '{rule.name}' references missing column '{cond.column}'. "
                f"Available columns: {', '.join(header_index.keys())}"
            )
        idx = header_index[col_key]
        cell = row[idx] if idx < len(row) else ""
        if not _matches_condition(cell, cond):
            return False
    return True


def apply_filters(table: ParsedTable, rules: list[FilterRule]) -> FilterResult:
    """Apply enabled include/exclude FilterRules to a ParsedTable."""
    enabled_rules = [r for r in rules if r.enabled and r.conditions]
    if not enabled_rules:
        return FilterResult(
            table=table,
            total_rows=len(table.rows),
            kept_rows=len(table.rows),
            excluded_rows=0,
            rule_hits={},
        )

    header_index = {h.strip().lower(): i for i, h in enumerate(table.headers)}
    include_rules = [r for r in enabled_rules if r.action == "include"]
    exclude_rules = [r for r in enabled_rules if r.action == "exclude"]
    rule_hits: dict[str, int] = {r.name: 0 for r in enabled_rules}

    kept_rows: list[list[Any]] = []
    for row in table.rows:
        if include_rules:
            matched_include = False
            for rule in include_rules:
                if _matches_rule(row, header_index, rule):
                    rule_hits[rule.name] += 1
                    matched_include = True
            if not matched_include:
                continue

        excluded = False
        for rule in exclude_rules:
            if _matches_rule(row, header_index, rule):
                rule_hits[rule.name] += 1
                excluded = True
        if not excluded:
            kept_rows.append(row)

    filtered_table = ParsedTable(
        headers=list(table.headers),
        rows=kept_rows,
        source_file=table.source_file,
        sheet_name=table.sheet_name,
    )
    return FilterResult(
        table=filtered_table,
        total_rows=len(table.rows),
        kept_rows=len(kept_rows),
        excluded_rows=len(table.rows) - len(kept_rows),
        rule_hits=rule_hits,
    )


def load_filter_rules(path: Path) -> list[FilterRule]:
    """Load FilterRule list from a JSON file (returns [] if file does not exist)."""
    if not path.exists():
        return []
    raw = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(raw, list):
        raise ValueError(f"Filter file {path} must contain a JSON array of rules.")

    rules: list[FilterRule] = []
    for entry in raw:
        conds = [
            FilterCondition(
                column=str(c["column"]),
                operator=str(c["operator"]),
                value=str(c.get("value", "")),
            )
            for c in entry.get("conditions", [])
        ]
        rules.append(
            FilterRule(
                name=str(entry.get("name", "Rule")),
                action=str(entry.get("action", "exclude")),
                enabled=bool(entry.get("enabled", True)),
                conditions=conds,
            )
        )
    return rules


def save_filter_rules(path: Path, rules: list[FilterRule]) -> Path:
    """Persist FilterRule list to a JSON file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    payload = [asdict(rule) for rule in rules]
    path.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
    return path
