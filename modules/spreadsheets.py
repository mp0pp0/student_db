"""Cell-level helpers shared by the custom test import and the Forms report."""

from __future__ import annotations

import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from openpyxl import load_workbook

# Takes the required heading names and the sheet headings, returns {name: column index}.
Mapper = Callable[[list[str], list[str]], dict[str, int]]

MASTER_HEADINGS = ["Forename", "Surname", "school_id", "classname"]


def school_id_text(cell) -> str:
    """Return a cell as a school ID, keeping zero padding from its number format."""
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, (int, float)) and float(value).is_integer():
        padding = re.fullmatch(r"0+", cell.number_format or "")
        return str(int(value)).zfill(len(padding.group(0)) if padding else 0)
    return str(value).strip()


def read_sheet(path: Path) -> tuple[list[str], list[tuple]]:
    """Return the headings and non-blank rows (as cells) of the active sheet."""
    workbook = load_workbook(path, data_only=True)
    try:
        rows = list(workbook.active.iter_rows())
    finally:
        workbook.close()
    if not rows:
        return [], []
    headings = ["" if cell.value is None else str(cell.value).strip() for cell in rows[0]]
    return headings, [row for row in rows[1:] if any(cell.value is not None for cell in row)]


def read_master(path: Path, mapper: Mapper) -> list[dict[str, str]]:
    headings, rows = read_sheet(path)
    mapping = mapper(MASTER_HEADINGS, headings)
    return [
        {
            name: school_id_text(row[mapping[name]])
            if name == "school_id"
            else str(row[mapping[name]].value or "").strip()
            for name in MASTER_HEADINGS
        }
        for row in rows
    ]


def name_words(value: Any) -> Counter[str]:
    """Words of a name, ignoring order, case and a trailing '(...)' suffix."""
    text = re.sub(r"\s*\([^)]*\)\s*$", "", str(value or "").strip())
    return Counter(re.findall(r"\w+", text.casefold()))


def record_words(record: dict[str, Any]) -> Counter[str]:
    return name_words(f"{record['Forename']} {record['Surname']}")


def class_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(value or "").casefold())


def display_value(value: Any) -> str | None:
    if value is None:
        return None
    return value.isoformat(sep=" ") if isinstance(value, datetime) else str(value)
