"""Ancillary data: chosen columns of the student table (markbook_rows), shown beside a student's photo.

A column is either one of the table's own or a heading from the imported
workbook, which are kept together in row_data_json.
"""

from __future__ import annotations

import json
import re
import sqlite3
from typing import Any

# the table's own columns worth showing; not the photo, hashes or raw JSON
TABLE_COLUMNS = [
    "school_id", "classname", "teachers_name", "record_date", "status", "source_workbook", "source_sheet",
    "source_row", "image_filename", "imported_at", "first_seen_at", "last_updated_at",
]


def _text(value: Any) -> str:
    if value is None:
        return ""
    return f"{value:g}" if isinstance(value, float) else str(value).strip()


def _rows(connection: sqlite3.Connection, where: str = "", values: tuple = ()) -> list[dict[str, Any]]:
    return [
        {**dict(zip(TABLE_COLUMNS, row)), **json.loads(row[-1])}
        for row in connection.execute(
            f"SELECT {', '.join(TABLE_COLUMNS)}, row_data_json FROM markbook_rows WHERE status != 'DELETE' {where} ORDER BY id",
            values,
        )
    ]


def student_count(connection: sqlite3.Connection) -> int:
    """How many distinct students the student table holds (deleted rows left out)."""
    return connection.execute("SELECT COUNT(DISTINCT school_id) FROM markbook_rows WHERE status != 'DELETE'").fetchone()[0]


def columns(connection: sqlite3.Connection) -> list[dict[str, Any]]:
    """Every column as {name, students}: workbook headings first, with how many students have a value.

    Empty columns that had no heading in the workbook (column_1 ...) are left out.
    """
    students: dict[str, set[str]] = {}
    for row in _rows(connection):
        for name, value in row.items():
            found = students.setdefault(name, set())
            if _text(value):
                found.add(str(row["school_id"]))
    names = [n for n in students if n not in TABLE_COLUMNS] + [n for n in TABLE_COLUMNS if n in students]
    return [
        {"name": name, "students": len(students[name])}
        for name in names if students[name] or not re.fullmatch(r"column_\d+", name)
    ]


def student_values(connection: sqlite3.Connection, school_id: str, teacher: str, wanted: list[str]) -> list[dict[str, Any]]:
    """The wanted columns as {name, values}, collated over the student's classes with this teacher.

    A value that is the same in every class is listed once.
    """
    rows = _rows(connection, "AND school_id=? AND UPPER(TRIM(teachers_name))=?", (school_id, teacher.strip().upper()))
    return [
        {"name": name, "values": list(dict.fromkeys(text for row in rows if (text := _text(row.get(name)))))}
        for name in wanted
    ]


def in_order(chosen: list[str], current: list[str], available: list[str]) -> list[str]:
    """chosen, keeping the order already saved and adding new ones after it."""
    return [n for n in current if n in chosen] + [n for n in available if n in chosen and n not in current]
