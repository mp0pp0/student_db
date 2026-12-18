"""A student's preferred name and the phonetic spelling of their name.

Kept in their own table, keyed by StudentPK (markbook_rows.school_id), so a
student has one entry whatever classes and teachers they have, and re-importing
or clearing markbook rows does not touch it.
"""

from __future__ import annotations

import sqlite3
from datetime import UTC, datetime
from typing import Any

MAX_LENGTH = 100
# table column -> heading in the student exports
FIELDS = {"preferred_name": "Preferred Name", "phonetic_spelling": "Phonetic Spelling"}
BLANK = dict.fromkeys(FIELDS, "")


def ensure_table(connection: sqlite3.Connection) -> None:
    connection.execute(
        "CREATE TABLE IF NOT EXISTS student_names (StudentPK TEXT PRIMARY KEY, "
        "preferred_name TEXT NOT NULL DEFAULT '', phonetic_spelling TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL)"
    )


def all_names(connection: sqlite3.Connection) -> dict[str, dict[str, str]]:
    """StudentPK -> {preferred_name, phonetic_spelling}, for the students who have either."""
    ensure_table(connection)
    rows = connection.execute(f"SELECT StudentPK, {', '.join(FIELDS)} FROM student_names")
    return {row[0]: dict(zip(FIELDS, row[1:])) for row in rows}


def save(connection: sqlite3.Connection, student_pk: str, preferred_name: Any, phonetic_spelling: Any) -> dict[str, str]:
    """Replace the student's names. Both blank removes the entry."""
    values = []
    for value in (preferred_name, phonetic_spelling):
        if not isinstance(value, str) or len(value) > MAX_LENGTH:
            raise ValueError(f"Names must be text of at most {MAX_LENGTH} characters.")
        values.append(" ".join(value.split()))
    ensure_table(connection)
    with connection:
        if any(values):
            connection.execute(
                "INSERT OR REPLACE INTO student_names (StudentPK, preferred_name, phonetic_spelling, updated_at) VALUES (?, ?, ?, ?)",
                (student_pk, *values, datetime.now(UTC).isoformat(timespec="seconds")),
            )
        else:
            connection.execute("DELETE FROM student_names WHERE StudentPK=?", (student_pk,))
    return dict(zip(FIELDS, values))


def add_to_export(payload: dict[str, Any], names: dict[str, str] | None) -> dict[str, Any]:
    """The student's export columns with the two names straight after Forename."""
    columns = {heading: (names or BLANK)[field] for field, heading in FIELDS.items()}
    result: dict[str, Any] = {}
    for key, value in payload.items():
        if key not in columns:
            result[key] = value
        if key == "Forename":
            result.update(columns)
    return {**result, **columns}
