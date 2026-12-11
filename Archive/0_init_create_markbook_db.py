#!/usr/bin/env python3
"""Create and initialise the SQLite database used by import_markbook.py.

Usage:
    python create_markbook_db.py markbook.db

WARNING: Running this script removes the existing markbook database tables
and all data stored in them, then recreates the required structure.
"""

from __future__ import annotations

import argparse
import sqlite3
from pathlib import Path


SCHEMA_VERSION = 1

SCHEMA = """
BEGIN IMMEDIATE;

DROP TABLE IF EXISTS markbook_rows;
DROP TABLE IF EXISTS schema_info;

CREATE TABLE schema_info (
    schema_version INTEGER NOT NULL
);

CREATE TABLE markbook_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    school_id TEXT NOT NULL,
    classname TEXT NOT NULL,
    teachers_name TEXT,
    record_date TEXT NOT NULL,
    source_workbook TEXT NOT NULL,
    source_sheet TEXT NOT NULL,
    source_row INTEGER NOT NULL,
    row_data_json TEXT NOT NULL,
    image_data BLOB,
    image_mime_type TEXT,
    image_filename TEXT,
    image_sha256 TEXT,
    imported_at TEXT NOT NULL,
    UNIQUE(source_workbook, source_sheet, source_row, record_date)
);

CREATE INDEX idx_markbook_school_id
    ON markbook_rows(school_id);

CREATE INDEX idx_markbook_classname
    ON markbook_rows(classname);

CREATE INDEX idx_markbook_record_date
    ON markbook_rows(record_date);
"""

EXPECTED_COLUMNS = {
    "id": ("INTEGER", 0, 1),
    "school_id": ("TEXT", 1, 0),
    "classname": ("TEXT", 1, 0),
    "teachers_name": ("TEXT", 0, 0),
    "record_date": ("TEXT", 1, 0),
    "source_workbook": ("TEXT", 1, 0),
    "source_sheet": ("TEXT", 1, 0),
    "source_row": ("INTEGER", 1, 0),
    "row_data_json": ("TEXT", 1, 0),
    "image_data": ("BLOB", 0, 0),
    "image_mime_type": ("TEXT", 0, 0),
    "image_filename": ("TEXT", 0, 0),
    "image_sha256": ("TEXT", 0, 0),
    "imported_at": ("TEXT", 1, 0),
}

EXPECTED_INDEXES = {
    "idx_markbook_school_id": ("school_id",),
    "idx_markbook_classname": ("classname",),
    "idx_markbook_record_date": ("record_date",),
}


def validate_database(connection: sqlite3.Connection) -> None:
    """Check that the newly created database has the expected structure."""
    errors: list[str] = []

    integrity = connection.execute("PRAGMA quick_check").fetchone()
    if not integrity or integrity[0] != "ok":
        errors.append(f"SQLite integrity check failed: {integrity!r}")

    version_rows = connection.execute(
        "SELECT schema_version FROM schema_info"
    ).fetchall()
    if version_rows != [(SCHEMA_VERSION,)]:
        errors.append(
            f"Expected schema version {SCHEMA_VERSION}, found {version_rows!r}"
        )

    actual_columns = {
        row[1]: (row[2].upper(), row[3], row[5])
        for row in connection.execute("PRAGMA table_info(markbook_rows)")
    }
    if actual_columns != EXPECTED_COLUMNS:
        errors.append("The markbook_rows columns do not match the expected schema.")

    actual_indexes: dict[str, tuple[tuple[str, ...], bool]] = {}
    for index_row in connection.execute("PRAGMA index_list(markbook_rows)"):
        index_name = index_row[1]
        columns = tuple(
            row[2]
            for row in connection.execute(
                f'PRAGMA index_info("{index_name}")'
            )
        )
        actual_indexes[index_name] = (columns, bool(index_row[2]))

    for index_name, expected_columns in EXPECTED_INDEXES.items():
        if actual_indexes.get(index_name) != (expected_columns, False):
            errors.append(f"Index {index_name} is missing or incorrect.")

    unique_columns = (
        "source_workbook", "source_sheet", "source_row", "record_date"
    )
    if not any(
        columns == unique_columns and is_unique
        for columns, is_unique in actual_indexes.values()
    ):
        errors.append(
            "The required unique constraint for imported rows is missing."
        )

    if errors:
        raise RuntimeError("\n".join(errors))


def create_database(database_path: Path) -> None:
    """Drop existing tables, recreate the database structure, and verify it."""
    database_path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(database_path)

    try:
        connection.execute("PRAGMA foreign_keys = ON")
        connection.executescript(SCHEMA)
        connection.execute(
            "INSERT INTO schema_info (schema_version) VALUES (?)",
            (SCHEMA_VERSION,),
        )
        validate_database(connection)
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Drop and recreate the SQLite database tables for the markbook importer."
    )
    parser.add_argument(
        "database",
        type=Path,
        help="Path of the SQLite database to recreate, for example markbook.db",
    )
    args = parser.parse_args()

    create_database(args.database)
    print(f"Database tables recreated successfully: {args.database}")
    print(f"Schema version: {SCHEMA_VERSION}")


if __name__ == "__main__":
    main()

