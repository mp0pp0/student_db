#!/usr/bin/env python3
"""Delete all imported markbook data while keeping the database structure.

Usage:
    python clear_markbook_db.py markbook.db

WARNING: Running this script permanently deletes every row from
`markbook_rows`. The table, columns, indexes, and schema information remain.
"""

from __future__ import annotations

import argparse
import sqlite3
from pathlib import Path


REQUIRED_TABLE = "markbook_rows"


def clear_database_data(database_path: Path) -> int:
    """Delete all markbook rows and reset the autoincrement counter."""
    if not database_path.is_file():
        raise FileNotFoundError(f"Database not found: {database_path}")

    connection = sqlite3.connect(database_path)

    try:
        connection.execute("PRAGMA foreign_keys = ON")

        integrity = connection.execute("PRAGMA quick_check").fetchone()
        if not integrity or integrity[0] != "ok":
            raise RuntimeError(f"SQLite integrity check failed: {integrity!r}")

        table_exists = connection.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?",
            (REQUIRED_TABLE,),
        ).fetchone()

        if table_exists is None:
            raise RuntimeError(
                f"Required table {REQUIRED_TABLE!r} does not exist. "
                "No data was deleted."
            )

        row_count = connection.execute(
            "SELECT COUNT(*) FROM markbook_rows"
        ).fetchone()[0]

        connection.execute("BEGIN IMMEDIATE")
        connection.execute("DELETE FROM markbook_rows")

        # Reset the AUTOINCREMENT counter when sqlite_sequence exists.
        sequence_table_exists = connection.execute(
            "SELECT 1 FROM sqlite_master "
            "WHERE type = 'table' AND name = 'sqlite_sequence'"
        ).fetchone()
        if sequence_table_exists is not None:
            connection.execute(
                "DELETE FROM sqlite_sequence WHERE name = ?",
                (REQUIRED_TABLE,),
            )

        remaining_rows = connection.execute(
            "SELECT COUNT(*) FROM markbook_rows"
        ).fetchone()[0]
        if remaining_rows != 0:
            raise RuntimeError(
                f"Data check failed: {remaining_rows} rows remain."
            )

        connection.commit()
        return row_count

    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Delete all rows from markbook_rows while keeping the database "
            "tables and structure."
        )
    )
    parser.add_argument(
        "database",
        type=Path,
        help="Path of the SQLite database to clear, for example markbook.db",
    )
    args = parser.parse_args()

    deleted_rows = clear_database_data(args.database)
    print(f"Deleted {deleted_rows} rows from markbook_rows.")
    print(f"Database structure retained: {args.database}")


if __name__ == "__main__":
    main()
