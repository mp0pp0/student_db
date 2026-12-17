"""Export the whole database to a zip: a copy of the database file and a CSV of each table."""

from __future__ import annotations

import csv
import io
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path


def _cell(value):
    if isinstance(value, bytes):
        return ""  # photos stay in the database copy
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@")):
        return "'" + value  # or a spreadsheet would run it as a formula
    return value


def export_zip(database: Path, folder: Path, prefix: str = "backup") -> Path:
    if not database.exists():
        raise FileNotFoundError(f"Database not found: {database}")
    folder.mkdir(parents=True, exist_ok=True)
    stem = f"markbook_{prefix}_{datetime.now():%Y%m%d_%H%M%S}"
    target, counter = folder / f"{stem}.zip", 1
    while target.exists():
        target, counter = folder / f"{stem}_{counter}.zip", counter + 1

    with tempfile.TemporaryDirectory() as scratch:
        copy = Path(scratch) / database.name
        source, snapshot = sqlite3.connect(database), sqlite3.connect(copy)
        try:
            source.backup(snapshot)  # consistent even if something is writing
            with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
                tables = snapshot.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"
                ).fetchall()
                for (table,) in tables:
                    cursor = snapshot.execute(f'SELECT * FROM "{table}"')
                    text = io.StringIO()
                    writer = csv.writer(text)
                    writer.writerow([column[0] for column in cursor.description])
                    writer.writerows([_cell(value) for value in row] for row in cursor)
                    archive.writestr(f"csv/{table}.csv", text.getvalue().encode("utf-8-sig"))
                snapshot.commit()
                archive.write(copy, database.name)
        except BaseException:
            target.unlink(missing_ok=True)  # never leave half a backup behind
            raise
        finally:
            source.close()
            snapshot.close()
    return target
