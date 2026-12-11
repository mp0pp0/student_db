#!/usr/bin/env python3
"""Import an Excel markbook into SQLite, including row images.

Each worksheet is treated as a class. The worksheet name is stored as
`classname` for every imported row. A teacher name can be supplied using
`--teacher-name` and is stored against every imported row.

The header row is detected by finding a cell whose value is exactly
"SchoolID". All values from that header row are stored in `row_data_json`.
Images are matched to records using the image's starting anchor row.

Usage:
    python import_markbook.py ExportedMarkbook_20250930.xlsx markbook.db \
        --teacher-name "Teacher Name"

Optional date:
    python import_markbook.py workbook.xlsx markbook.db \
        --teacher-name "Teacher Name" --date 2026-10-01
"""

from __future__ import annotations

import argparse
import hashlib
import json
import mimetypes
import sqlite3
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


SCHEMA_VERSION = 1

SCHEMA = """
CREATE TABLE IF NOT EXISTS schema_info (
    schema_version INTEGER NOT NULL
);

CREATE TABLE IF NOT EXISTS markbook_rows (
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

CREATE INDEX IF NOT EXISTS idx_markbook_school_id
    ON markbook_rows(school_id);

CREATE INDEX IF NOT EXISTS idx_markbook_classname
    ON markbook_rows(classname);

CREATE INDEX IF NOT EXISTS idx_markbook_record_date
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


def initialise_database(connection: sqlite3.Connection) -> None:
    """Create a new database schema. Do not alter an existing schema."""
    connection.executescript(SCHEMA)
    connection.execute(
        "INSERT INTO schema_info (schema_version) VALUES (?)",
        (SCHEMA_VERSION,),
    )
    connection.commit()


def validate_database_structure(connection: sqlite3.Connection) -> None:
    """Stop before import if the SQLite structure differs from this script."""
    errors: list[str] = []

    integrity = connection.execute("PRAGMA quick_check").fetchone()
    if not integrity or integrity[0] != "ok":
        errors.append(f"SQLite integrity check failed: {integrity}")

    tables = {
        row[0]
        for row in connection.execute(
            "SELECT name FROM sqlite_master WHERE type='table'"
        )
    }

    if "schema_info" not in tables:
        errors.append("Missing table: schema_info")
    else:
        version_rows = connection.execute(
            "SELECT schema_version FROM schema_info"
        ).fetchall()
        if version_rows != [(SCHEMA_VERSION,)]:
            errors.append(
                f"schema_info must contain exactly version {SCHEMA_VERSION}; "
                f"found {version_rows!r}"
            )

    actual_columns = {}
    if "markbook_rows" not in tables:
        errors.append("Missing table: markbook_rows")
    else:
        for row in connection.execute("PRAGMA table_info(markbook_rows)"):
            actual_columns[row[1]] = (row[2].upper(), row[3], row[5])

        if set(actual_columns) != set(EXPECTED_COLUMNS):
            missing = sorted(set(EXPECTED_COLUMNS) - set(actual_columns))
            extra = sorted(set(actual_columns) - set(EXPECTED_COLUMNS))
            if missing:
                errors.append(
                    f"markbook_rows is missing columns: {', '.join(missing)}"
                )
            if extra:
                errors.append(
                    f"markbook_rows has unexpected columns: {', '.join(extra)}"
                )

        for column, expected in EXPECTED_COLUMNS.items():
            actual = actual_columns.get(column)
            if actual is not None and actual != expected:
                errors.append(
                    f"Column {column!r} should be {expected!r}, found {actual!r}"
                )

        actual_indexes = {}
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
            actual = actual_indexes.get(index_name)
            if actual is None:
                errors.append(f"Missing index: {index_name}")
            elif actual != (expected_columns, False):
                errors.append(
                    f"Index {index_name!r} should use {expected_columns!r}; "
                    f"found {actual!r}"
                )

        required_unique_columns = (
            "source_workbook", "source_sheet", "source_row", "record_date"
        )
        if not any(
            columns == required_unique_columns and is_unique
            for columns, is_unique in actual_indexes.values()
        ):
            errors.append(
                "Missing required unique constraint on "
                "(source_workbook, source_sheet, source_row, record_date)"
            )

    if errors:
        details = "\n - ".join(errors)
        raise RuntimeError(
            "Database pre-run check failed. No rows were imported.\n - " + details
        )


def prepare_database(connection: sqlite3.Connection) -> None:
    """Create an empty database, or validate an existing one before use."""
    user_tables = {
        row[0]
        for row in connection.execute(
            "SELECT name FROM sqlite_master "
            "WHERE type='table' AND name NOT LIKE 'sqlite_%'"
        )
    }
    if not user_tables:
        initialise_database(connection)
    validate_database_structure(connection)


def json_safe(value: Any) -> Any:
    """Convert Excel values into JSON-safe values without inventing data."""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, bytes):
        return value.hex()
    return value


def clean_header(value: Any, column_number: int, used: set[str]) -> str:
    """Return a stable, unique JSON key for a header cell."""
    if value is None or str(value).strip() == "":
        name = f"column_{column_number}"
    else:
        name = str(value).strip()

    original = name
    suffix = 2
    while name in used:
        name = f"{original}_{suffix}"
        suffix += 1
    used.add(name)
    return name


def find_header_row_and_columns(worksheet) -> tuple[int, list[str]]:
    """Find the header row by locating the exact SchoolID column name."""
    for row_number in range(1, worksheet.max_row + 1):
        values = [
            worksheet.cell(row=row_number, column=column).value
            for column in range(1, worksheet.max_column + 1)
        ]
        if any(value == "SchoolID" for value in values):
            used: set[str] = set()
            headers = [
                clean_header(value, column, used)
                for column, value in enumerate(values, start=1)
            ]
            return row_number, headers

    raise ValueError(
        f"Sheet {worksheet.title!r} has no header row containing 'SchoolID'."
    )


def image_extension(image) -> str:
    """Determine a sensible extension for an openpyxl image."""
    image_format = getattr(image, "format", None)
    if image_format:
        image_format = str(image_format).lower().replace("jpeg", "jpg")
        return f".{image_format}"

    path = getattr(image, "path", "") or ""
    suffix = Path(path).suffix.lower()
    return suffix if suffix else ".bin"


def images_by_starting_row(worksheet) -> dict[int, list[dict[str, Any]]]:
    """Group worksheet images by their one-based starting anchor row."""
    result: dict[int, list[dict[str, Any]]] = {}

    for image_number, image in enumerate(getattr(worksheet, "_images", []), start=1):
        anchor = image.anchor
        try:
            start_row = anchor._from.row + 1
        except AttributeError as exc:
            raise ValueError(
                f"Cannot determine the anchor row for image {image_number} "
                f"on sheet {worksheet.title!r}."
            ) from exc

        raw_data = image._data()
        extension = image_extension(image)
        mime_type = (
            mimetypes.guess_type(f"image{extension}")[0]
            or "application/octet-stream"
        )

        result.setdefault(start_row, []).append(
            {
                "data": raw_data,
                "extension": extension,
                "mime_type": mime_type,
                "sha256": hashlib.sha256(raw_data).hexdigest(),
            }
        )

    return result


def import_workbook(
    workbook_path: Path,
    database_path: Path,
    record_date: str,
    teachers_name: str | None,
) -> None:
    workbook = load_workbook(workbook_path, data_only=False, read_only=False)
    connection = sqlite3.connect(database_path)
    connection.execute("PRAGMA foreign_keys = ON")

    prepare_database(connection)

    imported_at = datetime.now().astimezone().isoformat(timespec="seconds")
    total_rows = 0
    total_images = 0

    try:
        for worksheet in workbook.worksheets:
            header_row, headers = find_header_row_and_columns(worksheet)
            school_id_column = headers.index("SchoolID") + 1
            row_images = images_by_starting_row(worksheet)

            for row_number in range(header_row + 1, worksheet.max_row + 1):
                school_id_value = worksheet.cell(
                    row=row_number, column=school_id_column
                ).value

                if school_id_value is None or str(school_id_value).strip() == "":
                    continue

                school_id = str(school_id_value).strip()
                values = [
                    json_safe(worksheet.cell(row=row_number, column=column).value)
                    for column in range(1, worksheet.max_column + 1)
                ]
                row_data = dict(zip(headers, values))
                row_data_json = json.dumps(
                    row_data, ensure_ascii=False, separators=(",", ":")
                )

                images = row_images.get(row_number, [])
                if len(images) > 1:
                    raise ValueError(
                        f"Sheet {worksheet.title!r}, row {row_number} has "
                        f"{len(images)} images. Expected no more than one."
                    )

                image = images[0] if images else None
                image_filename = None
                if image:
                    safe_school_id = "".join(
                        character if character.isalnum() or character in "-_" else "_"
                        for character in school_id
                    )
                    image_filename = (
                        f"{worksheet.title}_{safe_school_id}{image['extension']}"
                    )
                    total_images += 1

                connection.execute(
                    """
                    INSERT INTO markbook_rows (
                        school_id, classname, teachers_name, record_date,
                        source_workbook, source_sheet, source_row,
                        row_data_json, image_data, image_mime_type,
                        image_filename, image_sha256, imported_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(source_workbook, source_sheet, source_row, record_date)
                    DO UPDATE SET
                        school_id = excluded.school_id,
                        classname = excluded.classname,
                        teachers_name = excluded.teachers_name,
                        row_data_json = excluded.row_data_json,
                        image_data = excluded.image_data,
                        image_mime_type = excluded.image_mime_type,
                        image_filename = excluded.image_filename,
                        image_sha256 = excluded.image_sha256,
                        imported_at = excluded.imported_at
                    """,
                    (
                        school_id,
                        worksheet.title,
                        teachers_name,
                        record_date,
                        workbook_path.name,
                        worksheet.title,
                        row_number,
                        row_data_json,
                        image["data"] if image else None,
                        image["mime_type"] if image else None,
                        image_filename,
                        image["sha256"] if image else None,
                        imported_at,
                    ),
                )
                total_rows += 1

        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()
        workbook.close()

    print(f"Imported {total_rows} rows and {total_images} images into {database_path}")
    print(f"Teacher name: {teachers_name if teachers_name else '(not supplied)'}")


def valid_iso_date(value: str) -> str:
    try:
        return date.fromisoformat(value).isoformat()
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            "Date must use YYYY-MM-DD format, for example 2026-10-01."
        ) from exc


def non_empty_teacher_name(value: str) -> str:
    """Reject a teacher-name option containing only whitespace."""
    cleaned = value.strip()
    if not cleaned:
        raise argparse.ArgumentTypeError("Teacher name cannot be empty.")
    return cleaned


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Import Excel markbook rows and images into SQLite."
    )
    parser.add_argument("workbook", type=Path, help="Input .xlsx workbook")
    parser.add_argument("database", type=Path, help="Output SQLite database")
    parser.add_argument(
        "--teacher-name",
        dest="teachers_name",
        type=non_empty_teacher_name,
        default=None,
        help="Teacher name stored against every imported row.",
    )
    parser.add_argument(
        "--date",
        dest="record_date",
        type=valid_iso_date,
        default=date.today().isoformat(),
        help="Date attached to every imported row (YYYY-MM-DD). Defaults to today.",
    )
    parser.add_argument(
        "--init-only",
        action="store_true",
        help="Create and check the database, but do not import workbook rows.",
    )
    args = parser.parse_args()

    if not args.workbook.is_file():
        parser.error(f"Workbook not found: {args.workbook}")

    args.database.parent.mkdir(parents=True, exist_ok=True)

    if args.init_only:
        connection = sqlite3.connect(args.database)
        try:
            prepare_database(connection)
        finally:
            connection.close()
        print(f"Database created and structure checked: {args.database}")
        return

    import_workbook(
        args.workbook,
        args.database,
        args.record_date,
        args.teachers_name,
    )


if __name__ == "__main__":
    main()
