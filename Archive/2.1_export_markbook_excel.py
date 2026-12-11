#!/usr/bin/env python3
"""Export the master markbook database to one Excel worksheet per class.

Each worksheet:
- is named from the database `classname` value;
- uses the same column order as sheet 7D in the supplied template workbook;
- contains an Excel ListObject table using Table Style Medium 2;
- stores photographs using Excel's native Place in Cell representation.

Requires XlsxWriter 3.2+ and an Excel version that supports Place in Cell.

Usage:
    python 2_export_markbook_excel.py markbook.db exported_markbook.xlsx
"""

from __future__ import annotations

import argparse
import io
import json
import re
import sqlite3
from collections import defaultdict
from pathlib import Path
from typing import Any

import xlsxwriter
from PIL import Image as PILImage


REQUIRED_DATABASE_COLUMNS = {
    "id",
    "school_id",
    "classname",
    "record_date",
    "source_workbook",
    "source_sheet",
    "source_row",
    "row_data_json",
    "image_data",
    "image_mime_type",
    "image_filename",
    "image_sha256",
    "imported_at",
}

# Exact column order used by sheet 7D in the supplied test.xlsm workbook.
CLASS_COLUMNS = [
    "PK",
    "Custom",
    "Custom+",
    "Highlight",
    "SEAT",
    "fullname",
    "Photo",
    "SchoolID",
    "Surname",
    "Forename",
    "Form",
    "Form Tutor Initials",
    "House",
    "Head of House Initials",
    "Academic Scholar",
    "Music Scholar",
    "Medical Condition (Treatment)",
    "SEND Star",
    "SEND Register Note",
    "Column1",
    "SEND Category",
    "Access Arrangement",
    "Reasonable Adjustments",
    "Individual Needs Profile Flag",
    "EAL",
    "EAL Strategy (if required)",
    "Reading Accuracy",
    "Reading Speed",
    "Spelling",
    "Vocabulary",
    "Maths",
    "Non-Verbal",
    "Skills",
    "Proof Reading",
    "PSA",
    "Overall",
    "[TITLE OF HOMEWORK]",
]

PHOTO_COLUMN = CLASS_COLUMNS.index("Photo")
INVALID_SHEET_CHARACTERS = re.compile(r"[\\/*?:\[\]]")
INVALID_TABLE_CHARACTERS = re.compile(r"[^A-Za-z0-9_]")
CELL_REFERENCE = re.compile(r"^[A-Za-z]{1,3}[0-9]+$")


def validate_database(connection: sqlite3.Connection) -> None:
    result = connection.execute("PRAGMA quick_check").fetchone()
    if not result or result[0] != "ok":
        raise RuntimeError(f"SQLite integrity check failed: {result!r}")

    table = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='markbook_rows'"
    ).fetchone()
    if table is None:
        raise RuntimeError("The database does not contain markbook_rows.")

    actual = {
        row[1]
        for row in connection.execute("PRAGMA table_info(markbook_rows)")
    }
    missing = sorted(REQUIRED_DATABASE_COLUMNS - actual)
    if missing:
        raise RuntimeError("The database is missing: " + ", ".join(missing))


def load_rows(connection: sqlite3.Connection) -> list[dict[str, Any]]:
    connection.row_factory = sqlite3.Row
    rows = connection.execute(
        """
        SELECT id, school_id, classname, source_row, row_data_json,
               image_data, image_filename
        FROM markbook_rows
        ORDER BY classname, source_row, school_id, id
        """
    ).fetchall()
    return [dict(row) for row in rows]


def decode_rows(records: list[dict[str, Any]]) -> None:
    for record in records:
        try:
            data = json.loads(record["row_data_json"])
        except (TypeError, json.JSONDecodeError) as exc:
            raise RuntimeError(
                f"Invalid JSON in database row {record['id']}."
            ) from exc

        if not isinstance(data, dict):
            raise RuntimeError(
                f"JSON in database row {record['id']} is not an object."
            )

        record["decoded_row_data"] = data


def excel_value(value: Any) -> Any:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def normalise_image(image_data: bytes) -> io.BytesIO:
    """Convert a stored image to PNG for reliable in-cell embedding."""
    source = io.BytesIO(image_data)
    output = io.BytesIO()
    with PILImage.open(source) as image:
        image.seek(0)
        if image.mode not in ("RGB", "RGBA"):
            image = image.convert("RGBA")
        image.save(output, format="PNG")
    output.seek(0)
    return output


def unique_sheet_name(classname: str, used_names: set[str]) -> str:
    """Create a valid, unique Excel worksheet name from classname."""
    name = INVALID_SHEET_CHARACTERS.sub("_", classname).strip("'")
    name = name[:31] or "Class"

    candidate = name
    suffix = 2
    while candidate.casefold() in used_names:
        suffix_text = f"_{suffix}"
        candidate = name[: 31 - len(suffix_text)] + suffix_text
        suffix += 1

    used_names.add(candidate.casefold())
    return candidate


def unique_table_name(classname: str, used_names: set[str]) -> str:
    """Create a valid, workbook-unique Excel ListObject name."""
    base = INVALID_TABLE_CHARACTERS.sub("_", classname).strip("_")
    if not base:
        base = "Class"
    if base[0].isdigit() or CELL_REFERENCE.fullmatch(base):
        base = "Class_" + base
    base = "Table_" + base

    candidate = base
    suffix = 2
    while candidate.casefold() in used_names:
        candidate = f"{base}_{suffix}"
        suffix += 1

    used_names.add(candidate.casefold())
    return candidate


def column_width(heading: str) -> float:
    """Return widths matching the general proportions of sheet 7D."""
    if heading == "Photo":
        return 14
    if heading in {"PK", "SEAT", "SchoolID"}:
        return 14
    if heading in {"Custom", "Custom+", "Highlight"}:
        return 12
    if heading in {"fullname", "Surname", "Forename", "Form"}:
        return 18
    if heading in {
        "Medical Condition (Treatment)",
        "SEND Register Note",
        "SEND Category",
        "Access Arrangement",
        "Reasonable Adjustments",
        "Individual Needs Profile Flag",
        "EAL Strategy (if required)",
    }:
        return 28
    return 18


def export_database(database_path: Path, output_path: Path) -> tuple[int, int, int]:
    connection = sqlite3.connect(database_path)
    try:
        validate_database(connection)
        records = load_rows(connection)
    finally:
        connection.close()

    decode_rows(records)

    records_by_class: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        classname = str(record["classname"]).strip()
        if not classname:
            raise RuntimeError(
                f"Database row {record['id']} has an empty classname."
            )
        records_by_class[classname].append(record)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(output_path))

    cell_format = workbook.add_format(
        {"valign": "top", "text_wrap": True}
    )
    centre_format = workbook.add_format(
        {"align": "center", "valign": "vcenter"}
    )

    used_sheet_names: set[str] = set()
    used_table_names: set[str] = set()
    images_exported = 0

    try:
        for classname, class_records in records_by_class.items():
            sheet_name = unique_sheet_name(classname, used_sheet_names)
            table_name = unique_table_name(classname, used_table_names)
            worksheet = workbook.add_worksheet(sheet_name)

            worksheet.hide_gridlines(2)
            worksheet.freeze_panes(1, 0)
            worksheet.set_row(0, 24)

            for row_index, record in enumerate(class_records, start=1):
                row_data = record["decoded_row_data"]

                for column_index, heading in enumerate(CLASS_COLUMNS):
                    if heading == "Photo":
                        continue

                    value = row_data.get(heading)
                    if heading == "SchoolID" and value in (None, ""):
                        value = record["school_id"]

                    worksheet.write(
                        row_index,
                        column_index,
                        excel_value(value),
                        cell_format,
                    )

                image_data = record["image_data"]
                if image_data:
                    image_stream = normalise_image(image_data)
                    original_name = (
                        record["image_filename"] or f"image_{record['id']}"
                    )
                    filename = str(Path(original_name).with_suffix(".png"))
                    worksheet.embed_image(
                        row_index,
                        PHOTO_COLUMN,
                        filename,
                        {
                            "image_data": image_stream,
                            "description": filename,
                        },
                    )
                    images_exported += 1
                else:
                    worksheet.write_blank(
                        row_index,
                        PHOTO_COLUMN,
                        None,
                        centre_format,
                    )

                worksheet.set_row(row_index, 60)

            # XlsxWriter requires at least one data row in an Excel table.
            table_last_row = max(len(class_records), 1)
            worksheet.add_table(
                0,
                0,
                table_last_row,
                len(CLASS_COLUMNS) - 1,
                {
                    "name": table_name,
                    "style": "Table Style Medium 2",
                    "columns": [
                        {"header": heading} for heading in CLASS_COLUMNS
                    ],
                },
            )

            for column_index, heading in enumerate(CLASS_COLUMNS):
                worksheet.set_column(
                    column_index,
                    column_index,
                    column_width(heading),
                )

        if not records_by_class:
            worksheet = workbook.add_worksheet("No Classes")
            worksheet.write(0, 0, "The database contains no markbook rows.")
    finally:
        workbook.close()

    return len(records), images_exported, len(records_by_class)


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Export the master markbook database to one 7D-style Excel "
            "table worksheet per class."
        )
    )
    parser.add_argument("database", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()

    if not args.database.is_file():
        parser.error(f"Database not found: {args.database}")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("The output filename must end with .xlsx")
    if not hasattr(xlsxwriter.worksheet.Worksheet, "embed_image"):
        parser.error(
            "XlsxWriter is too old. Run: "
            "python -m pip install --upgrade XlsxWriter"
        )

    rows, images, classes = export_database(args.database, args.output)
    print(
        f"Exported {rows} rows and {images} in-cell images "
        f"across {classes} class sheets to {args.output}"
    )


if __name__ == "__main__":
    main()
