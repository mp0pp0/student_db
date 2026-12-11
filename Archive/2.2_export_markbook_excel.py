#!/usr/bin/env python3
"""Export one 7D-style Excel table worksheet per class from markbook.db.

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
    "id", "school_id", "classname", "record_date", "source_workbook",
    "source_sheet", "source_row", "row_data_json", "image_data",
    "image_mime_type", "image_filename", "image_sha256", "imported_at",
}

# Exact column order from sheet 7D in test.xlsm.
CLASS_COLUMNS = [
    "PK", "Custom", "Custom+", "Highlight", "SEAT", "fullname", "Photo",
    "SchoolID", "Surname", "Forename", "Form", "Form Tutor Initials",
    "House", "Head of House Initials", "Academic Scholar", "Music Scholar",
    "Medical Condition (Treatment)", "SEND Star", "SEND Register Note",
    "Column1", "SEND Category", "Access Arrangement", "Reasonable Adjustments",
    "Individual Needs Profile Flag", "EAL", "EAL Strategy (if required)",
    "Reading Accuracy", "Reading Speed", "Spelling", "Vocabulary", "Maths",
    "Non-Verbal", "Skills", "Proof Reading", "PSA", "Overall",
    "[TITLE OF HOMEWORK]",
]
PHOTO_COLUMN = CLASS_COLUMNS.index("Photo")
INVALID_SHEET_CHARS = re.compile(r"[\\/*?:\[\]]")
INVALID_TABLE_CHARS = re.compile(r"[^A-Za-z0-9_]")


def validate_database(connection: sqlite3.Connection) -> None:
    result = connection.execute("PRAGMA quick_check").fetchone()
    if not result or result[0] != "ok":
        raise RuntimeError(f"SQLite integrity check failed: {result!r}")
    if connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='markbook_rows'"
    ).fetchone() is None:
        raise RuntimeError("The database does not contain markbook_rows.")
    actual = {r[1] for r in connection.execute("PRAGMA table_info(markbook_rows)")}
    missing = sorted(REQUIRED_DATABASE_COLUMNS - actual)
    if missing:
        raise RuntimeError("The database is missing: " + ", ".join(missing))


def load_rows(connection: sqlite3.Connection) -> list[dict[str, Any]]:
    connection.row_factory = sqlite3.Row
    rows = connection.execute("""
        SELECT id, school_id, classname, source_row, row_data_json,
               image_data, image_filename
        FROM markbook_rows
        ORDER BY classname, source_row, school_id, id
    """).fetchall()
    records = [dict(row) for row in rows]
    for record in records:
        try:
            data = json.loads(record["row_data_json"])
        except (TypeError, json.JSONDecodeError) as exc:
            raise RuntimeError(f"Invalid JSON in database row {record['id']}.") from exc
        if not isinstance(data, dict):
            raise RuntimeError(f"JSON in database row {record['id']} is not an object.")
        record["decoded_row_data"] = data
    return records


def excel_value(value: Any) -> Any:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def normalise_image(image_data: bytes) -> io.BytesIO:
    source = io.BytesIO(image_data)
    output = io.BytesIO()
    with PILImage.open(source) as image:
        image.seek(0)
        if image.mode not in ("RGB", "RGBA"):
            image = image.convert("RGBA")
        image.save(output, format="PNG")
    output.seek(0)
    return output


def unique_sheet_name(classname: str, used: set[str]) -> str:
    base = INVALID_SHEET_CHARS.sub("_", classname).strip("'")[:31] or "Class"
    name, number = base, 2
    while name.casefold() in used:
        suffix = f"_{number}"
        name = base[:31 - len(suffix)] + suffix
        number += 1
    used.add(name.casefold())
    return name


def unique_table_name(classname: str, used: set[str]) -> str:
    base = INVALID_TABLE_CHARS.sub("_", classname).strip("_") or "Class"
    base = "Table_" + base
    name, number = base, 2
    while name.casefold() in used:
        name = f"{base}_{number}"
        number += 1
    used.add(name.casefold())
    return name


def table_columns(table_name: str) -> list[dict[str, str]]:
    """Return 7D headers and the three calculated-column formulas."""
    formulas = {
        "PK": (
            f'=SUBSTITUTE({table_name}[[#This Row],[Surname]] & " " & '
            f'{table_name}[[#This Row],[Forename]], " ", "_")'
        ),
        "Custom": (
            f'={table_name}[[#This Row],[Forename]] & " " & '
            f'LEFT({table_name}[[#This Row],[Surname]],1) & " : " & '
            f'{table_name}[[#This Row],[SEAT]] & " + " & '
            f'{table_name}[[#This Row],[Custom+]]'
        ),
        "fullname": (
            f'={table_name}[[#This Row],[Surname]] & " " & '
            f'{table_name}[[#This Row],[Forename]]'
        ),
    }
    return [
        {"header": heading, **({"formula": formulas[heading]} if heading in formulas else {})}
        for heading in CLASS_COLUMNS
    ]


def column_width(heading: str) -> float:
    if heading == "Photo": return 14
    if heading in {"PK", "SEAT", "SchoolID"}: return 14
    if heading in {"Custom", "Custom+", "Highlight"}: return 12
    if heading in {"fullname", "Surname", "Forename", "Form"}: return 18
    if heading in {
        "Medical Condition (Treatment)", "SEND Register Note", "SEND Category",
        "Access Arrangement", "Reasonable Adjustments",
        "Individual Needs Profile Flag", "EAL Strategy (if required)",
    }: return 28
    return 18


def export_database(database_path: Path, output_path: Path) -> tuple[int, int, int]:
    connection = sqlite3.connect(database_path)
    try:
        validate_database(connection)
        records = load_rows(connection)
    finally:
        connection.close()

    by_class: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        classname = str(record["classname"]).strip()
        if not classname:
            raise RuntimeError(f"Database row {record['id']} has an empty classname.")
        by_class[classname].append(record)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(output_path))
    cell_format = workbook.add_format({"valign": "top", "text_wrap": True})
    centre_format = workbook.add_format({"align": "center", "valign": "vcenter"})
    used_sheets: set[str] = set()
    used_tables: set[str] = set()
    image_count = 0

    try:
        for classname, class_records in by_class.items():
            sheet_name = unique_sheet_name(classname, used_sheets)
            table_name = unique_table_name(classname, used_tables)
            worksheet = workbook.add_worksheet(sheet_name)
            worksheet.hide_gridlines(2)
            worksheet.freeze_panes(1, 0)
            worksheet.set_row(0, 24)

            for row_index, record in enumerate(class_records, start=1):
                row_data = record["decoded_row_data"]
                for col_index, heading in enumerate(CLASS_COLUMNS):
                    # These columns are calculated by the Excel table formulas.
                    if heading in {"PK", "Custom", "fullname", "Photo"}:
                        continue
                    value = row_data.get(heading)
                    if heading == "SchoolID" and value in (None, ""):
                        value = record["school_id"]
                    worksheet.write(row_index, col_index, excel_value(value), cell_format)

                image_data = record["image_data"]
                if image_data:
                    stream = normalise_image(image_data)
                    original = record["image_filename"] or f"image_{record['id']}"
                    filename = str(Path(original).with_suffix(".png"))
                    worksheet.embed_image(
                        row_index, PHOTO_COLUMN, filename,
                        {"image_data": stream, "description": filename},
                    )
                    image_count += 1
                else:
                    worksheet.write_blank(row_index, PHOTO_COLUMN, None, centre_format)
                worksheet.set_row(row_index, 60)

            worksheet.add_table(
                0, 0, max(len(class_records), 1), len(CLASS_COLUMNS) - 1,
                {
                    "name": table_name,
                    "style": "Table Style Medium 2",
                    "columns": table_columns(table_name),
                },
            )
            for col_index, heading in enumerate(CLASS_COLUMNS):
                worksheet.set_column(col_index, col_index, column_width(heading))

        if not by_class:
            worksheet = workbook.add_worksheet("No Classes")
            worksheet.write(0, 0, "The database contains no markbook rows.")
    finally:
        workbook.close()

    return len(records), image_count, len(by_class)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Export one 7D-style Excel table worksheet per class."
    )
    parser.add_argument("database", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if not args.database.is_file():
        parser.error(f"Database not found: {args.database}")
    if args.output.suffix.lower() != ".xlsx":
        parser.error("The output filename must end with .xlsx")
    if not hasattr(xlsxwriter.worksheet.Worksheet, "embed_image"):
        parser.error("XlsxWriter is too old. Run: python -m pip install --upgrade XlsxWriter")
    rows, images, classes = export_database(args.database, args.output)
    print(
        f"Exported {rows} rows and {images} in-cell images across "
        f"{classes} class sheets to {args.output}"
    )


if __name__ == "__main__":
    main()
