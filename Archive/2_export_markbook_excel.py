#!/usr/bin/env python3
"""Export all markbook rows to one Excel sheet with native in-cell images.

Requires XlsxWriter 3.2+ and an Excel version that supports Place in Cell.

Usage:
    python export_markbook_excel.py markbook.db exported_markbook.xlsx
"""
from __future__ import annotations

import argparse
import io
import json
import sqlite3
from pathlib import Path
from typing import Any

import xlsxwriter
from PIL import Image as PILImage

REQUIRED_DATABASE_COLUMNS = {
    "id", "school_id", "classname", "record_date", "source_workbook",
    "source_sheet", "source_row", "row_data_json", "image_data",
    "image_mime_type", "image_filename", "image_sha256", "imported_at",
}

METADATA_COLUMNS = [
    ("DatabaseID", "id"),
    ("ClassName", "classname"),
    ("RecordDate", "record_date"),
    ("SourceWorkbook", "source_workbook"),
    ("SourceSheet", "source_sheet"),
    ("SourceRow", "source_row"),
    ("ImageFilename", "image_filename"),
    ("ImageMimeType", "image_mime_type"),
    ("ImageSHA256", "image_sha256"),
    ("ImportedAt", "imported_at"),
]


def validate_database(connection: sqlite3.Connection) -> None:
    result = connection.execute("PRAGMA quick_check").fetchone()
    if not result or result[0] != "ok":
        raise RuntimeError(f"SQLite integrity check failed: {result!r}")

    table = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='markbook_rows'"
    ).fetchone()
    if table is None:
        raise RuntimeError("The database does not contain markbook_rows.")

    actual = {r[1] for r in connection.execute("PRAGMA table_info(markbook_rows)")}
    missing = sorted(REQUIRED_DATABASE_COLUMNS - actual)
    if missing:
        raise RuntimeError("The database is missing: " + ", ".join(missing))


def load_rows(connection: sqlite3.Connection) -> list[dict[str, Any]]:
    connection.row_factory = sqlite3.Row
    rows = connection.execute("""
        SELECT id, school_id, classname, record_date, source_workbook,
               source_sheet, source_row, row_data_json, image_data,
               image_mime_type, image_filename, image_sha256, imported_at
        FROM markbook_rows
        ORDER BY classname, source_row, school_id, id
    """).fetchall()
    return [dict(row) for row in rows]


def decode_rows(records: list[dict[str, Any]]) -> list[str]:
    columns: list[str] = []
    seen: set[str] = set()
    for record in records:
        try:
            data = json.loads(record["row_data_json"])
        except (TypeError, json.JSONDecodeError) as exc:
            raise RuntimeError(f"Invalid JSON in database row {record['id']}.") from exc
        if not isinstance(data, dict):
            raise RuntimeError(f"JSON in database row {record['id']} is not an object.")
        record["decoded_row_data"] = data
        for name in data:
            if name not in seen:
                seen.add(name)
                columns.append(name)
    return columns


def excel_value(value: Any) -> Any:
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)



def normalise_image(image_data: bytes) -> io.BytesIO:
    """Convert a stored image to a standard PNG for reliable embedding."""
    source = io.BytesIO(image_data)
    output = io.BytesIO()
    with PILImage.open(source) as image:
        image.seek(0)
        if image.mode not in ("RGB", "RGBA"):
            image = image.convert("RGBA")
        image.save(output, format="PNG")
    output.seek(0)
    return output


def export_database(database_path: Path, output_path: Path) -> tuple[int, int]:
    connection = sqlite3.connect(database_path)
    try:
        validate_database(connection)
        records = load_rows(connection)
    finally:
        connection.close()

    data_columns = decode_rows(records)
    source_columns = [name for name in data_columns if name != "Photo"]
    headers = [label for label, _ in METADATA_COLUMNS] + ["Photo"] + source_columns
    photo_col = len(METADATA_COLUMNS)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(str(output_path))
    worksheet = workbook.add_worksheet("All Rows")

    header_format = workbook.add_format({
        "bold": True, "font_color": "white", "bg_color": "#1F4E78",
        "align": "center", "valign": "vcenter"
    })
    cell_format = workbook.add_format({"valign": "top", "text_wrap": True})
    centre_format = workbook.add_format({"align": "center", "valign": "vcenter"})

    worksheet.hide_gridlines(2)
    worksheet.freeze_panes(1, 0)
    worksheet.set_row(0, 24)
    for col, heading in enumerate(headers):
        worksheet.write(0, col, heading, header_format)

    images_exported = 0
    for row_index, record in enumerate(records, start=1):
        col = 0
        for _, db_column in METADATA_COLUMNS:
            worksheet.write(row_index, col, excel_value(record[db_column]), cell_format)
            col += 1

        image_data = record["image_data"]
        if image_data:
            image_stream = normalise_image(image_data)
            original_name = record["image_filename"] or f"image_{record['id']}"
            filename = str(Path(original_name).with_suffix(".png"))
            # embed_image is Excel's native Place in Cell representation.
            worksheet.embed_image(
                row_index,
                photo_col,
                filename,
                {"image_data": image_stream, "description": filename},
            )
            images_exported += 1
        else:
            worksheet.write_blank(row_index, photo_col, None, centre_format)

        col = photo_col + 1
        row_data = record["decoded_row_data"]
        for source_column in source_columns:
            worksheet.write(
                row_index, col, excel_value(row_data.get(source_column)), cell_format
            )
            col += 1
        worksheet.set_row(row_index, 60)

    last_row = max(len(records), 1)
    worksheet.autofilter(0, 0, last_row, len(headers) - 1)

    for col, heading in enumerate(headers):
        if heading == "Photo":
            width = 14
        elif heading in {"DatabaseID", "SourceRow"}:
            width = 11
        elif heading in {"SchoolID", "RecordDate", "ClassName"}:
            width = 16
        elif heading == "ImageSHA256":
            width = 24
        elif heading in {
            "SourceWorkbook", "SourceSheet", "ImageFilename",
            "ImageMimeType", "ImportedAt"
        }:
            width = 22
        else:
            width = 18
        worksheet.set_column(col, col, width)

    workbook.close()
    return len(records), images_exported


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Export markbook rows with native Excel in-cell images."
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

    rows, images = export_database(args.database, args.output)
    print(f"Exported {rows} rows and {images} in-cell images to {args.output}")


if __name__ == "__main__":
    main()
