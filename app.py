"""Markbook database workflow.

This app combines the original numbered scripts into a single menu-driven
SQLite workflow.
"""

from __future__ import annotations

import hashlib
import io
import json
import mimetypes
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict
from datetime import UTC, date, datetime, time
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import pandas as pd
import xlsxwriter
from xlsxwriter.image import Image as ExcelPicture
from openpyxl import load_workbook

from modules import ancillary, backup, custom_tests, db_admin, name_game, student_names, test_export, test_template
from modules.change_tracking import (
    backfill_row_hashes,
    compound_key,
    diff_rows,
    ensure_tracking_schema,
    normalize_row,
    row_hash as calculate_row_hash,
    validate_incoming_rows,
    import_spreadsheet as tracking_import_spreadsheet,
)

APP_DIR = Path(__file__).resolve().parent
CONFIG_PATH = APP_DIR / "config" / "config.json"
IMPORT_INSTRUCTIONS_PATH = APP_DIR / "config" / "import_process_instructions.json"


def load_config() -> dict[str, Any]:
    if not CONFIG_PATH.exists():
        raise FileNotFoundError(f"Configuration file not found: {CONFIG_PATH}")

    with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
        config = json.load(config_file)

    if not isinstance(config, dict):
        raise ValueError(f"Configuration must contain a JSON object: {CONFIG_PATH}")
    return config


CONFIG = load_config()
DEV = CONFIG.get("DEV", False)
if not isinstance(DEV, bool):
    raise ValueError("Configuration value 'DEV' must be a boolean")
DEBUG = CONFIG.get("DEBUG", False)
if not isinstance(DEBUG, bool):
    raise ValueError("Configuration value 'DEBUG' must be a boolean")
# Restart the web server when a source file changes. Independent of DEV, which also
# controls whether imported files are moved.
AUTO_RELOAD = CONFIG.get("AUTO_RELOAD", True)
if not isinstance(AUTO_RELOAD, bool):
    raise ValueError("Configuration value 'AUTO_RELOAD' must be a boolean")

VALID_TEACHER_NAMES = CONFIG.get("teacher_names", [])
if not isinstance(VALID_TEACHER_NAMES, list) or not all(
    isinstance(name, str) and name.strip() for name in VALID_TEACHER_NAMES
):
    raise ValueError("Configuration value 'teacher_names' must be a list of names")
if not VALID_TEACHER_NAMES:
    raise ValueError("Configuration value 'teacher_names' must contain at least one name")
# Demo data (make_demo_imports.ps1, demo_student.py) belongs to its own teacher, always available,
# so it can be imported and shown without touching a real teacher's students.
DEMO_TEACHER = "DEMO"
DEMO_FILE_PREFIX = "demo"  # import files of demo data start with this (any case)
if DEMO_TEACHER not in (name.strip().upper() for name in VALID_TEACHER_NAMES):
    VALID_TEACHER_NAMES = [*VALID_TEACHER_NAMES, DEMO_TEACHER]


def debug_print(message: str) -> None:
    if DEBUG:
        print(f"[DEBUG] {message}")


def configured_path(key: str, default: str) -> Path:
    value = CONFIG.get(key, default)
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"Configuration value '{key}' must be a non-empty string")
    path = Path(value)
    return path if path.is_absolute() else APP_DIR / path


DB_PATH = configured_path("database", "db/markbook.db")
DB_PATH = configured_path("markbook_database", str(DB_PATH))
DEFAULT_IMPORT_FILE = configured_path("default_import_file", "MarkbookIN.xlsx")
DEFAULT_EXPORT_FILE = configured_path("default_export_file", "ExportedMarkbook.xlsx")
CLASS_EXPORT_FILE = configured_path("class_export_file", "ClassExports.xlsx")
ARCHIVE_DIR = configured_path("archive_dir", "Archive")

# Working folders, keyed by the menu code that uses them. config.json "folders"
# overrides these defaults; a relative path is taken from the app folder. The
# defaults are named after the menu entries so they are easy to find.
DEFAULT_FOLDERS = {
    "studentsisdata.import.markbook": "StudentSISData/Import/FromMarkbook",
    "studentsisdata.export.allteachers.singlesheet": "StudentSISData/Export/AllTeachers/SingleSheetForAllClasses",
    "studentsisdata.export.allteachers.sheetperclass": "StudentSISData/Export/AllTeachers/SheetPerClass",
    "studentsisdata.export.currentteacher.singlesheet": "StudentSISData/Export/CurrentTeacher/SingleSheetForAllClasses",
    "studentsisdata.export.currentteacher.sheetperclass": "StudentSISData/Export/CurrentTeacher/SheetPerClass",
    "studenttestdata.import.msforms": "StudentTestData/Import/FromMSForms",
    "studenttestdata.import.custom": "StudentTestData/Import/FromCustom",
    "studenttestdata.export.studentandbyquestiontestdata": "StudentTestData/Export/StudentAndTestData",
    "studenttestdata.export.studentcollated": "StudentTestData/Export/StudentCollated",
    "studenttestdata.export.testtemplate": "StudentTestData/Export/TestSheets",
    "config.db.exportzip": "Backups",
}
# Codes from before "Student Details" became "Student SIS Data" still work.
RENAMED_CODE_PREFIXES = {"studentdetails": "studentsisdata"}


def current_code(code: str) -> str:
    head, dot, rest = code.partition(".")
    return RENAMED_CODE_PREFIXES.get(head, head) + dot + rest


def configured_folder(code: str) -> Path:
    folders = CONFIG.get("folders", {})
    if not isinstance(folders, dict) or set(folders) - set(DEFAULT_FOLDERS):
        unknown = sorted(set(folders) - set(DEFAULT_FOLDERS)) if isinstance(folders, dict) else folders
        raise ValueError(f"Configuration 'folders' has entries that are not menu codes with a folder: {unknown}")
    value = folders.get(code, DEFAULT_FOLDERS[code])
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"Configuration folder for '{code}' must be a non-empty string")
    path = Path(value)
    return path if path.is_absolute() else APP_DIR / path


MARKBOOK_IMPORT_DIR = configured_folder("studentsisdata.import.markbook")
MSFORMS_IMPORT_DIR = configured_folder("studenttestdata.import.msforms")
CUSTOM_IMPORT_DIR = configured_folder("studenttestdata.import.custom")
TEST_EXPORT_DIR = configured_folder("studenttestdata.export.studentandbyquestiontestdata")
COLLATED_EXPORT_DIR = configured_folder("studenttestdata.export.studentcollated")
STUDENT_EXPORT_DIRS = {
    key: configured_folder(f"studentsisdata.export.{key}")
    for key in (
        "allteachers.singlesheet", "allteachers.sheetperclass",
        "currentteacher.singlesheet", "currentteacher.sheetperclass",
    )
}
PROCESSED_SUBFOLDER = str(CONFIG.get("processed_subfolder") or "processed")  # inside each import folder
AUTO_MODE = False  # True while "process all imports" runs: nothing is asked
REQUIRED_DB_COLUMNS = {
    "id",
    "school_id",
    "classname",
    "teachers_name",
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
    "status",
    "row_hash",
    "deleted_at",
    "first_seen_at",
    "last_updated_at",
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS schema_info (
    schema_version INTEGER NOT NULL
);

CREATE TABLE IF NOT EXISTS markbook_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    school_id TEXT,
    classname TEXT,
    teachers_name TEXT,
    record_date TEXT,
    status TEXT NOT NULL DEFAULT 'CREATE',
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

CREATE INDEX IF NOT EXISTS idx_markbook_teacher_school
    ON markbook_rows(teachers_name, school_id);
"""


def validate_database_structure() -> None:
    debug_print(f"Validating database structure: {DB_PATH}")
    if not DB_PATH.exists():
        raise FileExistsError(f"Database does not exist: {DB_PATH}")

    connection = sqlite3.connect(DB_PATH)
    try:
        tables = {
            row[0]
            for row in connection.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
            )
        }
        if "markbook_rows" not in tables:
            raise RuntimeError("Database is missing required table: markbook_rows")

        actual_columns = {
            row[1]
            for row in connection.execute("PRAGMA table_info(markbook_rows)")
        }
        missing_columns = sorted(REQUIRED_DB_COLUMNS - actual_columns)
        if missing_columns:
            raise RuntimeError(
                "Database is missing required columns for import: "
                + ", ".join(missing_columns)
            )
        debug_print("Database structure validation complete")
    finally:
        connection.close()


def ensure_database() -> sqlite3.Connection:
    debug_print(f"Initialising database: {DB_PATH}")
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DB_PATH)
    connection.executescript(SCHEMA)

    existing_columns = {
        row[1]
        for row in connection.execute("PRAGMA table_info(markbook_rows)")
    }
    for column_name in [
        "image_data",
        "image_mime_type",
        "image_filename",
        "image_sha256",
        "status",
    ]:
        if column_name not in existing_columns:
            if column_name == "status":
                connection.execute(
                    "ALTER TABLE markbook_rows ADD COLUMN status TEXT NOT NULL DEFAULT 'CREATE'"
                )
            else:
                connection.execute(
                    f"ALTER TABLE markbook_rows ADD COLUMN {column_name} {'BLOB' if column_name == 'image_data' else 'TEXT'}"
                )

    connection.execute(
        "CREATE INDEX IF NOT EXISTS idx_markbook_teacher_school ON markbook_rows(teachers_name, school_id)"
    )

    ensure_tracking_schema(connection)
    backfill_count = backfill_row_hashes(connection)
    debug_print(f"Backfilled {backfill_count} row hashes")

    connection.execute(
        "INSERT OR REPLACE INTO schema_info (schema_version) VALUES (1)"
    )
    connection.commit()

    try:
        validate_database_structure()
    except Exception:
        connection.close()
        raise

    return connection


def clear_database() -> None:
    debug_print(f"Clearing imported rows from: {DB_PATH}")
    if not DB_PATH.exists():
        print(f"Database not found: {DB_PATH}")
        return

    connection = sqlite3.connect(DB_PATH)
    try:
        connection.execute("DELETE FROM markbook_rows")
        connection.execute("DELETE FROM sqlite_sequence WHERE name='markbook_rows'")
        connection.commit()
        debug_print("Database rows cleared")
        print("Cleared rows from markbook_rows.")
    finally:
        connection.close()


def purge_deleted_rows() -> int:
    debug_print(f"Purging status=DELETE rows from: {DB_PATH}")
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")

    connection = sqlite3.connect(DB_PATH)
    try:
        cursor = connection.execute("DELETE FROM markbook_rows WHERE status = 'DELETE'")
        deleted_count = cursor.rowcount
        connection.commit()
        debug_print(f"Purged {deleted_count} status=DELETE rows")
        return deleted_count
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def count_rows() -> int:
    if not DB_PATH.exists():
        return 0
    connection = sqlite3.connect(DB_PATH)
    try:
        return connection.execute("SELECT COUNT(*) FROM markbook_rows").fetchone()[0]
    finally:
        connection.close()


def json_safe(value: Any) -> Any:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, bytes):
        return value.hex()
    return value


def clean_header(value: Any, column_number: int, used: set[str]) -> str:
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
    image_format = getattr(image, "format", None)
    if image_format:
        image_format = str(image_format).lower().replace("jpeg", "jpg")
        return f".{image_format}"

    path = getattr(image, "path", "") or ""
    suffix = Path(path).suffix.lower()
    return suffix if suffix else ".bin"


def images_by_starting_row(worksheet) -> dict[int, list[dict[str, Any]]]:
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
            mimetypes.guess_type(f"image{extension}")[0] or "application/octet-stream"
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


def load_import_instructions() -> dict[str, Any]:
    if not IMPORT_INSTRUCTIONS_PATH.exists():
        raise FileNotFoundError(f"Import instructions not found: {IMPORT_INSTRUCTIONS_PATH}")
    with IMPORT_INSTRUCTIONS_PATH.open("r", encoding="utf-8") as instruction_file:
        instructions = json.load(instruction_file)
    if not isinstance(instructions, dict):
        raise ValueError("Import instructions must contain a JSON object")
    return instructions


IMPORT_INSTRUCTIONS = load_import_instructions()


def get_sheet_import_instructions(sheet_name: str) -> dict[str, Any]:
    defaults = IMPORT_INSTRUCTIONS.get("default", {})
    sheet_instructions = IMPORT_INSTRUCTIONS.get("sheets", {}).get(sheet_name, {})
    if not isinstance(defaults, dict) or not isinstance(sheet_instructions, dict):
        raise ValueError("Import instruction defaults and sheet entries must be JSON objects")
    merged = dict(defaults)
    merged.update(sheet_instructions)
    return merged


def is_demo_file(file_path: Path) -> bool:
    """An import file of made-up demo data (see make_demo_imports.ps1): its name starts with Demo."""
    return Path(file_path).name.lower().startswith(DEMO_FILE_PREFIX)


def import_workbook(file_path: Path = DEFAULT_IMPORT_FILE, teacher_name: str | None = None, delete_scope: str = "teacher", force: bool = False, dry_run: bool = False) -> dict[str, Any]:
    debug_print(f"Starting workbook import: {file_path}")
    if not file_path.exists():
        raise FileNotFoundError(f"Workbook not found: {file_path}")
    # Demo data always belongs to the DEMO teacher, so it never touches a real teacher's students.
    if is_demo_file(file_path):
        teacher_name = DEMO_TEACHER

    validate_database_structure()

    workbook = load_workbook(file_path, data_only=False, read_only=False)
    debug_print(f"Workbook opened; sheet count: {len(workbook.worksheets)}")
    incoming_rows: list[dict[str, Any]] = []
    total_images = 0
    present_school_ids: set[str] = set()

    imported_at = datetime.now(UTC).isoformat(timespec="seconds")

    try:
        for sheet in workbook.worksheets:
            debug_print(f"Processing sheet: {sheet.title}")
            header_row, headers = apply_import_instructions(sheet, sheet.title)
            if header_row is None or headers is None:
                continue

            instructions = get_sheet_import_instructions(sheet.title)
            school_id_column = headers.index("SchoolID") + 1
            row_images = images_by_starting_row(sheet)

            for row_number in range(header_row + 1, sheet.max_row + 1):
                school_id_value = sheet.cell(row=row_number, column=school_id_column).value
                if school_id_value is None or str(school_id_value).strip() == "":
                    if instructions.get("skip_blank_school_ids", True):
                        continue
                    school_id_value = ""

                values = [
                    json_safe(sheet.cell(row=row_number, column=column).value)
                    for column in range(1, sheet.max_column + 1)
                ]
                payload = dict(zip(headers, values))
                incoming_row = dict(payload)
                incoming_row["TeacherCode"] = str(teacher_name or "").strip()
                incoming_row["StudentPK"] = str(school_id_value).strip()
                incoming_row["classname"] = sheet.title
                incoming_row["record_date"] = (
                    payload.get("Date")
                    or payload.get("RecordDate")
                    or payload.get("record_date")
                    or datetime.now(UTC).isoformat(timespec="seconds")
                )
                incoming_row["source_sheet"] = sheet.title
                incoming_row["source_row"] = row_number

                images = row_images.get(row_number, [])
                if len(images) > 1:
                    raise ValueError(f"Sheet {sheet.title!r}, row {row_number} has {len(images)} images. Expected no more than one.")
                if images:
                    image = images[0]
                    safe_school_id = "".join(character if character.isalnum() or character in "-_" else "_" for character in str(school_id_value).strip())
                    incoming_row["image_data"] = image["data"]
                    incoming_row["image_mime_type"] = image["mime_type"]
                    incoming_row["image_filename"] = f"{sheet.title}_{safe_school_id}{image['extension']}"
                    incoming_row["image_sha256"] = image["sha256"]

                incoming_row = {key: value for key, value in incoming_row.items() if key != "_photo_blob"}
                incoming_rows.append(incoming_row)

        connection = ensure_database()
        try:
            result = tracking_import_spreadsheet(
                connection,
                str(file_path),
                incoming_rows,
                delete_scope=delete_scope,
                force=force,
                dry_run=dry_run,
            )
        finally:
            connection.close()

        print(f"Imported workbook: {file_path}" if not dry_run else f"Preview for workbook: {file_path}")
        print(
            f"Created: {result['created']} | Updated: {result['updated']} | "
            f"Deleted: {result['deleted']} | Unchanged: {result['unchanged']}"
        )
        debug_print(f"Batch result: {result}")
        return result
    finally:
        workbook.close()


def _normalise_image_bytes(image_value: Any) -> bytes | None:
    if image_value is None:
        return None
    if isinstance(image_value, bytes):
        return image_value
    if isinstance(image_value, bytearray):
        return bytes(image_value)
    if isinstance(image_value, memoryview):
        return image_value.tobytes()
    if isinstance(image_value, str):
        text = image_value.strip()
        if not text:
            return None
        try:
            return bytes.fromhex(text)
        except ValueError:
            return None
    return None


def _is_valid_image_bytes(image_bytes: bytes | None) -> bool:
    if not image_bytes or len(image_bytes) < 4:
        return False
    return (
        image_bytes.startswith(b"\x89PNG\r\n\x1a\n")
        or image_bytes.startswith(b"\xff\xd8\xff")
        or image_bytes.startswith((b"GIF87a", b"GIF89a"))
        or (image_bytes.startswith(b"RIFF") and len(image_bytes) >= 12 and image_bytes[8:12] == b"WEBP")
    )


PHOTO_ROW_POINTS, PHOTO_COLUMN_WIDTH = 80, 18
PHOTO_BOX_PIXELS = (127, 102)  # just inside a cell of the size above


def _excel_insert_image(worksheet, row_index: int, column_index: int, image_bytes: bytes | None) -> None:
    """Draw a photo inside one cell, keeping its shape.

    A normal picture, not Excel's "place in cell": LibreOffice and older Excel
    show that as #VALUE!, and this program cannot read it back on import.
    """
    if not image_bytes or not _is_valid_image_bytes(image_bytes):
        return
    picture = ExcelPicture(io.BytesIO(image_bytes))
    width = picture.width * 96 / picture.x_dpi
    height = picture.height * 96 / picture.y_dpi
    scale = min(PHOTO_BOX_PIXELS[0] / width, PHOTO_BOX_PIXELS[1] / height)
    worksheet.write_string(row_index, column_index, "")  # replaces the file name under the picture
    worksheet.insert_image(row_index, column_index, "photo", {
        "image_data": io.BytesIO(image_bytes), "x_scale": scale, "y_scale": scale,
        "x_offset": 2, "y_offset": 2, "object_position": 1,  # move and size with the cell
    })


def export_all_rows(output_path: Path = DEFAULT_EXPORT_FILE, teacher_name: str | None = None, all_teachers: bool = False) -> None:
    teacher = "" if all_teachers else (teacher_name or ACTIVE_TEACHER or "").strip().upper()
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")

    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    try:
        if teacher:
            rows = connection.execute(
                "SELECT * FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? AND status != 'DELETE' ORDER BY classname, source_row",
                (teacher,),
            ).fetchall()
        else:
            rows = connection.execute(
                "SELECT * FROM markbook_rows WHERE status != 'DELETE' ORDER BY classname, source_row"
            ).fetchall()
        names = student_names.all_names(connection)
    finally:
        connection.close()

    if not rows:
        print("No rows in database to export.")
        return

    data = []
    for row in rows:
        payload = json.loads(row["row_data_json"])
        record = {
            "id": row["id"], "school_id": row["school_id"], "classname": row["classname"],
            "teachers_name": row["teachers_name"], "record_date": row["record_date"],
            "status": row["status"], "source_workbook": row["source_workbook"],
            "source_sheet": row["source_sheet"], "source_row": row["source_row"],
            "imported_at": row["imported_at"], "Photo": str(row["image_filename"] or ""),
            "_photo_blob": _normalise_image_bytes(row["image_data"]),
        }
        record.update(student_names.add_to_export(payload, names.get(str(row["school_id"]))))
        data.append(record)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    export_rows = [{key: value for key, value in record.items() if not key.startswith("_")} for record in data]
    dataframe = pd.DataFrame(export_rows)
    writer = pd.ExcelWriter(output_path, engine="xlsxwriter")
    try:
        dataframe.to_excel(writer, index=False, sheet_name="Markbook")
        worksheet = writer.sheets["Markbook"]
        photo_column = dataframe.columns.get_loc("Photo")
        for row_index, record in enumerate(data, start=1):
            _excel_insert_image(worksheet, row_index, photo_column, record["_photo_blob"])
            worksheet.set_row(row_index, PHOTO_ROW_POINTS)
        worksheet.set_column(photo_column, photo_column, PHOTO_COLUMN_WIDTH)
    finally:
        writer.close()
    print(f"Exported all rows to {output_path}")


def export_by_class(output_path: Path = CLASS_EXPORT_FILE, teacher_name: str | None = None, all_teachers: bool = False) -> None:
    teacher = "" if all_teachers else (teacher_name or ACTIVE_TEACHER or "").strip().upper()
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")

    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    try:
        if teacher:
            rows = connection.execute(
                "SELECT * FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? AND status != 'DELETE' ORDER BY classname, source_row",
                (teacher,),
            ).fetchall()
        else:
            rows = connection.execute(
                "SELECT * FROM markbook_rows WHERE status != 'DELETE' ORDER BY classname, source_row"
            ).fetchall()
        names = student_names.all_names(connection)
    finally:
        connection.close()

    if not rows:
        print("No rows in database to export.")
        return

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in rows:
        payload = json.loads(row["row_data_json"])
        record = {
            "id": row["id"], "school_id": row["school_id"], "classname": row["classname"],
            "teachers_name": row["teachers_name"], "record_date": row["record_date"],
            "status": row["status"], "imported_at": row["imported_at"],
            "Photo": str(row["image_filename"] or ""), "_photo_blob": _normalise_image_bytes(row["image_data"]),
        }
        record.update(student_names.add_to_export(payload, names.get(str(row["school_id"]))))
        grouped[str(row["classname"])].append(record)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    writer = pd.ExcelWriter(output_path, engine="xlsxwriter")
    try:
        for classname, records in grouped.items():
            export_rows = [{key: value for key, value in record.items() if not key.startswith("_")} for record in records]
            dataframe = pd.DataFrame(export_rows)
            sheet_name = classname[:31] or "Class"
            dataframe.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            photo_column = dataframe.columns.get_loc("Photo")
            for row_index, record in enumerate(records, start=1):
                _excel_insert_image(worksheet, row_index, photo_column, record["_photo_blob"])
                worksheet.set_row(row_index, PHOTO_ROW_POINTS)
            worksheet.set_column(photo_column, photo_column, PHOTO_COLUMN_WIDTH)
    finally:
        writer.close()
    print(f"Exported per-class sheets to {output_path}")


def generate_combined_msforms_report(output_path: Path | None = None) -> Path:
    output_path = Path(output_path or APP_DIR / "CombinedMicrosoftFormsReport.xlsx")
    files = spreadsheet_files(MSFORMS_IMPORT_DIR)
    all_rows: list[dict[str, Any]] = []
    for path in files:
        headings, rows = worksheet_data(path)
        questions = extract_test_questions(headings)
        for response in rows:
            name = response.get("Name", "")
            for question in questions:
                all_rows.append({
                    "Name": name,
                    "Question": question["label"],
                    "Student answer": response.get(question["answer_column"]),
                    "Awarded mark": response.get(question["points_column"]),
                })
    output_path.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(all_rows).to_excel(output_path, index=False, sheet_name="Combined Forms Report")
    print(f"Generated combined Microsoft Forms report: {output_path}")
    return output_path


def read_master_from_db() -> list[dict[str, str]]:
    """Student records (name, school_id, class) from the markbook rows in the database."""
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")
    connection = sqlite3.connect(DB_PATH)
    try:
        rows = connection.execute(
            "SELECT school_id, classname, row_data_json FROM markbook_rows WHERE status != 'DELETE' ORDER BY id"
        ).fetchall()
    finally:
        connection.close()

    records: dict[tuple[str, str], dict[str, str]] = {}
    for school_id, classname, payload in rows:
        data = json.loads(payload)
        records[(str(school_id), str(classname))] = {
            "Forename": str(data.get("Forename") or "").strip(),
            "Surname": str(data.get("Surname") or "").strip(),
            "school_id": str(school_id or "").strip(),
            "classname": str(classname or "").strip(),
        }
    if not records:
        raise ValueError("No students in the database. Import student details first (Student SIS Data > Import).")
    return list(records.values())


def next_free_path(folder: Path, stem: str) -> Path:
    path = folder / f"{stem}.xlsx"
    counter = 1
    while path.exists():
        path = folder / f"{stem}_{counter}.xlsx"
        counter += 1
    return path


def import_custom_test(
    custom_path: Path | None = None,
    master_records: list[dict[str, str]] | None = None,
) -> dict[str, Any]:
    custom_path = custom_path or SELECTED_FILE
    if custom_path is None:
        CUSTOM_IMPORT_DIR.mkdir(parents=True, exist_ok=True)
        print(f"Looking for custom Excel files in: {CUSTOM_IMPORT_DIR}")
        files = spreadsheet_files(CUSTOM_IMPORT_DIR)
        if not files:
            raise FileNotFoundError(f"No .xlsx files found in {CUSTOM_IMPORT_DIR}")
        custom_path = choose_one(files)
        if custom_path is None:
            raise SystemExit("Import cancelled")
    if master_records is None:
        master_records = read_master_from_db()

    ensure_database().close()
    connection = sqlite3.connect(DB_PATH)
    try:
        migrate_integer_student_ids(connection)
        ensure_msforms_schema(connection)
        result = custom_tests.import_custom_test(connection, Path(custom_path), master_records, confirm_mapping)
    finally:
        connection.close()

    print(f"Test: {result['test_title']}")
    print(f"Questions: {result['question_count']}")
    print(f"Imported students: {result['imported_students']}")
    print(f"Imported marks: {result['imported_marks']}")
    if result["skipped"]:
        print(f"Skipped (no matching student): {', '.join(result['skipped'])}")
    if result["imported_students"] and Path(custom_path).parent == CUSTOM_IMPORT_DIR:
        move_to_processed(Path(custom_path))
    return result


def export_test_data(output_path: Path | None = None) -> Path:
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")
    output_path = Path(output_path or next_free_path(TEST_EXPORT_DIR, "test_results_export"))
    connection = sqlite3.connect(DB_PATH)
    try:
        migrate_integer_student_ids(connection)
        ensure_msforms_schema(connection)
        test_export.export_test_data(connection, output_path)
    finally:
        connection.close()
    print(f"Saved test data export: {output_path}")
    return output_path


def export_collated_results(output_path: Path | None = None) -> Path:
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")
    output_path = Path(output_path or next_free_path(COLLATED_EXPORT_DIR, "collated_results"))
    connection = sqlite3.connect(DB_PATH)
    try:
        migrate_integer_student_ids(connection)
        ensure_msforms_schema(connection)
        test_export.export_collated(connection, output_path)
    finally:
        connection.close()
    print(f"Saved collated results: {output_path}")
    return output_path


def get_pending_import_files() -> list[Path]:
    MARKBOOK_IMPORT_DIR.mkdir(parents=True, exist_ok=True)
    return sorted(path for path in MARKBOOK_IMPORT_DIR.iterdir() if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"})


def choose_pending_import_file() -> Path | None:
    pending_files = get_pending_import_files()
    if not pending_files:
        print(f"No Excel files waiting in {MARKBOOK_IMPORT_DIR}.")
        return None

    for index, file_path in enumerate(pending_files, start=1):
        print(f"  {index}. {file_path.name}")

    selection = input("Select file number (or q to cancel): ")

    if not selection or selection.lower() == "q":
        return None
    if not selection.isdigit() or not 1 <= int(selection) <= len(pending_files):
        print("Invalid file selection.")
        return None

    return pending_files[int(selection) - 1]


def import_selected_workbooks() -> None:
    file_path = SELECTED_FILE or choose_pending_import_file()
    if file_path is None:
        return

    if not ACTIVE_TEACHER:
        print("No active teacher selected.")
        return
    teacher_name = ACTIVE_TEACHER

    preview = input("Preview changes first? [y/N]: ")
    if preview in {"y", "yes"}:
        preview_result = import_workbook(file_path, teacher_name, dry_run=True)
        print_change_preview(preview_result)
        confirm = input("Apply these changes? [y/N]: ")

        if confirm not in {"y", "yes"}:
            print("Import cancelled.")
            return

    try:
        import_markbook_file(file_path, teacher_name)
    except Exception as exc:
        print(f"Could not process {file_path.name}: {exc}")


def import_markbook_file(file_path: Path, teacher_name: str | None = None) -> None:
    import_workbook(file_path, teacher_name or ACTIVE_TEACHER)
    move_to_processed(file_path)


def move_to_processed(file_path: Path) -> None:
    """Move an imported file into the processed subfolder beside it (not in DEV mode)."""
    if DEV:
        print(f"WARNING: DEV mode is enabled. Import file was not moved: {file_path}")
        return
    folder = file_path.parent / PROCESSED_SUBFOLDER
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / file_path.name
    counter = 1
    while target.exists():  # never overwrite an earlier import
        target = folder / f"{file_path.stem}_{counter}{file_path.suffix}"
        counter += 1
    shutil.move(str(file_path), str(target))
    print(f"Moved to processed: {target}")


def pending_files(folder: Path, extensions: set[str]) -> list[Path]:
    """Files waiting in an import folder, oldest first. Templates and Excel lock files are not imports."""
    if not folder.is_dir():
        return []
    found = [
        path for path in folder.iterdir()
        if path.is_file() and path.suffix.lower() in extensions
        and not path.name.startswith("~$") and "template" not in path.name.lower()
    ]
    return sorted(found, key=lambda path: (path.stat().st_mtime, path.name.lower()))


def process_all_imports() -> None:
    """Import every waiting file without asking anything. Students first, so tests can match them."""
    global AUTO_MODE
    imports = [
        ("Student SIS data (markbook)", MARKBOOK_IMPORT_DIR, {".xlsx", ".xlsm"}, import_markbook_file),
        ("Test data (MS Forms)", MSFORMS_IMPORT_DIR, {".xlsx"}, import_msforms_test),
        ("Test data (custom)", CUSTOM_IMPORT_DIR, {".xlsx"}, import_custom_test),
    ]
    imported, failed = 0, []
    AUTO_MODE = True
    try:
        for title, folder, extensions, importer in imports:
            for path in pending_files(folder, extensions):
                print(f"\n== {title}: {path.name}")
                try:
                    importer(path)
                    imported += 1
                except (Exception, SystemExit) as exc:
                    if isinstance(exc, EOFError):
                        raise
                    failed.append(path.name)
                    print(f"Could not process {path.name}: {exc}")
    finally:
        AUTO_MODE = False
    if not imported and not failed:
        print("No files waiting to be imported.")
        return
    print(f"\nImported {imported} file(s); {len(failed)} failed and were left in place.")
    for name in failed:
        print(f"  - {name}")


def print_change_preview(result: dict[str, Any]) -> None:
    for change in result.get("changes", []):
        action = change["action"]
        print(f"{action.upper()} ({change['TeacherCode']}, {change['StudentPK']}): {change['changes']}")


def save_config_value(name: str, value: Any) -> None:
    """Change one setting in config.json.

    The file is read again first, so edits made to it since this program started are kept.
    """
    config = load_config() if CONFIG_PATH.exists() else dict(CONFIG)
    config[name] = value
    text = json.dumps(config, indent=2, ensure_ascii=False) + "\n"
    CONFIG_PATH.write_text(text, encoding="utf-8")
    CONFIG[name] = value


def ancillary_columns() -> list[str]:
    """The "ancillary_columns" setting, read from the file each time so that editing it there works at once."""
    value = (load_config() if CONFIG_PATH.exists() else CONFIG).get("ancillary_columns", [])
    if not isinstance(value, list) or not all(isinstance(name, str) and name.strip() for name in value):
        raise ValueError("Configuration value 'ancillary_columns' must be a list of column names")
    return list(dict.fromkeys(value))


def set_config_flag(name: str, value: bool) -> None:
    global DEV, DEBUG
    save_config_value(name, value)
    if name == "DEV":
        DEV = value
    elif name == "DEBUG":
        DEBUG = value
    print(f"{name} set to {'ON' if value else 'OFF'}.")


def config_menu() -> None:
    run_menu("config")


def menu() -> None:
    ensure_database()
    run_menu("main")


def configured_active_teacher() -> str | None:
    """The optional 'active_teacher' config value, checked against 'teacher_names'."""
    value = CONFIG.get("active_teacher")
    if value is None or str(value).strip() == "":
        return None
    matches = [name for name in VALID_TEACHER_NAMES if name.casefold() == str(value).strip().casefold()]
    if not matches:
        raise ValueError(
            f"Configuration value 'active_teacher' ({value!r}) must be one of: {', '.join(VALID_TEACHER_NAMES)}"
        )
    return matches[0]


ACTIVE_TEACHER: str | None = configured_active_teacher()


def select_teacher() -> str:
    while True:
        print("=== Select Teacher ===")
        for index, name in enumerate(VALID_TEACHER_NAMES, start=1):
            print(f"{index}. {name}")
        choice = input("Teacher number: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(VALID_TEACHER_NAMES):
            global ACTIVE_TEACHER
            ACTIVE_TEACHER = VALID_TEACHER_NAMES[int(choice) - 1]
            print(f"Active teacher: {ACTIVE_TEACHER}")
            return ACTIVE_TEACHER
        print("Invalid teacher selection.")


def print_active_teacher() -> None:
    print(f"Active teacher: {ACTIVE_TEACHER or 'Not selected'}")


def reset_update_statuses_to_create(teacher_name: str | None = None) -> int:
    teacher = (teacher_name or ACTIVE_TEACHER or "").strip().upper()
    if not teacher:
        raise ValueError("An active teacher must be selected")
    if not DB_PATH.exists():
        raise FileExistsError(f"Database does not exist: {DB_PATH}")

    connection = sqlite3.connect(DB_PATH)
    try:
        cursor = connection.execute(
            "UPDATE markbook_rows SET status='CREATE', last_updated_at=? "
            "WHERE status='UPDATE' AND UPPER(TRIM(teachers_name))=?",
            (datetime.now(UTC).isoformat(timespec="seconds"), teacher),
        )
        reset_count = cursor.rowcount
        connection.commit()
        return reset_count
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def teacher_export_filename(default_path: Path) -> Path:
    teacher = (ACTIVE_TEACHER or "").strip()
    if not teacher:
        return default_path

    suffix = default_path.suffix or ".xlsx"
    stem = default_path.stem
    if stem.upper().endswith("_" + teacher.upper()):
        filename = f"{stem}{suffix}"
    else:
        filename = f"{stem}_{teacher}{suffix}"
    return default_path.with_name(filename)


def all_teachers_export_filename(default_path: Path) -> Path:
    suffix = default_path.suffix or ".xlsx"
    stem = default_path.stem
    if stem.upper().endswith("_ALL"):
        return default_path.with_name(f"{stem}{suffix}")
    return default_path.with_name(f"{stem}_ALL{suffix}")


def ask_export_path(default_path: Path, include_teacher: bool = True) -> Path:
    if SELECTED_FILE:
        return SELECTED_FILE
    default_path = teacher_export_filename(default_path) if include_teacher else default_path
    target = input(f"Target filename [{default_path}]: ").strip()
    if not target:
        return default_path

    output_path = Path(target)
    if not output_path.is_absolute():
        # A bare file name goes into this export's own folder; a relative path is taken from the app folder.
        output_path = default_path.parent / output_path if output_path.parent == Path(".") else APP_DIR / output_path
    if not output_path.suffix:
        output_path = output_path.with_suffix(".xlsx")
    return output_path


def show_record_history(student_pk: str, teacher_code: str, class_name: str) -> None:
    student, teacher, classname = compound_key(student_pk, teacher_code, class_name)
    connection = sqlite3.connect(DB_PATH)
    try:
        rows = connection.execute(
            "SELECT id, batch_id, action, changes, created_at FROM student_events "
            "WHERE TeacherCode=? AND StudentPK=? AND ClassName=? ORDER BY created_at DESC, id DESC",
            (teacher, student, classname),
        ).fetchall()
    finally:
        connection.close()
    if not rows:
        print("No history found.")
        return
    for event_id, batch_id, action, changes, created_at in rows:
        print(f"{created_at} | batch {batch_id} | {action.upper()} | {changes}")


def show_batch_history(batch_id: int) -> None:
    connection = sqlite3.connect(DB_PATH)
    try:
        rows = connection.execute(
            "SELECT TeacherCode, StudentPK, action, changes, created_at FROM student_events "
            "WHERE batch_id=? ORDER BY id",
            (batch_id,),
        ).fetchall()
    finally:
        connection.close()
    for teacher, student, action, changes, created_at in rows:
        print(f"{created_at} | ({teacher}, {student}) | {action.upper()} | {changes}")


def apply_import_instructions(worksheet, sheet_name: str) -> tuple[int | None, list[str] | None]:
    instructions = get_sheet_import_instructions(sheet_name)

    if sheet_name in IMPORT_INSTRUCTIONS.get("skip_sheets", []):
        return None, None

    for row_number in sorted(instructions.get("remove_rows", []), reverse=True):
        worksheet.delete_rows(int(row_number))

    for column_number in sorted(instructions.get("remove_columns", []), reverse=True):
        worksheet.delete_cols(int(column_number))

    remove_leading = int(instructions.get("remove_leading_columns", 0) or 0)
    if remove_leading:
        worksheet.delete_cols(1, remove_leading)

    remove_top = int(instructions.get("remove_top_rows", 0) or 0)
    if remove_top:
        worksheet.delete_rows(1, remove_top)

    marker = IMPORT_INSTRUCTIONS.get("header_marker", "SchoolID")
    configured_header_row = instructions.get("header_row")

    if configured_header_row:
        header_row = int(configured_header_row)
    else:
        header_row = None
        for row_number in range(1, worksheet.max_row + 1):
            values = [
                worksheet.cell(row=row_number, column=column).value
                for column in range(1, worksheet.max_column + 1)
            ]
            if any(str(value).strip() == str(marker).strip() for value in values if value is not None):
                header_row = row_number
                break

    if header_row is None:
        raise ValueError(f"Sheet {worksheet.title!r} has no header row containing {marker!r}.")

    values = [
        worksheet.cell(row=header_row, column=column).value
        for column in range(1, worksheet.max_column + 1)
    ]
    used: set[str] = set()
    headers = [clean_header(value, column, used) for column, value in enumerate(values, start=1)]

    for column_name in instructions.get("remove_columns_by_name", []):
        if column_name in headers:
            worksheet.delete_cols(headers.index(column_name) + 1)

    if instructions.get("remove_columns_by_name"):
        values = [
            worksheet.cell(row=header_row, column=column).value
            for column in range(1, worksheet.max_column + 1)
        ]
        used = set()
        headers = [clean_header(value, column, used) for column, value in enumerate(values, start=1)]

    if instructions.get("remove_blank_rows", False):
        for row_number in range(worksheet.max_row, header_row, -1):
            if all(worksheet.cell(row=row_number, column=column).value is None
                   for column in range(1, worksheet.max_column + 1)):
                worksheet.delete_rows(row_number)

    return header_row, headers


# ---------------------------------------------------------------------------
# Microsoft Forms import helpers
# ---------------------------------------------------------------------------


def spreadsheet_files(directory: Path) -> list[Path]:
    directory = Path(directory)
    if not directory.exists():
        return []
    return sorted(
        (path for path in directory.iterdir() if path.is_file() and path.suffix.lower() == ".xlsx"),
        key=lambda path: path.name.lower(),
    )


def print_menu(title: str, files: list[Path]) -> None:
    print(title)
    for index, path in enumerate(files, start=1):
        print(f"{index}. {path.name}")


def choose_one(files: list[Path]) -> Path | None:
    files = list(files)
    print_menu("Available Excel exports:", files)
    if not files:
        return None
    choice = input("Select one numbered export (or q to cancel): ").strip()
    if choice.lower() == "q" or choice == "":
        return None
    if not choice.isdigit() or int(choice) < 1 or int(choice) > len(files):
        raise ValueError("Invalid file selection")
    return files[int(choice) - 1]


def choose_many(files: list[Path]) -> list[Path]:
    files = list(files)
    print_menu("Available Excel exports:", files)
    choice = input("Enter a numbered selection, or comma-separated numbers (or q): ").strip()
    if choice.lower() == "q" or choice == "":
        return []
    indexes: list[int] = []
    for part in choice.split(","):
        part = part.strip()
        if not part.isdigit():
            raise ValueError("Invalid file selection")
        index = int(part)
        if index < 1 or index > len(files):
            raise ValueError("Invalid file selection")
        indexes.append(index)
    return [files[index - 1] for index in indexes]


def worksheet_data(path: Path) -> tuple[list[str], list[dict[str, Any]]]:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_path = Path(temp_dir) / path.name
        shutil.copy2(path, temp_path)
        workbook = load_workbook(temp_path, data_only=True)
        try:
            worksheet = workbook.active
            if worksheet.max_row < 1:
                return [], []
            headings = [
                "" if value is None else str(value).strip()
                for value in (worksheet.cell(row=1, column=column).value for column in range(1, worksheet.max_column + 1))
            ]
            rows: list[dict[str, Any]] = []
            for row_number in range(2, worksheet.max_row + 1):
                row = {
                    heading: worksheet.cell(row=row_number, column=column).value
                    for column, heading in enumerate(headings, start=1)
                    if heading
                }
                if any(value is not None for value in row.values()):
                    rows.append(row)
            return headings, rows
        finally:
            workbook.close()


def heading_indexes(headings: list[str]) -> dict[str, int]:
    return {
        str(heading).strip().casefold(): index
        for index, heading in enumerate(headings)
        if str(heading).strip()
    }


def ask_mapping(required: str, headings: list[str]) -> int:
    if AUTO_MODE:
        raise ValueError(f"Column '{required}' not found; import this file on its own to choose it.")
    print(f"Required heading '{required}' is missing.")
    for index, heading in enumerate(headings, start=1):
        print(f"{index}. {heading}")
    choice = input("Enter the matching heading number (0 or q to cancel): ").strip()
    if choice.lower() == "q" or choice == "0":
        raise SystemExit("Import cancelled")
    if not choice.isdigit() or int(choice) < 1 or int(choice) > len(headings):
        raise ValueError("Invalid heading selection")
    return int(choice) - 1


def confirm_mapping(required: list[str] | str, headings: list[str]) -> dict[str, int]:
    required_names = [required] if isinstance(required, str) else list(required)
    indexes = heading_indexes(headings)
    mapped: dict[str, int] = {}
    for name in required_names:
        exact = [index for index, heading in enumerate(headings) if str(heading).strip().casefold() == name.casefold()]
        if len(exact) == 1:
            mapped[name] = exact[0]
        elif len(exact) > 1:
            mapped[name] = ask_mapping(name, headings)
        else:
            mapped[name] = ask_mapping(name, headings)
    return mapped


def school_id_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, datetime):
        return value.isoformat()
    return str(value).strip()


def read_forms(path: Path) -> tuple[list[str], list[dict[str, Any]], dict[str, int]]:
    headings, rows = worksheet_data(path)
    mapping = confirm_mapping(["Name", "Total points", "Completion time"], headings)
    return headings, rows, mapping


def normalize_classname(value: Any) -> str:
    text = str(value or "").strip().casefold()
    return re.sub(r"[^a-z0-9]+", "", text)


def extract_quiz_name(filename: str | Path) -> str:
    stem = Path(filename).stem
    title = re.split(r"\s*\(", stem, maxsplit=1)[0].strip()
    return title or stem


def extract_classname(filename: str | Path) -> str | None:
    stem = Path(filename).stem
    match = re.search(r"(?<![A-Za-z0-9])([0-9]{1,2}[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9]+(?:_[A-Za-z0-9]+)*)(?![A-Za-z0-9])", stem)
    if match:
        return match.group(1).strip()
    match = re.search(r"(?<![A-Za-z0-9])([0-9]{1,2}[A-Za-z][A-Za-z0-9]*(?:[_ -][A-Za-z0-9]+)+)", stem)
    if match:
        return re.sub(r"\s+", " ", match.group(1).strip())
    return None


def confirm_quiz_classname(path: Path) -> str | None:
    extracted = extract_classname(path)
    if AUTO_MODE:
        if not extracted:
            raise ValueError("No class name in the file name; import this file on its own to enter one.")
        return extracted
    if not extracted:
        choice = input("No class could be extracted. Enter a class name, or q to cancel: ").strip()
        if not choice or choice.lower() == "q":
            return None
        return choice
    choice = input(f"Confirm class '{extracted}' (enter to accept, new value to replace, or q to cancel): ").strip()
    if choice.lower() == "q":
        return None
    return choice or extracted


def extract_test_questions(headings: list[str]) -> list[dict[str, Any]]:
    questions: list[dict[str, Any]] = []
    normalized_points: dict[str, int] = {}
    for index, heading in enumerate(headings):
        text = str(heading).strip()
        match = re.match(r"^Points\s*-\s*(.+)$", text, re.IGNORECASE)
        if match:
            normalized_points[normalize_question_text(match.group(1))] = index

    for order, heading in enumerate(headings, start=1):
        text = str(heading).strip()
        if not text or text.casefold() in {"name", "total points", "completion time", "id", "start time", "email", "quiz feedback", "grade posted time"}:
            continue
        if re.match(r"^Points\s*-", text, re.IGNORECASE):
            continue
        points_index = normalized_points.get(normalize_question_text(text))
        if points_index is not None:
            questions.append({
                "label": text,
                "answer_column": heading,
                "points_column": headings[points_index],
                "display_order": order,
                "max_mark": 0,
            })
    return questions


def normalize_question_text(value: str) -> str:
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def extract_custom_test_questions(headings: list[str]) -> list[dict[str, Any]]:
    return [
        {"label": str(heading).strip(), "answer_column": str(heading).strip(),
         "points_column": None, "display_order": index, "max_mark": 0}
        for index, heading in enumerate(headings, start=1)
        if str(heading).strip() and str(heading).strip().casefold() not in {"name", "total points", "completion time", "school_id", "classname", "forename", "surname"}
    ]


def parse_completion_time(value: Any) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo else value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, (int, float)):
        try:
            from datetime import timedelta
            return datetime(1899, 12, 30) + timedelta(days=float(value))
        except (ValueError, OverflowError):
            return None
    text = str(value).strip()
    if not text:
        return None
    try:
        numeric = float(text)
        if 20000 <= numeric <= 70000:
            from datetime import timedelta
            return datetime(1899, 12, 30) + timedelta(days=numeric)
    except ValueError:
        pass
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%m/%d/%Y %H:%M:%S", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt)
            except ValueError:
                continue
    return None


def choose_submission(responses: list[dict[str, Any]]) -> dict[str, Any] | None:
    readable: list[tuple[datetime, dict[str, Any]]] = []
    for response in responses:
        completion = parse_completion_time(response.get("Completion time") or response.get("completion_time"))
        if completion is not None:
            readable.append((completion, response))
    if not readable:
        print("No readable completion time; submission could not be selected.")
        return None
    latest = max(value[0] for value in readable)
    tied = [response for timestamp, response in readable if timestamp == latest]
    if len(tied) != 1:
        print("Ambiguous latest submission: completion times are tied.")
        return None
    return tied[0]


def _name_words(value: Any) -> Counter[str]:
    text = re.sub(r"\s*\([^)]*\)\s*$", "", str(value or "")).strip()
    words = re.findall(r"[A-Za-z0-9]+", text.casefold())
    return Counter(words)


def match_forms_name(name: Any, master_records: list[dict[str, Any]]) -> str | None:
    counter = _name_words(name)
    if not counter:
        return None
    matches: list[str] = []
    for record in master_records:
        master_counter = _name_words(f"{record.get('Forename', '')} {record.get('Surname', '')}")
        if counter == master_counter:
            school_id = school_id_text(record.get("school_id"))
            if school_id:
                matches.append(school_id)
    if len(matches) != 1:
        return None
    return matches[0]


FUZZY_MATCH_THRESHOLD = 0.85


def _name_key(value: Any) -> str:
    return " ".join(sorted(_name_words(value).elements()))


def suggest_forms_match(
    name: Any, master_records: list[dict[str, Any]], exclude: set[str] = frozenset()
) -> dict[str, Any] | None:
    """Closest student to a Forms name that did not match exactly, or None.

    Only a clear winner is suggested: similarity must reach FUZZY_MATCH_THRESHOLD
    and beat the runner-up. Students in `exclude` (already matched) are skipped.
    """
    key = _name_key(name)
    if not key:
        return None
    scored = []
    for record in master_records:
        school_id = school_id_text(record.get("school_id"))
        if not school_id or school_id in exclude:
            continue
        candidate = _name_key(f"{record.get('Forename', '')} {record.get('Surname', '')}")
        scored.append((SequenceMatcher(None, key, candidate).ratio(), record))
    scored.sort(key=lambda item: item[0], reverse=True)
    if not scored or scored[0][0] < FUZZY_MATCH_THRESHOLD:
        return None
    if len(scored) > 1 and scored[1][0] >= scored[0][0]:
        return None
    return scored[0][1]


NAME_PART_THRESHOLD = 0.8  # "Andrew" / "Andrei" passes, "Dan" / "Ian" does not


def _name_parts_match(name: Any, record: dict[str, Any]) -> bool:
    """True when two or more name parts pair up: at least one exactly, the rest closely.

    Extra parts on one side (a middle name) are ignored.
    """
    left = list(_name_words(name).elements())
    right = list(_name_words(f"{record.get('Forename', '')} {record.get('Surname', '')}").elements())
    needed = min(len(left), len(right))
    if needed < 2:
        return False
    exact = 0
    for part in list(left):
        if part in right:
            left.remove(part)
            right.remove(part)
            exact += 1
    close = 0
    for part in left:
        best = max(right, key=lambda other: SequenceMatcher(None, part, other).ratio(), default=None)
        if best is not None and SequenceMatcher(None, part, best).ratio() >= NAME_PART_THRESHOLD:
            right.remove(best)
            close += 1
    return exact >= 1 and exact + close == needed


def auto_forms_match(
    name: Any, master_records: list[dict[str, Any]], exclude: set[str] = frozenset()
) -> dict[str, Any] | None:
    """The one student whose name parts match, or None if there is no such student or several."""
    contenders = [
        record for record in master_records
        if school_id_text(record.get("school_id")) not in ({""} | set(exclude))
        and _name_parts_match(name, record)
    ]
    return contenders[0] if len(contenders) == 1 else None


def confirm_fuzzy_match(name: Any, record: dict[str, Any]) -> bool:
    answer = input(
        f"No exact match for '{name}'. Use {record['Forename']} {record['Surname']} "
        f"({record['school_id']}, {record['classname']})? [y/N]: "
    ).strip().lower()
    return answer in {"y", "yes"}


def filter_master_by_class(master_records: list[dict[str, Any]], classname: str | None) -> list[dict[str, Any]]:
    if not classname:
        return list(master_records)
    target = normalize_classname(classname)
    return [record for record in master_records if normalize_classname(record.get("classname")) == target]


def student_answer_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value)


def numeric_mark(value: Any) -> int | float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    if not text:
        return None
    try:
        number = float(text)
        return int(number) if number.is_integer() else number
    except (ValueError, TypeError):
        return None


def _student_id_column_is_integer(connection: sqlite3.Connection) -> bool:
    row = connection.execute("SELECT type FROM pragma_table_info('Student') WHERE name='student_id'").fetchone()
    return bool(row and "INT" in str(row[0]).upper())


def migrate_integer_student_ids(connection: sqlite3.Connection) -> None:
    tables = {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    if "Student" not in tables:
        return
    if not _student_id_column_is_integer(connection):
        return

    connection.execute("PRAGMA foreign_keys=OFF")
    connection.execute("ALTER TABLE Student RENAME TO Student_integer_legacy")
    connection.execute("CREATE TABLE Student (student_id TEXT PRIMARY KEY)")
    connection.execute(
        "INSERT INTO Student (student_id) SELECT DISTINCT CAST(student_id AS TEXT) FROM Student_integer_legacy WHERE student_id IS NOT NULL"
    )

    if "TestQuestionMark" in tables:
        mark_columns = {row[1] for row in connection.execute("PRAGMA table_info(TestQuestionMark)")}
        connection.execute("ALTER TABLE TestQuestionMark RENAME TO TestQuestionMark_legacy")
        create_columns = ["student_id TEXT NOT NULL", "question_id INTEGER NOT NULL", "mark_awarded NUMERIC", "PRIMARY KEY (student_id, question_id)", "FOREIGN KEY (student_id) REFERENCES Student(student_id)", "FOREIGN KEY (question_id) REFERENCES TestQuestion(question_id)"]
        if "student_answer" in mark_columns:
            create_columns.insert(3, "student_answer TEXT")
        connection.execute(
            "CREATE TABLE TestQuestionMark (" + ", ".join(create_columns) + ")"
        )
        if "student_answer" in mark_columns:
            connection.execute(
                "INSERT OR IGNORE INTO TestQuestionMark (student_id, question_id, mark_awarded, student_answer) "
                "SELECT CAST(student_id AS TEXT), question_id, mark_awarded, student_answer FROM TestQuestionMark_legacy"
            )
        else:
            connection.execute(
                "INSERT OR IGNORE INTO TestQuestionMark (student_id, question_id, mark_awarded) "
                "SELECT CAST(student_id AS TEXT), question_id, mark_awarded FROM TestQuestionMark_legacy"
            )
        connection.execute("DROP TABLE TestQuestionMark_legacy")
    connection.execute("DROP TABLE Student_integer_legacy")
    connection.execute("PRAGMA foreign_keys=ON")


def ensure_msforms_schema(connection: sqlite3.Connection) -> None:
    connection.execute("PRAGMA foreign_keys=ON")
    connection.executescript("""
    CREATE TABLE IF NOT EXISTS Student (
        student_id TEXT PRIMARY KEY
    );
    CREATE TABLE IF NOT EXISTS Test (
        test_id INTEGER PRIMARY KEY,
        title TEXT NOT NULL,
        taken_on TEXT
    );
    CREATE TABLE IF NOT EXISTS TestQuestion (
        question_id INTEGER PRIMARY KEY,
        test_id INTEGER NOT NULL,
        question_label TEXT NOT NULL,
        display_order INTEGER,
        max_mark NUMERIC,
        FOREIGN KEY (test_id) REFERENCES Test(test_id)
    );
    CREATE TABLE IF NOT EXISTS TestQuestionMark (
        student_id TEXT NOT NULL,
        question_id INTEGER NOT NULL,
        mark_awarded NUMERIC,
        student_answer TEXT,
        PRIMARY KEY (student_id, question_id),
        FOREIGN KEY (student_id) REFERENCES Student(student_id),
        FOREIGN KEY (question_id) REFERENCES TestQuestion(question_id)
    );
    """)
    if "taken_on" not in {row[1] for row in connection.execute("PRAGMA table_info(Test)")}:
        connection.execute("ALTER TABLE Test ADD COLUMN taken_on TEXT")  # ISO date the test was sat


def import_msforms_test(
    forms_path: Path | None = None,
    master_records: list[dict[str, object]] | None = None,
) -> dict[str, object]:
    if not DB_PATH.exists():
        ensure_database()

    forms_path = forms_path or SELECTED_FILE
    if forms_path is None:
        folder = MSFORMS_IMPORT_DIR
        folder.mkdir(parents=True, exist_ok=True)
        files = spreadsheet_files(folder)
        if not files:
            raise FileNotFoundError(f"No .xlsx exports found in {folder}")
        selected = choose_one(files)
        if selected is None:
            raise SystemExit("Import cancelled")
        forms_path = selected
    else:
        forms_path = Path(forms_path)

    if not forms_path.exists():
        raise FileNotFoundError(f"Forms workbook not found: {forms_path}")

    if master_records is None:
        master_records = read_master_from_db()

    headings, responses, forms_mapping = read_forms(forms_path)
    name_heading = headings[forms_mapping["Name"]]
    points_heading = headings[forms_mapping["Total points"]]
    completion_heading = headings[forms_mapping["Completion time"]]

    class_name = confirm_quiz_classname(forms_path)
    if class_name is None:
        raise SystemExit("Import cancelled")
    filtered_master = filter_master_by_class(master_records, class_name)
    if not filtered_master:
        raise ValueError(f"No students in the database for class '{class_name}'")

    questions = extract_test_questions(headings)
    if not questions:
        raise ValueError("No Microsoft Forms questions found")

    # Compute max_mark from numeric awarded values and retain answer columns.
    for question in questions:
        numeric_values = [
            numeric_mark(row.get(question["points_column"]))
            for row in responses
        ]
        numeric_values = [value for value in numeric_values if value is not None]
        question["max_mark"] = max(numeric_values) if numeric_values else 0

    test_title = extract_quiz_name(forms_path)

    # Pass 1: exact name matches.
    matched: list[tuple[dict[str, Any], str | None]] = [
        (response, match_forms_name(response.get(name_heading), filtered_master))
        for response in responses
    ]
    # Pass 2: for the rest, link the only student whose name parts match; failing that,
    # offer the closest unmatched student in the class for confirmation.
    taken = {school_id for _, school_id in matched if school_id}
    resolved: list[tuple[dict[str, Any], str | None]] = []
    unmatched: list[str] = []
    auto_linked: list[str] = []
    needs_confirmation = False
    linked: dict[str, str] = {}  # repeat submissions under the same name follow the first
    for response, school_id in matched:
        name_value = response.get(name_heading)
        if not school_id:
            school_id = linked.get(_name_key(name_value))
        if not school_id:
            record = auto_forms_match(name_value, filtered_master, exclude=taken)
            if record:
                auto_linked.append(f"{name_value} -> {record['Forename']} {record['Surname']} ({record['school_id']})")
            else:
                suggestion = suggest_forms_match(name_value, filtered_master, exclude=taken)
                if suggestion and AUTO_MODE:
                    needs_confirmation = True
                    print(f"Needs confirmation: '{name_value}' may be {suggestion['Forename']} {suggestion['Surname']}")
                elif suggestion and confirm_fuzzy_match(name_value, suggestion):
                    record = suggestion
            if record:
                school_id = school_id_text(record["school_id"])
                taken.add(school_id)
                linked[_name_key(name_value)] = school_id
        if not school_id:
            unmatched.append(str(name_value or "").strip() or "(blank name)")
        resolved.append((response, school_id))

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for response, school_id in resolved:
        if school_id:
            grouped[school_id].append({
                **response,
                "Completion time": response.get(completion_heading),
            })

    selected_by_student: dict[str, dict[str, Any]] = {}
    for school_id, submissions in grouped.items():
        selected = choose_submission(submissions)
        if selected is not None:
            selected_by_student[school_id] = selected

    connection = sqlite3.connect(DB_PATH)
    try:
        connection.execute("PRAGMA foreign_keys=ON")
        migrate_integer_student_ids(connection)
        ensure_msforms_schema(connection)

        mark_columns = {row[1] for row in connection.execute("PRAGMA table_info(TestQuestionMark)")}
        if "student_answer" not in mark_columns:
            connection.execute("ALTER TABLE TestQuestionMark ADD COLUMN student_answer TEXT")

        connection.execute("BEGIN")
        existing_test = connection.execute(
            "SELECT test_id FROM Test WHERE LOWER(TRIM(title))=?",
            (test_title.strip().casefold(),),
        ).fetchone()
        if existing_test:
            test_id = int(existing_test[0])
            connection.execute("UPDATE Test SET title=? WHERE test_id=?", (test_title, test_id))
        else:
            cursor = connection.execute("INSERT INTO Test (title) VALUES (?)", (test_title,))
            test_id = int(cursor.lastrowid)

        sat = Counter(
            done.date().isoformat() for done in (
                parse_completion_time(submission.get("Completion time")) for submission in selected_by_student.values()
            ) if done
        )
        if sat:  # the day most students did it
            connection.execute("UPDATE Test SET taken_on=? WHERE test_id=?", (sat.most_common(1)[0][0], test_id))

        question_ids: dict[str, int] = {}
        for question in questions:
            label = str(question["label"])
            existing_question = connection.execute(
                "SELECT question_id FROM TestQuestion WHERE test_id=? AND LOWER(TRIM(question_label))=?",
                (test_id, label.strip().casefold()),
            ).fetchone()
            if existing_question:
                question_id = int(existing_question[0])
                connection.execute(
                    "UPDATE TestQuestion SET question_label=?, display_order=?, max_mark=? WHERE question_id=?",
                    (label, question["display_order"], question["max_mark"], question_id),
                )
            else:
                cursor = connection.execute(
                    "INSERT INTO TestQuestion (test_id, question_label, display_order, max_mark) VALUES (?, ?, ?, ?)",
                    (test_id, label, question["display_order"], question["max_mark"]),
                )
                question_id = int(cursor.lastrowid)
            question_ids[label.casefold()] = question_id

        imported_marks = 0
        for school_id, submission in selected_by_student.items():
            connection.execute("INSERT OR IGNORE INTO Student (student_id) VALUES (?)", (school_id,))
            for question in questions:
                mark = numeric_mark(submission.get(question["points_column"]))
                answer = student_answer_text(submission.get(question["answer_column"]))
                question_id = question_ids[str(question["label"]).casefold()]
                connection.execute(
                    "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded, student_answer) "
                    "VALUES (?, ?, ?, ?) "
                    "ON CONFLICT(student_id, question_id) DO UPDATE SET "
                    "mark_awarded=excluded.mark_awarded, student_answer=excluded.student_answer",
                    (school_id, question_id, mark, answer),
                )
                imported_marks += 1

        violations = connection.execute("PRAGMA foreign_key_check").fetchall()
        if violations:
            raise sqlite3.IntegrityError(f"Foreign-key violation detected: {violations[0]}")
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    result = {
        "test_title": test_title,
        "test_id": test_id,
        "question_count": len(questions),
        "imported_students": len(selected_by_student),
        "imported_marks": imported_marks,
        "unmatched": unmatched,
        "auto_linked": auto_linked,
    }
    print(f"Test: {test_title}")
    print(f"Questions: {len(questions)}")
    print(f"Imported students: {len(selected_by_student)}")
    print(f"Imported marks: {imported_marks}")
    if auto_linked:
        print(f"Linked automatically on name parts ({len(auto_linked)}):")
        for line in auto_linked:
            print(f"  - {line}")
    if unmatched:
        print(f"WARNING: {len(unmatched)} response(s) not matched to a student in {class_name} and NOT imported:")
        for name in unmatched:
            print(f"  - {name}")
    if needs_confirmation:
        print("File left in place: import it from MS Forms to confirm the names above.")
    elif selected_by_student and forms_path.parent == MSFORMS_IMPORT_DIR:
        move_to_processed(forms_path)
    return result


# ---------------------------------------------------------------------------
# Menus and menu codes
#
# Every menu entry has a unique, stable, hierarchical code that mirrors its
# place in the menu tree, e.g. studentsisdata.export.currentteacher.sheetperclass.
# Codes can be typed at any menu prompt instead of the number, or passed on the
# command line to run an entry directly:
#
#     python app.py studenttestdata.import.msforms --teacher MZP
#     python app.py --list
#
# An entry that opens a submenu uses the submenu's code.
# ---------------------------------------------------------------------------

# menu code -> (title, [(entry code, label), ...], quit label)
# Labels may use {teacher}, {dev} and {debug}.
MENUS: dict[str, tuple[str, list[tuple[str, str]], str]] = {
    "main": (
        "Markbook SQLite Menu",
        [
            ("studentsisdata", "Student SIS Data"),
            ("studenttestdata", "Student Test Data"),
            ("config", "Config/Init"),
            ("imports.processall", "Process all imports"),
            ("student", "Student"),
            ("web.start", "Start web interface"),
        ],
        "Exit",
    ),
    "studentsisdata": (
        "Student SIS Data",
        [("studentsisdata.import", "Import"), ("studentsisdata.export", "Export")],
        "Back",
    ),
    "studentsisdata.import": (
        "Student SIS Data > Import",
        [("studentsisdata.import.markbook", "From Markbook")],
        "Back",
    ),
    "studentsisdata.export": (
        "Student SIS Data > Export",
        [
            ("studentsisdata.export.allteachers", "All Teachers"),
            ("studentsisdata.export.currentteacher", "Current Teacher{teacher}"),
        ],
        "Back",
    ),
    "studentsisdata.export.allteachers": (
        "Student SIS Data > Export > All Teachers",
        [
            ("studentsisdata.export.allteachers.singlesheet", "Single Sheet for all Classes"),
            ("studentsisdata.export.allteachers.sheetperclass", "Sheet per Class"),
        ],
        "Back",
    ),
    "studentsisdata.export.currentteacher": (
        "Student SIS Data > Export > Current Teacher{teacher}",
        [
            ("studentsisdata.export.currentteacher.singlesheet", "Single Sheet for all Classes"),
            ("studentsisdata.export.currentteacher.sheetperclass", "Sheet per Class"),
        ],
        "Back",
    ),
    "studenttestdata": (
        "Student Test Data",
        [("studenttestdata.import", "Import"), ("studenttestdata.export", "Export")],
        "Back",
    ),
    "studenttestdata.import": (
        "Student Test Data > Import",
        [
            ("studenttestdata.import.msforms", "From MSForms"),
            ("studenttestdata.import.custom", "From Custom"),
        ],
        "Back",
    ),
    "studenttestdata.export": (
        "Student Test Data > Export",
        [
            ("studenttestdata.export.studentandbyquestiontestdata", "Export student and test data by question"),
            ("studenttestdata.export.studentcollated", "Export collated results (one row per student)"),
            ("studenttestdata.export.testtemplate", "Test Data sheet for a class"),
        ],
        "Back",
    ),
    "student": (
        "Student",
        [
            ("student.namegame", "Student Data"),
            ("student.observations", "Observations"),
            ("student.report", "Report"),
            ("student.testreport", "Test Report"),
        ],
        "Back",
    ),
    "config.db": (
        "Config/Init > DB Management",
        [
            ("config.db.init", "Initialise database"),
            ("config.db.summary", "Database summary"),
            ("config.db.exportzip", "Export to Zip"),
            ("config.db.restore", "Restore from Zip"),
            ("config.db.clearclass", "Clear Class"),
            ("config.db.clear", "Clear All"),
            ("config.db.deletetest", "Delete one test"),
            ("config.db.renameclass", "Rename class"),
            ("config.db.migrateupdates", "Migrate Updates to Creates"),
            ("config.db.markdelete", "Mark student DELETE"),
            ("config.db.restorestudent", "Restore DELETE-marked student"),
            ("config.db.purgedeleted", "Delete all DELETE-tagged records"),
            ("config.db.rollover", "End-of-year rollover"),
            ("config.db.compact", "Check and compact"),
        ],
        "Back",
    ),
    "config.init": (
        "Config/Init > Init (optional)",
        [("config.init.teacher", "Set Active Teacher Name")],
        "Back",
    ),
    "config": (
        "Config/Init",
        [
            ("config.db", "DB Management"),
            ("config.ancillary", "DB Ancillary Data"),
            ("config.mode.dev", "DEV mode [{dev}]"),
            ("config.mode.debug", "DEBUG mode [{debug}]"),
            ("config.init", "Init"),
        ],
        "Back",
    ),
}

for _flag in ("dev", "debug"):
    MENUS[f"config.mode.{_flag}"] = (
        f"Config > {_flag.upper()} mode",
        [(f"config.mode.{_flag}.on", "On"), (f"config.mode.{_flag}.off", "Off")],
        "Back",
    )

# What each entry does, shown at the bottom of the web page.
DESCRIPTIONS: dict[str, str] = {
    "studentsisdata": "Import student records from your markbook, or export them to Excel.",
    "studentsisdata.import": "Bring student records into the database.",
    "studentsisdata.import.markbook": "Read a markbook workbook (one sheet per class, with photos) into the database for the active teacher.",
    "studentsisdata.export": "Save student records to Excel, with photos.",
    "studentsisdata.export.allteachers": "Export the records of every teacher's students.",
    "studentsisdata.export.allteachers.singlesheet": "All teachers' students on one sheet.",
    "studentsisdata.export.allteachers.sheetperclass": "All teachers' students, one sheet for each class.",
    "studentsisdata.export.currentteacher": "Export only the active teacher's students.",
    "studentsisdata.export.currentteacher.singlesheet": "The active teacher's students on one sheet.",
    "studentsisdata.export.currentteacher.sheetperclass": "The active teacher's students, one sheet for each class.",
    "studenttestdata": "Import test results, or export them to Excel.",
    "studenttestdata.import": "Bring test results into the database. Import student details first so names can be matched.",
    "studenttestdata.import.msforms": "Read a Microsoft Forms results export. The class is taken from the file name.",
    "studenttestdata.import.custom": "Read test marks from a workbook laid out like the custom template.",
    "studenttestdata.export": "Save test results to Excel.",
    "studenttestdata.export.studentandbyquestiontestdata": "Every student's mark and answer for every question, one row for each.",
    "studenttestdata.export.studentcollated": "One row for each student, with a total mark for each test.",
    "studenttestdata.export.testtemplate": "A sheet listing one class, ready to fill in with marks and import as a custom test.",
    "config.init": "Optional set-up for this session.",
    "config.init.teacher": "Choose the active teacher for imports and exports. Applies until the program is closed.",
    "config": "Choose the teacher, look after the database and change program settings.",
    "config.ancillary": "Choose the student table columns that Student Data shows as ancillary data. Saved in config.json.",
    "config.db.init": "Create the database and its tables if they do not exist.",
    "config.db": "Look after the database: set up, clear, tidy and back up.",
    "config.db.summary": "Count the student records, tests and observations in the database. Changes nothing.",
    "config.db.restore": "Replace the whole database with one saved in a backup zip. The current one is backed up first.",
    "config.db.restorestudent": "Remove the DELETE mark from one student's record.",
    "config.db.deletetest": "Delete one test and its marks, after confirmation and a backup.",
    "config.db.renameclass": "Change the name of one of the active teacher's classes. Use the same name in the markbook you import next.",
    "config.db.rollover": "Back up, then clear all student records, preferred names, test results and observations. You must type ROLLOVER.",
    "config.db.compact": "Check the database for damage and, if it is sound, shrink the file.",
    "config.db.clearclass": "Delete the student records of one of the active teacher's classes, after confirmation.",
    "config.db.clear": "Delete ALL student records, every class and teacher, after confirmation. Test results and observations are kept.",
    "config.db.exportzip": "Save the whole database, with a CSV of each table, to a zip file in the backups folder.",
    "config.mode.dev": "DEV mode leaves imported files where they are instead of moving them to 'processed'.",
    "config.mode.dev.on": "Leave imported files where they are.",
    "config.mode.dev.off": "Move imported files to the 'processed' folder.",
    "config.mode.debug": "DEBUG mode prints extra detail while working.",
    "config.mode.debug.on": "Show extra detail in the output.",
    "config.mode.debug.off": "Show normal output only.",
    "config.db.markdelete": "Mark one student's record DELETE, by number, teacher and class.",
    "config.db.purgedeleted": "Permanently remove every record marked DELETE, after confirmation.",
    "config.db.migrateupdates": "Change the active teacher's UPDATE records back to CREATE, after confirmation.",
    "imports.processall": "Import every waiting file (students first, then tests) without asking questions. Doubtful test names are left for you.",
    "web.start": "Open this menu as a web page.",
    "student.report": "A one-page report on a student: test scores and observations over time.",
    "student.testreport": "A student's tests question by question: marks, answers and class averages. Filter by teacher, class and test.",
    "student.observations": "Record comments and percentage ratings about a student.",
    "student": "Activities about your students.",
    "student.namegame": "Flashcards to learn names, and where to record a student's preferred name and phonetic spelling. Filter by teacher and class.",
}

# Until a teacher is chosen, only these entries can be selected or run.
SELECTED_FILE: Path | None = None  # set only while run_entry runs an action for a chosen file
SELECTED_OPTIONS: dict[str, str] = {}  # likewise, the answers from a form on the web page

PRE_TEACHER_CODES = {"config", "config.init", "config.init.teacher", "web.start"}  # the web UI can set the teacher itself

# Leaf code -> name of the module-level function that runs it. Names are looked
# up when the entry runs, so the functions can be defined anywhere in this file.
ACTIONS: dict[str, str] = {
    "config.init.teacher": "select_teacher",
    "web.start": "start_web_interface",
    "student.namegame": "action_name_game",
    "student.observations": "action_observations",
    "student.report": "action_report",
    "student.testreport": "action_test_report",
    "imports.processall": "process_all_imports",
    "studentsisdata.import.markbook": "import_selected_workbooks",
    "studentsisdata.export.allteachers.singlesheet": "action_export_all_rows",
    "studentsisdata.export.allteachers.sheetperclass": "action_export_all_classes",
    "studentsisdata.export.currentteacher.singlesheet": "action_export_teacher_rows",
    "studentsisdata.export.currentteacher.sheetperclass": "action_export_teacher_classes",
    "studenttestdata.import.msforms": "import_msforms_test",
    "studenttestdata.import.custom": "import_custom_test",
    "studenttestdata.export.studentandbyquestiontestdata": "action_export_test_data",
    "studenttestdata.export.studentcollated": "action_export_collated",
    "studenttestdata.export.testtemplate": "action_test_template",
    "config.ancillary": "action_ancillary",
    "config.db.init": "action_init_database",
    "config.db.clear": "action_clear_all",
    "config.db.clearclass": "action_clear_class",
    "config.db.exportzip": "action_export_zip",
    "config.db.summary": "action_db_summary",
    "config.db.restore": "action_restore_zip",
    "config.db.restorestudent": "action_restore_student",
    "config.db.deletetest": "action_delete_test",
    "config.db.renameclass": "action_rename_class",
    "config.db.rollover": "action_rollover",
    "config.db.compact": "action_check_compact",
    "config.mode.dev.on": "action_dev_on",
    "config.mode.dev.off": "action_dev_off",
    "config.mode.debug.on": "action_debug_on",
    "config.mode.debug.off": "action_debug_off",
    "config.db.markdelete": "action_mark_student_delete",
    "config.db.purgedeleted": "action_purge_deleted",
    "config.db.migrateupdates": "action_reset_updates",
}


def start_web_interface() -> None:
    """Serve the menu as a web page until Ctrl+C, then return to the menu."""
    # When this file is run as a script it is module '__main__'; make the web app
    # share this module's state (active teacher, config) rather than import a copy.
    sys.modules.setdefault("app", sys.modules[__name__])
    import webapp

    port_text = input("Port [5000]: ").strip() or "5000"
    if not port_text.isdigit() or not 1 <= int(port_text) <= 65535:
        raise ValueError(f"Invalid port: {port_text}")
    try:
        if AUTO_RELOAD:
            # Auto-restart re-runs the program it is in; run the web app on its own
            # so a restart brings back the server, not this menu.
            command = [sys.executable, str(APP_DIR / "webapp.py"), "--port", port_text, "--reload"]
            if ACTIVE_TEACHER:
                command += ["--teacher", ACTIVE_TEACHER]
            subprocess.run(command, check=False)
        else:
            webapp.serve("127.0.0.1", int(port_text))
    except KeyboardInterrupt:
        pass
    print("\nWeb interface stopped.")


def action_export_teacher_rows() -> None:
    folder = STUDENT_EXPORT_DIRS["currentteacher.singlesheet"]
    export_all_rows(ask_export_path(folder / DEFAULT_EXPORT_FILE.name))


def action_export_teacher_classes() -> None:
    folder = STUDENT_EXPORT_DIRS["currentteacher.sheetperclass"]
    export_by_class(ask_export_path(folder / CLASS_EXPORT_FILE.name))


def action_export_all_rows() -> None:
    folder = STUDENT_EXPORT_DIRS["allteachers.singlesheet"]
    output_path = ask_export_path(all_teachers_export_filename(folder / DEFAULT_EXPORT_FILE.name), include_teacher=False)
    export_all_rows(output_path, all_teachers=True)


def action_export_all_classes() -> None:
    folder = STUDENT_EXPORT_DIRS["allteachers.sheetperclass"]
    output_path = ask_export_path(all_teachers_export_filename(folder / CLASS_EXPORT_FILE.name), include_teacher=False)
    export_by_class(output_path, all_teachers=True)


def action_export_test_data() -> None:
    default = next_free_path(TEST_EXPORT_DIR, "test_results_export")
    export_test_data(ask_export_path(default, include_teacher=False))


def action_export_collated() -> None:
    default = next_free_path(COLLATED_EXPORT_DIR, "collated_results")
    export_collated_results(ask_export_path(default, include_teacher=False))


def action_name_game() -> None:
    print("Student Data shows photos, so it is only in the web interface (web.start).")


def action_observations() -> None:
    print("Observations are recorded in the web interface (web.start).")


def action_report() -> None:
    print("Student reports are in the web interface (web.start).")


def action_test_report() -> None:
    print("Test reports are in the web interface (web.start).")


def action_test_template() -> None:
    if not DB_PATH.exists():
        raise FileNotFoundError(f"Database not found: {DB_PATH}")
    connection = sqlite3.connect(DB_PATH)
    try:
        classes = name_game.classes(connection, ACTIVE_TEACHER or "")
        if not classes:
            print(f"No classes found for {ACTIVE_TEACHER}.")
            return
        classname = SELECTED_OPTIONS.get("classname", "")
        if not classname:
            for number, name in enumerate(classes, start=1):
                print(f"  {number}. {name}")
            choice = input("Class number (or q to cancel): ").strip()
            if not choice.isdigit() or not 1 <= int(choice) <= len(classes):
                print("Nothing was saved.")
                return
            classname = classes[int(choice) - 1]
        if classname not in classes:
            raise ValueError(f"{ACTIVE_TEACHER} has no class called {classname}.")
        title = (SELECTED_OPTIONS.get("title") or input("Test name: ")).strip()
        if not title:
            print("A test name is needed. Nothing was saved.")
            return
        students, _ = name_game.students(connection, ACTIVE_TEACHER, classname, require_photo=False)
    finally:
        connection.close()

    stem = re.sub(r"[^\w\- ]+", "_", f"{title}_{classname}").strip(" _") or "test"
    target = SELECTED_FILE or next_free_path(configured_folder("studenttestdata.export.testtemplate"), stem)
    test_template.write(Path(target), title, classname, students)
    print(f"Saved test sheet for {classname} ({len(students)} students): {target}")
    print("Fill in the question labels and max marks on any row and each student's marks, then import it as a custom test.")


def backup_first(reason: str) -> None:
    """Save a backup before something is deleted or overwritten."""
    target = backup.export_zip(DB_PATH, configured_folder("config.db.exportzip"), prefix=f"auto_{reason}")
    print(f"Backup saved to {target}")


def action_db_summary() -> None:
    db_admin.summary(DB_PATH)


def action_delete_test() -> None:
    db_admin.delete_test(DB_PATH, backup_first)


def action_restore_student() -> None:
    db_admin.restore_student(DB_PATH)


def action_rename_class() -> None:
    db_admin.rename_class(DB_PATH, ACTIVE_TEACHER or "", backup_first)


def action_rollover() -> None:
    db_admin.rollover(DB_PATH, backup_first)


def action_check_compact() -> None:
    db_admin.check_and_compact(DB_PATH)


def action_restore_zip() -> None:
    archive = SELECTED_FILE
    if archive is None:
        folder = configured_folder("config.db.exportzip")
        archives = sorted(folder.glob("*.zip"), key=lambda path: path.stat().st_mtime, reverse=True) if folder.is_dir() else []
        if not archives:
            print(f"No backup zips found in {folder}")
            return
        for number, path in enumerate(archives, start=1):
            print(f"  {number}. {path.name}")
        choice = input("Backup number to restore (or q to cancel): ").strip()
        if not choice.isdigit() or not 1 <= int(choice) <= len(archives):
            print("Nothing was changed.")
            return
        archive = archives[int(choice) - 1]
    if db_admin.restore_zip(DB_PATH, archive, backup_first):
        ensure_database().close()  # bring an older backup up to the current tables


def action_clear_all() -> None:
    count = count_rows() if DB_PATH.exists() else 0
    if not count:
        print("There are no student records to clear.")
        return
    answer = input(f"Delete ALL {count} student record(s), every class and teacher? [y/N]: ").strip().lower()
    if answer in {"y", "yes"}:
        backup_first("clearall")
        clear_database()
    else:
        print("Nothing was deleted.")


def action_clear_class() -> None:
    teacher = (ACTIVE_TEACHER or "").strip().upper()
    connection = ensure_database()
    try:
        classes = connection.execute(
            "SELECT classname, COUNT(*) FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? "
            "GROUP BY classname ORDER BY classname",
            (teacher,),
        ).fetchall()
        if not classes:
            print(f"No classes found for {teacher}.")
            return
        for number, (classname, count) in enumerate(classes, start=1):
            print(f"  {number}. {classname} ({count} record(s))")
        choice = input("Class number to clear (or q to cancel): ").strip()
        if not choice.isdigit() or not 1 <= int(choice) <= len(classes):
            print("Nothing was deleted.")
            return
        classname, count = classes[int(choice) - 1]
        answer = input(f"Delete {count} record(s) of class {classname} for {teacher}? [y/N]: ").strip().lower()
        if answer not in {"y", "yes"}:
            print("Nothing was deleted.")
            return
        backup_first("clearclass")
        with connection:
            deleted = connection.execute(
                "DELETE FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? AND classname=?", (teacher, classname)
            ).rowcount
        print(f"Deleted {deleted} record(s) of class {classname}.")
    finally:
        connection.close()


def action_export_zip() -> None:
    target = backup.export_zip(DB_PATH, configured_folder("config.db.exportzip"))
    print(f"Database exported to {target}")


def action_init_database() -> None:
    ensure_database()
    print(f"Database ready: {DB_PATH}")


def action_ancillary() -> None:
    connection = ensure_database()
    try:
        available = [column["name"] for column in ancillary.columns(connection)]
    finally:
        connection.close()
    current = ancillary_columns()
    names = available + [name for name in current if name not in available]
    if not names:
        print("No student records yet. Import a markbook first.")
        return
    chosen = set(current)
    while True:
        for number, name in enumerate(names, start=1):
            print(f"  {number}. [{'x' if name in chosen else ' '}] {name}")
        answer = input("Numbers to switch on or off, e.g. 3,5 (s to save, q to cancel): ").strip().lower()
        if answer == "q":
            print("Nothing was changed.")
            return
        if answer == "s":
            columns = ancillary.in_order(list(chosen), current, names)
            save_config_value("ancillary_columns", columns)
            print(f"Saved {len(columns)} ancillary column(s) to {CONFIG_PATH}")
            return
        picks = answer.replace(",", " ").split()
        if not picks or not all(p.isdigit() and 1 <= int(p) <= len(names) for p in picks):
            print("Invalid selection.")
            continue
        chosen ^= {names[int(p) - 1] for p in picks}


def action_dev_on() -> None:
    set_config_flag("DEV", True)


def action_dev_off() -> None:
    set_config_flag("DEV", False)


def action_debug_on() -> None:
    set_config_flag("DEBUG", True)


def action_debug_off() -> None:
    set_config_flag("DEBUG", False)


def action_mark_student_delete() -> None:
    student_pk = input("Student number: ").strip()
    teacher_name = input("Teacher initials: ").strip()
    class_name = input("Class name: ").strip()
    if not (student_pk and teacher_name and class_name):
        return
    student, teacher, classname = compound_key(student_pk, teacher_name, class_name)
    connection = sqlite3.connect(DB_PATH)
    try:
        cursor = connection.execute(
            "UPDATE markbook_rows SET deleted_at=?, status='DELETE' WHERE school_id=? AND teachers_name=? AND classname=?",
            (datetime.now(UTC).isoformat(timespec="seconds"), student, teacher, classname),
        )
        connection.commit()
        print(f"Marked {cursor.rowcount} row(s) DELETE.")
    finally:
        connection.close()


def action_purge_deleted() -> None:
    connection = sqlite3.connect(DB_PATH)
    try:
        delete_count = connection.execute(
            "SELECT COUNT(*) FROM markbook_rows WHERE status='DELETE'"
        ).fetchone()[0]
    finally:
        connection.close()

    if delete_count == 0:
        print("No status=DELETE students found.")
        return
    confirmation = input(
        f"Permanently delete {delete_count} status=DELETE student row(s)? [y/N]: "
    ).strip().lower()
    if confirmation in {"y", "yes"}:
        backup_first("purge")
        print(f"Permanently deleted {purge_deleted_rows()} student row(s).")
    else:
        print("Purge cancelled.")


def action_reset_updates() -> None:
    if not ACTIVE_TEACHER:
        print("No active teacher selected.")
        return
    connection = sqlite3.connect(DB_PATH)
    try:
        update_count = connection.execute(
            "SELECT COUNT(*) FROM markbook_rows "
            "WHERE status='UPDATE' AND UPPER(TRIM(teachers_name))=?",
            (ACTIVE_TEACHER.upper(),),
        ).fetchone()[0]
    finally:
        connection.close()

    if update_count == 0:
        print(f"No status=UPDATE students found for {ACTIVE_TEACHER}.")
        return
    confirmation = input(
        f"Change {update_count} status=UPDATE row(s) for {ACTIVE_TEACHER} to CREATE? [y/N]: "
    ).strip().lower()
    if confirmation in {"y", "yes"}:
        backup_first("migrate")
        reset_count = reset_update_statuses_to_create()
        print(f"Changed {reset_count} row(s) to CREATE for {ACTIVE_TEACHER}.")
    else:
        print("Status reset cancelled.")


def render_label(label: str, listing: bool = False) -> str:
    """Fill in {teacher}/{dev}/{debug}; with listing=True drop the dynamic parts."""
    if listing:
        return label.format(teacher="", dev="", debug="").replace(" []", "")
    return label.format(
        teacher=f" ({ACTIVE_TEACHER})" if ACTIVE_TEACHER else "",
        dev="ON" if DEV else "OFF",
        debug="ON" if DEBUG else "OFF",
    )


def visible_entries(menu_code: str) -> list[tuple[str, str]]:
    entries = MENUS[menu_code][1]
    if ACTIVE_TEACHER:
        return entries
    return [entry for entry in entries if entry[0] in PRE_TEACHER_CODES]


def all_menu_codes() -> list[tuple[str, str]]:
    """Every code with its menu path, in menu order (for --list)."""
    result: list[tuple[str, str]] = []

    def walk(menu_code: str, path: str) -> None:
        for code, label in MENUS[menu_code][1]:
            full = (path + " > " if path else "") + render_label(label, listing=True)
            result.append((code, full))
            if code in MENUS:
                walk(code, full)

    walk("main", "")
    return result


def run_entry(code: str, selected_file: Path | None = None, options: dict[str, str] | None = None) -> None:
    """Run one menu entry by code: a submenu or a leaf action.

    selected_file is a file already chosen by the caller (the web page); imports
    read it and exports write to it without asking for one.
    """
    global SELECTED_FILE, SELECTED_OPTIONS
    code = current_code(code)
    if not ACTIVE_TEACHER and code not in PRE_TEACHER_CODES:
        raise RuntimeError("No active teacher selected. Run 'config.init.teacher' first (or pass --teacher).")
    if code in ACTIONS:
        SELECTED_FILE, SELECTED_OPTIONS = selected_file, options or {}
        try:
            globals()[ACTIONS[code]]()
        finally:
            SELECTED_FILE, SELECTED_OPTIONS = None, {}
    elif code in MENUS:
        run_menu(code)
    else:
        raise ValueError(f"Unknown menu code: {code}")


def run_menu(menu_code: str) -> None:
    title, _, quit_label = MENUS[menu_code]
    while True:
        entries = visible_entries(menu_code)
        codes = [code for code, _ in entries]
        if menu_code == "main":
            print(f"\n=== {title} — Teacher: {ACTIVE_TEACHER or 'Not selected'} ===")
        else:
            print(f"\n=== {render_label(title)} ===")
        if menu_code == "config":
            print_active_teacher()
        for number, (code, label) in enumerate(entries, start=1):
            print(f"{number}. {render_label(label)} [{code}]")
        print(f"q. {quit_label}")

        choice = input("Select an option (number or code): ").strip().lower()
        if choice.isdigit() and 1 <= int(choice) <= len(codes):
            choice = codes[int(choice) - 1]
        try:
            if choice == "q":
                if menu_code == "main":
                    print("Goodbye.")
                return
            if choice in codes:
                run_entry(choice)
            else:
                print("Invalid menu option.")
        except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
            print(f"Error: {exc}")


def main(argv: list[str] | None = None) -> int:
    import argparse

    parser = argparse.ArgumentParser(
        description="Markbook workflow. With no code, opens the interactive menu.",
    )
    parser.add_argument("code", nargs="?", help="menu code to run, e.g. studenttestdata.import.msforms (see --list)")
    parser.add_argument("--list", action="store_true", help="list every menu code and exit")
    parser.add_argument("--teacher", help="active teacher (equivalent to config.init.teacher)")
    args = parser.parse_args(argv)

    if args.list:
        for code, path in all_menu_codes():
            print(f"{code:<56}{path}")
        return 0

    code = args.code.strip().lower() if args.code else None
    if code and code not in MENUS and code not in ACTIONS:
        parser.error(f"unknown menu code {code!r}; use --list to see valid codes")

    global ACTIVE_TEACHER
    if args.teacher:
        matches = [name for name in VALID_TEACHER_NAMES if name.casefold() == args.teacher.strip().casefold()]
        if not matches:
            parser.error(f"unknown teacher {args.teacher!r}; valid: {', '.join(VALID_TEACHER_NAMES)}")
        ACTIVE_TEACHER = matches[0]

    try:
        if code is None or code == "main":
            menu()
        else:
            ensure_database().close()
            run_entry(code)
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
        return 130
    except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
        print(f"Error: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
