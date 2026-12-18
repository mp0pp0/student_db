from __future__ import annotations

import hashlib
import json
import math
import sqlite3
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable

KEY_FIELDS = {
    "StudentPK", "SchoolID", "school_id",
    "TeacherCode", "Teacher", "TeacherName", "teachers_name",
    "ClassName", "classname",
}
METADATA_FIELDS = {"id", "classname", "record_date", "source_workbook", "source_sheet", "source_row", "row_data_json", "image_data", "image_mime_type", "image_filename", "image_sha256", "imported_at", "status", "row_hash", "deleted_at", "first_seen_at", "last_updated_at", "_photo_blob", "Photo",
    # added to the exports from student_names; that table is the only place they are kept
    "Preferred Name", "Phonetic Spelling"}


def normalize_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    if isinstance(value, str):
        value = value.strip()
        return None if value == "" else value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    return str(value).strip() or None


def normalize_row(row: dict[str, Any], key_fields: Iterable[str] = ()) -> dict[str, Any]:
    result = {}
    key_fields = set(key_fields)
    for field, value in row.items():
        if field in METADATA_FIELDS:
            continue
        normalized = normalize_value(value)
        if field in key_fields:
            normalized = str(normalized).strip().upper() if normalized is not None else None
        result[field] = normalized
    return result


def diff_rows(existing: dict[str, Any], incoming: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Pure, unit-testable field-level diff. Only data fields are compared."""
    changes: dict[str, dict[str, Any]] = {}
    fields = sorted((set(existing) | set(incoming)) - METADATA_FIELDS - KEY_FIELDS)
    for field in fields:
        old = normalize_value(existing.get(field))
        new = normalize_value(incoming.get(field))
        if old != new:
            changes[field] = {"old": old, "new": new}
    return changes


def row_hash(row: dict[str, Any]) -> str:
    normalized = normalize_row(row)
    encoded = json.dumps(normalized, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(encoded.encode("utf-8")).hexdigest()


def compound_key(student_pk: Any, teacher_code: Any, class_name: Any) -> tuple[str, str, str]:
    student = normalize_value(student_pk)
    teacher = normalize_value(teacher_code)
    classname = normalize_value(class_name)
    if student is None:
        raise ValueError("StudentPK is required")
    if teacher is None:
        raise ValueError("TeacherCode is required")
    if classname is None:
        raise ValueError("ClassName is required")
    return (
        str(student).strip().upper(),
        str(teacher).strip().upper(),
        str(classname).strip().upper(),
    )


def get_student_name(row: dict[str, Any]) -> str:
    for field in ("StudentName", "Student Name", "FullName", "Full Name", "Name"):
        value = normalize_value(row.get(field))
        if value:
            return str(value)

    surname = normalize_value(row.get("Surname") or row.get("LastName") or row.get("Last Name"))
    forename = normalize_value(row.get("Forename") or row.get("FirstName") or row.get("First Name") or row.get("GivenName"))
    if surname and forename:
        return f"{forename} {surname}"
    if surname:
        return str(surname)
    if forename:
        return str(forename)
    return "<unknown>"


def merge_duplicate_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Merge duplicate (StudentPK, TeacherCode, ClassName) rows."""
    merged: dict[tuple[str, str, str], dict[str, Any]] = {}

    for row in rows:
        key = compound_key(
            row.get("StudentPK") or row.get("SchoolID") or row.get("school_id"),
            row.get("TeacherCode") or row.get("TeacherName") or row.get("teachers_name"),
            row.get("ClassName") or row.get("classname"),
        )
        if key not in merged:
            merged[key] = dict(row)
            continue

        target = merged[key]
        for field, value in row.items():
            normalized = normalize_value(value)
            existing = normalize_value(target.get(field))
            if existing is None and normalized is not None:
                target[field] = normalized
            elif normalized is not None:
                target[field] = normalized

    return list(merged.values())


def validate_incoming_rows(rows: list[dict[str, Any]]) -> None:
    """Validate required three-part compound keys before merging."""
    errors: list[str] = []
    for index, row in enumerate(rows, start=1):
        try:
            compound_key(
                row.get("StudentPK") or row.get("SchoolID") or row.get("school_id"),
                row.get("TeacherCode") or row.get("TeacherName") or row.get("teachers_name"),
                row.get("ClassName") or row.get("classname"),
            )
        except ValueError as exc:
            student_name = get_student_name(row)
            errors.append(f"Row {index}: {exc}; student_name={student_name}")
    if errors:
        raise ValueError("Invalid import batch:\n- " + "\n- ".join(errors))


def ensure_tracking_schema(connection: sqlite3.Connection) -> None:
    connection.executescript("""
    CREATE TABLE IF NOT EXISTS import_batches (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        filename TEXT NOT NULL,
        imported_at TEXT NOT NULL,
        imported_by TEXT,
        created INTEGER NOT NULL DEFAULT 0,
        updated INTEGER NOT NULL DEFAULT 0,
        deleted INTEGER NOT NULL DEFAULT 0,
        unchanged INTEGER NOT NULL DEFAULT 0,
        errors INTEGER NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS student_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        batch_id INTEGER NOT NULL,
        TeacherCode TEXT NOT NULL,
        StudentPK TEXT NOT NULL,
        ClassName TEXT NOT NULL DEFAULT '',
        action TEXT NOT NULL CHECK (action IN ('create','update','delete','restore')),
        changes TEXT NOT NULL,
        created_at TEXT NOT NULL
    );

    CREATE INDEX IF NOT EXISTS idx_student_events_key
        ON student_events(TeacherCode, StudentPK, ClassName, created_at);
    CREATE INDEX IF NOT EXISTS idx_student_events_batch
        ON student_events(batch_id);
    """)

    event_columns = {row[1] for row in connection.execute("PRAGMA table_info(student_events)")}
    if "ClassName" not in event_columns:
        connection.execute("ALTER TABLE student_events ADD COLUMN ClassName TEXT NOT NULL DEFAULT ''")

    existing = {row[1] for row in connection.execute("PRAGMA table_info(markbook_rows)")}
    migrations = {
        "row_hash": "TEXT",
        "deleted_at": "TEXT",
        "first_seen_at": "TEXT",
        "last_updated_at": "TEXT",
    }
    for name, sql_type in migrations.items():
        if name not in existing:
            connection.execute(f"ALTER TABLE markbook_rows ADD COLUMN {name} {sql_type}")


def import_spreadsheet(connection: sqlite3.Connection, filename: str, incoming_rows: list[dict[str, Any]], delete_scope: str = "teacher", force: bool = False, dry_run: bool = False, delete_threshold: float = 20.0) -> dict[str, Any]:
    """Import normalized rows in one transaction and append lifecycle events."""
    if delete_scope not in {"teacher", "all", "none"}:
        raise ValueError("delete_scope must be one of: teacher, all, none")

    validate_incoming_rows(incoming_rows)
    incoming_rows = merge_duplicate_rows(incoming_rows)
    incoming_keys = {
        compound_key(
            row.get("StudentPK") or row.get("SchoolID") or row.get("school_id"),
            row.get("TeacherCode") or row.get("TeacherName") or row.get("teachers_name"),
            row.get("ClassName") or row.get("classname"),
        )
        for row in incoming_rows
    }

    existing_rows = {}
    for record in connection.execute(
        "SELECT id, school_id, teachers_name, classname, row_data_json, row_hash, deleted_at, status, "
        "image_data, image_mime_type, image_filename, image_sha256 FROM markbook_rows"
    ).fetchall():
        key = compound_key(record[1], record[2], record[3])
        try:
            payload = json.loads(record[4]) if record[4] else {}
        except json.JSONDecodeError:
            payload = {}
        existing_rows[key] = {
            "id": record[0], "payload": payload, "row_hash": record[5],
            "deleted_at": record[6], "status": record[7],
            "image_data": record[8], "image_mime_type": record[9],
            "image_filename": record[10], "image_sha256": record[11],
        }

    candidates = []
    incoming_teachers = {key[1] for key in incoming_keys}
    for key in existing_rows:
        if delete_scope == "none":
            continue
        if delete_scope == "teacher" and key[1] not in incoming_teachers:
            continue
        if key not in incoming_keys and not existing_rows[key]["deleted_at"]:
            candidates.append((key, existing_rows[key]))

    delete_percent = len(candidates) * 100.0 / max(len(existing_rows), 1)
    if candidates and delete_percent > delete_threshold and not force:
        raise ValueError(f"Safety check: {len(candidates)} deletes ({delete_percent:.1f}%) exceed the {delete_threshold:.1f}% threshold; pass force=True to override")

    counts = {"created": 0, "updated": 0, "deleted": len(candidates), "unchanged": 0, "errors": 0}
    changes: list[dict[str, Any]] = []

    for row in incoming_rows:
        key = compound_key(
            row.get("StudentPK") or row.get("SchoolID") or row.get("school_id"),
            row.get("TeacherCode") or row.get("TeacherName") or row.get("teachers_name"),
            row.get("ClassName") or row.get("classname"),
        )
        student, teacher, classname = key
        normalized = normalize_row(row, key_fields={"StudentPK", "TeacherCode", "ClassName", "classname", "school_id"})
        new_hash = row_hash(normalized)
        existing = existing_rows.get(key)

        if existing is None:
            counts["created"] += 1
            action, row_changes = "create", normalized
        elif existing["deleted_at"]:
            counts["updated"] += 1
            action, row_changes = "restore", normalized
        else:
            old_payload = existing["payload"]
            old_hash = existing["row_hash"] or row_hash(old_payload)
            image_changed = False
            incoming_image = row.get("image_data")
            if incoming_image is not None:
                image_changed = (
                    incoming_image != existing["image_data"]
                    or row.get("image_mime_type") != existing["image_mime_type"]
                    or row.get("image_filename") != existing["image_filename"]
                    or row.get("image_sha256") != existing["image_sha256"]
                )
            if old_hash == new_hash and not image_changed:
                counts["unchanged"] += 1
                continue
            counts["updated"] += 1
            action, row_changes = "update", diff_rows(old_payload, normalized)
            if image_changed:
                row_changes["Photo"] = {
                    "old": existing["image_filename"],
                    "new": row.get("image_filename"),
                }

        changes.append({
            "StudentPK": student,
            "TeacherCode": teacher,
            "ClassName": classname,
            "action": action,
            "changes": row_changes,
        })

    for key, existing in candidates:
        changes.append({
            "StudentPK": key[0],
            "TeacherCode": key[1],
            "ClassName": key[2],
            "action": "delete",
            "changes": existing["payload"],
        })

    if dry_run:
        return {**counts, "changes": changes}

    started = connection.in_transaction
    if not started:
        connection.execute("BEGIN")
    now = datetime.now().isoformat(timespec="seconds")
    cursor = connection.execute(
        "INSERT INTO import_batches (filename, imported_at, imported_by, created, updated, deleted, unchanged, errors) VALUES (?, ?, NULL, 0, 0, 0, 0, 0)",
        (filename, now),
    )
    batch_id = cursor.lastrowid

    incoming_by_key = {
        compound_key(
            row.get("StudentPK") or row.get("SchoolID") or row.get("school_id"),
            row.get("TeacherCode") or row.get("TeacherName") or row.get("teachers_name"),
            row.get("ClassName") or row.get("classname"),
        ): row
        for row in incoming_rows
    }

    for change in changes:
        key = (change["StudentPK"], change["TeacherCode"], change["ClassName"])
        action = change["action"]
        connection.execute(
            "INSERT INTO student_events (batch_id, TeacherCode, StudentPK, ClassName, action, changes, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (batch_id, key[1], key[0], key[2], action, json.dumps(change["changes"], ensure_ascii=False), now),
        )

        if action in {"create", "restore", "update"}:
            row = incoming_by_key[key]
            new_hash = row_hash(normalize_row(row, key_fields={"StudentPK", "TeacherCode", "ClassName", "classname"}))
            normalized_payload = normalize_row(row)
            existing = existing_rows.get(key)
            if existing:
                incoming_image = row.get("image_data")
                if incoming_image is not None:
                    connection.execute(
                        "UPDATE markbook_rows SET teachers_name=?, school_id=?, classname=?, row_data_json=?, row_hash=?, image_data=?, image_mime_type=?, image_filename=?, image_sha256=?, deleted_at=NULL, status=?, last_updated_at=?, imported_at=? WHERE teachers_name=? AND school_id=? AND classname=?",
                        (key[1], key[0], key[2], json.dumps(normalized_payload, ensure_ascii=False), new_hash,
                         incoming_image, row.get("image_mime_type"), row.get("image_filename"), row.get("image_sha256"),
                         action.upper(), now, now, key[1], key[0], key[2]),
                    )
                else:
                    connection.execute(
                        "UPDATE markbook_rows SET teachers_name=?, school_id=?, classname=?, row_data_json=?, row_hash=?, deleted_at=NULL, status=?, last_updated_at=?, imported_at=? WHERE teachers_name=? AND school_id=? AND classname=?",
                        (key[1], key[0], key[2], json.dumps(normalized_payload, ensure_ascii=False), new_hash, action.upper(), now, now, key[1], key[0], key[2]),
                    )
            else:
                connection.execute(
                    "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, image_data, image_mime_type, image_filename, image_sha256, row_hash, deleted_at, first_seen_at, last_updated_at, imported_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, ?, ?)",
                    (key[0], key[2], key[1], row.get("record_date"), "CREATE", filename, row.get("source_sheet") or "Markbook", row.get("source_row") or 0,
                     json.dumps(normalized_payload, ensure_ascii=False), row.get("image_data"), row.get("image_mime_type"),
                     row.get("image_filename"), row.get("image_sha256"), new_hash, now, now, now),
                )

    for key, existing in candidates:
        connection.execute(
            "UPDATE markbook_rows SET deleted_at=?, status='DELETE', last_updated_at=? WHERE teachers_name=? AND school_id=? AND classname=?",
            (now, now, key[1], key[0], key[2]),
        )

    connection.execute(
        "UPDATE import_batches SET created=?, updated=?, deleted=?, unchanged=?, errors=? WHERE id=?",
        (counts["created"], counts["updated"], counts["deleted"], counts["unchanged"], counts["errors"], batch_id),
    )

    if not started:
        try:
            connection.commit()
        except Exception:
            connection.rollback()
            raise
    return {**counts, "batch_id": batch_id, "changes": changes}


def backfill_row_hashes(connection: sqlite3.Connection) -> int:
    count = 0
    for row in connection.execute("SELECT id, row_data_json FROM markbook_rows WHERE row_hash IS NULL OR row_hash = ''"):
        try:
            payload = json.loads(row[1])
        except (json.JSONDecodeError, TypeError):
            payload = {}
        connection.execute("UPDATE markbook_rows SET row_hash=? WHERE id=?", (row_hash(payload), row[0]))
        count += 1
    return count
