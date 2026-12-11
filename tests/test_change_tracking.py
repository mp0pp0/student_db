import json
import sqlite3

import pytest

from modules.change_tracking import compound_key, diff_rows, ensure_tracking_schema, import_spreadsheet, normalize_value, row_hash


def setup_connection():
    connection = sqlite3.connect(":memory:")
    connection.execute("""
        CREATE TABLE markbook_rows (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            school_id TEXT,
            classname TEXT,
            teachers_name TEXT,
            record_date TEXT,
            status TEXT,
            source_workbook TEXT,
            source_sheet TEXT,
            source_row INTEGER,
            row_data_json TEXT,
            image_data BLOB,
            image_mime_type TEXT,
            image_filename TEXT,
            image_sha256 TEXT,
            imported_at TEXT
        )
    """)
    ensure_tracking_schema(connection)
    return connection


def test_compound_key_keeps_student_teacher_and_class_separate():
    assert compound_key("123", "DFB", "10A") == ("123", "DFB", "10A")
    assert compound_key("123", "DFB", "10A") != compound_key("123", "DFB", "10B")


def test_whitespace_and_empty_values_do_not_change_diff():
    existing = {"Name": "Alice", "Note": None}
    incoming = {"Name": " Alice ", "Note": ""}
    assert diff_rows(existing, incoming) == {}


def test_duplicate_compound_keys_are_merged_as_superset():
    connection = setup_connection()
    rows = [
        {"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Surname": "Smith", "Forename": None},
        {"TeacherCode": " dFb ", "StudentPK": "123", "ClassName": "10A", "Surname": "Smith", "Forename": "Alice", "House": "Red"},
    ]
    result = import_spreadsheet(connection, "test.xlsx", rows, dry_run=True)

    assert result["created"] == 1
    merged = result["changes"][0]["changes"]
    assert merged["Surname"] == "Smith"
    assert merged["Forename"] == "Alice"
    assert merged["House"] == "Red"


def test_create_event_dry_run():
    connection = setup_connection()
    result = import_spreadsheet(
        connection,
        "test.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alice"}],
        dry_run=True,
    )
    assert result["created"] == 1
    assert result["changes"][0]["action"] == "create"


def test_same_student_can_exist_in_two_classes():
    connection = setup_connection()
    rows = [
        {"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alice"},
        {"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10B", "Name": "Alice"},
    ]
    result = import_spreadsheet(connection, "test.xlsx", rows, dry_run=True)
    assert result["created"] == 2


def test_teacher_delete_scope():
    connection = setup_connection()
    connection.execute(
        "INSERT INTO markbook_rows (school_id, teachers_name, classname, row_data_json, imported_at) VALUES (?, ?, ?, ?, ?)",
        ("123", "DFB", "10A", '{"Name":"Alice"}', "2026-01-01"),
    )
    connection.execute(
        "INSERT INTO markbook_rows (school_id, teachers_name, classname, row_data_json, imported_at) VALUES (?, ?, ?, ?, ?)",
        ("999", "MZP", "10B", '{"Name":"Bob"}', "2026-01-01"),
    )
    connection.commit()

    result = import_spreadsheet(
        connection,
        "test.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "456", "ClassName": "10A", "Name": "Carol"}],
        delete_scope="teacher",
        force=True,
        dry_run=True,
    )
    delete_keys = {
        (item["TeacherCode"], item["StudentPK"], item["ClassName"])
        for item in result["changes"] if item["action"] == "delete"
    }
    assert ("DFB", "123", "10A") in delete_keys
    assert ("MZP", "999", "10B") not in delete_keys


def test_delete_safety_threshold():
    connection = setup_connection()
    for student in ("1", "2", "3", "4", "5"):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, teachers_name, classname, row_data_json, imported_at) VALUES (?, ?, ?, ?, ?)",
            (student, "DFB", "10A", '{}', "2026-01-01"),
        )
    connection.commit()
    with pytest.raises(ValueError, match="Safety check"):
        import_spreadsheet(connection, "test.xlsx", [], delete_scope="all", force=False, dry_run=True)


def test_duplicate_key_with_student_name_is_merged():
    connection = setup_connection()
    rows = [
        {"TeacherCode": "MZP", "StudentPK": "1118459953279", "ClassName": "10A", "Surname": "Smith", "Forename": "Alice"},
        {"TeacherCode": "MZP", "StudentPK": "1118459953279", "ClassName": "10A", "Surname": "Smith", "Forename": "Alice", "House": "Red"},
    ]
    result = import_spreadsheet(connection, "test.xlsx", rows, dry_run=True)

    assert result["created"] == 1
    assert len(result["changes"]) == 1


def test_image_is_persisted_on_create():
    connection = setup_connection()
    image_bytes = b"\x89PNG\r\n\x1a\nimage-data"

    import_spreadsheet(
        connection,
        "test.xlsx",
        [{
            "TeacherCode": "DFB",
            "StudentPK": "123",
            "ClassName": "10A",
            "Name": "Alice",
            "image_data": image_bytes,
            "image_mime_type": "image/png",
            "image_filename": "10A_123.png",
            "image_sha256": "abc123",
        }],
        dry_run=False,
    )

    stored = connection.execute(
        "SELECT image_data, image_mime_type, image_filename, image_sha256 "
        "FROM markbook_rows WHERE school_id=?",
        ("123",),
    ).fetchone()

    assert stored == (image_bytes, "image/png", "10A_123.png", "abc123")


def test_image_is_persisted_when_row_data_is_unchanged():
    connection = setup_connection()
    image_bytes = b"\xff\xd8\xffimage-data"
    incoming_row = {
        "TeacherCode": "DFB",
        "StudentPK": "123",
        "ClassName": "10A",
        "Name": "Alice",
        "image_data": image_bytes,
        "image_mime_type": "image/jpeg",
        "image_filename": "10A_123.jpg",
        "image_sha256": "def456",
    }
    existing_payload = {
        "Name": "Alice",
        "TeacherCode": "DFB",
        "StudentPK": "123",
        "ClassName": "10A",
    }
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, teachers_name, classname, row_data_json, imported_at, row_hash) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        ("123", "DFB", "10A", json.dumps(existing_payload), "2026-01-01", row_hash(existing_payload)),
    )
    connection.commit()

    import_spreadsheet(connection, "test.xlsx", [incoming_row], dry_run=False)

    stored = connection.execute(
        "SELECT image_data, image_mime_type, image_filename, image_sha256 "
        "FROM markbook_rows WHERE school_id=?",
        ("123",),
    ).fetchone()

    assert stored == (image_bytes, "image/jpeg", "10A_123.jpg", "def456")


def test_student_changed_teacher_and_class_is_handled_as_move():
    connection = setup_connection()
    old_payload = {
        "StudentPK": "123",
        "TeacherCode": "DFB",
        "ClassName": "10A",
        "Name": "Alice",
    }
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, teachers_name, classname, row_data_json, imported_at, row_hash, status) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (
            "123",
            "DFB",
            "10A",
            json.dumps(old_payload),
            "2026-01-01T00:00:00",
            row_hash(old_payload),
            "CREATE",
        ),
    )
    connection.commit()

    result = import_spreadsheet(
        connection,
        "test.xlsx",
        [{
            "TeacherCode": "MZP",
            "StudentPK": "123",
            "ClassName": "11B",
            "Name": "Alice",
        }],
        delete_scope="all",
        force=True,
    )

    assert result["created"] == 1
    assert result["deleted"] == 1

    old_row = connection.execute(
        "SELECT status, deleted_at FROM markbook_rows "
        "WHERE school_id=? AND teachers_name=? AND classname=?",
        ("123", "DFB", "10A"),
    ).fetchone()
    new_row = connection.execute(
        "SELECT school_id, teachers_name, classname, status, deleted_at "
        "FROM markbook_rows WHERE school_id=? AND teachers_name=? AND classname=?",
        ("123", "MZP", "11B"),
    ).fetchone()

    assert old_row[0] == "DELETE"
    assert old_row[1] is not None
    assert new_row == ("123", "MZP", "11B", "CREATE", None)

    event_actions = connection.execute(
        "SELECT action FROM student_events ORDER BY id"
    ).fetchall()
    assert [action[0] for action in event_actions] == ["create", "delete"]
