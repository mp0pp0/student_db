import io
import json
import sqlite3
from pathlib import Path

from PIL import Image as PILImage

import openpyxl
import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage

import app
from modules import observations
from modules.change_tracking import ensure_tracking_schema, import_spreadsheet


_png_buffer = io.BytesIO()
PILImage.new("RGBA", (1, 1), (255, 0, 0, 255)).save(_png_buffer, format="PNG")
PNG_BYTES = _png_buffer.getvalue()


@pytest.fixture
def isolated_app(tmp_path, monkeypatch):
    db_path = tmp_path / "test.db"
    import_dir = tmp_path / "import"
    markbook_dir = import_dir / "markbook"
    msforms_dir = import_dir / "msforms"
    processed_dir = markbook_dir / "processed"
    export_path = tmp_path / "export.xlsx"
    class_export_path = tmp_path / "classes.xlsx"

    monkeypatch.setattr(app, "DB_PATH", db_path)
    # backups made before deleting must not land in the real Backups folder
    monkeypatch.setitem(app.CONFIG, "folders", {**app.CONFIG.get("folders", {}), "config.db.exportzip": str(tmp_path / "backups"),
                                                "studenttestdata.export.testtemplate": str(tmp_path / "sheets")})
    monkeypatch.setattr(app, "ACTIVE_TEACHER", None)  # isolate from config's active_teacher
    monkeypatch.setattr(app, "MARKBOOK_IMPORT_DIR", markbook_dir)
    monkeypatch.setattr(app, "MSFORMS_IMPORT_DIR", msforms_dir)
    monkeypatch.setattr(app, "TEST_EXPORT_DIR", tmp_path / "test_export")
    monkeypatch.setattr(app, "COLLATED_EXPORT_DIR", tmp_path / "collated")
    monkeypatch.setattr(app, "CUSTOM_IMPORT_DIR", import_dir / "custom")
    monkeypatch.setattr(
        app, "STUDENT_EXPORT_DIRS", {key: tmp_path / "student_export" / key for key in app.STUDENT_EXPORT_DIRS}
    )
    monkeypatch.setattr(app, "DEFAULT_EXPORT_FILE", export_path)
    monkeypatch.setattr(app, "CLASS_EXPORT_FILE", class_export_path)

    app.ensure_database()
    yield {
        "tmp": tmp_path,
        "db": db_path,
        "import": import_dir,
        "markbook": markbook_dir,
        "msforms": msforms_dir,
        "processed": processed_dir,
        "export": export_path,
        "class_export": class_export_path,
    }


def create_workbook(path: Path, rows, sheet_name="10A", with_image=False):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    sheet.append(["SchoolID", "Name", "Date", "Photo"])
    for row in rows:
        sheet.append([row["SchoolID"], row["Name"], row.get("Date", "2026-12-02"), None])
    if with_image:
        image = XLImage(io.BytesIO(PNG_BYTES))
        sheet.add_image(image, "D2")
    workbook.save(path)


def test_database_initialisation_validation_clear_and_count(isolated_app):
    db = isolated_app["db"]
    assert app.count_rows() == 0
    app.validate_database_structure()

    connection = sqlite3.connect(db)
    ensure_tracking_schema(connection)
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    assert app.count_rows() == 1
    app.clear_database()
    assert app.count_rows() == 0


def test_header_discovery_cleaning_and_json_safe():
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([None, "School ID", "Student Name"])
    sheet.append([None, "SchoolID", "Name"])

    header_row, headers = app.find_header_row_and_columns(sheet)
    assert header_row == 2
    assert headers == ["column_1", "SchoolID", "Name"]

    assert app.clean_header("", 2, set()) == "column_2"
    assert app.clean_header("Name", 3, {"Name"}) == "Name_2"
    assert app.json_safe(Path("x")) == Path("x")


def test_workbook_import_create_preview_and_apply(isolated_app):
    workbook_path = isolated_app["tmp"] / "students.xlsx"
    create_workbook(workbook_path, [{"SchoolID": "123", "Name": "Alice"}])

    preview = app.import_workbook(workbook_path, "DFB", dry_run=True)
    assert preview["created"] == 1
    assert app.count_rows() == 0

    result = app.import_workbook(workbook_path, "DFB")
    assert result["created"] == 1
    assert app.count_rows() == 1

    connection = sqlite3.connect(isolated_app["db"])
    record = connection.execute(
        "SELECT school_id, teachers_name, classname, row_data_json FROM markbook_rows"
    ).fetchone()
    connection.close()
    assert record[:3] == ("123", "DFB", "10A")
    assert json.loads(record[3])["Name"] == "Alice"


def test_demo_workbook_is_imported_for_the_demo_teacher_only(isolated_app):
    real = isolated_app["tmp"] / "students.xlsx"
    create_workbook(real, [{"SchoolID": "123", "Name": "Alice"}])
    app.import_workbook(real, "MZP")
    demo = isolated_app["tmp"] / "Demo_Markbook.xlsx"
    create_workbook(demo, [{"SchoolID": "DEMO1", "Name": "Demo"}])

    result = app.import_workbook(demo, "MZP")  # whoever is active, demo data goes to DEMO
    assert (result["created"], result["deleted"]) == (1, 0)
    app.import_workbook(real, "MZP")  # and a real markbook leaves the demo students alone

    connection = sqlite3.connect(isolated_app["db"])
    rows = connection.execute("SELECT school_id, teachers_name, status FROM markbook_rows ORDER BY school_id").fetchall()
    connection.close()
    assert [(r[0], r[1]) for r in rows] == [("123", "MZP"), ("DEMO1", "DEMO")]
    assert all(r[2] != "DELETE" for r in rows)
    assert "DEMO" in app.VALID_TEACHER_NAMES


def test_workbook_import_persists_embedded_image(isolated_app):
    workbook_path = isolated_app["tmp"] / "images.xlsx"
    create_workbook(workbook_path, [{"SchoolID": "123", "Name": "Alice"}], with_image=True)

    app.import_workbook(workbook_path, "DFB")

    connection = sqlite3.connect(isolated_app["db"])
    row = connection.execute(
        "SELECT image_data, image_mime_type, image_filename, image_sha256 FROM markbook_rows"
    ).fetchone()
    connection.close()

    assert row[0] == PNG_BYTES
    assert row[1] == "image/png"
    assert row[2] == "10A_123.png"
    assert len(row[3]) == 64


def test_import_update_restore_delete_and_batch_history(isolated_app):
    connection = sqlite3.connect(isolated_app["db"])
    ensure_tracking_schema(connection)
    result = import_spreadsheet(
        connection,
        "initial.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alice"}],
    )
    assert result["created"] == 1

    result = import_spreadsheet(
        connection,
        "update.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alicia"}],
    )
    assert result["updated"] == 1

    result = import_spreadsheet(
        connection,
        "delete.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "999", "ClassName": "10A", "Name": "Nobody"}],
        delete_scope="teacher", force=True,
    )
    assert result["deleted"] == 1

    result = import_spreadsheet(
        connection,
        "restore.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alicia"}],
        force=True,
    )
    assert result["updated"] == 1

    batch_count = connection.execute("SELECT COUNT(*) FROM import_batches").fetchone()[0]
    event_count = connection.execute("SELECT COUNT(*) FROM student_events").fetchone()[0]
    connection.close()

    assert batch_count == 4
    assert event_count == 6


def test_image_unchanged_row_update_is_saved(isolated_app):
    image_bytes = b"\xff\xd8\xffjpeg-data"
    result = app.ensure_database()
    result.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, image_data, image_mime_type, image_filename, image_sha256, imported_at, row_hash) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "CREATE", "seed.xlsx", "10A", 2,
         '{"Name":"Alice"}', None, None, None, None, "2026-12-02T00:00:00Z", "seed-hash"),
    )
    result.commit()
    result.close()

    connection = sqlite3.connect(isolated_app["db"])
    ensure_tracking_schema(connection)
    payload = {"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alice",
               "image_data": image_bytes, "image_mime_type": "image/jpeg",
               "image_filename": "10A_123.jpg", "image_sha256": "hash"}
    import_spreadsheet(connection, "image.xlsx", [payload])
    connection.close()

    connection = sqlite3.connect(isolated_app["db"])
    stored = connection.execute(
        "SELECT image_data, image_mime_type, image_filename, image_sha256 FROM markbook_rows"
    ).fetchone()
    connection.close()
    assert stored == (image_bytes, "image/jpeg", "10A_123.jpg", "hash")


def test_export_all_rows_and_per_class_with_images(isolated_app):
    connection = sqlite3.connect(isolated_app["db"])
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, image_data, image_mime_type, image_filename, image_sha256, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 2,
         '{"Name":"Alice"}', PNG_BYTES, "image/png", "10A_123.png", "hash", "2026-12-02T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    app.export_all_rows(isolated_app["export"])
    app.export_by_class(isolated_app["class_export"])

    all_workbook = load_workbook(isolated_app["export"])
    all_sheet = all_workbook["Markbook"]
    assert all_sheet.max_row == 2
    headers = [all_sheet.cell(row=1, column=column).value for column in range(1, all_sheet.max_column + 1)]
    assert "Photo" in headers

    class_workbook = load_workbook(isolated_app["class_export"])
    assert "10A" in class_workbook.sheetnames
    assert class_workbook["10A"]["A2"].value == 1


def test_export_empty_database(isolated_app, capsys):
    app.export_all_rows(isolated_app["export"])
    app.export_by_class(isolated_app["class_export"])
    output = capsys.readouterr().out
    assert "No rows in database to export." in output


def test_no_folders_are_created_until_used(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    monkeypatch.setattr("builtins.input", lambda prompt: "q")
    before = {p for p in isolated_app["tmp"].rglob("*") if p.is_dir()}

    app.menu()

    assert {p for p in isolated_app["tmp"].rglob("*") if p.is_dir()} == before
    assert not isolated_app["markbook"].exists()
    assert not isolated_app["processed"].exists()

    app.get_pending_import_files()
    assert isolated_app["markbook"].is_dir()
    assert not isolated_app["processed"].exists()


def test_pending_folder_processing_cancel_and_dev_move(isolated_app, monkeypatch, capsys):
    isolated_app["markbook"].mkdir(parents=True)
    workbook_path = isolated_app["markbook"] / "pending.xlsx"
    create_workbook(workbook_path, [{"SchoolID": "123", "Name": "Alice"}])

    monkeypatch.setattr("builtins.input", lambda prompt: "n")
    app.import_selected_workbooks()
    assert workbook_path.exists()

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    monkeypatch.setattr(app, "DEV", True)
    answers = iter(["1", "n"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))
    app.import_selected_workbooks()

    assert workbook_path.exists()
    assert app.count_rows() == 1


def test_pending_folder_empty(isolated_app, monkeypatch, capsys):
    app.import_selected_workbooks()
    assert "No Excel files waiting" in capsys.readouterr().out


def test_record_and_batch_history(isolated_app, capsys):
    connection = sqlite3.connect(isolated_app["db"])
    ensure_tracking_schema(connection)
    result = import_spreadsheet(
        connection,
        "history.xlsx",
        [{"TeacherCode": "DFB", "StudentPK": "123", "ClassName": "10A", "Name": "Alice"}],
    )
    batch_id = result["batch_id"]
    connection.close()

    app.show_record_history("123", "DFB", "10A")
    app.show_batch_history(batch_id)
    output = capsys.readouterr().out
    assert "CREATE" in output
    assert "batch" in output


def test_mark_student_delete_via_database_flow(isolated_app):
    connection = sqlite3.connect(isolated_app["db"])
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    connection = sqlite3.connect(isolated_app["db"])
    cursor = connection.execute(
        "UPDATE markbook_rows SET deleted_at=?, status='DELETE' WHERE school_id=? AND teachers_name=? AND classname=?",
        ("2026-12-02T00:00:00Z", "123", "DFB", "10A"),
    )
    connection.commit()
    status = connection.execute("SELECT status, deleted_at FROM markbook_rows").fetchone()
    connection.close()

    assert cursor.rowcount == 1
    assert status[0] == "DELETE"


def test_config_toggle_and_save(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "CONFIG_PATH", tmp_path / "config.json")
    monkeypatch.setattr(app, "CONFIG", {"DEV": False, "DEBUG": False})
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr(app, "DEV", False)
    monkeypatch.setattr(app, "DEBUG", False)
    monkeypatch.setattr("builtins.input", lambda prompt: pytest.fail("On/Off must not ask anything"))

    for flag in ("DEV", "DEBUG"):
        for state, value in (("on", True), ("off", False)):
            app.run_entry(f"config.mode.{flag.lower()}.{state}")
            saved = json.loads((tmp_path / "config.json").read_text(encoding="utf-8"))
            assert saved[flag] is value and getattr(app, flag) is value


def test_main_menu_shows_tree_with_codes(isolated_app, monkeypatch, capsys):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr("builtins.input", lambda prompt: "q")

    app.menu()

    output = capsys.readouterr().out
    assert "Markbook SQLite Menu — Teacher: MZP" in output
    assert "1. Student SIS Data [studentsisdata]" in output
    assert "2. Student Test Data [studenttestdata]" in output
    assert "3. Config/Init [config]" in output
    assert "q. Exit" in output


def test_menu_codes_are_unique_and_every_leaf_has_an_action():
    codes = [code for _, entries, _ in app.MENUS.values() for code, _ in entries]
    assert len(codes) == len(set(codes))
    for code in codes:
        assert code in app.MENUS or code in app.ACTIONS
    for code, name in app.ACTIONS.items():
        assert hasattr(app, name), (code, name)


def test_only_init_is_selectable_before_a_teacher_is_chosen(isolated_app, monkeypatch, capsys):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", None)
    answers = iter(["studentsisdata", "q"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    app.menu()

    output = capsys.readouterr().out
    assert "1. Config/Init [config]" in output
    assert "Student SIS Data" not in output
    assert "Invalid menu option." in output


def test_init_menu_sets_teacher_then_unlocks_main_menu(isolated_app, monkeypatch, capsys):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", None)
    answers = iter(["1", "1", "config.init.teacher", "1", "q", "q", "q"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    app.menu()

    assert app.ACTIVE_TEACHER == app.VALID_TEACHER_NAMES[0]
    assert "Goodbye." in capsys.readouterr().out


def test_run_entry_refuses_without_teacher(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", None)
    with pytest.raises(RuntimeError, match="No active teacher"):
        app.run_entry("studenttestdata.import.msforms")


def test_run_entry_by_code_and_current_teacher_label(isolated_app, monkeypatch, capsys):
    calls = []
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr(app, "import_msforms_test", lambda: calls.append("forms"))
    app.run_entry("studenttestdata.import.msforms")
    assert calls == ["forms"]

    monkeypatch.setattr("builtins.input", lambda prompt: "q")
    app.run_entry("studentsisdata.export")
    assert "Current Teacher (MZP) [studentsisdata.export.currentteacher]" in capsys.readouterr().out


def test_submenus_route_by_number_and_code(isolated_app, monkeypatch):
    calls = []
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr(app, "import_selected_workbooks", lambda: calls.append("markbook"))
    monkeypatch.setattr(app, "import_custom_test", lambda: calls.append("custom"))
    # main -> studentsisdata -> import -> markbook ; then studenttestdata -> import -> custom
    answers = iter(["1", "1", "1", "q", "q", "2", "1", "studenttestdata.import.custom", "q", "q", "q"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    app.menu()

    assert calls == ["markbook", "custom"]


def test_export_entries_write_to_menu_named_folders(isolated_app, monkeypatch):
    calls = []
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr(app, "export_all_rows", lambda output_path, **kw: calls.append((output_path, kw)))
    monkeypatch.setattr("builtins.input", lambda prompt: "")

    app.run_entry("studentsisdata.export.currentteacher.singlesheet")
    app.run_entry("studentsisdata.export.allteachers.singlesheet")

    folders = app.STUDENT_EXPORT_DIRS
    assert calls[0][0].parent == folders["currentteacher.singlesheet"]
    assert calls[1][0].parent == folders["allteachers.singlesheet"]
    assert calls[1][1] == {"all_teachers": True}


def test_default_folders_are_named_after_menu_entries():
    assert app.MARKBOOK_IMPORT_DIR.parts[-3:] == ("StudentSISData", "Import", "FromMarkbook")
    assert app.MSFORMS_IMPORT_DIR.parts[-3:] == ("StudentTestData", "Import", "FromMSForms")
    assert app.CUSTOM_IMPORT_DIR.parts[-3:] == ("StudentTestData", "Import", "FromCustom")
    assert app.TEST_EXPORT_DIR.parts[-3:] == ("StudentTestData", "Export", "StudentAndTestData")











def test_invalid_database_structure_and_missing_file(isolated_app, tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "missing.db")
    with pytest.raises(FileExistsError):
        app.validate_database_structure()

    with pytest.raises(FileNotFoundError):
        app.import_workbook(tmp_path / "does-not-exist.xlsx", "DFB")


def test_purge_deleted_rows_only(isolated_app):
    connection = sqlite3.connect(isolated_app["db"])
    connection.executemany(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            ("123", "10A", "DFB", "2026-12-02", "DELETE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
            ("456", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 3, '{"Name":"Bob"}', "2026-12-02T00:00:00Z"),
        ],
    )
    connection.commit()
    connection.close()

    purged = app.purge_deleted_rows()

    connection = sqlite3.connect(isolated_app["db"])
    remaining = connection.execute("SELECT school_id, status FROM markbook_rows").fetchall()
    connection.close()

    assert purged == 1
    assert remaining == [("456", "CREATE")]


def test_purge_menu_requires_confirmation(isolated_app, monkeypatch, capsys):
    connection = sqlite3.connect(isolated_app["db"])
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "DELETE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    answers = iter(["config.db.purgedeleted", "n", "q"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    app.run_menu("config.db")

    connection = sqlite3.connect(isolated_app["db"])
    remaining = connection.execute("SELECT COUNT(*) FROM markbook_rows").fetchone()[0]
    connection.close()

    assert remaining == 1
    assert "Purge cancelled." in capsys.readouterr().out


def test_reset_update_statuses_to_create_is_teacher_scoped(isolated_app, monkeypatch):
    connection = sqlite3.connect(isolated_app["db"])
    connection.executemany(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            ("123", "10A", "DFB", "2026-12-02", "UPDATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
            ("456", "10A", "MZP", "2026-12-02", "UPDATE", "test.xlsx", "10A", 3, '{"Name":"Bob"}', "2026-12-02T00:00:00Z"),
            ("789", "10A", "DFB", "2026-12-02", "DELETE", "test.xlsx", "10A", 4, '{"Name":"Carol"}', "2026-12-02T00:00:00Z"),
        ],
    )
    connection.commit()
    connection.close()

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    reset_count = app.reset_update_statuses_to_create()

    connection = sqlite3.connect(isolated_app["db"])
    statuses = connection.execute(
        "SELECT school_id, status FROM markbook_rows ORDER BY school_id"
    ).fetchall()
    connection.close()

    assert reset_count == 1
    assert statuses == [("123", "CREATE"), ("456", "UPDATE"), ("789", "DELETE")]


def test_reset_status_menu_requires_confirmation(isolated_app, monkeypatch, capsys):
    connection = sqlite3.connect(isolated_app["db"])
    connection.execute(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        ("123", "10A", "DFB", "2026-12-02", "UPDATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    answers = iter(["config.db.migrateupdates", "n", "q"])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))

    app.run_menu("config.db")

    connection = sqlite3.connect(isolated_app["db"])
    status = connection.execute("SELECT status FROM markbook_rows").fetchone()[0]
    connection.close()

    assert status == "UPDATE"
    assert "Status reset cancelled." in capsys.readouterr().out


def test_teacher_export_filename_contains_active_teacher(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")

    all_export = app.teacher_export_filename(Path("ExportedMarkbook.xlsx"))
    class_export = app.teacher_export_filename(Path("ClassExports.xlsx"))

    assert all_export.name == "ExportedMarkbook_DFB.xlsx"
    assert class_export.name == "ClassExports_DFB.xlsx"


def test_export_menu_prompts_for_target_and_routes(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    target = tmp_path / "custom_DFB.xlsx"
    calls = []

    answers = iter([str(target)])
    monkeypatch.setattr("builtins.input", lambda prompt: next(answers))
    monkeypatch.setattr(app, "export_all_rows", lambda output_path: calls.append(output_path))

    app.run_entry("studentsisdata.export.currentteacher.singlesheet")

    assert calls == [target]


def test_export_all_rows_is_teacher_scoped(isolated_app, monkeypatch):
    connection = sqlite3.connect(isolated_app["db"])
    connection.executemany(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            ("123", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
            ("456", "10A", "MZP", "2026-12-02", "CREATE", "test.xlsx", "10A", 3, '{"Name":"Bob"}', "2026-12-02T00:00:00Z"),
        ],
    )
    connection.commit()
    connection.close()

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    target = isolated_app["tmp"] / "DFB_export.xlsx"
    app.export_all_rows(target)

    workbook = load_workbook(target)
    sheet = workbook["Markbook"]
    headers = [sheet.cell(row=1, column=column).value for column in range(1, sheet.max_column + 1)]
    school_id_column = headers.index("school_id") + 1

    assert sheet.max_row == 2
    assert sheet.cell(row=2, column=school_id_column).value == "123"


def test_all_teachers_export_filename_and_unfiltered_rows(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")

    all_default = app.all_teachers_export_filename(Path("ExportedMarkbook.xlsx"))
    assert all_default.name == "ExportedMarkbook_ALL.xlsx"

    connection = sqlite3.connect(isolated_app["db"])
    connection.executemany(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            ("123", "10A", "DFB", "2026-12-02", "CREATE", "test.xlsx", "10A", 2, '{"Name":"Alice"}', "2026-12-02T00:00:00Z"),
            ("456", "10A", "MZP", "2026-12-02", "CREATE", "test.xlsx", "10A", 3, '{"Name":"Bob"}', "2026-12-02T00:00:00Z"),
        ],
    )
    connection.commit()
    connection.close()

    target = isolated_app["tmp"] / "all_teachers.xlsx"
    app.export_all_rows(target, all_teachers=True)

    workbook = load_workbook(target)
    sheet = workbook["Markbook"]
    assert sheet.max_row == 3


def test_import_process_instructions_load_and_apply(monkeypatch):
    instructions = app.load_import_instructions()
    assert instructions["header_marker"] == "SchoolID"

    monkeypatch.setattr(app, "IMPORT_INSTRUCTIONS", {
        "header_marker": "SchoolID",
        "skip_sheets": [],
        "default": {
            "header_row": 1,
            "remove_top_rows": 0,
            "remove_leading_columns": 1,
            "remove_rows": [],
            "remove_columns": [],
            "remove_columns_by_name": ["Photo"],
            "remove_blank_rows": True,
            "skip_blank_school_ids": True,
        },
        "sheets": {},
    })

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "10A"
    sheet.append(["Remove", "SchoolID", "Name", "Photo"])
    sheet.append(["X", "123", "Alice", "photo"])
    sheet.append(["X", None, None, None])

    header_row, headers = app.apply_import_instructions(sheet, "10A")

    assert header_row == 1
    assert "SchoolID" in headers
    assert "Photo" not in headers
    assert sheet.max_column == 2


def test_importtest_workbook_full_lifecycle(isolated_app, tmp_path):
    fixture_path = Path(__file__).with_name("ImportTest.xlsx")
    original_bytes = fixture_path.read_bytes()

    create_path = tmp_path / "ImportTest_create.xlsx"
    update_path = tmp_path / "ImportTest_update.xlsx"
    delete_path = tmp_path / "ImportTest_delete.xlsx"

    try:
        create_path.write_bytes(original_bytes)

        created = app.import_workbook(create_path, "DFB")
        assert created["created"] == 3

        connection = sqlite3.connect(isolated_app["db"])
        rows = connection.execute(
            "SELECT school_id, status, image_filename FROM markbook_rows ORDER BY school_id"
        ).fetchall()
        event_actions = connection.execute(
            "SELECT action FROM student_events ORDER BY id"
        ).fetchall()
        connection.close()

        assert len(rows) == 3
        assert {row[1] for row in rows} == {"CREATE"}
        assert all(row[2] for row in rows)
        assert [action[0] for action in event_actions] == ["create", "create", "create"]

        update_workbook = load_workbook(create_path)
        update_sheet = update_workbook["TEST1"]
        update_sheet["E6"] = "Abramson-UPDATED"
        update_workbook.save(update_path)

        updated = app.import_workbook(update_path, "DFB")
        assert updated["updated"] == 1

        connection = sqlite3.connect(isolated_app["db"])
        updated_row = connection.execute(
            "SELECT status, row_data_json FROM markbook_rows WHERE school_id=?",
            ("0916087344530",),
        ).fetchone()
        event_actions = connection.execute(
            "SELECT action FROM student_events ORDER BY id"
        ).fetchall()
        connection.close()

        assert updated_row[0] == "UPDATE"
        assert json.loads(updated_row[1])["Surname"] == "Abramson-UPDATED"
        assert [action[0] for action in event_actions][-1] == "update"

        delete_workbook = load_workbook(create_path)
        for sheet in delete_workbook.worksheets:
            header_row, headers = app.find_header_row_and_columns(sheet)
            school_id_column = headers.index("SchoolID") + 1
            for row_number in range(header_row + 1, sheet.max_row + 1):
                sheet.cell(row=row_number, column=school_id_column).value = None
        delete_workbook.save(delete_path)

        deleted = app.import_workbook(
            delete_path,
            "DFB",
            delete_scope="all",
            force=True,
        )
        assert deleted["deleted"] == 3

        connection = sqlite3.connect(isolated_app["db"])
        deleted_rows = connection.execute(
            "SELECT status, deleted_at FROM markbook_rows ORDER BY school_id"
        ).fetchall()
        event_actions = connection.execute(
            "SELECT action FROM student_events ORDER BY id"
        ).fetchall()
        connection.close()

        assert len(deleted_rows) == 3
        assert {row[0] for row in deleted_rows} == {"DELETE"}
        assert all(row[1] for row in deleted_rows)
        assert [action[0] for action in event_actions][-3:] == ["delete", "delete", "delete"]

        restored = app.import_workbook(create_path, "DFB")
        assert restored["updated"] == 3

        connection = sqlite3.connect(isolated_app["db"])
        restored_rows = connection.execute(
            "SELECT status, deleted_at FROM markbook_rows ORDER BY school_id"
        ).fetchall()
        event_actions = connection.execute(
            "SELECT action FROM student_events ORDER BY id"
        ).fetchall()
        connection.close()

        assert {row[0] for row in restored_rows} == {"RESTORE"}
        assert all(row[1] is None for row in restored_rows)
        assert [action[0] for action in event_actions][-3:] == ["restore", "restore", "restore"]

    finally:
        fixture_path.write_bytes(original_bytes)


def test_active_teacher_is_read_from_config(monkeypatch):
    monkeypatch.setitem(app.CONFIG, "active_teacher", "mzp")
    assert app.configured_active_teacher() == "MZP"

    monkeypatch.setitem(app.CONFIG, "active_teacher", "")
    assert app.configured_active_teacher() is None

    monkeypatch.setitem(app.CONFIG, "active_teacher", "NOBODY")
    with pytest.raises(ValueError, match="active_teacher"):
        app.configured_active_teacher()


def test_export_filename_is_entered_and_bare_name_goes_to_export_folder(isolated_app, monkeypatch, tmp_path):
    folder = tmp_path / "exports"
    monkeypatch.setattr(app, "TEST_EXPORT_DIR", folder)
    seen = {}
    monkeypatch.setattr(app, "export_test_data", lambda path: seen.setdefault("path", path))
    prompts = []
    monkeypatch.setattr("builtins.input", lambda p="": prompts.append(p) or "my_results")
    app.action_export_test_data()
    assert prompts and "Target filename" in prompts[0]
    assert seen["path"] == folder / "my_results.xlsx"


def _photos_in_cells(path):
    """{(sheet name, cell reference): image bytes} for pictures drawn inside one cell."""
    photos = {}
    for sheet in load_workbook(path).worksheets:
        for image in sheet._images:
            start, end = image.anchor._from, image.anchor.to
            assert (start.row, start.col) == (end.row, end.col), "picture spills out of its cell"
            photos[sheet.title, sheet.cell(start.row + 1, start.col + 1).coordinate] = image._data()
    return photos


@pytest.mark.parametrize("all_teachers", [False, True])
def test_exports_place_each_students_photo_in_their_photo_cell(isolated_app, all_teachers):
    pictures = {}
    for school_id, colour in (("123", "red"), ("456", "blue"), ("789", "green")):
        buffer = io.BytesIO()
        PILImage.new("RGB", (4, 4), colour).save(buffer, format="PNG")
        pictures[school_id] = buffer.getvalue()
    connection = sqlite3.connect(isolated_app["db"])
    for row, (school_id, classname) in enumerate((("123", "10A"), ("456", "10A"), ("789", "10B")), start=2):
        connection.execute(
            "INSERT INTO markbook_rows "
            "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, image_data, image_mime_type, image_filename, image_sha256, imported_at) "
            "VALUES (?, ?, 'DFB', '2026-12-02', 'CREATE', 'test.xlsx', ?, ?, '{}', ?, 'image/png', ?, ?, '2026-12-02T00:00:00Z')",
            (school_id, classname, classname, row, pictures[school_id], f"{school_id}.png", school_id),
        )
    connection.commit()
    connection.close()

    folder = isolated_app["export"].parent
    for export, name in ((app.export_all_rows, "single.xlsx"), (app.export_by_class, "classes.xlsx")):
        path = folder / name
        export(path, teacher_name="DFB", all_teachers=all_teachers)
        photos = _photos_in_cells(path)
        found = {}
        for sheet in load_workbook(path).worksheets:
            headers = [cell.value for cell in sheet[1]]
            id_column, photo_column = headers.index("school_id"), headers.index("Photo")
            for row in sheet.iter_rows(min_row=2):
                found[str(row[id_column].value)] = photos[sheet.title, row[photo_column].coordinate]
        assert found == pictures, name
        assert len(photos) == 3, name

        # and the program can read its own export's photos back in
        sheet = load_workbook(path).worksheets[0]
        read_back = app.images_by_starting_row(sheet)
        first_id = str(sheet.cell(2, [cell.value for cell in sheet[1]].index("school_id") + 1).value)
        assert read_back[2][0]["data"] == pictures[first_id], name


def test_export_by_class_only_includes_the_current_teachers_classes(isolated_app, monkeypatch):
    connection = sqlite3.connect(isolated_app["db"])
    connection.executemany(
        "INSERT INTO markbook_rows "
        "(school_id, classname, teachers_name, record_date, status, source_workbook, source_sheet, source_row, row_data_json, imported_at) "
        "VALUES (?, ?, ?, '2026-12-02', 'CREATE', 'test.xlsx', ?, ?, '{}', '2026-12-02T00:00:00Z')",
        [("123", "10A", "DFB", "10A", 2), ("456", "10B", "MZP", "10B", 2), ("789", "10A", "MZP", "10A", 3)],
    )
    connection.commit()
    connection.close()
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")

    def exported(**options):
        path = isolated_app["export"].parent / "classes.xlsx"
        app.export_by_class(path, **options)
        found = set()
        for sheet in load_workbook(path).worksheets:
            column = [cell.value for cell in sheet[1]].index("school_id")
            found |= {(sheet.title, str(row[column])) for row in sheet.iter_rows(min_row=2, values_only=True)}
        return found

    assert exported() == {("10A", "123")}
    assert exported(all_teachers=True) == {("10A", "123"), ("10A", "789"), ("10B", "456")}


def test_process_all_imports_moves_done_files_and_asks_nothing(isolated_app, monkeypatch, tmp_path, capsys):
    markbook, msforms, custom = (tmp_path / name for name in ("mb", "forms", "cust"))
    for folder in (markbook, msforms, custom):
        folder.mkdir()
    monkeypatch.setattr(app, "MARKBOOK_IMPORT_DIR", markbook)
    monkeypatch.setattr(app, "MSFORMS_IMPORT_DIR", msforms)
    monkeypatch.setattr(app, "CUSTOM_IMPORT_DIR", custom)
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    monkeypatch.setattr(app, "DEV", False)
    monkeypatch.setattr("builtins.input", lambda prompt: pytest.fail(f"asked: {prompt}"))

    def save(path, rows, title="Sheet"):
        workbook = Workbook()
        workbook.active.title = title
        for row in rows:
            workbook.active.append(row)
        workbook.save(path)

    save(markbook / "students.xlsx", [["SchoolID", "Forename", "Surname"], ["1", "Ada", "Lovelace"], ["2", "Alan", "Turing"]], "9B3_Co1_b")
    headings = ["Name", "Total points", "Completion time", "Q1", "Points - Q1"]
    save(msforms / "Loops (9B3_Co1_b).xlsx", [headings, ["Ada Lovelace", 1, "2026-12-02 10:00", "a", 1]])
    save(msforms / "Lists (9B3_Co1_b).xlsx", [headings, ["Allan Turin", 1, "2026-12-02 10:00", "a", 1]])
    (custom / "broken.xlsx").write_bytes(b"not a workbook")
    (custom / "custom_test_template.xlsx").write_bytes(b"not a workbook")

    app.run_entry("imports.processall")

    assert (markbook / "processed" / "students.xlsx").is_file()
    assert (msforms / "processed" / "Loops (9B3_Co1_b).xlsx").is_file()
    assert (msforms / "Lists (9B3_Co1_b).xlsx").is_file()  # a doubtful name waits for a person
    assert (custom / "broken.xlsx").is_file() and (custom / "custom_test_template.xlsx").is_file()
    output = capsys.readouterr().out
    assert "Needs confirmation" in output and "Could not process broken.xlsx" in output
    assert "custom_test_template" not in output
    assert app.AUTO_MODE is False


def test_move_to_processed_never_overwrites_and_respects_dev(monkeypatch, tmp_path):
    monkeypatch.setattr(app, "DEV", False)
    for content in (b"one", b"two"):
        (tmp_path / "a.xlsx").write_bytes(content)
        app.move_to_processed(tmp_path / "a.xlsx")
    assert (tmp_path / "processed" / "a.xlsx").read_bytes() == b"one"
    assert (tmp_path / "processed" / "a_1.xlsx").read_bytes() == b"two"

    monkeypatch.setattr(app, "DEV", True)
    (tmp_path / "b.xlsx").write_bytes(b"x")
    app.move_to_processed(tmp_path / "b.xlsx")
    assert (tmp_path / "b.xlsx").is_file()


def _add_rows(db, rows):
    connection = sqlite3.connect(db)
    connection.executemany(
        "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
        "source_sheet, source_row, row_data_json, imported_at) VALUES (?, ?, ?, 'd', 'CREATE', 'w', ?, ?, '{}', 'now')",
        [(school_id, classname, teacher, classname, number) for number, (school_id, classname, teacher) in enumerate(rows, 2)],
    )
    connection.commit()
    connection.close()


def _count(db):
    connection = sqlite3.connect(db)
    try:
        return connection.execute("SELECT COUNT(*) FROM markbook_rows").fetchone()[0]
    finally:
        connection.close()


def test_clear_class_and_clear_all_ask_first(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    _add_rows(isolated_app["db"], [("1", "10A", "DFB"), ("2", "10B", "DFB"), ("3", "10A", "MZP")])

    def run(code, *answers):
        replies = iter(answers)
        monkeypatch.setattr("builtins.input", lambda prompt: next(replies))
        app.run_entry(code)
        return _count(isolated_app["db"])

    assert run("config.db.clearclass", "1", "n") == 3
    assert run("config.db.clearclass", "q") == 3
    assert run("config.db.clearclass", "1", "y") == 2  # DFB's 10A only; MZP's 10A stays
    assert run("config.db.clear", "n") == 2
    assert run("config.db.clear", "y") == 0


def test_export_zip_holds_the_database_and_a_csv_per_table(isolated_app, monkeypatch, tmp_path):
    import csv
    import zipfile

    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    monkeypatch.setitem(app.CONFIG, "folders", {"config.db.exportzip": str(tmp_path / "backups")})
    _add_rows(isolated_app["db"], [("1", "=10A", "DFB")])

    app.run_entry("config.db.exportzip")
    app.run_entry("config.db.exportzip")

    archives = sorted((tmp_path / "backups").glob("*.zip"))
    assert len(archives) == 2  # never overwritten
    with zipfile.ZipFile(archives[0]) as archive:
        assert Path(isolated_app["db"]).name in archive.namelist()
        rows = list(csv.DictReader(archive.read("csv/markbook_rows.csv").decode("utf-8-sig").splitlines()))
        archive.extract(Path(isolated_app["db"]).name, tmp_path / "out")
    assert rows[0]["school_id"] == "1" and rows[0]["classname"] == "'=10A"
    assert _count(tmp_path / "out" / Path(isolated_app["db"]).name) == 1


def _answers(monkeypatch, *answers):
    replies = iter(answers)
    monkeypatch.setattr("builtins.input", lambda prompt: next(replies))


def _sql(db, statement):
    connection = sqlite3.connect(db)
    try:
        rows = connection.execute(statement).fetchall()
        connection.commit()
        return rows
    finally:
        connection.close()


def _add_test_and_observation(db):
    connection = sqlite3.connect(db)
    app.ensure_msforms_schema(connection)
    observations.ensure_table(connection)
    connection.executescript(
        "INSERT INTO Student VALUES ('1');"
        "INSERT INTO Test VALUES (1, 'Algebra', '2026-12-01');"
        "INSERT INTO TestQuestion VALUES (1, 1, 'Q1', 1, 5);"
        "INSERT INTO TestQuestionMark VALUES ('1', 1, 4, 'x');"
        "INSERT INTO student_observations (school_id, teacher, recorded_at) VALUES ('1', 'DFB', 'now');"
    )
    connection.commit()
    connection.close()


def test_clearing_backs_up_first_and_restore_brings_it_back(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    db = isolated_app["db"]
    _add_rows(db, [("1", "10A", "DFB"), ("2", "10B", "DFB")])

    _answers(monkeypatch, "y")
    app.run_entry("config.db.clear")
    assert _count(db) == 0
    (archive,) = (tmp_path / "backups").glob("markbook_auto_clearall_*.zip")

    _answers(monkeypatch, "n")
    app.run_entry("config.db.restore", archive)
    assert _count(db) == 0

    _answers(monkeypatch, "1", "y")  # from the command line: pick from the list
    app.run_entry("config.db.restore")
    assert _count(db) == 2


def test_restore_rejects_a_zip_without_a_database(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    _add_rows(isolated_app["db"], [("1", "10A", "DFB")])
    bad = tmp_path / "bad.zip"
    bad.write_bytes(b"not a zip")
    with pytest.raises(ValueError):
        app.run_entry("config.db.restore", bad)
    assert _count(isolated_app["db"]) == 1


def test_nothing_is_deleted_if_the_backup_fails(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    _add_rows(isolated_app["db"], [("1", "10A", "DFB")])

    def fail(*args, **kwargs):
        raise OSError("disk full")

    monkeypatch.setattr(app.backup, "export_zip", fail)
    _answers(monkeypatch, "y")
    with pytest.raises(OSError):
        app.run_entry("config.db.clear")
    assert _count(isolated_app["db"]) == 1


def test_delete_test_rollover_summary_and_compact(isolated_app, monkeypatch, capsys):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    db = isolated_app["db"]
    _add_rows(db, [("1", "10A", "DFB")])
    _add_test_and_observation(db)

    app.run_entry("config.db.summary")
    assert "Algebra (2026-12-01): 1 student(s)" in capsys.readouterr().out

    _answers(monkeypatch, "1", "n")
    app.run_entry("config.db.deletetest")
    assert _sql(db, "SELECT COUNT(*) FROM Test") == [(1,)]
    _answers(monkeypatch, "1", "y")
    app.run_entry("config.db.deletetest")
    for table in ("Test", "TestQuestion", "TestQuestionMark"):
        assert _sql(db, f"SELECT COUNT(*) FROM {table}") == [(0,)]
    assert _count(db) == 1

    _answers(monkeypatch, "rollover")  # must be typed exactly
    app.run_entry("config.db.rollover")
    assert _count(db) == 1
    _answers(monkeypatch, "ROLLOVER")
    app.run_entry("config.db.rollover")
    assert _count(db) == 0
    assert _sql(db, "SELECT COUNT(*) FROM student_observations") == [(0,)]

    app.run_entry("config.db.compact")
    assert "Integrity check passed." in capsys.readouterr().out


def test_restore_marked_student_and_rename_class(isolated_app, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    db = isolated_app["db"]
    _add_rows(db, [("1", "10A", "DFB"), ("2", "10B", "DFB")])
    _sql(db, "UPDATE markbook_rows SET status='DELETE', deleted_at='now' WHERE school_id='1'")

    _answers(monkeypatch, "1")
    app.run_entry("config.db.restorestudent")
    assert _sql(db, "SELECT status, deleted_at FROM markbook_rows WHERE school_id='1'") == [("RESTORE", None)]

    _answers(monkeypatch, "1", "10b")  # merging into another class is refused
    app.run_entry("config.db.renameclass")
    assert _sql(db, "SELECT classname FROM markbook_rows ORDER BY school_id") == [("10A",), ("10B",)]

    _answers(monkeypatch, "1", "11a", "y")
    app.run_entry("config.db.renameclass")
    assert _sql(db, "SELECT classname FROM markbook_rows ORDER BY school_id") == [("11A",), ("10B",)]


def test_test_sheet_lists_the_class_and_imports_as_a_custom_test(isolated_app, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    db = isolated_app["db"]
    _add_rows(db, [("1", "10A", "DFB"), ("2", "10B", "DFB"), ("3", "10A", "MZP")])
    _sql(db, """UPDATE markbook_rows SET row_data_json='{"Forename": "Ann", "Surname": "Lee"}' WHERE school_id='1'""")

    _answers(monkeypatch, "1", "Algebra: unit 1")
    app.run_entry("studenttestdata.export.testtemplate")

    (path,) = (tmp_path / "sheets").glob("*.xlsx")
    workbook = load_workbook(path)
    sheet = workbook.active
    assert [cell.value for cell in sheet[2]][:4] == ["Ann Lee", "1", "10A", "Algebra: unit 1"]
    assert sheet.max_row == 2  # not the other class or the other teacher

    for column, value in enumerate(("Q1", 4, 5), start=6):
        sheet.cell(2, column, value)
    workbook.save(path)
    result = app.import_custom_test(path)
    assert (result["imported_students"], result["imported_marks"], result["skipped"]) == (1, 1, [])
