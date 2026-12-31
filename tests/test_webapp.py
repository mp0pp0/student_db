import io
import json
import time

import pytest

import app
import webapp


@pytest.fixture
def client(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "MZP")
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "db" / "markbook.db")
    monkeypatch.setattr(app, "MARKBOOK_IMPORT_DIR", tmp_path / "StudentSISData" / "Import" / "FromMarkbook")
    monkeypatch.setattr(app, "MSFORMS_IMPORT_DIR", tmp_path / "msforms")
    monkeypatch.setattr(app, "CUSTOM_IMPORT_DIR", tmp_path / "custom")
    monkeypatch.setattr(app, "TEST_EXPORT_DIR", tmp_path / "test_export")
    monkeypatch.setattr(app, "COLLATED_EXPORT_DIR", tmp_path / "collated")
    monkeypatch.setattr(app, "APP_DIR", tmp_path)
    web = webapp.create_app()
    web.config["TESTING"] = True
    client = web.test_client()
    client.csrf = {"X-CSRF-Token": web.extensions["csrf_token"]}
    client.router = web.extensions["router"]
    yield client
    job = client.router.job
    if job and job.running:
        job.cancel()
        job.thread.join(2)
    client.router.uninstall()


XLSX = b"PK\x03\x04" + b"\x00" * 20


def wait_done(client, timeout=3):
    end = time.time() + timeout
    while time.time() < end:
        data = client.get("/api/job").get_json()
        if not data["running"]:
            return data
        time.sleep(0.02)
    raise AssertionError("job did not finish")


def test_menu_tree_mirrors_menus_and_marks_folders(client):
    tree = client.get("/api/menu").get_json()
    assert [c["code"] for c in tree["children"]] == ["studentsisdata", "studenttestdata", "config", "imports.processall", "student"]

    def find(node, code):
        if node["code"] == code:
            return node
        return next((r for c in node.get("children", []) if (r := find(c, code))), None)

    assert find(tree, "studentsisdata.export.currentteacher")["label"] == "Current Teacher (MZP)"
    assert find(tree, "studenttestdata.import.msforms")["folder"]["mode"] == "upload"
    assert find(tree, "studenttestdata.export.studentandbyquestiontestdata")["folder"]["mode"] == "download"
    assert find(tree, "config.mode.dev")["label"].startswith("DEV mode [")


def test_entries_are_locked_until_a_teacher_is_chosen(client, monkeypatch):
    monkeypatch.setattr(app, "ACTIVE_TEACHER", None)
    tree = client.get("/api/menu").get_json()
    locked = {c["code"]: c["locked"] for c in tree["children"]}
    assert locked == {"studentsisdata": True, "studenttestdata": True, "config": False, "imports.processall": True, "student": True}
    assert client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf).status_code == 409

    assert client.post("/api/teacher", json={"teacher": "dfb"}, headers=client.csrf).get_json() == {"teacher": "DFB"}
    assert client.post("/api/teacher", json={"teacher": "NOBODY"}, headers=client.csrf).status_code == 404


def test_post_requires_csrf_token_and_local_host(client):
    assert client.post("/api/run", json={"code": "config.db.init"}).status_code == 403
    assert client.get("/api/menu", headers={"Host": "evil.example"}).status_code == 403
    assert client.get("/api/menu", headers={"Host": "localhost:5000"}).status_code == 200


def test_run_streams_output_and_prompts(client, monkeypatch):
    def action():
        print("hello")
        name = input("Your name: ")
        print(f"hi {name}")

    monkeypatch.setattr(app, "action_init_database", action)
    assert client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf).status_code == 200

    end = time.time() + 3
    while time.time() < end:
        data = client.get("/api/job").get_json()
        if data["prompt"]:
            break
        time.sleep(0.02)
    assert data["prompt"] == "Your name: " and "hello" in data["output"]
    assert client.post("/api/job/answer", json={"text": "Ada"}, headers=client.csrf).status_code == 200

    final = wait_done(client)
    assert "Your name: Ada" in final["output"] and "hi Ada" in final["output"] and "Done." in final["output"]
    assert client.get(f"/api/job?since={final['offset']}").get_json()["output"] == ""


def test_run_reports_errors_and_rejects_menus_and_unknown_codes(client, monkeypatch):
    def boom():
        raise ValueError("bad thing")

    monkeypatch.setattr(app, "action_init_database", boom)
    client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf)
    assert "Error: bad thing" in wait_done(client)["output"]

    assert client.post("/api/run", json={"code": "config"}, headers=client.csrf).status_code == 404
    assert client.post("/api/run", json={"code": "nope"}, headers=client.csrf).status_code == 404


def test_cancel_unblocks_a_waiting_prompt(client, monkeypatch):
    monkeypatch.setattr(app, "action_init_database", lambda: input("Wait: "))
    client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf)
    time.sleep(0.2)
    client.post("/api/job/cancel", headers=client.csrf)
    assert "Cancelled." in wait_done(client)["output"]


def test_only_one_job_at_a_time(client, monkeypatch):
    monkeypatch.setattr(app, "action_init_database", lambda: input("Wait: "))
    client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf)
    assert client.post("/api/run", json={"code": "config.db.init"}, headers=client.csrf).status_code == 409


def test_upload_saves_valid_excel_and_never_overwrites(client, tmp_path):
    url = "/api/files/studenttestdata.import.msforms"
    assert client.get(url).get_json()["files"] == []
    assert not (tmp_path / "msforms").exists()  # lazy: listing creates nothing

    data = {"files": [(io.BytesIO(XLSX), "Quiz one.xlsx")]}
    first = client.post(url, data=data, headers=client.csrf, content_type="multipart/form-data")
    assert first.get_json()["saved"] == ["Quiz one.xlsx"]
    data = {"files": [(io.BytesIO(XLSX), "Quiz one.xlsx")]}
    second = client.post(url, data=data, headers=client.csrf, content_type="multipart/form-data")
    assert second.get_json()["saved"] == ["Quiz one_1.xlsx"]
    assert sorted(f["name"] for f in client.get(url).get_json()["files"]) == ["Quiz one.xlsx", "Quiz one_1.xlsx"]


def test_upload_rejects_bad_names_types_and_content(client, tmp_path):
    url = "/api/files/studenttestdata.import.msforms"

    def post(name, content=XLSX):
        return client.post(url, data={"files": [(io.BytesIO(content), name)]}, headers=client.csrf,
                           content_type="multipart/form-data")

    assert post("notes.txt").status_code == 400
    assert post("fake.xlsx", b"not a zip").status_code == 400
    assert post(".hidden.xlsx").status_code == 400
    assert post("macro.xlsm").status_code == 400  # msforms accepts .xlsx only
    traversal = post("../../escape.xlsx")
    assert traversal.get_json()["saved"] == ["escape.xlsx"]
    assert (tmp_path / "msforms" / "escape.xlsx").exists() and not (tmp_path.parent / "escape.xlsx").exists()
    assert client.post("/api/files/studenttestdata.import.msforms", data={}, headers=client.csrf).status_code == 404
    assert post("x.xlsx").status_code == 200

    markbook = client.post("/api/files/studentsisdata.import.markbook",
                           data={"files": [(io.BytesIO(XLSX), "book.xlsm")]}, headers=client.csrf,
                           content_type="multipart/form-data")
    assert markbook.get_json()["saved"] == ["book.xlsm"]


def test_download_only_entries_refuse_uploads_and_serve_files(client, tmp_path):
    code = "studenttestdata.export.studentandbyquestiontestdata"
    assert client.post(f"/api/files/{code}", data={"files": [(io.BytesIO(XLSX), "a.xlsx")]}, headers=client.csrf,
                       content_type="multipart/form-data").status_code == 404
    (tmp_path / "test_export").mkdir()
    (tmp_path / "test_export" / "out.xlsx").write_bytes(XLSX)
    (tmp_path / "secret.txt").write_text("nope")

    response = client.get(f"/api/files/{code}/out.xlsx")
    assert response.status_code == 200 and response.data == XLSX
    assert client.get(f"/api/files/{code}/../secret.txt").status_code == 404
    assert client.get("/api/files/config.db.init").status_code == 404


def test_index_page_embeds_csrf_token(client):
    html = client.get("/").get_data(as_text=True)
    assert 'name="csrf-token"' in html and "Markbook" in html


def test_web_start_is_a_cli_menu_entry_but_not_in_the_browser(client):
    assert ("web.start", "Start web interface") in app.MENUS["main"][1]
    assert "web.start" in app.ACTIONS and "web.start" in app.PRE_TEACHER_CODES
    tree = client.get("/api/menu").get_json()
    assert "web.start" not in [c["code"] for c in tree["children"]]
    assert client.post("/api/run", json={"code": "web.start"}, headers=client.csrf).status_code == 404


def test_start_web_interface_serves_on_chosen_port_and_returns_on_ctrl_c(monkeypatch, capsys):
    calls = []

    def fake_serve(host, port):
        calls.append((host, port))
        raise KeyboardInterrupt

    monkeypatch.setattr(webapp, "serve", fake_serve)
    monkeypatch.setattr(app, "AUTO_RELOAD", False)
    monkeypatch.setattr("builtins.input", lambda prompt: "")
    app.start_web_interface()
    monkeypatch.setattr("builtins.input", lambda prompt: "8080")
    app.start_web_interface()

    assert calls == [("127.0.0.1", 5000), ("127.0.0.1", 8080)]
    assert "Web interface stopped." in capsys.readouterr().out

    monkeypatch.setattr("builtins.input", lambda prompt: "abc")
    with pytest.raises(ValueError, match="Invalid port"):
        app.start_web_interface()


def test_auto_reload_starts_an_auto_restarting_server(monkeypatch):
    commands = []
    monkeypatch.setattr(app, "AUTO_RELOAD", True)
    monkeypatch.setattr(app, "ACTIVE_TEACHER", "DFB")
    monkeypatch.setattr(app.subprocess, "run", lambda command, **kw: commands.append(command))
    monkeypatch.setattr("builtins.input", lambda prompt: "8081")

    app.start_web_interface()

    assert commands[0][1].endswith("webapp.py")
    assert commands[0][2:] == ["--port", "8081", "--reload", "--teacher", "DFB"]


def make_workbook(path, rows_per_sheet):
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.active.title = "First"
    for index, rows in enumerate(rows_per_sheet):
        sheet = workbook.active if index == 0 else workbook.create_sheet(f"Sheet{index + 1}")
        for row in rows:
            sheet.append(row)
    workbook.save(path)


def test_preview_returns_every_sheet_with_dates_and_blanks(client, tmp_path):
    from datetime import datetime

    folder = tmp_path / "test_export"
    folder.mkdir()
    make_workbook(folder / "out.xlsx", [[["Name", "Mark", "When"], ["Ada", 7, datetime(2026, 12, 5, 10)], [None, 1.5, None]], [["x"]]])

    data = client.get("/api/preview/studenttestdata.export.studentandbyquestiontestdata/out.xlsx").get_json()

    assert data["name"] == "out.xlsx"
    assert [s["name"] for s in data["sheets"]] == ["First", "Sheet2"]
    assert data["sheets"][0]["rows"] == [["Name", "Mark", "When"], ["Ada", 7, "2026-12-05 10:00:00"], ["", 1.5, ""]]
    assert data["sheets"][0]["truncated"] is False


def test_preview_truncates_large_sheets(client, tmp_path, monkeypatch):
    monkeypatch.setattr(webapp, "PREVIEW_MAX_ROWS", 3)
    monkeypatch.setattr(webapp, "PREVIEW_MAX_COLS", 2)
    (tmp_path / "test_export").mkdir()
    make_workbook(tmp_path / "test_export" / "big.xlsx", [[[1, 2, 3], [4, 5, 6], [7, 8, 9], [10, 11, 12]]])

    sheet = client.get("/api/preview/studenttestdata.export.studentandbyquestiontestdata/big.xlsx").get_json()["sheets"][0]

    assert sheet["rows"] == [[1, 2], [4, 5], [7, 8]] and sheet["truncated"] is True


def test_preview_refuses_other_files_traversal_and_corrupt_workbooks(client, tmp_path):
    base = "/api/preview/studenttestdata.export.studentandbyquestiontestdata/"
    (tmp_path / "test_export").mkdir()
    (tmp_path / "test_export" / "notes.txt").write_text("hi")
    (tmp_path / "test_export" / "bad.xlsx").write_bytes(b"PK\x03\x04 not really")
    (tmp_path / "secret.xlsx").write_bytes(XLSX)

    assert client.get(base + "notes.txt").status_code == 404
    assert client.get(base + "missing.xlsx").status_code == 404
    assert client.get(base + "../secret.xlsx").status_code == 404
    assert client.get(base + "bad.xlsx").status_code == 400
    assert client.get("/api/preview/config.db.init/x.xlsx").status_code == 404


def test_tom_select_is_vendored_and_used(client):
    page = client.get("/").get_data(as_text=True)
    assert "/static/vendor/tom-select/tom-select.complete.min.js" in page
    assert "new TomSelect(" in page
    for path in ("tom-select.complete.min.js", "tom-select.default.min.css", "LICENSE"):
        assert client.get(f"/static/vendor/tom-select/{path}").status_code == 200


def _finish(client):
    router = client.application.extensions["router"]
    router.job.thread.join(timeout=10)
    return client.get("/api/job").get_json()


def test_run_imports_the_selected_file_without_asking_for_a_number(client, monkeypatch):
    seen = []
    monkeypatch.setattr(app, "import_workbook", lambda path, teacher, **kw: seen.append(path))
    monkeypatch.setattr(app, "DEV", True)
    folder = app.MARKBOOK_IMPORT_DIR
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "a.xlsx").write_bytes(b"PK")
    (folder / "b.xlsx").write_bytes(b"PK")
    code = "studentsisdata.import.markbook"

    assert client.post("/api/run", json={"code": code}, headers=client.csrf).status_code == 400
    for bad in ("missing.xlsx", "../a.xlsx"):
        assert client.post("/api/run", json={"code": code, "file": bad}, headers=client.csrf).status_code in (400, 404)

    assert client.post("/api/run", json={"code": code, "file": "b.xlsx"}, headers=client.csrf).status_code == 200
    for _ in range(100):
        job = client.get("/api/job").get_json()
        if job["prompt"]:
            break
        time.sleep(0.02)
    assert "Preview" in job["prompt"]  # straight to the next question, no file number
    client.post("/api/job/answer", json={"text": "n"}, headers=client.csrf)
    job = _finish(client)
    assert seen == [folder / "b.xlsx"]
    assert job["file"] == "b.xlsx" and "Select file number" not in job["output"]
    assert app.SELECTED_FILE is None


@pytest.mark.parametrize("name,expected", [("old.xlsx", "old.xlsx"), ("fresh", "fresh.xlsx")])
def test_run_exports_to_the_selected_or_new_file(client, monkeypatch, name, expected):
    seen = []
    monkeypatch.setattr(app, "export_test_data", lambda path: seen.append(path))
    code = "studenttestdata.export.studentandbyquestiontestdata"
    assert client.post("/api/run", json={"code": code, "file": name}, headers=client.csrf).status_code == 200
    job = _finish(client)
    assert seen == [app.TEST_EXPORT_DIR / expected]
    assert "Target filename" not in job["output"]


def test_export_target_must_be_a_plain_xlsx_name(client):
    code = "studenttestdata.export.studentandbyquestiontestdata"
    for bad in ("../x.xlsx", "x.csv", ".hidden.xlsx"):
        assert client.post("/api/run", json={"code": code, "file": bad}, headers=client.csrf).status_code == 400


def test_preview_labels_photos_placed_in_cells(client):
    import xlsxwriter
    from PIL import Image

    picture = io.BytesIO()
    Image.new("RGB", (4, 4), "red").save(picture, format="PNG")
    app.TEST_EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    book = xlsxwriter.Workbook(app.TEST_EXPORT_DIR / "photos.xlsx")
    sheet = book.add_worksheet()
    sheet.write_row(0, 0, ["Name", "Photo"])
    sheet.write(1, 0, "Ada")
    sheet.embed_image(1, 1, "p.png", {"image_data": picture})
    book.close()

    data = client.get("/api/preview/studenttestdata.export.studentandbyquestiontestdata/photos.xlsx").get_json()
    assert data["sheets"][0]["rows"][1] == ["Ada", "[photo]"]


def test_mode_switches_are_on_off_children(client, monkeypatch, tmp_path):
    monkeypatch.setattr(app, "CONFIG_PATH", tmp_path / "config.json")
    monkeypatch.setattr(app, "CONFIG", {})
    monkeypatch.setattr(app, "DEV", False)

    def find(node, code):
        if node["code"] == code:
            return node
        return next((r for c in node.get("children", []) if (r := find(c, code))), None)

    def switches():
        node = find(client.get("/api/menu").get_json(), "config.mode.dev")
        return node["label"], [(c["label"], c["active"]) for c in node["children"]]

    assert switches() == ("DEV mode [OFF]", [("On", False), ("Off", True)])
    assert client.post("/api/run", json={"code": "config.mode.dev.on"}, headers=client.csrf).status_code == 200
    _finish(client)
    assert switches() == ("DEV mode [ON]", [("On", True), ("Off", False)])


def test_every_menu_option_has_a_description(client):
    codes = {code for code, _ in app.all_menu_codes()}
    assert codes == set(app.DESCRIPTIONS)

    def walk(node):
        for child in node.get("children", []):
            assert child["description"], child["code"]
            walk(child)

    walk(client.get("/api/menu").get_json())
    assert 'id="desc"' in client.get("/").get_data(as_text=True)


def test_name_game_filters_students_and_serves_photos(client):
    from PIL import Image

    buffer = io.BytesIO()
    Image.new("RGB", (4, 4), "red").save(buffer, format="PNG")
    connection = app.ensure_database()
    rows = [  # school_id, class, teacher, forename, photo, status
        ("1", "10A", "MZP", "Ada", buffer.getvalue(), "CREATE"),
        ("1", "10B", "MZP", "Ada", buffer.getvalue(), "CREATE"),
        ("2", "10B", "MZP", "Alan", buffer.getvalue(), "CREATE"),
        ("3", "10B", "MZP", "Nopic", None, "CREATE"),
        ("4", "10A", "DFB", "Grace", buffer.getvalue(), "CREATE"),
        ("5", "10A", "MZP", "Gone", buffer.getvalue(), "DELETE"),
    ]
    for number, (school_id, classname, teacher, forename, picture, status) in enumerate(rows, start=2):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
            "source_sheet, source_row, row_data_json, image_data, imported_at) VALUES (?, ?, ?, 'd', ?, 'w', 's', ?, ?, ?, 'now')",
            (school_id, classname, teacher, status, number, f'{{"Forename": "{forename}", "Surname": "X"}}', picture),
        )
    connection.commit()
    connection.close()

    every = client.get("/api/namegame").get_json()
    assert every["teacher"] == "MZP" and every["teachers"] == ["DFB", "MZP"] and every["classes"] == ["10A", "10B"]
    assert sorted((c["forename"], c["classes"]) for c in every["students"]) == [("Ada", "10A, 10B"), ("Alan", "10B")]
    assert every["left_out"] == 1

    one = client.get("/api/namegame?teacher=MZP&class=10A").get_json()
    assert [c["forename"] for c in one["students"]] == ["Ada"]
    other = client.get("/api/namegame?teacher=DFB&class=10B").get_json()  # not DFB's class: all of theirs
    assert other["classname"] == "*" and [c["forename"] for c in other["students"]] == ["Grace"]

    photo = client.get(f"/api/namegame/photo/{one['students'][0]['photo']}")
    assert photo.data == buffer.getvalue() and photo.mimetype == "image/png"
    assert client.get("/api/namegame/photo/999").status_code == 404
    assert client.get("/api/namegame", headers={"Host": "evil.example"}).status_code == 403


def test_every_folder_comes_from_config(monkeypatch, tmp_path):
    import json

    saved = json.loads(app.CONFIG_PATH.read_text(encoding="utf-8"))["folders"]
    assert set(saved) == set(app.DEFAULT_FOLDERS)
    with_folder = {code for code, _ in app.all_menu_codes() if webapp.entry_folder(code)}
    assert with_folder == set(app.DEFAULT_FOLDERS) - {"config.db.exportzip"} | {"config.db.restore"}  # restore reads the backups

    monkeypatch.setitem(app.CONFIG, "folders", {"studentsisdata.import.markbook": str(tmp_path / "elsewhere")})
    assert app.configured_folder("studentsisdata.import.markbook") == tmp_path / "elsewhere"
    assert app.configured_folder("studenttestdata.import.custom").parts[-2:] == ("Import", "FromCustom")

    monkeypatch.setitem(app.CONFIG, "folders", {"studentsisdata.import.markbok": "typo"})
    with pytest.raises(ValueError, match="markbok"):
        app.configured_folder("studentsisdata.import.markbook")


def test_old_student_details_codes_still_work(client):
    old = client.get("/api/files/studentdetails.import.markbook")
    new = client.get("/api/files/studentsisdata.import.markbook")
    assert old.status_code == 200 and old.get_json() == new.get_json()
    assert old.headers["X-Markbook-Build"] == new.headers["X-Markbook-Build"]


def test_observations_are_saved_on_the_student_and_keep_history(client):
    connection = app.ensure_database()
    connection.execute(
        "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
        "source_sheet, source_row, row_data_json, imported_at) VALUES ('007', '10A', 'MZP', 'd', 'CREATE', 'w', 's', 2, "
        "'{\"Forename\": \"Ada\", \"Surname\": \"X\"}', 'now')"
    )
    connection.commit()
    connection.close()
    url = "/api/observations/007"

    listing = client.get("/api/observations").get_json()
    assert len(listing["items"]) == 9 and listing["students"][0]["observed"] is False  # no photo, still listed
    assert client.get(url).get_json()["count"] == 0

    body = {"comments": "Asks good questions", "ratings": {"participate": 80, "persevere": 0}}
    assert client.post(url, json=body).status_code == 403  # no CSRF token
    saved = client.post(url, json=body, headers=client.csrf).get_json()
    assert saved["ratings"]["participate"] == 80 and saved["ratings"]["persevere"] == 0
    assert saved["ratings"]["show_respect"] is None
    again = client.post(url, json={"comments": "Better", "ratings": {}}, headers=client.csrf).get_json()
    assert again["count"] == 2
    assert [c["text"] for c in again["history"]] == ["Asks good questions", "Better"]  # nothing is overwritten
    assert all(c["recorded_at"][:4].isdigit() for c in again["history"])
    rating_only = client.post(url, json={"comments": "  ", "ratings": {}}, headers=client.csrf).get_json()
    repeat = client.post(url, json={"comments": "Better", "ratings": {}}, headers=client.csrf).get_json()
    assert rating_only["history"] == again["history"] == repeat["history"]

    first = again["history"][0]
    edit = f"{url}/comment/{first['id']}"
    assert client.post(edit, json={"text": "Asks great questions"}).status_code == 403
    changed = client.post(edit, json={"text": " Asks great questions "}, headers=client.csrf).get_json()["history"]
    assert [c["text"] for c in changed] == ["Asks great questions", "Better"]
    assert changed[0]["recorded_at"] == first["recorded_at"]  # the date does not move
    assert client.post(edit, json={"text": "  "}, headers=client.csrf).status_code == 400
    assert client.post(f"{url}/comment/9999", json={"text": "x"}, headers=client.csrf).status_code == 404

    for bad in ({"ratings": {"participate": 101}}, {"ratings": {"participate": "5"}}, {"ratings": {"nope": 1}}, {"comments": 3}):
        assert client.post(url, json=bad, headers=client.csrf).status_code == 400
    assert client.post("/api/observations/999", json=body, headers=client.csrf).status_code == 404
    assert client.get("/api/observations").get_json()["students"][0]["observed"] is True

    app.clear_database()  # clearing imported rows leaves observations alone
    connection = app.ensure_database()
    assert connection.execute("SELECT COUNT(*) FROM student_observations").fetchone()[0] == 4
    connection.close()


def test_page_script_has_no_syntax_error(client, tmp_path):
    import shutil
    import subprocess

    if not shutil.which("node"):
        pytest.skip("node is not installed")
    page = client.get("/").get_data(as_text=True)
    script = tmp_path / "page.js"
    script.write_text(page.split("<script>\n", 1)[1].split("</script>", 1)[0], encoding="utf-8")
    result = subprocess.run(["node", "--check", str(script)], capture_output=True, text=True)
    assert result.returncode == 0, result.stderr


def test_report_collates_tests_and_observations_over_time(client):
    connection = app.ensure_database()
    for row, school_id in enumerate(("1", "2"), start=2):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
            "source_sheet, source_row, row_data_json, imported_at) VALUES (?, '10A', 'MZP', 'd', 'CREATE', 'w', 's', ?, '{}', 'now')",
            (school_id, row),
        )
    # an older database has no taken_on column until it is next used
    connection.execute("CREATE TABLE Test (test_id INTEGER PRIMARY KEY, title TEXT NOT NULL)")
    app.ensure_msforms_schema(connection)
    for test_id, title, taken in ((1, "Later", "2026-12-01"), (2, "Earlier", "2026-10-01")):
        connection.execute("INSERT INTO Test VALUES (?, ?, ?)", (test_id, title, taken))
        connection.execute(
            "INSERT INTO TestQuestion (question_id, test_id, question_label, max_mark) VALUES (?, ?, 'Q', 10)",
            (test_id, test_id),
        )
        for student, mark in (("1", 8), ("2", 4)):
            connection.execute("INSERT OR IGNORE INTO Student VALUES (?)", (student,))
            connection.execute(
                "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded) VALUES (?, ?, ?)",
                (student, test_id, mark),
            )
    from modules import observations

    for comments, value in (("first", 20), ("same day, final", 60)):
        observations.save(connection, "1", "MZP", comments, {"participate": value})
    connection.commit()
    connection.close()

    data = client.get("/api/report/1").get_json()
    assert [(t["title"], t["percent"], t["average"]) for t in data["tests"]] == [("Earlier", 80, 60), ("Later", 80, 60)]
    assert [(o["comments"], o["ratings"]["participate"]) for o in data["observations"]] == [("same day, final", 60)]
    assert len(data["items"]) == 9
    assert client.get("/api/report/999").status_code == 404


def test_test_report_shows_each_question_with_class_average_answers_and_rank(client):
    connection = app.ensure_database()
    # 1 and 2 share 10A; 3 is in 10B, so not a classmate of 1
    for row, (school_id, classname) in enumerate((("1", "10A"), ("2", "10A"), ("3", "10B")), start=2):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
            "source_sheet, source_row, row_data_json, imported_at) VALUES (?, ?, 'MZP', 'd', 'CREATE', 'w', 's', ?, '{}', 'now')",
            (school_id, classname, row),
        )
    app.ensure_msforms_schema(connection)
    connection.execute("INSERT INTO Test VALUES (1, 'Quiz', '2026-11-01')")
    connection.execute("INSERT INTO Test VALUES (2, 'Not sat', '2026-11-02')")
    for question, label, top in ((1, "What  is\n2+2?", 4), (2, "Explain", 6), (3, "Other test", 5)):
        connection.execute("INSERT INTO TestQuestion VALUES (?, ?, ?, ?, ?)", (question, 2 if question == 3 else 1, label, question, top))
    for student, question, mark, answer in (
        ("1", 1, 4, "4"), ("1", 2, None, None),  # left blank: no mark
        ("2", 1, 2, "5"), ("2", 2, 6, "Because"),
        ("3", 1, 0, None), ("3", 2, 0, None), ("2", 3, 5, None),
    ):
        connection.execute("INSERT OR IGNORE INTO Student VALUES (?)", (student,))
        connection.execute("INSERT INTO TestQuestionMark VALUES (?, ?, ?, ?)", (student, question, mark, answer))
    connection.commit()
    connection.close()

    tests = client.get("/api/report/1/tests").get_json()["tests"]
    assert len(tests) == 1  # only the tests this student sat
    test = tests[0]
    assert (test["title"], test["date"], test["score"], test["out_of"], test["percent"]) == ("Quiz", "2026-11-01", 4, 10, 40)
    assert (test["average"], test["rank"], test["of"]) == (60, 2, 2)  # 10A only: totals 4 and 8
    assert test["questions"] == [
        {"label": "What is 2+2?", "mark": 4, "max": 4, "percent": 100, "average": 75, "answer": "4"},
        {"label": "Explain", "mark": None, "max": 6, "percent": None, "average": 100, "answer": None},
    ]
    assert client.get("/api/report/2/tests").get_json()["tests"][0]["rank"] == 1
    assert client.get("/api/report/999/tests").status_code == 404


def test_restore_runs_on_the_backup_chosen_in_the_page(client, monkeypatch, tmp_path):
    monkeypatch.setitem(app.CONFIG, "folders", {"config.db.exportzip": str(tmp_path / "backups")})
    app.ensure_database().close()
    app.run_entry("config.db.exportzip")
    listing = client.get("/api/files/config.db.restore").get_json()
    assert listing["mode"] == "upload"
    (name,) = [item["name"] for item in listing["files"]]

    assert client.post("/api/run", json={"code": "config.db.restore"}, headers=client.csrf).status_code == 400
    assert client.post("/api/run", json={"code": "config.db.restore", "file": name}, headers=client.csrf).status_code == 200
    job = client.router.job
    for _ in range(200):
        if job.prompt:
            break
        time.sleep(0.01)
    assert "Replace the whole current database" in job.prompt
    job.answer("y")
    job.thread.join(5)
    assert "Restored the database from" in job.output


def test_test_sheet_form_values_reach_the_action(client):
    connection = app.ensure_database()
    connection.execute(
        "INSERT INTO markbook_rows (school_id, classname, teachers_name, source_workbook, source_sheet, source_row, "
        "row_data_json, imported_at) VALUES ('1', '10A', 'MZP', 'w', 's', 2, '{}', 'now')"
    )
    connection.commit()
    connection.close()
    assert client.get("/api/classes").get_json() == {"classes": ["10A"]}
    body = {"code": "studenttestdata.export.testtemplate", "options": {"classname": "10A", "title": "Algebra"}}
    assert client.post("/api/run", json=body, headers=client.csrf).status_code == 200
    client.router.job.thread.join(5)
    assert "Saved test sheet for 10A (1 students)" in client.router.job.output
    assert [f["name"] for f in client.get("/api/files/studenttestdata.export.testtemplate").get_json()["files"]] == ["Algebra_10A.xlsx"]


def test_preferred_names_are_saved_exported_and_ignored_on_import(client, tmp_path):
    connection = app.ensure_database()
    for number, (pk, classname) in enumerate([("007", "10A"), ("007", "10B"), ("8", "10A")], start=2):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, source_workbook, source_sheet, "
            "source_row, row_data_json, image_data, imported_at) VALUES (?, ?, 'MZP', 'd', 'w', 's', ?, ?, ?, 'now')",
            (pk, classname, number, '{"SchoolID": "%s", "Surname": "X", "Forename": "F%s", "Form": "T"}' % (pk, pk), b"\x89PNG"),
        )
    connection.commit()

    url = "/api/namegame/names/007"
    body = {"preferred_name": "  Shiv ", "phonetic_spelling": "shi-VAWN"}
    assert client.post(url, json=body).status_code == 403  # no token
    assert client.post("/api/namegame/names/999", json=body, headers=client.csrf).status_code == 404
    assert client.post(url, json={**body, "preferred_name": "x" * 101}, headers=client.csrf).status_code == 400
    assert client.post(url, json=body, headers=client.csrf).get_json() == {"preferred_name": "Shiv", "phonetic_spelling": "shi-VAWN"}
    cards = {c["school_id"]: c for c in client.get("/api/namegame").get_json()["students"]}
    assert cards["007"]["preferred_name"] == "Shiv" and cards["8"]["phonetic_spelling"] == ""

    assert client.get("/api/report/007").get_json()["preferred_name"] == "Shiv"
    assert client.get("/api/report/8").get_json()["preferred_name"] == ""

    app.export_all_rows(tmp_path / "all.xlsx", "MZP")
    app.export_by_class(tmp_path / "classes.xlsx", "MZP")
    for name, sheet, expected in (("all.xlsx", "Markbook", 2), ("classes.xlsx", "10B", 1)):
        headers, *rows = app.load_workbook(tmp_path / name)[sheet].iter_rows(values_only=True)
        at = headers.index("Forename")
        assert headers[at + 1:at + 3] == ("Preferred Name", "Phonetic Spelling")
        assert [r[at + 1:at + 3] for r in rows].count(("Shiv", "shi-VAWN")) == expected

    # coming back in an exported workbook they change nothing
    from modules.change_tracking import normalize_row
    assert normalize_row({"Forename": "A", "Preferred Name": "Old", "Phonetic Spelling": "old"}) == {"Forename": "A"}

    client.post(url, json={"preferred_name": "", "phonetic_spelling": " "}, headers=client.csrf)  # blank removes it
    assert connection.execute("SELECT COUNT(*) FROM student_names").fetchone()[0] == 0
    connection.close()


def test_ancillary_columns_are_chosen_saved_and_collated(client, monkeypatch, tmp_path):
    path = tmp_path / "config.json"
    path.write_text('{"DEV": false, "ancillary_columns": ["Typed"]}', encoding="utf-8")
    monkeypatch.setattr(app, "CONFIG_PATH", path)
    monkeypatch.setattr(app, "CONFIG", {"DEV": False})
    monkeypatch.setattr(app, "DEV", False)
    connection = app.ensure_database()
    assert client.get("/api/ancillary").get_json()["students"] == 0  # the page then says to run the import first
    rows = [("1", "10A", "MZP", "Red", 103.0), ("1", "10B", "MZP", "Blue", 103.0), ("1", "10C", "DFB", "Green", 1), ("2", "10A", "MZP", None, None)]
    for number, (pk, classname, teacher, house, score) in enumerate(rows):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, source_workbook, source_sheet, "
            "source_row, row_data_json, imported_at) VALUES (?, ?, ?, 'd', 'w', 's', ?, ?, 'now')",
            (pk, classname, teacher, number, json.dumps({"House": house, "Score": score, "column_1": None, "Homework": None})),
        )
    connection.commit()
    connection.close()

    def listed():
        return {c["name"]: (c["students"], c["chosen"]) for c in client.get("/api/ancillary").get_json()["columns"]}

    assert client.get("/api/ancillary").get_json()["students"] == 2
    found = listed()
    assert found["House"] == (1, False) and found["classname"] == (2, False) and found["Homework"] == (0, False)
    assert found["Typed"] == (None, True)  # typed into the file, but no such column
    assert not {"column_1", "image_data", "row_data_json"} & set(found)

    def save(columns):
        return client.post("/api/ancillary", json={"columns": columns}, headers=client.csrf)

    assert save(["Nonsense"]).status_code == 400 and save("House").status_code == 400
    assert save(["classname", "Score", "House"]).get_json() == {"saved": ["House", "Score", "classname"]}
    assert json.loads(path.read_text(encoding="utf-8")) == {"DEV": False, "ancillary_columns": ["House", "Score", "classname"]}

    url = "/api/namegame/ancillary/1?teacher=MZP"
    assert client.get(url).get_json()["columns"] == [
        {"name": "House", "values": ["Red", "Blue"]}, {"name": "Score", "values": ["103"]}, {"name": "classname", "values": ["10A", "10B"]},
    ]
    assert client.get("/api/namegame/ancillary/9?teacher=MZP").status_code == 404

    # edited by hand: used at once, in that order, and not lost when a running program saves another setting
    path.write_text('{"DEV": false, "ancillary_columns": ["Score", "House"]}', encoding="utf-8")
    app.set_config_flag("DEV", True)
    assert [c["name"] for c in client.get(url).get_json()["columns"]] == ["Score", "House"]
    assert json.loads(path.read_text(encoding="utf-8"))["DEV"] is True

    answers = iter(["99", "1 2", "s"])  # the terminal menu: House and Score off
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    app.action_ancillary()
    assert app.ancillary_columns() == []

    path.write_text('{"ancillary_columns": [', encoding="utf-8")
    assert client.get(url).status_code == 400 and "config.json" in client.get(url).get_json()["error"]
