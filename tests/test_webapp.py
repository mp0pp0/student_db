import io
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
    monkeypatch.setattr(app, "DEV", False)
    monkeypatch.setattr("builtins.input", lambda prompt: "")
    app.start_web_interface()
    monkeypatch.setattr("builtins.input", lambda prompt: "8080")
    app.start_web_interface()

    assert calls == [("127.0.0.1", 5000), ("127.0.0.1", 8080)]
    assert "Web interface stopped." in capsys.readouterr().out

    monkeypatch.setattr("builtins.input", lambda prompt: "abc")
    with pytest.raises(ValueError, match="Invalid port"):
        app.start_web_interface()


def test_dev_mode_starts_an_auto_restarting_server(monkeypatch):
    commands = []
    monkeypatch.setattr(app, "DEV", True)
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
    assert with_folder == set(app.DEFAULT_FOLDERS)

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
