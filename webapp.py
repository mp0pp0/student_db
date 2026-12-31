"""Flask front end for the Markbook menu.

The menu tree in app.MENUS is shown as an expandable mind map. Leaf entries run
the same functions as the command-line menu: their print() output streams to the
browser and their input() prompts are answered from a text box. Import entries
accept dropped/uploaded Excel files; export entries list their output files for
download.

    python webapp.py [--host 127.0.0.1] [--port 5000]

Single-user tool: one job runs at a time and there is no login, so it only
listens on localhost unless you choose otherwise.
"""

from __future__ import annotations

import argparse
import builtins
import os
import secrets
import sqlite3
import sys
import threading
from pathlib import Path
from typing import Any

from datetime import date, datetime, time
from flask import Flask, abort, jsonify, render_template, request, send_from_directory
from openpyxl import load_workbook
from werkzeug.security import safe_join

import app as markbook
from modules import ancillary, name_game, observations, report, student_names

MAX_UPLOAD_BYTES = 32 * 1024 * 1024
LOCAL_HOSTS = {"localhost", "127.0.0.1", "::1", "[::1]"}
PREVIEW_MAX_ROWS = 500
PREVIEW_MAX_COLS = 50
ROOT_CODE = "root"
TOKEN_VARIABLE = "MARKBOOK_CSRF_TOKEN"
BROWSER_HIDDEN = {"web.start"}  # the server is already running when you are in the browser


# ---------------------------------------------------------------------------
# Folders attached to menu entries
# ---------------------------------------------------------------------------

def entry_folder(code: str) -> dict[str, Any] | None:
    """Folder a leaf entry reads from (upload) or writes to (download), if any."""
    code = markbook.current_code(code)
    uploads = {
        "studentsisdata.import.markbook": (markbook.MARKBOOK_IMPORT_DIR, {".xlsx", ".xlsm"}),
        "studenttestdata.import.msforms": (markbook.MSFORMS_IMPORT_DIR, {".xlsx"}),
        "studenttestdata.import.custom": (markbook.CUSTOM_IMPORT_DIR, {".xlsx"}),
    }
    if code == "config.db.restore":
        folder = markbook.configured_folder("config.db.exportzip")
        return {"mode": "upload", "path": folder, "extensions": {".zip"}, "heading": "Backup to restore"}
    if code in uploads:
        path, extensions = uploads[code]
        return {"mode": "upload", "path": Path(path), "extensions": extensions}
    prefix = "studentsisdata.export."
    if code.startswith(prefix) and code[len(prefix):] in markbook.STUDENT_EXPORT_DIRS:
        return {"mode": "download", "path": Path(markbook.STUDENT_EXPORT_DIRS[code[len(prefix):]])}
    if code == "studenttestdata.export.studentandbyquestiontestdata":
        return {"mode": "download", "path": Path(markbook.TEST_EXPORT_DIR)}
    if code == "studenttestdata.export.testtemplate":
        return {"mode": "download", "path": markbook.configured_folder(code)}
    if code == "studenttestdata.export.studentcollated":
        return {"mode": "download", "path": Path(markbook.COLLATED_EXPORT_DIR)}
    return None


def hostname(host: str) -> str:
    """Host header without its port, e.g. 'localhost:5000' -> 'localhost', '[::1]:5000' -> '[::1]'."""
    host = (host or "").strip().lower()
    return host.split("]")[0] + "]" if host.startswith("[") else host.split(":")[0]


def display_path(path: Path) -> str:
    try:
        return str(path.relative_to(markbook.APP_DIR))
    except ValueError:
        return str(path)


def clean_upload_name(raw: str | None, extensions: set[str]) -> str:
    """A safe file name: no directories, no hidden files, allowed extension only."""
    name = (raw or "").replace("\\", "/").split("/")[-1].strip()
    if not name or name.startswith(".") or "\x00" in name:
        raise ValueError("Invalid file name.")
    if Path(name).suffix.lower() not in extensions:
        raise ValueError(f"Only {', '.join(sorted(extensions))} files can be uploaded here: {name}")
    return name


def unique_path(folder: Path, name: str) -> Path:
    """Never overwrite: add _1, _2 ... before the extension when the name is taken."""
    candidate = folder / name
    stem, suffix, counter = Path(name).stem, Path(name).suffix, 1
    while candidate.exists():
        candidate = folder / f"{stem}_{counter}{suffix}"
        counter += 1
    return candidate


def preview_cell(value: Any) -> Any:
    if isinstance(value, (datetime, date, time)):
        return value.isoformat(sep=" ") if isinstance(value, datetime) else value.isoformat()
    return "" if value is None else (value if isinstance(value, (int, float, bool)) else str(value))


def preview_workbook(path: Path) -> list[dict[str, Any]]:
    """Every sheet's first PREVIEW_MAX_ROWS x PREVIEW_MAX_COLS cells, for display in the browser."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = []
        for sheet in workbook.worksheets:
            rows, truncated = [], False
            for row in sheet.iter_rows(max_col=PREVIEW_MAX_COLS, values_only=True):
                if len(rows) >= PREVIEW_MAX_ROWS:
                    truncated = True
                    break
                cells = [preview_cell(value) for value in row]
                if rows:  # a picture placed in a cell reads back as an error value
                    cells = ["[photo]" if v == "#VALUE!" and head == "Photo" else v for head, v in zip(rows[0], cells)]
                rows.append(cells)
            # read-only sheets pad every row to max_col; trim to the columns actually used
            width = max((max((i + 1 for i, v in enumerate(r) if v != ""), default=0) for r in rows), default=0)
            sheets.append({"name": sheet.title, "rows": [r[:width] for r in rows], "truncated": truncated})
        return sheets
    finally:
        workbook.close()


def list_folder(folder: Path, extensions: set[str] | None = None) -> list[dict[str, Any]]:
    if not folder.is_dir():  # folders are created lazily, only when first needed
        return []
    items = []
    for path in folder.iterdir():
        if path.is_file() and (extensions is None or path.suffix.lower() in extensions):
            stat = path.stat()
            items.append({"name": path.name, "size": stat.st_size, "modified": stat.st_mtime})
    return sorted(items, key=lambda item: item["modified"], reverse=True)


# ---------------------------------------------------------------------------
# Running menu entries in the browser
#
# Menu actions call print() and input(). While a job runs, those calls made by the
# job's thread are routed to the Job (output buffer / pending prompt). Calls from
# any other thread behave normally.
# ---------------------------------------------------------------------------

class Job:
    def __init__(self, code: str, file: Path | None = None, options: dict[str, str] | None = None) -> None:
        self.id = secrets.token_hex(6)
        self.code = code
        self.file = file
        self.options = options
        self.output = ""
        self.prompt: str | None = None
        self.running = True
        self.cancelled = False
        self.thread: threading.Thread | None = None
        self._lock = threading.Lock()
        self._answer: str | None = None
        self._answered = threading.Event()

    def write(self, text: str) -> None:
        with self._lock:
            self.output += text

    def ask(self, prompt: str) -> str:
        self._answered.clear()
        self._answer = None
        self.prompt = str(prompt)
        self._answered.wait()
        if self.cancelled:
            self.prompt = None
            raise EOFError("Cancelled from the browser")
        answer = self._answer or ""
        self.prompt = None
        self.write(f"{prompt}{answer}\n")
        return answer

    def answer(self, text: str) -> bool:
        if self.prompt is None:
            return False
        self._answer = text
        self._answered.set()
        return True

    def cancel(self) -> None:
        self.cancelled = True
        self._answered.set()


class Router:
    """Sends the job thread's print()/input() to its Job; everything else is untouched."""

    def __init__(self) -> None:
        self.job: Job | None = None
        self._installed = False
        self._stdout = None
        self._input = None

    def _is_job_thread(self) -> bool:
        return self.job is not None and self.job.thread is threading.current_thread()

    def install(self) -> None:
        if self._installed:
            return
        router = self

        class Out:
            def __init__(self, wrapped):
                self.wrapped = wrapped

            def write(self, text):
                if router._is_job_thread():
                    router.job.write(text)
                    return len(text)
                return self.wrapped.write(text)

            def flush(self):
                if not router._is_job_thread():
                    self.wrapped.flush()

            def __getattr__(self, name):
                return getattr(self.wrapped, name)

        self._stdout, self._input = sys.stdout, builtins.input
        sys.stdout = Out(sys.stdout)

        def routed_input(prompt: object = "") -> str:
            if router._is_job_thread():
                return router.job.ask(str(prompt))
            return router._input(prompt)

        builtins.input = routed_input
        self._installed = True

    def uninstall(self) -> None:
        if self._installed:
            sys.stdout, builtins.input = self._stdout, self._input
            self._installed = False


def run_job(router: Router, job: Job) -> None:
    router.job = job
    try:
        if job.file:
            job.write(f"File: {display_path(job.file)}\n")
        markbook.run_entry(job.code, job.file, job.options)
        job.write("\nDone.\n")
    except EOFError:
        job.write("\nCancelled.\n")
    except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
        job.write(f"\nError: {exc}\n")
    except Exception as exc:  # keep the server alive whatever the action does
        job.write(f"\nUnexpected error: {type(exc).__name__}: {exc}\n")
    finally:
        job.running = False
        job.prompt = None


# ---------------------------------------------------------------------------
# The Flask app
# ---------------------------------------------------------------------------

def menu_tree() -> dict[str, Any]:
    teacher_set = bool(markbook.ACTIVE_TEACHER)

    def node(code: str, label: str) -> dict[str, Any]:
        result: dict[str, Any] = {
            "code": code,
            "label": markbook.render_label(label),
            "description": markbook.DESCRIPTIONS.get(code, ""),
            "locked": not teacher_set and code not in markbook.PRE_TEACHER_CODES,
        }
        for flag, value in (("dev", markbook.DEV), ("debug", markbook.DEBUG)):
            if code in (f"config.mode.{flag}.on", f"config.mode.{flag}.off"):
                # a switch position: clicking it applies it; "active" marks the current one
                result["switch"] = True
                result["active"] = code.endswith(".on") == bool(value)
        if code == "student.namegame":
            result["game"] = True  # opens the flashcards in the page; nothing to run
        if code == "student.observations":
            result["observe"] = True  # opens the observations form
        if code == "student.report":
            result["report"] = True
        if code == "student.testreport":
            result["testreport"] = True  # opens the Test Report page
        if code == "config.ancillary":
            result["ancillary"] = True  # opens the page for choosing columns
        if code == "studenttestdata.export.testtemplate":
            result["testform"] = True  # asks for a class and a test name before running
        if code in markbook.MENUS:
            result["children"] = [node(c, l) for c, l in markbook.MENUS[code][1] if c not in BROWSER_HIDDEN]
        else:
            folder = entry_folder(code)
            if folder:
                result["folder"] = {
                    "mode": folder["mode"], "path": display_path(folder["path"]),
                    "accept": ",".join(sorted(folder.get("extensions", {".xlsx"}))),
                    "heading": folder.get("heading") or ("File to import" if folder["mode"] == "upload" else "File to export to"),
                }
        return result

    return {
        "code": ROOT_CODE,
        "label": "Markbook",
        "locked": False,
        "children": [node(c, l) for c, l in markbook.MENUS["main"][1] if c not in BROWSER_HIDDEN],
    }


def create_app() -> Flask:
    web = Flask(__name__)
    web.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_BYTES
    # inherited by the auto-restarted server, so pages already open keep working
    token = os.environ.get(TOKEN_VARIABLE) or secrets.token_urlsafe(24)
    router = Router()
    web.extensions["router"] = router
    web.extensions["csrf_token"] = token
    start_lock = threading.Lock()
    build = secrets.token_hex(8)  # changes on every restart, so open pages know to reload

    @web.after_request
    def stamp(response):
        response.headers["X-Markbook-Build"] = build
        return response

    @web.before_request
    def guard():
        if hostname(request.host) not in LOCAL_HOSTS and not web.config.get("ALLOW_REMOTE_HOSTS"):
            abort(403, "Host not allowed")
        if request.method == "POST" and request.headers.get("X-CSRF-Token") != token:
            abort(403, "Missing or invalid CSRF token")

    @web.errorhandler(400)
    @web.errorhandler(403)
    @web.errorhandler(404)
    @web.errorhandler(409)
    @web.errorhandler(413)
    def json_error(error):
        message = {413: "File too large (limit 32 MB)."}.get(error.code, error.description)
        return jsonify(error=message), error.code

    @web.get("/")
    def index():
        return render_template("index.html", csrf_token=token, live_reload=bool(web.config.get("LIVE_RELOAD")))

    @web.get("/api/menu")
    def api_menu():
        return jsonify(menu_tree())

    @web.get("/api/state")
    def api_state():
        return jsonify(
            teacher=markbook.ACTIVE_TEACHER,
            teachers=markbook.VALID_TEACHER_NAMES,
            dev=markbook.DEV,
            debug=markbook.DEBUG,
        )

    @web.get("/api/classes")
    def api_classes():
        """The active teacher's classes, for the drop-down on the test sheet form."""
        if not markbook.ACTIVE_TEACHER or not markbook.DB_PATH.exists():
            return jsonify(classes=[])
        connection = sqlite3.connect(markbook.DB_PATH)
        try:
            return jsonify(classes=name_game.classes(connection, markbook.ACTIVE_TEACHER))
        except sqlite3.OperationalError:  # no student table yet
            return jsonify(classes=[])
        finally:
            connection.close()

    @web.post("/api/teacher")
    def api_teacher():
        if router.job and router.job.running:
            abort(409, "A job is running.")
        wanted = str((request.get_json(silent=True) or {}).get("teacher", "")).strip()
        matches = [n for n in markbook.VALID_TEACHER_NAMES if n.casefold() == wanted.casefold()]
        if not matches:
            abort(404, f"Unknown teacher: {wanted!r}")
        markbook.ACTIVE_TEACHER = matches[0]
        return jsonify(teacher=matches[0])

    # --- running entries ---------------------------------------------------

    def run_target(code: str, raw: str) -> Path | None:
        """The file a run applies to: an existing one to import, or an export target."""
        folder = entry_folder(code)
        if not folder:
            return None
        upload = folder["mode"] == "upload"
        if not raw:
            if upload:
                abort(400, "Select a file first.")
            return None
        if "/" in raw or "\\" in raw:
            abort(400, "Enter a file name only, without folders.")
        if not upload and not Path(raw).suffix:
            raw += ".xlsx"
        try:
            name = clean_upload_name(raw, folder["extensions"] if upload else {".xlsx"})
        except ValueError as exc:
            abort(400, str(exc).replace("can be uploaded here", "can be used here"))
        path = folder["path"] / name
        if upload and not path.is_file():
            abort(404, f"File not found: {name}")
        return path

    @web.post("/api/run")
    def api_run():
        payload = request.get_json(silent=True) or {}
        code = markbook.current_code(str(payload.get("code", "")))
        if code not in markbook.ACTIONS or code in BROWSER_HIDDEN:
            abort(404, f"Not a runnable entry: {code!r}")
        if not markbook.ACTIVE_TEACHER and code not in markbook.PRE_TEACHER_CODES:
            abort(409, "No active teacher selected.")
        target = run_target(code, str(payload.get("file") or "").strip())
        with start_lock:
            if router.job and router.job.running:
                abort(409, "Another job is still running.")
            router.install()
            raw_options = payload.get("options")
            options = {
                key: str(raw_options.get(key) or "").strip()[:100] for key in ("classname", "title")
            } if isinstance(raw_options, dict) else None
            job = Job(code, target, options)
            job.thread = threading.Thread(target=run_job, args=(router, job), daemon=True)
            router.job = job
            job.thread.start()
        return jsonify(id=job.id)

    @web.get("/api/job")
    def api_job():
        job = router.job
        if job is None:
            return jsonify(id=None, running=False, prompt=None, output="", offset=0)
        since = max(0, request.args.get("since", default=0, type=int))
        output = job.output
        return jsonify(
            id=job.id, code=job.code, running=job.running, prompt=job.prompt,
            file=job.file.name if job.file else None,
            output=output[since:], offset=len(output),
        )

    @web.post("/api/job/answer")
    def api_answer():
        job = router.job
        if not job or not job.running or not job.answer(str((request.get_json(silent=True) or {}).get("text", ""))):
            abort(409, "No prompt is waiting for an answer.")
        return jsonify(ok=True)

    @web.post("/api/job/cancel")
    def api_cancel():
        if router.job and router.job.running:
            router.job.cancel()
        return jsonify(ok=True)

    # --- files -------------------------------------------------------------

    def folder_or_404(code: str) -> dict[str, Any]:
        folder = entry_folder(code)
        if not folder:
            abort(404, "This entry has no folder.")
        return folder

    @web.get("/api/files/<code>")
    def api_files(code: str):
        folder = folder_or_404(code)
        return jsonify(
            mode=folder["mode"], path=display_path(folder["path"]),
            files=list_folder(folder["path"], folder.get("extensions")),
        )

    @web.post("/api/files/<code>")
    def api_upload(code: str):
        folder = folder_or_404(code)
        if folder["mode"] != "upload":
            abort(404, "Files cannot be uploaded to this entry.")
        if router.job and router.job.running:
            abort(409, "A job is running; wait for it to finish before uploading.")
        uploads = request.files.getlist("files")
        if not uploads:
            abort(404, "No files received.")
        saved, rejected = [], []
        for upload in uploads:
            try:
                name = clean_upload_name(upload.filename, folder["extensions"])
                if upload.stream.read(4) != b"PK\x03\x04":  # .xlsx/.xlsm are zip files
                    raise ValueError(f"Not a valid {Path(name).suffix.lower()} file: {name}")
                upload.stream.seek(0)
                folder["path"].mkdir(parents=True, exist_ok=True)
                target = unique_path(folder["path"], name)
                upload.save(target)
                saved.append(target.name)
            except ValueError as exc:
                rejected.append(str(exc))
        return jsonify(saved=saved, rejected=rejected), (200 if saved else 400)

    @web.get("/api/files/<code>/<path:name>")
    def api_download(code: str, name: str):
        folder = folder_or_404(code)
        return send_from_directory(folder["path"], name, as_attachment=True)

    @web.get("/api/preview/<code>/<path:name>")
    def api_preview(code: str, name: str):
        """Show a workbook in the browser (browsers cannot render .xlsx themselves)."""
        folder = folder_or_404(code)
        path = safe_join(str(folder["path"]), name)
        if path is None or Path(path).suffix.lower() not in {".xlsx", ".xlsm"} or not Path(path).is_file():
            abort(404, "No such workbook.")
        try:
            sheets = preview_workbook(Path(path))
        except Exception as exc:  # corrupt or unsupported workbook
            return jsonify(error=f"Cannot read this workbook: {type(exc).__name__}"), 400
        return jsonify(name=Path(path).name, sheets=sheets,
                       max_rows=PREVIEW_MAX_ROWS, max_cols=PREVIEW_MAX_COLS)

    # --- name game ---------------------------------------------------------

    def database() -> sqlite3.Connection:
        if not markbook.ACTIVE_TEACHER:
            abort(409, "No active teacher selected.")
        return markbook.ensure_database()

    def roster(connection: sqlite3.Connection, require_photo: bool = True) -> dict[str, Any]:
        """The students for the teacher and class asked for, with the choices for both filters."""
        teachers = name_game.teachers(connection)
        teacher = request.args.get("teacher") or markbook.ACTIVE_TEACHER
        classes = name_game.classes(connection, teacher)
        classname = request.args.get("class") or name_game.ALL_CLASSES
        if classname != name_game.ALL_CLASSES and classname not in classes:
            classname = name_game.ALL_CLASSES
        cards, left_out = name_game.students(connection, teacher, classname, require_photo)
        return {"teacher": teacher, "teachers": sorted({*teachers, teacher}), "classes": classes,
                "classname": classname, "students": cards, "left_out": left_out}

    @web.get("/api/namegame")
    def api_name_game():
        connection = database()
        try:
            data = roster(connection)
            names = student_names.all_names(connection)
            for student in data["students"]:
                student.update(names.get(student["school_id"], student_names.BLANK))
            return jsonify(data)
        finally:
            connection.close()

    @web.post("/api/namegame/names/<school_id>")
    def api_save_names(school_id: str):
        payload = request.get_json(silent=True) or {}
        connection = database()
        try:
            check_student(connection, school_id, str(payload.get("teacher") or markbook.ACTIVE_TEACHER))
            try:
                return jsonify(student_names.save(
                    connection, school_id, payload.get("preferred_name"), payload.get("phonetic_spelling")))
            except ValueError as exc:
                abort(400, str(exc))
        finally:
            connection.close()

    @web.get("/api/namegame/ancillary/<school_id>")
    def api_student_ancillary(school_id: str):
        teacher = request.args.get("teacher") or markbook.ACTIVE_TEACHER
        connection = database()
        try:
            check_student(connection, school_id, teacher)
            return jsonify(columns=ancillary.student_values(connection, school_id, teacher, saved_columns()))
        finally:
            connection.close()

    def saved_columns() -> list[str]:
        try:
            return markbook.ancillary_columns()
        except ValueError as exc:  # also a typing mistake that stops config.json being valid JSON
            abort(400, f"config.json: {exc}")

    @web.get("/api/ancillary")
    def api_ancillary():
        """Every column that can be chosen. A saved one that is not in the database is listed too."""
        connection = database()
        try:
            columns = ancillary.columns(connection)
            students = ancillary.student_count(connection)
        finally:
            connection.close()
        saved, known = saved_columns(), {column["name"] for column in columns}
        columns += [{"name": name, "students": None} for name in saved if name not in known]
        return jsonify(columns=[{**column, "chosen": column["name"] in saved} for column in columns], students=students)

    @web.post("/api/ancillary")
    def api_save_ancillary():
        chosen = (request.get_json(silent=True) or {}).get("columns")
        connection = database()
        try:
            available = [column["name"] for column in ancillary.columns(connection)]
        finally:
            connection.close()
        saved = saved_columns()
        if not isinstance(chosen, list) or not all(isinstance(n, str) and (n in available or n in saved) for n in chosen):
            abort(400, "Unknown column.")
        columns = ancillary.in_order(chosen, saved, available)
        markbook.save_config_value("ancillary_columns", columns)
        return jsonify(saved=columns)

    @web.get("/api/namegame/photo/<int:row_id>")
    def api_name_game_photo(row_id: int):
        connection = database()
        try:
            row = connection.execute(
                "SELECT image_data FROM markbook_rows WHERE id=? AND status != 'DELETE'", (row_id,)
            ).fetchone()
        finally:
            connection.close()
        picture = markbook._normalise_image_bytes(row[0]) if row else None
        if not markbook._is_valid_image_bytes(picture):
            abort(404, "No photo.")
        kind = {b"\x89": "png", b"\xff": "jpeg", b"G": "gif", b"R": "webp"}[picture[:1]]
        return web.response_class(picture, mimetype=f"image/{kind}", headers={"Cache-Control": "no-store"})

    # --- observations ------------------------------------------------------

    @web.get("/api/observations")
    def api_observations():
        connection = database()
        try:
            data = roster(connection, require_photo=False)
            done = observations.observed(connection, data["teacher"])
        finally:
            connection.close()
        for student in data["students"]:
            student["observed"] = student["school_id"] in done
        data["items"] = [{"key": k, "title": t, "text": d} for k, t, d in observations.ITEMS]
        return jsonify(data)

    def check_student(connection: sqlite3.Connection, school_id: str, teacher: str) -> None:
        cards, _ = name_game.students(connection, teacher, require_photo=False)
        if school_id not in {card["school_id"] for card in cards}:
            abort(404, "No such student for this teacher.")

    @web.get("/api/observations/<school_id>")
    def api_observation(school_id: str):
        teacher = request.args.get("teacher") or markbook.ACTIVE_TEACHER
        connection = database()
        try:
            check_student(connection, school_id, teacher)
            return jsonify(observations.latest(connection, school_id, teacher))
        finally:
            connection.close()

    @web.post("/api/observations/<school_id>")
    def api_save_observation(school_id: str):
        payload = request.get_json(silent=True) or {}
        connection = database()
        try:
            teacher = str(payload.get("teacher") or markbook.ACTIVE_TEACHER)
            check_student(connection, school_id, teacher)
            try:
                observations.save(connection, school_id, teacher, payload.get("comments", ""), payload.get("ratings", {}))
            except ValueError as exc:
                abort(400, str(exc))
            return jsonify(observations.latest(connection, school_id, teacher))
        finally:
            connection.close()

    # --- student report ----------------------------------------------------

    def classmates_of(connection: sqlite3.Connection, school_id: str, teacher: str) -> set[str]:
        """Everyone in any of the student's classes with this teacher, the student included."""
        cards, _ = name_game.students(connection, teacher, require_photo=False)
        student = next(card for card in cards if card["school_id"] == school_id)
        return {
            card["school_id"] for classname in student["classes"].split(", ")
            for card in name_game.students(connection, teacher, classname, require_photo=False)[0]
        }

    @web.get("/api/report/<school_id>/tests")
    def api_test_report(school_id: str):
        """The student's tests question by question, for the Test Report page."""
        teacher = request.args.get("teacher") or markbook.ACTIVE_TEACHER
        connection = database()
        try:
            check_student(connection, school_id, teacher)
            markbook.ensure_msforms_schema(connection)
            return jsonify(
                preferred_name=student_names.all_names(connection).get(school_id, student_names.BLANK)["preferred_name"],
                tests=report.test_details(connection, school_id, classmates_of(connection, school_id, teacher)),
            )
        finally:
            connection.close()

    @web.get("/api/report/<school_id>")
    def api_report(school_id: str):
        teacher = request.args.get("teacher") or markbook.ACTIVE_TEACHER
        connection = database()
        try:
            check_student(connection, school_id, teacher)
            markbook.ensure_msforms_schema(connection)
            classmates = classmates_of(connection, school_id, teacher)
            return jsonify(
                preferred_name=student_names.all_names(connection).get(school_id, student_names.BLANK)["preferred_name"],
                tests=report.test_results(connection, school_id, classmates),
                observations=report.observation_history(connection, school_id, teacher),
                comments=observations.comment_history(connection, school_id, teacher),
                items=[{"key": k, "title": t} for k, t, _ in observations.ITEMS],
            )
        finally:
            connection.close()

    @web.post("/api/observations/<school_id>/comment/<int:comment_id>")
    def api_edit_comment(school_id: str, comment_id: int):
        payload = request.get_json(silent=True) or {}
        connection = database()
        try:
            teacher = str(payload.get("teacher") or markbook.ACTIVE_TEACHER)
            check_student(connection, school_id, teacher)
            try:
                observations.edit_comment(connection, school_id, teacher, comment_id, payload.get("text"))
            except ValueError as exc:
                abort(400, str(exc))
            except LookupError as exc:
                abort(404, str(exc))
            return jsonify(history=observations.comment_history(connection, school_id, teacher))
        finally:
            connection.close()

    return web


def serve(host: str = "127.0.0.1", port: int = 5000, reload: bool = False) -> None:
    """Run the web interface (blocks until Ctrl+C).

    reload restarts the server when a source file changes. It only works when this
    file is the program being run. Flask's interactive debugger stays off: it lets
    whoever reaches it run code.
    """
    markbook.ensure_database().close()
    web = create_app()
    if host not in LOCAL_HOSTS:
        web.config["ALLOW_REMOTE_HOSTS"] = True
        print("WARNING: listening beyond localhost. There is no login; anyone who can reach this port can use it.")
    print(f"Markbook web interface: http://{host}:{port}/  (Ctrl+C to stop)")
    if reload:
        os.environ[TOKEN_VARIABLE] = web.extensions["csrf_token"]
        web.config["TEMPLATES_AUTO_RELOAD"] = True
        web.config["LIVE_RELOAD"] = True  # open pages check for a restart and refresh themselves
        print("Auto-restart is on: the server restarts when the code changes (a running job is lost).")
    web.run(host=host, port=port, threaded=True, use_reloader=reload, use_debugger=False,
            extra_files=watched_files() if reload else None)


def watched_files() -> list[str]:
    """Page files that also restart the server, besides the Python modules.

    config/ is left out: the app writes config.json itself (e.g. DEV on/off).
    New files are only watched from the next restart.
    """
    here = Path(__file__).resolve().parent
    files = [*(here / "templates").rglob("*"), *(here / "static").rglob("*")]
    return [str(f) for f in files if f.is_file() and "__pycache__" not in f.parts]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Markbook web interface")
    parser.add_argument("--host", default="127.0.0.1", help="interface to listen on (default: localhost only)")
    parser.add_argument("--port", type=int, default=5000)
    parser.add_argument("--teacher", help="active teacher (default: from the config file)")
    parser.add_argument("--reload", action=argparse.BooleanOptionalAction, default=markbook.AUTO_RELOAD,
                        help="restart when the code changes (default: AUTO_RELOAD in the config, on)")
    args = parser.parse_args(argv)

    if args.teacher:
        if args.teacher not in markbook.VALID_TEACHER_NAMES:
            parser.error(f"unknown teacher: {args.teacher}")
        markbook.ACTIVE_TEACHER = args.teacher
    serve(args.host, args.port, args.reload)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
