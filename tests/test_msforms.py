import sqlite3
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

import app


def test_extract_quiz_name_and_classname():
    name = "Y9 Problem solving with Python Assessment (Computing 9B3_Co1_b 2026-27 (HBS))(1-22).xlsx"
    assert app.extract_quiz_name(name) == "Y9 Problem solving with Python Assessment"
    assert app.extract_classname(name) == "9B3_Co1_b"


def test_leading_zero_and_name_matching():
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]
    assert app.school_id_text("00421") == "00421"
    assert app.match_forms_name("Ada Lovelace (A Lovelace)", master) == "00421"


def test_submission_selection_latest_and_tie():
    rows = [
        {"Completion time": datetime(2026, 12, 1, 10, 0)},
        {"Completion time": datetime(2026, 12, 2, 10, 0)},
    ]
    assert app.choose_submission(rows) is rows[1]
    assert app.choose_submission([rows[1], {"Completion time": "2026-12-02T10:00:00"}]) is None


def test_msforms_import_updates_test_and_marks(tmp_path, monkeypatch, capsys):
    db = tmp_path / "markbook.db"
    workbook = tmp_path / "Y9 Maths (9B3_Co1_b 2026-27)(1-22).xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Total points", "Completion time", "What is 1 + 1?", "Points - What is 1 + 1?"])
    ws.append(["Ada Lovelace (A Lovelace)", 1, datetime(2026, 12, 2, 10, 0), "2", 1])
    wb.save(workbook)

    monkeypatch.setattr(app, "DB_PATH", db)
    monkeypatch.setattr(app, "confirm_quiz_classname", lambda path: "9B3_Co1_b")

    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3_CO1_B"}]
    result = app.import_msforms_test(workbook, master)

    assert result["question_count"] == 1
    assert result["imported_students"] == 1
    assert result["imported_marks"] == 1

    connection = sqlite3.connect(db)
    assert connection.execute("SELECT student_id FROM Student").fetchall() == [("00421",)]
    assert connection.execute("SELECT mark_awarded, student_answer FROM TestQuestionMark").fetchone() == (1, "2")
    connection.close()

    app.import_msforms_test(workbook, master)
    connection = sqlite3.connect(db)
    assert connection.execute("SELECT COUNT(*) FROM Test").fetchone()[0] == 1
    assert connection.execute("SELECT COUNT(*) FROM TestQuestion").fetchone()[0] == 1
    connection.close()
