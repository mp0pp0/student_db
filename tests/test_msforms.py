import sqlite3
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

import pytest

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


MASTER = [
    {"Forename": "Andrei", "Surname": "Blinov", "school_id": "00421", "classname": "9B3_CO1_B"},
    {"Forename": "Ada", "Surname": "Lovelace", "school_id": "00422", "classname": "9B3_CO1_B"},
]


def _forms_file(tmp_path, names):
    workbook = tmp_path / "Y9 Maths (9B3_Co1_b 2026-27)(1-22).xlsx"
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Total points", "Completion time", "What is 1 + 1?", "Points - What is 1 + 1?"])
    for name in names:
        ws.append([name, 1, datetime(2026, 12, 2, 10, 0), "2", 1])
    wb.save(workbook)
    return workbook


def test_suggest_match_finds_typo_but_not_strangers():
    assert app.suggest_forms_match("Andrew Blinov (X - 9R2)", MASTER)["school_id"] == "00421"
    assert app.suggest_forms_match("Someone Else", MASTER) is None
    assert app.suggest_forms_match("Andrew Blinov", MASTER, exclude={"00421"}) is None


def test_fuzzy_match_accepted_imports_student(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    monkeypatch.setattr(app, "confirm_quiz_classname", lambda path: "9B3_Co1_b")
    monkeypatch.setattr("builtins.input", lambda prompt: "y")

    result = app.import_msforms_test(_forms_file(tmp_path, ["Andre Blinof (X - 9R2)", "Ada Lovelace"]), MASTER)

    assert result["imported_students"] == 2
    assert result["unmatched"] == []
    assert "WARNING" not in capsys.readouterr().out


def test_fuzzy_match_declined_is_reported(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    monkeypatch.setattr(app, "confirm_quiz_classname", lambda path: "9B3_Co1_b")
    monkeypatch.setattr("builtins.input", lambda prompt: "n")

    result = app.import_msforms_test(_forms_file(tmp_path, ["Andre Blinof (X - 9R2)", "Nobody Known"]), MASTER)

    assert result["imported_students"] == 0
    assert result["unmatched"] == ["Andre Blinof (X - 9R2)", "Nobody Known"]
    output = capsys.readouterr().out
    assert "2 response(s) not matched" in output and "Nobody Known" in output


def test_name_parts_link_automatically_when_only_one_contender(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    monkeypatch.setattr(app, "confirm_quiz_classname", lambda path: "9B3_Co1_b")
    monkeypatch.setattr("builtins.input", lambda prompt: pytest.fail(f"should not ask: {prompt}"))

    result = app.import_msforms_test(_forms_file(tmp_path, ["Andrew Blinov (X - 9R2)", "Ada Lovelace"]), MASTER)

    assert result["imported_students"] == 2
    assert result["unmatched"] == []
    assert len(result["auto_linked"]) == 1
    assert "Linked automatically" in capsys.readouterr().out


def test_no_automatic_link_with_two_contenders_or_one_name_part():
    andrei = {"Forename": "Andrei", "Surname": "Blinov", "school_id": "1"}
    andrea = {"Forename": "Andrea", "Surname": "Blinov", "school_id": "2"}
    anna = {"Forename": "Anna", "Surname": "Blinov", "school_id": "3"}
    assert app.auto_forms_match("Andrew Blinov", [andrei, andrea]) is None
    assert app.auto_forms_match("Andrew Blinov", [andrei, anna]) == andrei
    assert app.auto_forms_match("Blinov", [andrei]) is None
    assert app.auto_forms_match("John Blinov", [andrei]) is None  # shared surname only
    assert app.auto_forms_match("Andrew Blinov", [andrei], exclude={"1"}) is None
