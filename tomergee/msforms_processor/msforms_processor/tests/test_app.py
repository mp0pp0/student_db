from pathlib import Path

import openpyxl
import pytest
from datetime import datetime

import app


def make_workbook(path: Path, headings, rows):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(headings)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    workbook.close()


def test_spreadsheet_files_filters_and_sorts(tmp_path):
    (tmp_path / "b.xlsx").touch()
    (tmp_path / "A.xlsx").touch()
    (tmp_path / "ignore.xls").touch()
    assert [p.name for p in app.spreadsheet_files(tmp_path)] == ["A.xlsx", "b.xlsx"]


def test_choose_one_requires_exactly_one(monkeypatch):
    files = [Path("a.xlsx"), Path("b.xlsx")]
    answers = iter(["0", "1,2", "2"])
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    assert app.choose_one(files) == files[1]


def test_choose_many_accepts_valid_order_without_duplicates(monkeypatch):
    files = [Path("a.xlsx"), Path("b.xlsx")]
    answers = iter(["1, 1", "0,2", "2,1"])
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    assert app.choose_many(files) == [files[1], files[0]]


def test_name_words_ignores_case_spaces_order_and_keeps_repetitions():
    counter = app.name_words("  Ann   Marie  Smith ")
    assert counter == app.name_words("smith ANN marie")
    assert app.name_words("Ann Ann Smith") != app.name_words("Ann Smith")


def test_matching_name_removes_trailing_parenthesised_text():
    assert app.matching_name("Darsh Santosh Kumar (DSantoshKumar212505 - 9C2)") == "Darsh Santosh Kumar"
    assert app.matching_name("Mary Jane (JSmith)") == "Mary Jane"


def test_actual_datetime_accepts_excel_numbers_and_strings():
    assert app.actual_datetime("2026-12-05 12:30") == datetime(2026, 12, 5, 12, 30)
    assert app.actual_datetime(openpyxl.utils.datetime.to_excel(datetime(2026, 12, 5, 13, 45))) == datetime(2026, 12, 5, 13, 45)
    assert app.actual_datetime("not a date") is None


def test_read_master_preserves_leading_zero_school_ids(tmp_path):
    path = tmp_path / "master.xlsx"
    make_workbook(path, ["Forename", "Surname", "school_id", "classname"], [["Ada", "Lovelace", "00421", "9B3CO1_B"]])
    records, headings = app.read_master(path)
    assert records == [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]


def test_confirm_mapping_auto_accepts_exact_heading_names():
    assert app.confirm_mapping(["Name", "Total points"], ["Name", "Total points", "Other"]) == {
        "Name": "Name",
        "Total points": "Total points",
    }


def test_confirm_mapping_requires_manual_confirmation(monkeypatch):
    answers = iter(["2"])
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    mapping = app.confirm_mapping(["Forename"], ["Pupil name", "First name"])
    assert mapping == {"Forename": "First name"}


def test_choose_submission_uses_latest_readable_datetime():
    chosen, reason = app.choose_submission([
        {"Name": "A", "Completion time": "2026-12-05 09:00"},
        {"Name": "A", "Completion time": "2026-12-05 11:00"},
    ])
    assert reason is None
    assert chosen["Completion time"] == "2026-12-05 11:00"


def test_choose_submission_flags_ties():
    chosen, reason = app.choose_submission([
        {"Name": "A", "Completion time": "2026-12-05 11:00"},
        {"Name": "A", "Completion time": "2026-12-05 11:00"},
    ])
    assert chosen is None
    assert "tied" in reason


def test_choose_submission_flags_missing_when_it_prevents_choice():
    chosen, reason = app.choose_submission([
        {"Name": "A", "Completion time": None},
        {"Name": "A", "Completion time": "2026-12-05 11:00"},
    ])
    assert chosen is None
    assert "missing or unreadable" in reason


def test_build_report_creates_exact_cartesian_rows_and_statuses(tmp_path):
    output = tmp_path / "report.xlsx"
    masters = [
        {"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421"},
        {"Forename": "Grace", "Surname": "Hopper", "school_id": "00422"},
    ]
    quiz1 = {
        "label": "Quiz 1",
        "headings": ["Name", "Total points", "Completion time", "Answer"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [{
            "Name": "Ada Lovelace (A L)",
            "Total points": 8,
            "Completion time": "2026-12-05 10:00",
            "values": {"Name": "Ada Lovelace (A L)", "Total points": 8, "Completion time": "2026-12-05 10:00", "Answer": "B"},
        }],
    }
    quiz2 = {
        "label": "Quiz 2",
        "headings": ["Name", "Total points", "Completion time", "Comment"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [],
    }

    counts = app.build_report(masters, [quiz1, quiz2], output)
    assert counts == {"master_students": 2, "quizzes": 2, "data_rows": 4}

    workbook = openpyxl.load_workbook(output, data_only=True)
    sheet = workbook["Report"]
    headers = [cell.value for cell in sheet[1]]
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 4
    assert [row[headers.index("Quiz")] for row in rows] == ["Quiz 1", "Quiz 1", "Quiz 2", "Quiz 2"]
    ada = rows[0]
    grace = rows[1]
    assert ada[headers.index("Status")] == "PRESENT"
    assert ada[headers.index("Total points")] == 8
    assert grace[headers.index("Status")] == "MISSING"
    assert grace[headers.index("school_id")] == "00422"
    workbook.close()


def test_build_report_keeps_present_on_zero_points(tmp_path):
    output = tmp_path / "report.xlsx"
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421"}]
    quiz = {
        "label": "Quiz",
        "headings": ["Name", "Total points", "Completion time"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [{
            "Name": "Ada Lovelace (AL)", "Total points": 0,
            "Completion time": "2026-12-05 10:00",
            "values": {"Name": "Ada Lovelace (AL)", "Total points": 0, "Completion time": "2026-12-05 10:00"},
        }],
    }
    app.build_report(master, [quiz], output)
    workbook = openpyxl.load_workbook(output, data_only=True)
    row = list(workbook["Report"].iter_rows(min_row=2, values_only=True))[0]
    headers = [cell.value for cell in workbook["Report"][1]]
    assert row[headers.index("Status")] == "PRESENT"
    assert row[headers.index("Total points")] == 0
    workbook.close()


def test_build_report_review_sheet_explains_unresolved_matches(tmp_path):
    output = tmp_path / "report.xlsx"
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421"}]
    quiz = {
        "label": "Quiz",
        "headings": ["Name", "Total points", "Completion time"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [{"Name": "Unknown Person (ID)", "Total points": 5, "Completion_time": "2026-12-05 10:00", "values": {}}],
    }
    app.build_report(master, [quiz], output)
    workbook = openpyxl.load_workbook(output, data_only=True)
    review = workbook["Review"]
    assert review.title == "Review"
    assert "Unresolved name matches can leave a student marked MISSING" in str(review["C2"].value)
    assert review["C3"].value == "Unmatched name: no master record has exactly the same name words"
    workbook.close()


def test_build_report_flags_tied_submission_on_review_and_keeps_present(tmp_path):
    output = tmp_path / "report.xlsx"
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421"}]
    quiz = {
        "label": "Quiz",
        "headings": ["Name", "Total points", "Completion time"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [
            {"Name": "Ada Lovelace (A)", "Total points": 5, "Completion time": "2026-12-05 10:00", "values": {}},
            {"Name": "Ada Lovelace (A)", "Total points": 7, "Completion time": "2026-12-05 10:00", "values": {}},
        ],
    }
    app.build_report(master, [quiz], output)
    workbook = openpyxl.load_workbook(output, data_only=True)
    report_headers = [cell.value for cell in workbook["Report"][1]]
    report_row = list(workbook["Report"].iter_rows(min_row=2, values_only=True))[0]
    assert report_row[report_headers.index("Status")] == "PRESENT"
    assert workbook["Review"]["C3"].value == "Ambiguous latest submission: Completion time is tied"
    workbook.close()


def test_extract_classname_from_quiz_filename():
    name = "Y9 Problem solving with Python Assessment (Computing 9B3_Co1_b 2026-27 (HBS))(1-22).xlsx"
    assert app.extract_classname(name) == "9B3Co1_b"


def test_normalize_classname_matches_master_format():
    assert app.normalize_classname("9B3_Co1_b") == app.normalize_classname("9B3CO1B")


def test_confirm_quiz_classname_accepts_extracted_value(monkeypatch):
    answers = iter(["y"])
    monkeypatch.setattr("builtins.input", lambda prompt="": next(answers))
    path = Path("Y9 Problem solving (Computing 9B3_Co1_b 2026-27).xlsx")
    assert app.confirm_quiz_classname(path) == "9B3Co1_b"


def test_build_report_filters_master_students_by_confirmed_class(tmp_path):
    output = tmp_path / "class_report.xlsx"
    masters = [
        {"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"},
        {"Forename": "Grace", "Surname": "Hopper", "school_id": "00422", "classname": "9A3CO1_B"},
    ]
    quiz = {
        "label": "Quiz",
        "classname": "9B3Co1_b",
        "headings": ["Name", "Total points", "Completion time"],
        "mapping": {"Name": "Name", "Total points": "Total points", "Completion time": "Completion time"},
        "rows": [{
            "Name": "Ada Lovelace (A)", "Total points": 5,
            "Completion time": "2026-12-05 10:00",
            "values": {"Name": "Ada Lovelace (A)", "Total points": 5, "Completion time": "2026-12-05 10:00"},
        }],
    }

    counts = app.build_report(masters, [quiz], output)
    assert counts["data_rows"] == 1

    workbook = openpyxl.load_workbook(output, data_only=True)
    sheet = workbook["Report"]
    headers = [cell.value for cell in sheet[1]]
    row = list(sheet.iter_rows(min_row=2, values_only=True))[0]
    assert row[headers.index("Forename")] == "Ada"
    assert row[headers.index("Status")] == "PRESENT"
    workbook.close()


def test_extract_quiz_name_before_first_bracket():
    name = "Y9\xa0 Problem solving with Python Assessment (Computing 9B3_Co1_b 2026-27 (HBS))(1-22).xlsx"
    assert app.extract_quiz_name(name) == "Y9\xa0 Problem solving with Python Assessment"


def test_next_output_path_uses_processed_folder_and_master_name(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "PROCESSED_DIR", tmp_path)
    forms = tmp_path / "Y9 Problem solving with Python Assessment (Computing 9B3_Co1_b 2026-27 (HBS))(1-22).xlsx"
    output = app.next_output_path([forms])
    assert output == tmp_path / "Y9 Problem solving with Python Assessment (Computing 9B3_Co1_b 2026-27 (HBS))(1-22) PROCESSED.xlsx"


def test_load_config_supports_local_master_spreadsheet(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "ROOT", tmp_path)
    config_folder = tmp_path / "config"
    config_folder.mkdir()
    config_path = config_folder / "config.json"
    monkeypatch.setattr(app, "CONFIG_PATH", config_path)
    config_path.write_text('{"master_spreadsheet":"master.xlsx","forms_folder":"forms","processed_folder":"processed"}', encoding="utf-8")
    (tmp_path / "master.xlsx").touch()
    config = app.load_config()
    assert config["master_spreadsheet"] == str((tmp_path / "master.xlsx").resolve())


def test_write_quiz_scores_hashable_name_matching(tmp_path):
    from modules.master_writer import write_quiz_scores

    master = tmp_path / "Master.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(["Forename", "Surname", "school_id", "classname"])
    sheet.append(["Ada", "Lovelace", "00421", "9B3CO1_B"])
    workbook.save(master)
    workbook.close()

    records = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]
    quiz = {
        "label": "Y9 Problem solving with Python Assessment",
        "classname": "9B3Co1_b",
        "rows": [{
            "Name": "Ada Lovelace (AL)",
            "Total points": 8,
            "Completion time": "2026-12-05 10:00",
        }],
    }

    write_quiz_scores(master, records, quiz)

    workbook = openpyxl.load_workbook(master, data_only=True)
    sheet = workbook.active
    assert sheet.cell(1, 5).value == "Y9 Problem solving with Python Assessment"
    assert sheet.cell(2, 5).value == 8
    workbook.close()


def test_export_test_data_creates_flat_excel_table(tmp_path, monkeypatch):
    import sqlite3

    database = tmp_path / "markbook.db"
    connection = sqlite3.connect(database)
    connection.executescript("""
        CREATE TABLE Student (student_id INTEGER PRIMARY KEY);
        CREATE TABLE Test (test_id INTEGER PRIMARY KEY, title TEXT NOT NULL);
        CREATE TABLE TestQuestion (
            question_id INTEGER PRIMARY KEY,
            test_id INTEGER NOT NULL,
            question_label TEXT NOT NULL,
            display_order INTEGER NOT NULL,
            max_mark INTEGER NOT NULL,
            FOREIGN KEY (test_id) REFERENCES Test(test_id)
        );
        CREATE TABLE TestQuestionMark (
            student_id INTEGER NOT NULL,
            question_id INTEGER NOT NULL,
            mark_awarded INTEGER NOT NULL,
            PRIMARY KEY (student_id, question_id),
            FOREIGN KEY (student_id) REFERENCES Student(student_id),
            FOREIGN KEY (question_id) REFERENCES TestQuestion(question_id)
        );
        INSERT INTO Student VALUES (101), (102);
        INSERT INTO Test VALUES (1, 'Networks Test');
        INSERT INTO TestQuestion VALUES
            (11, 1, 'Q1', 1, 3),
            (12, 1, 'Q2', 2, 5);
        INSERT INTO TestQuestionMark VALUES
            (101, 11, 3),
            (101, 12, 4),
            (102, 11, 2);
    """)
    connection.close()

    monkeypatch.setattr(app, "MARKBOOK_DB", database)
    output = app.export_test_data(tmp_path / "test-data.xlsx")

    workbook = openpyxl.load_workbook(output, data_only=True)
    sheet = workbook["Test Data"]
    headers = [cell.value for cell in sheet[1]]
    rows = list(sheet.iter_rows(min_row=2, values_only=True))

    assert headers == [
        "student_id", "test_id", "test_title", "question_id",
        "question_label", "display_order", "max_mark", "mark_awarded",
        "student_answer",
    ]
    assert len(rows) == 4
    assert rows[0] == (101, 1, "Networks Test", 11, "Q1", 1, 3, 3, None)
    assert rows[3] == (102, 1, "Networks Test", 12, "Q2", 2, 5, None, None)
    workbook.close()


def test_extract_test_questions_pairs_answer_and_points_columns():
    headings = [
        "Name", "Completion time", "Total points",
        "What is 1 + 1?", "Points - What is 1 + 1?",
        "List two colours", "Points - List two colours",
    ]
    questions = app.extract_test_questions(headings)
    assert [question["question_label"] for question in questions] == [
        "What is 1 + 1?", "List two colours"
    ]
    assert [question["display_order"] for question in questions] == [1, 2]


def test_extract_custom_test_questions_pairs_numbered_groups():
    headings = [
        "Name", "school_id", "classname", "Test title",
        "Question 1 label", "Question 1 mark", "Question 1 max mark",
        "Question 2 label", "Question 2 mark", "Question 2 max mark",
    ]
    questions = app.extract_custom_test_questions(headings)
    assert [question["number"] for question in questions] == [1, 2]
    assert questions[0]["mark_heading"] == "Question 1 mark"


def test_import_custom_test_matches_by_school_id_and_creates_database_data(tmp_path, monkeypatch):
    import sqlite3

    database = tmp_path / "markbook.db"
    connection = sqlite3.connect(database)
    connection.executescript("""
        PRAGMA foreign_keys = ON;
        CREATE TABLE Student (student_id TEXT PRIMARY KEY);
        CREATE TABLE Test (test_id INTEGER PRIMARY KEY, title TEXT NOT NULL);
        CREATE TABLE TestQuestion (
            question_id INTEGER PRIMARY KEY,
            test_id INTEGER NOT NULL,
            question_label TEXT NOT NULL,
            display_order INTEGER NOT NULL,
            max_mark INTEGER NOT NULL,
            FOREIGN KEY (test_id) REFERENCES Test(test_id)
        );
        CREATE TABLE TestQuestionMark (
            student_id TEXT NOT NULL,
            question_id INTEGER NOT NULL,
            mark_awarded INTEGER,
            PRIMARY KEY (student_id, question_id),
            FOREIGN KEY (student_id) REFERENCES Student(student_id),
            FOREIGN KEY (question_id) REFERENCES TestQuestion(question_id)
        );
    """)
    connection.close()

    custom = tmp_path / "custom_scores.xlsx"
    make_workbook(custom, [
        "Name", "school_id", "classname", "Test title",
        "Question 1 label", "Question 1 mark", "Question 1 max mark",
        "Question 2 label", "Question 2 mark", "Question 2 max mark",
    ], [[
        "Ada Lovelace", "00421", "9B3CO1_B", "Custom Networks Test",
        "IP address", 3, 3, "Protocols", 4, 5,
    ]])

    monkeypatch.setattr(app, "MARKBOOK_DB", database)
    result = app.import_custom_test(custom, [{
        "Forename": "Ada",
        "Surname": "Lovelace",
        "school_id": "00421",
        "classname": "9B3CO1_B",
    }])

    assert result["test_title"] == "Custom Networks Test"
    assert result["question_count"] == 2
    assert result["imported_students"] == 1
    assert result["imported_marks"] == 2

    connection = sqlite3.connect(database)
    assert connection.execute("SELECT student_id FROM Student").fetchall() == [("00421",)]
    assert connection.execute(
        "SELECT question_label, display_order, max_mark FROM TestQuestion ORDER BY display_order"
    ).fetchall() == [("IP address", 1, 3), ("Protocols", 2, 5)]
    assert connection.execute(
        "SELECT mark_awarded FROM TestQuestionMark ORDER BY question_id"
    ).fetchall() == [(3,), (4,)]
    connection.close()


def test_msforms_import_displays_input_directory(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(app, "FORMS_DIR", tmp_path)
    with pytest.raises(ValueError, match="No .xlsx files"):
        app.import_msforms_test()
    assert f"Looking for Microsoft Forms Excel files in: {tmp_path}" in capsys.readouterr().out


def test_custom_import_displays_input_directory(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(app, "CUSTOM_DIR", tmp_path)
    with pytest.raises(ValueError, match="No .xlsx files"):
        app.import_custom_test()
    assert f"Looking for custom Excel files in: {tmp_path}" in capsys.readouterr().out
