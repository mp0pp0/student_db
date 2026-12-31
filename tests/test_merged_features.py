import sqlite3
from datetime import datetime

from openpyxl import Workbook, load_workbook
from PIL import Image
import xlsxwriter

import app
from modules import quiz_report


def make(path, rows):
    workbook = Workbook()
    for row in rows:
        workbook.active.append(row)
    workbook.save(path)
    return path


MASTER = [
    ["Forename", "Surname", "school_id", "classname", "Quiz"],
    ["Ada", "Lovelace", "00421", "9B3CO1_B", None],
    ["Grace", "Hopper", "00422", "9B3CO1_B", None],
    ["Alan", "Turing", "00423", "9A3CO1_B", 7],
]


def quiz(tmp_path):
    path = make(tmp_path / "forms.xlsx", [
        ["Name", "Total points", "Completion time"],
        ["Ada Lovelace (AL)", 8, datetime(2026, 12, 5, 10)],
        ["Someone Else", 3, datetime(2026, 12, 5, 11)],
    ])
    return quiz_report.read_quiz(path, "Quiz", "9B3_Co1_b", app.confirm_mapping)


def mark_column(rows):
    return rows[0].index("mark_awarded")


def test_test_export_includes_student_name_and_form(tmp_path, monkeypatch):
    import json
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    custom = make(tmp_path / "custom.xlsx", [
        ["Name", "school_id", "classname", "Test title", "Question 1 label", "Question 1 mark", "Question 1 max mark"],
        ["Ada Lovelace", "00421", "9B3CO1_B", "Networks", "IP address", 2, 3],
    ])
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]
    app.import_custom_test(custom, master)
    connection = sqlite3.connect(app.DB_PATH)
    connection.execute(
        "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
        "source_sheet, source_row, row_data_json, imported_at) VALUES (?,?,?,?,?,?,?,?,?,?)",
        ("00421", "9B3CO1_B", "MZP", "2026-12-01", "CREATE", "w.xlsx", "s", 2,
         json.dumps({"Forename": "Ada", "Surname": "Lovelace", "Form": "9S2", "Form Tutor Initials": "XYZ"}),
         "2026-12-01T00:00:00Z"),
    )
    connection.commit()
    connection.close()

    rows = list(load_workbook(app.export_test_data(tmp_path / "out.xlsx")).active.values)

    assert rows[1][:6] == ("00421", "Ada", "Lovelace", "9B3CO1_B", "9S2", "XYZ")


def test_custom_import_and_test_export(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    custom = make(tmp_path / "custom.xlsx", [
        ["Name", "school_id", "classname", "Test title", "Question 1 label", "Question 1 mark", "Question 1 max mark"],
        ["Ada Lovelace", "00421", "9B3CO1_B", "Networks", "IP address", 2, 3],
        ["Nobody Known", None, None, "Networks", "IP address", 1, 3],
    ])
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]

    result = app.import_custom_test(custom, master)
    app.import_custom_test(custom, master)

    assert (result["imported_students"], result["imported_marks"]) == (1, 1)
    assert result["skipped"] == ["Nobody Known"]
    connection = sqlite3.connect(app.DB_PATH)
    assert connection.execute("SELECT COUNT(*) FROM TestQuestionMark").fetchone()[0] == 1
    connection.close()
    rows = list(load_workbook(app.export_test_data(tmp_path / "out.xlsx")).active.values)
    assert rows[0][:6] == ("student_id", "forename", "surname", "classname", "form", "form_tutor")
    assert rows[1][0] == "00421" and rows[1][mark_column(rows)] == 2


def test_custom_import_stores_answers_and_reimport_updates_them(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    head = ["Name", "school_id", "Test title", "Question 1 label", "Question 1 mark", "Question 1 max mark", "Question 1 answer",
            "Question 2 label", "Question 2 mark", "Question 2 max mark", "Question 2 answer"]
    master = [{"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}]

    def answers():
        connection = sqlite3.connect(app.DB_PATH)
        try:
            return connection.execute(
                "SELECT q.question_label, m.mark_awarded, m.student_answer FROM TestQuestionMark m "
                "JOIN TestQuestion q USING (question_id) ORDER BY q.display_order").fetchall()
        finally:
            connection.close()

    # a number as the answer stays whole; an answer with no mark is still kept
    app.import_custom_test(make(tmp_path / "a.xlsx", [head, ["Ada Lovelace", "00421", "Quiz", "Sum", 2, 3, 4, "Why", None, 5, "  Because  "]]), master)
    assert answers() == [("Sum", 2, "4"), ("Why", None, "Because")]

    # re-importing updates the marks and answers in place
    app.import_custom_test(make(tmp_path / "b.xlsx", [head, ["Ada Lovelace", "00421", "Quiz", "Sum", 3, 3, "four", "Why", 4, 5, None]]), master)
    assert answers() == [("Sum", 3, "four"), ("Why", 4, None)]

    # a file without answer columns leaves the stored answers alone
    app.import_custom_test(make(tmp_path / "c.xlsx", [head[:6], ["Ada Lovelace", "00421", "Quiz", "Sum", 1, 3]]), master)
    assert answers() == [("Sum", 1, "four"), ("Why", 4, None)]


def test_test_template_has_an_answer_column_for_each_question(tmp_path):
    from modules import custom_tests, test_template

    path = tmp_path / "sheet.xlsx"
    test_template.write(path, "Quiz", "10A", [{"forename": "Ada", "surname": "Lovelace", "school_id": "1"}])
    headings = [cell.value for cell in load_workbook(path).active[1]]
    assert headings[5:9] == ["Question 1 label", "Question 1 mark", "Question 1 max mark", "Question 1 answer"]
    questions = custom_tests.extract_questions(headings)
    assert len(questions) == test_template.QUESTIONS and all(q["answer"] is not None for q in questions)


def test_report_statuses_and_review(tmp_path):
    master = [dict(zip(MASTER[0][:4], row[:4])) for row in MASTER[1:]]
    output = tmp_path / "report.xlsx"
    counts = quiz_report.build_report(master, [quiz(tmp_path)], output, app.parse_completion_time)
    assert counts == {"quizzes": 1, "data_rows": 2, "review_rows": 1}
    rows = list(load_workbook(output)["Report"].values)
    assert [(row[2], row[4], row[5]) for row in rows[1:]] == [("00421", "PRESENT", 8), ("00422", "MISSING", None)]


def test_scores_update_master_with_backup_and_keep_other_classes(tmp_path):
    master = make(tmp_path / "master.xlsx", MASTER)
    target = quiz_report.write_quiz_scores(
        master, [quiz(tmp_path)], app.confirm_mapping, app.parse_completion_time, tmp_path / "out"
    )
    assert target == master
    assert [row[4] for row in list(load_workbook(master).active.values)[1:]] == [8, None, 7]
    assert len(list((tmp_path / "out").glob("master backup *.xlsx"))) == 1


def test_scores_never_overwrite_a_master_with_in_cell_photos(tmp_path):
    picture = tmp_path / "photo.png"
    Image.new("RGB", (4, 4), "red").save(picture)
    master = tmp_path / "master.xlsx"
    workbook = xlsxwriter.Workbook(master)
    sheet = workbook.add_worksheet()
    sheet.write_row(0, 0, ["Forename", "Surname", "school_id", "classname", "Photo"])
    sheet.write_row(1, 0, ["Ada", "Lovelace", "00421", "9B3CO1_B"])
    sheet.embed_image(1, 4, str(picture))
    workbook.close()
    original = master.read_bytes()

    target = quiz_report.write_quiz_scores(
        master, [quiz(tmp_path)], app.confirm_mapping, app.parse_completion_time, tmp_path / "out"
    )

    assert target != master and master.read_bytes() == original
    assert list(load_workbook(target).active.values)[1][4:] == (None, 8)


def test_master_records_come_from_the_database(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "db" / "markbook.db")
    app.ensure_database().close()
    connection = sqlite3.connect(app.DB_PATH)
    connection.executemany(
        "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
        "source_sheet, source_row, row_data_json, imported_at) VALUES (?,?,?,?,?,?,?,?,?,?)",
        [
            ("00421", "9B3CO1_B", "MZP", "d", "CREATE", "w", "s", 2, '{"Forename":"Ada","Surname":"Lovelace"}', "t"),
            ("00422", "9B3CO1_B", "MZP", "d", "DELETE", "w", "s", 3, '{"Forename":"Gone","Surname":"Student"}', "t"),
        ],
    )
    connection.commit()
    connection.close()

    assert app.read_master_from_db() == [
        {"Forename": "Ada", "Surname": "Lovelace", "school_id": "00421", "classname": "9B3CO1_B"}
    ]


def test_collated_export_has_one_row_per_student_and_a_column_per_test(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "DB_PATH", tmp_path / "markbook.db")
    app.ensure_database().close()
    connection = sqlite3.connect(app.DB_PATH)
    app.ensure_msforms_schema(connection)
    for row, (school_id, surname, status) in enumerate(
        (("1", "Adams", "CREATE"), ("2", "Brown", "CREATE"), ("3", "Gone", "DELETE")), start=2
    ):
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
            "source_sheet, source_row, row_data_json, imported_at) VALUES (?, '10A', 'DFB', '2026-12-02', ?, 'x', 'x', ?, ?, 'now')",
            (school_id, status, row, f'{{"Forename": "F{school_id}", "Surname": "{surname}"}}'),
        )
    connection.execute("INSERT INTO Student (student_id) VALUES ('1')")
    for test_id, title in ((1, "Loops"), (2, "Lists")):
        connection.execute("INSERT INTO Test (test_id, title) VALUES (?, ?)", (test_id, title))
        for order in (1, 2):
            question_id = test_id * 10 + order
            connection.execute(
                "INSERT INTO TestQuestion (question_id, test_id, question_label, display_order, max_mark) VALUES (?, ?, ?, ?, 2)",
                (question_id, test_id, f"Q{order}", order),
            )
            if test_id == 1:
                connection.execute(
                    "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded) VALUES ('1', ?, ?)",
                    (question_id, order),
                )
    connection.commit()
    connection.close()

    rows = list(load_workbook(app.export_collated_results(tmp_path / "out.xlsx")).active.values)

    assert rows[0][6:] == ("Loops (out of 4)", "Lists (out of 4)")
    assert [(r[0], r[2], r[6], r[7]) for r in rows[1:]] == [("1", "Adams", 3, None), ("2", "Brown", None, None)]
