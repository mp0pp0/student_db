"""Export the test model to Excel: by question, or collated to one row per student.

The by-question export is every student against every question, as one flat table.

Each row also carries the student's name, class(es) and form details, taken
from the markbook rows in the database (non-deleted records only). A student
in more than one class gets all their classes, comma-separated.
"""

from __future__ import annotations

import json
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

STUDENT_FIELDS = ["Forename", "Surname", "Form", "Form Tutor Initials"]

HEADERS = [
    "student_id", "forename", "surname", "classname", "form", "form_tutor", "test_id", "test_title", "question_id",
    "question_label", "display_order", "max_mark", "mark_awarded", "student_answer",
]


def student_details(connection: sqlite3.Connection) -> dict[str, list[str]]:
    """student_id -> [forename, surname, classname(s), form, form tutor] from the markbook rows."""
    has_table = connection.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='markbook_rows'"
    ).fetchone()
    if not has_table:
        return {}
    details: dict[str, list[str]] = {}
    classes: dict[str, set[str]] = {}
    for school_id, classname, payload in connection.execute(
        "SELECT school_id, classname, row_data_json FROM markbook_rows WHERE status != 'DELETE' ORDER BY id"
    ):
        data = json.loads(payload)
        key = str(school_id)
        classes.setdefault(key, set()).add(str(classname or "").strip())
        forename, surname, form, tutor = (str(data.get(field) or "").strip() for field in STUDENT_FIELDS)
        details[key] = [forename, surname, "", form, tutor]
    for key, names in classes.items():
        details[key][2] = ", ".join(sorted(name for name in names if name))
    return details


def export_collated(connection: sqlite3.Connection, output: Path) -> Path:
    """One row per student, with a total mark column for each test.

    Every student in the markbook is listed, plus anyone who has marks but is no
    longer there. A test the student has no marks for is left blank.
    """
    tests = connection.execute(
        "SELECT t.test_id, t.title, SUM(q.max_mark) FROM Test AS t "
        "LEFT JOIN TestQuestion AS q ON q.test_id = t.test_id GROUP BY t.test_id ORDER BY t.test_id"
    ).fetchall()
    totals: dict[str, dict[int, float]] = {}
    for student_id, test_id, total in connection.execute(
        "SELECT m.student_id, q.test_id, SUM(m.mark_awarded) FROM TestQuestionMark AS m "
        "JOIN TestQuestion AS q ON q.question_id = m.question_id GROUP BY m.student_id, q.test_id"
    ):
        totals.setdefault(str(student_id), {})[test_id] = total

    titles = [title for _, title, _ in tests]
    headers = HEADERS[:6]
    for test_id, title, out_of in tests:
        label = f"{title} [{test_id}]" if titles.count(title) > 1 else title
        headers.append(label if out_of is None else f"{label} (out of {out_of:g})")

    details = student_details(connection)
    blank = [""] * 5
    students = sorted(
        set(details) | set(totals),
        key=lambda key: [value.casefold() for value in (details.get(key, blank)[i] for i in (2, 1, 0))] + [key],
    )
    rows = [
        [key, *details.get(key, blank), *(totals.get(key, {}).get(test_id) for test_id, _, _ in tests)]
        for key in students
    ]
    return _write_table(output, "Collated Results", headers, rows)


def export_test_data(connection: sqlite3.Connection, output: Path) -> Path:
    rows = connection.execute(
        """
        SELECT s.student_id, t.test_id, t.title, q.question_id, q.question_label,
               q.display_order, q.max_mark, m.mark_awarded, m.student_answer
        FROM Student AS s
        CROSS JOIN Test AS t
        JOIN TestQuestion AS q ON q.test_id = t.test_id
        LEFT JOIN TestQuestionMark AS m
          ON m.student_id = s.student_id AND m.question_id = q.question_id
        ORDER BY s.student_id, t.test_id, q.display_order, q.question_id
        """
    ).fetchall()

    details = student_details(connection)
    blank = [""] * 5

    return _write_table(
        output, "Test Data", HEADERS,
        [[row[0], *details.get(str(row[0]), blank), *row[1:]] for row in rows],
    )


def _write_table(output: Path, title: str, headers: list[str], rows: list[list]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True)

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    return output
