"""Export the test model (every student against every question) as one flat table.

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

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Test Data"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append([row[0], *details.get(str(row[0]), blank), *row[1:]])
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True)

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    return output
