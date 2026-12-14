"""Export the test model (every student against every question) as one flat table."""

from __future__ import annotations

import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

HEADERS = [
    "student_id", "test_id", "test_title", "question_id",
    "question_label", "display_order", "max_mark", "mark_awarded", "student_answer",
]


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

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Test Data"
    sheet.append(HEADERS)
    for row in rows:
        sheet.append(list(row))
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True)

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    return output
