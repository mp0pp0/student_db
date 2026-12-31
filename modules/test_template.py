"""A blank custom-test sheet for one class, in the layout the custom test import reads."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

QUESTIONS = 10  # as in custom_test_template.xlsx; unused groups are ignored on import


def write(path: Path, title: str, classname: str, students: list[dict[str, Any]]) -> None:
    headings = ["Name", "school_id", "classname", "Test title", "Date"]
    for number in range(1, QUESTIONS + 1):
        headings += [f"Question {number} label", f"Question {number} mark", f"Question {number} max mark",
                     f"Question {number} answer"]  # the student's answer: optional, shown on the Test Report

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Student Scores"
    sheet.append(headings)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")

    for row, student in enumerate(students, start=2):
        name = f"{student['forename']} {student['surname']}".strip()
        for column, value in enumerate((name, student["school_id"], classname, title), start=1):
            cell = sheet.cell(row, column, value)
            cell.data_type = "s"  # text, even if it starts with '='
        sheet.cell(row, 5).number_format = "dd/mm/yyyy"

    for letter, width in zip("ABCDE", (28, 14, 14, 24, 12)):
        sheet.column_dimensions[letter].width = width
    for column in range(6, len(headings) + 1):
        sheet.column_dimensions[sheet.cell(1, column).column_letter].width = 22
    sheet.freeze_panes = "B2"

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
