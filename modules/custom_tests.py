"""Import a custom Excel test (numbered label / mark / max mark columns)."""

from __future__ import annotations

import re
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any

from modules.spreadsheets import (
    Mapper,
    class_key,
    name_words,
    read_sheet,
    record_words,
    school_id_text,
)


def extract_questions(headings: list[str]) -> list[dict[str, Any]]:
    """Return the complete 'Question N label/mark/max mark' column groups.

    'Question N answer', the student's answer, is optional: "answer" is None without it.
    """
    columns = {heading.casefold(): index for index, heading in enumerate(headings) if heading}
    questions = []
    for heading, index in columns.items():
        match = re.fullmatch(r"question (\d+) label", heading)
        if not match:
            continue
        number = int(match.group(1))
        mark = columns.get(f"question {number} mark")
        max_mark = columns.get(f"question {number} max mark")
        if mark is not None and max_mark is not None:
            questions.append({"number": number, "label": index, "mark": mark, "max": max_mark,
                              "answer": columns.get(f"question {number} answer")})
    return sorted(questions, key=lambda question: question["number"])


def answer_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)  # a number typed as the answer: 4, not 4.0
    return str(value).strip() or None


def whole_mark(value: Any, heading: str) -> int:
    try:
        number = float(str(value).strip())
    except ValueError:
        raise ValueError(f"'{heading}' must contain whole-number marks, not {value!r}.") from None
    if not number.is_integer():
        raise ValueError(f"'{heading}' must contain whole-number marks, not {value!r}.")
    return int(number)


def find_student(school_id: str, name: Any, classname: Any, master: list[dict[str, str]]) -> str | None:
    """Match on school_id when supplied, otherwise on a unique name; then check the class."""
    if school_id:
        matches = [record for record in master if record["school_id"] == school_id]
    else:
        words = name_words(name)
        matches = [record for record in master if words and record_words(record) == words]
        if len(matches) != 1:
            return None
    if classname:
        matches = [r for r in matches if class_key(r["classname"]) == class_key(classname)]
    return (matches[0]["school_id"] or None) if matches else None


def import_custom_test(
    connection: sqlite3.Connection,
    path: Path,
    master: list[dict[str, str]],
    mapper: Mapper,
) -> dict[str, Any]:
    """Import every test in the sheet. The test model tables must already exist."""
    headings, rows = read_sheet(path)
    mapping = mapper(["Name", "Test title"], headings)
    columns = {heading.casefold(): index for index, heading in enumerate(headings) if heading}
    questions = extract_questions(headings)
    if not questions:
        raise ValueError("No complete Question label/mark/max mark groups were found.")

    tests: dict[str, list[tuple]] = {}
    for row in rows:
        title = str(row[mapping["Test title"]].value or "").strip()
        if title:
            tests.setdefault(title, []).append(row)
    if not tests:
        raise ValueError("The custom Excel sheet has no Test title values.")

    students: set[str] = set()
    skipped: list[str] = []
    imported_marks = 0
    question_total = 0

    with connection:  # one transaction: commit on success, roll back on any error
        for title, test_rows in tests.items():
            found = connection.execute(
                "SELECT test_id FROM Test WHERE lower(title)=lower(?) ORDER BY test_id LIMIT 1",
                (title,),
            ).fetchone()
            test_id = found[0] if found else connection.execute(
                "INSERT INTO Test (title) VALUES (?)", (title,)
            ).lastrowid

            if "date" in columns:
                dates = [r[columns["date"]].value for r in test_rows]
                dates = sorted(d.date().isoformat() for d in dates if isinstance(d, datetime))
                if dates:
                    connection.execute("UPDATE Test SET taken_on=? WHERE test_id=?", (dates[0], test_id))

            question_ids: list[tuple[dict[str, Any], int]] = []
            for order, question in enumerate(questions, start=1):
                labels = [r[question["label"]].value for r in test_rows if r[question["label"]].value is not None]
                label = str(labels[0]).strip() if labels else ""
                if not label:
                    continue
                maxima = [r[question["max"]].value for r in test_rows if r[question["max"]].value is not None]
                if not maxima:
                    raise ValueError(f"Missing max mark for '{label}'.")
                max_mark = whole_mark(maxima[0], headings[question["max"]])

                existing = connection.execute(
                    "SELECT question_id FROM TestQuestion WHERE test_id=? AND lower(question_label)=lower(?) "
                    "ORDER BY question_id LIMIT 1",
                    (test_id, label),
                ).fetchone()
                if existing:
                    question_id = existing[0]
                    connection.execute(
                        "UPDATE TestQuestion SET display_order=?, max_mark=? WHERE question_id=?",
                        (order, max_mark, question_id),
                    )
                else:
                    question_id = connection.execute(
                        "INSERT INTO TestQuestion (test_id, question_label, display_order, max_mark) "
                        "VALUES (?, ?, ?, ?)",
                        (test_id, label, order, max_mark),
                    ).lastrowid
                question_ids.append((question, question_id))
            question_total += len(question_ids)

            for row in test_rows:
                name = row[mapping["Name"]].value
                student_id = find_student(
                    school_id_text(row[columns["school_id"]]) if "school_id" in columns else "",
                    name,
                    row[columns["classname"]].value if "classname" in columns else None,
                    master,
                )
                if not student_id:
                    skipped.append(str(name or "(blank name)"))
                    continue
                connection.execute("INSERT OR IGNORE INTO Student (student_id) VALUES (?)", (student_id,))
                students.add(student_id)
                for question, question_id in question_ids:
                    value = row[question["mark"]].value
                    answer = answer_text(row[question["answer"]].value) if question["answer"] is not None else None
                    if value is None and answer is None:
                        continue
                    mark = None if value is None else whole_mark(value, headings[question["mark"]])
                    # without an answer column, an answer already stored (e.g. from MS Forms) is kept
                    keep = "student_answer" if question["answer"] is None else "excluded.student_answer"
                    connection.execute(
                        "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded, student_answer) VALUES (?, ?, ?, ?) "
                        f"ON CONFLICT(student_id, question_id) DO UPDATE SET mark_awarded=excluded.mark_awarded, student_answer={keep}",
                        (student_id, question_id, mark, answer),
                    )
                    if mark is not None:
                        imported_marks += 1

    return {
        "test_title": ", ".join(tests),
        "question_count": question_total,
        "imported_students": len(students),
        "imported_marks": imported_marks,
        "skipped": skipped,
    }
