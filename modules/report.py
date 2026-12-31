"""One student's collated test scores and observations, each in time order."""

from __future__ import annotations

import sqlite3
from typing import Any

from modules import observations


def test_results(connection: sqlite3.Connection, school_id: str, classmates: set[str]) -> list[dict[str, Any]]:
    """The tests this student has marks for, oldest first, with the average of `classmates`.

    Tests with no recorded date come first, in the order they were imported.
    """
    tests = connection.execute(
        "SELECT t.test_id, t.title, t.taken_on, SUM(q.max_mark) FROM Test AS t "
        "JOIN TestQuestion AS q ON q.test_id = t.test_id GROUP BY t.test_id "
        "ORDER BY t.taken_on IS NOT NULL, t.taken_on, t.test_id"
    ).fetchall()
    totals: dict[int, dict[str, float]] = {}
    for student, test_id, total in connection.execute(
        "SELECT m.student_id, q.test_id, SUM(m.mark_awarded) FROM TestQuestionMark AS m "
        "JOIN TestQuestion AS q ON q.question_id = m.question_id GROUP BY m.student_id, q.test_id"
    ):
        if total is not None:
            totals.setdefault(test_id, {})[str(student)] = total

    results = []
    for test_id, title, taken_on, out_of in tests:
        marks = totals.get(test_id, {})
        if school_id not in marks or not out_of:
            continue
        others = [marks[s] for s in classmates if s in marks]
        results.append({
            "title": " ".join(title.split()), "date": taken_on, "score": marks[school_id], "out_of": out_of,
            "percent": round(100 * marks[school_id] / out_of),
            "average": round(100 * sum(others) / len(others) / out_of) if others else None,
        })
    return results


def test_details(connection: sqlite3.Connection, school_id: str, classmates: set[str]) -> list[dict[str, Any]]:
    """Every test this student has marks for, oldest first, question by question.

    Each test has the student's total, the class average (over `classmates` with marks, the student
    included, as on the report), the student's rank in that group (ties share a place) and its questions:
    label, mark, max, percent, the class average percent and the student's answer, if one was recorded.
    """
    rows = connection.execute(
        "SELECT t.test_id, t.title, t.taken_on, q.question_id, q.question_label, q.max_mark, m.student_id, "
        "m.mark_awarded, m.student_answer FROM Test AS t "
        "JOIN TestQuestion AS q ON q.test_id = t.test_id "
        "LEFT JOIN TestQuestionMark AS m ON m.question_id = q.question_id "
        "WHERE t.test_id IN (SELECT q2.test_id FROM TestQuestionMark AS m2 "
        "  JOIN TestQuestion AS q2 ON q2.question_id = m2.question_id WHERE m2.student_id = ?) "
        "ORDER BY t.taken_on IS NOT NULL, t.taken_on, t.test_id, q.display_order, q.question_id",
        (school_id,),
    ).fetchall()

    tests: dict[int, dict[str, Any]] = {}
    for test_id, title, taken_on, question_id, label, max_mark, student, mark, answer in rows:
        test = tests.setdefault(test_id, {"title": " ".join(title.split()), "date": taken_on, "questions": {}, "totals": {}})
        question = test["questions"].setdefault(question_id, {
            "label": " ".join(str(label).split()), "max": max_mark or 0, "mark": None, "answer": None, "others": [],
        })
        student = str(student) if student is not None else None
        if student is None or mark is None:
            continue
        if student == school_id:
            question["mark"], question["answer"] = mark, (str(answer).strip() or None) if answer is not None else None
        if student in classmates:
            question["others"].append(mark)
            test["totals"][student] = test["totals"].get(student, 0) + mark

    results = []
    for test in tests.values():
        questions, totals = list(test["questions"].values()), test["totals"]
        out_of = sum(q["max"] for q in questions)
        score = sum(q["mark"] for q in questions if q["mark"] is not None)
        if not out_of:
            continue
        mine = totals.get(school_id, score)
        results.append({
            "title": test["title"], "date": test["date"], "score": score, "out_of": out_of,
            "percent": round(100 * score / out_of),
            "average": round(100 * sum(totals.values()) / len(totals) / out_of) if totals else None,
            "rank": 1 + sum(1 for total in totals.values() if total > mine) if totals else None,
            "of": len(totals),
            "questions": [
                {
                    "label": q["label"], "mark": q["mark"], "max": q["max"],
                    "percent": round(100 * q["mark"] / q["max"]) if q["mark"] is not None and q["max"] else None,
                    "average": round(100 * sum(q["others"]) / len(q["others"]) / q["max"]) if q["others"] and q["max"] else None,
                    "answer": q["answer"],
                }
                for q in questions
            ],
        })
    return results


def observation_history(connection: sqlite3.Connection, school_id: str, teacher: str) -> list[dict[str, Any]]:
    """This teacher's observations of the student, oldest first, keeping the last save of each day."""
    observations.ensure_table(connection)
    by_day: dict[str, dict[str, Any]] = {}
    for row in connection.execute(
        f"SELECT recorded_at, comments, {', '.join(observations.KEYS)} FROM student_observations "
        "WHERE school_id=? AND teacher=? ORDER BY id",
        (school_id, teacher.strip().upper()),
    ):
        by_day[row[0][:10]] = {
            "date": row[0][:10], "comments": row[1].strip(), "ratings": dict(zip(observations.KEYS, row[2:])),
        }
    return [by_day[day] for day in sorted(by_day)]
