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
