"""Teacher observations about a student: free-text comments and percentage ratings.

Kept in their own table, keyed by the student's school number, so re-importing
or clearing markbook rows does not touch them. Every save adds a dated row; the
latest one holds the current ratings. A row's comment is only what was added at
that save: the comment history is every row's comment with its date.
"""

from __future__ import annotations

import sqlite3
from datetime import UTC, datetime
from typing import Any

MAX_COMMENT_LENGTH = 10_000

# column name, title, description
ITEMS = [
    ("listen_actively", "Listen Actively", "Pay attention when the teacher or another student is speaking. Avoid distractions and follow instructions."),
    ("participate", "Participate", "Contribute to discussions, ask questions, share ideas and engage with classroom activities."),
    ("show_respect", "Show Respect", "Treat teachers and classmates with courtesy. Respect different opinions and allow others to speak without interruption."),
    ("take_responsibility", "Take Responsibility", "Take ownership of learning, behaviour, equipment and deadlines. Avoid making excuses or blaming others."),
    ("work_independently", "Work Independently", "Attempt tasks before asking for help. Use available resources and develop problem-solving skills."),
    ("persevere", "Persevere", "Remain focused when work becomes challenging. Learn from mistakes rather than giving up."),
    ("stay_organised", "Stay Organised", "Manage time effectively, keep work organised and complete tasks to the best of your ability."),
    ("respond_to_feedback", "Respond to Feedback", "Listen to advice, reflect on mistakes and use feedback to improve future work."),
    ("peer_interaction", "Positive Peer Interaction", "Work collaboratively, support classmates, share ideas, listen to others and contribute positively to group activities. Treat peers with kindness and respect."),
]
KEYS = [key for key, _, _ in ITEMS]


def ensure_table(connection: sqlite3.Connection) -> None:
    ratings = ", ".join(f"{key} INTEGER CHECK ({key} BETWEEN 0 AND 100)" for key in KEYS)
    connection.execute(
        "CREATE TABLE IF NOT EXISTS student_observations ("
        "id INTEGER PRIMARY KEY AUTOINCREMENT, school_id TEXT NOT NULL, teacher TEXT NOT NULL, "
        f"recorded_at TEXT NOT NULL, comments TEXT NOT NULL DEFAULT '', {ratings})"
    )


def latest(connection: sqlite3.Connection, school_id: str, teacher: str) -> dict[str, Any]:
    """The current ratings, the dated comment history and the number of saves, for this teacher."""
    ensure_table(connection)
    where = "FROM student_observations WHERE school_id=? AND teacher=?"
    values = (school_id, teacher.strip().upper())
    row = connection.execute(f"SELECT recorded_at, {', '.join(KEYS)} {where} ORDER BY id DESC LIMIT 1", values).fetchone()
    return {
        "recorded_at": row[0] if row else None,
        "history": comment_history(connection, school_id, teacher),
        "ratings": dict(zip(KEYS, row[1:] if row else [None] * len(KEYS))),
        "count": connection.execute(f"SELECT COUNT(*) {where}", values).fetchone()[0],
    }


def comment_history(connection: sqlite3.Connection, school_id: str, teacher: str) -> list[dict[str, str]]:
    """Every comment, oldest first, as {id, recorded_at, text}.

    The same text saved again on the same day is listed once.
    """
    ensure_table(connection)
    history: list[dict[str, str]] = []
    for row_id, recorded_at, comments in connection.execute(
        "SELECT id, recorded_at, comments FROM student_observations WHERE school_id=? AND teacher=? ORDER BY id",
        (school_id, teacher.strip().upper()),
    ):
        text = comments.strip()
        previous = history[-1] if history else None
        if text and not (previous and previous["text"] == text and previous["recorded_at"][:10] == recorded_at[:10]):
            history.append({"id": row_id, "recorded_at": recorded_at, "text": text})
    return history


def edit_comment(connection: sqlite3.Connection, school_id: str, teacher: str, comment_id: int, text: Any) -> None:
    """Change the wording of a saved comment. Its date stays as it was."""
    if not isinstance(text, str) or not text.strip() or len(text) > MAX_COMMENT_LENGTH:
        raise ValueError(f"A comment must be 1 to {MAX_COMMENT_LENGTH} characters of text.")
    ensure_table(connection)
    teacher = teacher.strip().upper()
    row = connection.execute(
        "SELECT substr(recorded_at, 1, 10), comments FROM student_observations WHERE id=? AND school_id=? AND teacher=?",
        (comment_id, school_id, teacher),
    ).fetchone()
    if not row or not row[1]:
        raise LookupError("No such comment.")
    with connection:  # hidden same-day repeats of the old wording change with it
        connection.execute(
            "UPDATE student_observations SET comments=? "
            "WHERE school_id=? AND teacher=? AND substr(recorded_at, 1, 10)=? AND comments=?",
            (text.strip(), school_id, teacher, *row),
        )


def observed(connection: sqlite3.Connection, teacher: str) -> set[str]:
    ensure_table(connection)
    rows = connection.execute("SELECT DISTINCT school_id FROM student_observations WHERE teacher=?", (teacher.strip().upper(),))
    return {school_id for (school_id,) in rows}


def save(connection: sqlite3.Connection, school_id: str, teacher: str, comments: Any, ratings: Any) -> None:
    """Add an observation. A rating of None means not rated."""
    if not isinstance(comments, str) or len(comments) > MAX_COMMENT_LENGTH:
        raise ValueError(f"Comments must be text of at most {MAX_COMMENT_LENGTH} characters.")
    if not isinstance(ratings, dict) or set(ratings) - set(KEYS):
        raise ValueError("Unknown rating.")
    values = [ratings.get(key) for key in KEYS]
    if any(value is not None and (type(value) is not int or not 0 <= value <= 100) for value in values):
        raise ValueError("Ratings must be whole percentages from 0 to 100.")
    ensure_table(connection)
    with connection:
        connection.execute(
            f"INSERT INTO student_observations (school_id, teacher, recorded_at, comments, {', '.join(KEYS)}) "
            f"VALUES ({', '.join('?' * (len(KEYS) + 4))})",
            (school_id, teacher.strip().upper(), datetime.now(UTC).isoformat(timespec="seconds"), comments.strip(), *values),
        )
