"""Add weekly observations to the demo class, or remove all demo data.

    powershell -ExecutionPolicy Bypass -File make_demo_imports.ps1   # 1. make the Demo_*.xlsx import files
    (in the app) Process all imports                                  # 2. import them for teacher DEMO
    python demo_student.py                                            # 3. add observations (replacing earlier ones)
    python demo_student.py --remove                                   # take every bit of demo data out again

All demo data belongs to the teacher DEMO, so it never touches a real teacher's
students. Observations have no import file, so they are added here: one save a
week per student over the last 3 months, with a few comments. Every value is
invented. A backup of the database is saved first.
"""

from __future__ import annotations

import argparse
import random
import sqlite3
from datetime import UTC, date, datetime, time, timedelta

import app as markbook
from modules import observations, student_names

TEACHER = markbook.DEMO_TEACHER
ID_PREFIX = "DEMO"  # every demo student's school id starts with this
TEST_PREFIX = "DEMO "  # and every demo test title
OLD_SOURCE = "DEMO data (demo_student.py)"  # import batches written by the earlier version of this script
DAYS = 91  # about 3 months

# Observations per student: starting level range, rise over the term, comments by week number.
# The students themselves come from Demo_Markbook_DEMO1.xlsx (make_demo_imports.ps1).
PROFILES = {
    "DEMO0000000001": ((40, 65), 25, {
        0: "Settling in well. Quiet in discussions but listens carefully.",
        2: "Needed reminders to bring equipment this week.",
        4: "Asked a thoughtful question about price controls.",
        6: "Homework late; we agreed a plan to keep on top of deadlines.",
        8: "Good group work: helped a classmate with the elasticity task.",
        10: "Acted on feedback from the Unit 4 test and improved the extended answer.",
        12: "Strong end to the term. More confident speaking in class.",
    }),
    "DEMO0000000002": ((65, 80), 10, {
        1: "Confident start; first to answer most questions.",
        5: "Excellent Unit 3 answer, used in class as a model.",
        9: "Could stretch further: try the extension questions.",
        12: "Consistently strong all term.",
    }),
    "DEMO0000000003": ((35, 55), 30, {
        0: "Nervous in the first lesson; sat near the front.",
        3: "Extra time used well in the Unit 2 test.",
        7: "Much more willing to contribute to discussions.",
        11: "Big improvement since September. Keep it up.",
    }),
    "DEMO0000000004": ((50, 65), -5, {
        2: "Good start but chatting during independent work.",
        6: "Missed two homeworks; contacted home.",
        9: "Scores slipping. Agreed weekly check-ins.",
        12: "Some improvement in focus over the last fortnight.",
    }),
    "DEMO0000000005": ((55, 70), 15, {
        1: "Organised and ready to learn.",
        4: "Asked for help with diagrams; went through supply curves together.",
        8: "Diagrams now accurate and clearly labelled.",
        12: "Steady progress all term.",
    }),
}


def stamp(day: date, at: time) -> str:
    return datetime.combine(day, at, UTC).isoformat(timespec="seconds")


def demo_students(connection: sqlite3.Connection) -> list[str]:
    """The demo students imported for the DEMO teacher, in file order."""
    rows = connection.execute(
        "SELECT DISTINCT school_id FROM markbook_rows WHERE teachers_name=? AND status != 'DELETE' ORDER BY source_row",
        (TEACHER,),
    )
    return [str(school_id) for (school_id,) in rows]


def remove(connection: sqlite3.Connection) -> int:
    """Delete every demo row: the DEMO teacher's students and anything with a demo id or test title."""
    markbook.ensure_msforms_schema(connection)
    observations.ensure_table(connection)
    student_names.ensure_table(connection)
    tests = [t for (t,) in connection.execute("SELECT test_id FROM Test WHERE title LIKE ?", (TEST_PREFIX + "%",))]
    marks = ",".join("?" * len(tests))
    batches = [b for (b,) in connection.execute(
        "SELECT DISTINCT batch_id FROM student_events WHERE TeacherCode=? OR StudentPK LIKE ?", (TEACHER, ID_PREFIX + "%"))]
    demo = [ID_PREFIX + "%"]
    gone = 0
    with connection:
        for sql, values in [
            ("DELETE FROM TestQuestionMark WHERE student_id LIKE ?", demo),
            (f"DELETE FROM TestQuestion WHERE test_id IN ({marks})", tests),
            (f"DELETE FROM Test WHERE test_id IN ({marks})", tests),
            ("DELETE FROM Student WHERE student_id LIKE ?", demo),
            ("DELETE FROM student_observations WHERE school_id LIKE ? OR teacher=?", [*demo, TEACHER]),
            ("DELETE FROM student_names WHERE StudentPK LIKE ?", demo),
            ("DELETE FROM student_events WHERE StudentPK LIKE ? OR TeacherCode=?", [*demo, TEACHER]),
            ("DELETE FROM markbook_rows WHERE school_id LIKE ? OR teachers_name=?", [*demo, TEACHER]),
            (f"DELETE FROM import_batches WHERE filename=? OR id IN ({','.join('?' * len(batches))})", [OLD_SOURCE, *batches]),
        ]:
            gone += connection.execute(sql, values).rowcount
    return gone


def add_observations(connection: sqlite3.Connection, students: list[str], today: date) -> int:
    """Weekly observations for each demo student, replacing any already there. Returns how many weeks."""
    rng = random.Random(7)  # the same demo every time
    start = today - timedelta(days=DAYS)
    weeks = DAYS // 7 + 1
    observations.ensure_table(connection)
    with connection:
        connection.execute("DELETE FROM student_observations WHERE teacher=?", (TEACHER,))
        for n, school_id in enumerate(students):
            (low, high), rise, comments = PROFILES.get(school_id, ((45, 65), 10, {}))
            base = {key: rng.randint(low, high) for key in observations.KEYS}
            for week in range(weeks):
                ratings = []
                for key in observations.KEYS:
                    if week == 0 and key == "peer_interaction":
                        ratings.append(None)  # not rated on the first day
                        continue
                    value = base[key] + rise * week / (weeks - 1) + rng.uniform(-8, 8)
                    ratings.append(int(5 * round(max(0, min(100, value)) / 5)))  # the slider moves in 5s
                connection.execute(
                    f"INSERT INTO student_observations (school_id, teacher, recorded_at, comments, {', '.join(observations.KEYS)}) "
                    f"VALUES ({', '.join('?' * (len(observations.KEYS) + 4))})",
                    (school_id, TEACHER, stamp(start + timedelta(days=7 * week), time(13, 40 + n % 20)),
                     comments.get(week, ""), *ratings),
                )
    return weeks


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--remove", action="store_true", help="remove every bit of demo data")
    args = parser.parse_args(argv)

    connection = markbook.ensure_database()
    try:
        if args.remove:
            markbook.backup_first("demo_remove")
            print(f"Demo data removed ({remove(connection)} rows).")
            return 0
        students = demo_students(connection)
        if not students:
            print(f"No students for teacher {TEACHER} yet. Run make_demo_imports.ps1, then Process all imports, first.")
            return 1
        markbook.backup_first("demo_observations")
        weeks = add_observations(connection, students, date.today())
    finally:
        connection.close()
    print(f"Added {weeks} weekly observations for each of the {len(students)} demo students (teacher {TEACHER}).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
