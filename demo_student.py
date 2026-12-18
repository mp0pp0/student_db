"""Add (or remove) a demo student with three months of made-up data.

    python demo_student.py            # add, replacing any earlier demo data
    python demo_student.py --remove   # take it all out again
    python demo_student.py --teacher DFB

The student is "Demo Student" in class DEMO1 for the teacher (default: the
active teacher). They get a markbook row with a placeholder photo, two import
events, six tests and weekly observations, all dated over the last 3 months.
Every value is invented. A backup of the database is saved first.
"""

from __future__ import annotations

import argparse
import io
import json
import random
import sqlite3
from datetime import UTC, date, datetime, time, timedelta

import app as markbook
from modules import observations, student_names

SCHOOL_ID = "DEMO0000000001"
CLASSNAME = "DEMO1"
SOURCE = "DEMO data (demo_student.py)"  # marks the demo's markbook row and import batches
TEST_PREFIX = "DEMO "  # marks the demo's tests
DAYS = 91  # about 3 months

TESTS = [  # title, marks per question; scores rise over the term
    ("DEMO Unit 1: Scarcity and choice", [4, 4, 6, 6]),
    ("DEMO Unit 2: Demand and supply", [5, 5, 5, 10]),
    ("DEMO Unit 3: Elasticity", [4, 6, 6, 8, 6]),
    ("DEMO Unit 4: Market failure", [6, 6, 8, 10]),
    ("DEMO Unit 5: Government intervention", [5, 5, 10, 10]),
    ("DEMO Unit 6: Term review", [10, 10, 10, 10, 10]),
]
COMMENTS = {
    0: "Settling in well. Quiet in discussions but listens carefully.",
    2: "Needed reminders to bring equipment this week.",
    4: "Asked a thoughtful question about price controls.",
    6: "Homework late; we agreed a plan to keep on top of deadlines.",
    8: "Good group work: helped a classmate with the elasticity task.",
    10: "Acted on feedback from the Unit 4 test and improved the extended answer.",
    12: "Strong end to the term. More confident speaking in class.",
}


def stamp(day: date, at: time = time(10, 15)) -> str:
    return datetime.combine(day, at, UTC).isoformat(timespec="seconds")


def photo() -> bytes:
    """A plain placeholder portrait with the initials DS."""
    from PIL import Image, ImageDraw, ImageFont

    image = Image.new("RGB", (300, 400), "#4d8df0")
    draw = ImageDraw.Draw(image)
    draw.ellipse((90, 70, 210, 190), fill="#dbe7fb")  # head
    draw.rounded_rectangle((45, 215, 255, 420), radius=90, fill="#dbe7fb")  # shoulders
    try:
        font = ImageFont.load_default(size=56)
    except TypeError:  # older Pillow
        font = ImageFont.load_default()
    draw.text((150, 300), "DS", fill="#2a5fae", font=font, anchor="mm")
    out = io.BytesIO()
    image.save(out, "JPEG", quality=85)
    return out.getvalue()


def row_data(teacher: str, reading_speed: int) -> dict:
    return {
        "SchoolID": SCHOOL_ID, "Surname": "Student", "Forename": "Demo", "Form": CLASSNAME,
        "Form Tutor Initials": f"{teacher}_B", "House": "Demo House", "Head of House Initials": "XYZ_B",
        "Academic Scholar": "No", "Music Scholar": "No", "Medical Condition (Treatment)": None,
        "SEND Star": None, "Register Summary": "Demo record: all details are made up.",
        "Category Of Needs": None, "Area of Concern/Difficulty": None, "Access Arrangement": None,
        "Reasonable Adjustments": None, "Individual Needs Profile Flag": "N", "EAL": None,
        "EAL Strategy (if required)": None, "Reading Accuracy": 105, "Reading Speed": reading_speed,
        "Spelling": 110, "Vocabulary": "B", "Maths": "B", "Non-Verbal": "C", "Skills": "B",
        "Proof Reading": "C", "PSA": "B", "Overall": "B", "TeacherCode": teacher, "StudentPK": SCHOOL_ID,
    }


def remove(connection: sqlite3.Connection) -> int:
    """Delete every demo row. Returns how many rows went."""
    markbook.ensure_msforms_schema(connection)
    observations.ensure_table(connection)
    student_names.ensure_table(connection)
    tests = [t for (t,) in connection.execute("SELECT test_id FROM Test WHERE title LIKE ?", (TEST_PREFIX + "%",))]
    marks = ",".join("?" * len(tests))
    gone = 0
    with connection:
        for sql, values in [
            ("DELETE FROM TestQuestionMark WHERE student_id=?", [SCHOOL_ID]),
            (f"DELETE FROM TestQuestion WHERE test_id IN ({marks})", tests),
            (f"DELETE FROM Test WHERE test_id IN ({marks})", tests),
            ("DELETE FROM Student WHERE student_id=?", [SCHOOL_ID]),
            ("DELETE FROM student_observations WHERE school_id=?", [SCHOOL_ID]),
            ("DELETE FROM student_names WHERE StudentPK=?", [SCHOOL_ID]),
            ("DELETE FROM student_events WHERE StudentPK=?", [SCHOOL_ID]),
            ("DELETE FROM markbook_rows WHERE school_id=?", [SCHOOL_ID]),
            ("DELETE FROM import_batches WHERE filename=?", [SOURCE]),
        ]:
            gone += connection.execute(sql, values).rowcount
    return gone


def add(connection: sqlite3.Connection, teacher: str, today: date) -> dict[str, int]:
    rng = random.Random(7)  # the same demo every time
    start = today - timedelta(days=DAYS)
    updated = start + timedelta(days=49)
    first, second = row_data(teacher, 92), row_data(teacher, 98)  # reading speed re-tested half way

    with connection:
        # markbook: as if imported 3 months ago, then updated by a later import
        batches = []
        for day, created, changed in ((start, 1, 0), (updated, 0, 1)):
            batches.append(connection.execute(
                "INSERT INTO import_batches (filename, imported_at, imported_by, created, updated) VALUES (?,?,?,?,?)",
                (SOURCE, stamp(day)[:19], teacher, created, changed),
            ).lastrowid)
        connection.execute(
            "INSERT INTO student_events (batch_id, TeacherCode, StudentPK, ClassName, action, changes, created_at) VALUES (?,?,?,?,?,?,?)",
            (batches[0], teacher, SCHOOL_ID, CLASSNAME, "create", json.dumps(first), stamp(start)[:19]),
        )
        connection.execute(
            "INSERT INTO student_events (batch_id, TeacherCode, StudentPK, ClassName, action, changes, created_at) VALUES (?,?,?,?,?,?,?)",
            (batches[1], teacher, SCHOOL_ID, CLASSNAME, "update", json.dumps({"Reading Speed": [92, 98]}), stamp(updated)[:19]),
        )
        payload = json.dumps(second)
        connection.execute(
            "INSERT INTO markbook_rows (school_id, classname, teachers_name, record_date, status, source_workbook, "
            "source_sheet, source_row, row_data_json, image_data, image_mime_type, image_filename, image_sha256, "
            "imported_at, row_hash, first_seen_at, last_updated_at) VALUES (?,?,?,?,'UPDATE',?,?,?,?,?,?,?,?,?,?,?,?)",
            (SCHOOL_ID, CLASSNAME, teacher, stamp(updated), SOURCE, CLASSNAME, 1, payload, photo(), "image/jpeg",
             f"{CLASSNAME}_{SCHOOL_ID}.jpg", None, stamp(updated)[:19], None, stamp(start)[:19], stamp(updated)[:19]),
        )

        # tests: one a fortnight, scores climbing from about 55% to 85%
        markbook.ensure_msforms_schema(connection)
        connection.execute("INSERT OR IGNORE INTO Student (student_id) VALUES (?)", (SCHOOL_ID,))
        for n, (title, maxima) in enumerate(TESTS):
            taken = start + timedelta(days=7 + 14 * n)
            test_id = connection.execute("INSERT INTO Test (title, taken_on) VALUES (?,?)", (title, taken.isoformat())).lastrowid
            level = 0.55 + 0.3 * n / (len(TESTS) - 1)
            for order, top in enumerate(maxima, 1):
                question = connection.execute(
                    "INSERT INTO TestQuestion (test_id, question_label, display_order, max_mark) VALUES (?,?,?,?)",
                    (test_id, f"Q{order}", order, top),
                ).lastrowid
                mark = max(0, min(top, round(top * (level + rng.uniform(-0.15, 0.15)))))
                connection.execute(
                    "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded) VALUES (?,?,?)",
                    (SCHOOL_ID, question, mark),
                )

        # observations: one save a week, each item drifting upwards with some ups and downs
        observations.ensure_table(connection)
        base = {key: rng.randint(40, 65) for key in observations.KEYS}
        weeks = DAYS // 7 + 1
        for week in range(weeks):
            ratings = []
            for key in observations.KEYS:
                if week == 0 and key == "peer_interaction":
                    ratings.append(None)  # not rated on the first day
                    continue
                value = base[key] + 25 * week / (weeks - 1) + rng.uniform(-8, 8)
                ratings.append(int(5 * round(max(0, min(100, value)) / 5)))  # the slider moves in 5s
            connection.execute(
                f"INSERT INTO student_observations (school_id, teacher, recorded_at, comments, {', '.join(observations.KEYS)}) "
                f"VALUES ({', '.join('?' * (len(observations.KEYS) + 4))})",
                (SCHOOL_ID, teacher, stamp(start + timedelta(days=7 * week), time(13, 40)), COMMENTS.get(week, ""), *ratings),
            )
    return {"tests": len(TESTS), "observations": weeks}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--teacher", default=markbook.ACTIVE_TEACHER, help="teacher code (default: the active teacher)")
    parser.add_argument("--remove", action="store_true", help="remove the demo student and their data")
    args = parser.parse_args(argv)
    teacher = (args.teacher or "").strip().upper()
    if not args.remove and teacher not in markbook.VALID_TEACHER_NAMES:
        parser.error(f"unknown teacher: {teacher or '(none set)'}")

    markbook.backup_first("demo_student")
    connection = markbook.ensure_database()
    try:
        gone = remove(connection)
        if args.remove:
            print(f"Demo student removed ({gone} rows).")
            return 0
        made = add(connection, teacher, date.today())
    finally:
        connection.close()
    print(f"Demo student added: Demo Student ({SCHOOL_ID}) in class {CLASSNAME} for {teacher}, "
          f"{made['tests']} tests and {made['observations']} weekly observations over the last 3 months.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
