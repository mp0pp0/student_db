"""DB Management actions that work on the whole database.

Each function prints what it does and asks with input(), so it works from both
the command line and the web page. `backup_first(reason)` is called after the
user confirms and before anything changes; if it raises, nothing is changed.
"""

from __future__ import annotations

import json
import sqlite3
import tempfile
import zipfile
from contextlib import closing
from datetime import UTC, datetime
from pathlib import Path
from typing import Callable

from modules.change_tracking import get_student_name, normalize_row, row_hash

BackupFirst = Callable[[str], None]


def _open(database: Path) -> sqlite3.Connection:
    if not database.exists():
        raise FileNotFoundError(f"Database not found: {database}")
    return sqlite3.connect(database)


def _tables(connection: sqlite3.Connection) -> set[str]:
    return {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type='table'")}


def _count(connection: sqlite3.Connection, table: str) -> int:
    return connection.execute(f'SELECT COUNT(*) FROM "{table}"').fetchone()[0] if table in _tables(connection) else 0


def _yes(question: str) -> bool:
    return input(f"{question} [y/N]: ").strip().lower() in {"y", "yes"}


def _pick(prompt: str, count: int) -> int | None:
    choice = input(f"{prompt} (or q to cancel): ").strip()
    return int(choice) - 1 if choice.isdigit() and 1 <= int(choice) <= count else None


def _now() -> str:
    return datetime.now(UTC).isoformat(timespec="seconds")


def summary(database: Path) -> None:
    with closing(_open(database)) as connection:
        tables = _tables(connection)
        print(f"Database: {database} ({database.stat().st_size / 1024:.0f} KB)")
        print(f"\nStudent records: {_count(connection, 'markbook_rows')}")
        if "markbook_rows" in tables:
            for teacher, classname, status, count, photos in connection.execute(
                "SELECT teachers_name, classname, status, COUNT(*), COUNT(image_data) FROM markbook_rows "
                "GROUP BY teachers_name, classname, status ORDER BY teachers_name, classname, status"
            ):
                print(f"  {teacher}  {classname}  {status}: {count} ({photos} with a photo)")
        print(f"\nTests: {_count(connection, 'Test')}")
        for _, title, taken_on, students in _tests(connection):
            print(f"  {title} ({taken_on or 'no date'}): {students} student(s)")
        print(f"\nObservation saves: {_count(connection, 'student_observations')}")
        if "student_observations" in tables:
            students = connection.execute("SELECT COUNT(DISTINCT school_id) FROM student_observations").fetchone()[0]
            print(f"  for {students} student(s)")
        print(f"\nStudents with a preferred name or phonetic spelling: {_count(connection, 'student_names')}")


def _tests(connection: sqlite3.Connection) -> list[tuple]:
    if "Test" not in _tables(connection):
        return []
    dated = "taken_on" in {row[1] for row in connection.execute("PRAGMA table_info(Test)")}
    return connection.execute(
        f"SELECT t.test_id, t.title, {'t.taken_on' if dated else 'NULL'}, COUNT(DISTINCT m.student_id) FROM Test t "
        "LEFT JOIN TestQuestion q ON q.test_id = t.test_id "
        "LEFT JOIN TestQuestionMark m ON m.question_id = q.question_id "
        "GROUP BY t.test_id ORDER BY t.test_id"
    ).fetchall()


def delete_test(database: Path, backup_first: BackupFirst) -> None:
    with closing(_open(database)) as connection:
        tests = _tests(connection)
        if not tests:
            print("There are no tests to delete.")
            return
        for number, (_, title, taken_on, students) in enumerate(tests, start=1):
            print(f"  {number}. {title} ({taken_on or 'no date'}), {students} student(s)")
        index = _pick("Test number to delete", len(tests))
        if index is None or not _yes(f"Delete test '{tests[index][1]}' and all its marks?"):
            print("Nothing was deleted.")
            return
        backup_first("deletetest")
        test_id = tests[index][0]
        with connection:
            connection.execute(
                "DELETE FROM TestQuestionMark WHERE question_id IN (SELECT question_id FROM TestQuestion WHERE test_id=?)",
                (test_id,),
            )
            connection.execute("DELETE FROM TestQuestion WHERE test_id=?", (test_id,))
            connection.execute("DELETE FROM Test WHERE test_id=?", (test_id,))
        print(f"Deleted test '{tests[index][1]}'.")


def restore_student(database: Path) -> None:
    """Undo a DELETE mark: the record becomes RESTORE, as when an import brings it back."""
    with closing(_open(database)) as connection:
        rows = connection.execute(
            "SELECT id, school_id, teachers_name, classname, row_data_json FROM markbook_rows "
            "WHERE status='DELETE' ORDER BY teachers_name, classname, school_id"
        ).fetchall()
        if not rows:
            print("No records are marked DELETE.")
            return
        for number, (_, school_id, teacher, classname, payload) in enumerate(rows, start=1):
            print(f"  {number}. {school_id} {get_student_name(json.loads(payload))} ({teacher}, {classname})")
        index = _pick("Record number to restore", len(rows))
        if index is None:
            print("Nothing was changed.")
            return
        with connection:
            connection.execute(
                "UPDATE markbook_rows SET status='RESTORE', deleted_at=NULL, last_updated_at=? WHERE id=?",
                (_now(), rows[index][0]),
            )
        print(f"Restored {rows[index][1]}.")


def rename_class(database: Path, teacher: str, backup_first: BackupFirst) -> None:
    teacher = teacher.strip().upper()
    with closing(_open(database)) as connection:
        classes = [row[0] for row in connection.execute(
            "SELECT DISTINCT classname FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? ORDER BY classname",
            (teacher,),
        )]
        if not classes:
            print(f"No classes found for {teacher}.")
            return
        for number, classname in enumerate(classes, start=1):
            print(f"  {number}. {classname}")
        index = _pick("Class number to rename", len(classes))
        if index is None:
            print("Nothing was changed.")
            return
        old = classes[index]
        new = input(f"New name for {old}: ").strip().upper()
        if not new:
            print("Nothing was changed.")
            return
        if new in {str(name).strip().upper() for name in classes}:
            print(f"{teacher} already has a class called {new}. Nothing was changed.")
            return
        if not _yes(f"Rename class {old} to {new} for {teacher}?"):
            print("Nothing was changed.")
            return
        backup_first("renameclass")
        rows = connection.execute(
            "SELECT id, row_data_json FROM markbook_rows WHERE UPPER(TRIM(teachers_name))=? AND classname=?",
            (teacher, old),
        ).fetchall()
        with connection:
            for row_id, text in rows:
                payload = json.loads(text)
                for field in ("ClassName", "classname"):
                    if field in payload:
                        payload[field] = new
                # the same hash an import of the renamed class would make, so it reads as unchanged
                digest = row_hash(normalize_row(payload, key_fields={"StudentPK", "TeacherCode", "ClassName", "classname"}))
                connection.execute(
                    "UPDATE markbook_rows SET classname=?, row_data_json=?, row_hash=?, last_updated_at=? WHERE id=?",
                    (new, json.dumps(payload, ensure_ascii=False), digest, _now(), row_id),
                )
            if "student_events" in _tables(connection):
                connection.execute(
                    "UPDATE student_events SET ClassName=? WHERE UPPER(TRIM(TeacherCode))=? AND ClassName=?",
                    (new, teacher, old),
                )
        print(f"Renamed {old} to {new} ({len(rows)} record(s)).")


# children before parents, for the foreign keys
ROLLOVER_TABLES = ("TestQuestionMark", "TestQuestion", "Test", "Student", "student_observations", "student_names", "markbook_rows")


def rollover(database: Path, backup_first: BackupFirst) -> None:
    with closing(_open(database)) as connection:
        print(
            f"End of year removes {_count(connection, 'markbook_rows')} student record(s), "
            f"{_count(connection, 'Test')} test(s) with their marks, "
            f"{_count(connection, 'student_observations')} observation save(s), and the preferred names of "
            f"{_count(connection, 'student_names')} student(s), for every teacher."
        )
        if input("Type ROLLOVER to go ahead (anything else cancels): ").strip() != "ROLLOVER":
            print("Nothing was deleted.")
            return
        backup_first("rollover")
        present = _tables(connection)
        with connection:
            for table in ROLLOVER_TABLES:
                if table in present:
                    connection.execute(f"DELETE FROM {table}")
        print("Cleared student records, preferred names, test results and observations. Import history was kept.")


def check_and_compact(database: Path) -> None:
    with closing(_open(database)) as connection:
        problems = [row[0] for row in connection.execute("PRAGMA integrity_check") if row[0] != "ok"]
        problems += [f"Broken link in table {row[0]}, row {row[1]}" for row in connection.execute("PRAGMA foreign_key_check")]
        if problems:
            print("Problems found; the database was not compacted:")
            for problem in problems[:20]:
                print(f"  {problem}")
            return
        print("Integrity check passed.")
        before = database.stat().st_size
        connection.execute("VACUUM")
    print(f"Compacted: {before / 1024:.0f} KB -> {database.stat().st_size / 1024:.0f} KB")


def _unpack(archive_path: Path, folder: Path, name: str) -> Path:
    """The database inside a backup zip, checked, written into folder."""
    try:
        with zipfile.ZipFile(archive_path) as archive:
            members = [member for member in archive.namelist() if member.endswith(".db") and "/" not in member]
            member = name if name in members else (members[0] if len(members) == 1 else None)
            if member is None:
                raise ValueError(f"{archive_path.name} does not contain a markbook database.")
            copy = folder / "restore.db"
            copy.write_bytes(archive.read(member))
    except zipfile.BadZipFile as exc:
        raise ValueError(f"{archive_path.name} is not a valid zip file.") from exc
    with closing(sqlite3.connect(copy)) as connection:
        if connection.execute("PRAGMA integrity_check").fetchone()[0] != "ok" or "markbook_rows" not in _tables(connection):
            raise ValueError(f"The database in {archive_path.name} is damaged or is not a markbook database.")
    return copy


def restore_zip(database: Path, archive_path: Path, backup_first: BackupFirst) -> bool:
    if not archive_path.is_file():
        raise FileNotFoundError(f"Backup not found: {archive_path}")
    with tempfile.TemporaryDirectory() as scratch:
        copy = _unpack(archive_path, Path(scratch), database.name)
        with closing(sqlite3.connect(copy)) as connection:
            print(
                f"{archive_path.name} holds {_count(connection, 'markbook_rows')} student record(s), "
                f"{_count(connection, 'Test')} test(s) and {_count(connection, 'student_observations')} observation save(s)."
            )
        if not _yes("Replace the whole current database with this backup?"):
            print("Nothing was changed.")
            return False
        if database.exists():
            try:
                backup_first("restore")
            except sqlite3.DatabaseError:  # too damaged to export: keep the file itself
                aside = database.with_name(f"{database.stem}_damaged_{datetime.now():%Y%m%d_%H%M%S}.db")
                database.replace(aside)
                print(f"The current database could not be read. It was kept as {aside}")
        database.parent.mkdir(parents=True, exist_ok=True)
        with closing(sqlite3.connect(copy)) as source, closing(sqlite3.connect(database)) as target:
            source.backup(target)
    print(f"Restored the database from {archive_path.name}.")
    return True
