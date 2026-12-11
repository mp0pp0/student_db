from __future__ import annotations

import json
import re
import shutil
import sqlite3
import tempfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Iterable

import openpyxl
from dateutil import parser as date_parser


ROOT = Path(__file__).resolve().parent
CONFIG_PATH = ROOT / "config" / "config.json"


def load_config() -> dict[str, str]:
    with CONFIG_PATH.open("r", encoding="utf-8") as config_file:
        config = json.load(config_file)

    master_spreadsheet = config.get("master_spreadsheet", "")
    if not master_spreadsheet:
        raise ValueError("config.json must define 'master_spreadsheet'")

    master_path = (ROOT / master_spreadsheet).resolve()
    if not master_path.is_file():
        raise ValueError(f"Configured master spreadsheet not found: {master_path}")

    forms_folder = config.get("forms_folder", "ms_forms_data")
    custom_folder = config.get("custom_folder", "custom_excel_data")
    processed_folder = config.get("processed_folder", "ms_forms_data_processed")
    markbook_database = config.get("markbook_database", "markbook.db")
    return {
        "master_spreadsheet": str(master_path),
        "forms_folder": str((ROOT / forms_folder).resolve()),
        "custom_folder": str((ROOT / custom_folder).resolve()),
        "processed_folder": str((ROOT / processed_folder).resolve()),
        "markbook_database": str((ROOT / markbook_database).resolve()),
    }


CONFIG = load_config()
FORMS_DIR = Path(CONFIG["forms_folder"])
CUSTOM_DIR = Path(CONFIG["custom_folder"])
MASTER_PATH = Path(CONFIG["master_spreadsheet"])
PROCESSED_DIR = Path(CONFIG["processed_folder"])
MARKBOOK_DB = Path(CONFIG["markbook_database"])


def spreadsheet_files(directory: Path) -> list[Path]:
    return sorted(
        (path for path in directory.glob("*.xlsx") if path.is_file()),
        key=lambda path: path.name.casefold(),
    )


def print_menu(title: str, files: list[Path]) -> None:
    print(f"\n{title}")
    for number, path in enumerate(files, start=1):
        print(f"{number}. {path.name}")


def choose_one(files: list[Path]) -> Path:
    if not files:
        raise ValueError("No .xlsx files found.")
    print_menu("Master spreadsheets", files)
    while True:
        answer = input("Select exactly one number (or q to exit): ").strip().casefold()
        if answer == "q":
            raise SystemExit("Goodbye.")
        if answer.isdigit():
            number = int(answer)
            if 1 <= number <= len(files):
                return files[number - 1]
        print("Invalid selection. Enter exactly one number from the menu.")


def choose_many(files: list[Path]) -> list[Path]:
    if not files:
        raise ValueError("No .xlsx files found.")
    print_menu("Forms exports", files)
    while True:
        answer = input("Select one or more comma-separated numbers (or q to exit): ").strip().casefold()
        if answer == "q":
            raise SystemExit("Goodbye.")
        parts = [part.strip() for part in answer.split(",")]
        if not parts or any(not part.isdigit() for part in parts):
            print("Invalid selection. Use comma-separated positive numbers.")
            continue
        indexes = [int(part) for part in parts]
        if any(index < 1 or index > len(files) for index in indexes):
            print("Invalid selection. A number is outside the menu.")
            continue
        if len(set(indexes)) != len(indexes):
            print("Invalid selection. Do not select the same file twice.")
            continue
        return [files[index - 1] for index in indexes]


def worksheet_data(path: Path) -> tuple[openpyxl.Workbook, openpyxl.worksheet.worksheet.Worksheet, list[str]]:
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as temp:
        temp_path = Path(temp.name)
    shutil.copy2(path, temp_path)
    workbook = openpyxl.load_workbook(temp_path, read_only=False, data_only=True)
    temp_path.unlink(missing_ok=True)
    sheet = workbook.active
    headings = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    return workbook, sheet, headings


def heading_indexes(headings: Iterable[str]) -> dict[str, int]:
    return {
        heading: index
        for index, heading in enumerate(headings)
        if heading
    }


def ask_mapping(required: list[str], headings: list[str]) -> dict[str, str]:
    available = [heading for heading in headings if heading]
    print("\nHeadings found:")
    for number, heading in enumerate(available, start=1):
        print(f"{number}. {heading}")

    mapping: dict[str, str] = {}
    for required_heading in required:
        exact = [heading for heading in available if heading.casefold() == required_heading.casefold()]
        if len(exact) == 1:
            mapping[required_heading] = exact[0]
            continue

        while True:
            answer = input(
                f"Required heading '{required_heading}' is missing. "
                "Enter the matching heading number (or 0 to cancel): "
            ).strip()
            if answer == "0":
                raise ValueError("Cancelled: required heading mapping was not confirmed.")
            if answer.isdigit() and 1 <= int(answer) <= len(available):
                mapping[required_heading] = available[int(answer) - 1]
                break
            print("Invalid mapping number.")
    return mapping


def confirm_mapping(required: list[str], headings: list[str]) -> dict[str, str]:
    missing = [heading for heading in required if not any(h.casefold() == heading.casefold() for h in headings if h)]
    if not missing:
        return {heading: next(h for h in headings if h and h.casefold() == heading.casefold()) for heading in required}
    print("\nMissing required headings:", ", ".join(missing))
    return ask_mapping(required, headings)


def name_words(value: object) -> Counter[str]:
    text = re.sub(r"[^\w]+", " ", "" if value is None else str(value), flags=re.UNICODE)
    return Counter(word.casefold() for word in text.split() if word)


def matching_name(value: object) -> str:
    text = "" if value is None else str(value).strip()
    return re.sub(r"\s*\([^)]*\)\s*$", "", text).strip()


def actual_datetime(value: object) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, (int, float)):
        try:
            parsed = openpyxl.utils.datetime.from_excel(value)
            return parsed.replace(tzinfo=None) if isinstance(parsed, datetime) else None
        except (TypeError, ValueError, OverflowError):
            return None
    text = str(value).strip()
    if not text:
        return None
    try:
        return date_parser.parse(text).replace(tzinfo=None)
    except (ValueError, OverflowError, TypeError):
        return None


def school_id_text(cell: openpyxl.cell.cell.Cell) -> str:
    if cell.value is None:
        return ""
    if cell.data_type == "s":
        return str(cell.value)
    if isinstance(cell.value, (int, float)):
        number_format = cell.number_format or ""
        zero_match = re.search(r"0+(?:\.0+)?", number_format)
        if zero_match:
            integer_width = len(zero_match.group(0).split(".")[0])
            if isinstance(cell.value, float) and not cell.value.is_integer():
                decimals = len(number_format.split(".")[-1]) if "." in number_format else 0
                return f"{cell.value:.{decimals}f}" if decimals else str(cell.value)
            return str(int(cell.value)).zfill(integer_width)
    return str(cell.value)


def read_master(path: Path) -> tuple[list[dict[str, object]], list[str]]:
    workbook, sheet, headings = worksheet_data(path)
    mapping = confirm_mapping(["Forename", "Surname", "school_id", "classname"], headings)
    indexes = heading_indexes(headings)

    records: list[dict[str, object]] = []
    for row_number in range(2, sheet.max_row + 1):
        if not any(sheet.cell(row_number, column).value is not None for column in range(1, sheet.max_column + 1)):
            continue
        records.append({
            "Forename": sheet.cell(row_number, indexes[mapping["Forename"]] + 1).value or "",
            "Surname": sheet.cell(row_number, indexes[mapping["Surname"]] + 1).value or "",
            "school_id": school_id_text(sheet.cell(row_number, indexes[mapping["school_id"]] + 1)),
            "classname": sheet.cell(row_number, indexes[mapping["classname"]] + 1).value or "",
        })
    workbook.close()
    return records, headings


def read_forms(path: Path) -> tuple[list[dict[str, object]], list[str], dict[str, str]]:
    workbook, sheet, headings = worksheet_data(path)
    mapping = confirm_mapping(["Name", "Total points", "Completion time"], headings)
    indexes = heading_indexes(headings)

    rows: list[dict[str, object]] = []
    for row_number in range(2, sheet.max_row + 1):
        if not any(sheet.cell(row_number, column).value is not None for column in range(1, sheet.max_column + 1)):
            continue
        def value(canonical: str) -> object:
            heading = mapping[canonical]
            return sheet.cell(row_number, indexes[heading] + 1).value

        original_name = value("Name")
        rows.append({
            "Name": original_name,
            "Total points": value("Total points"),
            "Completion time": value("Completion time"),
            "values": {
                heading: sheet.cell(row_number, index + 1).value
                for heading, index in indexes.items()
            },
        })
    workbook.close()
    return rows, headings, mapping


def normalize_question_label(value: object) -> str:
    text = "" if value is None else str(value)
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip()


def parse_mark(value: object) -> int | float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        number = float(value)
        return int(number) if number.is_integer() else number
    text = str(value).strip()
    if not text:
        return None
    try:
        number = float(text)
        return int(number) if number.is_integer() else number
    except (TypeError, ValueError):
        return None


def extract_test_questions(headings: list[str]) -> list[dict[str, object]]:
    """Pair Forms answer headings with their 'Points -' columns."""
    answer_labels = {
        normalize_question_label(heading).casefold(): heading
        for heading in headings
        if heading
        and not heading.startswith("Points -")
        and not heading.startswith("Feedback -")
        and heading not in ("ID", "Start time", "Completion time", "Email", "Name", "Total points", "Quiz feedback", "Grade posted time")
    }

    questions: list[dict[str, object]] = []
    display_order = 0
    for points_heading in headings:
        if not points_heading or not points_heading.startswith("Points -"):
            continue
        label = normalize_question_label(points_heading[len("Points -") :])
        answer_heading = answer_labels.get(label.casefold())
        if not answer_heading:
            continue
        display_order += 1
        questions.append({
            "question_label": label,
            "answer_heading": answer_heading,
            "points_heading": points_heading,
            "display_order": display_order,
        })
    return questions


def extract_custom_test_questions(headings: list[str]) -> list[dict[str, object]]:
    """Extract numbered label/mark/max-mark triplets from a custom Excel sheet."""
    questions: list[dict[str, object]] = []
    pattern = re.compile(r"^Question (\d+) label$", re.IGNORECASE)
    for heading in headings:
        match = pattern.match(normalize_question_label(heading))
        if not match:
            continue
        number = int(match.group(1))
        mark_heading = f"Question {number} mark"
        max_heading = f"Question {number} max mark"
        if not any(h.casefold() == mark_heading.casefold() for h in headings):
            continue
        if not any(h.casefold() == max_heading.casefold() for h in headings):
            continue
        questions.append({
            "number": number,
            "label_heading": heading,
            "mark_heading": next(h for h in headings if h.casefold() == mark_heading.casefold()),
            "max_heading": next(h for h in headings if h.casefold() == max_heading.casefold()),
        })
    return sorted(questions, key=lambda question: int(question["number"]))


def parse_integer_mark(value: object, heading: str) -> int:
    mark = parse_mark(value)
    if mark is None:
        raise ValueError(f"Missing integer value in '{heading}'.")
    if isinstance(mark, float) and not mark.is_integer():
        raise ValueError(f"'{heading}' must contain whole-number marks.")
    return int(mark)


def import_msforms_test(forms_path: Path | None = None, master_records: list[dict[str, object]] | None = None) -> dict[str, object]:
    """Import one Microsoft Forms export into the Test data model."""
    if forms_path is None:
        FORMS_DIR.mkdir(parents=True, exist_ok=True)
        print(f"Looking for Microsoft Forms Excel files in: {FORMS_DIR}")
        form_files = spreadsheet_files(FORMS_DIR)
        if not form_files:
            raise ValueError("No .xlsx files found in the Forms folder.")
        print_menu("Forms exports", form_files)
        while True:
            answer = input("Select exactly one number (or q to exit): ").strip().casefold()
            if answer == "q":
                raise SystemExit("Goodbye.")
            if answer.isdigit() and 1 <= int(answer) <= len(form_files):
                forms_path = form_files[int(answer) - 1]
                break
            print("Invalid selection. Enter exactly one number from the menu.")

    if not MARKBOOK_DB.is_file():
        raise ValueError(f"Markbook database not found: {MARKBOOK_DB}")

    rows, headings, _ = read_forms(forms_path)
    questions = extract_test_questions(headings)
    if not questions:
        raise ValueError("No Microsoft Forms question/points columns were found.")

    classname = confirm_quiz_classname(forms_path)
    test_title = extract_quiz_name(forms_path.name)

    if master_records is None:
        master_records, _ = read_master(MASTER_PATH)

    normalized_class = normalize_classname(classname)
    class_records = [
        record for record in master_records
        if not normalized_class
        or normalize_classname(record.get("classname", "")) == normalized_class
    ]

    for question in questions:
        awarded_marks = [
            parse_mark(row["values"].get(question["points_heading"]))
            for row in rows
        ]
        numeric_marks = [mark for mark in awarded_marks if mark is not None]
        question["max_mark"] = max(numeric_marks) if numeric_marks else 0

    connection = sqlite3.connect(MARKBOOK_DB)
    connection.execute("PRAGMA foreign_keys = ON")
    try:
        ensure_student_text_primary_key(connection)
        mark_columns = {
            column[1] for column in connection.execute("PRAGMA table_info(TestQuestionMark)").fetchall()
        }
        student_answer_select = "m.student_answer" if "student_answer" in mark_columns else "NULL"

        connection.execute("BEGIN")

        existing_test = connection.execute(
            "SELECT test_id FROM Test WHERE lower(title) = lower(?) ORDER BY test_id LIMIT 1",
            (test_title,),
        ).fetchone()
        if existing_test:
            test_id = int(existing_test[0])
        else:
            cursor = connection.execute("INSERT INTO Test (title) VALUES (?)", (test_title,))
            test_id = int(cursor.lastrowid)

        question_ids: dict[int, int] = {}
        for question in questions:
            display_order = int(question["display_order"])
            label = str(question["question_label"])
            existing_question = connection.execute(
                "SELECT question_id FROM TestQuestion WHERE test_id = ? AND lower(question_label) = lower(?) ORDER BY question_id LIMIT 1",
                (test_id, label),
            ).fetchone()
            if existing_question:
                question_id = int(existing_question[0])
                connection.execute(
                    "UPDATE TestQuestion SET display_order = ?, max_mark = ? WHERE question_id = ?",
                    (display_order, question["max_mark"], question_id),
                )
            else:
                cursor = connection.execute(
                    "INSERT INTO TestQuestion (test_id, question_label, display_order, max_mark) VALUES (?, ?, ?, ?)",
                    (test_id, label, display_order, question["max_mark"]),
                )
                question_id = int(cursor.lastrowid)
            question_ids[display_order] = question_id

        imported_marks = 0
        imported_students = 0
        class_word_counts = [
            name_words(f"{record['Forename']} {record['Surname']}")
            for record in class_records
        ]
        for record, student_counter in zip(class_records, class_word_counts):
            if sum(1 for counter in class_word_counts if counter == student_counter) != 1:
                continue

            matched_responses = [
                response for response in rows
                if name_words(matching_name(response["Name"])) == student_counter
            ]
            if not matched_responses:
                continue

            chosen, _ = choose_submission(matched_responses)
            if chosen is None:
                continue

            student_id = str(record["school_id"]).strip()
            if not student_id:
                continue
            connection.execute("INSERT OR IGNORE INTO Student (student_id) VALUES (?)", (student_id,))
            imported_students += 1

            for question in questions:
                mark = parse_mark(chosen["values"].get(question["points_heading"]))
                answer = chosen["values"].get(question["answer_heading"])
                if answer is None:
                    student_answer = None
                elif isinstance(answer, datetime):
                    student_answer = answer.isoformat(sep=" ")
                else:
                    student_answer = str(answer)

                if mark is None and student_answer is None:
                    continue

                question_id = question_ids[int(question["display_order"])]
                connection.execute(
                    "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded, student_answer) VALUES (?, ?, ?, ?) "
                    "ON CONFLICT(student_id, question_id) DO UPDATE SET "
                    "mark_awarded = excluded.mark_awarded, student_answer = excluded.student_answer",
                    (student_id, question_id, mark, student_answer),
                )
                if mark is not None:
                    imported_marks += 1

        connection.commit()
        violations = connection.execute("PRAGMA foreign_key_check").fetchall()
        if violations:
            raise RuntimeError("Markbook database contains foreign-key violations")
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    return {
        "test_title": test_title,
        "test_id": test_id,
        "question_count": len(questions),
        "imported_students": imported_students,
        "imported_marks": imported_marks,
    }


def import_custom_test(custom_path: Path | None = None, master_records: list[dict[str, object]] | None = None) -> dict[str, object]:
    """Import a custom single-sheet test into the markbook database."""
    CUSTOM_DIR.mkdir(parents=True, exist_ok=True)
    if custom_path is None:
        print(f"Looking for custom Excel files in: {CUSTOM_DIR}")
        custom_files = spreadsheet_files(CUSTOM_DIR)
        if not custom_files:
            raise ValueError("No .xlsx files found in the custom Excel folder.")
        print_menu("Custom Excel test files", custom_files)
        while True:
            answer = input("Select exactly one number (or q to exit): ").strip().casefold()
            if answer == "q":
                raise SystemExit("Goodbye.")
            if answer.isdigit() and 1 <= int(answer) <= len(custom_files):
                custom_path = custom_files[int(answer) - 1]
                break
            print("Invalid selection. Enter exactly one number from the menu.")

    if not MARKBOOK_DB.is_file():
        raise ValueError(f"Markbook database not found: {MARKBOOK_DB}")

    workbook, sheet, headings = worksheet_data(custom_path)
    mapping = confirm_mapping(["Name", "Test title"], headings)
    indexes = heading_indexes(headings)
    questions = extract_custom_test_questions(headings)
    if not questions:
        raise ValueError("No complete Question label/mark/max-mark groups were found.")

    if master_records is None:
        master_records, _ = read_master(MASTER_PATH)

    rows: list[dict[str, object]] = []
    for row_number in range(2, sheet.max_row + 1):
        if not any(sheet.cell(row_number, column).value is not None for column in range(1, sheet.max_column + 1)):
            continue
        row = {
            "Name": sheet.cell(row_number, indexes[mapping["Name"]] + 1).value,
            "Test title": sheet.cell(row_number, indexes[mapping["Test title"]] + 1).value,
            "values": {
                heading: sheet.cell(row_number, index + 1).value
                for heading, index in indexes.items()
            },
        }
        if "school_id" in indexes:
            row["school_id"] = school_id_text(sheet.cell(row_number, indexes["school_id"] + 1))
        if "classname" in indexes:
            row["classname"] = sheet.cell(row_number, indexes["classname"] + 1).value
        rows.append(row)
    workbook.close()

    tests: dict[str, list[dict[str, object]]] = {}
    for row in rows:
        title = "" if row["Test title"] is None else str(row["Test title"]).strip()
        if title:
            tests.setdefault(title, []).append(row)
    if not tests:
        raise ValueError("The custom Excel sheet has no Test title values.")

    connection = sqlite3.connect(MARKBOOK_DB)
    connection.execute("PRAGMA foreign_keys = ON")
    try:
        ensure_student_text_primary_key(connection)
        mark_columns = {
            column[1] for column in connection.execute("PRAGMA table_info(TestQuestionMark)").fetchall()
        }
        has_student_answer = "student_answer" in mark_columns
        connection.execute("BEGIN")

        imported_student_ids: set[str] = set()
        imported_marks = 0
        for test_title, test_rows in tests.items():
            existing_test = connection.execute(
                "SELECT test_id FROM Test WHERE lower(title) = lower(?) ORDER BY test_id LIMIT 1",
                (test_title,),
            ).fetchone()
            if existing_test:
                test_id = int(existing_test[0])
            else:
                cursor = connection.execute("INSERT INTO Test (title) VALUES (?)", (test_title,))
                test_id = int(cursor.lastrowid)

            question_ids: dict[int, int] = {}
            for display_order, question in enumerate(questions, start=1):
                label_values = [
                    row["values"].get(question["label_heading"])
                    for row in test_rows
                    if row["values"].get(question["label_heading"]) is not None
                ]
                label = str(label_values[0]).strip() if label_values else ""
                if not label:
                    continue

                max_values = [
                    row["values"].get(question["max_heading"])
                    for row in test_rows
                    if row["values"].get(question["max_heading"]) is not None
                ]
                if not max_values:
                    raise ValueError(f"Missing max mark for '{label}'.")
                max_mark = parse_integer_mark(max_values[0], str(question["max_heading"]))

                existing_question = connection.execute(
                    "SELECT question_id FROM TestQuestion WHERE test_id = ? AND lower(question_label) = lower(?) ORDER BY question_id LIMIT 1",
                    (test_id, label),
                ).fetchone()
                if existing_question:
                    question_id = int(existing_question[0])
                    connection.execute(
                        "UPDATE TestQuestion SET display_order = ?, max_mark = ? WHERE question_id = ?",
                        (display_order, max_mark, question_id),
                    )
                else:
                    cursor = connection.execute(
                        "INSERT INTO TestQuestion (test_id, question_label, display_order, max_mark) VALUES (?, ?, ?, ?)",
                        (test_id, label, display_order, max_mark),
                    )
                    question_id = int(cursor.lastrowid)
                question_ids[int(question["number"])] = question_id

            for row in test_rows:
                student_id = str(row.get("school_id", "")).strip()
                if not student_id:
                    counter = name_words(matching_name(row["Name"]))
                    matches = [
                        record for record in master_records
                        if name_words(f"{record['Forename']} {record['Surname']}") == counter
                    ]
                    if len(matches) != 1:
                        continue
                    student_id = str(matches[0]["school_id"]).strip()
                else:
                    matches = [
                        record for record in master_records
                        if str(record["school_id"]).strip() == student_id
                    ]
                    if not matches:
                        continue

                classname = row.get("classname")
                if classname:
                    matches = [
                        record for record in matches
                        if normalize_classname(record.get("classname", "")) == normalize_classname(classname)
                    ]
                    if not matches:
                        continue

                connection.execute("INSERT OR IGNORE INTO Student (student_id) VALUES (?)", (student_id,))
                imported_student_ids.add(student_id)

                for question_number, question_id in question_ids.items():
                    question = next(question for question in questions if int(question["number"]) == question_number)
                    label = row["values"].get(question["label_heading"])
                    if label is None:
                        label_heading = next(h for h in headings if h.casefold() == str(question["label_heading"]).casefold())
                        label = row["values"].get(label_heading)
                    mark_value = row["values"].get(question["mark_heading"])
                    if mark_value is None:
                        continue
                    mark = parse_integer_mark(mark_value, str(question["mark_heading"]))

                    if has_student_answer:
                        connection.execute(
                            "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded, student_answer) VALUES (?, ?, ?, ?) "
                            "ON CONFLICT(student_id, question_id) DO UPDATE SET mark_awarded = excluded.mark_awarded",
                            (student_id, question_id, mark, None),
                        )
                    else:
                        connection.execute(
                            "INSERT INTO TestQuestionMark (student_id, question_id, mark_awarded) VALUES (?, ?, ?) "
                            "ON CONFLICT(student_id, question_id) DO UPDATE SET mark_awarded = excluded.mark_awarded",
                            (student_id, question_id, mark),
                        )
                    imported_marks += 1

        connection.commit()
        violations = connection.execute("PRAGMA foreign_key_check").fetchall()
        if violations:
            raise RuntimeError("Markbook database contains foreign-key violations")
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    return {
        "test_count": len(tests),
        "test_title": ", ".join(tests.keys()),
        "question_count": len(questions),
        "imported_students": len(imported_student_ids),
        "imported_marks": imported_marks,
    }


def ensure_student_text_primary_key(connection: sqlite3.Connection) -> None:
    """Use TEXT for Student.student_id so leading-zero school IDs are preserved."""
    columns = connection.execute("PRAGMA table_info(Student)").fetchall()
    if not columns:
        return
    student_id_column = next(column for column in columns if column[1] == "student_id")
    if str(student_id_column[2]).upper() == "TEXT":
        return

    tables = {row[0] for row in connection.execute("SELECT name FROM sqlite_master WHERE type = 'table'")}
    if "TestQuestionMark" not in tables:
        raise RuntimeError("Cannot migrate Student: TestQuestionMark table is missing")

    mark_columns = {
        column[1] for column in connection.execute("PRAGMA table_info(TestQuestionMark)").fetchall()
    }
    has_student_answer = "student_answer" in mark_columns

    connection.execute("PRAGMA foreign_keys = OFF")
    connection.execute("BEGIN")
    try:
        connection.execute("CREATE TABLE Student__text (student_id TEXT PRIMARY KEY)")
        connection.execute("INSERT INTO Student__text (student_id) SELECT CAST(student_id AS TEXT) FROM Student")

        connection.execute("""CREATE TABLE TestQuestionMark__text (
            student_id TEXT NOT NULL,
            question_id INTEGER NOT NULL,
            mark_awarded INTEGER,
            student_answer TEXT,
            PRIMARY KEY (student_id, question_id),
            FOREIGN KEY (student_id) REFERENCES Student__text(student_id),
            FOREIGN KEY (question_id) REFERENCES TestQuestion(question_id)
        )""")
        if has_student_answer:
            connection.execute("""
                INSERT INTO TestQuestionMark__text (student_id, question_id, mark_awarded, student_answer)
                SELECT CAST(student_id AS TEXT), question_id, mark_awarded, student_answer
                FROM TestQuestionMark
            """)
        else:
            connection.execute("""
                INSERT INTO TestQuestionMark__text (student_id, question_id, mark_awarded)
                SELECT CAST(student_id AS TEXT), question_id, mark_awarded
                FROM TestQuestionMark
            """)

        connection.execute("DROP TABLE TestQuestionMark")
        connection.execute("DROP TABLE Student")
        connection.execute("ALTER TABLE Student__text RENAME TO Student")
        connection.execute("ALTER TABLE TestQuestionMark__text RENAME TO TestQuestionMark")
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.execute("PRAGMA foreign_keys = ON")


def choose_submission(responses: list[dict[str, object]]) -> tuple[dict[str, object] | None, str | None]:
    timestamped: list[tuple[datetime, dict[str, object]]] = []
    unreadable: list[dict[str, object]] = []
    for response in responses:
        timestamp = actual_datetime(response["Completion time"])
        if timestamp is None:
            unreadable.append(response)
        else:
            timestamped.append((timestamp, response))

    if timestamped:
        latest = max(timestamp for timestamp, _ in timestamped)
        latest_responses = [response for timestamp, response in timestamped if timestamp == latest]
        if unreadable:
            return None, "Ambiguous latest submission: missing or unreadable Completion time prevents determining the latest submission"
        if len(latest_responses) != 1:
            return None, "Ambiguous latest submission: Completion time is tied"
        return latest_responses[0], None
    if unreadable:
        return None, "Ambiguous latest submission: Completion time is missing or unreadable"
    return None, "Ambiguous latest submission: no usable submissions"


def build_report(master_records: list[dict[str, object]], quiz_exports: list[dict[str, object]], output_path: Path) -> dict[str, int]:
    union_columns: list[str] = ["Name", "Completion time"]
    for quiz in quiz_exports:
        mapping = quiz["mapping"]
        fixed_actual = set(mapping.values())
        for heading in quiz["headings"]:
            if heading and heading not in fixed_actual and heading not in union_columns:
                union_columns.append(heading)

    report_columns = ["Forename", "Surname", "school_id", "Quiz", "Status", "Total points"]
    for heading in union_columns:
        if heading not in report_columns:
            report_columns.append(heading)

    master_word_counts = [name_words(f"{record['Forename']} {record['Surname']}") for record in master_records]
    review_rows: list[list[object]] = []

    workbook = openpyxl.Workbook()
    report_sheet = workbook.active
    report_sheet.title = "Report"
    report_sheet.append(report_columns)

    for quiz in quiz_exports:
        quiz_label = str(quiz["label"])
        responses = quiz["rows"]
        quiz_classname = quiz.get("classname")

        quiz_master_records = master_records
        if quiz_classname:
            normalized_quiz_class = normalize_classname(quiz_classname)
            quiz_master_records = [
                record for record in master_records
                if normalize_classname(record.get("classname", "")) == normalized_quiz_class
            ]

        quiz_word_counts = [name_words(f"{record['Forename']} {record['Surname']}") for record in quiz_master_records]

        for master_index, record in enumerate(quiz_master_records):
            master_counter = quiz_word_counts[master_index]
            master_matches = [
                index for index, counter in enumerate(quiz_word_counts)
                if counter == master_counter
            ]

            if len(master_matches) != 1:
                report_row = report_template(record, quiz_label, "MISSING")
                report_sheet.append([report_row.get(column) for column in report_columns])
                continue

            matched_responses = [
                response for response in responses
                if name_words(matching_name(response["Name"])) == master_counter
            ]

            if not matched_responses:
                report_row = report_template(record, quiz_label, "MISSING")
                report_sheet.append([report_row.get(column) for column in report_columns])
                continue

            chosen, ambiguity_reason = choose_submission(matched_responses)
            if ambiguity_reason:
                review_rows.append([
                    quiz_label,
                    matched_responses[0]["Name"],
                    ambiguity_reason,
                ])
                report_row = report_template(record, quiz_label, "PRESENT")
                report_sheet.append([report_row.get(column) for column in report_columns])
                continue

            if chosen is None:
                continue

            report_row = report_template(record, quiz_label, "PRESENT")
            report_row["Total points"] = chosen["Total points"]
            report_row["Name"] = chosen["Name"]
            report_row["Completion time"] = chosen["Completion time"]
            chosen_values = chosen["values"]
            for column in report_columns:
                if column not in report_row and column in chosen_values:
                    report_row[column] = chosen_values[column]
            report_sheet.append([report_row.get(column) for column in report_columns])

    # Review all unresolved name matches independently of submission timestamps.
    for quiz in quiz_exports:
        quiz_label = str(quiz["label"])
        quiz_master_records = master_records
        if quiz.get("classname"):
            normalized_quiz_class = normalize_classname(quiz.get("classname"))
            quiz_master_records = [
                record for record in master_records
                if normalize_classname(record.get("classname", "")) == normalized_quiz_class
            ]
        quiz_word_counts = [name_words(f"{record['Forename']} {record['Surname']}") for record in quiz_master_records]
        for response in quiz["rows"]:
            response_counter = name_words(matching_name(response["Name"]))
            matches = [
                record for record, counter in zip(quiz_master_records, quiz_word_counts)
                if counter == response_counter
            ]
            if not matches:
                review_rows.append([
                    quiz_label,
                    response["Name"],
                    "Unmatched name: no master record has exactly the same name words",
                ])
            elif len(matches) > 1:
                review_rows.append([
                    quiz_label,
                    response["Name"],
                    "Ambiguous name: more than one master record has exactly the same name words",
                ])

    review_sheet = workbook.create_sheet("Review")
    review_sheet.append(["Quiz", "Original Forms Name", "Reason"])
    review_sheet.append([None, None, "Unresolved name matches can leave a student marked MISSING even if they submitted."])
    for row in review_rows:
        review_sheet.append(row)

    school_id_column = report_columns.index("school_id") + 1
    for row_number in range(2, report_sheet.max_row + 1):
        report_sheet.cell(row_number, school_id_column).number_format = "@"

    for sheet in (report_sheet, review_sheet):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True)

    actual_rows = report_sheet.max_row - 1
    expected_rows = 0
    for quiz in quiz_exports:
        quiz_master_records = master_records
        if quiz.get("classname"):
            normalized_quiz_class = normalize_classname(quiz.get("classname"))
            quiz_master_records = [
                record for record in master_records
                if normalize_classname(record.get("classname", "")) == normalized_quiz_class
            ]
        expected_rows += len(quiz_master_records)

    if actual_rows != expected_rows:
        workbook.close()
        raise RuntimeError(f"Report row count check failed: expected {expected_rows}, got {actual_rows}")

    workbook.save(output_path)
    workbook.close()
    return {"master_students": len(master_records), "quizzes": len(quiz_exports), "data_rows": actual_rows}


def report_template(record: dict[str, object], quiz_label: str, status: str) -> dict[str, object]:
    return {
        "Forename": record["Forename"],
        "Surname": record["Surname"],
        "school_id": record["school_id"],
        "Quiz": quiz_label,
        "Status": status,
        "Total points": None,
    }


def next_output_path(forms_paths: list[Path]) -> Path:
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    if len(forms_paths) == 1:
        base_name = f"{forms_paths[0].stem} PROCESSED"
    else:
        base_name = f"Combined {len(forms_paths)} quizzes PROCESSED"
    output = PROCESSED_DIR / f"{base_name}.xlsx"
    counter = 1
    while output.exists():
        output = PROCESSED_DIR / f"{base_name}_{counter}.xlsx"
        counter += 1
    return output


def extract_classname(filename: str) -> str | None:
    """Extract patterns such as 9B3_Co1_b and return 9B3Co1_b."""
    match = re.search(r"(?<![A-Za-z0-9])(\d{1,2}[A-Z]\d)[_ ]([A-Za-z]+\d+)_(\w+)", filename, re.IGNORECASE)
    if not match:
        return None
    return f"{match.group(1)}{match.group(2)}_{match.group(3)}"


def normalize_classname(value: object) -> str:
    """Normalize class values for filtering without changing the displayed confirmed name."""
    if value is None:
        return ""
    return re.sub(r"[_\s]+", "", str(value)).casefold()


def confirm_quiz_classname(path: Path) -> str:
    extracted = extract_classname(path.name)
    if extracted:
        while True:
            answer = input(f"Extracted classname '{extracted}' from '{path.name}'. Confirm? [y/n]: ").strip().casefold()
            if answer in ("y", "yes"):
                return extracted
            if answer in ("n", "no"):
                break
            print("Enter y or n.")

    while True:
        answer = input("Enter the classname for this quiz (for example 9B3Co1_b): ").strip()
        if answer:
            return answer
        print("A classname is required.")


def extract_quiz_name(filename: str) -> str:
    """Return the filename text before the first bracketed section."""
    name = Path(filename).stem
    return name.split("(", 1)[0].strip()


def run() -> None:
    master_path = MASTER_PATH
    print(f"Configured master spreadsheet: {master_path.name}")

    master_records, _ = read_master(master_path)

    forms_files = choose_many(spreadsheet_files(FORMS_DIR))
    quiz_exports: list[dict[str, object]] = []
    for forms_path in forms_files:
        rows, headings, mapping = read_forms(forms_path)
        quiz_name = extract_quiz_name(forms_path.name)
        print(f"Quiz name: {quiz_name}")
        quiz_exports.append({
            "label": quiz_name,
            "classname": confirm_quiz_classname(forms_path),
            "rows": rows,
            "headings": headings,
            "mapping": mapping,
        })

    output_path = next_output_path(forms_files)
    counts = build_report(master_records, quiz_exports, output_path)

    from modules.master_writer import write_quiz_scores
    for quiz in quiz_exports:
        write_quiz_scores(master_path, master_records, quiz)

    print(f"\nSaved report: {output_path}")
    print(
        f"Checked report: {counts['data_rows']} data rows "
        f"({counts['master_students']} master students × {counts['quizzes']} quizzes)"
    )


LEGACY_APP_PATH = ROOT.parent / "student_db" / "app.py"


def load_legacy_app():
    if not LEGACY_APP_PATH.is_file():
        raise RuntimeError(f"Legacy markbook application not found: {LEGACY_APP_PATH}")

    import importlib.util
    import sys

    legacy_root = str(LEGACY_APP_PATH.parent)
    if legacy_root not in sys.path:
        sys.path.insert(0, legacy_root)

    spec = importlib.util.spec_from_file_location("student_db_markbook_app", LEGACY_APP_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError("Could not load the legacy markbook application")
    legacy = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(legacy)

    legacy.DB_PATH = MARKBOOK_DB
    legacy.MASTER_SPREADSHEET = MASTER_PATH
    legacy.MSFORMS_IMPORT_DIR = FORMS_DIR
    legacy.PROCESSED_DIR = PROCESSED_DIR
    legacy.IMPORT_DIR = ROOT / "import"
    legacy.MARKBOOK_IMPORT_DIR = ROOT / "import" / "markbook"
    legacy.DEFAULT_EXPORT_FILE = PROCESSED_DIR / "ExportedMarkbook.xlsx"
    legacy.CLASS_EXPORT_FILE = PROCESSED_DIR / "ClassExports.xlsx"
    return legacy


def select_legacy_teacher(legacy) -> str:
    while True:
        print("\n=== Select Teacher ===")
        names = [str(name) for name in legacy.VALID_TEACHER_NAMES]
        for number, name in enumerate(names, start=1):
            print(f"{number}. {name}")
        answer = input("Teacher number (or q to cancel): ").strip().casefold()
        if answer == "q":
            raise SystemExit("Teacher selection cancelled")
        if answer.isdigit() and 1 <= int(answer) <= len(names):
            legacy.ACTIVE_TEACHER = names[int(answer) - 1]
            print(f"Active teacher: {legacy.ACTIVE_TEACHER}")
            return legacy.ACTIVE_TEACHER
        print("Invalid teacher selection.")


def main() -> None:
    legacy = load_legacy_app()
    legacy.ensure_database()
    legacy.ensure_import_folders()
    if not legacy.ACTIVE_TEACHER:
        select_legacy_teacher(legacy)

    while True:
        print(f"\n=== Markbook SQLite Menu — Teacher: {legacy.ACTIVE_TEACHER or 'Not selected'} ===")
        print("Microsoft Forms / Custom Excel Processor")
        print("1. Import a Microsoft Forms test")
        print("2. Import a custom Excel test")
        print("3. Generate combined Microsoft Forms Excel report")
        print("4. Export student and test data to Excel")
        print("5. Configuration")
        print("6. Change active teacher")
        print("7. Import markbook/workbook as active teacher")
        print("9. Export test data model to Excel")
        print("8. Exit (or enter q)")
        answer = input("Select a menu option: ").strip().casefold()
        if answer == "1":
            try:
                counts = import_msforms_test()
                print(
                    f"Imported test '{counts['test_title']}': "
                    f"{counts['question_count']} questions, "
                    f"{counts['imported_students']} students, "
                    f"{counts['imported_marks']} marks"
                )
            except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
                print(f"Error: {exc}")
        elif answer == "2":
            try:
                counts = import_custom_test()
                print(
                    f"Imported custom test '{counts['test_title']}': "
                    f"{counts['question_count']} questions, "
                    f"{counts['imported_students']} students, "
                    f"{counts['imported_marks']} marks"
                )
            except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
                print(f"Error: {exc}")
        elif answer == "3":
            try:
                run()
            except (ValueError, RuntimeError, OSError) as exc:
                print(f"Error: {exc}")
        elif answer == "4":
            try:
                legacy.export_menu()
            except (ValueError, RuntimeError, sqlite3.Error, OSError) as exc:
                print(f"Error: {exc}")
        elif answer == "5":
            try:
                legacy.config_menu()
            except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
                print(f"Error: {exc}")
        elif answer == "6":
            select_legacy_teacher(legacy)
        elif answer == "7":
            try:
                legacy.import_selected_workbooks()
            except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
                print(f"Error: {exc}")
        elif answer == "9":
            try:
                output_path = export_test_data()
                print(f"Saved test data export: {output_path}")
            except (ValueError, RuntimeError, sqlite3.Error, OSError) as exc:
                print(f"Error: {exc}")
        elif answer == "8" or answer == "q":
            print("Goodbye.")
            return
        else:
            print("Invalid menu option.")


def test_data_processing_menu(legacy) -> None:
    while True:
        print(f"\n=== Test Data Import and Processing — Teacher: {legacy.ACTIVE_TEACHER or 'Not selected'} ===")
        print("1. Configuration")
        print("2. Import workbook")
        print("3. Export")
        print("4. Change active teacher")
        print("q. Back")
        answer = input("Select a menu option: ").strip().casefold()
        try:
            if answer == "1":
                legacy.config_menu()
            elif answer == "2":
                legacy.import_selected_workbooks()
            elif answer == "3":
                legacy.export_menu()
            elif answer == "4":
                select_legacy_teacher(legacy)
            elif answer == "q":
                return
            else:
                print("Invalid menu option.")
        except (ValueError, RuntimeError, sqlite3.Error, OSError, SystemExit) as exc:
            print(f"Error: {exc}")


def export_test_data(output_path: Path | None = None) -> Path:
    """Export the markbook test model as one flat Excel table."""
    if not MARKBOOK_DB.is_file():
        raise ValueError(f"Markbook database not found: {MARKBOOK_DB}")

    if output_path is None:
        PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
        output_path = PROCESSED_DIR / "test_results_export.xlsx"
        counter = 1
        while output_path.exists():
            output_path = PROCESSED_DIR / f"test_results_export_{counter}.xlsx"
            counter += 1

    connection = sqlite3.connect(MARKBOOK_DB)
    connection.execute("PRAGMA foreign_keys = ON")
    try:
        required_tables = {row[0] for row in connection.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table'"
        )}
        missing = {"Student", "Test", "TestQuestion", "TestQuestionMark"} - required_tables
        if missing:
            raise ValueError("Markbook database is missing tables: " + ", ".join(sorted(missing)))

        mark_columns = {
            column[1] for column in connection.execute("PRAGMA table_info(TestQuestionMark)").fetchall()
        }
        student_answer_select = "m.student_answer" if "student_answer" in mark_columns else "NULL"

        rows = connection.execute(f"""
            SELECT
                s.student_id,
                t.test_id,
                t.title,
                q.question_id,
                q.question_label,
                q.display_order,
                q.max_mark,
                m.mark_awarded,
                {student_answer_select}
            FROM Student AS s
            CROSS JOIN Test AS t
            JOIN TestQuestion AS q ON q.test_id = t.test_id
            LEFT JOIN TestQuestionMark AS m
              ON m.student_id = s.student_id
             AND m.question_id = q.question_id
            ORDER BY s.student_id, t.test_id, q.display_order, q.question_id
        """).fetchall()

        violations = connection.execute("PRAGMA foreign_key_check").fetchall()
        if violations:
            raise RuntimeError("Markbook database contains foreign-key violations")
    finally:
        connection.close()

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Test Data"
    headers = [
        "student_id", "test_id", "test_title", "question_id",
        "question_label", "display_order", "max_mark", "mark_awarded",
        "student_answer",
    ]
    sheet.append(headers)
    for row in rows:
        sheet.append(list(row))

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = openpyxl.styles.Font(bold=True)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()
    return output_path


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelled.")
