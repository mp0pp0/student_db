"""Combined Microsoft Forms report (PRESENT/MISSING) and master sheet quiz scores."""

from __future__ import annotations

import shutil
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from modules.spreadsheets import (
    MASTER_HEADINGS,
    Mapper,
    class_key,
    name_words,
    read_sheet,
    record_words,
)

FORMS_HEADINGS = ["Name", "Total points", "Completion time"]
REPORT_COLUMNS = ["Forename", "Surname", "school_id", "Quiz", "Status", "Total points"]

ParseTime = Callable[[Any], "datetime | None"]


def read_quiz(path: Path, label: str, classname: str, mapper: Mapper) -> dict[str, Any]:
    headings, rows = read_sheet(path)
    mapping = mapper(FORMS_HEADINGS, headings)
    responses = []
    for row in rows:
        values = {heading: cell.value for heading, cell in zip(headings, row) if heading}
        for name in FORMS_HEADINGS:
            values[name] = row[mapping[name]].value
        responses.append(values)
    mapped = {headings[mapping[name]] for name in FORMS_HEADINGS}
    return {
        "label": label,
        "classname": classname,
        "rows": responses,
        "extra_headings": [h for h in headings if h and h not in mapped],
    }


def latest_submission(responses: list[dict], parse_time: ParseTime) -> tuple[dict | None, str | None]:
    """Pick the latest response, or give the reason none can safely be picked."""
    times = [parse_time(response["Completion time"]) for response in responses]
    if any(value is None for value in times):
        return None, "Ambiguous latest submission: Completion time is missing or unreadable"
    times = [value.replace(tzinfo=None) for value in times]
    latest = [r for r, value in zip(responses, times) if value == max(times)]
    if len(latest) != 1:
        return None, "Ambiguous latest submission: Completion time is tied"
    return latest[0], None


def class_records(master: list[dict], classname: str) -> list[dict]:
    records = [r for r in master if class_key(r["classname"]) == class_key(classname)]
    if not records:
        raise ValueError(f"No master students found for class '{classname}'")
    return records


def match_quiz(records: list[dict], quiz: dict, parse_time: ParseTime):
    """Yield (record, chosen response, present, review reason) for each class member."""
    words = [record_words(record) for record in records]
    for record, student in zip(records, words):
        responses = [r for r in quiz["rows"] if name_words(r["Name"]) == student]
        if words.count(student) != 1 or not responses:
            yield record, None, False, None
            continue
        chosen, reason = latest_submission(responses, parse_time)
        yield record, chosen, True, (responses[0]["Name"], reason) if reason else None


def build_report(master: list[dict], quizzes: list[dict], output: Path, parse_time: ParseTime) -> dict[str, int]:
    extra = ["Name", "Completion time"]
    for quiz in quizzes:
        extra += [h for h in quiz["extra_headings"] if h not in extra]
    columns = REPORT_COLUMNS + [h for h in extra if h not in REPORT_COLUMNS]

    workbook = Workbook()
    report = workbook.active
    report.title = "Report"
    report.append(columns)
    review_rows = []

    for quiz in quizzes:
        records = class_records(master, quiz["classname"])
        for record, chosen, present, review in match_quiz(records, quiz, parse_time):
            row = dict(chosen or {})
            row.update({name: record[name] for name in MASTER_HEADINGS[:3]})
            row.update({"Quiz": quiz["label"], "Status": "PRESENT" if present else "MISSING"})
            report.append([row.get(column) for column in columns])
            if review:
                review_rows.append([quiz["label"], *review])

        words = [record_words(record) for record in records]
        for response in quiz["rows"]:
            count = words.count(name_words(response["Name"]))
            if count == 0:
                reason = "Unmatched name: no master record has exactly the same name words"
            elif count > 1:
                reason = "Ambiguous name: more than one master record has exactly the same name words"
            else:
                continue
            review_rows.append([quiz["label"], response["Name"], reason])

    review_sheet = workbook.create_sheet("Review")
    review_sheet.append(["Quiz", "Original Forms Name", "Reason"])
    review_sheet.append([None, None, "Unresolved name matches can leave a student marked MISSING even if they submitted."])
    for row in review_rows:
        review_sheet.append(row)

    for row_number in range(2, report.max_row + 1):
        report.cell(row_number, columns.index("school_id") + 1).number_format = "@"
    for sheet in (report, review_sheet):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True)

    data_rows = report.max_row - 1
    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output)
    workbook.close()
    return {"quizzes": len(quizzes), "data_rows": data_rows, "review_rows": len(review_rows)}


def openpyxl_would_lose_content(path: Path) -> bool:
    """True for workbooks with in-cell pictures or macros, which openpyxl drops on save."""
    with zipfile.ZipFile(path) as archive:
        return any(
            name.startswith("xl/richData/") or name == "xl/vbaProject.bin"
            for name in archive.namelist()
        )


def write_quiz_scores(
    master_path: Path,
    quizzes: list[dict],
    mapper: Mapper,
    parse_time: ParseTime,
    working_dir: Path,
) -> Path:
    """Write each quiz's total points into a column named after the quiz.

    The master is updated in place (after a backup) when that is safe. Otherwise
    the master is left alone and a separate scores copy is created and updated.
    """
    working_dir.mkdir(parents=True, exist_ok=True)
    if openpyxl_would_lose_content(master_path):
        target = working_dir / f"{master_path.stem} quiz scores.xlsx"
        source = target if target.exists() else master_path
    else:
        target = source = master_path
        stamp = datetime.now().strftime("%Y%m%d%H%M%S")
        shutil.copy2(master_path, working_dir / f"{master_path.stem} backup {stamp}{master_path.suffix}")

    workbook = load_workbook(source)
    try:
        sheet = workbook.active
        headings = ["" if c.value is None else str(c.value).strip() for c in sheet[1]]
        mapping = mapper(MASTER_HEADINGS, headings)
        rows = [row for row in sheet.iter_rows(min_row=2) if any(c.value is not None for c in row)]
        records = [
            {name: str(row[mapping[name]].value or "").strip() for name in MASTER_HEADINGS}
            | {"row": row[0].row}
            for row in rows
        ]

        # In-cell pictures load as '#VALUE!' and cannot be saved: blank them in the copy.
        if "Photo" in headings:
            for row in rows:
                if row[headings.index("Photo")].value == "#VALUE!":
                    row[headings.index("Photo")].value = None

        for quiz in quizzes:
            if quiz["label"] not in headings:
                headings.append(quiz["label"])
                sheet.cell(1, len(headings)).value = quiz["label"]
            column = headings.index(quiz["label"]) + 1
            # Only this class is touched, so other classes keep their scores.
            matches = match_quiz(class_records(records, quiz["classname"]), quiz, parse_time)
            for record, chosen, _, _ in matches:
                sheet.cell(record["row"], column).value = chosen["Total points"] if chosen else None
        workbook.save(target)
    finally:
        workbook.close()
    return target
