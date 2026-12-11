from __future__ import annotations

import glob
import re
import shutil
import sys
import tempfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Iterable

import openpyxl
from dateutil import parser as date_parser


ROOT = Path(__file__).resolve().parent
MASTER_DIR = ROOT / "master_sheet_import"
FORMS_DIR = ROOT / "ms_forms_data"


def spreadsheet_files(directory: Path) -> list[Path]:
    return sorted(
        (p for p in directory.glob("*.xlsx") if p.is_file()),
        key=lambda p: p.name.lower(),
    )


def print_menu(title: str, files: list[Path]) -> None:
    print(f"\n{title}")
    for index, file in enumerate(files, start=1):
        print(f"{index}. {file.name}")


def choose_one(files: list[Path]) -> Path:
    if not files:
        raise SystemExit(f"No .xlsx files found.")
    print_menu("Available spreadsheets", files)
    while True:
        answer = input("Select exactly one number: ").strip()
        if answer.isdigit():
            index = int(answer)
            if 1 <= index <= len(files):
                return files[index - 1]
        print("Invalid selection. Enter exactly one number from the menu.")


def choose_many(files: list[Path]) -> list[Path]:
    if not files:
        raise SystemExit("No .xlsx files found.")
    print_menu("Available Forms exports", files)
    while True:
        answer = input("Select one or more comma-separated numbers: ").strip()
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


def worksheet_headings(path: Path, sheet_name: str | None = None) -> tuple[openpyxl.Workbook, openpyxl.worksheet.worksheet.Worksheet, list[str]]:
    temp_path = Path(tempfile.gettempdir()) / f"ms_forms_processor_{path.name}"
    shutil.copy2(path, temp_path)
    workbook = openpyxl.load_workbook(temp_path, read_only=False, data_only=True)
    sheet = workbook[sheet_name] if sheet_name else workbook.active
    headings = []
    for cell in sheet[1]:
        value = cell.value
        headings.append(str(value).strip() if value is not None else "")
    return workbook, sheet, headings


def column_indexes(headings: Iterable[str]) -> dict[str, int]:
    result: dict[str, int] = {}
    for index, heading in enumerate(headings):
        if heading and heading not in result:
            result[heading] = index
    return result


def ask_mapping(required: list[str], headings: list[str]) -> dict[str, str]:
    mappings: dict[str, str] = {}
    available = [heading for heading in headings if heading]
    print("\nHeadings found:")
    for index, heading in enumerate(available, start=1):
        print(f"{index}. {heading}")

    for required_heading in required:
        exact_matches = [h for h in available if h.casefold() == required_heading.casefold()]
        if len(exact_matches) == 1:
            mappings[required_heading] = exact_matches[0]
            continue
        while True:
            answer = input(
                f"Required heading '{required_heading}' is missing. "
                "Enter the matching heading number (or 0 to cancel): "
            ).strip()
            if answer == "0":
                raise SystemExit("Cancelled: required column mapping was not confirmed.")
            if answer.isdigit() and 1 <= int(answer) <= len(available):
                mappings[required_heading] = available[int(answer) - 1]
                break
            print("Invalid mapping number.")
    return mappings


def confirm_mapping(required: list[str], headings: list[str]) -> dict[str, str]:
    missing = [h for h in required if h not in headings]
    if not missing:
        return {h: h for h in required}
    print("\nMissing required headings:", ", ".join(missing))
    return ask_mapping(required, headings)


def words(value: object) -> Counter[str]:
    text = re.sub(r"[^\w]+", " ", str(value), flags=re.UNICODE)
    return Counter(word.casefold() for word in text.split() if word)


def matching_name(value: object) -> str:
    text = "" if value is None else str(value).strip()
    return re.sub(r"\s*\([^)]*\)\s*$", "", text).strip()


def actual_datetime(value: object) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, int | float):
        try:
            return openpyxl.utils.datetime.from_excel(value)
        except (TypeError, ValueError, OverflowError):
            return None
    text = str(value).strip()
    if not text:
        return None
    try:
        parsed = date_parser.parse(text)
        return parsed.replace(tzinfo=None)
    except (ValueError, OverflowError, TypeError):
        return None


def clean_output_value(value: object) -> object:
    if value is None:
        return None
    if isinstance(value, (datetime,)):
        return value
    return value


def main() -> None:
    master_files = spreadsheet_files(MASTER_DIR)
    master_path = choose_one(master_files)

    master_workbook, master_sheet, master_headings = worksheet_headings(master_path)
    master_mapping = confirm_mapping(["Forename", "Surname", "school_id"], master_headings)
    master_indexes = column_indexes(master_headings)

    # Resolve heading names and keep school_id as text.
    records: list[dict[str, object]] = []
    for row in master_sheet.iter_rows(min_row=2, values_only=True):
        if not any(value is not None for value in row):
            continue
        forename_heading = master_mapping["Forename"]
        surname_heading = master_mapping["Surname"]
        school_heading = master_mapping["school_id"]
        records.append({
            "Forename": row[master_indexes[forename_heading]] if row[master_indexes[forename_heading]] is not None else "",
            "Surname": row[master_indexes[surname_heading]] if row[master_indexes[surname_heading]] is not None else "",
            "school_id": str(row[master_indexes[school_heading]]) if row[master_indexes[school_heading]] is not None else "",
        })
    master_workbook.close()

    forms_files = choose_many(spreadsheet_files(FORMS_DIR))

    quiz_exports: list[dict[str, object]] = []
    union_forms_columns: list[str] = []

    for forms_path in forms_files:
        _, forms_sheet, forms_headings = worksheet_headings(forms_path)
        mapping = confirm_mapping(["Name", "Total points", "Completion time"], forms_headings)
        indexes = column_indexes(forms_headings)

        name_heading = mapping["Name"]
        total_heading = mapping["Total points"]
        time_heading = mapping["Completion time"]

        for heading in forms_headings:
            if heading and heading not in ("Name", "Total points", "Completion time") and heading not in union_forms_columns:
                union_forms_columns.append(heading)

        rows: list[dict[str, object]] = []
        for row in forms_sheet.iter_rows(min_row=2, values_only=True):
            if not any(value is not None for value in row):
                continue
            original_name = row[indexes[name_heading]] if indexes[name_heading] < len(row) else None
            total_points = row[indexes[total_heading]] if indexes[total_heading] < len(row) else None
            completion = row[indexes[time_heading]] if indexes[time_heading] < len(row) else None
            rows.append({
                "Name": original_name,
                "Total points": total_points,
                "Completion time": completion,
                "values": {
                    heading: row[indexes[heading]] if heading in indexes and indexes[heading] < len(row) else None
                    for heading in forms_headings
                    if heading
                },
            })

        quiz_exports.append({
            "label": forms_path.stem,
            "rows": rows,
            "mapping": mapping,
            "indexes": indexes,
        })

    # A Forms column named Total points, Completion time or Name is represented in the fixed report columns.
    fixed_forms = ["Name", "Total points", "Completion time"]

    report_columns = ["Forename", "Surname", "school_id", "Quiz", "Status", "Total points"]
    report_columns.extend(union_forms_columns)

    # Ensure Name and Completion time are included even if mapping names differ; mapped headings are
    # normalized to the required report labels. union_forms_columns contains all unmapped other headings.
    for heading in ["Name", "Completion time"]:
        if heading not in report_columns:
            report_columns.append(heading)

    # Normalize final column order: fixed master and Total points, then every union Forms column,
    # followed by original Name and Completion time if they were not already in the union.
    report_columns = ["Forename", "Surname", "school_id", "Quiz", "Status", "Total points"]
    report_columns.extend(heading for heading in union_forms_columns if heading not in ("Name", "Total points", "Completion time"))
    if "Name" not in report_columns:
        report_columns.append("Name")
    if "Completion time" not in report_columns:
        report_columns.append("Completion time")

    review_rows: list[list[object]] = []

    output_workbook = openpyxl.Workbook()
    report_sheet = output_workbook.active
    report_sheet.title = "Report"
    report_sheet.append(report_columns)

    master_word_counts = [words(f"{record['Forename']} {record['Surname']}") for record in records]

    for quiz in quiz_exports:
        quiz_label = str(quiz["label"])
        responses = quiz["rows"]

        for master_index, record in enumerate(records):
            matched_responses: list[dict[str, object]] = []
            master_counter = master_word_counts[master_index]

            master_matches = [
                candidate_index
                for candidate_index, candidate_counter in enumerate(master_word_counts)
                if candidate_counter == master_counter
            ]
            if len(master_matches) != 1:
                report_row = {
                    "Forename": record["Forename"],
                    "Surname": record["Surname"],
                    "school_id": record["school_id"],
                    "Quiz": quiz_label,
                    "Status": "MISSING",
                    "Total points": None,
                }
                for heading in report_columns:
                    if heading not in report_row:
                        report_row[heading] = None
                report_sheet.append([report_row[h] for h in report_columns])
                continue

            for response in responses:
                if words(matching_name(response["Name"])) == master_counter:
                    matched_responses.append(response)

            if not matched_responses:
                report_row = {
                    "Forename": record["Forename"],
                    "Surname": record["Surname"],
                    "school_id": record["school_id"],
                    "Quiz": quiz_label,
                    "Status": "MISSING",
                    "Total points": None,
                }
                for heading in report_columns:
                    if heading not in report_row:
                        report_row[heading] = None
                report_sheet.append([report_row[h] for h in report_columns])
                continue

            # Exact master matching has already guaranteed uniqueness; response ambiguity here is
            # separate from submission timestamp ambiguity.
            timestamped: list[tuple[datetime, dict[str, object]]] = []
            unreadable: list[dict[str, object]] = []
            for response in matched_responses:
                timestamp = actual_datetime(response["Completion time"])
                if timestamp is None:
                    unreadable.append(response)
                else:
                    timestamped.append((timestamp, response))

            chosen: dict[str, object] | None = None
            reason: str | None = None

            if timestamped:
                latest = max(timestamp for timestamp, _ in timestamped)
                latest_responses = [response for timestamp, response in timestamped if timestamp == latest]
                if unreadable:
                    reason = "Ambiguous latest submission: missing or unreadable Completion time prevents determining the latest submission"
                elif len(latest_responses) != 1:
                    reason = "Ambiguous latest submission: Completion time is tied"
                else:
                    chosen = latest_responses[0]
            elif unreadable:
                reason = "Ambiguous latest submission: Completion time is missing or unreadable"

            if reason:
                # Name was matched, so the student is present, but no submission result is chosen arbitrarily.
                review_rows.append([quiz_label, unreadable[0]["Name"] if unreadable else matched_responses[0]["Name"], reason])
                report_row = {
                    "Forename": record["Forename"],
                    "Surname": record["Surname"],
                    "school_id": record["school_id"],
                    "Quiz": quiz_label,
                    "Status": "PRESENT",
                    "Total points": None,
                }
                for heading in report_columns:
                    if heading not in report_row:
                        report_row[heading] = None
                report_sheet.append([report_row[h] for h in report_columns])
                continue

            if chosen is None:
                continue

            report_row = {
                "Forename": record["Forename"],
                "Surname": record["Surname"],
                "school_id": record["school_id"],
                "Quiz": quiz_label,
                "Status": "PRESENT",
            }
            mapped_values = chosen["values"]
            report_row["Total points"] = chosen["Total points"]
            for heading in report_columns:
                if heading not in report_row:
                    if heading == "Name":
                        report_row[heading] = chosen["Name"]
                    elif heading == "Completion time":
                        report_row[heading] = chosen["Completion time"]
                    elif heading in mapped_values:
                        report_row[heading] = clean_output_value(mapped_values[heading])
                    else:
                        report_row[heading] = None
            report_sheet.append([report_row[h] for h in report_columns])

    # Review unmatched and ambiguous name matches against the master.
    for quiz in quiz_exports:
        quiz_label = str(quiz["label"])
        for response in quiz["rows"]:
            stripped = matching_name(response["Name"])
            matches = [record for record, counter in zip(records, master_word_counts) if words(stripped) == counter]
            if len(matches) == 0:
                review_rows.append([quiz_label, response["Name"], "Unmatched name: no master record has exactly the same name words"])
            elif len(matches) > 1:
                review_rows.append([quiz_label, response["Name"], "Ambiguous name: more than one master record has exactly the same name words"])

    review_sheet = output_workbook.create_sheet("Review")
    review_sheet.append(["Quiz", "Original Forms Name", "Reason"])
    review_sheet.append([None, None, "Unresolved name matches can leave a student marked MISSING even if they submitted."])
    for review_row in review_rows:
        review_sheet.append(review_row)

    # Text-format school IDs and make headers readable.
    school_id_column = report_columns.index("school_id") + 1
    for row in range(2, report_sheet.max_row + 1):
        report_sheet.cell(row=row, column=school_id_column).number_format = "@"

    for sheet in (report_sheet, review_sheet):
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True)

    output_name = ROOT / "ms_forms_combined_report.xlsx"
    counter = 1
    while output_name.exists():
        output_name = ROOT / f"ms_forms_combined_report_{counter}.xlsx"
        counter += 1

    expected_rows = len(records) * len(forms_files)
    actual_rows = report_sheet.max_row - 1
    if actual_rows != expected_rows:
        raise RuntimeError(f"Report row count check failed: expected {expected_rows}, got {actual_rows}")

    output_workbook.save(output_name)
    print(f"\nSaved report: {output_name}")
    print(f"Checked report: {actual_rows} data rows ({len(records)} master students × {len(forms_files)} quizzes)")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelled.")
        raise SystemExit(130)
