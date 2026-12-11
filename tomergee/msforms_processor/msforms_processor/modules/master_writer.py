from pathlib import Path

import openpyxl

from .matching import matching_name, name_words


def write_quiz_scores(master_path: Path, master_records, quiz: dict) -> None:
    """Append a quiz-name column to the master workbook and write matched scores."""
    workbook = openpyxl.load_workbook(master_path)
    sheet = workbook.active

    headings = {str(sheet.cell(1, column).value).strip(): column
                for column in range(1, sheet.max_column + 1)
                if sheet.cell(1, column).value is not None}

    required = {"Forename", "Surname", "school_id", "classname"}
    missing = required - set(headings)
    if missing:
        workbook.close()
        raise ValueError("Missing master headings: " + ", ".join(sorted(missing)))

    quiz_name = str(quiz["label"])
    if quiz_name in headings:
        quiz_column = headings[quiz_name]
    else:
        quiz_column = sheet.max_column + 1
        sheet.cell(1, quiz_column).value = quiz_name

    from .timestamps import choose_submission

    def name_key(value):
        return frozenset(name_words(value).items())

    master_rows = list(master_records)

    for row_number in range(2, sheet.max_row + 1):
        if not any(sheet.cell(row_number, column).value is not None
                   for column in range(1, sheet.max_column + 1)):
            continue

        forename = sheet.cell(row_number, headings["Forename"]).value or ""
        surname = sheet.cell(row_number, headings["Surname"]).value or ""
        classname = sheet.cell(row_number, headings["classname"]).value or ""

        from .matching import normalize_classname
        normalized_class = normalize_classname(quiz.get("classname", ""))
        if normalized_class and normalize_classname(classname) != normalized_class:
            sheet.cell(row_number, quiz_column).value = None
            continue

        counter = name_key(f"{forename} {surname}")
        matching_records = [
            record for record in master_rows
            if name_key(f"{record['Forename']} {record['Surname']}") == counter
        ]
        if len(matching_records) != 1:
            sheet.cell(row_number, quiz_column).value = None
            continue

        matched = [
            response for response in quiz["rows"]
            if name_key(matching_name(response["Name"])) == counter
        ]
        if not matched:
            sheet.cell(row_number, quiz_column).value = None
            continue

        chosen, _ = choose_submission(matched)
        sheet.cell(row_number, quiz_column).value = chosen["Total points"] if chosen else None

    workbook.save(master_path)
    workbook.close()
