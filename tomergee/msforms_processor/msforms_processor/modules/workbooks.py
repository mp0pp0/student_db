import shutil
import tempfile
from pathlib import Path

import openpyxl


def worksheet_data(path: Path):
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as temp:
        temp_path = Path(temp.name)
    shutil.copy2(path, temp_path)
    workbook = openpyxl.load_workbook(temp_path, read_only=False, data_only=True)
    temp_path.unlink(missing_ok=True)
    sheet = workbook.active
    headings = [str(cell.value).strip() if cell.value is not None else "" for cell in sheet[1]]
    return workbook, sheet, headings


def heading_indexes(headings):
    return {heading: index for index, heading in enumerate(headings) if heading}
