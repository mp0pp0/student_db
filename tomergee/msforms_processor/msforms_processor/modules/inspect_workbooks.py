from pathlib import Path
import openpyxl

root = Path(__file__).resolve().parent
for folder in ('master_sheet_import', 'ms_forms_data'):
    print(folder)
    for path in sorted((root / folder).glob('*.xlsx')):
        print(path.name)
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            print([ws.cell(1, c).value for c in range(1, ws.max_column + 1)])
            print('rows', ws.max_row)
            wb.close()
        except Exception as exc:
            print(type(exc).__name__, exc)
