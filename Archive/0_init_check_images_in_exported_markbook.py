from pathlib import Path

from openpyxl import load_workbook


workbook_path = Path("ExportedMarkbook_20250930.xlsx")

workbook = load_workbook(
    workbook_path,
    read_only=False,
    data_only=False
)

total = 0

for worksheet in workbook.worksheets:
    images = getattr(worksheet, "_images", [])

    print(
        f"{worksheet.title}: "
        f"{len(images)} image(s)"
    )

    for image in images:
        try:
            anchor_row = image.anchor._from.row + 1
            anchor_column = image.anchor._from.col + 1
            image_size = len(image._data())

            print(
                f"  Row {anchor_row}, "
                f"column {anchor_column}, "
                f"{image_size:,} bytes"
            )
        except Exception as error:
            print(f"  Image could not be read: {error}")

    total += len(images)

workbook.close()

print(f"\nTotal images found: {total}")