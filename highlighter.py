import os

from openpyxl import load_workbook
from openpyxl.styles import PatternFill


ERROR_FILL = PatternFill(
    fill_type="solid",
    fgColor="FFC7CE"
)


def highlight_validation_errors(
    file_path,
    errors
):

    extension = os.path.splitext(
        file_path
    )[1].lower()

    keep_vba = extension == ".xlsm"

    workbook = load_workbook(
        file_path,
        data_only=False,
        keep_vba=keep_vba
    )

    highlighted_cells = []

    try:

        for error in errors:

            sheet_name = error.get("sheet")
            cells = error.get("cells", [])

            if not sheet_name:
                continue

            if sheet_name not in workbook.sheetnames:
                continue

            sheet = workbook[sheet_name]

            for coordinate in cells:

                cell = sheet[coordinate]

                cell.fill = ERROR_FILL

                highlighted_cells.append(
                    f"{sheet_name}!{coordinate}"
                )

        workbook.save(file_path)

    finally:
        workbook.close()

    return {
        "highlighted_count":
            len(highlighted_cells),

        "highlighted_locations":
            highlighted_cells
    }
