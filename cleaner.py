import os
from openpyxl import load_workbook
from detector import detect_header


def normalize_header(value):
    if value is None:
        return ""

    return (
        str(value)
        .strip()
        .lower()
        .replace(" ", "")
        .replace("_", "")
        .replace("-", "")
    )


def is_formula(value):
    return (
        isinstance(value, str)
        and value.startswith("=")
    )


def clean_numeric_value(value):
    """
    Examples:
        "1,250.50" -> 1250.50
        "10,000"   -> 10000

    Formulas and existing numeric values are preserved.
    """

    if value is None:
        return value

    if isinstance(value, (int, float)):
        return value

    if is_formula(value):
        return value

    if not isinstance(value, str):
        return value

    cleaned = value.strip()

    if cleaned == "":
        return None

    candidate = cleaned.replace(",", "")

    try:
        number = float(candidate)

        if number.is_integer():
            return int(number)

        return number

    except ValueError:
        return cleaned


def find_header_row(sheet, max_rows=10):

    expected = {
        "accountcode",
        "accounttitle",
        "debit",
        "credit"
    }

    for row_number in range(
        1,
        min(sheet.max_row, max_rows) + 1
    ):

        headers = set()

        for cell in sheet[row_number]:
            header = detect_header(cell.value)

            if header:
                headers.add(header)

        if expected.issubset(headers):
            return row_number

    return None


def get_column_map(sheet, header_row):

    column_map = {}

    for cell in sheet[header_row]:

        header = detect_header(cell.value)

        if header:
            column_map[header] = cell.column

    return column_map


def clean_excel(input_path, output_path):

    extension = os.path.splitext(
        input_path
    )[1].lower()

    keep_vba = extension == ".xlsm"

    workbook = load_workbook(
        input_path,
        data_only=False,
        keep_vba=keep_vba
    )

    cleaned_locations = set()
    cleaning_details = []

    text_trimmed = 0
    numbers_converted = 0
    removed_values = 0

    try:

        for sheet in workbook.worksheets:

            header_row = find_header_row(sheet)

            # Ignore unrelated/instruction sheets
            if header_row is None:
                continue

            column_map = get_column_map(
                sheet,
                header_row
            )

            debit_col = column_map.get("debit")
            credit_col = column_map.get("credit")

            for row_number in range(
                header_row + 1,
                sheet.max_row + 1
            ):

                # ==========================
                # STEP 1: TRIM TEXT SPACES
                # ==========================

                for cell in sheet[row_number]:

                    value = cell.value

                    if not isinstance(value, str):
                        continue

                    # Never modify formulas
                    if is_formula(value):
                        continue

                    trimmed = value.strip()

                    if trimmed != value:

                        old_value = value
                        new_value = trimmed

                        cell.value = new_value

                        text_trimmed += 1

                        location = (
                            f"{sheet.title}!"
                            f"{cell.coordinate}"
                        )

                        cleaned_locations.add(
                            location
                        )

                        cleaning_details.append({
                            "sheet": sheet.title,
                            "cell": cell.coordinate,
                            "action": "Trimmed spaces",
                            "before": old_value,
                            "after": new_value
                        })

                # ==========================
                # STEP 2: DEBIT / CREDIT
                # ==========================

                for column_number in [
                    debit_col,
                    credit_col
                ]:

                    if column_number is None:
                        continue

                    cell = sheet.cell(
                        row=row_number,
                        column=column_number
                    )

                    original_value = cell.value

                    cleaned_value = (
                        clean_numeric_value(
                            original_value
                        )
                    )

                    if (
                        cleaned_value != original_value
                        or
                        type(cleaned_value)
                        is not type(original_value)
                    ):

                        old_value = original_value
                        new_value = cleaned_value

                        cell.value = new_value

                        numbers_converted += 1

                        location = (
                            f"{sheet.title}!"
                            f"{cell.coordinate}"
                        )

                        cleaned_locations.add(
                            location
                        )

                        cleaning_details.append({
                            "sheet": sheet.title,
                            "cell": cell.coordinate,
                            "action": "Converted to number",
                            "before": old_value,
                            "after": new_value
                        })

        workbook.save(output_path)

    finally:
        workbook.close()

    return {
        "success": True,

        "cleaned_cells":
            len(cleaned_locations),

        "text_trimmed":
            text_trimmed,

        "numbers_converted":
            numbers_converted,

        "removed_values":
            removed_values,

        "cleaned_locations":
            list(cleaned_locations),

        "details":
            cleaning_details
    }
