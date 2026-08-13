from openpyxl import load_workbook
from detector import detect_header


def format_amount(value):
    if value is None:
        return ""

    if isinstance(value, (int, float)):

        # Remove floating-point residue near zero
        if abs(value) < 0.005:
            value = 0

        return f"{value:,.2f}"

    if isinstance(value, str):
        try:
            number = float(
                value.replace(",", "").strip()
            )

            if abs(number) < 0.005:
                number = 0

            return f"{number:,.2f}"

        except ValueError:
            return value

    return value


def is_summary_row(value):
    if value is None:
        return False

    text = str(value).strip().upper()

    return text in {
        "TOTAL",
        "SUBTOTAL",
        "NET LOSS",
        "NET INCOME",
        "NET PROFIT"
    }


def get_last_used_column(sheet):
    last_column = 0

    for row in sheet.iter_rows():

        for cell in row:

            if (
                cell.value is not None
                and str(cell.value).strip() != ""
            ):
                last_column = max(
                    last_column,
                    cell.column
                )

    return last_column


def inspect_excel(file_path, value_source_path=None):

    # Workbook containing formulas / processed values
    workbook = load_workbook(
        file_path,
        data_only=False
    )

    # Para sa formula results.
    # Ideally original uploaded workbook ang source nito.
    value_path = value_source_path or file_path

    value_workbook = load_workbook(
        value_path,
        data_only=True
    )

    result = {
        "sheet_names": workbook.sheetnames,
        "sheets": []
    }

    try:

        for sheet_name in workbook.sheetnames:

            sheet = workbook[sheet_name]

            value_sheet = (
                value_workbook[sheet_name]
                if sheet_name in value_workbook.sheetnames
                else None
            )

            amount_columns = set()

            last_used_column = get_last_used_column(sheet)

            for header_cell in sheet[1]:

                header = detect_header(header_cell.value)

                if header in ["debit", "credit"]:
                    amount_columns.add(
                        header_cell.column
                    )

            preview_rows = []

            rows = (
                sheet.iter_rows(
                    min_col=1,
                    max_col=last_used_column
                )
                if last_used_column > 0
                else []
            )

            for row in rows:

                # Skip completely blank rows
                row_has_data = any(
                    cell.value is not None
                    and str(cell.value).strip() != ""
                    for cell in row
                )

                if not row_has_data:
                    continue

                preview_row = []

                first_cell_value = row[0].value

                summary_row = is_summary_row(
                    first_cell_value
                )

                for cell in row:

                    display_value = cell.value

                    # Kung formula ang cell,
                    # gamitin ang cached/calculated Excel value.
                    if (
                        isinstance(cell.value, str)
                        and cell.value.startswith("=")
                        and value_sheet is not None
                    ):

                        calculated_value = (
                            value_sheet[cell.coordinate].value
                        )

                        if calculated_value is not None:
                            display_value = calculated_value

                    is_amount = (
                        cell.column in amount_columns
                        and cell.row != 1
                    )

                    if is_amount:
                        display_value = format_amount(
                            display_value
                        )

                    elif summary_row and isinstance(
                        display_value,
                        (int, float)
                    ):
                        display_value = format_amount(
                            display_value
                        )

                    preview_row.append({
                        "value": display_value,
                        "coordinate": cell.coordinate,
                        "is_amount": is_amount,
                        "is_summary": summary_row,
                        "formula": (
                            cell.value
                            if isinstance(cell.value, str)
                            and cell.value.startswith("=")
                            else None
                        )
                    })

                preview_rows.append(
                    preview_row
                )

            result["sheets"].append({
                "name": sheet_name,
                "rows": len(preview_rows),
                "columns": last_used_column,
                "preview": preview_rows
            })

    finally:

        workbook.close()
        value_workbook.close()

    return result
