from openpyxl import load_workbook
from detector import detect_header


SUMMARY_LABELS = {
    "TOTAL",
    "SUBTOTAL",
    "NET LOSS",
    "NET INCOME",
    "NET PROFIT"
}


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


def has_value(value):
    return (
        value is not None
        and str(value).strip() != ""
    )


def is_formula(value):
    return (
        isinstance(value, str)
        and value.startswith("=")
    )


def is_summary_row(value):
    if value is None:
        return False

    return (
        str(value)
        .strip()
        .upper()
        in SUMMARY_LABELS
    )


def to_number(value):
    """Convert valid numeric values safely."""

    if value is None:
        return None

    if isinstance(value, (int, float)):
        return float(value)

    if isinstance(value, str):

        value = value.strip()

        if value == "":
            return None

        try:
            return float(
                value.replace(",", "")
            )

        except ValueError:
            return None

    return None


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


def analyze_candidate_sheet(sheet):
    """
    Determine whether a worksheet looks like
    the primary/direct GL data source.

    Raw/direct amounts are preferred over
    sheets whose Debit/Credit values are
    mostly formulas.
    """

    header_row = find_header_row(sheet)

    if header_row is None:
        return None

    columns = get_column_map(
        sheet,
        header_row
    )

    account_code_col = columns.get(
        "accountcode"
    )

    debit_col = columns.get("debit")
    credit_col = columns.get("credit")

    if not all([
        account_code_col,
        debit_col,
        credit_col
    ]):
        return None

    data_rows = 0
    amount_cells = 0
    formula_amount_cells = 0
    direct_amount_cells = 0

    for row_number in range(
        header_row + 1,
        sheet.max_row + 1
    ):

        account_code = sheet.cell(
            row=row_number,
            column=account_code_col
        ).value

        if is_summary_row(account_code):
            continue

        debit = sheet.cell(
            row=row_number,
            column=debit_col
        ).value

        credit = sheet.cell(
            row=row_number,
            column=credit_col
        ).value

        if (
            not has_value(account_code)
            and not has_value(debit)
            and not has_value(credit)
        ):
            continue

        data_rows += 1

        for value in [debit, credit]:

            if not has_value(value):
                continue

            amount_cells += 1

            if is_formula(value):
                formula_amount_cells += 1

            else:
                direct_amount_cells += 1

    if data_rows == 0:
        return None

    if amount_cells > 0:
        direct_ratio = (
            direct_amount_cells
            / amount_cells
        )
    else:
        direct_ratio = 0

    return {
        "sheet_name": sheet.title,
        "header_row": header_row,
        "columns": columns,
        "data_rows": data_rows,
        "direct_amount_cells": direct_amount_cells,
        "formula_amount_cells": formula_amount_cells,
        "direct_ratio": direct_ratio
    }


def find_primary_gl_sheet(workbook):
    """Select primary GL sheet using its contents, not the worksheet name."""

    candidates = []

    for sheet in workbook.worksheets:

        analysis = analyze_candidate_sheet(
            sheet
        )

        if analysis:
            candidates.append(analysis)

    if not candidates:
        return None

    candidates.sort(
        key=lambda item: (
            item["direct_ratio"],
            item["data_rows"]
        ),
        reverse=True
    )

    return candidates[0]


def get_effective_value(formula_sheet, value_sheet, row, column):
    """Raw value if numeric. Cached Excel result if formula."""

    formula_value = formula_sheet.cell(
        row=row,
        column=column
    ).value

    if is_formula(formula_value):

        cached_value = value_sheet.cell(
            row=row,
            column=column
        ).value

        return cached_value

    return formula_value


def validate_gl_balance(file_path, tolerance=0.01):

    formula_workbook = load_workbook(
        file_path,
        data_only=False
    )

    value_workbook = load_workbook(
        file_path,
        data_only=True
    )

    try:

        primary = find_primary_gl_sheet(
            formula_workbook
        )

        if primary is None:

            return {
                "valid": False,
                "balanced": False,
                "message": "Unable to identify the primary GL data sheet.",
                "sheet": None,
                "debit_total": 0,
                "credit_total": 0,
                "difference": 0,
                "raw_difference": 0,
                "rows_checked": 0
            }

        sheet_name = primary["sheet_name"]
        formula_sheet = formula_workbook[sheet_name]
        value_sheet = value_workbook[sheet_name]
        columns = primary["columns"]
        account_code_col = columns["accountcode"]
        debit_col = columns["debit"]
        credit_col = columns["credit"]

        debit_total = 0.0
        credit_total = 0.0
        rows_checked = 0

        for row_number in range(
            primary["header_row"] + 1,
            formula_sheet.max_row + 1
        ):

            account_code = formula_sheet.cell(
                row=row_number,
                column=account_code_col
            ).value

            if is_summary_row(account_code):
                continue

            debit_value = get_effective_value(
                formula_sheet, value_sheet, row_number, debit_col
            )
            credit_value = get_effective_value(
                formula_sheet, value_sheet, row_number, credit_col
            )

            if (
                not has_value(account_code)
                and not has_value(debit_value)
                and not has_value(credit_value)
            ):
                continue

            rows_checked += 1
            debit_number = to_number(debit_value)
            credit_number = to_number(credit_value)

            if debit_number is not None:
                debit_total += debit_number

            if credit_number is not None:
                credit_total += credit_number

        raw_difference = debit_total - credit_total
        balanced = abs(raw_difference) <= tolerance
        display_difference = 0.0 if balanced else raw_difference

        if balanced:
            message = "GL Debit and Credit totals are balanced."
        else:
            message = "GL Debit and Credit totals are not balanced."

        return {
            "valid": balanced,
            "balanced": balanced,
            "message": message,
            "sheet": sheet_name,
            "debit_total": debit_total,
            "credit_total": credit_total,
            "difference": display_difference,
            "raw_difference": raw_difference,
            "rows_checked": rows_checked,
            "tolerance": tolerance
        }

    finally:
        formula_workbook.close()
        value_workbook.close()
