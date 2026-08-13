from openpyxl import load_workbook

from rules import (
    REQUIRED_FIELDS,
    DEBIT_CREDIT_FIELDS,
    HEADER_ALIASES
)


def normalize(value):
    if value is None:
        return ""

    return (
        str(value)
        .strip()
        .lower()
        .replace(" ", "")
        .replace("_", "")
        .replace("-", "")
        .replace(".", "")
        .replace("/", "")
    )


def build_alias_lookup():
    lookup = {}

    for standard_name, aliases in HEADER_ALIASES.items():

        for alias in aliases:
            lookup[normalize(alias)] = standard_name

    return lookup


ALIAS_LOOKUP = build_alias_lookup()


def find_header_row(sheet, max_rows=10):

    required_base_headers = {
        "accountcode",
        "accounttitle",
        "debit",
        "credit"
    }

    for row_number in range(
        1,
        min(sheet.max_row, max_rows) + 1
    ):

        found_headers = set()

        for cell in sheet[row_number]:

            normalized = normalize(cell.value)

            if normalized in ALIAS_LOOKUP:
                found_headers.add(
                    ALIAS_LOOKUP[normalized]
                )

        if required_base_headers.issubset(
            found_headers
        ):
            return row_number

    return None


def get_column_map(sheet, header_row):

    column_map = {}

    for cell in sheet[header_row]:

        normalized = normalize(cell.value)

        if normalized in ALIAS_LOOKUP:

            standard_name = (
                ALIAS_LOOKUP[normalized]
            )

            column_map[standard_name] = (
                cell.column
            )

    return column_map


def has_value(value):
    return (
        value is not None
        and str(value).strip() != ""
    )


def is_summary_row(account_code):
    if account_code is None:
        return False

    value = str(account_code).strip().upper()

    summary_labels = {
        "TOTAL",
        "SUBTOTAL",
        "NET LOSS",
        "NET INCOME",
        "NET PROFIT"
    }

    return value in summary_labels


def validate_required_fields(
    file_path,
    file_type
):

    errors = []
    warnings = []

    workbook = load_workbook(
        file_path,
        data_only=False
    )

    try:

        required_fields = REQUIRED_FIELDS.get(
            file_type,
            []
        )

        sheets_checked = 0
        rows_checked = 0

        for sheet in workbook.worksheets:

            header_row = find_header_row(sheet)

            # Ignore instruction / unrelated sheets
            if header_row is None:
                continue

            column_map = get_column_map(
                sheet,
                header_row
            )

            sheets_checked += 1

            # -----------------------------
            # CHECK REQUIRED COLUMNS
            # -----------------------------

            missing_columns = []

            for field in required_fields:

                if field not in column_map:
                    missing_columns.append(field)

            for field in DEBIT_CREDIT_FIELDS:

                if field not in column_map:
                    missing_columns.append(field)

            if missing_columns:

                for field in missing_columns:

                    errors.append({
                        "sheet": sheet.title,
                        "row": header_row,
                        "field": field,
                        "type": "MISSING_COLUMN",
                        "message":
                            f"Required column '{field}' is missing."
                    })

                # Hindi safe mag-row validation
                # kung kulang ang columns
                continue

            # -----------------------------
            # CHECK ROW VALUES
            # -----------------------------

            account_code_col = (
                column_map["accountcode"]
            )

            debit_col = (
                column_map["debit"]
            )

            credit_col = (
                column_map["credit"]
            )

            for row_number in range(
                header_row + 1,
                sheet.max_row + 1
            ):

                account_code = sheet.cell(
                    row=row_number,
                    column=account_code_col
                ).value

                # Ignore completely blank rows
                if not has_value(account_code):
                    continue

                # Ignore TOTAL / NET LOSS / summary rows
                if is_summary_row(account_code):
                    continue

                rows_checked += 1

                # -------------------------
                # Normal required fields
                # -------------------------

                for field in required_fields:

                    column_number = (
                        column_map[field]
                    )

                    value = sheet.cell(
                        row=row_number,
                        column=column_number
                    ).value

                    if not has_value(value):

                        cell = sheet.cell(
                            row=row_number,
                            column=column_number
                        )

                        errors.append({
                            "sheet": sheet.title,
                            "row": row_number,
                            "field": field,
                            "cell": cell.coordinate,
                            "cells": [cell.coordinate],
                            "type": "MISSING_VALUE",
                            "message":
                                f"{field} is required."
                        })

                # -------------------------
                # Debit / Credit validation
                # -------------------------

                debit_value = sheet.cell(
                    row=row_number,
                    column=debit_col
                ).value

                credit_value = sheet.cell(
                    row=row_number,
                    column=credit_col
                ).value

                if (
                    not has_value(debit_value)
                    and not has_value(credit_value)
                ):

                    debit_cell = sheet.cell(
                        row=row_number,
                        column=debit_col
                    )

                    credit_cell = sheet.cell(
                        row=row_number,
                        column=credit_col
                    )

                    errors.append({
                        "sheet": sheet.title,
                        "row": row_number,
                        "field": "debit/credit",
                        "cells": [
                            debit_cell.coordinate,
                            credit_cell.coordinate
                        ],
                        "type": "MISSING_VALUE",
                        "message":
                            "Either Debit or Credit is required."
                    })

        return {
            "valid": len(errors) == 0,
            "errors": errors,
            "warnings": warnings,
            "sheets_checked": sheets_checked,
            "rows_checked": rows_checked
        }

    finally:
        workbook.close()
