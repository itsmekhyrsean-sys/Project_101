import re
from openpyxl import load_workbook
from detector import detect_header


TEXT_FIELDS_TO_CHECK = {
    "accounttitle",
    "vcename"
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


def find_header_row(sheet, max_rows=10):
    for row_number in range(
        1,
        min(sheet.max_row, max_rows) + 1
    ):
        headers = {
            detect_header(cell.value)
            for cell in sheet[row_number]
            if cell.value is not None
        }

        if "accountcode" in headers and "accounttitle" in headers:
            return row_number

    return None


def get_column_map(sheet, header_row):
    result = {}

    for cell in sheet[header_row]:
        header = detect_header(cell.value)

        if header:
            result[header] = cell.column

    return result


def check_text_typo(value):
    if not isinstance(value, str):
        return None

    text = value.strip()

    # Extra quotation mark at beginning/end
    if text.endswith('"') and text.count('"') % 2 != 0:
        return {
            "reason": "Unexpected quotation mark at the end.",
            "suggested": text[:-1].rstrip()
        }

    if text.startswith('"') and text.count('"') % 2 != 0:
        return {
            "reason": "Unexpected quotation mark at the beginning.",
            "suggested": text[1:].lstrip()
        }

    # Repeated spaces inside text
    if re.search(r" {2,}", text):
        return {
            "reason": "Multiple consecutive spaces detected.",
            "suggested": re.sub(r" {2,}", " ", text)
        }

    # Repeated punctuation
    if re.search(r"[.,;:!?]{2,}", text):
        return {
            "reason": "Repeated punctuation detected.",
            "suggested": re.sub(
                r"([.,;:!?])\1+",
                r"\1",
                text
            )
        }

    return None


def validate_text_quality(file_path):
    workbook = load_workbook(
        file_path,
        data_only=False
    )

    issues = []

    try:
        for sheet in workbook.worksheets:

            header_row = find_header_row(sheet)

            if header_row is None:
                continue

            columns = get_column_map(
                sheet,
                header_row
            )

            for field in TEXT_FIELDS_TO_CHECK:

                column_number = columns.get(field)

                if not column_number:
                    continue

                for row_number in range(
                    header_row + 1,
                    sheet.max_row + 1
                ):

                    cell = sheet.cell(
                        row=row_number,
                        column=column_number
                    )

                    issue = check_text_typo(
                        cell.value
                    )

                    if issue:

                        issues.append({
                            "sheet": sheet.title,
                            "row": row_number,
                            "cell": cell.coordinate,
                            "field": field,
                            "value": cell.value,
                            "reason": issue["reason"],
                            "suggested": issue["suggested"]
                        })

    finally:
        workbook.close()

    return {
        "issues": issues,
        "issue_count": len(issues),
        "locations": [
            f"{item['sheet']}!{item['cell']}"
            for item in issues
        ]
    }
