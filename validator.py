
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from zipfile import BadZipFile


def validate_excel(file_path):
    errors = []
    warnings = []

    try:
        workbook = load_workbook(
            file_path,
            read_only=True,
            data_only=False
        )

        if len(workbook.sheetnames) == 0:
            errors.append(
                "The Excel file does not contain any worksheet."
            )

        if len(workbook.sheetnames) == 1:
            warnings.append(
                "The workbook contains only one worksheet."
            )

        workbook.close()

    except InvalidFileException:
        errors.append(
            "The uploaded file is not a valid Excel workbook."
        )

    except BadZipFile:
        errors.append(
            "The Excel file appears to be corrupted."
        )

    except PermissionError:
        errors.append(
            "The system cannot access the uploaded file."
        )

    except Exception as error:
        errors.append(
            f"Unexpected Excel error: {str(error)}"
        )

    return {
        "valid": len(errors) == 0,
        "errors": errors,
        "warnings": warnings
    }
