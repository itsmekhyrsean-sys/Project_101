from openpyxl import load_workbook

from rules import HEADER_ALIASES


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


def has_value(value):
    return (
        value is not None
        and str(value).strip() != ""
    )


def build_alias_lookup():
    lookup = {}

    for standard_field, aliases in HEADER_ALIASES.items():

        lookup[normalize(standard_field)] = standard_field

        for alias in aliases:
            lookup[normalize(alias)] = standard_field

    return lookup


ALIAS_LOOKUP = build_alias_lookup()


def detect_header(cell_value):
    normalized = normalize(cell_value)
    return ALIAS_LOOKUP.get(normalized)


def find_possible_header_rows(sheet, max_search_rows=30):
    """Find rows that look like GL/SL table headers."""

    candidates = []
    search_limit = min(sheet.max_row, max_search_rows)

    for row_number in range(1, search_limit + 1):

        recognized = {}

        for cell in sheet[row_number]:
            field = detect_header(cell.value)

            if field:
                recognized[field] = cell.column

        base_fields = {
            "accountcode",
            "accounttitle",
            "debit",
            "credit"
        }

        matched_base = base_fields.intersection(
            recognized.keys()
        )

        if len(matched_base) >= 3:
            candidates.append({
                "row": row_number,
                "columns": recognized,
                "matched_count": len(recognized)
            })

    return candidates


def calculate_content_metrics(sheet, header_row, columns):

    account_col = columns.get("accountcode")
    debit_col = columns.get("debit")
    credit_col = columns.get("credit")
    vce_code_col = columns.get("vcecode")
    vce_name_col = columns.get("vcename")

    total_rows = 0
    accounts = []
    account_title_rows = 0
    debit_credit_rows = 0
    vce_code_rows = 0
    vce_name_rows = 0
    vce_pair_rows = 0

    for row_number in range(
        header_row + 1,
        sheet.max_row + 1
    ):

        values = {}

        for field, column_number in columns.items():
            values[field] = sheet.cell(
                row=row_number,
                column=column_number
            ).value

        account_value = values.get("accountcode")
        debit_value = values.get("debit")
        credit_value = values.get("credit")
        vce_code = values.get("vcecode")
        vce_name = values.get("vcename")

        if not any([
            has_value(account_value),
            has_value(debit_value),
            has_value(credit_value),
            has_value(vce_code),
            has_value(vce_name)
        ]):
            continue

        total_rows += 1

        if has_value(account_value):
            accounts.append(str(account_value).strip())

        if has_value(values.get("accounttitle")):
            account_title_rows += 1

        if has_value(debit_value) or has_value(credit_value):
            debit_credit_rows += 1

        has_vce_code = has_value(vce_code)
        has_vce_name = has_value(vce_name)

        if has_vce_code:
            vce_code_rows += 1

        if has_vce_name:
            vce_name_rows += 1

        if has_vce_code and has_vce_name:
            vce_pair_rows += 1

    if total_rows == 0:
        return None

    unique_accounts = len(set(accounts))
    account_uniqueness_ratio = (
        unique_accounts / len(accounts)
        if accounts else 0
    )

    return {
        "total_rows": total_rows,
        "account_rows": len(accounts),
        "account_title_rows": account_title_rows,
        "unique_accounts": unique_accounts,
        "account_uniqueness_ratio": account_uniqueness_ratio,
        "vce_code_rows": vce_code_rows,
        "vce_name_rows": vce_name_rows,
        "vce_pair_rows": vce_pair_rows,
        "vce_coverage": vce_pair_rows / total_rows,
        "amount_coverage": debit_credit_rows / total_rows
    }


def score_layout(columns, metrics):
    """Score GL and SL independently using structure and content."""

    gl_score = 0
    sl_score = 0
    reasons = []

    if "accountcode" in columns:
        gl_score += 15
        sl_score += 15

    if "accounttitle" in columns:
        gl_score += 15
        sl_score += 15

    if "debit" in columns:
        gl_score += 10
        sl_score += 10

    if "credit" in columns:
        gl_score += 10
        sl_score += 10

    if "vcecode" in columns or "vcename" in columns:
        sl_score += 15

    uniqueness = metrics["account_uniqueness_ratio"]
    vce_coverage = metrics["vce_coverage"]
    amount_coverage = metrics["amount_coverage"]

    if amount_coverage >= 0.50:
        gl_score += 10
        sl_score += 10

    # Some valid GL exports leave Account Code blank while retaining
    # account titles and direct debit/credit balances. Do not treat the
    # absence of account codes as repeated-account SL evidence.
    if (
        metrics["account_rows"] == 0
        and metrics["account_title_rows"] > 0
        and amount_coverage >= 0.50
        and vce_coverage <= 0.05
    ):
        gl_score += 15
        reasons.append(
            "Account titles and direct amounts form a GL-style balance table."
        )

    if uniqueness >= 0.70:
        gl_score += 25
        reasons.append("Most account codes are unique.")
    elif uniqueness >= 0.40:
        gl_score += 10

    if (
        metrics["account_rows"] > 0
        and uniqueness <= 0.30
    ):
        sl_score += 20
        reasons.append("Account codes repeat across detail rows.")

    if vce_coverage >= 0.70:
        sl_score += 35
        reasons.append("VCE code/name are populated on most rows.")
    elif vce_coverage >= 0.40:
        sl_score += 20
    elif vce_coverage <= 0.05:
        gl_score += 20
        reasons.append("VCE details are mostly absent.")

    return {
        "gl_score": gl_score,
        "sl_score": sl_score,
        "reasons": reasons
    }


def analyze_sheet(sheet):

    analyses = []

    for candidate in find_possible_header_rows(sheet):

        metrics = calculate_content_metrics(
            sheet,
            candidate["row"],
            candidate["columns"]
        )

        if metrics is None:
            continue

        scoring = score_layout(
            candidate["columns"],
            metrics
        )

        analyses.append({
            "sheet_name": sheet.title,
            "header_row": candidate["row"],
            "columns": candidate["columns"],
            "metrics": metrics,
            "gl_score": scoring["gl_score"],
            "sl_score": scoring["sl_score"],
            "reasons": scoring["reasons"]
        })

    if not analyses:
        return None

    return max(
        analyses,
        key=lambda item: max(
            item["gl_score"],
            item["sl_score"]
        )
    )


def calculate_confidence(winning_score, losing_score):

    if winning_score <= 0:
        return 0

    difference = winning_score - losing_score
    confidence = 60 + difference

    return max(0, min(99, confidence))


def detect_file_type(file_path):

    workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=False
    )

    sheet_results = []

    try:
        for sheet in workbook.worksheets:

            analysis = analyze_sheet(sheet)

            if analysis:
                sheet_results.append(analysis)

    finally:
        workbook.close()

    if not sheet_results:
        return {
            "file_type": "UNKNOWN",
            "confidence": 0,
            "reason": "No recognizable GL/SL data table was found.",
            "best_sheet": None,
            "sheets": []
        }

    best_result = max(
        sheet_results,
        key=lambda item: max(
            item["gl_score"],
            item["sl_score"]
        )
    )

    gl_score = best_result["gl_score"]
    sl_score = best_result["sl_score"]
    highest_score = max(gl_score, sl_score)
    score_difference = abs(gl_score - sl_score)

    core_fields = {
        "accountcode",
        "accounttitle",
        "debit",
        "credit"
    }

    insufficient_structure = not core_fields.issubset(
        best_result["columns"]
    )

    insufficient_rows = (
        best_result["metrics"]["total_rows"] < 2
    )

    if (
        insufficient_structure
        or insufficient_rows
        or highest_score < 55
        or score_difference < 15
    ):
        if insufficient_structure:
            reason = (
                "The workbook does not contain all required core "
                "accounting fields for safe classification."
            )
        elif insufficient_rows:
            reason = (
                "The workbook contains too little populated data for "
                "safe GL/SL classification."
            )
        else:
            reason = (
                "The workbook structure is recognizable, but there is "
                "not enough evidence to safely classify it as GL or SL."
            )

        return {
            "file_type": "UNKNOWN",
            "confidence": 0,
            "reason": reason,
            "best_sheet": best_result["sheet_name"],
            "scores": {"GL": gl_score, "SL": sl_score},
            "sheets": sheet_results
        }

    if gl_score > sl_score:
        file_type = "GL"
        confidence = calculate_confidence(gl_score, sl_score)
    else:
        file_type = "SL"
        confidence = calculate_confidence(sl_score, gl_score)

    return {
        "file_type": file_type,
        "confidence": confidence,
        "reason": (
            "Classification is based on recognized headers and actual "
            "workbook data patterns."
        ),
        "best_sheet": best_result["sheet_name"],
        "scores": {"GL": gl_score, "SL": sl_score},
        "sheets": sheet_results
    }
