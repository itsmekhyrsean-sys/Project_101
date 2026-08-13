import os
import shutil

from detector import detect_file_type
from field_validator import validate_required_fields
from cleaner import clean_excel
from highlighter import highlight_validation_errors
from xlsm_generator import generate_xlsm
from quality_validator import validate_text_quality
from business_validator import validate_gl_balance


def process_excel(
    input_path,
    output_folder,
    original_filename
):

    errors = []
    warnings = []

    # --------------------------------
    # STEP 1: Detect GL / SL
    # --------------------------------

    detection = detect_file_type(
        input_path
    )

    file_type = detection["file_type"]

    # --------------------------------
    # STEP 2: Create working output
    # --------------------------------

    output_filename = (
        f"processed_{original_filename}"
    )

    output_path = os.path.join(
        output_folder,
        output_filename
    )

    shutil.copy2(
        input_path,
        output_path
    )

    # --------------------------------
    # STEP 3: Automatic cleaning
    # --------------------------------

    cleaning_result = clean_excel(
        output_path,
        output_path
    )

    quality_result = validate_text_quality(
        output_path
    )

    # --------------------------------
    # STEP 4: Required field validation
    # Validate cleaned file
    # --------------------------------

    if file_type in ["GL", "SL"]:

        field_validation = (
            validate_required_fields(
                output_path,
                file_type
            )
        )

        errors.extend(
            field_validation["errors"]
        )

        warnings.extend(
            field_validation["warnings"]
        )

    else:

        field_validation = None

        errors.append({
            "type": "UNKNOWN_FILE_TYPE",
            "message":
                "Unable to determine whether the file is GL or SL."
        })

    # --------------------------------
    # STEP 5: GL business validation
    # --------------------------------

    business_validation = None

    if file_type == "GL":

        business_validation = validate_gl_balance(
            output_path
        )

        if not business_validation["valid"]:

            errors.append({
                "type": "GL_NOT_BALANCED",
                "message": business_validation["message"]
            })

    elif file_type == "SL":
        business_validation = None

    # --------------------------------
    # STEP 6: Highlight validation errors
    # --------------------------------

    highlighting_result = (
        highlight_validation_errors(
            output_path,
            errors
        )
    )

    # --------------------------------
    # STEP 6: Generate final XLSM
    # --------------------------------

    xlsm_result = None

    if len(errors) == 0:

        xlsm_result = generate_xlsm(
            processed_file=output_path,
            output_folder=output_folder,
            file_type=file_type,
            original_filename=original_filename
        )

    return {
        "success": len(errors) == 0,

        "output_filename":
            output_filename,

        "output_path":
            output_path,

        "file_type":
            file_type,

        "detection_confidence":
            detection["confidence"],

        "detection_reason":
            detection.get("reason"),

        "detection_scores":
            detection.get("scores", {}),

        "detection_sheet":
            detection.get("best_sheet"),

        "detection_details":
            detection["sheets"],

        "field_validation":
            field_validation,

        "business_validation":
            business_validation,

        "cleaning":
            cleaning_result,

        "quality":
            quality_result,

        "highlighting":
            highlighting_result,

        "xlsm":
            xlsm_result,

        "errors":
            errors,

        "warnings":
            warnings
    }
