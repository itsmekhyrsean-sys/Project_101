import os
import shutil


TEMPLATE_MAP = {
    "GL": "GL_TEMPLATE.xlsm",
    "SL": "SL_TEMPLATE.xlsm"
}


def generate_xlsm(
    processed_file,
    output_folder,
    file_type,
    original_filename
):
    """
    Prepare final XLSM output using a macro-enabled template.

    Actual data-copy logic will be added once the final
    GL/SL XLSM templates are available.
    """

    template_filename = TEMPLATE_MAP.get(file_type)

    if not template_filename:
        return {
            "success": False,
            "error": f"No XLSM template configured for file type: {file_type}"
        }

    template_path = os.path.join(
        "excel_templates",
        template_filename
    )

    if not os.path.exists(template_path):
        return {
            "success": False,
            "error": (
                f"XLSM template not found: {template_filename}"
            )
        }

    base_name = os.path.splitext(
        original_filename
    )[0]

    final_filename = (
        f"FINAL_{base_name}.xlsm"
    )

    final_path = os.path.join(
        output_folder,
        final_filename
    )

    # Temporary:
    # copy muna ang XLSM template.
    # Later, actual processed data ang ilalagay natin dito.
    shutil.copy2(
        template_path,
        final_path
    )

    return {
        "success": True,
        "filename": final_filename,
        "path": final_path
    }
