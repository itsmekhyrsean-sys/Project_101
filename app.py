from flask import Flask, render_template, request, send_from_directory
from werkzeug.utils import secure_filename

from processor import inspect_excel
from validator import validate_excel
from pipeline import process_excel

import os
import uuid


app = Flask(__name__)

app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "output"

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["OUTPUT_FOLDER"] = OUTPUT_FOLDER

ALLOWED_EXTENSIONS = {"xlsx", "xlsm"}

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


def allowed_file(filename):

    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower()
        in ALLOWED_EXTENSIONS
    )


@app.route("/")
def home():

    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload_file():

    if "file" not in request.files:
        return "Walang file na napili."

    file = request.files["file"]

    if file.filename == "":
        return "Walang file na napili."

    if not allowed_file(file.filename):
        return render_template(
            "upload_error.html",
            message="Invalid file type. Only .xlsx and .xlsm Excel files are allowed."
        )

    original_filename = secure_filename(file.filename)

    unique_name = (
        f"{uuid.uuid4().hex}_"
        f"{original_filename}"
    )

    filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        unique_name
    )

    file.save(filepath)

    validation = validate_excel(filepath)

    if not validation["valid"]:
        return render_template(
            "error.html",
            filename=original_filename,
            errors=validation["errors"]
        )

    processing_result = process_excel(
        filepath,
        app.config["OUTPUT_FOLDER"],
        original_filename
    )

    excel_info = inspect_excel(
        processing_result["output_path"],
        value_source_path=filepath
    )

    cleaned_locations = (
        processing_result["cleaning"]["cleaned_locations"]
    )

    error_locations = (
        processing_result["highlighting"]["highlighted_locations"]
    )

    quality_locations = (
        processing_result["quality"]["locations"]
    )

    # Delete temporary uploaded file
    if os.path.exists(filepath):
        os.remove(filepath)

    return render_template(
        "result.html",
        filename=original_filename,
        excel_info=excel_info,
        validation=validation,
        output_filename=processing_result["output_filename"],
        processing_result=processing_result,
        cleaned_locations=cleaned_locations,
        error_locations=error_locations,
        quality_locations=quality_locations
    )


@app.route("/download/<filename>")
def download_file(filename):
    return send_from_directory(
        app.config["OUTPUT_FOLDER"],
        filename,
        as_attachment=True
    )


@app.errorhandler(413)
def file_too_large(error):
    return render_template(
        "upload_error.html",
        message="The uploaded file is too large. Maximum allowed size is 20 MB."
    ), 413


if __name__ == "__main__":
    app.run(debug=True)
