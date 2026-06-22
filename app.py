"""Flask web app: upload a Word (.docx) file and download Moodle XML.

Stateless by design: the uploaded file is processed in memory and never
written to disk, and the generated XML is streamed straight back to the user.
"""

import io
import os

from flask import Flask, render_template, request, send_file, flash, redirect, url_for

from converter import convert, ConversionError

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-change-me")

# Limit uploads to 25 MB to protect the server.
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

ALLOWED_EXTENSIONS = {".docx"}


def _allowed(filename):
    return os.path.splitext(filename)[1].lower() in ALLOWED_EXTENSIONS


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/convert", methods=["POST"])
def convert_route():
    file = request.files.get("file")

    if file is None or file.filename == "":
        flash("Please choose a Word (.docx) file first.", "error")
        return redirect(url_for("index"))

    if not _allowed(file.filename):
        flash("Only .docx files are supported. Please upload a Word document.", "error")
        return redirect(url_for("index"))

    try:
        xml_string, warnings = convert(file.read())
    except ConversionError as exc:
        flash(str(exc), "error")
        return redirect(url_for("index"))
    except Exception:  # noqa: BLE001 - never leak internals to the user
        flash("Something went wrong while converting the file. Please try again.", "error")
        return redirect(url_for("index"))

    # Build a download name based on the original file name.
    base = os.path.splitext(os.path.basename(file.filename))[0]
    download_name = f"{base}.xml"

    buffer = io.BytesIO(xml_string.encode("utf-8"))
    buffer.seek(0)

    response = send_file(
        buffer,
        mimetype="application/xml",
        as_attachment=True,
        download_name=download_name,
    )
    if warnings:
        # Surface non-fatal warnings via a response header (optional to read).
        response.headers["X-Conversion-Warnings"] = " | ".join(warnings)
    return response


@app.errorhandler(413)
def too_large(_error):
    flash("That file is too large. Maximum allowed size is 25 MB.", "error")
    return redirect(url_for("index"))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
