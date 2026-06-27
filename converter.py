"""Core Word (.docx) -> Moodle XML conversion logic.

This module is web-friendly: it works entirely in memory (accepting a file-like
object or bytes), returns the generated XML as a string, and raises
``ConversionError`` instead of calling ``sys.exit`` so the web layer can show
friendly messages.
"""

import base64
import io
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml.ns import qn


class ConversionError(Exception):
    """Raised when a document cannot be converted into Moodle XML."""


def extract_cell_data(cell, table_idx, row_idx):
    """Extract raw text and any embedded images from a single table cell."""
    text = cell.text.strip()
    images = []

    img_counter = 1
    # Traverse the cell's underlying XML to find image references ('blip')
    for element in cell._element.iter():
        if element.tag.endswith("blip"):
            r_id = element.get(qn("r:embed"))
            if r_id and r_id in cell.part.related_parts:
                image_part = cell.part.related_parts[r_id]
                image_bytes = image_part.blob

                ext = image_part.partname.split(".")[-1]
                filename = f"img_q{table_idx}_r{row_idx}_{img_counter}.{ext}"
                img_counter += 1

                base64_data = base64.b64encode(image_bytes).decode("utf-8")

                images.append({"filename": filename, "base64": base64_data})

    return text, images


def parse_docx(file_source):
    """Parse the Word document, treating each individual table as one question.

    ``file_source`` may be a path, a file-like object, or raw bytes.
    """
    if isinstance(file_source, (bytes, bytearray)):
        file_source = io.BytesIO(file_source)

    try:
        doc = Document(file_source)
    except Exception as exc:  # noqa: BLE001 - surface a friendly error
        raise ConversionError(
            "Could not read the file. Make sure it is a valid .docx Word document."
        ) from exc

    if not doc.tables:
        raise ConversionError("No tables found in the Word document.")

    questions = []
    warnings = []

    # Each table in the document represents exactly ONE question block.
    # Layout: row 0 = Type, row 1 = Question Text, the middle rows are the
    # choices (A, B, C, D, E, ...), and the LAST row is the Correct Answer.
    for t_idx, table in enumerate(doc.tables, start=1):
        if len(table.rows) < 4:
            warnings.append(
                f"Skipped table #{t_idx}: it needs at least 4 rows "
                "(Type, Question Text, one choice, Correct Answer)."
            )
            continue

        last_row = len(table.rows) - 1

        # Column 0 = Label, Column 1 = the actual content
        q_type, _ = extract_cell_data(table.rows[0].cells[1], t_idx, 0)
        q_text, text_images = extract_cell_data(table.rows[1].cells[1], t_idx, 1)

        # Choices are every row between the question text and the final
        # "Correct Answer" row, so any number of options is supported.
        choices = []
        for r_idx in range(2, last_row):
            c_text, c_images = extract_cell_data(table.rows[r_idx].cells[1], t_idx, r_idx)
            # Ignore fully empty choice rows.
            if not c_text and not c_images:
                continue
            choices.append({"text": c_text, "images": c_images})

        # Correct answer is always the last row.
        correct_raw, _ = extract_cell_data(table.rows[last_row].cells[1], t_idx, last_row)

        correct_map = {
            "A": 0, "B": 1, "C": 2, "D": 3, "E": 4, "F": 5,
            "1": 0, "2": 1, "3": 2, "4": 3, "5": 4, "6": 5,
        }
        correct_idx = correct_map.get(correct_raw.upper().strip(), 0)

        questions.append(
            {
                "id": t_idx,
                "type": q_type if q_type else "multichoice",
                "text": q_text,
                "q_images": text_images,
                "choices": choices,
                "correct_idx": correct_idx,
            }
        )

    if not questions:
        raise ConversionError(
            "No valid questions found. Each question must be a table with at least 7 rows."
        )

    return questions, warnings


def format_html_text(text):
    """Convert plain cell text into HTML, preserving line breaks.

    python-docx joins paragraphs (and soft line breaks) with ``\n``. Inside the
    HTML question/answer body those newlines would collapse into a single space,
    so we turn them into explicit ``<br />`` tags to mirror the Word layout.
    """
    # Normalise Windows / Mac newlines, then turn each break into <br />
    normalised = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalised.split("\n")
    return "<br />".join(line.strip() for line in lines)


def build_moodle_xml(questions):
    """Generate a Moodle-compliant XML string from the extracted question data."""
    out = io.StringIO()
    out.write('<?xml version="1.0" encoding="UTF-8"?>\n')
    out.write("<quiz>\n")

    for q in questions:
        q_type = escape(q["type"], {'"': "&quot;"})
        out.write(f'  <question type="{q_type}">\n')
        out.write(f'    <name><text>Question {q["id"]}</text></name>\n')

        # 1. Question text block
        out.write('    <questiontext format="html">\n')
        out.write("      <text><![CDATA[")
        if q["text"]:
            out.write(f'<p>{format_html_text(q["text"])}</p>')
        for img in q["q_images"]:
            out.write(
                f'<p><img src="@@PLUGINFILE@@/{img["filename"]}" alt="question image" /></p>'
            )
        out.write("]]></text>\n")

        # Question images must live INSIDE the <questiontext> block
        for img in q["q_images"]:
            out.write(
                f'      <file name="{img["filename"]}" path="/" encoding="base64">{img["base64"]}</file>\n'
            )
        out.write("    </questiontext>\n")

        # Default configurations Moodle expects
        out.write("    <defaultgrade>1.0000000</defaultgrade>\n")
        out.write("    <single>true</single>\n")
        out.write("    <shuffleanswers>true</shuffleanswers>\n")
        out.write("    <answernumbering>abc</answernumbering>\n")

        # 2. Choices
        for idx, choice in enumerate(q["choices"]):
            fraction = "100" if idx == q["correct_idx"] else "0"
            out.write(f'    <answer fraction="{fraction}" format="html">\n')
            out.write("      <text><![CDATA[")
            if choice["text"]:
                out.write(f'<p>{format_html_text(choice["text"])}</p>')
            for img in choice["images"]:
                out.write(
                    f'<p><img src="@@PLUGINFILE@@/{img["filename"]}" alt="choice image" /></p>'
                )
            out.write("]]></text>\n")

            # Choice images must live INSIDE their respective <answer> block
            for img in choice["images"]:
                out.write(
                    f'      <file name="{img["filename"]}" path="/" encoding="base64">{img["base64"]}</file>\n'
                )
            out.write("    </answer>\n")

        out.write("  </question>\n")

    out.write("</quiz>\n")
    return out.getvalue()


def convert(file_source):
    """High-level helper: docx bytes/file -> (xml_string, warnings list)."""
    questions, warnings = parse_docx(file_source)
    xml = build_moodle_xml(questions)
    return xml, warnings
