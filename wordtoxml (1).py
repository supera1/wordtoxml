import os
import sys
import base64
from docx import Document
from docx.oxml.ns import qn

def extract_cell_data(cell, table_idx, row_idx):
    """Extracts raw text and any embedded images from a single table cell."""
    text = cell.text.strip()
    images = []
    
    img_counter = 1
    # Traverse the cell's underlying XML to find image references ('blip')
    for element in cell._element.iter():
        if element.tag.endswith('blip'):
            rId = element.get(qn('r:embed'))
            if rId and rId in cell.part.related_parts:
                image_part = cell.part.related_parts[rId]
                image_bytes = image_part.blob
                
                # Determine the extension (e.g., png, jpeg)
                ext = image_part.partname.split('.')[-1]
                # Create a unique filename based on the question (table) number and row
                filename = f"img_q{table_idx}_r{row_idx}_{img_counter}.{ext}"
                img_counter += 1
                
                # Convert image binary to Base64 text string
                base64_data = base64.b64encode(image_bytes).decode('utf-8')
                
                images.append({
                    "filename": filename,
                    "base64": base64_data
                })
                
    return text, images

def parse_docx(file_path):
    """Parses the Word document by treating each individual table as one question."""
    doc = Document(file_path)
    if not doc.tables:
        print("Error: No tables found in the Word document.")
        sys.exit(1)
        
    questions = []
    
    # Each table in the document represents exactly ONE question block.
    # Layout: row 0 = Type, row 1 = Question Text, the middle rows are the
    # choices (A, B, C, D, E, ...), and the LAST row is the Correct Answer.
    for t_idx, table in enumerate(doc.tables, start=1):
        if len(table.rows) < 4:
            print(f"Warning: Skipping table #{t_idx} because it has fewer than 4 rows.")
            continue

        last_row = len(table.rows) - 1

        # Column 0 = Label ("Type", "Question Text"), Column 1 = The actual content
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
            choices.append({
                "text": c_text,
                "images": c_images
            })
            
        # Correct answer is always the last row
        correct_raw, _ = extract_cell_data(table.rows[last_row].cells[1], t_idx, last_row)
        
        # Mapping to convert A-F or 1-6 into a 0-indexed integer
        correct_map = {
            'A': 0, 'B': 1, 'C': 2, 'D': 3, 'E': 4, 'F': 5,
            '1': 0, '2': 1, '3': 2, '4': 3, '5': 4, '6': 5,
        }
        correct_idx = correct_map.get(correct_raw.upper().strip(), 0)
        
        questions.append({
            "id": t_idx,
            "type": q_type if q_type else "multichoice",
            "text": q_text,
            "q_images": text_images,
            "choices": choices,
            "correct_idx": correct_idx
        })
        
    return questions

def format_html_text(text):
    """Converts plain cell text into HTML, preserving line breaks as <br />."""
    normalised = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = normalised.split("\n")
    return "<br />".join(line.strip() for line in lines)

def write_moodle_xml(questions, output_path):
    """Generates a Moodle-compliant XML file from the extracted question data."""
    with open(output_path, "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="UTF-8"?>\n')
        f.write('<quiz>\n')
        
        for q in questions:
            f.write(f'  <question type="{q["type"]}">\n')
            f.write(f'    <name><text>Question {q["id"]}</text></name>\n')
            
            # 1. Format the Question text block
            f.write('    <questiontext format="html">\n')
            f.write('      <text><![CDATA[')
            if q["text"]:
                f.write(f'<p>{format_html_text(q["text"])}</p>')
            for img in q["q_images"]:
                f.write(f'<p><img src="@@PLUGINFILE@@/{img["filename"]}" alt="question image" /></p>')
            f.write(']]></text>\n')
            
            # FIX: Question images must live INSIDE the <questiontext> block
            for img in q["q_images"]:
                f.write(f'      <file name="{img["filename"]}" path="/" encoding="base64">{img["base64"]}</file>\n')
            f.write('    </questiontext>\n')
            
            # Default configurations Moodle expects
            f.write('    <defaultgrade>1.0000000</defaultgrade>\n')
            f.write('    <single>true</single>\n')
            f.write('    <shuffleanswers>true</shuffleanswers>\n')
            f.write('    <answernumbering>abc</answernumbering>\n')
            
            # 2. Process Choices
            for idx, choice in enumerate(q["choices"]):
                fraction = "100" if idx == q["correct_idx"] else "0"
                f.write(f'    <answer fraction="{fraction}" format="html">\n')
                f.write('      <text><![CDATA[')
                if choice["text"]:
                    f.write(f'<p>{format_html_text(choice["text"])}</p>')
                
                for img in choice["images"]:
                    f.write(f'<p><img src="@@PLUGINFILE@@/{img["filename"]}" alt="choice image" /></p>')
                    
                f.write(']]></text>\n')
                
                # FIX: Choice images must live INSIDE their respective <answer> block
                for img in choice["images"]:
                    f.write(f'      <file name="{img["filename"]}" path="/" encoding="base64">{img["base64"]}</file>\n')
                f.write('    </answer>\n')
                
            f.write('  </question>\n')
            
        f.write('</quiz>\n')

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python wordtoxml.py <input_file.docx>")
        sys.exit(1)
        
    input_file = sys.argv[1]
    output_file = os.path.splitext(input_file)[0] + ".xml"
    
    print(f"Processing: {input_file}...")
    parsed_questions = parse_docx(input_file)
    write_moodle_xml(parsed_questions, output_file)
    print(f"Success! Generated: {output_file}")