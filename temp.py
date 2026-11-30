from docx import Document

def split_into_sentences(text):
    # Simple split by period and strip whitespaces
    raw_sentences = text.split('.')
    sentences = []
    for s in raw_sentences:
        s = s.strip()
        if s:  # skip empty strings
            sentences.append(s + '.')
    return sentences

def process_word_document(input_path, output_path):
    # Load the input document
    doc = Document(input_path)

    headers = []
    descriptions = []
    current_header = None
    current_description = ""

    # Separate headers and descriptions
    for para in doc.paragraphs:
        if para.style.name.startswith("Heading"):
            if current_header is not None:
                headers.append(current_header)
                descriptions.append(current_description.strip())
                current_description = ""
            current_header = para.text.strip()
        else:
            current_description += " " + para.text.strip()

    # Add the last header and description
    if current_header:
        headers.append(current_header)
        descriptions.append(current_description.strip())

    # Create new document
    output_doc = Document()
    table = output_doc.add_table(rows=1, cols=2)
    table.style = 'Table Grid'
    row_index = 0

    for i, (header, description) in enumerate(zip(headers, descriptions)):
        sentences = split_into_sentences(description)

        for j, sentence in enumerate(sentences):
            if row_index == 0 and j == 0:
                row = table.rows[0]
            else:
                row = table.add_row()

            if j == 0:
                row.cells[0].text = header
            else:
                row.cells[0].text = ""

            if j == len(sentences) - 1:
                sentence += f" (Row {row_index})"
            row.cells[1].text = sentence
            row_index += 1

    output_doc.save(output_path)
    print(f"Saved structured table to: {output_path}")

# Run it
process_word_document("input.docx", "output.docx")
