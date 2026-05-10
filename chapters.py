import re
from docx import Document

def format_titles_to_heading1(file_path, output_path):
    # Load the document
    doc = Document(file_path)
    
    # Regex pattern: Matches "Chương" followed by a space and a number or Roman numeral
    # You can adjust this regex based on your specific formatting
    title_pattern = re.compile(r'^Chương\s+[0-9IVXLCDM]+', re.IGNORECASE)

    changes_made = 0

    for paragraph in doc.paragraphs:
        # Strip whitespace to ensure the match is clean
        text = paragraph.text.strip()
        
        if title_pattern.match(text):
            # Apply the 'Heading 1' style
            paragraph.style = doc.styles['Heading 1']
            changes_made += 1
            print(f"Updated: {text}")

    # Save the result
    doc.save(output_path)
    print(f"\nFinished! Total titles updated: {changes_made}")

# Usage
format_titles_to_heading1('Muc-tan-ky.docx', 'Muc-than-ky-updated.docx')