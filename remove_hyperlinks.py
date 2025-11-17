from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn
import sys
import os

def remove_hyperlinks(doc_path, output_path=None):
    """
    Remove all hyperlinks from a Word document.

    Args:
        doc_path: Path to the input Word document
        output_path: Path for the output document (if None, overwrites input)
    """
    # Load the document
    doc = Document(doc_path)

    # Track if any hyperlinks were found
    hyperlinks_removed = 0

    # Process paragraphs
    for paragraph in doc.paragraphs:
        # Find all hyperlink elements in the paragraph
        hyperlinks = paragraph._element.xpath('.//w:hyperlink')
        for hyperlink in hyperlinks:
            # Remove the hyperlink element (this removes both text and link)
            parent = hyperlink.getparent()
            parent.remove(hyperlink)
            hyperlinks_removed += 1

    # Process tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    hyperlinks = paragraph._element.xpath('.//w:hyperlink')
                    for hyperlink in hyperlinks:
                        parent = hyperlink.getparent()
                        parent.remove(hyperlink)
                        hyperlinks_removed += 1

    # Save the document
    if output_path is None:
        output_path = doc_path

    doc.save(output_path)
    print(f"Removed {hyperlinks_removed} hyperlink(s) from the document.")
    print(f"Saved to: {output_path}")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python remove_hyperlinks.py <input_file.docx> [output_file.docx]")
        print("\nIf output_file is not specified, the input file will be overwritten.")
        sys.exit(1)

    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None

    if not os.path.exists(input_file):
        print(f"Error: File '{input_file}' not found.")
        sys.exit(1)

    try:
        remove_hyperlinks(input_file, output_file)
    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)
