from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Pt
import os
import glob

pdf_files = sorted(glob.glob("*.pdf"))
output_dir = "docx_output"
os.makedirs(output_dir, exist_ok=True)

for pdf_file in pdf_files:
    print(f"Processing: {pdf_file}")
    doc = Document()

    # Set default font
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Malgun Gothic'
    font.size = Pt(10)

    reader = PdfReader(pdf_file)
    total_pages = len(reader.pages)
    print(f"  Pages: {total_pages}")

    for i, page in enumerate(reader.pages):
        text = page.extract_text()
        if text:
            doc.add_paragraph(text)

        # Add page break between pages (not after the last one)
        if i < total_pages - 1:
            doc.add_page_break()

    docx_name = os.path.splitext(pdf_file)[0] + ".docx"
    output_path = os.path.join(output_dir, docx_name)
    doc.save(output_path)
    print(f"  -> Saved: {output_path}")

print("\nDone! All files converted.")
