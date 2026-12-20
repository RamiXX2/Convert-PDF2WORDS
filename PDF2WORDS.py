import os
from pdf2image import convert_from_path
import pytesseract
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

# Set paths
PDF_FOLDER = r"D:\Rami Work Files\Main Work\excel lessons\VBA\python\PDF to Words\Input"
OUTPUT_FOLDER = r"D:\Rami Work Files\Main Work\excel lessons\VBA\python\PDF to Words\Output"
TESSERACT_PATH = r"D:\Program Files\Tesseract-OCR\tesseract.exe"
ARABIC_LANG = "ara"

# Configure Tesseract
pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH

# Ensure output folder exists
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Process each PDF in the input folder
for filename in os.listdir(PDF_FOLDER):
    if filename.lower().endswith(".pdf"):
        pdf_path = os.path.join(PDF_FOLDER, filename)
        docx_name = os.path.splitext(filename)[0] + ".docx"
        output_path = os.path.join(OUTPUT_FOLDER, docx_name)

        print(f"Processing: {filename}")

        # Convert PDF pages to images
        images = convert_from_path(pdf_path, dpi=300)

        # Create Word document
        doc = Document()
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Arial'
        font.size = Pt(14)
        style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')

        # OCR each page and add to Word
        for i, image in enumerate(images):
            text = pytesseract.image_to_string(image, lang=ARABIC_LANG)
            doc.add_paragraph(text)
            print(f"  → Page {i+1} done")

        # Save Word document
        doc.save(output_path)
        print(f"Saved: {output_path}\n")

print("✅ All PDFs converted successfully!")