from docx import Document
import subprocess
import os

# Load the template
doc = Document("certificate_template.docx")

# Data to fill
data = {
    "{Name_field}": "Sourav Das",
    "{Course}": "Python Bootcamp",
    "{Date}": "19-Aug-2025"
}

# Replace placeholders
for paragraph in doc.paragraphs:
    for key, value in data.items():
        if key in paragraph.text:
            paragraph.text = paragraph.text.replace(key, value)

# Save filled document temporarily
temp_docx = "certificate_filled.docx"
doc.save(temp_docx)

# Output PDF path
output_pdf = "certificate_filled.pdf"

# Convert DOCX to PDF using LibreOffice
subprocess.run([
    "libreoffice",
    "--headless",
    "--convert-to", "pdf",
    "--outdir", os.path.dirname(os.path.abspath(output_pdf)),
    temp_docx
], check=True)

# LibreOffice names PDF same as DOCX, rename if needed
generated_pdf = os.path.splitext(temp_docx)[0] + ".pdf"
if generated_pdf != output_pdf:
    os.rename(generated_pdf, output_pdf)

print(f"Certificate saved directly as PDF: {output_pdf}")
