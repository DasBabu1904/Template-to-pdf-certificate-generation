import os
import subprocess
from pptx import Presentation

# -----------------------------
# Step 1: Load the template
# -----------------------------
TEMPLATE_FILE = "certificate_template.pptx"
OUTPUT_PPTX = "certificate_filled.pptx"
OUTPUT_PDF = "certificate_filled.pdf"

prs = Presentation(TEMPLATE_FILE)

# -----------------------------
# Step 2: Data to fill
# -----------------------------
data = {
    "{name_field}": "Sourav Das",
    "{course_field}": "Python Bootcamp",
    "{date_field}": "19-Aug-2025"
}

# -----------------------------
# Step 3: Replace placeholders
# -----------------------------
for slide in prs.slides:
    for shape in slide.shapes:
        if shape.has_text_frame:
            for key, value in data.items():
                if key in shape.text:
                    shape.text = shape.text.replace(key, value)

# -----------------------------
# Step 4: Save filled PPTX
# -----------------------------
prs.save(OUTPUT_PPTX)
print(f"✅ Saved filled PPTX as {OUTPUT_PPTX}")

# -----------------------------
# Step 5: Convert PPTX → PDF
# -----------------------------
def pptx_to_pdf(input_file, output_file):
    if os.name == "nt":  # Windows
        import win32com.client
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        presentation = powerpoint.Presentations.Open(os.path.abspath(input_file), WithWindow=False)
        presentation.SaveAs(os.path.abspath(output_file), 32)  # 32 = PDF
        presentation.Close()
        powerpoint.Quit()
        print(f"✅ Converted to PDF: {output_file}")
    else:  # Linux / Mac (requires LibreOffice)
        subprocess.run([
            "libreoffice", "--headless", "--convert-to", "pdf",
            "--outdir", ".", input_file
        ], check=True)
        print(f"✅ Converted to PDF: {output_file}")

# Uncomment if you want automatic PDF export
pptx_to_pdf(OUTPUT_PPTX, OUTPUT_PDF)
