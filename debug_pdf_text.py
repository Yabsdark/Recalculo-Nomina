import pdfplumber
import sys

pdf_path = "src/70-2_7-2.pdf"
try:
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        text = page.extract_text()
        print("--- TEXTO EXTRAIDO ---")
        print(text)
        print("--- FIN ---")
except Exception as e:
    print(e)
