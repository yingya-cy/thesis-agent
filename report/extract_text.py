"""Extract text from docx, output to stdout. Usage: python3 extract_text.py file.docx"""
import sys
from docx import Document
try:
    doc = Document(sys.argv[1])
    for p in doc.paragraphs:
        if p.text.strip():
            print(p.text.strip())
except Exception as e:
    print(f"[Error: {e}]", file=sys.stderr)
    sys.exit(1)
