"""
Phase 3 - Clean text and save as .docx
Run: python phase3_clean_and_docx.py

FIX: Added unicodedata.normalize('NFC') so that precomposed Bengali characters
from EasyOCR (e.g. U+09DF for য়) are stored consistently. Without this,
phase4's startswith() checks silently fail even when text looks identical on
screen — the root cause of the missing 'মায়ের সাথে সদাচরণ' section.
"""

import re
import unicodedata
from docx import Document

RAW_TEXT_IN    = "raw_ocr_output.txt"
CLEAN_TEXT_OUT = "clean_bangla.txt"
DOCX_OUT       = "ocr_output.docx"

with open(RAW_TEXT_IN, "r", encoding="utf-8") as f:
    text = f.read()

# Normalise to NFC first so all char comparisons in later phases work correctly
text = unicodedata.normalize("NFC", text)

text = re.sub(r"\[\d+\]", "", text)              # remove footnote refs like [1], [12]
text = re.sub(r"[^\u0980-\u09FF\s]", "", text)   # keep only Bangla + whitespace
text = re.sub(r"[ \t]+", " ", text)              # collapse spaces within each line
text = re.sub(r"\n{3,}", "\n\n", text).strip()   # collapse extra blank lines

with open(CLEAN_TEXT_OUT, "w", encoding="utf-8") as f:
    f.write(text)

doc = Document()
doc.add_heading("OCR Extracted Bangla Text", level=1)
for line in text.splitlines():
    doc.add_paragraph(line)
doc.save(DOCX_OUT)

print(f"Clean text saved to '{CLEAN_TEXT_OUT}'")
print(f"Word file saved to  '{DOCX_OUT}'")