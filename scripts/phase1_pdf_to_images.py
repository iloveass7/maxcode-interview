from pdf2image import convert_from_path
import os

PDF_PATH = r"D:\Interview\input.pdf" 
DPI      = 300
OUT_DIR  = "task_images"

os.makedirs(OUT_DIR, exist_ok=True)

pages = convert_from_path(PDF_PATH, dpi=DPI)

for i, page in enumerate(pages, start=1):
    filename = os.path.join(OUT_DIR, f"task_page_{i:02d}.png")
    page.save(filename, "PNG")
    print(f"Saved: {filename}")

print(f"\nDone. {len(pages)} images saved to '{OUT_DIR}/'")
