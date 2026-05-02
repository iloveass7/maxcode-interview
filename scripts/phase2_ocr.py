import easyocr
import glob
import os
os.environ["KMP_DUPLICATE_LIB_OK"] = "TRUE"
IMAGE_DIR    = "task_images"
RAW_TEXT_OUT = "raw_ocr_output.txt"
 
reader     = easyocr.Reader(["bn"], gpu=True)
all_text   = []
 
for img_path in sorted(glob.glob(f"{IMAGE_DIR}/*.png")):
    print(f"Processing: {img_path}")
    lines = reader.readtext(img_path, detail=0, paragraph=True)
    all_text.append("\n".join(lines))
 
raw_text = "\n".join(all_text)
 
with open(RAW_TEXT_OUT, "w", encoding="utf-8") as f:
    f.write(raw_text)
 
print(f"\nDone. Raw text saved to '{RAW_TEXT_OUT}'")