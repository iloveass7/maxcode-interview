# PDF to Excel ETL Pipeline

[![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)](https://www.python.org/)
[![License](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

A comprehensive ETL (Extract, Transform, Load) pipeline that extracts Bangla text from PDF documents, performs OCR, cleans the text, and structures it into a multi-sheet Excel file with categorized data.

## Features

- **PDF Processing**: Converts PDF pages to high-resolution images
- **OCR Extraction**: Uses EasyOCR to extract Bangla text from images
- **Text Cleaning**: Removes noise and normalizes Bangla text
- **Hierarchical Parsing**: Structures text into Oddhay, Section, and Hadith categories
- **Excel Export**: Generates a 3-sheet Excel file with organized data

## Table of Contents

- [Installation](#installation)
- [Setup](#setup)
- [Usage](#usage)
- [Pipeline Steps](#pipeline-steps)
- [Requirements](#requirements)
- [Troubleshooting](#troubleshooting)
- [Contributing](#contributing)
- [License](#license)

## Installation

### Prerequisites

- Python 3.8 or higher
- Windows (with Anaconda recommended for environment management)
- CUDA-enabled GPU (optional, for faster OCR)

### Dependencies

Install the required Python packages:

```bash
pip install pdf2image easyocr python-docx pandas openpyxl pillow
```

### Windows-Specific Setup

For PDF processing on Windows, download Poppler from [oschwartz10612/poppler-windows](https://github.com/oschwartz10612/poppler-windows) and add it to your PATH.

## Setup

### Environment Configuration

1. Create and activate a conda environment:
   ```bash
   conda create -n pdf-etl python=3.9
   conda activate pdf-etl
   ```

2. Fix OpenMP conflict (Anaconda on Windows):
   ```python
   # Add these lines at the top of phase2_ocr.py
   import os
   os.environ["KMP_DUPLICATE_LIB_OK"] = "TRUE"
   ```

### GPU Acceleration (Optional)

For faster OCR processing:

```bash
# Check CUDA version
nvidia-smi

# Install CUDA-enabled PyTorch
conda install pytorch torchvision pytorch-cuda=12.1 -c pytorch -c nvidia

# Verify installation
python -c "import torch; print(torch.cuda.is_available())"
```

## Usage

### Quick Start

Run the complete pipeline in sequence:

```bash
python scripts/phase1_pdf_to_images.py
python scripts/phase2_ocr.py
python scripts/phase3_clean_and_docx.py
python scripts/phase4_parse_hierarchy.py
python scripts/phase5_export_excel.py
```

### Pipeline Steps

1. **Phase 1: PDF to Images**
   - Converts PDF pages to high-resolution PNG images
   - Output: `task_images/` directory

2. **Phase 2: OCR Processing**
   - Performs OCR on images using EasyOCR
   - Extracts Bangla text
   - Output: `raw_ocr_output.txt`

3. **Phase 3: Text Cleaning**
   - Cleans and normalizes extracted text
   - Generates cleaned Bangla text and DOCX
   - Output: `clean_bangla.txt`, DOCX file

4. **Phase 4: Hierarchical Parsing**
   - Parses text into structured categories
   - Output: JSON files (`oddhay_rows.json`, `section_rows.json`, `hadith_rows.json`)

5. **Phase 5: Excel Export**
   - Creates multi-sheet Excel file
   - Sheets: Oddhay, Section, Hadith
   - Output: Excel file in `outputs/` directory

## Requirements

- Python 3.8+
- pdf2image
- easyocr
- python-docx
- pandas
- openpyxl
- pillow
- Poppler (Windows)
- PyTorch with CUDA (optional)

## Troubleshooting

### Common Issues

- **OpenMP Runtime Error**: Add `os.environ["KMP_DUPLICATE_LIB_OK"] = "TRUE"` to phase2_ocr.py
- **Poppler Not Found**: Ensure Poppler binaries are in PATH on Windows
- **CUDA Issues**: Verify PyTorch CUDA installation matches your GPU

### Performance Tips

- Use GPU acceleration for faster OCR
- Process PDFs in batches if memory is limited
- Ensure high-resolution images for better OCR accuracy

## Contributing

1. Fork the repository
2. Create a feature branch (`git checkout -b feature/amazing-feature`)
3. Commit your changes (`git commit -m 'Add amazing feature'`)
4. Push to the branch (`git push origin feature/amazing-feature`)
5. Open a Pull Request

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Scripts

### phase1_pdf_to_images.py
Converts PDF pages to 300 DPI PNG images.
- Set `PDF_PATH` at the top to your file name
- Output: `task_images/task_page_01.png`, `task_page_02.png` ...
- Pre-cut your PDF to the required pages before running

### phase2_ocr.py
Runs EasyOCR (Bangla) on all images in `task_images/`.
- Output: `raw_ocr_output.txt`
- First run downloads the model (~500 MB), subsequent runs are instant
- Set `gpu=True` if you have a CUDA-enabled GPU

### phase3_clean_and_docx.py
Cleans the raw OCR text using regex and saves two files.
- Output: `clean_bangla.txt` and `ocr_output.docx`

**Cleaning passes (in order):**
| Pass | Regex | Purpose |
|------|-------|---------|
| A | `\[\d+\]` | Remove footnote refs like `[1]`, `[15]` |
| B | `[\u0600-\u06FF]+` | Remove Arabic characters |
| C | `[A-Za-z0-9...]` | Remove English/digits/punctuation |
| D | `[^\u0980-\u09FF\s]` | Keep only Bangla + whitespace |
| E | — | Normalize whitespace within lines |
| F | `\n{3,}` | Collapse consecutive blank lines |

### phase4_parse_hierarchy.py
Parses `clean_bangla.txt` into 3 categories and saves JSON files.
- Output: `oddhay_rows.json`, `section_rows.json`, `hadith_rows.json`

**Detection logic:**
- **Oddhay** — line contains `অধ্যায` (OCR sometimes drops the ়)
- **Section** — line starts with a known heading keyword (see `SECTION_KEYWORDS` list in script)
- **Hadith** — everything else

> **Key insight:** OCR merges section headings and hadith onto the same line with no
> line break. The script splits on known heading keywords — the heading becomes a
> Section row, the remainder becomes Hadith.

**Noise lines skipped:** `আদাবুল মুফরাদ` page headers, footnote/reference lines (`সহিহ`, `সুনানু`, `হাদিসের মান` etc.)

### phase5_export_excel.py
Reads the 3 JSON files and writes a single `.xlsx` with 3 sheets.
- Output: `hadith_data.xlsx`

---

## Intermediate Files (in order)

```
task_images/          ← page PNGs from phase 1
raw_ocr_output.txt    ← raw OCR dump from phase 2
clean_bangla.txt      ← cleaned Bangla text from phase 3
ocr_output.docx       ← Word file deliverable from phase 3
oddhay_rows.json      ← parsed data from phase 4
section_rows.json     ←
hadith_rows.json      ←
hadith_data.xlsx      ← final Excel output from phase 5
```

---

## Known OCR Limitations
- OCR occasionally garbles decorative/bold text (e.g. `অধ্যায়` → `অধ্যায`)
- Arabic text between Bangla lines produces noise digits (`৬`, `৮` etc.) — these are stripped in phase 3 but OCR sometimes fuses them with Bangla words
- Section headings and hadith content are often on the same line in the OCR output — handled in phase 4 by keyword splitting