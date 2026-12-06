# PDF to Word Converter

Convert PDF files to editable Word (`.docx`) documents with practical layout fidelity.

The converter prefers Microsoft Word automation when Word is installed. If Word is unavailable, it falls back to `pdf2docx`, and optionally OCR for scanned pages.

## Features

- High-fidelity conversion via Microsoft Word automation when available
- Language-aware fonts and direction:
  - Persian / Arabic text → `B Nazanin` + RTL
  - English / Latin text → `Arial` + LTR
- Heuristic formula detection converted into editable Word Equations (OMath)
- Separation of traditional CV photos (circular / rectangular) and embedded images
- Full-page design kept as an editable floating picture behind text
- Fallback to `pdf2docx` when Word automation is missing or fails
- Optional recursive scan, logging, and OCR (`eng`, `fas`, or combined languages)

## Requirements

- Python 3.10+
- Windows recommended for the Word automation path
- Microsoft Word installed (best fidelity)
- System fonts:
  - `B Nazanin` for Persian
  - `Arial` for English
- Optional: Montserrat fonts under `fonts/` for designed English resumes
- Optional: Tesseract OCR if you use `--ocr` / `--force-ocr`

## Install

```bash
python -m pip install -r requirements.txt
```

## Usage

Place PDF files in the project root (they are gitignored), then run:

```bash
python main.py
python main.py --overwrite
python main.py --recursive
python main.py --ocr
python main.py --force-ocr --ocr-lang eng+fas
```

| Flag | Description |
|------|-------------|
| `--overwrite` | Replace existing `.docx` files with the same base name |
| `--recursive` | Also search PDFs in subfolders |
| `--ocr` | Enable OCR for scanned PDFs / as fallback |
| `--force-ocr` | Force OCR for every PDF |
| `--ocr-lang` | Tesseract language(s), e.g. `eng` or `eng+fas` |
| `--log-file` | Conversion log path (default: `conversion.log`) |

## Conversion model

1. Visual artwork becomes an editable floating picture
2. Detected photos are separated into their own editable pictures
3. Text spans become editable text boxes with correct font and direction
4. Math-like spans become Word Equation objects when detection succeeds

## Project layout

```
Pdf2Word/
├── main.py               # CLI entry point
├── converter.py          # PDF discovery + conversion orchestration
├── word_fidelity.py      # Word COM rebuild path
├── docx_postprocess.py   # Unlock / z-order floating pictures
├── text_style.py         # Script detection + font selection
├── formula_detect.py     # Formula heuristics + OMath insert
├── image_seg.py          # Photo / embedded image extraction
├── qa_compare.py         # Optional visual QA helper
├── fonts/                # Optional Montserrat fonts
├── requirements.txt
└── README.md
```

## Notes

- Input PDFs and output DOCX files are intentionally ignored by Git.
- Conversion quality depends on the source PDF structure and available fonts.
- Scanned image-only PDFs work best with OCR enabled.

## License

Use and modify freely for personal or commercial projects unless you add a separate license file.
