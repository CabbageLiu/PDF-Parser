# pdf-to-editable

Claude Code skill that converts a PDF into an editable Word `.docx`. Auto-detects text-based vs. scanned PDFs and runs Tesseract OCR (Traditional Chinese + English by default) when needed.

## Files

- `SKILL.md` — instructions Claude reads when matching the skill.
- `convert_pdf.py` — the actual conversion script (uv-runnable, self-contained deps).
- `README.md` — this file.

## Prerequisites

Install Tesseract once via Homebrew:

```bash
brew install tesseract tesseract-lang
tesseract --list-langs   # should include chi_tra and eng
```

Python deps (`pypdf`, `pdf2docx`, `pdf2image`, `pytesseract`, `Pillow`, `python-docx`) are declared inline via PEP 723 and resolved automatically by `uv` — no manual `pip install` or venv setup.

## Manual usage

```bash
uv run /path/to/pdf-to-editable/convert_pdf.py "/path/to/file.pdf"
```

Output goes to `/path/to/file.docx`.

### Flags

```
--output PATH      Override output location (default: same folder as input)
--lang LANG        Tesseract language combo (default: chi_tra+eng)
--dpi N            Render DPI for OCR path (default: 300)
--force-ocr        Skip text-layer detection; OCR every PDF
```

Examples:

```bash
# English-only scan
uv run /path/to/pdf-to-editable/convert_pdf.py "scan.pdf" --lang eng

# Mixed Traditional + Simplified Chinese
uv run /path/to/pdf-to-editable/convert_pdf.py "report.pdf" --lang chi_tra+chi_sim+eng

# Force OCR (rare — useful if pdf2docx mangles a particular file)
uv run /path/to/pdf-to-editable/convert_pdf.py "weird.pdf" --force-ocr
```

## How it decides between paths

1. Open the PDF with `pypdf`. If at least 60% of pages yield ≥80 non-whitespace characters, it's treated as text-based.
2. Text-based → `pdf2docx.Converter` (preserves layout, tables, fonts). On failure, automatically falls back to OCR.
3. Scanned → render each page at 400 DPI via `pdf2image` (poppler), preprocess (grayscale + autocontrast + unsharp mask), OCR with `pytesseract --psm 6 --oem 1` (single-block + LSTM), and build `.docx` with `python-docx`. Each PDF page becomes a heading + the rendered page image (sized to fit on one Word page) + the OCR'd text as editable paragraphs.
4. After OCR, pages with very low text yield (likely image-only/diagram-only) are flagged and embedded full-size for manual reconstruction.
5. The .docx starts with an auto-generated "Quality notes" section warning about OCR approximation and listing any flagged pages.

## Limitations

- **Character-level errors** are inherent to Tesseract on Traditional Chinese — visually similar pairs (權責↔權貴, 擅↔擠, 二↔=, l↔1) get confused. Plan to proofread.
- **Flowcharts and complex tables lose their structure.** OCR extracts the text inside boxes in reading order but cannot preserve arrows, columns, or spatial relationships. The page image is embedded as a visual reference; you'll need to manually rebuild diagrams in Word.
- Tesseract on 400-DPI Traditional Chinese typically lands around 92–96% character accuracy on clean scans, lower on flowchart pages.
- Encrypted PDFs are rejected — decrypt them first.
- For higher-stakes documents, consider a vision-LLM OCR (Claude API, GPT-4o, Google Document AI) — outside this skill's scope.
