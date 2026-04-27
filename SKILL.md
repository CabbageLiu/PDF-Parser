---
name: pdf-to-editable
description: Convert a PDF file (text-based or scanned, including Traditional Chinese) into an editable Microsoft Word .docx file. Use whenever the user provides a PDF path and asks to convert it, edit it, OCR it, extract its text, or "make it editable". Auto-detects scanned vs digital PDFs and runs OCR (chi_tra+eng) when needed.
---

# pdf-to-editable

This skill converts any PDF the user supplies into an editable `.docx` file, saved next to the original PDF. It handles both digitally created PDFs (preserves layout) and scanned/image PDFs (runs Tesseract OCR with Traditional Chinese + English).

## When to invoke

Invoke this skill when the user asks anything like:
- "Convert this PDF to Word / .docx / editable"
- "Make this PDF editable"
- "Extract the text from this PDF" (and they want it as a document, not just printed)
- "OCR this scanned PDF"
- The user attaches or references a `.pdf` path together with a phrase about editing it.

Do **not** invoke for: reading PDF content into the conversation (just `Read` it instead), or for PDFs the user wants summarized rather than converted.

## How to run

1. Identify the absolute path of the input PDF from the user's message. If they supplied a relative path, resolve it against the current working directory.
2. Verify the file exists and ends in `.pdf`.
3. Run the bundled `convert_pdf.py` script that lives in the same directory as this `SKILL.md`, using `uv`:

   ```bash
   uv run "<skill-dir>/convert_pdf.py" "<absolute-path-to.pdf>"
   ```

   Replace `<skill-dir>` with the absolute path of the directory that contains this `SKILL.md` (i.e. the folder this skill was installed into). The first run downloads Python deps into a uv-managed venv (takes ~10–30 s); subsequent runs are instant.

4. The script prints progress and ends with a line like `Saved: /abs/path/to/output.docx`. Read that path off stdout.
5. Tell the user the output path.
   - If stdout shows `mode: text-layer` — mention the original layout was preserved directly.
   - If stdout shows `mode: ocr` — explicitly tell the user (a) OCR is approximate and they MUST proofread the .docx against the source PDF, especially for visually similar Chinese characters (e.g. 權責↔權貴, 擅↔擠, 二↔=); (b) flowcharts and tables in the PDF lose their structure — only the text inside boxes is extracted in reading order. The .docx itself contains a "Quality notes" section at the top with the same warnings.
   - If stdout includes `Pages flagged as likely diagrams: [...]` — call those page numbers out to the user and recommend they manually reconstruct those pages.

## Optional flags

- `--lang chi_tra+eng` — change OCR language combo (default already is `chi_tra+eng`). Examples: `chi_tra+chi_sim+eng`, `eng`, `jpn+eng`.
- `--dpi 300` — render DPI for OCR (default 300; raise to 400 for tiny fonts, lower to 200 for speed).
- `--force-ocr` — skip text-layer detection and OCR even digitally-created PDFs (rarely needed).
- `--output /path/out.docx` — override default output location.

## Prerequisites (one-time on this machine)

The script needs the **Tesseract OCR engine** installed via Homebrew. If the script exits saying `tesseract not found`, run:

```bash
brew install tesseract tesseract-lang
```

Then verify the languages were installed:

```bash
tesseract --list-langs   # should include chi_tra and eng
```

Python dependencies (`pypdf`, `pdf2docx`, `pdf2image`, `pytesseract`, `Pillow`, `python-docx`) are declared inline via PEP 723 and resolved automatically by `uv` — no manual `pip install` or venv setup is required.

## Failure modes

| Script error | What to tell the user |
|---|---|
| `tesseract not found` | Run `brew install tesseract tesseract-lang`, then retry. |
| `Required language 'chi_tra' missing` | Run `brew install tesseract-lang` (the language pack). |
| `Encrypted PDF` | Ask for the password or a decrypted copy. |
| Output file already exists | The script overwrites silently; mention this if it matters. |
