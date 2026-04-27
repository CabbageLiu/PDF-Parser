#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pypdf>=4.0",
#   "pdf2docx>=0.5.8",
#   "pdf2image>=1.17",
#   "pytesseract>=0.3.10",
#   "Pillow>=10.0",
#   "python-docx>=1.1",
# ]
# ///
"""Convert a PDF to an editable .docx.

Auto-detects whether the PDF has a real text layer:
  - Text-based PDF -> pdf2docx (preserves layout, tables, fonts).
  - Scanned PDF    -> render each page at high DPI, OCR with Tesseract
                      (chi_tra+eng by default), build a .docx where each
                      page = embedded page image + OCR'd editable paragraphs.

Output goes next to the input PDF unless --output is given.
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import sys
from pathlib import Path


# ---------- environment checks ----------------------------------------------

def check_tesseract(required_langs: list[str]) -> None:
    """Exit with a helpful message if tesseract or required langs are missing."""
    if shutil.which("tesseract") is None:
        sys.exit(
            "ERROR: tesseract not found on PATH.\n"
            "Install it with:\n"
            "    brew install tesseract tesseract-lang\n"
            "Then re-run this script."
        )
    try:
        out = subprocess.run(
            ["tesseract", "--list-langs"],
            check=True,
            capture_output=True,
            text=True,
        ).stdout
    except subprocess.CalledProcessError as e:
        sys.exit(f"ERROR: tesseract --list-langs failed: {e.stderr.strip()}")

    installed = {line.strip() for line in out.splitlines() if line.strip()}
    missing = [lang for lang in required_langs if lang not in installed]
    if missing:
        sys.exit(
            f"ERROR: tesseract is installed but missing language pack(s): "
            f"{', '.join(missing)}.\n"
            f"Install with:\n    brew install tesseract-lang\n"
            f"Currently installed: {sorted(installed)}"
        )


# ---------- detection -------------------------------------------------------

def has_text_layer(
    pdf_path: Path, min_chars: int = 80, min_ratio: float = 0.6
) -> bool:
    """Return True if at least `min_ratio` of pages yield `>= min_chars`
    non-whitespace characters. This avoids false positives from PDFs
    where only a watermark or cover page has selectable text."""
    from pypdf import PdfReader

    reader = PdfReader(str(pdf_path))
    if reader.is_encrypted:
        sys.exit(
            "ERROR: PDF is encrypted. Provide a decrypted copy "
            "or supply the password and decrypt first."
        )
    pages = list(reader.pages)
    if not pages:
        return False
    text_pages = 0
    for page in pages:
        try:
            raw = page.extract_text() or ""
        except Exception:
            # Malformed page object inside an otherwise-valid PDF — treat as
            # non-text and let the OCR path handle it.
            continue
        if len("".join(raw.split())) >= min_chars:
            text_pages += 1
    return text_pages / len(pages) >= min_ratio


# ---------- conversion: text-layer path -------------------------------------

def convert_text_pdf(in_path: Path, out_path: Path) -> None:
    """Use pdf2docx for digital PDFs (preserves layout). Raises on failure
    so the caller can decide whether to fall back to OCR."""
    from pdf2docx import Converter

    print("mode: text-layer", flush=True)
    print(f"Converting (preserving layout): {in_path.name}", flush=True)
    cv = Converter(str(in_path))
    try:
        cv.convert(str(out_path), start=0, end=None)
    finally:
        cv.close()


# ---------- conversion: OCR path --------------------------------------------

def _page_count(pdf_path: Path) -> int:
    from pypdf import PdfReader

    return len(PdfReader(str(pdf_path)).pages)


def _preprocess_for_ocr(img):
    """Grayscale + auto-contrast + mild sharpening. Helps Tesseract resolve
    thin Chinese strokes that otherwise produce confusions like 權責↔權貴
    or 擅↔擠. Operates on a copy; the original is preserved for embedding."""
    from PIL import ImageFilter, ImageOps

    g = ImageOps.grayscale(img)
    g = ImageOps.autocontrast(g, cutoff=1)
    g = g.filter(ImageFilter.UnsharpMask(radius=1.5, percent=80, threshold=2))
    return g


def _cjk_count(s: str) -> int:
    return sum(1 for c in s if 0x4E00 <= ord(c) <= 0x9FFF)


# Tesseract reliably misreads single Chinese numerals inside parentheses
# when chi_tra+eng is in use, because the parens themselves are Latin and
# the model picks "English" for that small region. Substitutions below are
# the lowest-risk ones — ambiguous cases (`(=)` 二/三, `(+)` 十/七, `(-)` 一)
# are deliberately left alone. Note: a real English label like "(A) See
# Figure" embedded in a CJK-heavy paragraph WILL still be rewritten — this
# pass favors fixing common Chinese-numbered lists over preserving rare
# inline Latin section labels in mixed-language text.
_UNAMBIGUOUS_PAREN_NUMERAL_FIXES = {
    "A": "六",
    "W": "四",
    "M": "四",
    "F": "五",
    "E": "五",
    "JL": "九",
}
# Match ASCII parens or full-width Chinese parens around 1–2 Latin letters.
_PAREN_NUMERAL_PATTERN = re.compile(r"([\(（])\s*([A-Za-z]{1,2})\s*([\)）])")


def _post_correct_paren_numerals(text: str) -> str:
    """On CJK-dominant lines, fix Tesseract's known unambiguous misreads of
    Chinese numerals inside parentheses (e.g. `(A)` → `(六)`). Lines without
    real CJK content are left alone so we don't corrupt English paragraphs."""

    def _sub_in(line: str) -> str:
        if _cjk_count(line) < 2:
            return line

        def repl(m):
            fixed = _UNAMBIGUOUS_PAREN_NUMERAL_FIXES.get(m.group(2).strip())
            if fixed is None:
                return m.group(0)
            return f"{m.group(1)}{fixed}{m.group(3)}"

        return _PAREN_NUMERAL_PATTERN.sub(repl, line)

    return "\n".join(_sub_in(line) for line in text.splitlines())


def convert_scanned_pdf(
    in_path: Path,
    out_path: Path,
    lang: str,
    dpi: int,
    psm: int = 6,
) -> None:
    """Render each page, OCR it, and build a .docx with images + editable text.
    Pages are rendered one at a time to bound memory on large PDFs.

    `psm` is Tesseract's page-segmentation mode. PSM 6 ("single uniform block of
    text") empirically beats the default PSM 3 on document scans, especially on
    flowchart/layout-heavy pages where PSM 3 misreads diagram outlines as Latin
    letters."""
    import io
    import statistics

    import pytesseract
    from docx import Document
    from docx.shared import Emu
    from pdf2image import convert_from_path

    print("mode: ocr", flush=True)
    total = _page_count(in_path)
    print(f"Pages: {total}  (rendering at {dpi} DPI, --psm {psm})", flush=True)
    tess_config = f"--psm {psm} --oem 1"

    # ---- Phase 1: render, preprocess, OCR each page; cache PNG bytes + text.
    # Each page is rendered on its own (so only one raw decoded image lives in
    # RAM at a time), but the encoded PNG bytes for every page are retained
    # through phase 2 so the diagram-page detector can use document-wide
    # statistics. PNG sizes vary widely with content: clean B&W scans land
    # around 1–5 MB at 400 DPI; noisy color scans can exceed 20 MB. With
    # phase-2 build overhead, the practical ceiling on a 16 GB Mac is roughly
    # 100–800 pages depending on scan content.
    pages: list[dict] = []
    for idx in range(1, total + 1):
        print(f"[{idx}/{total}] rendering + OCR'ing page {idx} (lang={lang})…", flush=True)
        page_images = convert_from_path(
            str(in_path), dpi=dpi, first_page=idx, last_page=idx
        )
        img = page_images[0]
        try:
            ocr_img = _preprocess_for_ocr(img)
            try:
                text = pytesseract.image_to_string(ocr_img, lang=lang, config=tess_config)
            finally:
                ocr_img.close()
            text = _post_correct_paren_numerals(text)
            buf = io.BytesIO()
            img.save(buf, format="PNG")  # embed the original color page
            pages.append(
                {
                    "text": text,
                    "png_bytes": buf.getvalue(),
                    "w_px": img.width,
                    "h_px": img.height,
                    "cjk": _cjk_count(text),
                }
            )
        finally:
            img.close()

    # Identify "diagram pages" — pages whose OCR yield is far below the rest of
    # the document. These are likely flowcharts/figures where Tesseract can't
    # produce reliable text and the user should rely on the embedded image.
    # Skip the heuristic on docs with fewer than 4 pages: with only 2–3 pages
    # the median is too easily dragged around by a single light page and
    # would falsely flag legitimate sparse pages.
    flagged_pages: list[int] = []
    if len(pages) >= 4:
        median_cjk = statistics.median(p["cjk"] for p in pages)
        if median_cjk >= 50:
            threshold = 0.30 * median_cjk
            flagged_pages = [
                i + 1 for i, p in enumerate(pages) if p["cjk"] < threshold
            ]

    # ---- Phase 2: build the .docx.
    doc = Document()
    section = doc.sections[0]
    margin_emu = int(0.6 * 914400)
    section.top_margin = Emu(margin_emu)
    section.bottom_margin = Emu(margin_emu)
    section.left_margin = Emu(margin_emu)
    section.right_margin = Emu(margin_emu)
    usable_width_emu = section.page_width - section.left_margin - section.right_margin
    usable_height_emu = section.page_height - section.top_margin - section.bottom_margin
    max_image_height_emu = int(usable_height_emu * 0.60)

    # Auto-generated quality-notes preamble.
    doc.add_heading("Quality notes (auto-generated)", level=1)
    doc.add_paragraph(
        "This document was produced from a scanned PDF using Tesseract OCR. "
        "OCR results are approximate — please proofread the full document "
        "against the original PDF before relying on it for any official, "
        "legal, or operational use."
    )
    doc.add_paragraph(
        "Known limitations: (a) individual characters can be misread "
        "(e.g. visually similar Chinese pairs such as 權責↔權貴 or 二↔=); "
        "(b) flowchart and table layouts are NOT preserved — only the text "
        "inside boxes is extracted, in reading order, with arrows and "
        "spatial relationships lost. Pages with diagrams should usually be "
        "reconstructed manually using the embedded page image as reference."
    )
    if flagged_pages:
        doc.add_paragraph(
            "Pages with very low OCR yield (likely image-only or "
            "diagram-only pages): "
            + ", ".join(str(p) for p in flagged_pages)
            + ". These are embedded at full page-image size; transcribe their "
            "content manually from the original PDF."
        )
    doc.add_page_break()

    for idx0, page in enumerate(pages):
        idx = idx0 + 1
        is_flagged = idx in flagged_pages
        heading = f"Page {idx}"
        if is_flagged:
            heading += "  (likely diagram — verify against PDF)"
        doc.add_heading(heading, level=2)

        aspect = page["h_px"] / page["w_px"]
        if is_flagged:
            # Embed at full usable width so the flowchart stays legible.
            pic_width_emu = usable_width_emu
        else:
            height_at_full_width = int(usable_width_emu * aspect)
            if height_at_full_width <= max_image_height_emu:
                pic_width_emu = usable_width_emu
            else:
                pic_width_emu = int(max_image_height_emu / aspect)
        doc.add_picture(io.BytesIO(page["png_bytes"]), width=Emu(pic_width_emu))

        for line in page["text"].splitlines():
            stripped = line.strip()
            if stripped:
                doc.add_paragraph(stripped)

        if idx != total:
            doc.add_page_break()

    doc.save(str(out_path))

    # End-of-run reminder on stdout.
    print("", flush=True)
    print(
        "Reminder: OCR output is approximate. Please proofread the .docx "
        "against the original PDF before use.",
        flush=True,
    )
    if flagged_pages:
        print(
            f"Pages flagged as likely diagrams (manually reconstruct): "
            f"{flagged_pages}",
            flush=True,
        )


# ---------- entrypoint ------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert a PDF (text-based or scanned) into an editable .docx."
    )
    parser.add_argument("input_pdf", type=Path, help="Path to the input PDF.")
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Output .docx path. Default: <input>.docx next to the input.",
    )
    parser.add_argument(
        "--lang",
        default="chi_tra+eng",
        help="Tesseract language combo for OCR (default: chi_tra+eng).",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=400,
        help="Rendering DPI for OCR path (default: 400). Lower for speed, "
        "raise to 600 for very small fonts.",
    )
    parser.add_argument(
        "--force-ocr",
        action="store_true",
        help="Skip text-layer detection and OCR even digitally-created PDFs.",
    )
    args = parser.parse_args()

    in_path: Path = args.input_pdf.expanduser().resolve()
    if not in_path.exists():
        sys.exit(f"ERROR: input PDF not found: {in_path}")
    if in_path.suffix.lower() != ".pdf":
        sys.exit(f"ERROR: input must be a .pdf file, got: {in_path.suffix}")

    out_path: Path = (
        args.output.expanduser().resolve()
        if args.output is not None
        else in_path.with_suffix(".docx")
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)

    use_ocr = args.force_ocr or not has_text_layer(in_path)

    if not use_ocr:
        try:
            convert_text_pdf(in_path, out_path)
        except Exception as exc:
            # pdf2docx is brittle on some real-world PDFs (encrypted xrefs,
            # malformed fonts, etc.). Fall back to OCR rather than failing.
            print(
                f"WARNING: text-layer conversion failed ({exc!r}); "
                f"falling back to OCR.",
                file=sys.stderr,
                flush=True,
            )
            use_ocr = True

    if use_ocr:
        check_tesseract(required_langs=args.lang.split("+"))
        convert_scanned_pdf(in_path, out_path, lang=args.lang, dpi=args.dpi)

    print(f"Saved: {out_path}", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
