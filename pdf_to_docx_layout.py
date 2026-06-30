#!/usr/bin/env python3
"""
pdf_to_docx_layout.py

Convert a PDF into a Word (.docx) document, preserving the PDF's spatial
LAYOUT (line breaks, columns, indentation, spacing between blocks of text)
but NOT the original fonts or font sizes. All text is rendered in a single
uniform font/size in the output document, using monospace-style spacing
(via tab stops / leading spaces) to line text up the way it appeared in
the PDF.

Usage:
    python pdf_to_docx_layout.py input.pdf output.docx
    python pdf_to_docx_layout.py input.pdf output.docx --font "Calibri" --size 10

How it works:
    1. pdfplumber extracts text from each page using "layout" mode, which
       reconstructs the 2D arrangement of text as a grid of characters
       (similar to `pdftotext -layout`). This preserves column alignment,
       indentation, tables-as-text, and blank-line spacing.
    2. Each resulting line is written into the docx as a paragraph using
       a single monospaced-friendly font (Courier New by default) so that
       column alignment from the PDF is preserved exactly. If you prefer
       a normal (non-monospace) font, pass --font, but be aware that
       column alignment will be approximate since proportional fonts
       don't line up character-for-character.
    3. A page break is inserted between PDF pages so the document still
       mirrors the original page structure.

Notes / limitations:
    - This targets TEXT layout preservation. It does not preserve images,
      colors, or the original fonts/sizes (per the request).
    - Scanned/image-only PDFs have no text layer; this script will not
      pull text from those (you'd need OCR first).
    - Very complex multi-column magazine-style layouts may not map
      perfectly to a linear document, but standard reports, letters,
      forms, and tabular text layouts work well.
"""

import argparse
import os
import sys

import pdfplumber
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn


def build_docx_from_pdf(pdf_path, docx_path, font_name="Courier New", font_size=9):
    doc = Document()

    # Set a uniform default style: original PDF font/size is intentionally discarded.
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(font_size)
    # Ensure east-asian font fallback doesn't override the Latin font name
    rpr = normal.element.get_or_add_rPr()
    rFonts = rpr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rpr.makeelement(qn('w:rFonts'), {})
        rpr.append(rFonts)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:cs'), font_name)

    # Tighten paragraph spacing so lines stack closely, like a text page
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0

    with pdfplumber.open(pdf_path) as pdf:
        total_pages = len(pdf.pages)
        if total_pages == 0:
            raise ValueError("PDF has no pages.")

        for i, page in enumerate(pdf.pages):
            # layout=True reconstructs spatial positioning (like pdftotext -layout)
            text = page.extract_text(layout=True) or ""
            lines = text.split("\n")

            # Trim fully-blank trailing lines pdfplumber sometimes adds
            while lines and lines[-1].strip() == "":
                lines.pop()

            if not lines:
                doc.add_paragraph("")  # keep an empty page placeholder
            else:
                for line in lines:
                    # Preserve leading/trailing spaces exactly (they encode layout)
                    p = doc.add_paragraph()
                    run = p.add_run(line if line != "" else " ")
                    run.font.name = font_name
                    run.font.size = Pt(font_size)

            # Insert a page break between pages (not after the last one)
            if i < total_pages - 1:
                p = doc.add_paragraph()
                run = p.add_run()
                run.add_break(WD_BREAK.PAGE)

    doc.save(docx_path)
    return total_pages


def _strip_quotes(s):
    """Allow users to drag-and-drop a file into the console, which often
    wraps the path in quotes, or paste a quoted path."""
    s = s.strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in ('"', "'"):
        s = s[1:-1]
    return s.strip()


def run_interactive():
    """Used when the script (or .exe) is run with no arguments, e.g. by
    double-clicking it in Windows Explorer. Prompts the user for input
    instead of failing with an argparse usage error."""
    print("=" * 60)
    print(" PDF to DOCX (layout preserved, font/size NOT preserved)")
    print("=" * 60)
    print()

    while True:
        raw = input("Drag in (or type/paste the path to) your PDF file: ").strip()
        pdf_path = _strip_quotes(raw)
        if not pdf_path:
            continue
        if not os.path.isfile(pdf_path):
            print(f"  Could not find a file at: {pdf_path}\n")
            continue
        if not pdf_path.lower().endswith(".pdf"):
            confirm = input("  That doesn't end in .pdf -- continue anyway? (y/n): ").strip().lower()
            if confirm != "y":
                continue
        break

    default_out = os.path.splitext(pdf_path)[0] + ".docx"
    raw_out = input(f"Output .docx path [press Enter for: {default_out}]: ").strip()
    docx_path = _strip_quotes(raw_out) if raw_out else default_out

    raw_font = input("Font to use for all text [press Enter for: Courier New]: ").strip()
    font_name = raw_font if raw_font else "Courier New"

    raw_size = input("Font size in points [press Enter for: 9]: ").strip()
    try:
        font_size = float(raw_size) if raw_size else 9.0
    except ValueError:
        print("  Invalid size entered, using default of 9.")
        font_size = 9.0

    print()
    print("Converting...")
    try:
        pages = build_docx_from_pdf(pdf_path, docx_path, font_name, font_size)
    except Exception as e:
        print(f"\nError: {e}")
        input("\nPress Enter to close...")
        sys.exit(1)

    print(f"\nDone. Converted {pages} page(s) to:\n  {docx_path}")
    print(f"Font used: {font_name}, size: {font_size}pt (original PDF fonts/sizes discarded as requested).")
    input("\nPress Enter to close...")


def main():
    # No arguments (typical when double-clicked as a .exe) -> interactive mode
    if len(sys.argv) == 1:
        run_interactive()
        return

    parser = argparse.ArgumentParser(
        description="Convert a PDF to a .docx file, preserving layout but not font/size."
    )
    parser.add_argument("input_pdf", help="Path to the input PDF file")
    parser.add_argument("output_docx", help="Path to write the output .docx file")
    parser.add_argument(
        "--font",
        default="Courier New",
        help="Font to use for ALL text in the output document "
             "(default: Courier New, recommended for layout fidelity since it's monospaced). "
             "Using a proportional font (e.g. Calibri, Arial) will break exact column alignment.",
    )
    parser.add_argument(
        "--size",
        type=float,
        default=9,
        help="Font size in points for all text (default: 9, kept small to fit wide lines)",
    )
    args = parser.parse_args()

    try:
        pages = build_docx_from_pdf(args.input_pdf, args.output_docx, args.font, args.size)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    print(f"Done. Converted {pages} page(s) from '{args.input_pdf}' to '{args.output_docx}'.")
    print(f"Font used: {args.font}, size: {args.size}pt (original PDF fonts/sizes discarded as requested).")


if __name__ == "__main__":
    main()
