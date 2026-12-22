#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Fix Thai word wrapping, spacing, language tags, and Complex Scripts fonts in .docx files.

Usage:
    python fix_thai_docx.py input.docx [-o output.docx | --in-place]
        [--font "TH SarabunPSK"] [--size 16] [--justify]
"""

import argparse
import re
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from pythainlp import word_tokenize

THAI_CHAR_RE = re.compile(r"[\u0E00-\u0E7F]")
URL_LIKE_RE = re.compile(r"(https?://|www\.|doi:\s*10\.|10\.\d{4,}/|@)")
THAI_NEWLINE_RE = re.compile(r"(?<=[\u0E00-\u0E7F])[ \t]*\r?\n[ \t]*(?=[\u0E00-\u0E7F])")


def is_thai_char(ch: str) -> bool:
    return bool(ch) and ("\u0E00" <= ch <= "\u0E7F")


def insert_thai_zwsp(text: str) -> str:
    """Idempotently insert U+200B between adjacent Thai words only."""
    cleaned = text.replace("\u200b", "")
    cleaned = THAI_NEWLINE_RE.sub("", cleaned)
    cleaned = re.sub(r" {2,}", " ", cleaned)
    if not THAI_CHAR_RE.search(cleaned):
        return cleaned
    if URL_LIKE_RE.search(cleaned) and len(cleaned.strip().split()) == 1:
        return cleaned

    tokens = word_tokenize(cleaned, engine="newmm", keep_whitespace=True)
    out: list[str] = []
    for i, tok in enumerate(tokens):
        out.append(tok)
        if i + 1 < len(tokens):
            cur_last = tok[-1] if tok else ""
            nxt_first = tokens[i + 1][0] if tokens[i + 1] else ""
            if is_thai_char(cur_last) and is_thai_char(nxt_first):
                out.append("\u200b")
    return "".join(out)


def is_inside_hyperlink(run_el) -> bool:
    parent = run_el.getparent()
    while parent is not None:
        if parent.tag == qn("w:hyperlink"):
            return True
        parent = parent.getparent()
    return False


def ensure_rpr_font_and_lang(rPr, font_name: str | None, size_pt: float | None) -> None:
    if font_name:
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), font_name)

    if size_pt is not None:
        half_pt = str(int(round(size_pt * 2)))
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), half_pt)

    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:bidi"), "th-TH")


def process_paragraph(paragraph, font_name: str | None, size_pt: float | None, force_justify: bool) -> int:
    zwsp_added = 0

    # Replace thaiDistribute with standard Justify to prevent stretched Thai characters
    pPr = paragraph._p.get_or_add_pPr()
    jc = pPr.find(qn("w:jc"))
    if jc is not None and jc.get(qn("w:val")) == "thaiDistribute":
        jc.set(qn("w:val"), "both")
    elif force_justify and paragraph.alignment in (None, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.JUSTIFY):
        # Only justify body-like Thai paragraphs with enough length (skip short headings)
        if len(paragraph.text.strip()) >= 80:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for r_el in paragraph._p.iter(qn("w:r")):
        rPr = r_el.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r_el.insert(0, rPr)
        ensure_rpr_font_and_lang(rPr, font_name, size_pt)

        if is_inside_hyperlink(r_el):
            continue

        for t_el in r_el.findall(qn("w:t")):
            if t_el.text:
                new_text = insert_thai_zwsp(t_el.text)
                zwsp_added += new_text.count("\u200b")
                t_el.text = new_text
                # Preserve leading/trailing spaces properly in XML
                if t_el.text.startswith(" ") or t_el.text.endswith(" "):
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    return zwsp_added


def fix_docx(
    input_path: Path,
    output_path: Path,
    font_name: str | None = None,
    size_pt: float | None = None,
    force_justify: bool = False,
) -> tuple[int, int]:
    doc = Document(str(input_path))

    # Update Normal style defaults as well
    normal = doc.styles["Normal"]
    if font_name:
        normal.font.name = font_name
    if size_pt is not None:
        normal.font.size = Pt(size_pt)
    nrPr = normal.element.get_or_add_rPr()
    ensure_rpr_font_and_lang(nrPr, font_name, size_pt)

    para_count = 0
    zwsp_count = 0

    for par in doc.paragraphs:
        zwsp_count += process_paragraph(par, font_name, size_pt, force_justify)
        para_count += 1

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for par in cell.paragraphs:
                    zwsp_count += process_paragraph(par, font_name, size_pt, False)
                    para_count += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return para_count, zwsp_count


def main() -> None:
    ap = argparse.ArgumentParser(description="Fix Thai wrapping, spacing, th-TH tags, and fonts in .docx")
    ap.add_argument("input", help="Path to source .docx file")
    ap.add_argument("-o", "--output", help="Output .docx path (default: <stem>_fixed.docx)")
    ap.add_argument("--in-place", action="store_true", help="Overwrite input file directly")
    ap.add_argument("--font", default=None, help='Force font family on all 4 OOXML slots (e.g. "TH SarabunPSK")')
    ap.add_argument("--size", type=float, default=None, help="Force font size in pt (sets both w:sz and w:szCs)")
    ap.add_argument("--justify", action="store_true", help="Apply standard Justify to long body paragraphs")
    args = ap.parse_args()

    src = Path(args.input).resolve()
    if not src.exists():
        raise SystemExit(f"Input file not found: {src}")

    if args.in_place:
        dst = src
    elif args.output:
        dst = Path(args.output).resolve()
    else:
        dst = src.with_name(f"{src.stem}_fixed{src.suffix}")

    paras, zwsp = fix_docx(src, dst, font_name=args.font, size_pt=args.size, force_justify=args.justify)
    print(f"OK | Saved: {dst} | Paragraphs: {paras} | ZWSP inserted: {zwsp}")


if __name__ == "__main__":
    main()
