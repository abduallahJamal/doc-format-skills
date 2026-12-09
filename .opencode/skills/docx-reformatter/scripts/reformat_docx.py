#!/usr/bin/env python3
"""docx-reformatter: rebuild a messy Word .docx into a unified-style document.

Reads paragraphs + tables from the source, classifies paragraphs
(Title / Heading 1-3 / List / Body) from styles, sizes, bold and numbering
patterns, then rebuilds a clean document: real heading styles, Arabic RTL
complex-script fonts, rebuilt tables with repeating shaded headers, an auto
TOC field, header/footer with page numbers. A word fingerprint (ordered
word sequence) must match before/after or the run exits 1.

Requires python-docx (see suite requirements.txt). Exit codes:
0 = rebuilt + fingerprint match, 1 = fingerprint mismatch, 2 = unreadable input.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

try:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Mm, Pt, RGBColor
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ImportError:
    print("error: python-docx is required -> pip install -r requirements.txt", file=sys.stderr)
    sys.exit(2)

ARABIC_RE = re.compile(r"[\u0600-\u06FF]")
NUMERIC_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})+(?:\.\d+)?$|^-?\d+(?:\.\d+)?$")
BULLET_PREFIX_RE = re.compile(r"^\s*[•\-\*·]\s+")
OUTLINE_WORD_RE = re.compile(r"^(الفصل|الباب|القسم|المبحث|المطلب)\s+\S")
NUM_OUTLINE_RE = re.compile(r"^(\d+(?:\.\d+)*)[.)]\s+\S")
HEADING_COLOR = "1F3864"


# ---------------------------------------------------------------------------
# Low-level helpers (RTL + complex-script fonts)
# ---------------------------------------------------------------------------

def set_par_rtl(paragraph, align=None):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)
    if align is not None:
        paragraph.alignment = align
    return paragraph


def style_run(run, latin="Calibri", cs="Simplified Arabic", size=12, bold=None,
              italic=None, color=None):
    run.font.name = latin
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), cs)
    rFonts.set(qn("w:eastAsia"), cs)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szCs)
    rtl = OxmlElement("w:rtl")
    rPr.append(rtl)
    if ARABIC_RE.search(run.text or ""):
        lang = OxmlElement("w:lang")
        lang.set(qn("w:val"), "ar-EG")
        rPr.append(lang)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def set_style_cs(style, cs_font, latin_font, size, bold=False, color=None):
    style.font.name = latin_font
    style.font.size = Pt(size)
    style.font.bold = bold
    if color:
        style.font.color.rgb = RGBColor.from_string(color)
    style_el = style.element
    rPr = style_el.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        style_el.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), cs_font)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szCs)
    pPr = style_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        style_el.insert(0, pPr)
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)


def add_field_paragraph(doc, instr, style_name="Normal", size=12, cs="Simplified Arabic"):
    p = doc.add_paragraph(style=style_name)
    set_par_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), instr)
    run_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size * 2)))
    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), str(int(size * 2)))
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri"); rFonts.set(qn("w:cs"), cs)
    rPr.append(rFonts); rPr.append(sz); rPr.append(szCs)
    run_el.append(rPr)
    fld.append(run_el)
    p._p.append(fld)
    return p


def add_page_number(paragraph):
    def field_run(kind, text=None):
        r = paragraph.add_run()
        if kind:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), kind)
            r._r.append(el)
        if text:
            instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
            instr.text = text
            r._r.append(instr)
        return r

    field_run("begin")
    field_run(None, " PAGE ")
    field_run("end")


def shade_cell(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trPr.append(el)


def format_number(text):
    t = text.strip().replace("٬", "")
    if NUMERIC_RE.match(t):
        plain = t.replace(",", "")
        neg = plain.startswith("-")
        plain = plain.lstrip("-")
        if "." in plain:
            whole, frac = plain.split(".", 1)
        else:
            whole, frac = plain, ""
        grouped = f"{int(whole):,}" if whole.isdigit() else whole
        return ("-" if neg else "") + grouped + (f".{frac}" if frac else "")
    return text


def words_of(texts):
    tokens = re.findall(r"\S+", " ".join(texts))
    # Normalize thousands separators so 850000 == 850,000 for fingerprint parity
    return [re.sub(r"(?<=\d),(?=\d)", "", t) for t in tokens]


# ---------------------------------------------------------------------------
# Classification
# ---------------------------------------------------------------------------

def classify(paragraph):
    text = paragraph.text.strip()
    if not text:
        return "empty", 0
    style_name = (paragraph.style.name or "") if paragraph.style else ""
    low = style_name.lower()
    if "title" in low:
        return "title", 0
    m = re.match(r"heading\s*([1-6])", low)
    if m:
        return "heading", min(int(m.group(1)), 3)
    if low.startswith("list") or BULLET_PREFIX_RE.match(text):
        return "list", 0
    sizes = [r.font.size.pt for r in paragraph.runs if r.font.size]
    bold = any(r.bold for r in paragraph.runs)
    max_size = max(sizes) if sizes else 0
    num = NUM_OUTLINE_RE.match(text)
    word = OUTLINE_WORD_RE.match(text)
    if bold and (num or word):
        depth = (num.group(1).count(".") + 1) if num else 1
        return "heading", min(depth, 3)
    if bold and max_size >= 16 and len(text) <= 100:
        return "heading", 1
    if bold and max_size >= 13 and len(text) <= 100:
        return "heading", 2
    if bold and max_size >= 12 and len(text) <= 70 and not text.endswith((".", "،", ",")):
        return "heading", 3
    return "body", 0


def iter_blocks(doc):
    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            yield "p", Paragraph(child, doc)
        elif tag == "tbl":
            yield "tbl", Table(child, doc)


def source_words(doc):
    texts = []
    for kind, block in iter_blocks(doc):
        if kind == "p":
            t = BULLET_PREFIX_RE.sub("", block.text.strip())
            if t:
                texts.append(t)
        else:
            for row in block.rows:
                for cell in row.cells:
                    t = cell.text.strip()
                    if t:
                        texts.append(t)
    return words_of(texts)


# ---------------------------------------------------------------------------
# Rebuild
# ---------------------------------------------------------------------------

def rebuild_table(src_table, doc, opts):
    rows_text = [[cell.text.strip() for cell in row.cells] for row in src_table.rows]
    if not rows_text:
        return
    ncols = max(len(r) for r in rows_text)
    table = doc.add_table(rows=len(rows_text), cols=ncols)
    table.style = "Table Grid"
    table.autofit = True
    for r_i, row_texts in enumerate(rows_text):
        row = table.rows[r_i]
        if r_i == 0:
            set_repeat_header(row)
        for c_i in range(ncols):
            cell = row.cells[c_i]
            raw = row_texts[c_i] if c_i < len(row_texts) else ""
            text = format_number(raw)
            cell.text = ""
            p = cell.paragraphs[0]
            set_par_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
            run = p.add_run(text)
            if r_i == 0:
                style_run(run, opts["latin"], opts["cs"], 11, bold=True, color="FFFFFF")
                shade_cell(cell, HEADING_COLOR)
            else:
                style_run(run, opts["latin"], opts["cs"], 11)


def rebuild_paragraph(src_p, kind, level, doc, opts):
    text = BULLET_PREFIX_RE.sub("", src_p.text.strip()) if kind == "list" else src_p.text.strip()
    if kind == "heading":
        p = doc.add_paragraph(style=f"Heading {level}")
        set_par_rtl(p)
        run = p.add_run(text)
        style_run(run, opts["latin"], opts["cs"], {1: opts["h1"], 2: opts["h2"], 3: opts["h3"]}[level], bold=True, color=HEADING_COLOR)
        return p
    if kind == "title":
        p = doc.add_paragraph(style="Title")
        set_par_rtl(p, WD_ALIGN_PARAGRAPH.CENTER)
        run = p.add_run(text)
        style_run(run, opts["latin"], opts["cs"], opts["title_size"], bold=True, color=HEADING_COLOR)
        return p
    if kind == "list":
        try:
            p = doc.add_paragraph(style="List Bullet")
        except KeyError:
            p = doc.add_paragraph()
        set_par_rtl(p)
        p.paragraph_format.space_after = Pt(3)
        for src_run in src_p.runs:
            t = BULLET_PREFIX_RE.sub("", src_run.text) if src_run == src_p.runs[0] else src_run.text
            if not t:
                continue
            run = p.add_run(t)
            style_run(run, opts["latin"], opts["cs"], opts["body_size"], bold=bool(src_run.bold), italic=bool(src_run.italic))
        return p
    # body
    p = doc.add_paragraph(style="Normal")
    set_par_rtl(p, WD_ALIGN_PARAGRAPH.JUSTIFY)
    p.paragraph_format.space_after = Pt(6)
    for src_run in src_p.runs:
        if not src_run.text:
            continue
        run = p.add_run(src_run.text)
        style_run(run, opts["latin"], opts["cs"], opts["body_size"], bold=bool(src_run.bold), italic=bool(src_run.italic))
        if src_run.underline:
            run.underline = True
    return p


def configure_styles(doc, opts):
    normal = doc.styles["Normal"]
    set_style_cs(normal, opts["cs"], opts["latin"], opts["body_size"])
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)
    for name, size in (("Title", opts["title_size"]), ("Heading 1", opts["h1"]),
                       ("Heading 2", opts["h2"]), ("Heading 3", opts["h3"])):
        try:
            st = doc.styles[name]
        except KeyError:
            continue
        set_style_cs(st, opts["cs"], opts["latin"], size, bold=True, color=HEADING_COLOR)
        st.paragraph_format.space_before = Pt(14 if name != "Title" else 0)
        st.paragraph_format.space_after = Pt(6)
        st.paragraph_format.keep_with_next = True


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Rebuild a messy .docx into a unified-style document.")
    parser.add_argument("source", help="Source .docx")
    parser.add_argument("--out", required=True, help="Output .docx path")
    parser.add_argument("--report", default=None, help="JSON report path (default: <out>.report.json)")
    parser.add_argument("--toc", choices=("auto", "yes", "no"), default="auto")
    parser.add_argument("--header", default="", help="Header text (usually organisation name)")
    parser.add_argument("--footer-text", default="", help="Static text before the page number")
    parser.add_argument("--no-page-numbers", action="store_true")
    parser.add_argument("--mirror-margins", action="store_true", help="Mirror margins for binding")
    parser.add_argument("--latin-font", default="Calibri")
    parser.add_argument("--ar-font", default="Simplified Arabic")
    parser.add_argument("--body-size", type=float, default=12)
    parser.add_argument("--h1-size", type=float, default=18)
    parser.add_argument("--h2-size", type=float, default=15)
    parser.add_argument("--h3-size", type=float, default=13)
    parser.add_argument("--title-size", type=float, default=22)
    parser.add_argument("--title", default="", help="Core document title metadata")
    args = parser.parse_args(argv)

    src_path = Path(args.source)
    if not src_path.is_file() or src_path.suffix.lower() != ".docx":
        print(f"error: source must be an existing .docx: {src_path}", file=sys.stderr)
        return 2
    try:
        src = Document(str(src_path))
    except Exception as exc:
        print(f"error: cannot read {src_path}: {exc}", file=sys.stderr)
        return 2

    opts = {
        "latin": args.latin_font, "cs": args.ar_font,
        "body_size": args.body_size, "h1": args.h1_size, "h2": args.h2_size,
        "h3": args.h3_size, "title_size": args.title_size,
    }

    blocks = list(iter_blocks(src))
    classified = []
    histogram = Counter()
    headings = 0
    for kind, block in blocks:
        if kind == "tbl":
            classified.append((kind, block, 0))
            histogram["table"] += 1
            continue
        cls, level = classify(block)
        key = cls if cls != "heading" else f"heading{level}"
        histogram[key] += 1
        if cls == "heading":
            headings += 1
        classified.append((cls, block, level))

    doc = Document()
    configure_styles(doc, opts)

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    if args.header:
        hp = section.header.paragraphs[0]
        set_par_rtl(hp, WD_ALIGN_PARAGRAPH.RIGHT)
        hr = hp.add_run(args.header)
        style_run(hr, opts["latin"], opts["cs"], 10, color="595959")
    if not args.no_page_numbers:
        fp = section.footer.paragraphs[0]
        set_par_rtl(fp, WD_ALIGN_PARAGRAPH.CENTER)
        if args.footer_text:
            fr = fp.add_run(args.footer_text + " ")
            style_run(fr, opts["latin"], opts["cs"], 10, color="595959")
        add_page_number(fp)

    want_toc = args.toc == "yes" or (args.toc == "auto" and headings >= 2)
    if want_toc:
        tp = doc.add_paragraph(style="Heading 1")
        set_par_rtl(tp)
        tr = tp.add_run("الفهرس")
        style_run(tr, opts["latin"], opts["cs"], opts["h1"], bold=True, color=HEADING_COLOR)
        add_field_paragraph(doc, ' TOC \\o "1-3" \\h \\z \\u ', cs=opts["cs"])

    for cls, block, level in classified:
        if cls == "empty":
            continue
        if cls == "tbl":
            rebuild_table(block, doc, opts)
        else:
            rebuild_paragraph(block, cls, level, doc, opts)

    settings = doc.settings.element
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings.append(upd)
    if args.mirror_margins:
        settings.append(OxmlElement("w:mirrorMargins"))
    if args.title:
        doc.core_properties.title = args.title

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))

    # Fingerprint: ordered words must match (headers/footers/TOC field excluded by design;
    # the inserted TOC heading "الفهرس" is a navigation aid, not content, so it is excluded)
    before = source_words(src)
    after = source_words(Document(str(out_path)))
    if want_toc and after[:1] == ["الفهرس"]:
        after = after[1:]
    match = before == after
    report = {
        "source": str(src_path),
        "output": str(out_path),
        "fingerprint_match": match,
        "words_before": len(before),
        "words_after": len(after),
        "classification": dict(sorted(histogram.items())),
        "headings_detected": headings,
        "toc_inserted": want_toc,
        "notes": [
            "Source headers/footers were rebuilt from flags, not copied.",
            "Images, text boxes, footnotes and comments are not carried over (v1).",
        ],
    }
    if not match:
        before_c, after_c = Counter(before), Counter(after)
        report["missing_words"] = list((before_c - after_c).elements())[:20]
        report["extra_words"] = list((after_c - before_c).elements())[:20]

    report_path = Path(args.report) if args.report else out_path.with_suffix(".report.json")
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"reformatted: {src_path.name} -> {out_path} | headings={headings} "
          f"tables={histogram.get('table', 0)} fingerprint={'PASS' if match else 'FAIL'} "
          f"({len(before)} words) report={report_path}")
    return 0 if match else 1


if __name__ == "__main__":
    sys.exit(main())
