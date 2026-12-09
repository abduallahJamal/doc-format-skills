#!/usr/bin/env python3
"""official-docs: generate print-ready official Arabic documents from data JSON.

Types: letter | memo | minutes | decision | statement.
Letterhead, meta block (إلى/من/الموضوع/المرجع/التاريخ), justified RTL body,
signature block, صورة إلى / المرفقات lists. Ref numbers and dates are printed
verbatim from the data — never invented.

Requires python-docx. Exit codes: 0 = generated, 2 = invalid/missing data.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Mm, Pt, RGBColor
except ImportError:
    print("error: python-docx is required -> pip install -r requirements.txt", file=sys.stderr)
    sys.exit(2)

TYPES = ("letter", "memo", "minutes", "decision", "statement")
TITLES = {"memo": "مذكرة داخلية", "minutes": "محضر اجتماع", "decision": "قرار", "statement": "إفادة"}
REQUIRED = {
    "letter": ["entity_name", "to", "subject", "ref_no", "date", "body", "signatory"],
    "memo": ["entity_name", "to", "from", "subject", "date", "body"],
    "minutes": ["entity_name", "subject", "date", "attendees", "decisions"],
    "decision": ["entity_name", "subject", "date", "preamble", "decides", "signatory"],
    "statement": ["entity_name", "subject", "date", "body", "signatory"],
}
NAVY = "1F3864"
GREY = "595959"


def set_rtl(paragraph, align=None):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)
    if align is not None:
        paragraph.alignment = align
    return paragraph


def add_run(paragraph, text, cs="Simplified Arabic", size=13, bold=False, color=None):
    run = paragraph.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    if bold:
        run.bold = True
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), cs)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szCs)
    rPr.append(OxmlElement("w:rtl"))
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def para(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=13, bold=False,
         space_after=6, space_before=0, color=None, style=None, cs="Simplified Arabic"):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    set_rtl(p, align)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    if text:
        add_run(p, text, cs=cs, size=size, bold=bold, color=color)
    return p


def bottom_rule(paragraph):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), NAVY)
    pBdr.append(bottom)
    pPr.append(pBdr)
    return paragraph


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tblPr.append(borders)


def meta_table(doc, rows, cs):
    table = doc.add_table(rows=len(rows), cols=2)
    remove_table_borders(table)
    for i, (label, value) in enumerate(rows):
        lp = table.rows[i].cells[0].paragraphs[0]
        set_rtl(lp, WD_ALIGN_PARAGRAPH.RIGHT)
        add_run(lp, label, cs=cs, size=12, bold=True, color=NAVY)
        vp = table.rows[i].cells[1].paragraphs[0]
        set_rtl(vp, WD_ALIGN_PARAGRAPH.RIGHT)
        add_run(vp, value, cs=cs, size=12, bold=(label == "الموضوع:"))
    for row in table.rows:
        row.cells[0].width = Cm(3.2)
        row.cells[1].width = Cm(13.5)
    doc.add_paragraph()  # spacer
    return table


def numbered(doc, items, cs):
    for i, item in enumerate(items, start=1):
        p = para(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=3, cs=cs)
        add_run(p, f"{i}. ", cs=cs, size=13)
        add_run(p, item, cs=cs, size=13)


def bulleted(doc, items, cs):
    for item in items:
        p = para(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=3, cs=cs)
        add_run(p, "• ", cs=cs, size=13)
        add_run(p, item, cs=cs, size=13)


def section_heading(doc, text, cs):
    p = doc.add_paragraph(style="Heading 2")
    set_rtl(p)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    add_run(p, text, cs=cs, size=15, bold=True, color=NAVY)
    return p


def build(data, opts):
    cs = opts["ar_font"]
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(13)
    n_rPr = normal.element.find(qn("w:rPr"))
    if n_rPr is None:
        n_rPr = OxmlElement("w:rPr")
        normal.element.append(n_rPr)
    rFonts = n_rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        n_rPr.append(rFonts)
    rFonts.set(qn("w:cs"), cs)
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), "26")
    n_rPr.append(szCs)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)

    for name in ("Heading 1", "Heading 2"):
        try:
            st = doc.styles[name]
            st.font.color.rgb = RGBColor.from_string(NAVY)
            st.font.bold = True
        except KeyError:
            pass

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    dtype = data["type"]

    # Letterhead
    if data.get("entity_name"):
        para(doc, data["entity_name"], align=WD_ALIGN_PARAGRAPH.CENTER, size=18,
             bold=True, space_after=2, cs=cs)
    if data.get("entity_sub"):
        para(doc, data["entity_sub"], align=WD_ALIGN_PARAGRAPH.CENTER, size=11,
             color=GREY, space_after=4, cs=cs)
    rule = para(doc, "", space_after=10, cs=cs)
    bottom_rule(rule)

    # Title (letter has none — its identity block is the meta table)
    if dtype in TITLES:
        para(doc, TITLES[dtype], align=WD_ALIGN_PARAGRAPH.CENTER, size=16,
             bold=True, space_after=10, color=NAVY, cs=cs)

    # Meta block
    meta = []
    if dtype in ("letter", "memo"):
        meta.append(("إلى:", data.get("to", "")))
    if dtype == "memo":
        meta.append(("من:", data.get("from", "")))
    meta.append(("الموضوع:", data.get("subject", "")))
    if data.get("ref_no"):
        meta.append(("المرجع:", data["ref_no"]))
    meta.append(("التاريخ:", data.get("date", "")))
    meta_table(doc, meta, cs)

    # Body per type
    if dtype in ("letter", "memo"):
        para(doc, data.get("greeting", "تحية طيبة وبعد،"), cs=cs)
        for text in data.get("body", []):
            para(doc, text, cs=cs)
        para(doc, data.get("closing", "وتفضلوا بقبول فائق الاحترام،"),
             space_before=6, cs=cs)
    elif dtype == "statement":
        for text in data.get("body", []):
            para(doc, text, cs=cs)
    elif dtype == "decision":
        for text in data.get("preamble", []):
            para(doc, text, cs=cs)
        para(doc, "يقرر ما يلي:", bold=True, space_before=6, cs=cs)
        numbered(doc, data.get("decides", []), cs)
    elif dtype == "minutes":
        section_heading(doc, "الحاضرون", cs)
        bulleted(doc, data.get("attendees", []), cs)
        if data.get("agenda"):
            section_heading(doc, "جدول الأعمال", cs)
            numbered(doc, data["agenda"], cs)
        section_heading(doc, "المناقشات والقرارات", cs)
        numbered(doc, data.get("decisions", []), cs)

    # Signature block (left-aligned in RTL layout)
    signatory = data.get("signatory") or {}
    if signatory:
        para(doc, "التوقيع:", align=WD_ALIGN_PARAGRAPH.LEFT, space_before=12, cs=cs)
        para(doc, signatory.get("name", ""), align=WD_ALIGN_PARAGRAPH.LEFT, bold=True,
             space_after=2, cs=cs)
        if signatory.get("title"):
            para(doc, signatory["title"], align=WD_ALIGN_PARAGRAPH.LEFT, space_after=2, cs=cs)

    if data.get("cc"):
        para(doc, "صورة إلى:", bold=True, space_before=12, cs=cs)
        numbered(doc, data["cc"], cs)
    if data.get("attachments"):
        para(doc, "المرفقات:", bold=True, space_before=8, cs=cs)
        numbered(doc, data["attachments"], cs)

    # Footer: entity name
    if data.get("entity_name"):
        fp = section.footer.paragraphs[0]
        set_rtl(fp, WD_ALIGN_PARAGRAPH.CENTER)
        add_run(fp, data["entity_name"], cs=cs, size=10, color=GREY)

    doc.core_properties.title = data.get("subject", "")
    doc.core_properties.author = data.get("entity_name", "")
    return doc


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Generate an official Arabic document from data JSON.")
    parser.add_argument("--data", required=True, help="Data JSON file")
    parser.add_argument("--out", required=True, help="Output .docx path")
    parser.add_argument("--type", choices=TYPES, default=None, help="Override data type")
    parser.add_argument("--to", default=None)
    parser.add_argument("--subject", default=None)
    parser.add_argument("--ref", default=None, help="Override ref_no")
    parser.add_argument("--date", default=None, help="Override date (printed verbatim)")
    parser.add_argument("--ar-font", default="Simplified Arabic")
    args = parser.parse_args(argv)

    data_path = Path(args.data)
    if not data_path.is_file():
        print(f"error: data file not found: {data_path}", file=sys.stderr)
        return 2
    try:
        data = json.loads(data_path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        print(f"error: invalid JSON in {data_path}: {exc}", file=sys.stderr)
        return 2

    if args.type:
        data["type"] = args.type
    for key, value in (("to", args.to), ("subject", args.subject),
                       ("ref_no", args.ref), ("date", args.date)):
        if value is not None:
            data[key] = value

    dtype = data.get("type")
    if dtype not in TYPES:
        print(f"error: type must be one of {TYPES}, got {dtype!r}", file=sys.stderr)
        return 2
    missing = [f for f in REQUIRED[dtype] if f not in data or data[f] in (None, "", [])]
    if missing:
        print(f"error: missing required field(s) for type '{dtype}': {', '.join(missing)}", file=sys.stderr)
        return 2
    if dtype in ("letter", "decision", "statement") and isinstance(data.get("signatory"), dict):
        sm = [k for k in ("name",) if not data["signatory"].get(k)]
        if sm:
            print(f"error: signatory missing: {', '.join(sm)}", file=sys.stderr)
            return 2

    doc = build(data, {"ar_font": args.ar_font})
    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    print(f"official[{dtype}]: {out_path} | subject={data.get('subject', '')!r} "
          f"ref={data.get('ref_no', '-')} date={data.get('date', '-')}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
