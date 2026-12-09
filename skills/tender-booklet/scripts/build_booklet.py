#!/usr/bin/env python3
"""tender-booklet: assemble a tender/offer booklet .docx from a manifest JSON.

Cover page, contents page (auto TOC field), sections with mixed
portrait/landscape orientation (real Word sections), per-section headers and
page-number footers, formatted tables with computed totals. Computed totals
are summed from the rows; a manually stated total that disagrees with the
rows fails the run (exit 2) instead of shipping bad arithmetic.

Requires python-docx. Exit codes: 0 = built, 2 = invalid manifest / total mismatch.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

try:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Mm, Pt, RGBColor
except ImportError:
    print("error: python-docx is required -> pip install -r requirements.txt", file=sys.stderr)
    sys.exit(2)

NAVY = "1F3864"
TOTAL_SHADE = "D9E2F3"
GREY = "595959"
NUMERIC_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})+(?:\.\d+)?$|^-?\d+(?:\.\d+)?$")


# ---------------------------------------------------------------------------
# Helpers (RTL + cs fonts), mirrored from sibling skills by design:
# each skill CLI must run standalone when copied alone into a harness.
# ---------------------------------------------------------------------------

def set_rtl(paragraph, align=None):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    pPr.append(bidi)
    if align is not None:
        paragraph.alignment = align
    return paragraph


def add_run(paragraph, text, cs="Simplified Arabic", size=12, bold=False, color=None):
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


def para(doc, text="", align=WD_ALIGN_PARAGRAPH.JUSTIFY, size=12, bold=False,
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
    for k, v in (("val", "single"), ("sz", "12"), ("space", "4"), ("color", NAVY)):
        bottom.set(qn(f"w:{k}"), v)
    pBdr.append(bottom)
    pPr.append(pBdr)
    return paragraph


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


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil"); el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0"); el.set(qn("w:color"), "auto")
        borders.append(el)
    tblPr.append(borders)


def format_number(text):
    t = str(text).strip().replace("٬", "")
    if NUMERIC_RE.match(t):
        plain = t.replace(",", "")
        neg = plain.startswith("-")
        plain = plain.lstrip("-")
        whole, dot, frac = plain.partition(".")
        grouped = f"{int(whole):,}" if whole.isdigit() else whole
        return ("-" if neg else "") + grouped + (f".{frac}" if dot else "")
    return str(text)


def parse_number(text):
    t = str(text).strip().replace(",", "").replace("٬", "").replace(" ", "")
    try:
        return Decimal(t)
    except InvalidOperation:
        return None


def fmt_decimal(value: Decimal) -> str:
    if value == value.to_integral_value():
        return f"{int(value):,}"
    return format(value.normalize(), ",")


def add_toc_field(doc, cs="Simplified Arabic"):
    p = doc.add_paragraph()
    set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), ' TOC \\o "1-3" \\h \\z \\u ')
    run_el = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Calibri"); rFonts.set(qn("w:hAnsi"), "Calibri"); rFonts.set(qn("w:cs"), cs)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), "24")
    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), "24")
    rPr.append(rFonts); rPr.append(sz); rPr.append(szCs)
    run_el.append(rPr)
    fld.append(run_el)
    p._p.append(fld)
    return p


def add_page_number(paragraph):
    for kind, txt in (("begin", None), (None, " PAGE "), ("end", None)):
        r = paragraph.add_run()
        if kind:
            el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), kind)
            r._r.append(el)
        if txt:
            instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve")
            instr.text = txt
            r._r.append(instr)


def configure_section(section, orientation, header_text, cs):
    if orientation == "landscape":
        section.page_width = Mm(297)
        section.page_height = Mm(210)
    else:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)
    section.header.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    set_rtl(hp, WD_ALIGN_PARAGRAPH.RIGHT)
    add_run(hp, header_text, cs=cs, size=10, color=GREY)
    section.footer.is_linked_to_previous = False
    fp = section.footer.paragraphs[0]
    set_rtl(fp, WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number(fp)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------

def build_table(doc, spec, cs, totals_out):
    headers = spec.get("headers") or []
    rows = spec.get("rows") or []
    ncols = len(headers)
    total_spec = spec.get("total")

    computed = None
    if total_spec and "column" in total_spec:
        col = int(total_spec["column"])
        acc = Decimal("0")
        for row in rows:
            if col < len(row):
                val = parse_number(row[col])
                if val is not None:
                    acc += val
        computed = acc
    if total_spec and "value" in total_spec and computed is not None:
        stated = parse_number(total_spec["value"])
        if stated is None or abs(stated - computed) > Decimal("0.5"):
            raise ValueError(
                f"stated total {total_spec['value']!r} != computed sum {computed} "
                f"for table {spec.get('caption', headers)}"
            )

    if spec.get("caption"):
        para(doc, spec["caption"], bold=True, space_before=8, cs=cs)

    table = doc.add_table(rows=1 + len(rows) + (1 if total_spec else 0), cols=ncols)
    table.style = "Table Grid"
    table.autofit = True

    header_row = table.rows[0]
    set_repeat_header(header_row)
    for j, h in enumerate(headers):
        cell = header_row.cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
        add_run(p, str(h), cs=cs, size=11, bold=True, color="FFFFFF")
        shade_cell(cell, NAVY)

    for i, row in enumerate(rows, start=1):
        for j in range(ncols):
            cell = table.rows[i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
            add_run(p, format_number(row[j]) if j < len(row) else "", cs=cs, size=11)

    if total_spec:
        col = int(total_spec.get("column", ncols - 1))
        value = computed if computed is not None else parse_number(total_spec.get("value", ""))
        value_text = fmt_decimal(value) if value is not None else str(total_spec.get("value", ""))
        if total_spec.get("currency"):
            value_text += f" {total_spec['currency']}"
        r_i = len(rows) + 1
        for j in range(ncols):
            cell = table.rows[r_i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            set_rtl(p, WD_ALIGN_PARAGRAPH.RIGHT)
            text = ""
            if j == 0:
                text = str(total_spec.get("label", "الإجمالي"))
            elif j == col:
                text = value_text
            add_run(p, text, cs=cs, size=11, bold=True)
            shade_cell(cell, TOTAL_SHADE)
        totals_out.append({"label": total_spec.get("label", "الإجمالي"), "value": value_text,
                           "table": spec.get("caption", "")})

    doc.add_paragraph()


# ---------------------------------------------------------------------------
# Manifest validation + build
# ---------------------------------------------------------------------------

def validate_manifest(data):
    if not isinstance(data, dict):
        return ["manifest must be a JSON object"]
    errors = []
    if not data.get("title"):
        errors.append("title is required")
    sections = data.get("sections")
    if not isinstance(sections, list) or not sections:
        errors.append("sections must be a non-empty list")
        return errors
    for i, sec in enumerate(sections, start=1):
        if not sec.get("title"):
            errors.append(f"sections[{i}].title is required")
        if sec.get("orientation", "portrait") not in ("portrait", "landscape"):
            errors.append(f"sections[{i}].orientation must be portrait|landscape")
        for j, table in enumerate(sec.get("tables", []), start=1):
            if not table.get("headers"):
                errors.append(f"sections[{i}].tables[{j}].headers is required")
    return errors


def build(data, cs="Simplified Arabic"):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(12)
    n_rPr = normal.element.find(qn("w:rPr"))
    if n_rPr is None:
        n_rPr = OxmlElement("w:rPr"); normal.element.append(n_rPr)
    rFonts = n_rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts"); n_rPr.append(rFonts)
    rFonts.set(qn("w:cs"), cs)
    szCs = OxmlElement("w:szCs"); szCs.set(qn("w:val"), "24"); n_rPr.append(szCs)
    n_rPr.append(OxmlElement("w:rtl"))
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)
    try:
        h1 = doc.styles["Heading 1"]
        h1.font.color.rgb = RGBColor.from_string(NAVY)
        h1.font.bold = True
        h1.font.size = Pt(16)
    except KeyError:
        pass

    header_text = data.get("header_text") or data["title"]
    configure_section(doc.sections[0], "portrait", header_text, cs)

    # Cover
    if data.get("organization"):
        para(doc, data["organization"], align=WD_ALIGN_PARAGRAPH.CENTER, size=16,
             bold=True, color=NAVY, space_after=18, cs=cs)
    para(doc, "", space_after=36, cs=cs)
    para(doc, data["title"], align=WD_ALIGN_PARAGRAPH.CENTER, size=26, bold=True,
         color=NAVY, space_after=10, cs=cs)
    rule = para(doc, "", space_after=12, cs=cs)
    bottom_rule(rule)
    if data.get("subtitle"):
        para(doc, data["subtitle"], align=WD_ALIGN_PARAGRAPH.CENTER, size=14, cs=cs)
    meta_rows = []
    if data.get("client"):
        meta_rows.append(("العميل:", data["client"]))
    if data.get("organization"):
        meta_rows.append(("مقدم من:", data["organization"]))
    if data.get("date"):
        meta_rows.append(("التاريخ:", data["date"]))
    if meta_rows:
        para(doc, "", space_after=12, cs=cs)
        table = doc.add_table(rows=len(meta_rows), cols=2)
        remove_table_borders(table)
        for i, (label, value) in enumerate(meta_rows):
            lp = table.rows[i].cells[0].paragraphs[0]
            set_rtl(lp, WD_ALIGN_PARAGRAPH.RIGHT)
            add_run(lp, label, cs=cs, size=12, bold=True, color=NAVY)
            vp = table.rows[i].cells[1].paragraphs[0]
            set_rtl(vp, WD_ALIGN_PARAGRAPH.RIGHT)
            add_run(vp, value, cs=cs, size=12)
    page_break = doc.add_paragraph()
    page_break.add_run().add_break(WD_BREAK.PAGE)

    # Contents
    toc_head = doc.add_paragraph(style="Heading 1")
    set_rtl(toc_head)
    add_run(toc_head, "الفهرس", cs=cs, size=16, bold=True, color=NAVY)
    add_toc_field(doc, cs)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    totals: list[dict] = []
    current = "portrait"
    for idx, sec in enumerate(data["sections"]):
        orient = sec.get("orientation", "portrait")
        if idx > 0 and orient != current:
            new_section = doc.add_section(WD_SECTION.NEW_PAGE)
            configure_section(new_section, orient, header_text, cs)
            current = orient
            first_on_page = False
        else:
            first_on_page = True

        heading = doc.add_paragraph(style="Heading 1")
        set_rtl(heading)
        if first_on_page and idx > 0:
            heading.paragraph_format.page_break_before = True
        add_run(heading, sec["title"], cs=cs, size=16, bold=True, color=NAVY)

        for text in sec.get("paragraphs", []):
            para(doc, text, cs=cs)
        for table_spec in sec.get("tables", []):
            build_table(doc, table_spec, cs, totals)

    settings = doc.settings.element
    upd = OxmlElement("w:updateFields")
    upd.set(qn("w:val"), "true")
    settings.append(upd)

    doc.core_properties.title = data["title"]
    doc.core_properties.author = data.get("organization", "")
    return doc, totals


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="Assemble a tender/offer booklet from a manifest JSON.")
    parser.add_argument("--manifest", required=True, help="Manifest JSON file")
    parser.add_argument("--out", required=True, help="Output .docx path")
    parser.add_argument("--ar-font", default="Simplified Arabic")
    args = parser.parse_args(argv)

    manifest_path = Path(args.manifest)
    if not manifest_path.is_file():
        print(f"error: manifest not found: {manifest_path}", file=sys.stderr)
        return 2
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError) as exc:
        print(f"error: invalid JSON in {manifest_path}: {exc}", file=sys.stderr)
        return 2

    errors = validate_manifest(data)
    if errors:
        for err in errors:
            print(f"error: {err}", file=sys.stderr)
        return 2

    try:
        doc, totals = build(data, cs=args.ar_font)
    except ValueError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    out_path = Path(args.out)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    orient_summary = ", ".join(
        f"{s.get('title')}({s.get('orientation', 'portrait')})" for s in data["sections"]
    )
    print(f"booklet: {out_path} | sections: {orient_summary}")
    for t in totals:
        print(f"  total[{t['table']}] {t['label']} = {t['value']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
