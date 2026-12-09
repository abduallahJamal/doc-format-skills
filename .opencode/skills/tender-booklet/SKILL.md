---
name: tender-booklet
description: "Assemble a tender/offer booklet .docx from a manifest JSON: cover page, auto TOC with real page numbers, sections with mixed portrait/landscape orientation, per-section headers/footers with page numbers, and formatted price tables with computed totals. Use when asked to اجمع كتيب مناقصة, رتب العرض في ملف واحد منسق, اعمل عرض فني ومالي, or build a professional tender submission booklet."
---

# `tender-booklet` — Tender & Offer Booklets That Look Like the Money

**A booklet wins on structure before price: cover, contents with real page numbers, numbered sections, landscape pages only where wide tables need them, and totals that add up — computed by the script, never typed by hand.**

This skill assembles the final submission document from a manifest: your content (paragraphs and tables per section) in, one print-ready `.docx` out. It is the typesetting counterpart to `doc-pack-audit` — audit the pack first, then bind it beautifully.

## 1. When to Use / When Not

| Situation | Use this skill? |
| :--- | :--- |
| Build one tender/offer booklet from structured sections + price tables | **Yes** — core case |
| Fix formatting inside one existing messy file | No — use `docx-reformatter` |
| Generate a single official letter/memo | No — use `official-docs` |
| Verify the underlying pack documents agree | No — run `doc-pack-audit` first, then bind here |

## 2. Manifest Contract

One JSON file drives everything (full schema: [`references/manifest-schema.md`](references/manifest-schema.md); starter: `examples/tender-manifest.json` in the suite root):

- Top level: `title` (required), `organization`, `subtitle`, `client`, `date`, `header_text`
- `sections[]`: `title` (required), `orientation` (`portrait`|`landscape`, default portrait), `paragraphs[]`, `tables[]`
- `tables[]`: `caption`, `headers[]` (required), `rows[]`, optional `total` — `{label, column (0-based), currency}` computes the sum, or `{label, value}` states it

Totals are **computed from the rows** and formatted (`850000 → 850,000`). If you state a total manually, the script still checks it against the rows and fails loudly on mismatch — a booklet whose arithmetic disagrees with itself loses before it is read.

## 3. Procedure

1. **Audit first** (if the content comes from real pack documents): run `doc-pack-audit` on the source files so the booklet binds consistent data.
2. **Write the manifest** — content only; layout is the script's job. Keep `orientation: landscape` exclusively for sections whose tables are wide.
3. **Build:**
   ```bash
   python3 skills/tender-booklet/scripts/build_booklet.py \
     --manifest tender-manifest.json --out tender-booklet.docx
   ```
4. **Open once in Word/LibreOffice** so TOC/page-number fields refresh (file sets `updateFields`), then print-preview: cover → contents → sections in order, landscape pages rotated correctly, no orphan headings.
5. **Deliver** the `.docx` + manifest used + the printed computed totals quoted back (they are the numbers the client will check first).

### Layout defaults

- Cover: organization, title (26 pt navy), rule, subtitle, client/date meta table
- Contents page: `الفهرس` + auto TOC field (`1–3` levels)
- Sections: `Heading 1` titles starting on fresh pages; orientation switches create real Word sections with unlinked headers (`header_text`) and centered page-number footers
- Tables: `Table Grid`, navy shaded repeating headers, RTL cells, thousands separators, total row shaded + bold

## 4. Report Contract (Final Message Must Contain)

- Output `.docx` path + manifest path; section count with each section's orientation
- Every computed total with its column label and formatted value
- Disclosure: TOC/page numbers are fields — they materialize on first open in Word (updateFields set); a PDF export must happen after that first open

## 5. Failure Modes

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| Exit `2`: manifest invalid | Missing `title`/`sections`/section title, bad orientation | Script names the field; fix the JSON, not the output |
| Exit `2`: stated total ≠ computed sum | Manual total disagrees with rows | Trust the rows: switch to `{label, column}` computed form or correct the rows |
| TOC shows one line / wrong pages | Fields not yet updated by viewer | Open in Word/LibreOffice once; file sets `updateFields` |
| Landscape page prints portrait | Printer driver ignores section orientation | Check section setup in Word; export PDF from Word after field update |
| Table breaks without header | Header repeat requires Word rendering | `tblHeader` is set; minimal renderers may ignore it — verify in Word |
| `docx` module missing | python-docx not installed | `pip install -r requirements.txt` |
