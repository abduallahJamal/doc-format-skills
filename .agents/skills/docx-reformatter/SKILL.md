---
name: docx-reformatter
description: "Reformat a messy existing Word .docx into a clean unified-style document: real Heading styles, Arabic RTL fonts, rebuilt tables with repeating headers, auto TOC field, header/footer and page numbers, with a word-for-word content fingerprint proving nothing was lost. Use when asked to نسق ملف وورد, ظبط تنسيق المستند, رتب الملف ده, اعمل فهرس للملف, or clean up this Word document's formatting."
---

# `docx-reformatter` — Messy Word In, Unified Document Out

**Never lose a word: the rebuilt file must pass the content fingerprint (same ordered words before/after) or the run is a failure, not a deliverable. Formatting changes are unlimited; content changes are zero.**

Client Word files arrive chaotic: hand-sized fonts pretending to be headings, tables that break across pages without repeating headers, no page numbers, mixed Arabic/Latin runs. This skill rebuilds such a file into one coherent style system — and proves with a fingerprint report that the rebuild touched layout only.

## 1. When to Use / When Not

| Situation | Use this skill? |
| :--- | :--- |
| Existing `.docx` with chaotic formatting that must become presentable | **Yes** — this is the core case |
| Create a brand-new letter/memo from structured data | No — use `official-docs` |
| Assemble a multi-section tender/offer booklet | No — use `tender-booklet` |
| Audit whether a pack of files agrees with each other | No — use `doc-pack-audit` (consistency, not beauty) |
| `.doc` legacy, PDF-only, or scanned input | No — convert/OCR first; this skill reads `.docx` only |

## 2. The Reformat Gates (R1–R5)

| Gate | Check | Engine |
| :--- | :--- | :--- |
| `R1` | Content fingerprint: ordered word sequence identical before/after rebuild | `reformat_docx.py` (exit `1` on mismatch) |
| `R2` | Heading classification: source styles, sizes, bold and numbering patterns mapped to real `Heading 1–3` / `Title` | `reformat_docx.py` + [`references/format-rules.md`](references/format-rules.md) |
| `R3` | Tables rebuilt: `Table Grid`, shaded repeating header row, RTL paragraphs, thousands separators normalized | `reformat_docx.py` |
| `R4` | Navigation aids: auto TOC field (when ≥2 headings), header text, footer page-number field, optional mirror margins | `reformat_docx.py` |
| `R5` | Honesty report: classification histogram, what was dropped (source headers/footers, manual spacing), fingerprint verdict | Report contract (§4) |

## 3. Procedure

1. **Inspect before reformatting.** Run once with defaults on a copy, read the JSON report's classification histogram. If headings were misclassified (e.g. a bold slogan became Heading 1), adjust `--body-size/--h1-size` thresholds are fixed — instead fix the *source* emphasis or accept list-body mapping and say so in the report. Never hand-edit the output `.docx` afterwards; re-run.
2. **Run the reformatter:**
   ```bash
   python3 skills/docx-reformatter/scripts/reformat_docx.py messy.docx \
     --out clean.docx --toc auto --header "شركة النور للتجارة" \
     --ar-font "Simplified Arabic" --body-size 12 --report clean.report.json
   ```
   Exit codes: `0` rebuilt + fingerprint match, `1` fingerprint mismatch (do not deliver), `2` unreadable input.
3. **Verify R1 yourself** — reopen `clean.docx`, confirm the report `fingerprint_match: true`. Spot-check 3 random source sentences exist verbatim in the output.
4. **Update fields:** the TOC field and page numbers are Word fields; Word/LibreOffice refresh them on open (the file sets `updateFields`). If the recipient will only view PDF, convert after opening once in Word — never ship a PDF rendered before the first field update.
5. **Deliver** the `.docx`, the report, and a 3-line summary (headings found, tables rebuilt, fingerprint verdict).

### Defaults (override only on request)

- Page: A4 portrait, margins 2.0 cm top/bottom, 2.2 cm sides; `--mirror-margins` for bound documents
- Fonts: Latin `Calibri`, Arabic complex-script `Simplified Arabic`; body 12 pt, H1 18, H2 15, H3 13, Title 22
- Headings color: navy `1F3864`; TOC inserted when ≥2 headings detected (`--toc auto|yes|no`)
- Lists in source: rendered with the `List Bullet` style when the source style/bullet prefix says list; otherwise body text (see format-rules)

## 4. Report Contract (Final Message Must Contain)

- Output path + report path; fingerprint verdict (`R1 PASS/FAIL` with word counts)
- Classification counts: Title/H1/H2/H3/List/Body paragraphs, tables rebuilt, empty paragraphs dropped
- Every classification you doubt (borderline headings) named by its text — the user may disagree with heuristics
- What was **not** carried over: source headers/footers/images styling (images are dropped in v1 — say so plainly if the source had any), text boxes, footnotes/endnotes

## 5. Failure Modes

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| Exit `1`, fingerprint mismatch | A text box / field / footnote held real words the reader cannot see | Report the missing words; they live outside paragraphs — manual migration needed, do not force-deliver |
| Headings not detected | Source “headings” are images or unbolded large text in body style | Lower risk: re-run after marking them bold in source, or accept body mapping and disclose |
| TOC page numbers show `1` everywhere | Viewer has not updated fields yet | Open in Word/LibreOffice once (file sets `updateFields`); re-save; then convert to PDF if needed |
| Arabic shows left-aligned or wrong glyphs | Source runs lacked complex-script fonts | Script sets `w:cs` fonts + `w:bidi` on every paragraph; if a viewer still misrenders, the viewer lacks the Arabic font — fall back `--ar-font Arial` |
| Table columns cramped | Unequal source column widths were not preserved | v1 uses autofit equal widths; encode width-critical tables in `tender-booklet` instead |
| `docx` module missing | python-docx not installed | `pip install -r requirements.txt` (suite requirement) |
