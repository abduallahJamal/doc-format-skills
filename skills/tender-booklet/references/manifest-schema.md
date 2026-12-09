# Tender Booklet Manifest Schema

Read this when writing or debugging a manifest JSON.

## 1. Top Level

| Field | Required | Meaning |
| :--- | :--- | :--- |
| `title` | ✅ | Cover title (26 pt navy, centered). Also the document core title. |
| `organization` | — | Cover top line + core author; shown in cover meta as `مقدم من:` |
| `subtitle` | — | Cover second line under the title |
| `client` | — | Cover meta `العميل:` |
| `date` | — | Cover meta `التاريخ:` — printed verbatim, never generated |
| `header_text` | — | Per-section running header; defaults to `title` |

## 2. Sections

```json
{
  "title": "ثالثاً: العرض المالي",
  "orientation": "landscape",
  "paragraphs": ["..."],
  "tables": [ { "caption": "...", "headers": ["..."], "rows": [["..."]], "total": { ... } } ]
}
```

| Field | Default | Rules |
| :--- | :--- | :--- |
| `title` | required | Rendered as `Heading 1`, starts on a fresh page |
| `orientation` | `portrait` | `portrait` or `landscape`. A change creates a real Word section (new page, swapped page size, unlinked header/footer). Use landscape only for wide tables. |
| `paragraphs` | `[]` | Justified RTL body paragraphs, in order, before tables |
| `tables` | `[]` | Rendered after paragraphs, in array order |

## 3. Tables & Totals

| Field | Meaning |
| :--- | :--- |
| `caption` | Bold line above the table (optional) |
| `headers` | Required. First row: navy shading, white bold, repeats on every printed page (`tblHeader`) |
| `rows` | String cells. Pure numbers are re-formatted with thousands separators (`850000` → `850,000`) |
| `total.label` | Label placed in the total row's first cell |
| `total.column` | **Computed form:** 0-based column index to sum over `rows`. Script sums, formats, and appends the total row (shaded, bold). |
| `total.value` | **Stated form:** explicit total. Script *also* sums `total.column` when present and fails (exit 2) if your stated value disagrees — arithmetic you cannot defend does not ship. |
| `total.currency` | Optional suffix on the total cell, e.g. `جنيه` |

## 4. Page Furniture

- Cover page → contents page (`الفهرس` + TOC field levels 1–3) → sections.
- Every section (including orientation variants) gets its own unlinked header (`header_text`, right-aligned, grey) and centered page-number footer.
- The file sets Word `updateFields`: TOC page numbers materialize on first open in Word/LibreOffice. Export to PDF only after that first open.
