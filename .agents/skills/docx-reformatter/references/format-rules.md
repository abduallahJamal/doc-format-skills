# Format Rules — Classification Heuristics & Defaults

Read this when a heading/body classification looks wrong (Gate R2).

## 1. Paragraph Classification (first match wins)

| Priority | Signal | Class |
| :--- | :--- | :--- |
| 1 | Style name contains `Title` | Title |
| 2 | Style `Heading 1..6` | H1..H3 (4–6 collapse to H3) |
| 3 | Style starts with `List`, or text starts with `•`/`-`/`*`/`·` bullet | List |
| 4 | Numbered outline pattern (`1.` `1.2.` `1.2.3.` or `الفصل/الباب/القسم/المبحث ...`) **and** bold | H by depth (dots+1, capped 3) |
| 5 | Bold, max run size ≥ 16 pt, ≤100 chars | H1 |
| 6 | Bold, max run size ≥ 13 pt, ≤100 chars | H2 |
| 7 | Bold, max run size ≥ 12 pt, ≤70 chars, does not end with `.`/`،`/`,` | H3 |
| 8 | Everything else | Body |

Notes:

- Run sizes come from the source file. A heading typed at default size with only bold falls to Body (rule 7 needs ≥12 pt) — that is deliberate: bold body lead-ins are common and must not become navigation headings.
- Bullet prefixes (`• ` etc.) are stripped; the rebuilt paragraph uses Word's real `List Bullet` style.
- Empty paragraphs are dropped and counted in the report.

## 2. Typography Defaults

| Element | Default |
| :--- | :--- |
| Page | A4, portrait; top/bottom 2.0 cm, sides 2.2 cm |
| Latin font | Calibri |
| Arabic (complex script) font | Simplified Arabic (`--ar-font Arial` fallback for viewers without it) |
| Body | 12 pt, line spacing 1.15, space after 6 pt, justified |
| Title / H1 / H2 / H3 | 22 / 18 / 15 / 13 pt, bold, navy `1F3864` |
| Header | 10 pt grey, right-aligned (RTL) |
| Footer | Centered page-number field |

Every paragraph gets `w:bidi` and every run gets `w:cs` font + `w:szCs`, so Arabic text is first-class, not an afterthought in LTR runs.

## 3. Tables

- Rebuilt with Word's `Table Grid` style; first source row becomes the header row: navy shading `1F3864`, white bold text, `tblHeader` repeat on every page.
- Cell paragraphs are RTL; numeric cells are re-formatted with thousands separators (`850000` → `850,000`).
- Column widths: autofit (equal). Width-critical tables belong in `tender-booklet`.

## 4. Explicitly Not Carried Over (v1)

Source headers/footers (rebuilt from flags), images, text boxes, footnotes/endnotes, tracked changes, comments. The fingerprint (R1) compares paragraph + table-cell words only — if real words hide in a text box, R1 fails loudly instead of losing them silently, and the report says why.
