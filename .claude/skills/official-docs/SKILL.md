---
name: official-docs
description: "Generate print-ready official Arabic documents (letters, memos, minutes, decisions, statements) from a data JSON: entity letterhead, ref/date/subject meta block, justified RTL body, signature block, cc and attachments. Use when asked to اكتب خطاب رسمي, اعمل مذكرة داخلية, سجل محضر اجتماع, اصدر قرار إداري, اعمل إفادة, or produce an official letter/memo document."
---

# `official-docs` — Official Arabic Correspondence, Typeset

**A document is official only when its identifying block is complete and consistent: entity, addressee, subject, reference number and date must all be present and identical everywhere they appear. Never invent a ref number or date the user did not supply — omit the field and disclose the omission.**

This skill generates the five everyday instruments of Egyptian/Gulf official correspondence — letter, memo, minutes, decision, statement — as clean RTL `.docx` files from structured data, so formatting effort goes to zero and only wording remains human.

## 1. When to Use / When Not

| Situation | Use this skill? |
| :--- | :--- |
| New official letter/memo/minutes/decision/statement from data | **Yes** — core case |
| Fix formatting of an existing messy Word file | No — use `docx-reformatter` |
| Assemble a whole tender/offer booklet | No — use `tender-booklet` |
| Legal drafting (contracts with clauses/liability) | No — templates here cover correspondence, not contracts; do not present the output as legal advice |

## 2. Document Types & Required Data

| Type | Arabic title | Required fields (beyond `type`) |
| :--- | :--- | :--- |
| `letter` | خطاب رسمي (no printed title) | `entity_name`, `to`, `subject`, `ref_no`, `date`, `body[]`, `signatory{name,title}` |
| `memo` | مذكرة داخلية | `entity_name`, `from`, `to`, `subject`, `date`, `body[]` (`ref_no` optional) |
| `minutes` | محضر اجتماع | `entity_name`, `subject`, `date`, `attendees[]`, `decisions[]` (`agenda[]` optional) |
| `decision` | قرار | `entity_name`, `subject`, `date`, `preamble[]`, `decides[]`, `signatory` |
| `statement` | إفادة | `entity_name`, `subject`, `date`, `body[]`, `signatory` |

Optional everywhere: `entity_sub` (letterhead second line), `greeting`, `closing`, `cc[]`, `attachments[]`. Full field reference: [`references/templates.md`](references/templates.md).

## 3. Procedure

1. **Collect the data JSON** (start from `examples/official-letter.json` in the suite root). Missing required field → stop and ask; the script exits `2` naming it. Never fill `ref_no`/`date` by guessing: if the user truly has none, remove the key and disclose "issued without reference number" in your delivery message.
2. **Generate:**
   ```bash
   python3 skills/official-docs/scripts/make_official.py \
     --data letter-data.json --out letter.docx
   ```
   CLI overrides (`--to`, `--subject`, `--ref`, `--date`, `--type`) beat JSON values — useful for quick reissues.
3. **Verify by reopening** the output: subject, ref number, signatory name and entity name must appear verbatim (this is what CI asserts). Check the signature block sits opposite the body side (left in RTL layout) and cc/attachments numbering is sequential.
4. **Deliver** the `.docx` + the data JSON used + one line listing anything omitted (e.g. no ref number, no letterhead).

### Layout defaults

- A4, 2.2 cm margins; letterhead centered (entity 18 pt bold + sub-line 11 pt grey) over a rule
- Meta table (label/value, borderless): إلى/من/الموضوع/المرجع/التاريخ as applicable
- Body: Simplified Arabic 13 pt, justified, 1.15 line spacing; greeting/closing overridable
- Signature block left-aligned; `صورة إلى:` and `المرفقات:` blocks after it, sequentially numbered

## 4. Report Contract (Final Message Must Contain)

- Output `.docx` path + document type + data JSON path used
- Ref number and date **as printed** (quote them back — catches silent defaults)
- Omissions disclosed (missing letterhead, ref, cc, attachments)
- Statement that signature/stamp placement is the signatory's physical act — the file provides the block, not the signature

## 5. Failure Modes

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| Exit `2`: missing required field | Data JSON lacks a per-type requirement | Supply it or remove the field deliberately + disclose; the script names the field |
| Meta table shows borders | Word “Table Grid” residue | Script sets nil borders; if a viewer still draws them, regenerate — do not hand-patch the `.docx` |
| Signature block on wrong side | Viewer ignoring paragraph alignment | Block is a left-aligned RTL paragraph; check in Word, not a minimal renderer |
| Arabic glyphs broken | Viewer lacks Simplified Arabic | `--ar-font Arial` fallback (script flag) |
| `docx` module missing | python-docx not installed | `pip install -r requirements.txt` |
