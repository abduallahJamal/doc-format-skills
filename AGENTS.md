# AGENTS.md — doc-format-skills

Instructions for any coding agent working in this repository.

## Layout law

- `skills/<skill-name>/` is the **only canonical source** (depth-1 flat).
  Copies under `.opencode/skills/`, `.claude/skills/`, `.agents/skills/`,
  `.dsh/skills/` are generated mirrors — regenerate with
  `python3 scripts/sync-platforms.py`, never hand-edit.

## Suite contract (do not weaken)

- Formatting may change everything; **content words must not change**
  (fingerprint parity in `docx-reformatter` is the model).
- Every generated document is Arabic-RTL first-class: `w:bidi` paragraphs,
  complex-script fonts, justified body text.
- Scripts depend on `python-docx` (suite `requirements.txt`) and fail with a
  clear install message when it is missing — never emit a partial file.
- Headings in generated files must be real Word styles (`Heading 1..3`,
  `Title`), tables must use repeating header rows where they span pages.

## Verify before claiming done

```bash
python3 scripts/sync-platforms.py   # if you touched a canonical skill
python3 scripts/validate.py         # must print ALL CHECKS PASSED
```

## Waves

Delivered in waves: 1) `docx-reformatter`, 2) `official-docs`,
3) `tender-booklet`. Each wave ends committed, pushed, CI green — never merge
a wave that breaks `validate.py`.
