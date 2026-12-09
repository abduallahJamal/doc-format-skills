---
description: Reformat a messy Word document into a clean unified-style file
argument-hint: "[file.docx] [--header TEXT] [--toc auto|yes|no]"
---

Load the `docx-reformatter` skill and follow it exactly.

Target file: $ARGUMENTS

Run:

```bash
python3 skills/docx-reformatter/scripts/reformat_docx.py <file.docx> \
  --out <file>.clean.docx --toc auto --report <file>.report.json
```

Verify the fingerprint report (`fingerprint_match: true`) before delivering.
If it is false, do not deliver the output — report the missing words instead.
