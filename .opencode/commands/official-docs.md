---
description: Generate an official Arabic letter/memo/minutes/decision from data JSON
argument-hint: "[data.json] [--type letter|memo|minutes|decision|statement]"
---

Load the `official-docs` skill and follow it exactly.

Target: $ARGUMENTS

If no data JSON was given, collect the required fields with the user first
(never invent `ref_no` or `date`). Then run:

```bash
python3 skills/official-docs/scripts/make_official.py \
  --data <data.json> --out <document>.docx
```

Deliver the docx path, type, and the ref/date exactly as printed, plus any
omitted fields.
