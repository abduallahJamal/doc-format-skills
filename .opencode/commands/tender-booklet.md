---
description: Assemble a tender/offer booklet docx from a manifest JSON
argument-hint: "[manifest.json]"
---

Load the `tender-booklet` skill and follow it exactly.

Target: $ARGUMENTS

If no manifest was given, help write one (see
`skills/tender-booklet/references/manifest-schema.md` and
`examples/tender-manifest.json`). Then run:

```bash
python3 skills/tender-booklet/scripts/build_booklet.py \
  --manifest <manifest.json> --out <booklet>.docx
```

Quote every computed total back in your reply. Remind the user to open the
file once in Word so TOC page numbers materialize before any PDF export.
