# Changelog

All notable changes to `doc-format-skills` are documented here.
Format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/); versioning is [SemVer](https://semver.org/).

## [Unreleased]

### Added (Wave 3 — 2026-12-09)
- `tender-booklet` skill: assemble tender/offer booklets from a manifest JSON — cover, auto TOC, mixed portrait/landscape Word sections, per-section headers/page-number footers, formatted tables with computed (verified) totals.

### Added (Wave 2 — 2026-12-09)
- `official-docs` skill: generate official Arabic documents (letter, memo, minutes, decision, statement) from data JSON with letterhead, meta block, justified RTL body, signature block, cc/attachments. Ref numbers and dates are printed verbatim, never invented.

## [1.0.0] — 2026-12-09 (Wave 1)

### Added
- `docx-reformatter` skill: rebuild messy `.docx` files into unified-style documents (real Heading styles, Arabic RTL complex-script fonts, rebuilt tables with repeating headers, auto TOC field, header/footer page numbers) with a word-fingerprint parity gate.
- Suite infrastructure mirroring `doc-pack-audit`: canonical `skills/` tree, synchronized harness mirrors, `install.{sh,ps1,py}`, deterministic `scripts/validate.py` CI gate, bilingual READMEs, MIT license.
