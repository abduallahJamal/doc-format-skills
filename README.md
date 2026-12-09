[![doc-format-skills — Arabic-First Document Formatting Suite: messy Word in, unified documents out](assets/banner.svg)](assets/banner.svg)

**Arabic-first document formatting: turn chaotic client Word files into unified, printable documents — real heading styles, RTL complex-script typography, rebuilt tables, auto table of contents, page numbers — with a word-for-word fingerprint proving no content was lost. Agent Skills for OpenCode, Claude Code, Codex CLI, and DeepSeek Harness (`dsh`).**

> Complete suite (3 skills): `docx-reformatter` · `official-docs` · `tender-booklet`.

[![CI](https://github.com/abduallahJamal/doc-format-skills/actions/workflows/validate.yml/badge.svg?label=CI)](https://github.com/abduallahJamal/doc-format-skills/actions/workflows/validate.yml) [![Skills](https://img.shields.io/badge/Skills-3-8250DF?style=flat-square)](#the-skills) [![Core](https://img.shields.io/badge/Core-python--docx-3776AB?style=flat-square)](#installation) [![Languages](https://img.shields.io/badge/Languages-Arabic%20RTL%20%2F%20English%20LTR-8B5E00?style=flat-square)](#native-arabic--english) [![OpenCode](https://img.shields.io/badge/OpenCode-ready-111827?style=flat-square)](#installation) [![Claude Code](https://img.shields.io/badge/Claude%20Code-ready-D97757?style=flat-square)](#installation) [![Codex CLI](https://img.shields.io/badge/Codex%20CLI-ready-10A37F?style=flat-square)](#installation) [![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat-square)](LICENSE) [![Arabic Docs](https://img.shields.io/badge/%D9%85%D8%B3%D8%AA%D9%86%D8%AF%D8%A7%D8%AA%20%D8%A7%D9%84%D8%B9%D8%B1%D8%A8%D9%8A%D8%A9-1E2F83?style=flat-square)](README.ar.md)

**🇬🇧 English** · **[🇪🇬 العربية](README.ar.md)**

---

## 📌 Why a Formatting Suite?

Client documents arrive chaotic: headings faked with big bold text, tables that break across pages with no repeating header, numbers unformatted, no page numbers, mixed fonts. Pretty-printing by hand takes hours per file — and silently dropping or altering a word while doing it is how professional embarrassment happens.

`doc-format-skills` separates the jobs:

- **`docx-reformatter`** rebuilds an existing messy `.docx` into one style system and *proves* (word fingerprint) that only layout changed.
- **`official-docs`** generates official letters/memos/minutes/decisions from structured data — letterhead, meta block, signature, cc — ready to sign.
- **`tender-booklet`** assembles tender/offer booklets with covers, real TOC page numbers, mixed portrait/landscape sections and formatted price tables with computed totals.

Companion suite: [`abduallahJamal/doc-pack-audit`](https://github.com/abduallahJamal/doc-pack-audit) audits whether a pack of documents **agrees**; this suite makes them **presentable**.

## 🧩 The Skills

| Skill | Role | Bundled Python CLI | Deterministic Core |
| :--- | :--- | :--- | :--- |
| **[`docx-reformatter`](skills/docx-reformatter/SKILL.md)** | Messy `.docx` → unified styles, RTL typography, rebuilt tables, auto TOC, header/footer, fingerprint-verified | `reformat_docx.py` | python-docx classification (styles/sizes/bold/numbering) + ordered-word fingerprint gate |
| **[`official-docs`](skills/official-docs/SKILL.md)** | Official Arabic letters, memos, minutes, decisions, statements from data JSON | `make_official.py` | python-docx templates, letterhead/meta/signature blocks |
| **[`tender-booklet`](skills/tender-booklet/SKILL.md)** | Tender/offer booklet: cover, TOC, mixed orientation, formatted tables, computed totals | `build_booklet.py` | python-docx sections + manifest engine |

---

## 🛡️ The Reformatter Gates (R1–R5)

| Gate | Inspection | Engine |
| :--- | :--- | :--- |
| `R1` | Content fingerprint: ordered words identical before/after (exit 1 on mismatch) | `reformat_docx.py` |
| `R2` | Heading classification into real `Title`/`Heading 1–3` styles | Heuristics in `references/format-rules.md` |
| `R3` | Tables rebuilt: `Table Grid`, shaded repeating headers, RTL cells, `850000 → 850,000` | `reformat_docx.py` |
| `R4` | Navigation: auto TOC field, header text, footer page numbers, mirror margins option | `reformat_docx.py` |
| `R5` | Honesty report: classification histogram + explicit not-carried-over list | JSON report |

---

## 🚀 Installation

Requires `Python 3.9+` and `python-docx` (see `requirements.txt`):

```
git clone https://github.com/abduallahJamal/doc-format-skills.git
cd doc-format-skills

# Install all skills globally across all 4 harnesses + dependencies
./install.sh --all --global --install-deps

# Or install into a single project workspace
./install.sh --all --project /path/to/your-project
```

**Windows PowerShell:**

```
pip install -r requirements.txt
.\install.ps1 --target all --scope global
```

---

## 🛠️ Multi-Harness Compatibility Matrix

| Agent Harness | Project Path | Global Path | Invocation | Platform Specifics Included |
| --- | --- | --- | --- | --- |
| **OpenCode** | `.opencode/skills/` | `~/.config/opencode/skills/` | `/docx-reformatter`, `/official-docs`, `/tender-booklet` | `.opencode/commands/*.md` per skill |
| **Claude Code** | `.claude/skills/` | `~/.claude/skills/` | `/docx-reformatter`, … | `.claude-plugin/plugin.json` & `marketplace.json` |
| **OpenAI Codex CLI** | `.agents/skills/` & `.codex/skills/` | `~/.agents/skills/` & `~/.codex/skills/` | `$docx-reformatter`, … | `agents/openai.yaml` sidecar per skill |
| **DeepSeek Harness (`dsh`)** | `.dsh/skills/` (rank 100) | `~/.dsh/skills/` (`$DSH_HOME/skills`) | `skill({ name })` / Palette | Strict **depth-1 flat layout** |

---

## 🧪 End-to-End Quickstart

```
# Reformat a messy client file (fingerprint-verified; exit 1 if any word changed)
python3 skills/docx-reformatter/scripts/reformat_docx.py messy.docx \
  --out clean.docx --toc auto --header "شركة النور للتجارة" \
  --report clean.report.json

# Generate an official letter from data JSON (examples/official-letter.json)
python3 skills/official-docs/scripts/make_official.py \
  --data examples/official-letter.json --out letter.docx

# Assemble a tender/offer booklet from a manifest (examples/tender-manifest.json)
python3 skills/tender-booklet/scripts/build_booklet.py \
  --manifest examples/tender-manifest.json --out tender-booklet.docx

# Full deterministic validation (frontmatter, mirror hashes, generated messy fixture e2e)
python3 scripts/validate.py
```

[`examples/messy-sample.docx`](examples/messy-sample.docx) is a deliberately chaotic Arabic sample; `examples/sample-output/` holds its reformatted result + fingerprint report.

Open the output in Word once so the TOC field and page numbers refresh (the file sets `updateFields`) before converting to PDF.

---

## 📂 Repository Structure

```
doc-format-skills/
├── assets/banner.svg
├── requirements.txt                     # python-docx
├── skills/                              # Canonical depth-1 flat skills source
│   ├── docx-reformatter/                # SKILL.md + scripts/reformat_docx.py (Wave 1)
│   │   ├── references/format-rules.md
│   │   └── agents/openai.yaml
│   ├── official-docs/                   # SKILL.md + scripts/make_official.py (Wave 2)
│   │   ├── references/templates.md
│   │   └── agents/openai.yaml
│   └── tender-booklet/                  # SKILL.md + scripts/build_booklet.py (Wave 3)
│       ├── references/manifest-schema.md
│       └── agents/openai.yaml
├── examples/
│   ├── messy-sample.docx                # Deliberately chaotic Arabic fixture
│   └── sample-output/                   # Reformatted result + fingerprint report
├── .opencode/ .claude/ .agents/ .dsh/   # SHA-256 synchronized multi-harness skill trees
├── scripts/
│   ├── sync-platforms.py                # Mirror canonical skills → 4 harness trees
│   └── validate.py                      # Frontmatter, hash parity & per-skill e2e CI suite
└── install.sh / install.py / install.ps1
```

---

## 🌍 Native Arabic & English

Every generated paragraph is RTL (`w:bidi`) with complex-script fonts (`w:cs`) — Arabic headings, body and table cells are first-class, not LTR afterthoughts. Latin runs keep their font; mixed-direction lines render correctly in Word. Header/footer, TOC heading («الفهرس») and table alignment follow the same RTL rules.

## 🙏 Acknowledgments

Same portable Agent Skills format as [`abduallahJamal/book-studio-skills`](https://github.com/abduallahJamal/book-studio-skills) and [`abduallahJamal/doc-pack-audit`](https://github.com/abduallahJamal/doc-pack-audit).

## 📄 License

Released under the [MIT License](LICENSE).
