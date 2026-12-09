# Contributing

## Rules of the repo

1. **Canonical source is `skills/<skill-name>/`** — never edit the harness mirrors
   (`.opencode/`, `.claude/`, `.agents/`, `.dsh/`) by hand. Edit the canonical skill,
   then run `python3 scripts/sync-platforms.py`.
2. **Every skill ships a deterministic CLI** under `skills/<name>/scripts/` plus an
   end-to-end check in `scripts/validate.py` that runs the CLI on a fixture and
   asserts on the reopened output. No prose-only skills.
3. **Content is sacred.** Formatting skills must prove (fingerprint or equivalent)
   that they changed layout only. Any check that cannot be verified mechanically
   must be listed as a manual step + disclosure in the skill's report contract.
4. **Arabic is first-class.** RTL paragraphs (`w:bidi`), complex-script fonts
   (`w:cs`), and definite-form labels are required in every generated document.

## Before opening a PR

```bash
python3 scripts/sync-platforms.py   # after any canonical-skill edit
python3 scripts/validate.py         # must print ALL CHECKS PASSED
```

## Adding a skill

Copy an existing skill folder structure (`SKILL.md` with portable frontmatter,
`scripts/`, `references/`, `agents/openai.yaml`), add its end-to-end check to
`scripts/validate.py`, a row to both READMEs, and a `.opencode/commands/` file.
