#!/usr/bin/env python3
"""Deterministic validation suite for doc-format-skills (CI gate).

Checks, per skill present under skills/:
  1. Frontmatter: no BOM, parses, name matches folder, description 120-1024 chars.
  2. SKILL.md relative references (scripts/, references/, assets/) exist.
  3. Mirror parity: harness copies are SHA-256 identical to canonical trees.
  4. End-to-end CLI runs on generated/committed fixtures with output assertions:
     - docx-reformatter: messy fixture -> clean docx (fingerprint, headings, TOC,
       repeating table header, header/footer, formatted numbers)
     - official-docs (when present): data JSON -> letter docx (subject/ref/signature)
     - tender-booklet (when present): manifest JSON -> booklet docx (landscape
       section, computed total, TOC field)

Exit 0 only if every check passes. Requires python-docx (requirements.txt).
"""

from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SKILLS_ROOT = ROOT / "skills"
MIRROR_ROOTS = [
    ROOT / ".opencode" / "skills",
    ROOT / ".claude" / "skills",
    ROOT / ".agents" / "skills",
    ROOT / ".dsh" / "skills",
]

FAILURES: list[str] = []


def check(label: str, ok: bool, detail: str = "") -> None:
    print(f"[{'PASS' if ok else 'FAIL'}] {label}" + (f" -- {detail}" if detail and not ok else ""))
    if not ok:
        FAILURES.append(label)


def tree_hashes(base: Path) -> dict[str, str]:
    return {
        str(p.relative_to(base)): hashlib.sha256(p.read_bytes()).hexdigest()
        for p in sorted(base.rglob("*"))
        if p.is_file() and "__pycache__" not in p.parts and p.suffix != ".pyc"
    }


def canonical_skills():
    return sorted(p for p in SKILLS_ROOT.iterdir() if p.is_dir() and (p / "SKILL.md").is_file())


def parse_frontmatter(text: str) -> dict[str, str]:
    if not text.startswith("---\n"):
        raise ValueError("SKILL.md does not start with a --- fence")
    block = text.split("---\n", 2)[1]
    fields: dict[str, str] = {}
    for line in block.splitlines():
        if ":" in line and not line.startswith((" ", "\t")):
            key, _, value = line.partition(":")
            fields[key.strip()] = value.strip().strip('"').strip("'")
    return fields


def check_skill_frontmatter(skill_dir: Path) -> None:
    raw = (skill_dir / "SKILL.md").read_bytes()
    check(f"{skill_dir.name}: frontmatter no BOM", not raw.startswith(b"\xef\xbb\xbf"))
    text = raw.decode("utf-8")
    try:
        fm = parse_frontmatter(text)
    except ValueError as exc:
        check(f"{skill_dir.name}: frontmatter parses", False, str(exc))
        return
    check(f"{skill_dir.name}: name matches folder", fm.get("name") == skill_dir.name,
          f"name={fm.get('name')!r}")
    desc = fm.get("description", "")
    check(f"{skill_dir.name}: description 120-1024 chars, one line",
          120 <= len(desc) <= 1024 and "\n" not in desc, f"len={len(desc)}")
    linked = sorted(set(re.findall(r"\]\(([^)]+)\)", text)))
    for rel in linked:
        if rel.startswith(("http", "#", "/")):
            continue
        check(f"{skill_dir.name}: reference exists {rel}", (skill_dir / rel).is_file())


def run(cmd):
    return subprocess.run(cmd, capture_output=True, text=True)


def check_reformatter(tmp: Path) -> None:
    from docx import Document
    from docx.shared import Pt

    skill = SKILLS_ROOT / "docx-reformatter"
    messy = tmp / "messy.docx"
    doc = Document()
    p = doc.add_paragraph()
    r = p.add_run("الخطة السنوية للصيانة")
    r.bold = True; r.font.size = Pt(20)
    doc.add_paragraph("مقدمة الخطة توضح نطاق العمل والمسؤوليات خلال العام الحالي لجميع الإدارات.")
    p = doc.add_paragraph()
    r = p.add_run("أهداف الخطة")
    r.bold = True; r.font.size = Pt(16)
    doc.add_paragraph("تهدف الخطة إلى رفع كفاءة الأجهزة وتقليل الأعطال الطارئة بنسبة ملحوظة.")
    p = doc.add_paragraph()
    r = p.add_run("1. نطاق العمل")
    r.bold = True; r.font.size = Pt(14)
    doc.add_paragraph("يشمل النطاق جميع أجهزة الحاسب والطابعات في المقر الرئيسي والفروع.")
    doc.add_paragraph("• فحص جميع الأجهزة دورياً")
    doc.add_paragraph("• استبدال قطع الغيار التالفة")
    table = doc.add_table(rows=3, cols=3)
    data = [["البند", "الكمية", "التكلفة"], ["أجهزة حاسب", "10", "850000"], ["تركيب وتشغيل", "1", "350000"]]
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            table.rows[i].cells[j].text = val
    p = doc.add_paragraph()
    r = p.add_run("2. الجدول الزمني")
    r.bold = True; r.font.size = Pt(14)
    doc.add_paragraph("يبدأ التنفيذ في الربع الأول وينتهي قبل نهاية العام المالي الحالي.")
    doc.save(str(messy))

    out = tmp / "clean.docx"
    report_path = tmp / "clean.report.json"
    proc = run([sys.executable, str(skill / "scripts" / "reformat_docx.py"), str(messy),
                "--out", str(out), "--toc", "yes", "--header", "شركة الاختبار",
                "--report", str(report_path)])
    check("reformatter e2e: exit 0", proc.returncode == 0, proc.stderr.strip()[:300])
    if proc.returncode != 0:
        return
    report = json.loads(report_path.read_text(encoding="utf-8"))
    check("reformatter e2e: fingerprint match", report["fingerprint_match"] is True)
    check("reformatter e2e: >=3 headings detected", report["headings_detected"] >= 3,
          str(report["headings_detected"]))
    check("reformatter e2e: table rebuilt", report["classification"].get("table", 0) >= 1)

    reopened = Document(str(out))
    styles = [p.style.name for p in reopened.paragraphs if p.text.strip()]
    check("reformatter e2e: real Heading 1 styles applied", styles.count("Heading 1") >= 3,
          str(styles))
    all_text = "\n".join(p.text for p in reopened.paragraphs)
    check("reformatter e2e: TOC heading present", "الفهرس" in all_text)
    table_text = [[c.text for c in row.cells] for row in reopened.tables[0].rows]
    check("reformatter e2e: numbers formatted with separators",
          any("850,000" in c for row in table_text for c in row), str(table_text))

    with zipfile.ZipFile(out) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        check("reformatter e2e: TOC field inserted", "TOC" in xml)
        check("reformatter e2e: table header repeats (tblHeader)", "tblHeader" in xml)
        check("reformatter e2e: updateFields set", "updateFields" in zf.read("word/settings.xml").decode("utf-8"))
        header_xml = "".join(zf.read(n).decode("utf-8") for n in zf.namelist() if "header" in n)
        footer_xml = "".join(zf.read(n).decode("utf-8") for n in zf.namelist() if "footer" in n)
        check("reformatter e2e: header text present", "شركة الاختبار" in header_xml)
        check("reformatter e2e: footer PAGE field present", "PAGE" in footer_xml)


def check_official(tmp: Path) -> None:
    from docx import Document

    skill = SKILLS_ROOT / "official-docs"
    data_path = ROOT / "examples" / "official-letter.json"
    check("official-docs e2e: example data present", data_path.is_file())
    if not data_path.is_file():
        return
    out = tmp / "letter.docx"
    proc = run([sys.executable, str(skill / "scripts" / "make_official.py"),
                "--data", str(data_path), "--out", str(out)])
    check("official-docs e2e: exit 0", proc.returncode == 0, proc.stderr.strip()[:300])
    if proc.returncode != 0:
        return
    data = json.loads(data_path.read_text(encoding="utf-8"))
    reopened = Document(str(out))
    text = "\n".join(
        [p.text for p in reopened.paragraphs]
        + [c.text for t in reopened.tables for r in t.rows for c in r.cells]
    )
    check("official-docs e2e: subject present", data["subject"] in text)
    check("official-docs e2e: ref number present", data["ref_no"] in text)
    check("official-docs e2e: signatory present", data["signatory"]["name"] in text)
    check("official-docs e2e: entity letterhead present", data["entity_name"] in text)


def check_tender(tmp: Path) -> None:
    from docx import Document

    skill = SKILLS_ROOT / "tender-booklet"
    manifest_path = ROOT / "examples" / "tender-manifest.json"
    check("tender-booklet e2e: example manifest present", manifest_path.is_file())
    if not manifest_path.is_file():
        return
    out = tmp / "booklet.docx"
    proc = run([sys.executable, str(skill / "scripts" / "build_booklet.py"),
                "--manifest", str(manifest_path), "--out", str(out)])
    check("tender-booklet e2e: exit 0", proc.returncode == 0, proc.stderr.strip()[:300])
    if proc.returncode != 0:
        return
    doc = Document(str(out))
    check("tender-booklet e2e: landscape section exists",
          any(s.page_width > s.page_height for s in doc.sections))
    all_text = "\n".join(p.text for p in doc.paragraphs)
    table_text = "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
    check("tender-booklet e2e: computed total formatted (850,000)",
          "850,000" in table_text, table_text[:200])
    with zipfile.ZipFile(out) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        check("tender-booklet e2e: TOC field inserted", "TOC" in xml)
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    check("tender-booklet e2e: cover title present", manifest["title"] in all_text)


def check_readme_links() -> None:
    """Guard against the double-prefix bug: absolute /owner/repo/raw|blob paths
    in README source get prefixed again by GitHub's renderer and 404."""
    for name in ("README.md", "README.ar.md"):
        path = ROOT / name
        if not path.is_file():
            continue
        text = path.read_text(encoding="utf-8")
        bad = re.findall(r"\]\(/(?:[\w.-]+/){2}(?:raw|blob)/", text)
        check(f"{name}: no absolute repo raw/blob links (double-prefix guard)", not bad,
              f"found={bad[:3]}")
        check(f"{name}: banner uses relative path", "(assets/banner.svg)" in text)


def main() -> int:
    check_readme_links()
    skills = canonical_skills()
    check("at least one canonical skill present", len(skills) >= 1, f"found={[s.name for s in skills]}")

    for skill_dir in skills:
        check_skill_frontmatter(skill_dir)

    for skill_dir in skills:
        source = tree_hashes(skill_dir)
        for mirror_root in MIRROR_ROOTS:
            mirror = mirror_root / skill_dir.name
            check(f"mirror parity: {mirror.relative_to(ROOT)}",
                  mirror.is_dir() and tree_hashes(mirror) == source)

    with tempfile.TemporaryDirectory() as tmp_name:
        tmp = Path(tmp_name)
        for sub in ("reformatter", "official", "tender"):
            (tmp / sub).mkdir(parents=True, exist_ok=True)
        if (SKILLS_ROOT / "docx-reformatter").is_dir():
            check_reformatter(tmp / "reformatter")
        if (SKILLS_ROOT / "official-docs").is_dir():
            check_official(tmp / "official")
        if (SKILLS_ROOT / "tender-booklet").is_dir():
            check_tender(tmp / "tender")

    print()
    if FAILURES:
        print(f"VALIDATION FAILED: {len(FAILURES)} check(s): {FAILURES}")
        return 1
    print("ALL CHECKS PASSED")
    return 0


if __name__ == "__main__":
    sys.exit(main())
