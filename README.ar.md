[![doc-format-skills — مجموعة تنسيق المستندات: ملف فوضوي داخل، مستند موحّد احترافي خارج](assets/banner.svg)](assets/banner.svg)

**تنسيق مستندات عربي أولاً: حوّل ملفات Word الفوضوية إلى مستندات موحدة جاهزة للطباعة — أنماط عناوين حقيقية، خطوط عربية RTL، جداول معاد بناؤها، فهرس تلقائي، ترقيم صفحات — مع بصمة محتوى كلمة-بكلمة تثبت أن لا شيء ضاع. سكيلز لـ OpenCode وClaude Code وCodex CLI وDeepSeek Harness.**

> المجموعة مكتملة (3 سكيلز): `docx-reformatter` · `official-docs` · `tender-booklet`.

[![CI](https://github.com/abduallahJamal/doc-format-skills/actions/workflows/validate.yml/badge.svg?label=CI)](https://github.com/abduallahJamal/doc-format-skills/actions/workflows/validate.yml) [![Skills](https://img.shields.io/badge/Skills-1%20(3%20planned)-8250DF?style=flat-square)](#السكيلز) [![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg?style=flat-square)](LICENSE) [![English Docs](https://img.shields.io/badge/English%20Docs-1E2F83?style=flat-square)](README.md)

**[🇬🇧 English](README.md)** · **🇪🇬 العربية**

---

## 📌 ليه مجموعة تنسيق؟

ملفات العملاء توصل فوضوية: عناوين مزيفة بنص عريض كبير، جداول بتنكسر عبر الصفحات من غير هيدر مكرر، أرقام من غير فواصل آلاف، من غير ترقيم صفحات، وخطوط مختلطة. تنسيقها باليد بياخد ساعات — وأخطر ما فيه إن كلمة تضيع أو تتغير وانت مش واخد بالك.

`doc-format-skills` بتفصل الشغل:

- **`docx-reformatter`** بيعيد بناء ملف `.docx` فوضوي موجود جوه نظام تنسيق موحّد، و**بيثبت** (بصمة كلمات) إن اللي اتغير هو الشكل بس.
- **`official-docs`** بينشئ خطابات ومذكرات ومحاضر وقرارات رسمية من بيانات منظمة — ترويسة وبيانات أساسية وتوقيع وصورة إلى — جاهزة للتوقيع.
- **`tender-booklet`** بيجمّع كتيبات المناقصات والعروض: غلاف، فهرس بأرقام صفحات حقيقية، أقسام Portrait/Landscape مختلطة، وجداول أسعار منسقة بإجماليات محسوبة.

المجموعة المكملة: [`doc-pack-audit`](https://github.com/abduallahJamal/doc-pack-audit) بتدقق إن حزمة المستندات **متسقة**؛ المجموعة دي بتخليها **جاهزة للتقديم**.

## 🧩 السكيلز

| السكيلز | الدور | CLI المرفق | المحرك الحتمي |
| :--- | :--- | :--- | :--- |
| **[`docx-reformatter`](skills/docx-reformatter/SKILL.md)** | ملف `.docx` فوضوي ← أنماط موحدة وخطوط RTL عربية وجداول معاد بناؤها وفهرس تلقائي — ببصمة محتوى | `reformat_docx.py` | تصنيف python-docx (أنماط/أحجام/عريض/ترقيم) + بوابة بصمة كلمات مرتبة |
| **[`official-docs`](skills/official-docs/SKILL.md)** | خطابات ومذكرات ومحاضر وقرارات وإفادات رسمية من JSON بيانات | `make_official.py` | قوالب python-docx: ترويسة وبيانات وتوقيع |
| **[`tender-booklet`](skills/tender-booklet/SKILL.md)** | كتيب مناقصة: غلاف وفهرس واتجاهات مختلطة وجداول منسقة وإجماليات محسوبة | `build_booklet.py` | أقسام python-docx + محرك manifest |

## 🛡️ بوابات منسّق الوورد (R1–R5)

| البوابة | الفحص | المحرك |
| :--- | :--- | :--- |
| `R1` | بصمة المحتوى: الكلمات مرتبة متطابقة قبل/بعد (خروج 1 عند أي اختلاف) | `reformat_docx.py` |
| `R2` | تصنيف العناوين لأنماط `Title`/`Heading 1–3` حقيقية | قواعد `references/format-rules.md` |
| `R3` | جداول معاد بناؤها: هيدر مظلل مكرر، خلايا RTL، `850000 ← 850,000` | `reformat_docx.py` |
| `R4` | تنقّل: حقل فهرس تلقائي، ترويسة، ترقيم صفحات، خيار هوامش مرآة للتجليد | `reformat_docx.py` |
| `R5` | تقرير أمانة: هيستوجرام تصنيف + قائمة صريحة لما لم يُنقل | تقرير JSON |

## 🚀 التثبيت

يحتاج `Python 3.9+` و`python-docx`:

```
git clone https://github.com/abduallahJamal/doc-format-skills.git
cd doc-format-skills
.\install.ps1 --target all --scope global
```

## 🧪 تجربة سريعة

```
python install.py --target all --scope global --install-deps
python skills/docx-reformatter/scripts/reformat_docx.py messy.docx --out clean.docx --report clean.report.json
python skills/official-docs/scripts/make_official.py --data examples/official-letter.json --out letter.docx
python skills/tender-booklet/scripts/build_booklet.py --manifest examples/tender-manifest.json --out tender-booklet.docx
python scripts/validate.py
```

[`examples/messy-sample.docx`](examples/messy-sample.docx) نموذج عربي فوضوي عمداً؛ والنتيجة في `examples/sample-output/`. افتح المخرجات في Word مرة لتحديث الفهرس وأرقام الصفحات قبل أي تحويل لـ PDF.

## 📂 هيكل الريبو

```
doc-format-skills/
├── skills/docx-reformatter/          # الموجة 1: SKILL.md + scripts/reformat_docx.py
├── skills/official-docs/             # الموجة 2: SKILL.md + scripts/make_official.py
├── skills/tender-booklet/            # الموجة 3: SKILL.md + scripts/build_booklet.py
├── examples/messy-sample.docx        # نموذج فوضوي + sample-output/ النتيجة
├── .opencode/ .claude/ .agents/ .dsh/  # نسخ متزامنة للمصدر
├── scripts/                          # sync-platforms.py · validate.py
└── install.sh / install.py / install.ps1
```

## 🌍 عربي وإنجليزي أصليان

كل فقرة مولّدة RTL ‏(`w:bidi`) بخطوط معقدة النص (`w:cs`) — العناوين والنصوص والجداول العربية أصلية مش ملحقة، والأسطر المختلطة الاتجاه تتعرض صح في Word.

## 📄 الترخيص

[MIT](LICENSE) — نفس تنسيق `book-studio-skills` و`doc-pack-audit`.
