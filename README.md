# word-docx — Standards-Compliant Word (`.docx`) Skill with RTL/BiDi & Mixed-Script Support

A self-contained, zero-dependency Agent Skill (and standalone Node.js CLI toolkit) for creating, repairing, and auditing Microsoft Word (`.docx`) documents—specially engineered for **Persian/Arabic Right-to-Left (RTL)** documents containing **mixed English terms, numbers, URLs, and code** without font corruption, broken word order, or OOXML schema errors.

---

## Key Capabilities

- **Mixed RTL/LTR Isolation (No Font Leakage, No Broken RTL):**
  - Enforces `<w:bidi/>` on RTL paragraphs while keeping embedded English/code runs **free of `<w:rtl/>` and `<w:cs/>`**.
  - Explicitly configures all `<w:rFonts>` slots (`ascii`, `hAnsi`, `cs`, `eastAsia`) and strips conflicting `*Theme` overrides (`minorBidi`, `minorHAnsi`).
  - Synchronizes `w:sz` / `w:szCs` and `w:b` / `w:bCs`, preserves whitespace via `xml:space="preserve"`, and anchors weak/neutral boundaries (`C++`, `10-20`, trailing punctuation) with `LRM` (`U+200E`) and `RLM` (`U+200F`).
  - Applies **ISIRI 9147** Persian normalization (`ک` / `ی` / ZWNJ `U+200C`).
- **ECMA-376 / ISO/IEC 29500 Compliance:**
  - Enforces strict `wml.xsd` child element ordering (`pPr`, `rPr`, `tblPr`, `trPr`, `tcPr`, `tblBorders`, `tblCellMar`, `sectPr`, `settings`).
  - Configures ISO A4 geometry, `<w:updateFields w:val="true"/>`, headers/footers (`PAGE` / `NUMPAGES`), and RTL numbering (`numbering.xml`).
- **Full Table Standards:**
  - RTL `<w:bidiVisual/>`, fixed `<w:tblGrid>` + `<w:tcW>`, generous `<w:tblCellMar>`, `<w:tblHeader/>`, `<w:cantSplit/>`, `<w:tblCaption>`/`<w:tblDescription>`, per-column RTL/LTR/code/numeric alignment, `modern` and `academic` (Booktabs) presets, and `SEQ Table` captions with `<w:keepNext/>`.
- **Accessibility & Cross-Renderer QA:**
  - Covers WCAG 2.2 AA / PDF/UA guidelines (`docProps/core.xml` metadata, `outlineLvl` heading hierarchy, image alt text, contrast, LibreOffice/Google Docs interoperability).

---

## Repository Structure

```text
.
├── .agents/skills.json                         # Auto-discovers word-docx in Antigravity workspaces
├── word-docx/
│   ├── SKILL.md                                # Skill entry point & checklist
│   ├── references/
│   │   ├── bidi-and-fonts.md                   # BiDi mechanics, font slots, ISIRI 9147
│   │   ├── tables-standards.md                 # OOXML, RTL, WCAG & typographic table standards
│   │   ├── ooxml-standards.md                  # ECMA-376 element sequences, geometry, fields
│   │   ├── accessibility-and-qa.md             # WCAG 2.2, pagination, security & cross-renderer QA
│   │   ├── docx-js-guide.md                    # Node.js `docx` package guide
│   │   └── python-docx-guide.md                # Python `python-docx` XSD-safe helpers
│   ├── scripts/
│   │   ├── create_docx.mjs                     # Zero-dependency WordDocumentBuilder
│   │   ├── bidi_text.mjs                       # Mixed Persian/English segmenter & XML helpers
│   │   ├── patch_docx_rtl.mjs                  # Post-processor to fix existing .docx files
│   │   ├── audit_docx.mjs                      # OOXML, BiDi, font & accessibility auditor
│   │   ├── export_pdf.ps1                      # Timeout-safe PDF preview exporter (LibreOffice / Word COM)
│   │   └── lib/                                # Pure Node.js ZIP, XML, and XSD schema helpers
│   └── examples/
│       └── generate_sample_bilingual.mjs       # End-to-end bilingual RTL+LTR sample generator
├── LICENSE
├── .gitignore
└── README.md
```

---

## Installation

### Option 1: Use in Antigravity (Project Workspace)
Clone this repository or copy `word-docx/` into `.agents/skills/word-docx/` inside any project workspace. Because `.agents/skills.json` is included, cloning this repo directly activates `word-docx`.

### Option 2: Install Globally in Antigravity
Copy `word-docx/` to `~/.gemini/config/skills/word-docx/` (on Windows: `%USERPROFILE%\.gemini\config\skills\word-docx\`).

---

## Standalone CLI Usage (Node.js ≥ 18, Zero Dependencies)

**1. Generate the bilingual sample `.docx`:**
```bash
node word-docx/examples/generate_sample_bilingual.mjs sample-output.docx
```

**2. Repair / harden an existing `.docx` (e.g., from `python-docx`, `docx`, or Pandoc):**
```bash
node word-docx/scripts/patch_docx_rtl.mjs input.docx fixed.docx --ascii-font "Calibri" --cs-font "B Nazanin" --lang-bidi "fa-IR" --a4
```

**3. Audit any `.docx` for RTL, font-isolation, schema-order, table, and WCAG issues:**
```bash
node word-docx/scripts/audit_docx.mjs fixed.docx
# Optional flags: --strict (fail on warnings) | --json (JSON output)
```

---

## معرفی کوتاه (فارسی)

این اسکیل برای ساخت، اصلاح و ممیزی فایل‌های Word (`.docx`) طراحی شده است؛ به‌ویژه اسناد **راست‌چین (فارسی/عربی) دارای متن ترکیبی انگلیسی، عدد، کد و لینک**. تمام قواعد جلوگیری از تغییر ناخواسته فونت در متن‌های ترکیبی، حفظ راست‌چینی، استانداردهای جدول، سلسله‌مراتب سرفصل‌ها، دسترس‌پذیری (WCAG 2.2) و ترتیب تگ‌های OOXML (ECMA-376) در دستورالعمل [word-docx/SKILL.md](./word-docx/SKILL.md) و اسکریپت‌های بدون وابستگی پوشه `scripts/` پیاده‌سازی شده‌اند.

---

## License

MIT — see [LICENSE](./LICENSE).
