---
name: word-docx
description: >-
  Creates, edits, repairs, and audits Microsoft Word (.docx) documents following
  ECMA-376 (ISO/IEC 29500), accessibility (WCAG 2.2), typography, and strict
  bidirectional (RTL/LTR) standards. Use whenever generating or modifying .docx
  files—especially Persian/Arabic RTL documents containing mixed English terms,
  numbers, URLs, or code—to prevent font slot overrides, broken RTL ordering,
  flipped punctuation, and OOXML schema errors.
---

# Word (.docx) Creation & BiDi Standards Skill

Build production-grade `.docx` documents that render reliably across **Microsoft Word**, **LibreOffice Writer**, and **Google Docs** without mixed-script font corruption, broken RTL/LTR layout, or OOXML schema warnings.

---

## Core Invariants (Never Violate These)

### 1. RTL vs. LTR Separation
1. **Paragraph base direction (`<w:bidi/>`):** Every RTL paragraph MUST have `<w:bidi/>` inside `<w:pPr>`. Never rely on right alignment (`w:jc="right"`) alone—right-aligned LTR paragraphs scramble mixed Persian/English word order and punctuation.
2. **Alignment (`<w:jc>`):** In RTL paragraphs (`<w:bidi/>`), **ALWAYS use `<w:jc w:val="start"/>`**—NEVER physical `<w:jc w:val="right"/>`! In Microsoft Word (`compatibilityMode="15"`), pairing `<w:bidi/>` with `w:jc="right"` flips or breaks alignment (pushing lists, headings, and table cells to the left/center). Avoid `"both"` when many long English tokens exist unless spacing stays clean. Use `<w:jc w:val="left"/>` with **NO** `<w:bidi/>` for pure English paragraphs, URLs, and code blocks.
3. **Run isolation (`<w:rtl/>` & `<w:cs/>`):**
   - **Persian/Arabic runs:** Add `<w:rtl/>`, `<w:lang w:bidi="fa-IR"/>` (or `"ar-SA"`), and `w:hint="cs"` on `<w:rFonts>`.
   - **Embedded English/code/URL runs inside RTL paragraphs:** **Omit `<w:rtl/>` and `<w:cs/>`!** Tag with `<w:lang w:val="en-US"/>`. Putting `<w:rtl/>` or `<w:cs/>` on Latin runs causes punctuation flips and forces the Complex Script font onto English text.
4. **Preserve boundary whitespace:** Every `<w:t>` with leading or trailing spaces MUST carry `xml:space="preserve"`, otherwise spaces around embedded English runs disappear (`سلامEnglish` instead of `سلام English`).
5. **Anchor weak/neutral punctuation:** Append **LRM (`\u200E`)** after embedded LTR tokens ending with weak/operator characters (`C++\u200E`, `v2.1+`, `10-20`, `https://...\u200E`), and use **RLM (`\u200F`)** to anchor trailing Persian punctuation or RTL lines starting with an English brand/token when needed.

### 2. Mixed English Text Must Not Affect Fonts
Word uses **four independent font slots** inside `<w:rFonts>` (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`) plus theme bindings (`w:asciiTheme`, `w:hAnsiTheme`, `w:cstheme`), and **parallel size/weight properties** (`w:sz`/`w:szCs`, `w:b`/`w:bCs`, `w:i`/`w:iCs`).

1. **Always set ALL relevant slots explicitly** (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`) in `docDefaults`, `Normal`, `Heading 1..N`, and any run override—and **strip conflicting `*Theme` attributes** (`w:asciiTheme`, `w:hAnsiTheme`, `w:cstheme`) when using custom fonts. Otherwise `minorBidi` / `minorHAnsi` in `theme1.xml` overrides your font!
2. **Keep `w:sz` and `w:szCs` synchronized** (and `w:b` with `w:bCs`). Setting only `w:sz` leaves Persian text at the default 11pt while English jumps to 14pt. Avoid `w:iCs` on Persian fonts unless the font has true italic glyphs.
3. **Unified Persian font policy (Default: `B Nazanin`, or `Vazirmatn`):**
   - *Standard Persian default:* **`B Nazanin`** for `w:cs` (paired with `Calibri` or `Times New Roman` for `w:ascii`/`w:hAnsi` and `szCs = sz + 2pt`, e.g., `13pt` B Nazanin with `11pt` Latin; `Consolas` for inline code).
   - *Modern unified alternative:* **`Vazirmatn`** for both `ascii`/`hAnsi` and `cs` (`sz == szCs`, 1:1 parity).
   - **Never** silently fall back to or substitute `Tahoma`, `Arial`, or `Aptos` unless explicitly requested—keep one unified font system across `docDefaults`, styles, tables, lists, headers, and footers.
   - Never apply a Latin-only font override to an English run without preserving `w:cs` on the run/style—or spaces/punctuation around it will shift fonts.

### 3. Tables, Lists, and Sections in RTL
- **Tables (see [references/tables-standards.md](./references/tables-standards.md)):** Put `<w:bidiVisual/>` inside `<w:tblPr>` (first logical column appears on the right), use `<w:tblLayout w:type="fixed"/>` with explicit `<w:tblGrid>` + `<w:tcW>`, set generous `<w:tblCellMar>` (`>=100 dxa` vertical, `>=140 dxa` horizontal), mark header rows with `<w:tblHeader/>` and all rows with `<w:cantSplit/>`, include `<w:tblCaption>`/`<w:tblDescription>` alt text, place dynamic `SEQ Table \* ARABIC` captions **above** tables with `<w:keepNext/>` (never `\* hindi`), avoid merged/nested/layout tables, and match per-column direction/alignment (`<w:bidi/>` + `w:jc="start"` for Persian/numeric RTL cells, no `<w:bidi/>` + `w:jc="left"` for code/IDs, `center` for short statuses).
  - **Wide tables (`>= 5` columns) & short ID headers:** Automatically place wide tables (5+ columns or dense comparative matrices) inside an **A4 Landscape section** (`16838 x 11906 dxa`, `~14300 dxa` usable width) using `landscape: "auto"` (keeps preceding heading inside the Landscape section so it never strands orphaned on a blank page!). Use compact headers like `کد` (or `>=800 dxa` for `ردیف`) so narrow columns never wrap mid-word, and NEVER set `keepNext` on all rows of multi-page tables.
- **Lists (`numbering.xml`):** Set `<w:lvlJc w:val="right"/>`, `<w:numFmt w:val="decimal"/>` (never `hindiNumbers`, which Word renders as Devanagari `१, २, ३`), `<w:pPr><w:bidi/>...</w:pPr>`, `<w:rPr>` with `w:cs` font, logical indents (`w:start` / `w:hanging`), and `<w:jc w:val="start"/>` on every list item paragraph (never `w:jc="right"`, which flips lists left in Word!).
- **Sections (`<w:sectPr>`):** Use ISO A4 (`w:w="11906" w:h="16838"`) for Persian/international documents (not US Letter default), add `<w:bidi/>` inside every `<w:sectPr>` (including mid-document Portrait/Landscape section transitions, plus `<w:rtlGutter/>` if book-bound), and configure margins, `titlePg` (on Cover section only), and running headers/footers.

### 4. Executive Multi-Page Document Blueprint (Cover, TOC, Callouts & Pacing)
For multi-section specifications, proposals, reports, and RFPs:
- **Dedicated Cover Page (`addCoverPage`):** Keep Page 1 clean and airy with Title + accent rule + Subtitle + key-value metadata (`نسخه سند`, `تاریخ تنظیم`, `کارفرما`, `سطح محرمانگی`) + explicit Page Break and `<w:titlePg/>` suppressing header/footer on the cover—never cram cover metadata, TOC, and Chapter 1 body onto Page 1.
- **Real Formatted Table of Contents (`addTableOfContents`):** Insert a real multi-level bookmark-backed TOC (`H1` chapters + `H2` subheadings) using `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9400"/></w:tabs>` and live `PAGEREF` fields (`updateFields: true`), rather than an unlinked bullet list without page numbers.
- **Chapter Pacing & Anti-Orphan Rules:** Start major chapters with `addChapter()` (`pageBreakBefore: true` + subtle bottom divider rule); keep short intro lines ending in `:` (`گزینه‌های تصمیم‌گیری:`) attached with `<w:keepNext/>`; keep callout cards cohesive with `<w:keepLines/>` (`addCallout`); render bold inline lead-ins (`**عنوان:** متن`), checkboxes (`addCheckboxItem`), and LTR shaded formulas/code (`addFormulaBlock`, `addCodeBlock` with `<w:bidi w:val="0"/>`).

---

## Standard Workflow

### Step 1: Choose Generation Strategy & Font Policy
- **Pure Node.js (zero dependencies, built-in scripts):** Use [scripts/create_docx.mjs](./scripts/create_docx.mjs) (built atop [scripts/bidi_text.mjs](./scripts/bidi_text.mjs) and [scripts/lib/zip.mjs](./scripts/lib/zip.mjs)) — see [examples/generate_sample_bilingual.mjs](./examples/generate_sample_bilingual.mjs).
- **Node.js `docx` npm package:** Follow [references/docx-js-guide.md](./references/docx-js-guide.md), then run [scripts/patch_docx_rtl.mjs](./scripts/patch_docx_rtl.mjs) to harden XML features missing from high-level APIs (`bidiVisual`, `docDefaults`, `szCs`/`bCs` parity, `sectPr/w:bidi`).
- **Python `python-docx`:** Follow [references/python-docx-guide.md](./references/python-docx-guide.md) using strict XSD-ordered XML helpers, then audit/patch.

### Step 2: Apply Document-Wide Standards
Read the relevant reference before authoring complex elements:
- **BiDi, mixed English isolation, ISIRI 9147 Persian normalization, punctuation, digits:** [references/bidi-and-fonts.md](./references/bidi-and-fonts.md)
- **Tables (OOXML grid math, `bidiVisual`, WCAG/PDF-UA, borders, shading, numeric alignment, `SEQ` captions):** [references/tables-standards.md](./references/tables-standards.md)
- **ECMA-376 OOXML structure, strict XSD element ordering, styles, `settings.xml`, fields, A4/margins:** [references/ooxml-standards.md](./references/ooxml-standards.md)
- **WCAG 2.2 accessibility, pagination (`keepNext`/`widowControl`), metadata, security, cross-renderer QA:** [references/accessibility-and-qa.md](./references/accessibility-and-qa.md)

### Step 3: Repair & Harden Existing `.docx` Files (Optional / Post-Build)
If a `.docx` was generated by `python-docx`, Pandoc, or an LLM template and has font/RTL/schema issues:
```bash
node scripts/patch_docx_rtl.mjs input.docx output.docx --cs-font "B Nazanin" --ascii-font "Calibri" --lang-bidi "fa-IR" --a4
```

### Step 4: Mandatory Validation & Audit
**Always** validate every generated or edited `.docx` before delivering it:
```bash
node scripts/audit_docx.mjs output.docx
```
Verify:
- Exit code `0` (zero errors: valid ZIP/OPC parts, XML well-formedness, strict OOXML child sequence order in `pPr`/`rPr`/`tblPr`/`sectPr`/`settings`, no RTL/font violations).
- Review any warnings (e.g., missing document `dc:title`, missing image alt text, skipped heading levels, unstyled spacer paragraphs, US Letter instead of A4, mixed runs lacking isolation).

### Step 5: Optional Visual PDF Preview (Prevent Word COM Hangs!)
Only render a PDF preview if visual inspection is explicitly requested or layout complexity warrants it:
- **NEVER** run ad-hoc `New-Object -ComObject Word.Application` with bare `$doc.Close()` / `$word.Quit()`: because `<w:updateFields w:val="true"/>` marks fields dirty on open, bare `Close()`/`Quit()` hangs indefinitely on hidden save/Normal.dotm prompts and leaves zombie `WINWORD.EXE` processes blocking the terminal.
- **Instead, always use the timeout-guarded helper** (prefers LibreOffice headless, otherwise runs Word COM with `ExportAsFixedFormat`, `$doc.Saved = $true`, `wdDoNotSaveChanges = 0`, strict timeout, and orphan cleanup):
```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts/export_pdf.ps1 -InputPath output.docx -OutputPath preview.pdf
```
