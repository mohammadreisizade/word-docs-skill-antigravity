# Accessibility, Typography, Security & Cross-Renderer QA Standards

## 1. Accessibility Standards (WCAG 2.2 AA / Section 508 / EN 301 549 / PDF/UA)

### A. Document Metadata & Language
1. **Core Metadata (`docProps/core.xml`):**
   - Always populate `<dc:title>` (meaningful title, independent of filename), `<dc:creator>` (author/org), `<dc:subject>`, `<cp:keywords>`, and ISO 8601 timestamps (`<dcterms:created>`, `<dcterms:modified>`).
2. **Per-Script Language Tagging (`<w:lang>`):**
   - Set `<w:lang w:val="en-US" w:bidi="fa-IR"/>` in `docDefaults` (`styles.xml`) AND tag Persian runs (`w:bidi="fa-IR"`) vs. English runs (`w:val="en-US"`) so screen readers (NVDA, JAWS, VoiceOver) switch pronunciation voices automatically!

### B. Heading Structure & Navigation
- Use semantic styles (`Heading1`–`Heading6`) with `<w:outlineLvl w:val="0..5"/>`.
- **Never skip heading levels** (`Heading1` -> `Heading3` breaks screen-reader navigation and automated TOCs).
- Use `Title` style for the cover/document title (or a single `Heading1` when the document has one root title).
- Never create visual headings using bold large `Normal` text!

### C. Accessible Tables
- **Data tables only:** Never use borderless tables solely for multi-column page layout (use `<w:cols>` or tab stops instead).
- **Repeat Header Row:** Mark the header `<w:trPr>` with `<w:tblHeader/>` and `<w:cantSplit/>`.
- **Prevent mid-row page splits:** Put `<w:cantSplit/>` on every `<w:trPr>`.
- **Uniform grid:** Avoid merged/split cells and completely blank spacer rows/columns when possible.
- **Table metadata:** Populate `<w:tblCaption w:val="..."/>` and `<w:tblDescription w:val="..."/>` inside `<w:tblPr>`.
- **Cell padding (`<w:tblCellMar>`):** At least `80–120 dxa` top/bottom and `120–160 dxa` left/right so borders never touch text.

### D. Images, Charts, & Reading Order
- **Inline wrapping:** Prefer `<wp:inline>` over floating `<wp:anchor>` so reading order matches visual flow in Word, LibreOffice, and exported PDFs.
- **Alternative Text:** Every `<wp:docPr>` inside `<w:drawing>` MUST have a concise `descr="..."` attribute explaining the image's meaning (do NOT start with "Image of...").
- **Decorative graphics:** Mark purely ornamental dividers/icons as decorative (`<adec:decorative val="1"/>`) or keep `descr=""` intentionally.
- **Hyperlinks:** Use meaningful link text (e.g., `"مستندات استاندارد ECMA-376"`), never `"اینجا کلیک کنید"` or `"Click here"`.

### E. Color & Contrast
- Body text contrast against background: **≥ 4.5:1** (e.g., `#1E293B` or `#1F2328` on `#FFFFFF`).
- Large headings (≥ 18pt or ≥ 14pt bold) and UI borders/badges: **≥ 3.0:1**.
- Never rely on color alone to convey status—pair color badges with explicit text labels (`موفق`, `هشدار`, `خطا`).

---

## 2. Pagination & Print Hygiene

| Rule | OOXML Element | Why |
| :--- | :--- | :--- |
| Keep heading attached to next paragraph | `<w:keepNext/>` in `Heading1..6` `pPr` | Prevents orphaned headings at page bottom |
| Keep heading / callout / code block lines together | `<w:keepLines/>` in `pPr` | Prevents splitting a multi-line heading across pages |
| Prevent 1-line widows/orphans | `<w:widowControl/>` in `docDefaults` `pPrDefault` | Standard publishing rule |
| Explicit page breaks | `<w:br w:type="page"/>` or `<w:pageBreakBefore/>` | Never press Enter multiple times to push content to next page |
| Paragraph spacing | `<w:spacing w:before="..." w:after="..." w:line="324" w:lineRule="auto"/>` | Never use empty `<w:p/>` spacer paragraphs |
| Cover page without header/footer | `<w:titlePg/>` in `<w:sectPr>` | Keeps page numbers/headers off cover page |
| Caption attached to figure/table | `<w:keepNext/>` on table caption; `<w:keepNext/>` on image paragraph before below-image caption | Ensures caption stays on same page as object |

---

## 3. Cross-Renderer Interoperability (Word vs. LibreOffice vs. Google Docs)

1. **Always write explicit `<w:rFonts>` (`ascii`, `hAnsi`, `cs`) on `docDefaults` and styles**—do not rely solely on `theme1.xml` theme pointers, because LibreOffice and Google Docs often ignore `minorBidi`/`minorHAnsi` or fall back to Liberation/DejaVu.
2. **Always pair `<w:bidi/>` with explicit `<w:jc w:val="start"/>`** on RTL paragraphs (never `"right"`, which Word flips under `<w:bidi/>`); LibreOffice Writer also respects `"start"` cleanly with `<w:bidi/>` rather than defaulting to left.
3. **Always emit `<w:tblGrid>` (`<w:gridCol w:w="..."/>`), `<w:tblW>`, `<w:tblLayout w:type="fixed"/>`, and `<w:tcW>`** so column widths remain identical across Word, LibreOffice, and Google Docs.
4. **Avoid `LRI`/`RLI`/`FSI` (`U+2066–U+2069`) when targeting older Word/LibreOffice**: use clean run separation (`<w:rtl/>` on Persian runs, omitted on English runs) + `LRM` (`\u200E`) / `RLM` (`\u200F`).
5. **Use Unicode Persian digits (`۰–۹`) directly in Persian prose** if cross-platform fidelity matters: Word's `Numeral = Context` option is an application-level Windows setting and will NOT affect macOS Word, LibreOffice, or Google Docs consistently.

---

## 4. Safe PDF Preview & Avoiding Windows Word COM Hangs

When automating `.docx` → `.pdf` conversion for visual QA on Windows:
- **Avoid bare `Word.Application` COM calls** (`$doc.Close()` / `$word.Quit()` without arguments): documents containing `<w:updateFields w:val="true"/>` become dirty (`Saved = $false`) after pagination/field updates, causing `WINWORD.EXE` to hang indefinitely inside `Close()`/`Quit()` waiting on invisible save/Normal.dotm prompts even when `DisplayAlerts = 0`.
- **Use [../scripts/export_pdf.ps1](../scripts/export_pdf.ps1)**: it uses LibreOffice (`--headless --convert-to pdf`) when available, or runs Word COM in an isolated `-STA` child process with `ExportAsFixedFormat`, `$doc.Saved = $true`, `$doc.Close(0)`, `$word.NormalTemplate.Saved = $true`, `$word.Quit(0)`, a hard `45s` timeout, and automatic termination of any spawned `-Embedding` `WINWORD.EXE` process.

---

## 5. Security & Privacy Hygiene

- **No untrusted external links/resources:** Only use `TargetMode="External"` for deliberate `https://` hyperlinks; never link external images, templates (`attachedTemplate`), or remote OLE objects (`<w:oleObject>`), which trigger security prompts or leak IP addresses when opened.
- **Clean revision history & PII before distribution:** Strip unintended `<w:ins>`/`<w:del>` tracked changes, internal `<w:commentRangeStart>`, or developer machine usernames from `docProps/core.xml` before sending externally.
- **No macros (`.docm` / `vbaProject.bin`):** Always generate macro-free `.docx`.
- **ZIP & XML safety:** Escape `<`, `>`, `&`, `"`, `'` in XML text/attributes; strip invalid XML 1.0 control characters (`\x00-\x08`, `\x0B-\x0C`, `\x0E-\x1F`); normalize ZIP entry names (no `..` traversal).
