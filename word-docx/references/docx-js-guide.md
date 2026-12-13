# Node.js `docx` (`dolanmiu/docx`) RTL & Standards Guide

When generating `.docx` files using the `docx` npm package (`npm install docx`), the library handles high-level packaging well, **but leaves critical RTL/BiDi and OOXML gaps** that must be configured explicitly and/or patched via [../scripts/patch_docx_rtl.mjs](../scripts/patch_docx_rtl.mjs).

---

## 1. Document-Level Setup (`styles`, `features`, `sections`)

```javascript
import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, PageNumber, AlignmentType, WidthType, TableLayoutType,
  HeadingLevel, BorderStyle, ShadingType, convertMillimetersToTwip
} from "docx";

const doc = new Document({
  title: "عنوان مستند",
  creator: "Author Name",
  subject: "Document Subject",
  features: {
    updateFields: true, // Forces TOC / PAGE / NUMPAGES update on open
  },
  styles: {
    default: {
      document: {
        run: {
          font: {
            ascii: "Calibri",
            hAnsi: "Calibri",
            cs: "B Nazanin",
            eastAsia: "Calibri",
          },
          size: 22, // 11pt Latin (NOTE: patch_docx_rtl.mjs ensures szCs is synchronized; use 26/13pt for B Nazanin parity!)
          language: { value: "en-US", bidirectional: "fa-IR" },
        },
        paragraph: {
          bidirectional: true,
          alignment: "start", // ALWAYS "start" with bidirectional: true (never "right")
          spacing: { line: 324, after: 160 }, // 1.35x line height
        },
      },
      heading1: {
        run: {
          font: { ascii: "Calibri", hAnsi: "Calibri", cs: "B Nazanin" },
          size: 36, // 18pt
          bold: true,
          color: "1E3A8A",
        },
        paragraph: {
          bidirectional: true,
          keepNext: true,
          keepLines: true,
          spacing: { before: 320, after: 120 },
        },
      },
    },
  },
  sections: [
    {
      properties: {
        page: {
          // ISO A4 (210mm x 297mm) - docx defaults to US Letter otherwise!
          size: {
            width: convertMillimetersToTwip(210),
            height: convertMillimetersToTwip(297),
          },
          margin: {
            top: convertMillimetersToTwip(25),
            right: convertMillimetersToTwip(25),
            bottom: convertMillimetersToTwip(25),
            left: convertMillimetersToTwip(25),
          },
        },
        titlePage: true,
      },
      children: [ /* ... */ ],
    },
  ],
});
```

---

## 2. Helper for Mixed Persian + English Paragraphs

Never put mixed Persian and English inside a single `TextRun`. Split spans cleanly:
- **Persian runs:** `rightToLeft: true`, `font: { ascii: "Calibri", hAnsi: "Calibri", cs: "B Nazanin", hint: "cs" }`, `language: { bidirectional: "fa-IR" }`
- **English/Code runs:** **omit `rightToLeft`** (or `rightToLeft: false`), `font: { ascii: "Calibri", hAnsi: "Calibri", cs: "B Nazanin" }`, `language: { value: "en-US" }`, and append `\u200E` (LRM) if ending with `+`, `-`, `/`, `%`, etc.

You can reuse the tokenizer from [../scripts/bidi_text.mjs](../scripts/bidi_text.mjs) (`splitBidiSegments(text)`) to convert any mixed string into clean Persian/English runs automatically!

```javascript
import { splitBidiSegments } from "../scripts/bidi_text.mjs";

function makeRtlRuns(text, opts = {}) {
  const {
    asciiFont = "Calibri",
    csFont = "B Nazanin",
    codeFont = "Consolas",
    size = 22,
    bold = false,
    color,
  } = opts;

  return splitBidiSegments(text).map((seg) => {
    if (seg.kind === "code") {
      return new TextRun({
        text: seg.text,
        font: { ascii: codeFont, hAnsi: codeFont, cs: codeFont },
        size: size - 2,
        shading: { type: ShadingType.CLEAR, fill: "F1F5F9" },
      });
    }
    if (seg.kind === "ltr") {
      return new TextRun({
        text: seg.text,
        // NO rightToLeft here!
        bold,
        color,
        size,
        font: { ascii: asciiFont, hAnsi: asciiFont, cs: csFont },
        language: { value: "en-US" },
      });
    }
    return new TextRun({
      text: seg.text,
      rightToLeft: true,
      bold,
      color,
      size,
      font: { ascii: asciiFont, hAnsi: asciiFont, cs: csFont, hint: "cs" },
      language: { bidirectional: "fa-IR" },
    });
  });
}
```

---

## 3. RTL Tables in `docx` npm (see [tables-standards.md](./tables-standards.md))

- Set `visuallyRightToLeft: true` on `Table` (`<w:bidiVisual/>`).
- Set `layout: TableLayoutType.FIXED` + `columnWidths: [...]` + explicit `width` on each `TableCell`.
- Set `margins: { top: 100, bottom: 100, left: 140, right: 140 }` on `Table` (or per-cell padding) so text never touches borders.
- Set `tableHeader: true` on header `TableRow` and `cantSplit: true` on every `TableRow`.
- Add a caption paragraph **above** the table with `keepNext: true`, and match each cell's alignment to its data type (`AlignmentType.START` + `bidirectional: true` for Persian/numeric RTL cells, `AlignmentType.LEFT` without `bidirectional` for code/IDs, `CENTER` for short statuses; never `AlignmentType.RIGHT` on `bidirectional: true` paragraphs!).

---

## 4. Known `docx` npm Gaps Fixed by `patch_docx_rtl.mjs`

Depending on the `docx` version, some OOXML properties may be missing or incomplete:
1. `<w:szCs>` and `<w:bCs>` on `docDefaults` and runs where only `size`/`bold` was emitted.
2. `<w:bidi/>` and `<w:rtlGutter/>` inside `<w:sectPr>`.
3. Leftover `*Theme` font attributes in default styles.
4. `<w:cs/>` accidentally emitted or missing `w:hint="cs"` on RTL runs.

**Always run after packing:**
```bash
node scripts/patch_docx_rtl.mjs draft.docx final.docx --cs-font "B Nazanin" --ascii-font "Calibri" --lang-bidi "fa-IR" --a4
node scripts/audit_docx.mjs final.docx
```
