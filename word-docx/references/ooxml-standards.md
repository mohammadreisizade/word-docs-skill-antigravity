# OOXML (ECMA-376 / ISO/IEC 29500) WordprocessingML Standards

## 1. Conformance Class: Transitional vs. Strict
- **Use ISO/IEC 29500 Transitional** (`http://schemas.openxmlformats.org/wordprocessingml/2006/main`) for general production documents. Microsoft Word (desktop & web), LibreOffice, Google Docs, `python-docx`, and `docx` (npm) all target Transitional.
- **ISO/IEC 29500 Strict** (`http://purl.oclc.org/ooxml/wordprocessingml/main`) omits legacy VML (`w:pict`) and transitional compatibility quirks; use only when mandated by an archival specification that explicitly validates against Strict schemas.
- Even inside Transitional documents, **always use DrawingML** (`<w:drawing>` / `<wp:inline>` / `<a:graphic>`) for images instead of legacy VML (`<w:pict>`).

---

## 2. Open Packaging Conventions (OPC) Structure

Minimum valid `.docx` ZIP package parts:
```text
[Content_Types].xml
_rels/.rels
docProps/core.xml                 # Title, author, subject, keywords, timestamps
docProps/app.xml                  # Application metadata
word/document.xml                 # Main document body
word/styles.xml                   # docDefaults + semantic styles
word/settings.xml                 # compatibilityMode, updateFields, themeFontLang, mirrorMargins
word/fontTable.xml                # Font declarations
word/numbering.xml                # Needed if lists are used
word/theme/theme1.xml             # Optional if fonts are explicitly defined (recommended for full Word UI support)
word/header1.xml / footer1.xml    # Optional headers/footers
word/_rels/document.xml.rels      # Relationships to styles, numbering, settings, headers, footers, images, hyperlinks
```

### Mandatory Relationship Checks
- Every image, header, footer, hyperlink, `styles.xml`, `settings.xml`, `numbering.xml`, and `fontTable.xml` referenced in `document.xml` MUST have a matching `<Relationship>` in `word/_rels/document.xml.rels` and an `<Override>` (or `<Default>`) entry in `[Content_Types].xml`.
- External hyperlinks require `TargetMode="External"` on the `<Relationship>` element.

---

## 3. Strict XSD Child Element Sequence Order (`wml.xsd`)

Microsoft Word and `OpenXmlValidator` enforce `<xsd:sequence>` order. Out-of-order elements can trigger "We found unreadable content" repair dialogs.

### A. Paragraph Properties (`<w:pPr>` / `CT_PPrBase`)
Must appear in this relative order:
```text
pStyle -> keepNext -> keepLines -> pageBreakBefore -> framePr -> widowControl ->
numPr -> pBdr -> shd -> tabs -> suppressAutoHyphens -> kinsoku -> wordWrap ->
overflowPunct -> topLinePunct -> autoSpaceDE -> autoSpaceDN -> bidi ->
adjustRightInd -> snapToGrid -> spacing -> ind -> contextualSpacing ->
mirrorIndents -> suppressOverlap -> jc -> textDirection -> textAlignment ->
textboxTightWrap -> outlineLvl -> divId -> cnfStyle -> rPr -> sectPr -> pPrChange
```
> **Critical rules:** `<w:pPr>` must be the **first** child of `<w:p>`. Inside `<w:pPr>`, `<w:bidi/>` comes **before** `<w:spacing>`, `<w:ind>`, and `<w:jc>`; `<w:rPr>` comes near the end; `<w:sectPr>` (for mid-document section breaks) is **last** before `pPrChange`.

### B. Run Properties (`<w:rPr>` / `EG_RPrBase`)
Must appear in this relative order:
```text
rStyle -> rFonts -> b -> bCs -> i -> iCs -> caps -> smallCaps -> strike -> dstrike ->
outline -> shadow -> emboss -> imprint -> noProof -> snapToGrid -> vanish -> webHidden ->
color -> spacing -> w -> kern -> position -> sz -> szCs -> highlight -> u -> effect ->
bdr -> shd -> fitText -> vertAlign -> rtl -> cs -> em -> lang -> eastAsianLayout ->
specVanish -> oMath -> rPrChange
```
> **Critical rules:** `<w:rPr>` must be the **first** child of `<w:r>`. `<w:rFonts>` precedes `b`/`bCs`/`i`/`iCs`/`color`/`sz`/`szCs`; `<w:rtl/>` precedes `<w:cs/>` and `<w:lang/>`.

### C. Table Properties (`<w:tblPr>` / `CT_TblPrBase`)
```text
tblStyle -> tblpPr -> tblOverlap -> bidiVisual -> tblStyleRowBandSize ->
tblStyleColBandSize -> tblW -> jc -> tblCellSpacing -> tblInd -> tblBorders ->
shd -> tblLayout -> tblCellMar -> tblLook -> tblCaption -> tblDescription -> tblPrChange
```
> Inside `<w:tbl>`: `<w:tblPr>` -> `<w:tblGrid>` -> `<w:tr>` (1 or more).
> Inside `<w:trPr>`: `cnfStyle -> divId -> gridBefore -> gridAfter -> wBefore -> wAfter -> cantSplit -> trHeight -> tblHeader -> tblCellSpacing -> jc -> hidden`.
> Inside `<w:tcPr>`: `cnfStyle -> tcW -> gridSpan -> hMerge -> vMerge -> tcBorders -> shd -> noWrap -> tcMar -> textDirection -> tcFitText -> vAlign -> hideMark -> headers`.

### D. Section Properties (`<w:sectPr>` / `CT_SectPr`)
```text
headerReference -> footerReference -> footnotePr -> endnotePr -> type ->
pgSz -> pgMar -> paperSrc -> pgBorders -> lnNumType -> pgNumType -> cols ->
formProt -> vAlign -> noEndnote -> titlePg -> textDirection -> bidi ->
rtlGutter -> docGrid -> printerSettings -> sectPrChange
```

### E. Document Settings (`<w:settings>` / `CT_Settings`)
Key settings in exact schema sequence:
```text
writeProtection -> view -> zoom -> removePersonalInformation -> removeDateAndTime ->
doNotDisplayPageBoundaries -> ... -> mirrorMargins -> ... -> evenAndOddHeaders ->
... -> updateFields -> ... -> footnotePr -> endnotePr -> compat -> ... ->
themeFontLang -> clrSchemeMapping -> ... -> doNotAutoCompressPictures
```
Recommended `<w:settings>` inclusions:
```xml
<w:evenAndOddHeaders/> <!-- only when odd/even headers differ -->
<w:updateFields w:val="true"/>
<w:compat>
  <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
  <w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>
</w:compat>
<w:themeFontLang w:val="en-US" w:bidi="fa-IR"/>
```

---

## 4. Units & Standard Page Geometry

### OOXML Measurement Units
| Unit | Used In | Conversion |
| :--- | :--- | :--- |
| **dxa (twips)** | Margins, page size, indents, spacing before/after, table widths | `1 pt = 20 dxa`; `1 inch = 1440 dxa`; `1 cm ≈ 567 dxa`; `1 mm ≈ 56.693 dxa` |
| **half-points** | `w:sz`, `w:szCs` | `12 pt = 24`; `11 pt = 22`; `10 pt = 20` |
| **eighth-points** | Borders (`w:sz` inside `<w:top>`, etc.) | `0.5 pt = 4`; `1 pt = 8`; `1.5 pt = 12` |
| **240ths of a line** | `w:spacing/@w:line` when `w:lineRule="auto"` | `1.0x = 240`; `1.15x = 276`; `1.35x = 324`; `1.5x = 360` |
| **EMU** | DrawingML image dimensions (`wp:extent`, `a:ext`) | `1 inch = 914400 EMU`; `1 pt = 12700 EMU`; `1 px (96 DPI) = 9525 EMU` |
| **fiftieths of a percent** | Percentage widths (`w:type="pct"`) | `100% = 5000`; `50% = 2500` |

### Standard Page Sizes (`<w:pgSz>`)
- **ISO A4 Portrait (Standard for Persian / International):** `w:w="11906" w:h="16838"` (`210mm × 297mm`)
- **ISO A4 Landscape:** `w:w="16838" w:h="11906" w:orient="landscape"`
- **US Letter Portrait:** `w:w="12240" w:h="15840"` (`8.5" × 11"`)
- **Standard Margins (`<w:pgMar>`):**
  - Balanced 2.5 cm (`~1 in`): `w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"`
  - With book binding gutter (`0.5 in` = `720 dxa`): add `w:gutter="720"` and `<w:rtlGutter/>` in `<w:sectPr>` (plus `<w:mirrorMargins/>` in `settings.xml` for duplex printing).

---

## 5. Semantic Styles & Fields

### Essential Style Architecture (`styles.xml`)
Define styles cleanly instead of repeating raw formatting on every paragraph:
- `docDefaults`: Base font (`w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia`), base size (`w:sz`, `w:szCs`), `<w:lang w:val="en-US" w:bidi="fa-IR"/>`, `<w:widowControl/>`.
- `Normal`: Inherits defaults, explicit `<w:bidi/>` for RTL documents, comfortable line height (`w:line="324"` or `"336"` for Persian), `w:spacing w:after="160"`.
- `Heading1`, `Heading2`, `Heading3`:
  - Include `<w:keepNext/>`, `<w:keepLines/>`, `<w:outlineLvl w:val="0"/>` (for H1, `1` for H2, `2` for H3) — **essential for Navigation Pane, Word TOC generation, and PDF bookmarks!**
  - Set `<w:next w:val="Normal"/>` so hitting Enter in Word returns to body style.
- `CodeBlock` (paragraph style) & `InlineCode` (character style):
  - `CodeBlock`: **NO `<w:bidi/>`**, `<w:jc w:val="left"/>`, monospace font (`Consolas`, `Courier New`), light shading (`w:fill="F6F8FA"`), border, `<w:keepLines/>` for short blocks.
  - `InlineCode`: Character style (`w:type="character"`), monospace font in **all** slots (`ascii`, `hAnsi`, `cs`), **no `<w:rtl/>`**, subtle shading.
- `Quote` / `Callout`: Logical start border (`w:pBdr` on `right` in RTL), logical start indent (`w:ind w:start="480"`), soft background shading.

### Dynamic Fields (`PAGE`, `NUMPAGES`, `PAGEREF`, `TOC`) & Multi-Section Breaks
- Always represent Word fields using `w:fldChar` (`begin` -> `instrText` -> `separate` -> cached display text -> `end`) or `<w:fldSimple>`, and set `<w:updateFields w:val="true"/>` in `settings.xml`.
- For Persian page numbers inside RTL footers: separate the Persian label (`"صفحه "`), the `PAGE` field, `" از "`, and the `NUMPAGES` field into distinct runs inside a `<w:bidi/>` paragraph so Word does not reverse `"از"` and the numbers.
- **RTL Multi-Level Bookmark TOC (`addTableOfContents`):** Wrap `Heading1`/`Heading2` runs with OOXML bookmarks (`<w:bookmarkStart w:id="..." w:name="_Toc_..."/> ... <w:bookmarkEnd/>`), then build TOC entries with `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9400"/></w:tabs>`, internal `<w:hyperlink w:anchor="_Toc_...">`, `<w:tab/>`, and `PAGEREF _Toc_... \h` fields inside `<w:sdt>`.
- **Mid-Document Portrait ↔ Landscape Section Transitions:** Terminate the outgoing section inside a spacer paragraph's `<w:pPr><w:sectPr>...</w:sectPr></w:pPr>` (repeating `headerReference`, `footerReference`, `<w:bidi/>`, and omitting `<w:titlePg/>` after section 1 so headers/footers remain visible across Landscape pages).
