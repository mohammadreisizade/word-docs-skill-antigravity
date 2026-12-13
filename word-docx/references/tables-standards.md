# Word (`.docx`) Table Standards: OOXML, RTL/BiDi, Accessibility & Typography

Tables are the #1 source of broken layouts, inaccessible PDFs, and unreadable columns in `.docx` documents. Follow these four interlocking standard layers whenever designing or auditing Word tables.

---

## 1. OOXML Structural Standards (`ECMA-376 / ISO/IEC 29500`)

### A. Strict Element Hierarchy & Child Order
Inside `<w:tbl>`, children MUST appear in order:
1. `<w:tblPr>` — Table properties (`CT_TblPrBase` order: `tblStyle -> tblpPr -> tblOverlap -> bidiVisual -> tblStyleRowBandSize -> tblStyleColBandSize -> tblW -> jc -> tblCellSpacing -> tblInd -> tblBorders -> shd -> tblLayout -> tblCellMar -> tblLook -> tblCaption -> tblDescription`)
2. `<w:tblGrid>` — Master column grid (`<w:gridCol w:w="..."/>` for every logical column in `dxa`)
3. `<w:tr>` — One or more rows:
   - `<w:trPr>` (`cantSplit -> trHeight -> tblHeader -> ...`)
   - `<w:tc>` cells:
     - `<w:tcPr>` (`tcW -> gridSpan -> hMerge -> vMerge -> tcBorders -> shd -> noWrap -> tcMar -> textDirection -> tcFitText -> vAlign -> hideMark -> headers`)
     - One or more block elements (at least one `<w:p>` per cell — an empty `<w:tc/>` without `<w:p>` is invalid in Word!).

### B. Grid Widths, `tblLayout`, and Units
- **Fixed vs. Autofit:** Use `<w:tblLayout w:type="fixed"/>` paired with explicit `<w:tblW w:w="..." w:type="dxa"/>`, matching `<w:gridCol w:w="..."/>` values, and matching `<w:tcW w:w="..." w:type="dxa"/>` on every cell. This guarantees identical column proportions across **Microsoft Word**, **LibreOffice Writer**, and **Google Docs**.
- **Available width on ISO A4:**
  - **Portrait (`11906 dxa` wide):** With standard 22–25 mm (`1247–1417 dxa`) margins, usable table width is **`9072–9412 dxa`** (≈ 16–16.6 cm).
  - **Landscape (`16838 dxa` wide):** With 22 mm margins, usable table width jumps to **`~14344 dxa`** (≈ 25.3 cm). Switch wide multi-column tables (`>= 5` columns or dense analytical matrices) into an A4 Landscape section (`beginLandscapeSection()` / `landscape: "auto"`), moving the table's preceding heading into the Landscape section so it never strands orphaned on an empty page!
- **Prevent mid-word header wrapping & orphan multi-page tables:** Keep narrow index columns `>= 800 dxa` for `"ردیف"` or use compact `"کد"` (`~600 dxa`). Only bind Header + Row 0 (or small `<= 5`-row tables) with `<w:keepNext/>`—never set `keepNext` on every row of a multi-page table, which forces Word to kick the whole table onto the next page and orphan the preceding heading.
- **Grid consistency invariant:** In every `<w:tr>`, the sum of `(gridSpan || 1)` across cells MUST equal the number of `<w:gridCol>` elements in `<w:tblGrid>`, and the sum of `<w:tcW>` widths in every row MUST match total table width.
- **Row heights (`<w:trHeight>`):** Never use `w:hRule="exact"` for cells containing dynamic or wrapped text—use `atLeast` (or omit `trHeight`) so tall Persian ascenders/descenders or multi-line wrapped text are never clipped!

### C. Table Look & Style Bitmasks (`<w:tblLook>`)
Specify conditional formatting cleanly with both modern boolean attributes and transitional `w:val` bitmask:
```xml
<w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>
```
- `0x0020` = `firstRow`, `0x0040` = `lastRow`, `0x0080` = `firstColumn`, `0x0100` = `lastColumn`, `0x0200` = `noHBand` (suppress row banding), `0x0400` = `noVBand` (suppress column banding).

---

## 2. RTL & Bidirectional Table Standards

1. **Table Column Direction (`<w:bidiVisual/>`):**
   - Any table inside a Persian/Arabic RTL document MUST include `<w:bidiVisual/>` in `<w:tblPr>`.
   - Logical column `0` (first `<w:tc>` in XML) then renders visually on the **right** side of the page, column `1` to its left, etc.
2. **Per-Column Direction & Alignment Rules:**

| Column Data Type | `<w:pPr>` | Alignment (`<w:jc>`) | Notes |
| :--- | :--- | :--- | :--- |
| **Persian/Mixed Prose** | `<w:bidi/>` | `start` (never `right`!) | Word flips `w:jc="right"` under `<w:bidi/>`; always use `start` and split embedded English runs cleanly |
| **Pure English / Code / URL / ID** | **NO `<w:bidi/>`** | `left` | Prevents slashes/colons/paths (`a/b/c`, `C++`) from reordering |
| **Numbers / Currency / Percentages** | `<w:bidi/>` (RTL table) or **NO `<w:bidi/>`** (pure Latin column) | `start` (with `<w:bidi/>`) or `right` (only when NO `<w:bidi/>`) | Keep uniform decimal precision (e.g., `12.50` / `1,250.00`) and tabular numerals so digits align vertically! |
| **Short Status / Dates / Row `#`** | Match doc direction | `center` | Compact codes (`OK`, `فعال`, `2026-12-13`, `۱۴۰۵/۰۹/۲۲`) |

3. **Align Headers With Their Columns:** A numeric column aligns identically with its numbers (`start` in RTL or `right` without `<w:bidi/>`); a centered status column has a centered header; a Persian text column has a `start` (right-edge) header; a pure English/code column has a `left` header.
4. **Vertical Alignment (`<w:vAlign>`):**
   - Use `top` for multi-line descriptive/prose tables so rows read cleanly along the baseline.
   - Use `center` for compact single-line lookup/comparison/KPI tables.

---

## 3. Accessibility Standards (`WCAG 2.2 AA` / `PDF/UA` / `Section 508`)

1. **Data Only — Never Layout Tables:** Never use borderless tables solely to position columns, headers/footers, or side-by-side boxes. Use `<w:cols>`, `<w:tabs>`, or section geometry instead.
2. **Explicit & Repeating Header Row (`<w:tblHeader/>`):**
   - Mark the header row `<w:trPr>` with `<w:tblHeader/>`. Screen readers announce column headers for every data cell, PDF export emits `<TH>` structure tags, and Word repeats the header automatically across page breaks.
3. **No Mid-Row Page Splits (`<w:cantSplit/>`):**
   - Add `<w:cantSplit/>` to every `<w:trPr>` so a row never slices across a page boundary.
4. **Table Alt Text & Caption (`<w:tblCaption>`, `<w:tblDescription>`):**
   - Populate `<w:tblCaption w:val="..."/>` (Title) and `<w:tblDescription w:val="..."/>` (Description summarizing purpose/structure) inside `<w:tblPr>`.
5. **Simple Flat Grid (Avoid Merged/Split/Nested Cells):**
   - Avoid `<w:gridSpan>`, `<w:vMerge>`, `<w:hMerge>`, and nested tables (`<w:tbl>` inside `<w:tc>`) in data tables; they break screen-reader row/column announcement and Word Accessibility Checker. Split complex multi-header data into clean flat tables.
   - If a merged cell is unavoidable in a printed form, NEVER use deprecated `<w:hMerge>`; use `<w:gridSpan w:val="N"/>` and `<w:vMerge w:val="restart"/>` followed by `<w:vMerge/>` in continuation cells, preserving exact `<w:tblGrid>` math.
6. **No Blank Spacer Rows or Unexplained Blank Cells:**
   - Do not insert empty `<w:tr>` rows for spacing. Use `"—"` or `"ندارد"` instead of leaving cells blank when empty could be mistaken for missing data.

---

## 4. Typography, Borders, Shading & Captions

1. **Typography Scale:** Set table cell font size **0.5–1.5 pt smaller** than body text (e.g., `9.5–10 pt` for `11 pt` body; never below `8.5 pt`). Keep header text bold with high contrast (`≥ 4.5:1` — e.g., `#FFFFFF` on `#1E3A8A`, or `#0F172A` on `#E2E8F0`).
2. **Tabular Numerals (`w14:numSpacing`):** For dense financial/statistical tables using modern OpenType fonts (`Vazirmatn`, `Inter`, `Calibri`, `Segoe UI`), apply `<w14:numSpacing w14:val="tabular"/>` (with `mc:Ignorable="w14"`) and fixed decimal places so columns of numbers align digit-for-digit.
3. **Generous Cell Padding (`<w:tblCellMar>`):**
   - Never leave default zero/cramped padding. Set at least:
     - `top`: `100–120 dxa` (`5–6 pt`)
     - `bottom`: `100–120 dxa` (`5–6 pt`)
     - `left` / `right`: `140–180 dxa` (`7–9 pt`)
4. **Clean Border Presets (Avoid Heavy Grids):**
   - **Academic / Publication (Booktabs Style):** No outer left/right vertical borders and no `insideV` borders! Use a medium top border (`sz="8"`–`"12"`), a crisp rule under the header row (`sz="6"`–`"8"`), a bottom rule (`sz="8"`–`"12"`), and very faint or omitted `insideH` borders (`#E2E8F0`).
   - **Modern Corporate Grid:** Subtle outer/inner borders (`sz="4"`, `#E2E8F0` / `#CBD5E1`), distinct dark header background (`#1E3A8A`) or tinted header (`#F1F5F9`) with bold accent bottom border (`sz="8"`), plus subtle alternating row zebra banding (`#F8FAFC`, 3%–5% tint).
   - **Summary / Total Row:** Bold text, light tint (`#F1F5F9`), top border (`sz="6"` or `double`), and bottom border (`sz="12"`).
5. **Dynamic Captions Above Tables (`SEQ` + `<w:keepNext/>`):**
   - Place table captions **above** the table (opposite of figure captions, which go below).
   - Enable `<w:keepNext/>` on the caption paragraph so it never separates from the table across a page break.
   - Use a real Word `SEQ` field (`SEQ جدول \* ARABIC` or `SEQ Table \* ARABIC`) so cross-references and the Table of Tables auto-update!
