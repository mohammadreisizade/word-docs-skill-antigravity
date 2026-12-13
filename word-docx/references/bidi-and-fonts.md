# Bidirectional (RTL/LTR) & Mixed-Script Font Standards

This reference details the exact mechanics of Microsoft Word / OOXML rendering for Right-to-Left (Persian, Arabic, Hebrew) documents mixed with Left-to-Right (English, numbers, URLs, code), plus **ISIRI 9147** Persian typography rules.

---

## 1. Why Mixed English Breaks Fonts & RTL in Word

### A. Font Corruption Mechanisms
In OOXML (`ECMA-376 §17.3.2.26`), `<w:rFonts>` does not store a single font—it routes characters by Unicode range across 4 slots + 4 theme references:

| Slot Attribute | Theme Override | Applies To |
| :--- | :--- | :--- |
| `w:ascii` | `w:asciiTheme` | Basic Latin (`U+0000`–`U+007F`): English letters, ASCII digits, basic punctuation |
| `w:hAnsi` | `w:hAnsiTheme` | High ANSI / Extended Latin (`U+0080`–`U+00FF`, typographic quotes, dashes) |
| `w:cs` | `w:cstheme` | Complex Scripts: Persian/Arabic (`U+0600`–`U+06FF`, `U+FB50`–`U+FEFF`), Hebrew, etc. |
| `w:eastAsia` | `w:eastAsiaTheme` | CJK characters |

And `<w:rPr>` stores **separate size/weight/italic properties**:
- Latin/ASCII uses: `w:sz`, `w:b`, `w:i`
- Complex Script uses: `w:szCs`, `w:bCs`, `w:iCs`

**The 5 classic causes of mixed-English font breakage:**
1. **`theme` attribute leak (`w:cstheme="minorBidi"`, `w:asciiTheme="minorHAnsi"`):** Even if you set `w:cs="Vazirmatn"`, leftover `*Theme` attributes in `docDefaults` or `Normal` let `word/theme/theme1.xml` win! Always remove `asciiTheme`, `hAnsiTheme`, `cstheme`, `eastAsiaTheme` when applying explicit fonts.
2. **Partial `<w:rFonts>` declaration:** `python-docx`'s `run.font.name = "Vazirmatn"` only writes `w:ascii` and `w:hAnsi`, leaving `w:cs` unset—so Persian falls back to Times New Roman/Arial. Conversely, setting only `w:cs` causes English to fall back to Calibri/Aptos!
3. **`<w:sz>` without `<w:szCs>` (or `<w:b>` without `<w:bCs>`):** English renders at 14pt bold while Persian stays at 11pt regular on the same line.
4. **`<w:cs/>` flag leakage on English runs (`ECMA-376 §17.3.2.7`):** Adding `<w:cs/>` inside `<w:rPr>` forces Complex Script formatting (`w:cs` font, `w:szCs`) onto **all** characters in that run—even Latin ASCII! Never put `<w:cs/>` on English runs.
5. **Missing `w:hint` on neutral-heavy runs:** `<w:rFonts ... w:hint="cs"/>` guides Word to format spaces/punctuation inside Persian runs with the `w:cs` font rather than `w:hAnsi`.

### B. Font Pairing Recommendations

| Use Case | `w:cs` (Persian/Arabic) | `w:ascii` & `w:hAnsi` (English) | Inline Code | `sz` vs `szCs` Ratio |
| :--- | :--- | :--- | :--- | :--- |
| **Default Standard (Persian Official/Academic)** | `B Nazanin` | `Calibri` or `Times New Roman` | `Consolas` | `szCs` = `sz` + 2pt (e.g., 13pt `cs` with 11pt `ascii`) |
| **Modern Unified (Web/Technical)** | `Vazirmatn` | `Vazirmatn` | `Consolas` / `Cascadia Mono` | 1:1 (e.g., 11pt / 11pt) |
| **Modern Paired** | `Vazirmatn` or `IRANSansX` | `Segoe UI` or `Inter` or `Calibri` | `Consolas` | 1:1 |

> **Do not silently swap to `Tahoma`:** Keep the chosen standard font (`B Nazanin` default or `Vazirmatn`) unified across `docDefaults`, styles, headers/footers, numbering, and tables—even if the font is not preinstalled on a headless build machine.

> **Italic warning for Persian:** Most Persian fonts lack native italic glyphs; Word synthesizes an ugly slant when `<w:iCs/>` is set. Set `<w:i/>` on embedded English runs if italic is desired, and avoid `<w:iCs/>` on Persian runs (use bold, color, or guillemets `«...»` for emphasis instead).

---

## 2. Why Mixed English Breaks RTL Layout

### A. Paragraph vs. Run Markup Matrix

| Element Context | `<w:pPr>` | `<w:rPr>` on Persian Run | `<w:rPr>` on Embedded English/Code Run |
| :--- | :--- | :--- | :--- |
| **RTL Paragraph (Persian/Arabic prose)** | `<w:bidi/>` + `<w:jc w:val="start"/>` | `<w:rtl/>`, `w:hint="cs"`, `w:lang w:bidi="fa-IR"` | **NO `<w:rtl/>`**, **NO `<w:cs/>`**, `w:lang w:val="en-US"` |
| **LTR Paragraph inside RTL Doc (Code block, English quote, URL)** | **NO `<w:bidi/>`** (or `<w:bidi w:val="0"/>`), `<w:jc w:val="left"/>` | (If Persian inside LTR: `<w:rtl/>`, `w:lang w:bidi="fa-IR"`) | **NO `<w:rtl/>`**, **NO `<w:cs/>`**, `w:lang w:val="en-US"` |
| **Table Cell (RTL data)** | `<w:bidi/>` + `<w:jc w:val="start"/>` | `<w:rtl/>` | **NO `<w:rtl/>`**, **NO `<w:cs/>`** |
| **Table Cell (Pure English ID / Code / Metric)** | **NO `<w:bidi/>`**, `<w:jc w:val="left"/>` or `"center"` | — | **NO `<w:rtl/>`**, **NO `<w:cs/>`** |

### B. Alignment Rule (`start` vs. why `right` breaks in Word!)
- In ECMA-376 (`§17.3.1.13`), `w:jc="start"` resolves cleanly to the **right** edge when `<w:bidi/>` is active and left edge when LTR.
- **CRITICAL MICROSOFT WORD BUG WITH `w:jc="right"` UNDER `<w:bidi/>`:** In Microsoft Word (`compatibilityMode="15"`), putting physical `<w:jc w:val="right"/>` on a `<w:bidi/>` paragraph **flips or misaligns** text—causing `ListParagraph` items (`<w:numPr>`) to align **left**, and short paragraphs, headings, and RTL table cells to render left-shifted or centered!
  - **ALWAYS use `<w:jc w:val="start"/>`** on RTL `<w:bidi/>` paragraphs, headings, `Normal` style, `ListParagraph` items, and RTL table cells—NEVER `<w:jc w:val="right"/>`.
  - Never use `<w:numFmt w:val="hindiNumbers"/>` (Word renders Devanagari `१, २, ३`); use `"decimal"`. Never use `\* hindi` in `SEQ` fields; use `\* ARABIC`.
  - Avoid `w:jc="both"` (full justification) on narrow table columns or paragraphs packed with long English words/URLs, which stretch spaces awkwardly.

### C. Whitespace Preservation (`xml:space="preserve"`)
XML parsers strip leading/trailing spaces inside `<w:t>` unless `xml:space="preserve"` is present!
```xml
<!-- WRONG: Space before "Word" is lost -> "فایلWord" -->
<w:r><w:t>فایل </w:t></w:r><w:r><w:t>Word</w:t></w:r>

<!-- CORRECT -->
<w:r><w:t xml:space="preserve">فایل </w:t></w:r><w:r><w:t>Word</w:t></w:r>
```

---

## 3. Neutral Punctuation & Unicode BiDi Control Characters

The Unicode Bidirectional Algorithm (UBA, UAX #9) treats spaces, digits, and punctuation (`+ - / : . , ( ) [ ]`) as weak or neutral. When an English token containing weak/neutral characters sits inside RTL text, use minimal, targeted directional marks:

| Character | Code | When to Use | Example |
| :--- | :--- | :--- | :--- |
| **LRM** (Left-to-Right Mark) | `\u200E` | After embedded LTR tokens ending in operators/symbols (`+`, `-`, `/`, `%`) or around number ranges (`10-20`) | `زبان C++\u200E است.` / `بازه \u200E10-20\u200E روز` |
| **RLM** (Right-to-Left Mark) | `\u200F` | Before trailing Persian punctuation following an English run, or at the start of an RTL paragraph that opens with an English brand/name (helps heuristic renderers) | `\u200FPython یک زبان است.` / `فایل report.docx\u200F.` |
| **ZWNJ** (Zero-Width Non-Joiner / نیم‌فاصله) | `\u200C` | Persian morphological prefixes/suffixes and compounds (`می‌شود`, `کتاب‌ها`, `برنامه‌نویسی`, `هٔ`) | Never replace with space or underscore |
| **NBSP** (Non-Breaking Space) | `\u00A0` | Bind number + unit or title + name against awkward line breaks | `۱۰\u00A0مگابایت` |
| **LRI / RLI / FSI / PDI** | `\u2066`–`\u2069` | Isolating dynamic multi-word LTR spans containing internal spaces & punctuation (e.g., `(API v2.0 - beta)`) in modern Word 365/DirectWrite. Note: older Word/LibreOffice builds may ignore isolates, so prefer **run splitting** (`<w:r>` without `<w:rtl/>`) + `LRM`/`RLM`! | `\u2066API v2.0 - beta\u2069` |

### Common Tricky Cases & Exact Fix
1. **`C++` or `C#` or `v2.0+` in Persian:** Without `\u200E` after the trailing `+`, UBA treats `++` as neutral/weak and renders `++C`. Fix: append `\u200E` -> `"C++\u200E"`.
2. **Parentheses around English inside Persian (`در نسخه (v2.0) موجود است`):**
   - Put the opening `(` and closing `)` inside the Persian run (or keep the entire `(v2.0)` balanced within an LTR run if both parens belong to an English expression like `(see Section 2)`). Never put `(` in an RTL run and `)` inside an LTR run!
3. **Hyphenated versions / dates / ranges (`2026-12-13`, `10-20`, `UTF-8`):**
   - Keep `UTF-8` or `2026-12-13` inside a single LTR run (no `<w:rtl/>`); wrap numeric ranges like `10-20` with `\u200E10-20\u200E` so `10` and `20` do not swap visually (`20-10`).
4. **Slashes, route paths, `{Placeholders}`, and `(Term)؟` punctuation:**
   - Keep full paths, URLs (`https://example.com/a/b`), leading-slash routes (`/about`, `/api/events/`), and `{Template}` filenames (`{Province}_{SubID}.jpg`) in isolated LTR runs prefixed (when starting with `/` or `{`) and suffixed (when ending with `/`, `+`, `-`, `#`, `%`, `}`) with `LRM` (`\u200E`) so `/` and `{` never detach onto the RTL side.
   - Anchor closing parentheses or Persian punctuation (`؟`, `،`, `؛`, `.`, `:`) immediately following an English/LTR run (e.g., `(T&M)؟`, `(Requirements)`) with a leading `RLM` (`\u200F`) inside the trailing RTL punctuation chunk so `؟` and `)` never flip across line wraps.
   - Use paired `**bold**` inline spans cleanly (parsed into synchronized `<w:b/><w:bCs/>` runs) so raw markdown asterisks never leak into Word text.

---

## 4. ISIRI 9147 Persian Text & Digit Standards

When authoring Persian documents, normalize text cleanly (never alter inside English/code spans):
- **Standard Letters:**
  - Persian Kaf `ک` (`U+06A9`) — NOT Arabic Kaf `ك` (`U+0643`)
  - Persian Yeh `ی` (`U+06CC`) — NOT Arabic Yeh `ي` (`U+064A`) or Alef Maksura `ى` (`U+0649`)
  - Heh with Hamza above `هٔ` (`U+0647` + `U+0654`) for Ezafe on silent final `ه` (not `ه ی` or `ة`).
- **Persian Punctuation:**
  - Comma: `،` (`U+060C`) — NOT `,` in Persian prose
  - Semicolon: `؛` (`U+061B`) — NOT `;` in Persian prose
  - Question mark: `؟` (`U+061F`) — NOT `?` in Persian prose
  - Quotes: Guillemets `«متن»` (`U+00AB` / `U+00BB`) for primary quotes
- **Digit Policy (Pick one policy per document and stay consistent):**
  - *Persian Prose Policy (recommended for reports/letters):* Convert digits inside Persian prose to Persian digits (`۰`–`۹`, `U+06F0`–`U+06F9`), using `٫` (`U+066B`) for decimal and `٬` (`U+066C`) for thousands; keep ASCII digits `0`–`9` inside English identifiers, versions (`v2.1`), URLs, dates in ISO format (`2026-12-13`), and code!
  - *Technical/Hybrid Policy:* Keep ASCII `0`–`9` throughout technical specs if requested, or rely on Word `Context` numeral display carefully (note: explicit Unicode `۰`–`۹` in Persian prose is portable across Word, LibreOffice, macOS, and Google Docs, whereas Word's `Context` numeral option only works in desktop Word on Windows!).
