/**
 * Bidirectional (Persian/Arabic RTL + Mixed English LTR) Text & OOXML Helpers.
 * Ensures mixed English tokens never corrupt fonts, sizes, or RTL flow.
 */

export const LRM = "\u200E";
export const RLM = "\u200F";
export const ZWNJ = "\u200C";
export const NBSP = "\u00A0";

export const RTL_CHAR_RE = /[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]/;
export const PERSIAN_SPECIFIC_RE = /[\u067E\u0686\u0698\u06AF\u06A9\u06CC\u06F0-\u06F9]/;
export const LATIN_LETTER_RE = /[A-Za-z\u00C0-\u024F]/;

// Strip illegal XML 1.0 characters (keeps \t, \n, \r)
export function stripInvalidXmlChars(str) {
  return String(str).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "");
}

export function escapeXml(str) {
  return stripInvalidXmlChars(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

export function toPersianDigits(str) {
  return String(str).replace(/[0-9]/g, (d) => String.fromCharCode(0x06f0 + Number(d)));
}

/**
 * ISIRI 9147 normalization for Persian text (do NOT pass pure English/code blocks through this).
 */
export function normalizePersianRun(str, { persianDigits = false, persianPunctuation = false } = {}) {
  let out = String(str)
    .replace(/\u0643/g, "\u06A9") // Arabic Kaf -> Persian Kaf (ک)
    .replace(/[\u064A\u0649]/g, "\u06CC"); // Arabic Yeh / Alef Maksura -> Persian Yeh (ی)
  if (persianPunctuation) {
    out = out
      .replace(/,/g, "\u060C")
      .replace(/;/g, "\u061B")
      .replace(/\?/g, "\u061F");
  }
  if (persianDigits) {
    out = toPersianDigits(out);
  }
  return out;
}

// Matches inline backtick `code`, URLs, leading-slash routes, {Placeholders}, or English/technical/numeric-range tokens.
// Avoids swallowing trailing sentence punctuation (like `.`, `:`, `,`) into LTR tokens.
const URL_PAT = String.raw`https?:\/\/[^\s\u0600-\u06FF()<>«»،؛؟]*[^\s\u0600-\u06FF()<>«»،؛؟.,:;!?]`;
const ROUTE_PAT = String.raw`(?:^|(?<=[\s(\[«؛،:：]))\/[A-Za-z0-9._-]+(?:\/[A-Za-z0-9._-]*)*\/?`;
const PLACEHOLDER_PAT = String.raw`\{[A-Za-z_][A-Za-z0-9_-]*\}(?:[._:/-]?\{?[A-Za-z0-9_-]+\}?)*(?:\.[A-Za-z0-9]+)?`;
const LATIN_TOKEN = String.raw`[A-Za-z][A-Za-z0-9]*(?:[._:/-][A-Za-z0-9]+)*(?:\+{1,2}|#|\/)?`;
const CONTIG_WORD = String.raw`[A-Za-z0-9]+(?:[._:/-][A-Za-z0-9]+)*(?:\+{1,2}|#|\/)?`;
const INLINE_SPAN_RE = new RegExp(
  "(`[^`]+`|" +
  URL_PAT + "|" +
  ROUTE_PAT + "|" +
  PLACEHOLDER_PAT + "|" +
  LATIN_TOKEN + "(?:\\s+" + CONTIG_WORD + ")*|" +
  "\\d+[-–/]\\d+(?:[-–/]\\d+)*|" +
  "\\d+(?:\\.\\d+)+%?)",
  "g"
);

// Matches paired **bold** inline spans (does not cross newlines; leaves unmatched ** literal)
const INLINE_BOLD_RE = /\*\*([^\n*]+?(?:\*[^\n*]+?)*)\*\*/g;

function tokenizePlainBidi(input, {
  normalizePersian,
  persianDigitsInProse,
  persianPunctuationInProse,
  protectWeakTrailing,
  bold = false,
}) {
  const segments = [];
  let cursor = 0;

  for (const match of input.matchAll(INLINE_SPAN_RE)) {
    const start = match.index;
    const raw = match[0];

    if (start > cursor) {
      let rtlChunk = input.slice(cursor, start);
      if (normalizePersian) {
        rtlChunk = normalizePersianRun(rtlChunk, {
          persianDigits: persianDigitsInProse,
          persianPunctuation: persianPunctuationInProse,
        });
      }
      segments.push({ kind: "rtl", text: rtlChunk, bold });
    }

    if (raw.startsWith("`") && raw.endsWith("`") && raw.length >= 2) {
      let codeBody = raw.slice(1, -1);
      if (protectWeakTrailing && /[+\-/%#{}]$/.test(codeBody)) {
        codeBody += LRM;
      }
      if (/^[\/{]/.test(codeBody)) {
        codeBody = LRM + codeBody;
      }
      segments.push({ kind: "code", text: codeBody, bold });
    } else {
      let ltrBody = raw;
      // Protect ranges like 10-20, leading-slash routes (/about), curly placeholders ({Province}), or trailing operators (C++, /).
      if (/^\d+[-–]\d+$/.test(ltrBody)) {
        ltrBody = `${LRM}${ltrBody}${LRM}`;
      } else {
        if (/^[\/{]/.test(ltrBody)) {
          ltrBody = LRM + ltrBody;
        }
        if (protectWeakTrailing && /[+\-/%#{}]$/.test(ltrBody)) {
          ltrBody += LRM;
        }
      }
      segments.push({ kind: "ltr", text: ltrBody, bold });
    }
    cursor = start + raw.length;
  }

  if (cursor < input.length) {
    let tail = input.slice(cursor);
    if (normalizePersian) {
      tail = normalizePersianRun(tail, {
        persianDigits: persianDigitsInProse,
        persianPunctuation: persianPunctuationInProse,
      });
    }
    segments.push({ kind: "rtl", text: tail, bold });
  }

  return segments;
}

/**
 * Splits mixed RTL text into clean runs:
 * - "rtl": Persian/Arabic text + Persian punctuation
 * - "ltr": Embedded English phrases, URLs, route paths, {placeholders}, versions, numeric ranges
 * - "code": Inline `code` spans (without backticks)
 * Optionally parses paired **bold** spans cleanly across mixed scripts.
 */
export function splitBidiSegments(text, {
  normalizePersian = true,
  persianDigitsInProse = false,
  persianPunctuationInProse = false,
  protectWeakTrailing = true,
  anchorEdges = true,
  parseInlineMarkdown = true,
} = {}) {
  const input = String(text);
  const segOpts = {
    normalizePersian,
    persianDigitsInProse,
    persianPunctuationInProse,
    protectWeakTrailing,
  };

  let segments = [];
  if (!parseInlineMarkdown || !input.includes("**")) {
    segments = tokenizePlainBidi(input, { ...segOpts, bold: false });
  } else {
    // Extract backtick `code` spans first so `**inside code**` is never treated as bold markdown
    const codeMask = [];
    const masked = input.replace(/`[^`]+`/g, (m) => {
      const token = `\uE000CODE${codeMask.length}\uE001`;
      codeMask.push(m);
      return token;
    });
    const unmask = (s) => s.replace(/\uE000CODE(\d+)\uE001/g, (_, idx) => codeMask[Number(idx)]);

    let pos = 0;
    for (const m of masked.matchAll(INLINE_BOLD_RE)) {
      if (m.index > pos) {
        segments.push(...tokenizePlainBidi(unmask(masked.slice(pos, m.index)), { ...segOpts, bold: false }));
      }
      segments.push(...tokenizePlainBidi(unmask(m[1]), { ...segOpts, bold: true }));
      pos = m.index + m[0].length;
    }
    if (pos < masked.length) {
      segments.push(...tokenizePlainBidi(unmask(masked.slice(pos)), { ...segOpts, bold: false }));
    }
  }

  // Anchor mid-sentence & trailing neutral closing/punctuation tokens immediately following an LTR/code span (e.g., `(T&M)؟`, `API،`, `report.docx.`)
  if (anchorEdges && segments.length >= 2) {
    for (let i = 1; i < segments.length; i++) {
      const prev = segments[i - 1];
      const curr = segments[i];
      if (
        prev.kind !== "rtl" &&
        curr.kind === "rtl" &&
        !curr.text.startsWith(RLM) &&
        /^\s*[)\]}».,،؛:!؟]+(?=\s|$|[)\]}».,،؛:!؟])/.test(curr.text)
      ) {
        curr.text = RLM + curr.text;
      }
    }
  }

  if (anchorEdges && segments.length > 0) {
    // If RTL paragraph starts with an English/code run, anchor the paragraph edge with RLM
    if (segments[0].kind !== "rtl") {
      segments.unshift({ kind: "rtl", text: RLM, bold: false });
    }
    // If RTL paragraph ends with weak/neutral punctuation right after an LTR/code run, anchor it with RLM
    const last = segments[segments.length - 1];
    if (
      segments.length >= 2 &&
      last.kind === "rtl" &&
      !last.text.startsWith(RLM) &&
      !/[\u0621-\u064A\u067E\u0686\u0698\u06AF\u06A9\u06CC]/.test(last.text) &&
      /[.،؛:!؟)\]}»]/.test(last.text)
    ) {
      last.text = RLM + last.text;
    }
  }

  return segments;
}

/**
 * Generates an XML <w:t> element preserving leading/trailing whitespace safely.
 */
export function buildTextXml(text) {
  const clean = stripInvalidXmlChars(text);
  const needsPreserve = /^\s|\s$/.test(clean) || /\s{2,}/.test(clean);
  const attr = needsPreserve ? ' xml:space="preserve"' : "";
  return `<w:t${attr}>${escapeXml(clean)}</w:t>`;
}

/**
 * Builds strict ECMA-376 ordered <w:rPr> for RTL, LTR, or inline code runs.
 * Notice: NEVER emits <w:rtl/> or <w:cs/> on LTR/code runs, and ALWAYS keeps
 * ascii/hAnsi/cs + sz/szCs + b/bCs synchronized so mixed English never shifts fonts.
 */
export function buildRunPropertiesXml({
  kind = "rtl", // "rtl" | "ltr" | "code"
  asciiFont = "Calibri",
  csFont = "B Nazanin",
  codeFont = "Consolas",
  sizePt = 11,
  csSizePt = null,
  bold = false,
  italic = false,
  color = null,
  underline = false,
  shadingFill = null,
  langLatin = "en-US",
  langBidi = "fa-IR",
  rStyle = null,
} = {}) {
  const halfPts = String(Math.round(sizePt * 2));
  const halfPtsCs = String(Math.round((csSizePt ?? sizePt) * 2));
  const parts = [];

  if (rStyle) parts.push(`<w:rStyle w:val="${escapeXml(rStyle)}"/>`);

  if (kind === "code") {
    const codeHalf = String(Math.max(16, Math.round((sizePt - 1) * 2)));
    parts.push(
      `<w:rFonts w:ascii="${escapeXml(codeFont)}" w:hAnsi="${escapeXml(codeFont)}" w:cs="${escapeXml(codeFont)}" w:eastAsia="${escapeXml(codeFont)}"/>`
    );
    if (bold) parts.push("<w:b/><w:bCs/>");
    if (color) parts.push(`<w:color w:val="${escapeXml(color)}"/>`);
    parts.push(`<w:sz w:val="${codeHalf}"/><w:szCs w:val="${codeHalf}"/>`);
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(shadingFill || "F1F5F9")}"/>`);
    parts.push(`<w:lang w:val="${escapeXml(langLatin)}"/>`);
    return `<w:rPr>${parts.join("")}</w:rPr>`;
  }

  const hintAttr = kind === "rtl" ? ' w:hint="cs"' : "";
  parts.push(
    `<w:rFonts w:ascii="${escapeXml(asciiFont)}" w:hAnsi="${escapeXml(asciiFont)}" w:cs="${escapeXml(csFont)}" w:eastAsia="${escapeXml(asciiFont)}"${hintAttr}/>`
  );

  if (bold) parts.push("<w:b/><w:bCs/>");
  if (italic && kind === "ltr") parts.push("<w:i/>"); // avoid distorted w:iCs on Persian
  if (color) parts.push(`<w:color w:val="${escapeXml(color)}"/>`);
  parts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPtsCs}"/>`);
  if (underline) parts.push('<w:u w:val="single"/>');
  if (shadingFill) parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(shadingFill)}"/>`);

  if (kind === "rtl") {
    parts.push("<w:rtl/>");
    parts.push(`<w:lang w:bidi="${escapeXml(langBidi)}"/>`);
  } else {
    parts.push(`<w:lang w:val="${escapeXml(langLatin)}"/>`);
  }

  return `<w:rPr>${parts.join("")}</w:rPr>`;
}

/**
 * Converts mixed Persian + English text into an RTL paragraph (<w:p>) with
 * strictly ordered <w:pPr>, <w:bidi/>, and properly isolated runs.
 */
export function buildRtlParagraphXml(text, {
  styleId = null,
  align = "start", // "start" | "center" | "both" | "end" | "left" ("start" = right in RTL <w:bidi/>)
  keepNext = false,
  keepLines = false,
  pageBreakBefore = false,
  numPr = null, // { numId, ilvl }
  spaceBefore = null,
  spaceAfter = null,
  line = null,
  indentStart = null,
  indentEnd = null,
  pBdr = null,
  shadingFill = null,
  tabsXml = null,
  bookmarks = null, // { id, name }
  runOpts = {},
  segmentOpts = {},
} = {}) {
  const pPr = [];
  if (styleId) pPr.push(`<w:pStyle w:val="${escapeXml(styleId)}"/>`);
  if (keepNext) pPr.push("<w:keepNext/>");
  if (keepLines) pPr.push("<w:keepLines/>");
  if (pageBreakBefore) pPr.push("<w:pageBreakBefore/>");
  pPr.push("<w:widowControl/>");
  if (numPr) {
    pPr.push(`<w:numPr><w:ilvl w:val="${numPr.ilvl ?? 0}"/><w:numId w:val="${numPr.numId}"/></w:numPr>`);
  }
  if (pBdr) pPr.push(pBdr);
  if (shadingFill) pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(shadingFill)}"/>`);
  if (tabsXml) pPr.push(tabsXml);
  pPr.push("<w:bidi/>");
  if (spaceBefore !== null || spaceAfter !== null || line !== null) {
    const attrs = [];
    if (spaceBefore !== null) attrs.push(`w:before="${spaceBefore}"`);
    if (spaceAfter !== null) attrs.push(`w:after="${spaceAfter}"`);
    if (line !== null) attrs.push(`w:line="${line}" w:lineRule="auto"`);
    pPr.push(`<w:spacing ${attrs.join(" ")}/>`);
  }
  if (indentStart !== null || indentEnd !== null) {
    const attrs = [];
    if (indentStart !== null) attrs.push(`w:start="${indentStart}"`);
    if (indentEnd !== null) attrs.push(`w:end="${indentEnd}"`);
    pPr.push(`<w:ind ${attrs.join(" ")}/>`);
  }
  if (align) pPr.push(`<w:jc w:val="${escapeXml(align)}"/>`);

  const segments = splitBidiSegments(text, segmentOpts);
  const runsXml = segments.map((seg) => {
    const rPrXml = buildRunPropertiesXml({
      ...runOpts,
      bold: Boolean(runOpts.bold || seg.bold),
      kind: seg.kind,
    });
    return `<w:r>${rPrXml}${buildTextXml(seg.text)}</w:r>`;
  }).join("");

  const bmStart = bookmarks ? `<w:bookmarkStart w:id="${escapeXml(bookmarks.id)}" w:name="${escapeXml(bookmarks.name)}"/>` : "";
  const bmEnd = bookmarks ? `<w:bookmarkEnd w:id="${escapeXml(bookmarks.id)}"/>` : "";

  return `<w:p><w:pPr>${pPr.join("")}</w:pPr>${bmStart}${runsXml}${bmEnd}</w:p>`;
}

/**
 * Builds a pure LTR paragraph (for standalone code blocks, English quotes, URLs, formulas).
 * Explicitly sets <w:bidi w:val="0"/> so docDefaults/Normal <w:bidi/> never leaks in.
 */
export function buildLtrParagraphXml(text, {
  styleId = null,
  align = "left",
  keepNext = false,
  keepLines = false,
  spaceBefore = null,
  spaceAfter = null,
  line = null,
  indentLeft = null,
  pBdr = null,
  shadingFill = null,
  runOpts = {},
} = {}) {
  const pPr = [];
  if (styleId) pPr.push(`<w:pStyle w:val="${escapeXml(styleId)}"/>`);
  if (keepNext) pPr.push("<w:keepNext/>");
  if (keepLines) pPr.push("<w:keepLines/>");
  pPr.push("<w:widowControl/>");
  if (pBdr) pPr.push(pBdr);
  if (shadingFill) pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(shadingFill)}"/>`);
  pPr.push('<w:bidi w:val="0"/>');
  if (spaceBefore !== null || spaceAfter !== null || line !== null) {
    const attrs = [];
    if (spaceBefore !== null) attrs.push(`w:before="${spaceBefore}"`);
    if (spaceAfter !== null) attrs.push(`w:after="${spaceAfter}"`);
    if (line !== null) attrs.push(`w:line="${line}" w:lineRule="auto"`);
    pPr.push(`<w:spacing ${attrs.join(" ")}/>`);
  }
  if (indentLeft !== null) pPr.push(`<w:ind w:left="${indentLeft}"/>`);
  pPr.push(`<w:jc w:val="${escapeXml(align)}"/>`);

  const rPrXml = buildRunPropertiesXml({ kind: "ltr", ...runOpts });
  return `<w:p><w:pPr>${pPr.join("")}</w:pPr><w:r>${rPrXml}${buildTextXml(text)}</w:r></w:p>`;
}
