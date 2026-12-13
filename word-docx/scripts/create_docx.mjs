/**
 * Zero-dependency OOXML (.docx) Document Builder tailored for RTL/Persian + Mixed English
 * and full ECMA-376 / WCAG 2.2 / Typography standards.
 */
import { writeZip } from "./lib/zip.mjs";
import {
  escapeXml,
  buildTextXml,
  buildRunPropertiesXml,
  buildRtlParagraphXml,
  buildLtrParagraphXml,
  normalizePersianRun,
  RTL_CHAR_RE,
  RLM,
} from "./bidi_text.mjs";

export class WordDocumentBuilder {
  constructor({
    title = "Untitled Document",
    subject = "",
    creator = "Antigravity Word Skill",
    keywords = "",
    fontPreset = "b-nazanin", // "b-nazanin" | "vazirmatn"
    asciiFont = null,
    csFont = null,
    codeFont = "Consolas",
    bodySizePt = 11,
    csBodySizePt = null,
    langLatin = "en-US",
    langBidi = "fa-IR",
    rtl = true,
    pageSize = "A4", // "A4" | "LETTER"
    landscape = false,
    marginsMm = { top: 22, right: 22, bottom: 22, left: 22, header: 12, footer: 12, gutter: 0 },
    rtlGutter = false,
    titlePage = true,
    headerText = null,
    footerLabel = "صفحه",
    footerTotalLabel = "از",
    persianDigits = false,
    primaryColor = "1E3A8A",
    accentColor = "0F766E",
    textColor = "1F2937",
  } = {}) {
    const isVazirPreset = String(fontPreset).toLowerCase().includes("vazir");
    const resolvedCsFont = csFont ?? (isVazirPreset ? "Vazirmatn" : "B Nazanin");
    const resolvedAsciiFont = asciiFont ?? (isVazirPreset ? "Vazirmatn" : "Calibri");
    const resolvedCsBodySizePt = csBodySizePt ?? (/nazanin/i.test(resolvedCsFont) ? bodySizePt + 2 : bodySizePt);

    this.opts = {
      title,
      subject,
      creator,
      keywords,
      asciiFont: resolvedAsciiFont,
      csFont: resolvedCsFont,
      codeFont,
      bodySizePt,
      csBodySizePt: resolvedCsBodySizePt,
      langLatin,
      langBidi,
      rtl,
      pageSize,
      landscape,
      marginsMm,
      rtlGutter,
      titlePage,
      headerText: headerText ?? title,
      footerLabel,
      footerTotalLabel,
      persianDigits,
      primaryColor,
      accentColor,
      textColor,
    };
    this.bodyXml = [];
    this.hyperlinks = [];
    this._tableCount = 0;
    this._bookmarkId = 1;
    this._tocEntries = [];
    this._tocMarkers = [];
    this._isLandscape = Boolean(landscape);
    this._sectionIndex = 0;
    this._lastHeadingIdx = -1;
  }

  _printableWidthDxa(landscape = this._isLandscape) {
    const baseW = this.opts.pageSize === "LETTER" ? 12240 : 11906;
    const baseH = this.opts.pageSize === "LETTER" ? 15840 : 16838;
    const pageW = landscape ? baseH : baseW;
    const m = this.opts.marginsMm;
    return Math.max(4000, pageW - this._mmToDxa(m.left) - this._mmToDxa(m.right) - this._mmToDxa(m.gutter || 0));
  }

  _flushSection(prevLandscape) {
    const sectXml = this._buildSectPrXml({ landscape: prevLandscape, includeTitlePg: this._sectionIndex === 0 });
    this.bodyXml.push(`<w:p><w:pPr>${sectXml}</w:pPr></w:p>`);
    this._sectionIndex++;
  }

  beginLandscapeSection() {
    if (!this._isLandscape) {
      this._flushSection(false);
      this._isLandscape = true;
      this._lastHeadingIdx = -1;
    }
    return this;
  }

  endLandscapeSection() {
    if (this._isLandscape) {
      this._flushSection(true);
      this._isLandscape = false;
      this._lastHeadingIdx = -1;
    }
    return this;
  }

  _runOpts(overrides = {}) {
    const sizePt = overrides.sizePt ?? this.opts.bodySizePt;
    const csDelta = this.opts.csBodySizePt - this.opts.bodySizePt;
    const csSizePt = overrides.csSizePt ?? (overrides.sizePt !== undefined ? sizePt + csDelta : this.opts.csBodySizePt);
    return {
      asciiFont: this.opts.asciiFont,
      csFont: this.opts.csFont,
      codeFont: this.opts.codeFont,
      sizePt,
      csSizePt,
      color: this.opts.textColor,
      langLatin: this.opts.langLatin,
      langBidi: this.opts.langBidi,
      ...overrides,
      sizePt,
      csSizePt,
    };
  }

  _segOpts(overrides = {}) {
    return {
      normalizePersian: true,
      persianDigitsInProse: this.opts.persianDigits,
      ...overrides,
    };
  }

  addCoverPage({
    title = this.opts.title,
    subtitle = this.opts.subject || null,
    metadata = [], // [{ label, value }] or ["کلید: مقدار"]
    confidentiality = null,
    accentBar = true,
  } = {}) {
    this.opts.titlePage = true;
    const dividerBdr = accentBar
      ? `<w:pBdr><w:bottom w:val="single" w:sz="18" w:space="12" w:color="${this.opts.accentColor}"/></w:pBdr>`
      : null;

    if (this.opts.rtl) {
      this.bodyXml.push(
        buildRtlParagraphXml(title, {
          styleId: "Title",
          align: "start",
          keepNext: true,
          keepLines: true,
          spaceBefore: 960,
          spaceAfter: 160,
          pBdr: dividerBdr,
          runOpts: this._runOpts({ sizePt: 24, bold: true, color: this.opts.primaryColor }),
          segmentOpts: this._segOpts(),
        })
      );
      if (subtitle) {
        this.bodyXml.push(
          buildRtlParagraphXml(subtitle, {
            styleId: "Subtitle",
            align: "start",
            keepNext: true,
            spaceBefore: 120,
            spaceAfter: 420,
            runOpts: this._runOpts({ sizePt: 13, color: "475569" }),
            segmentOpts: this._segOpts(),
          })
        );
      }
      if (metadata.length > 0) {
        this.addKeyValueList(metadata, { spaceAfter: 120, indentStart: 120 });
      }
      if (confidentiality) {
        this.bodyXml.push(
          buildRtlParagraphXml(confidentiality, {
            align: "start",
            keepLines: true,
            spaceBefore: 360,
            spaceAfter: 120,
            runOpts: this._runOpts({ sizePt: 10, color: "64748B" }),
            segmentOpts: this._segOpts(),
          })
        );
      }
    } else {
      this.bodyXml.push(
        buildLtrParagraphXml(title, {
          styleId: "Title",
          align: "left",
          keepNext: true,
          keepLines: true,
          spaceBefore: 960,
          spaceAfter: 160,
          pBdr: dividerBdr,
          runOpts: this._runOpts({ sizePt: 24, bold: true, color: this.opts.primaryColor }),
        })
      );
      if (subtitle) {
        this.bodyXml.push(
          buildLtrParagraphXml(subtitle, {
            styleId: "Subtitle",
            align: "left",
            keepNext: true,
            spaceBefore: 120,
            spaceAfter: 420,
            runOpts: this._runOpts({ sizePt: 13, color: "475569" }),
          })
        );
      }
      if (metadata.length > 0) {
        this.addKeyValueList(metadata, { spaceAfter: 120, rtl: false });
      }
    }
    this._lastHeadingIdx = -1;
    return this.addPageBreak();
  }

  addKeyValueList(items = [], { spaceAfter = 100, indentStart = 0, rtl = this.opts.rtl } = {}) {
    for (const item of items) {
      const line = typeof item === "string"
        ? item
        : `**${item.label}:** ${item.value ?? ""}`;
      if (rtl) {
        this.bodyXml.push(
          buildRtlParagraphXml(line, {
            align: "start",
            keepLines: true,
            spaceBefore: 40,
            spaceAfter,
            line: 324,
            indentStart: indentStart || null,
            runOpts: this._runOpts(),
            segmentOpts: this._segOpts(),
          })
        );
      } else {
        this.bodyXml.push(
          buildLtrParagraphXml(typeof item === "string" ? item : `${item.label}: ${item.value ?? ""}`, {
            align: "left",
            keepLines: true,
            spaceBefore: 40,
            spaceAfter,
            line: 276,
            indentLeft: indentStart || null,
            runOpts: this._runOpts(),
          })
        );
      }
    }
    this._lastHeadingIdx = -1;
    return this;
  }

  addTableOfContents({
    title = "فهرست مطالب",
    maxLevel = 2,
    includePageBreakAfter = true,
  } = {}) {
    const marker = `<!--__WORD_DOCX_TOC_${this._tocMarkers.length}__-->`;
    this._tocMarkers.push({ marker, title, maxLevel, includePageBreakAfter });
    this.bodyXml.push(marker);
    this._lastHeadingIdx = -1;
    return this;
  }

  addChapter(text, { subtitle = null, pageBreakBefore = true, divider = true } = {}) {
    this.addHeading(1, text, { pageBreakBefore, divider });
    if (subtitle) {
      this.addParagraph(subtitle, { keepNext: true, spaceAfter: 180, runOpts: { sizePt: 10.5, color: "475569" } });
    }
    return this;
  }

  addTitle(titleText, subtitleText = null) {
    if (this.opts.rtl) {
      this.bodyXml.push(
        buildRtlParagraphXml(titleText, {
          styleId: "Title",
          align: "start",
          keepNext: true,
          keepLines: true,
          spaceBefore: 120,
          spaceAfter: subtitleText ? 80 : 240,
          runOpts: this._runOpts({ sizePt: 22, bold: true, color: this.opts.primaryColor }),
          segmentOpts: this._segOpts(),
        })
      );
      if (subtitleText) {
        this.bodyXml.push(
          buildRtlParagraphXml(subtitleText, {
            styleId: "Subtitle",
            align: "start",
            keepNext: true,
            spaceAfter: 280,
            pBdr: `<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="8" w:color="${this.opts.primaryColor}"/></w:pBdr>`,
            runOpts: this._runOpts({ sizePt: 12, color: "475569" }),
            segmentOpts: this._segOpts(),
          })
        );
      }
    } else {
      this.bodyXml.push(
        buildLtrParagraphXml(titleText, {
          styleId: "Title",
          align: "left",
          keepNext: true,
          keepLines: true,
          spaceBefore: 120,
          spaceAfter: subtitleText ? 80 : 240,
          runOpts: this._runOpts({ sizePt: 22, bold: true, color: this.opts.primaryColor }),
        })
      );
      if (subtitleText) {
        this.bodyXml.push(
          buildLtrParagraphXml(subtitleText, {
            styleId: "Subtitle",
            align: "left",
            keepNext: true,
            spaceAfter: 280,
            runOpts: this._runOpts({ sizePt: 12, color: "475569" }),
          })
        );
      }
    }
    return this;
  }

  addHeading(level, text, { pageBreakBefore = false, divider = false, anchorBookmark = true } = {}) {
    const lvl = Math.min(3, Math.max(1, Number(level)));
    const sizes = { 1: 16, 2: 13.5, 3: 12 };
    const sz = sizes[lvl];
    const color = lvl === 1 ? this.opts.primaryColor : lvl === 2 ? this.opts.accentColor : this.opts.textColor;
    const pBdr = divider
      ? `<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="6" w:color="CBD5E1"/></w:pBdr>`
      : null;

    let bookmarks = null;
    if (anchorBookmark) {
      const id = String(this._bookmarkId++);
      const bmName = `_Toc_H${id}`;
      bookmarks = { id, name: bmName };
      this._tocEntries.push({ level: lvl, text: String(text), bmName });
    }

    if (this.opts.rtl || RTL_CHAR_RE.test(text)) {
      this.bodyXml.push(
        buildRtlParagraphXml(text, {
          styleId: `Heading${lvl}`,
          align: "start",
          keepNext: true,
          keepLines: true,
          pageBreakBefore,
          pBdr,
          bookmarks,
          spaceBefore: lvl === 1 ? 280 : 200,
          spaceAfter: divider ? 160 : 100,
          runOpts: this._runOpts({ sizePt: sz, bold: true, color }),
          segmentOpts: this._segOpts(),
        })
      );
    } else {
      this.bodyXml.push(
        buildLtrParagraphXml(text, {
          styleId: `Heading${lvl}`,
          align: "left",
          keepNext: true,
          keepLines: true,
          spaceBefore: lvl === 1 ? 280 : 200,
          spaceAfter: divider ? 160 : 100,
          runOpts: this._runOpts({ sizePt: sz, bold: true, color }),
        })
      );
    }
    this._lastHeadingIdx = this.bodyXml.length - 1;
    return this;
  }

  addParagraph(text, opts = {}) {
    const useRtl = opts.rtl ?? (this.opts.rtl || RTL_CHAR_RE.test(text));
    const trimmed = String(text).trim();
    // Auto-keep short lead-in labels ending with colon attached to the following list or table
    const autoKeepNext = opts.keepNext ?? (/[:：]\s*$/.test(trimmed) && trimmed.length <= 160);
    if (useRtl) {
      this.bodyXml.push(
        buildRtlParagraphXml(text, {
          styleId: opts.styleId ?? "Normal",
          align: opts.align ?? "start",
          keepNext: autoKeepNext,
          keepLines: opts.keepLines ?? false,
          spaceBefore: opts.spaceBefore ?? 0,
          spaceAfter: opts.spaceAfter ?? 140,
          line: opts.line ?? 336,
          indentStart: opts.indentStart ?? null,
          indentEnd: opts.indentEnd ?? null,
          runOpts: this._runOpts(opts.runOpts),
          segmentOpts: this._segOpts(opts.segmentOpts),
        })
      );
    } else {
      this.bodyXml.push(
        buildLtrParagraphXml(text, {
          styleId: opts.styleId ?? "Normal",
          align: opts.align ?? "left",
          keepNext: autoKeepNext,
          keepLines: opts.keepLines ?? false,
          spaceBefore: opts.spaceBefore ?? 0,
          spaceAfter: opts.spaceAfter ?? 140,
          line: opts.line ?? 276,
          runOpts: this._runOpts(opts.runOpts),
        })
      );
    }
    this._lastHeadingIdx = -1;
    return this;
  }

  addLtrParagraph(text, opts = {}) {
    return this.addParagraph(text, { ...opts, rtl: false, align: opts.align ?? "left" });
  }

  addCallout({ title = null, body, variant = "recommendation" } = {}) {
    const palette = variant === "warning"
      ? { border: "B45309", fill: "FFFBEB", titleColor: "92400E" }
      : variant === "info"
        ? { border: this.opts.accentColor, fill: "F0FDFA", titleColor: this.opts.accentColor }
        : { border: this.opts.primaryColor, fill: "F1F5F9", titleColor: this.opts.primaryColor };
    const pBdr = `<w:pBdr><w:right w:val="single" w:sz="24" w:space="10" w:color="${palette.border}"/></w:pBdr>`;
    const paragraphs = Array.isArray(body) ? body : String(body ?? "").split(/\n+/).filter(Boolean);

    if (title) {
      this.bodyXml.push(
        buildRtlParagraphXml(title, {
          styleId: "Quote",
          align: "start",
          keepNext: paragraphs.length > 0,
          keepLines: true,
          spaceBefore: 140,
          spaceAfter: paragraphs.length > 0 ? 40 : 160,
          line: 312,
          indentStart: 240,
          indentEnd: 160,
          pBdr,
          shadingFill: palette.fill,
          runOpts: this._runOpts({ bold: true, sizePt: 10.5, color: palette.titleColor }),
          segmentOpts: this._segOpts(),
        })
      );
    }
    paragraphs.forEach((pText, idx) => {
      const isFirst = !title && idx === 0;
      const isLast = idx === paragraphs.length - 1;
      this.bodyXml.push(
        buildRtlParagraphXml(pText, {
          styleId: "Quote",
          align: "start",
          keepNext: !isLast && idx === 0 && paragraphs.length <= 3,
          keepLines: true,
          spaceBefore: isFirst ? 140 : 0,
          spaceAfter: isLast ? 160 : 60,
          line: 312,
          indentStart: 240,
          indentEnd: 160,
          pBdr,
          shadingFill: palette.fill,
          runOpts: this._runOpts({ sizePt: 10, color: "334155" }),
          segmentOpts: this._segOpts(),
        })
      );
    });
    this._lastHeadingIdx = -1;
    return this;
  }

  addCheckboxItem(text, { checked = false, level = 0, asBullet = true } = {}) {
    const box = checked ? "☑" : "☐";
    const fullText = `${box} ${String(text ?? "").replace(/^(?:☑|☐|\[[xX\s]?\]\s*)/, "")}`;
    this.bodyXml.push(
      buildRtlParagraphXml(fullText, {
        styleId: "ListParagraph",
        align: "start",
        numPr: asBullet ? { numId: 1, ilvl: level } : null,
        indentStart: asBullet ? null : (360 + level * 360),
        spaceBefore: 0,
        spaceAfter: 80,
        line: 324,
        runOpts: this._runOpts(),
        segmentOpts: this._segOpts(),
      })
    );
    this._lastHeadingIdx = -1;
    return this;
  }

  addFormulaBlock(expression) {
    const bdr = `<w:pBdr>` +
      `<w:top w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>` +
      `<w:left w:val="single" w:sz="4" w:space="8" w:color="CBD5E1"/>` +
      `<w:bottom w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>` +
      `<w:right w:val="single" w:sz="4" w:space="8" w:color="CBD5E1"/>` +
      `</w:pBdr>`;
    this.bodyXml.push(
      buildLtrParagraphXml(String(expression ?? ""), {
        align: "center",
        keepLines: true,
        spaceBefore: 100,
        spaceAfter: 140,
        line: 276,
        indentLeft: 180,
        pBdr: bdr,
        shadingFill: "F8FAFC",
        runOpts: {
          kind: "code",
          codeFont: this.opts.codeFont,
          asciiFont: this.opts.codeFont,
          csFont: this.opts.codeFont,
          sizePt: 10,
          csSizePt: 10,
          color: "0F172A",
          langLatin: this.opts.langLatin,
        },
      })
    );
    this._lastHeadingIdx = -1;
    return this;
  }

  addQuote(text) {
    this.bodyXml.push(
      buildRtlParagraphXml(text, {
        styleId: "Quote",
        align: "start",
        keepLines: true,
        spaceBefore: 120,
        spaceAfter: 160,
        line: 324,
        indentStart: 360,
        indentEnd: 180,
        pBdr: `<w:pBdr><w:right w:val="single" w:sz="18" w:space="10" w:color="${this.opts.accentColor}"/></w:pBdr>`,
        shadingFill: "F8FAFC",
        runOpts: this._runOpts({ sizePt: 10.5, color: "334155" }),
        segmentOpts: this._segOpts(),
      })
    );
    return this;
  }

  addCodeBlock(codeText) {
    const lines = String(codeText).replace(/\r\n/g, "\n").split("\n");
    const bdr = `<w:pBdr>` +
      `<w:top w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>` +
      `<w:left w:val="single" w:sz="4" w:space="8" w:color="CBD5E1"/>` +
      `<w:bottom w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/>` +
      `<w:right w:val="single" w:sz="4" w:space="8" w:color="CBD5E1"/>` +
      `</w:pBdr>`;
    // Single paragraph with <w:br/> line breaks keeps block background & borders unified
    const rPrXml = buildRunPropertiesXml({
      kind: "code",
      codeFont: this.opts.codeFont,
      sizePt: 9.5,
      color: "0F172A",
      shadingFill: "F8FAFC",
      langLatin: this.opts.langLatin,
    });
    const inner = lines
      .map((ln, idx) => {
        const prefix = idx > 0 ? "<w:br/>" : "";
        return `${prefix}<w:r>${rPrXml}${buildTextXml(ln || " ")}</w:r>`;
      })
      .join("");
    this.bodyXml.push(
      `<w:p><w:pPr><w:pStyle w:val="CodeBlock"/><w:keepLines/><w:widowControl/>${bdr}` +
      `<w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>` +
      `<w:bidi w:val="0"/>` +
      `<w:spacing w:before="120" w:after="160" w:line="264" w:lineRule="auto"/>` +
      `<w:ind w:left="180" w:right="180"/><w:jc w:val="left"/></w:pPr>${inner}</w:p>`
    );
    this._lastHeadingIdx = -1;
    return this;
  }

  addBullet(text, level = 0) {
    this.bodyXml.push(
      buildRtlParagraphXml(text, {
        styleId: "ListParagraph",
        align: "start",
        numPr: { numId: 1, ilvl: level },
        spaceBefore: 0,
        spaceAfter: 80,
        line: 324,
        runOpts: this._runOpts(),
        segmentOpts: this._segOpts(),
      })
    );
    return this;
  }

  addNumbered(text, level = 0) {
    this.bodyXml.push(
      buildRtlParagraphXml(text, {
        styleId: "ListParagraph",
        align: "start",
        numPr: { numId: 2, ilvl: level },
        spaceBefore: 0,
        spaceAfter: 80,
        line: 324,
        runOpts: this._runOpts(),
        segmentOpts: this._segOpts(),
      })
    );
    return this;
  }

  addPageBreak() {
    this.bodyXml.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    return this;
  }

  _buildTableCaptionXml(captionText, seqNum, { captionLabel = "جدول", useSeqField = true } = {}) {
    if (!useSeqField) {
      return buildRtlParagraphXml(captionText, {
        align: "start",
        keepNext: true,
        spaceBefore: 160,
        spaceAfter: 60,
        runOpts: this._runOpts({ bold: true, sizePt: 10, color: this.opts.primaryColor }),
        segmentOpts: this._segOpts(),
      });
    }
    const stripped = String(captionText).replace(/^(?:جدول|Table)\s*[0-9۰-۹]+\s*[:：\-–]?\s*/i, "");
    const rPrRtl = buildRunPropertiesXml(this._runOpts({ kind: "rtl", bold: true, sizePt: 10, color: this.opts.primaryColor }));
    const rPrNum = buildRunPropertiesXml(this._runOpts({ kind: "ltr", bold: true, sizePt: 10, color: this.opts.primaryColor }));
    const cachedNum = this.opts.persianDigits ? normalizePersianRun(String(seqNum), { persianDigits: true }) : String(seqNum);
    // Word recognizes \* ARABIC cleanly (including localized digits); \* hindi errors in Word
    const seqInstr = " SEQ Table \\* ARABIC ";

    const prefixRun = `<w:r>${rPrRtl}${buildTextXml(`${captionLabel} `)}</w:r>`;
    const seqField = `<w:r>${rPrNum}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${rPrNum}<w:instrText xml:space="preserve">${seqInstr}</w:instrText></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r>${rPrNum}<w:t>${escapeXml(cachedNum)}</w:t></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="end"/></w:r>`;

    // Reuse buildRtlParagraphXml for the caption body runs cleanly
    const titleRunsXml = buildRtlParagraphXml(`: ${stripped}`, {
      runOpts: this._runOpts({ bold: true, sizePt: 10, color: this.opts.primaryColor }),
      segmentOpts: this._segOpts(),
    }).replace(/^<w:p><w:pPr>.*?<\/w:pPr>/, "").replace(/<\/w:p>$/, "");

    return `<w:p><w:pPr><w:keepNext/><w:widowControl/><w:bidi/><w:spacing w:before="160" w:after="60"/><w:jc w:val="start"/></w:pPr>` +
      `${prefixRun}${seqField}${titleRunsXml}</w:p>`;
  }

  addTable({
    headers = [],
    rows = [],
    totalRow = null,
    colWidthsDxa = null,
    colTypes = null, // array of "rtl" | "ltr" | "code" | "number" | "center"
    ltrCols = [], // backward-compatible alias for pure "ltr" columns
    tableStyle = "modern", // "modern" | "academic"
    vAlign = null, // "top" | "center" (auto-picks "top" for long text cells if null)
    cellMarginsDxa = { top: 100, left: 140, bottom: 100, right: 140 },
    keepWithNextRows = false,
    landscape = "auto", // "auto" (switches to Landscape when colCount >= 5) | true | false
    caption = "",
    captionLabel = "جدول",
    useSeqField = true,
    description = "",
  } = {}) {
    this._tableCount++;
    const colCount = headers.length || (rows[0]?.length ?? 1);
    const wantsLandscape = !this.opts.landscape && (
      landscape === true || (landscape === "auto" && colCount >= 5)
    );
    let tempLandscapeActive = false;
    let pulledHeadingXml = null;

    if (wantsLandscape && !this._isLandscape) {
      // Keep immediately preceding heading attached inside the Landscape section so it never strands orphaned on an empty Portrait page!
      if (this._lastHeadingIdx === this.bodyXml.length - 1 && this._lastHeadingIdx >= 0) {
        pulledHeadingXml = this.bodyXml.pop();
      }
      this.beginLandscapeSection();
      tempLandscapeActive = true;
      if (pulledHeadingXml) {
        this.bodyXml.push(pulledHeadingXml);
      }
    }

    const totalWidth = this._printableWidthDxa();
    let widths;
    if (colWidthsDxa && colWidthsDxa.length === colCount) {
      const providedSum = colWidthsDxa.reduce((a, b) => a + b, 0);
      // Proportionally scale custom widths if they were authored for Portrait (~9400) inside Landscape (~14300)
      if (this._isLandscape && providedSum > 0 && providedSum <= 9800) {
        widths = colWidthsDxa.map((w) => Math.round((w / providedSum) * totalWidth));
        const delta = totalWidth - widths.reduce((a, b) => a + b, 0);
        widths[widths.length - 1] += delta;
      } else {
        widths = colWidthsDxa;
      }
    } else {
      widths = Array(colCount).fill(Math.floor(totalWidth / colCount));
    }
    const sumW = widths.reduce((a, b) => a + b, 0);

    const resolvedColTypes = Array.from({ length: colCount }, (_, i) => {
      if (colTypes && colTypes[i]) return colTypes[i];
      if (ltrCols.includes(i)) return "ltr";
      return this.opts.rtl ? "rtl" : "ltr";
    });

    const autoVAlign = vAlign ?? (
      rows.some((r) => r.some((c) => String(typeof c === "object" && c !== null ? c.text ?? "" : c).length > 55))
        ? "top"
        : "center"
    );

    const gridCols = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    const rtlTbl = this.opts.rtl;

    const tblBorders = tableStyle === "academic"
      ? `<w:tblBorders>` +
        `<w:top w:val="single" w:sz="10" w:space="0" w:color="${this.opts.primaryColor}"/>` +
        `<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:bottom w:val="single" w:sz="10" w:space="0" w:color="${this.opts.primaryColor}"/>` +
        `<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
        `<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>` +
        `</w:tblBorders>`
      : `<w:tblBorders>` +
        `<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>` +
        `<w:left w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
        `<w:bottom w:val="single" w:sz="8" w:space="0" w:color="${this.opts.primaryColor}"/>` +
        `<w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
        `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
        `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>` +
        `</w:tblBorders>`;

    const tblCellMar = `<w:tblCellMar>` +
      `<w:top w:w="${cellMarginsDxa.top}" w:type="dxa"/>` +
      `<w:left w:w="${cellMarginsDxa.left}" w:type="dxa"/>` +
      `<w:bottom w:w="${cellMarginsDxa.bottom}" w:type="dxa"/>` +
      `<w:right w:w="${cellMarginsDxa.right}" w:type="dxa"/>` +
      `</w:tblCellMar>`;

    const hasTotal = Array.isArray(totalRow) && totalRow.length > 0;
    const lookVal = hasTotal ? "0460" : "0420";
    const tblLook = `<w:tblLook w:val="${lookVal}" w:firstRow="${headers.length ? 1 : 0}" w:lastRow="${hasTotal ? 1 : 0}" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>`;

    const tblPr = `<w:tblPr>` +
      `<w:tblStyle w:val="TableGrid"/>` +
      (rtlTbl ? "<w:bidiVisual/>" : "") +
      `<w:tblW w:w="${sumW}" w:type="dxa"/>` +
      `<w:jc w:val="center"/>` +
      tblBorders +
      `<w:tblLayout w:type="fixed"/>` +
      tblCellMar +
      tblLook +
      (caption ? `<w:tblCaption w:val="${escapeXml(caption)}"/>` : "") +
      (description ? `<w:tblDescription w:val="${escapeXml(description)}"/>` : "") +
      `</w:tblPr>`;

    const makeCellParagraph = (rawText, colType, isBold, textColor, keepNextCell, customAlign) => {
      const txt = String(rawText ?? "");
      const hasRtlChars = RTL_CHAR_RE.test(txt);
      const defaultAlign = colType === "center"
        ? "center"
        : (colType === "ltr" || colType === "code")
          ? "left"
          : "start";
      const align = customAlign || defaultAlign;

      if (colType === "code" && !hasRtlChars) {
        return buildLtrParagraphXml(txt, {
          align,
          keepNext: keepNextCell,
          spaceBefore: 0,
          spaceAfter: 0,
          line: 260,
          runOpts: this._runOpts({ kind: "code", bold: isBold, color: textColor, sizePt: 9.5 }),
        });
      }
      if ((colType === "ltr" || (colType === "number" && !hasRtlChars)) && !hasRtlChars) {
        return buildLtrParagraphXml(txt, {
          align,
          keepNext: keepNextCell,
          spaceBefore: 0,
          spaceAfter: 0,
          line: 260,
          runOpts: this._runOpts({ bold: isBold, color: textColor, sizePt: 10 }),
        });
      }
      return buildRtlParagraphXml(txt, {
        align,
        keepNext: keepNextCell,
        spaceBefore: 0,
        spaceAfter: 0,
        line: 288,
        runOpts: this._runOpts({ bold: isBold, color: textColor, sizePt: 10 }),
        segmentOpts: this._segOpts(),
      });
    };

    const activeRowSpans = Array(colCount).fill(0);

    const makeRow = (cells, { isHeader = false, isTotal = false, rowIdx = 0, isLast = false } = {}) => {
      const trPr = `<w:trPr><w:cantSplit/>${isHeader ? "<w:tblHeader/>" : ""}</w:trPr>`;
      const isAcademicHeader = tableStyle === "academic" && isHeader;
      const defaultFill = isAcademicHeader
        ? "FFFFFF"
        : isHeader
          ? this.opts.primaryColor
          : isTotal
            ? "EEF2FF"
            : (rowIdx % 2 === 1 ? "F8FAFC" : "FFFFFF");
      const defaultTextColor = (isHeader && !isAcademicHeader)
        ? "FFFFFF"
        : isAcademicHeader
          ? this.opts.primaryColor
          : this.opts.textColor;

      const tcs = [];
      let colPtr = 0;
      let cellArrIdx = 0;

      while (colPtr < colCount) {
        if (activeRowSpans[colPtr] > 0) {
          activeRowSpans[colPtr]--;
          const w = widths[colPtr];
          const tcPr = `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/><w:vMerge/>` +
            `<w:shd w:val="clear" w:color="auto" w:fill="${defaultFill}"/><w:vAlign w:val="${autoVAlign}"/></w:tcPr>`;
          tcs.push(`<w:tc>${tcPr}<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p></w:tc>`);
          colPtr++;
          continue;
        }

        const rawCell = cells[cellArrIdx++];
        const cellObj = (typeof rawCell === "object" && rawCell !== null)
          ? rawCell
          : { text: rawCell ?? "" };
        const span = Math.max(1, Math.min(colCount - colPtr, Number(cellObj.colSpan || 1)));
        const rSpan = Math.max(1, Number(cellObj.rowSpan || 1));
        const cellW = widths.slice(colPtr, colPtr + span).reduce((a, b) => a + b, 0);

        if (rSpan > 1) {
          for (let k = colPtr; k < colPtr + span; k++) {
            activeRowSpans[k] = rSpan - 1;
          }
        }

        const fill = cellObj.fill || defaultFill;
        const textColor = cellObj.color || defaultTextColor;
        const colType = cellObj.type || resolvedColTypes[colPtr];

        let tcBorders = "";
        if (isAcademicHeader) {
          tcBorders = `<w:tcBorders><w:bottom w:val="single" w:sz="8" w:space="0" w:color="${this.opts.primaryColor}"/></w:tcBorders>`;
        } else if (isTotal) {
          tcBorders = `<w:tcBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="${this.opts.primaryColor}"/><w:bottom w:val="double" w:sz="6" w:space="0" w:color="${this.opts.primaryColor}"/></w:tcBorders>`;
        }

        const tcPr = `<w:tcPr>` +
          `<w:tcW w:w="${cellW}" w:type="dxa"/>` +
          (span > 1 ? `<w:gridSpan w:val="${span}"/>` : "") +
          (rSpan > 1 ? `<w:vMerge w:val="restart"/>` : "") +
          tcBorders +
          `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` +
          `<w:vAlign w:val="${autoVAlign}"/>` +
          `</w:tcPr>`;

        // Keep header + first data row bound, or small <= 5 row tables; never bind all rows of multi-page tables (causes orphan headings!)
        const keepNextCell = keepWithNextRows && !isLast && (rows.length <= 5 || isHeader || rowIdx === 0);
        const pXml = makeCellParagraph(cellObj.text, colType, isHeader || isTotal || Boolean(cellObj.bold), textColor, keepNextCell, cellObj.align);
        tcs.push(`<w:tc>${tcPr}${pXml}</w:tc>`);
        colPtr += span;
      }

      return `<w:tr>${trPr}${tcs.join("")}</w:tr>`;
    };

    const allRows = [];
    if (headers.length > 0) {
      allRows.push(makeRow(headers, { isHeader: true, rowIdx: 0, isLast: rows.length === 0 && !hasTotal }));
    }
    rows.forEach((r, idx) => {
      allRows.push(makeRow(r, { rowIdx: idx, isLast: !hasTotal && idx === rows.length - 1 }));
    });
    if (hasTotal) {
      allRows.push(makeRow(totalRow, { isTotal: true, rowIdx: rows.length, isLast: true }));
    }

    if (caption) {
      this.bodyXml.push(this._buildTableCaptionXml(caption, this._tableCount, { captionLabel, useSeqField }));
    }

    this.bodyXml.push(`<w:tbl>${tblPr}<w:tblGrid>${gridCols}</w:tblGrid>${allRows.join("")}</w:tbl>`);
    if (tempLandscapeActive) {
      this.endLandscapeSection();
    } else {
      // Small post-table spacing paragraph
      this.bodyXml.push('<w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>');
    }
    this._lastHeadingIdx = -1;
    return this;
  }

  _mmToDxa(mm) {
    return Math.round((mm * 1440) / 25.4);
  }

  _buildStylesXml() {
    const { asciiFont, csFont, codeFont, bodySizePt, csBodySizePt, langLatin, langBidi, rtl, primaryColor, textColor } = this.opts;
    const half = String(Math.round(bodySizePt * 2));
    const halfCs = String(Math.round(csBodySizePt * 2));
    const csDeltaHalf = Math.round((csBodySizePt - bodySizePt) * 2);
    const szCsHalf = (pt) => String(Math.round(pt * 2) + csDeltaHalf);
    const rFontsBase = `<w:rFonts w:ascii="${escapeXml(asciiFont)}" w:hAnsi="${escapeXml(asciiFont)}" w:cs="${escapeXml(csFont)}" w:eastAsia="${escapeXml(asciiFont)}"/>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        ${rFontsBase}
        <w:color w:val="${escapeXml(textColor)}"/>
        <w:sz w:val="${half}"/>
        <w:szCs w:val="${halfCs}"/>
        <w:lang w:val="${escapeXml(langLatin)}" w:bidi="${escapeXml(langBidi)}"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:widowControl/>
        ${rtl ? "<w:bidi/>" : ""}
        <w:spacing w:after="140" w:line="324" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:widowControl/>${rtl ? "<w:bidi/>" : ""}<w:jc w:val="${rtl ? "start" : "left"}"/></w:pPr>
    <w:rPr>${rFontsBase}<w:sz w:val="${half}"/><w:szCs w:val="${halfCs}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Title">
    <w:name w:val="Title"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:keepLines/>${rtl ? "<w:bidi/>" : ""}</w:pPr>
    <w:rPr>${rFontsBase}<w:b/><w:bCs/><w:color w:val="${escapeXml(primaryColor)}"/><w:sz w:val="44"/><w:szCs w:val="${szCsHalf(22)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Subtitle">
    <w:name w:val="Subtitle"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/>${rtl ? "<w:bidi/>" : ""}</w:pPr>
    <w:rPr>${rFontsBase}<w:color w:val="475569"/><w:sz w:val="24"/><w:szCs w:val="${szCsHalf(12)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:keepLines/>${rtl ? "<w:bidi/>" : ""}<w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr>${rFontsBase}<w:b/><w:bCs/><w:color w:val="${escapeXml(primaryColor)}"/><w:sz w:val="32"/><w:szCs w:val="${szCsHalf(16)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:keepLines/>${rtl ? "<w:bidi/>" : ""}<w:outlineLvl w:val="1"/></w:pPr>
    <w:rPr>${rFontsBase}<w:b/><w:bCs/><w:sz w:val="27"/><w:szCs w:val="${szCsHalf(13.5)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading3">
    <w:name w:val="heading 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:qFormat/>
    <w:pPr><w:keepNext/><w:keepLines/>${rtl ? "<w:bidi/>" : ""}<w:outlineLvl w:val="2"/></w:pPr>
    <w:rPr>${rFontsBase}<w:b/><w:bCs/><w:sz w:val="24"/><w:szCs w:val="${szCsHalf(12)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr>${rtl ? "<w:bidi/>" : ""}<w:contextualSpacing/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Quote">
    <w:name w:val="Quote"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr><w:keepLines/>${rtl ? "<w:bidi/>" : ""}</w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="CodeBlock">
    <w:name w:val="Code Block"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:keepLines/><w:bidi w:val="0"/><w:jc w:val="left"/></w:pPr>
    <w:rPr><w:rFonts w:ascii="${escapeXml(codeFont)}" w:hAnsi="${escapeXml(codeFont)}" w:cs="${escapeXml(codeFont)}" w:eastAsia="${escapeXml(codeFont)}"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC1">
    <w:name w:val="toc 1"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>${rtl ? "<w:bidi/>" : ""}<w:spacing w:before="120" w:after="60"/><w:jc w:val="${rtl ? "start" : "left"}"/></w:pPr>
    <w:rPr>${rFontsBase}<w:b/><w:bCs/><w:sz w:val="${half}"/><w:szCs w:val="${halfCs}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC2">
    <w:name w:val="toc 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>${rtl ? "<w:bidi/>" : ""}<w:spacing w:before="20" w:after="40"/><w:ind w:start="360"/><w:jc w:val="${rtl ? "start" : "left"}"/></w:pPr>
    <w:rPr>${rFontsBase}<w:sz w:val="${Math.max(18, Number(half) - 2)}"/><w:szCs w:val="${Math.max(20, Number(halfCs) - 2)}"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="TOC3">
    <w:name w:val="toc 3"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr>${rtl ? "<w:bidi/>" : ""}<w:spacing w:before="0" w:after="20"/><w:ind w:start="720"/><w:jc w:val="${rtl ? "start" : "left"}"/></w:pPr>
    <w:rPr>${rFontsBase}<w:sz w:val="${Math.max(16, Number(half) - 4)}"/><w:szCs w:val="${Math.max(18, Number(halfCs) - 4)}"/></w:rPr>
  </w:style>
  <w:style w:type="table" w:default="1" w:styleId="TableNormal">
    <w:name w:val="Normal Table"/>
    <w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
  </w:style>
  <w:style w:type="table" w:styleId="TableGrid">
    <w:name w:val="Table Grid"/>
    <w:basedOn w:val="TableNormal"/>
  </w:style>
</w:styles>`;
  }

  _buildNumberingXml() {
    const { asciiFont, csFont, langBidi } = this.opts;
    const bulletRPr = `<w:rPr><w:rFonts w:ascii="${escapeXml(asciiFont)}" w:hAnsi="${escapeXml(asciiFont)}" w:cs="${escapeXml(csFont)}" w:hint="cs"/><w:rtl/><w:lang w:bidi="${escapeXml(langBidi)}"/></w:rPr>`;
    // Use decimal; OOXML hindiNumbers renders Devanagari digits in Word
    const numFmt = "decimal";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="•"/>
      <w:lvlJc w:val="right"/>
      <w:pPr><w:bidi/><w:ind w:start="720" w:hanging="360"/></w:pPr>
      ${bulletRPr}
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:start w:val="1"/>
      <w:numFmt w:val="bullet"/>
      <w:lvlText w:val="–"/>
      <w:lvlJc w:val="right"/>
      <w:pPr><w:bidi/><w:ind w:start="1200" w:hanging="360"/></w:pPr>
      ${bulletRPr}
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:multiLevelType w:val="hybridMultilevel"/>
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="${numFmt}"/>
      <w:lvlText w:val="%1."/>
      <w:lvlJc w:val="right"/>
      <w:pPr><w:bidi/><w:ind w:start="720" w:hanging="360"/></w:pPr>
      ${bulletRPr}
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:start w:val="1"/>
      <w:numFmt w:val="${numFmt}"/>
      <w:lvlText w:val="%1.%2."/>
      <w:lvlJc w:val="right"/>
      <w:pPr><w:bidi/><w:ind w:start="1200" w:hanging="420"/></w:pPr>
      ${bulletRPr}
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>`;
  }

  _buildSettingsXml() {
    const { langLatin, langBidi } = this.opts;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:zoom w:percent="100"/>
  <w:defaultTabStop w:val="720"/>
  <w:updateFields w:val="true"/>
  <w:compat>
    <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
    <w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>
  </w:compat>
  <w:themeFontLang w:val="${escapeXml(langLatin)}" w:bidi="${escapeXml(langBidi)}"/>
</w:settings>`;
  }

  _buildFontTableXml() {
    const fonts = Array.from(new Set([this.opts.asciiFont, this.opts.csFont, this.opts.codeFont]));
    const items = fonts.map((f) => `<w:font w:name="${escapeXml(f)}"><w:charset w:val="00"/></w:font>`).join("");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${items}</w:fonts>`;
  }

  _buildHeaderXml() {
    const hdr = buildRtlParagraphXml(this.opts.headerText, {
      align: "start",
      spaceBefore: 0,
      spaceAfter: 60,
      pBdr: '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="CBD5E1"/></w:pBdr>',
      runOpts: this._runOpts({ sizePt: 9, color: "64748B" }),
      segmentOpts: this._segOpts(),
    });
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${hdr}</w:hdr>`;
  }

  _buildFooterXml() {
    const rPrRtl = buildRunPropertiesXml(this._runOpts({ kind: "rtl", sizePt: 9, csSizePt: 9, color: "64748B" }));
    const rPrNum = buildRunPropertiesXml(this._runOpts({ kind: "ltr", sizePt: 9, csSizePt: 9, color: "64748B" }));
    const label1 = normalizePersianRun(this.opts.footerLabel + " ");
    const label2 = normalizePersianRun(" " + this.opts.footerTotalLabel + " ");
    const fieldPage = `<w:r>${rPrNum}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${rPrNum}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r>${rPrNum}<w:t>1</w:t></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="end"/></w:r>`;
    const fieldTotal = `<w:r>${rPrNum}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${rPrNum}<w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r>${rPrNum}<w:t>1</w:t></w:r>` +
      `<w:r>${rPrNum}<w:fldChar w:fldCharType="end"/></w:r>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:bidi/><w:jc w:val="center"/></w:pPr>
    <w:r>${rPrRtl}${buildTextXml(RLM + label1)}</w:r>
    ${fieldPage}
    <w:r>${rPrRtl}${buildTextXml(label2)}</w:r>
    ${fieldTotal}
  </w:p>
</w:ftr>`;
  }

  _buildTocXml({ title = "فهرست مطالب", maxLevel = 2, includePageBreakAfter = true } = {}) {
    const tocTabPos = Math.max(4000, this._printableWidthDxa(false) - 12);
    // Word aligns page numbers cleanly inside printable margin up to tocTabPos with w:val="right" in both RTL & LTR
    const tabsXml = `<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="${tocTabPos}"/></w:tabs>`;

    const items = this._tocEntries.filter((e) => e.level <= maxLevel);
    const titlePara = this.opts.rtl
      ? buildRtlParagraphXml(title, {
          styleId: "Heading1",
          align: "start",
          keepNext: true,
          keepLines: true,
          pBdr: `<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="6" w:color="CBD5E1"/></w:pBdr>`,
          spaceBefore: 120,
          spaceAfter: 180,
          runOpts: this._runOpts({ sizePt: 16, bold: true, color: this.opts.primaryColor }),
          segmentOpts: this._segOpts(),
        })
      : buildLtrParagraphXml(title, {
          styleId: "Heading1",
          align: "left",
          keepNext: true,
          spaceBefore: 120,
          spaceAfter: 180,
          runOpts: this._runOpts({ sizePt: 16, bold: true, color: this.opts.primaryColor }),
        });

    const entryParas = items.map((entry) => {
      const isL1 = entry.level === 1;
      const sz = isL1 ? this.opts.bodySizePt : Math.max(9.5, this.opts.bodySizePt - 1);
      const rPrEntry = this._runOpts({
        bold: isL1,
        sizePt: sz,
        color: isL1 ? this.opts.textColor : "334155",
      });
      const baseP = buildRtlParagraphXml(entry.text, {
        styleId: `TOC${Math.min(3, entry.level)}`,
        align: "start",
        spaceBefore: isL1 ? 80 : 20,
        spaceAfter: isL1 ? 40 : 20,
        indentStart: entry.level === 1 ? 0 : entry.level === 2 ? 320 : 640,
        tabsXml,
        runOpts: rPrEntry,
        segmentOpts: this._segOpts(),
      });
      // Wrap title runs inside internal bookmark <w:hyperlink> and append <w:tab/> + dynamic PAGEREF field
      const rPrTab = buildRunPropertiesXml({ ...rPrEntry, kind: this.opts.rtl ? "rtl" : "ltr", bold: isL1 });
      const rPrPage = buildRunPropertiesXml({ ...rPrEntry, kind: "ltr", bold: isL1 });
      const tabAndPageRef = `<w:r>${rPrTab}<w:tab/></w:r>` +
        `<w:r>${rPrPage}<w:fldChar w:fldCharType="begin"/></w:r>` +
        `<w:r>${rPrPage}<w:instrText xml:space="preserve"> PAGEREF ${escapeXml(entry.bmName)} \\h </w:instrText></w:r>` +
        `<w:r>${rPrPage}<w:fldChar w:fldCharType="separate"/></w:r>` +
        `<w:r>${rPrPage}<w:t>1</w:t></w:r>` +
        `<w:r>${rPrPage}<w:fldChar w:fldCharType="end"/></w:r>`;

      const splitIdx = baseP.indexOf("</w:pPr>");
      const pPrPart = baseP.slice(0, splitIdx + "</w:pPr>".length);
      const runsPart = baseP.slice(splitIdx + "</w:pPr>".length, -"</w:p>".length);
      return `${pPrPart}<w:hyperlink w:anchor="${escapeXml(entry.bmName)}" w:history="1">${runsPart}${tabAndPageRef}</w:hyperlink></w:p>`;
    });

    const sdtBody = [titlePara, ...entryParas].join("\n    ");
    const sdtXml = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>\n    ${sdtBody}\n    </w:sdtContent></w:sdt>`;
    return includePageBreakAfter ? `${sdtXml}\n    <w:p><w:r><w:br w:type="page"/></w:r></w:p>` : sdtXml;
  }

  _buildSectPrXml({ landscape = this._isLandscape, includeTitlePg = (this._sectionIndex === 0) } = {}) {
    let w = this.opts.pageSize === "LETTER" ? 12240 : 11906;
    let h = this.opts.pageSize === "LETTER" ? 15840 : 16838;
    if (landscape) [w, h] = [h, w];
    const m = this.opts.marginsMm;
    const pgSz = `<w:pgSz w:w="${w}" w:h="${h}"${landscape ? ' w:orient="landscape"' : ""}/>`;
    const pgMar = `<w:pgMar w:top="${this._mmToDxa(m.top)}" w:right="${this._mmToDxa(m.right)}" ` +
      `w:bottom="${this._mmToDxa(m.bottom)}" w:left="${this._mmToDxa(m.left)}" ` +
      `w:header="${this._mmToDxa(m.header)}" w:footer="${this._mmToDxa(m.footer)}" ` +
      `w:gutter="${this._mmToDxa(m.gutter || 0)}"/>`;

    return `<w:sectPr>` +
      `<w:headerReference w:type="default" r:id="rIdHeader1"/>` +
      `<w:footerReference w:type="default" r:id="rIdFooter1"/>` +
      pgSz +
      pgMar +
      `<w:cols w:space="720"/>` +
      (includeTitlePg && this.opts.titlePage ? "<w:titlePg/>" : "") +
      (this.opts.rtl ? "<w:bidi/>" : "") +
      (this.opts.rtlGutter ? "<w:rtlGutter/>" : "") +
      `</w:sectPr>`;
  }

  buildBuffer() {
    const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
    const expandedBody = this.bodyXml.map((item) => {
      const m = this._tocMarkers.find((tm) => tm.marker === item);
      return m ? this._buildTocXml(m) : item;
    });

    const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`;

    const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`;

    const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>`;

    const coreXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
  xmlns:dc="http://purl.org/dc/elements/1.1/"
  xmlns:dcterms="http://purl.org/dc/terms/"
  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>${escapeXml(this.opts.title)}</dc:title>
  <dc:subject>${escapeXml(this.opts.subject)}</dc:subject>
  <dc:creator>${escapeXml(this.opts.creator)}</dc:creator>
  <cp:keywords>${escapeXml(this.opts.keywords)}</cp:keywords>
  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>
</cp:coreProperties>`;

    const appXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Antigravity Word Builder</Application>
</Properties>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${expandedBody.join("\n    ")}
    ${this._buildSectPrXml({ landscape: this._isLandscape, includeTitlePg: this._sectionIndex === 0 })}
  </w:body>
</w:document>`;

    return writeZip([
      ["[Content_Types].xml", contentTypes],
      ["_rels/.rels", rootRels],
      ["docProps/core.xml", coreXml],
      ["docProps/app.xml", appXml],
      ["word/_rels/document.xml.rels", docRels],
      ["word/document.xml", documentXml],
      ["word/styles.xml", this._buildStylesXml()],
      ["word/numbering.xml", this._buildNumberingXml()],
      ["word/settings.xml", this._buildSettingsXml()],
      ["word/fontTable.xml", this._buildFontTableXml()],
      ["word/header1.xml", this._buildHeaderXml()],
      ["word/footer1.xml", this._buildFooterXml()],
    ]);
  }
}
