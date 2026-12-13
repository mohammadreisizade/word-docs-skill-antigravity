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

  addHeading(level, text, { pageBreakBefore = false } = {}) {
    const lvl = Math.min(3, Math.max(1, Number(level)));
    const sizes = { 1: 16, 2: 13.5, 3: 12 };
    const sz = sizes[lvl];
    const color = lvl === 1 ? this.opts.primaryColor : lvl === 2 ? this.opts.accentColor : this.opts.textColor;

    if (this.opts.rtl || RTL_CHAR_RE.test(text)) {
      this.bodyXml.push(
        buildRtlParagraphXml(text, {
          styleId: `Heading${lvl}`,
          align: "start",
          keepNext: true,
          keepLines: true,
          pageBreakBefore,
          spaceBefore: lvl === 1 ? 280 : 200,
          spaceAfter: 100,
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
          spaceAfter: 100,
          runOpts: this._runOpts({ sizePt: sz, bold: true, color }),
        })
      );
    }
    return this;
  }

  addParagraph(text, opts = {}) {
    const useRtl = opts.rtl ?? (this.opts.rtl || RTL_CHAR_RE.test(text));
    if (useRtl) {
      this.bodyXml.push(
        buildRtlParagraphXml(text, {
          styleId: opts.styleId ?? "Normal",
          align: opts.align ?? "start",
          keepNext: opts.keepNext ?? false,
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
          keepNext: opts.keepNext ?? false,
          keepLines: opts.keepLines ?? false,
          spaceBefore: opts.spaceBefore ?? 0,
          spaceAfter: opts.spaceAfter ?? 140,
          line: opts.line ?? 276,
          runOpts: this._runOpts(opts.runOpts),
        })
      );
    }
    return this;
  }

  addLtrParagraph(text, opts = {}) {
    return this.addParagraph(text, { ...opts, rtl: false, align: opts.align ?? "left" });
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
      `<w:spacing w:before="120" w:after="160" w:line="264" w:lineRule="auto"/>` +
      `<w:ind w:left="180" w:right="180"/><w:jc w:val="left"/></w:pPr>${inner}</w:p>`
    );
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
    caption = "",
    captionLabel = "جدول",
    useSeqField = true,
    description = "",
  } = {}) {
    this._tableCount++;
    const colCount = headers.length || (rows[0]?.length ?? 1);
    const totalWidth = 9400; // Fits inside A4 (11906 - 2*1247 margins)
    const widths = colWidthsDxa && colWidthsDxa.length === colCount
      ? colWidthsDxa
      : Array(colCount).fill(Math.floor(totalWidth / colCount));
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

        const keepNextCell = keepWithNextRows && !isLast;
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
    // Small post-table spacing paragraph
    this.bodyXml.push('<w:p><w:pPr><w:spacing w:before="0" w:after="120"/></w:pPr></w:p>');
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

  _buildSectPrXml() {
    let w = this.opts.pageSize === "LETTER" ? 12240 : 11906;
    let h = this.opts.pageSize === "LETTER" ? 15840 : 16838;
    if (this.opts.landscape) [w, h] = [h, w];
    const m = this.opts.marginsMm;
    const pgSz = `<w:pgSz w:w="${w}" w:h="${h}"${this.opts.landscape ? ' w:orient="landscape"' : ""}/>`;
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
      (this.opts.titlePage ? "<w:titlePg/>" : "") +
      (this.opts.rtl ? "<w:bidi/>" : "") +
      (this.opts.rtlGutter ? "<w:rtlGutter/>" : "") +
      `</w:sectPr>`;
  }

  buildBuffer() {
    const nowIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");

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
    ${this.bodyXml.join("\n    ")}
    ${this._buildSectPrXml()}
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
