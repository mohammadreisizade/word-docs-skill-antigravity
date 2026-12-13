#!/usr/bin/env node
/**
 * Zero-dependency OOXML (.docx) BiDi, Font-Isolation, Schema & Accessibility Auditor.
 * Usage: node scripts/audit_docx.mjs <file.docx> [--json] [--strict]
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { readZip } from "./lib/zip.mjs";
import { parseXml, localName, childElements, firstChild, getTextContent, walkElements } from "./lib/xml.mjs";
import { CONTAINER_ORDER_MAP, checkElementOrder } from "./lib/ooxml_schema.mjs";
import { RTL_CHAR_RE, PERSIAN_SPECIFIC_RE, LATIN_LETTER_RE, LRM } from "./bidi_text.mjs";

function isOnOffTrue(node) {
  if (!node) return false;
  const val = node.attrs?.["w:val"] ?? node.attrs?.val;
  if (val === undefined) return true;
  return !["0", "false", "off"].includes(String(val).toLowerCase());
}

function parseStyleMap(stylesRoot) {
  const map = new Map();
  if (!stylesRoot) return map;
  const stylesEl = firstChild(stylesRoot, "styles") || stylesRoot;
  for (const st of childElements(stylesEl, "style")) {
    const id = st.attrs["w:styleId"] || st.attrs.styleId;
    if (!id) continue;
    const basedOn = firstChild(st, "basedOn")?.attrs?.["w:val"] || null;
    const pPr = firstChild(st, "pPr");
    const rPr = firstChild(st, "rPr");
    const bidiEl = pPr ? firstChild(pPr, "bidi") : null;
    const outlineEl = pPr ? firstChild(pPr, "outlineLvl") : null;
    map.set(id, {
      id,
      basedOn,
      hasBidi: bidiEl ? isOnOffTrue(bidiEl) : null,
      outlineLvl: outlineEl ? Number(outlineEl.attrs?.["w:val"]) : null,
      pPr,
      rPr,
    });
  }
  return map;
}

function styleInheritsBidi(styleId, styleMap, docDefaultBidi = false) {
  const seen = new Set();
  let cur = styleId;
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    const st = styleMap.get(cur);
    if (!st) break;
    if (st.hasBidi !== null) return st.hasBidi;
    cur = st.basedOn;
  }
  return docDefaultBidi;
}

function getHeadingLevel(styleId, styleMap) {
  if (!styleId) return null;
  const m = String(styleId).match(/^Heading(\d+)$/i);
  if (m) return Number(m[1]);
  const seen = new Set();
  let cur = styleId;
  while (cur && !seen.has(cur)) {
    seen.add(cur);
    const st = styleMap.get(cur);
    if (!st) break;
    if (st.outlineLvl !== null && st.outlineLvl >= 0 && st.outlineLvl <= 8) {
      return st.outlineLvl + 1;
    }
    cur = st.basedOn;
  }
  return null;
}

export function auditDocxBuffer(buf) {
  const errors = [];
  const warnings = [];
  const stats = {
    paragraphs: 0,
    rtlParagraphs: 0,
    ltrParagraphs: 0,
    runs: 0,
    tables: 0,
    images: 0,
    isPersianDoc: false,
    isRtlDoc: false,
  };

  const addError = (code, message, location = "") =>
    errors.push({ severity: "error", code, message, location });
  const addWarning = (code, message, location = "") =>
    warnings.push({ severity: "warning", code, message, location });

  let entries;
  try {
    entries = readZip(buf);
  } catch (err) {
    addError("ZIP_INVALID", err.message);
    return { ok: false, errors, warnings, stats };
  }

  const requiredParts = [
    "[Content_Types].xml",
    "_rels/.rels",
    "word/document.xml",
    "word/_rels/document.xml.rels",
  ];
  for (const req of requiredParts) {
    if (!entries.has(req)) {
      addError("OPC_MISSING_PART", `Required OOXML part missing: ${req}`, req);
    }
  }

  // Parse all XML parts and verify well-formedness
  const parsedXml = new Map();
  for (const [name, data] of entries.entries()) {
    if (!name.endsWith(".xml") && !name.endsWith(".rels")) continue;
    try {
      parsedXml.set(name, parseXml(data.toString("utf8")));
    } catch (err) {
      addError("XML_MALFORMED", `Invalid XML in ${name}: ${err.message}`, name);
    }
  }

  // Verify word/_rels/document.xml.rels targets & external security
  const docRels = parsedXml.get("word/_rels/document.xml.rels");
  if (docRels) {
    const relsRoot = firstChild(docRels, "Relationships");
    for (const rel of childElements(relsRoot, "Relationship")) {
      const targetMode = rel.attrs.TargetMode || "";
      const target = rel.attrs.Target || "";
      const type = rel.attrs.Type || "";
      if (targetMode === "External") {
        if (!type.endsWith("/hyperlink")) {
          addWarning(
            "SEC_EXTERNAL_RESOURCE",
            `External non-hyperlink resource referenced (${type} -> ${target}).`,
            "word/_rels/document.xml.rels"
          );
        }
      } else if (target) {
        const resolved = path.posix.normalize(path.posix.join("word", target)).replace(/^\/+/, "");
        if (!entries.has(resolved)) {
          addError(
            "OPC_BROKEN_REL",
            `Relationship points to missing package part: ${resolved}`,
            "word/_rels/document.xml.rels"
          );
        }
      }
    }
  }

  // Check core metadata (accessibility)
  const coreXml = parsedXml.get("docProps/core.xml");
  if (!coreXml) {
    addWarning("A11Y_NO_CORE_METADATA", "Missing docProps/core.xml (Title/Creator metadata).", "docProps/core.xml");
  } else {
    const cp = firstChild(coreXml, "coreProperties");
    const title = getTextContent(firstChild(cp, "title")).trim();
    const creator = getTextContent(firstChild(cp, "creator")).trim();
    if (!title) addWarning("A11Y_EMPTY_TITLE", "Document core metadata <dc:title> is empty.", "docProps/core.xml");
    if (!creator) addWarning("A11Y_EMPTY_CREATOR", "Document core metadata <dc:creator> is empty.", "docProps/core.xml");
  }

  // Schema order audit across word/*.xml
  for (const [name, root] of parsedXml.entries()) {
    if (!name.startsWith("word/") || !name.endsWith(".xml")) continue;
    walkElements(root, (node) => {
      const ln = localName(node.name);
      const order = CONTAINER_ORDER_MAP[ln];
      if (order) {
        for (const issue of checkElementOrder(node, order)) {
          addError(
            "XSD_ELEMENT_ORDER",
            `Out-of-order <${issue.curr}> after <${issue.prev}> inside <${issue.container}>.`,
            name
          );
        }
      }
    });
  }

  // Audit styles.xml
  const stylesRoot = parsedXml.get("word/styles.xml");
  const styleMap = parseStyleMap(stylesRoot);
  let docDefaultBidi = false;
  let docDefaultHasLang = false;

  if (!stylesRoot) {
    addWarning("OOXML_NO_STYLES", "Missing word/styles.xml; document relies solely on direct formatting.", "word/styles.xml");
  } else {
    const stylesEl = firstChild(stylesRoot, "styles");
    const docDefaults = firstChild(stylesEl, "docDefaults");
    const pPrDef = docDefaults ? firstChild(firstChild(docDefaults, "pPrDefault") || {}, "pPr") : null;
    if (pPrDef && isOnOffTrue(firstChild(pPrDef, "bidi"))) docDefaultBidi = true;

    const rPrDef = docDefaults ? firstChild(firstChild(docDefaults, "rPrDefault") || {}, "rPr") : null;
    if (rPrDef) {
      const rFonts = firstChild(rPrDef, "rFonts");
      if (rFonts) {
        const hasExplicit = rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"] || rFonts.attrs["w:cs"];
        const hasTheme = rFonts.attrs["w:asciiTheme"] || rFonts.attrs["w:hAnsiTheme"] || rFonts.attrs["w:cstheme"];
        if (hasExplicit && hasTheme) {
          addError(
            "FONT_THEME_CONFLICT",
            "docDefaults <w:rFonts> mixes explicit font attributes with *Theme attributes; theme fonts can override custom fonts.",
            "word/styles.xml"
          );
        }
        if ((rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"]) && !rFonts.attrs["w:cs"]) {
          addError(
            "FONT_MISSING_CS_SLOT",
            "docDefaults <w:rFonts> sets ascii/hAnsi without w:cs; Persian/Arabic text will fall back.",
            "word/styles.xml"
          );
        }
      }
      const sz = firstChild(rPrDef, "sz");
      const szCs = firstChild(rPrDef, "szCs");
      if (sz && !szCs) {
        addWarning("FONT_MISSING_SZCS", "docDefaults sets <w:sz> without <w:szCs>.", "word/styles.xml");
      }
      if (firstChild(rPrDef, "lang")) docDefaultHasLang = true;
    }

    // Check Normal style too
    const normalSt = styleMap.get("Normal");
    if (normalSt?.rPr) {
      const rFonts = firstChild(normalSt.rPr, "rFonts");
      if (rFonts) {
        const hasExplicit = rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"] || rFonts.attrs["w:cs"];
        const hasTheme = rFonts.attrs["w:asciiTheme"] || rFonts.attrs["w:hAnsiTheme"] || rFonts.attrs["w:cstheme"];
        if (hasExplicit && hasTheme) {
          addError(
            "FONT_THEME_CONFLICT",
            "Normal style <w:rFonts> mixes explicit fonts with *Theme overrides.",
            "word/styles.xml"
          );
        }
        if ((rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"]) && !rFonts.attrs["w:cs"]) {
          addError(
            "FONT_MISSING_CS_SLOT",
            "Normal style <w:rFonts> omits w:cs.",
            "word/styles.xml"
          );
        }
      }
    }
  }

  // Scan main document + headers/footers
  const textParts = Array.from(parsedXml.keys()).filter((n) =>
    n === "word/document.xml" || /^word\/(header|footer)\d+\.xml$/.test(n)
  );

  // First pass: detect whether whole doc is Persian / RTL
  let allText = "";
  for (const partName of textParts) {
    allText += getTextContent(parsedXml.get(partName));
  }
  stats.isRtlDoc = RTL_CHAR_RE.test(allText);
  stats.isPersianDoc = PERSIAN_SPECIFIC_RE.test(allText);

  if (!docDefaultHasLang && stats.isRtlDoc) {
    addWarning("A11Y_NO_DEFAULT_LANG", "docDefaults <w:rPr> lacks <w:lang>.", "word/styles.xml");
  }

  // Audit paragraphs, runs, tables, headings, drawings, sections
  let prevHeadingLevel = 0;
  let consecutiveEmptyParas = 0;

  for (const partName of textParts) {
    const root = parsedXml.get(partName);

    // Check paragraphs
    walkElements(root, (pNode, ancestors) => {
      if (localName(pNode.name) !== "p") return;
      stats.paragraphs++;
      const loc = `${partName}#p${stats.paragraphs}`;

      const pPr = firstChild(pNode, "pPr");
      const styleId = pPr ? firstChild(pPr, "pStyle")?.attrs?.["w:val"] : null;
      const directBidiNode = pPr ? firstChild(pPr, "bidi") : null;
      const effectiveBidi = directBidiNode
        ? isOnOffTrue(directBidiNode)
        : styleInheritsBidi(styleId, styleMap, docDefaultBidi);

      if (effectiveBidi) stats.rtlParagraphs++;
      else stats.ltrParagraphs++;

      const paraText = getTextContent(pNode);
      const hasRtlChars = RTL_CHAR_RE.test(paraText);
      const hasDrawing = childElements(pNode, "r").some((r) => firstChild(r, "drawing"));
      const hasBr = childElements(pNode, "r").some((r) => firstChild(r, "br"));
      const hasSectPr = Boolean(pPr && firstChild(pPr, "sectPr"));

      if (!paraText.trim() && !hasDrawing && !hasBr && !hasSectPr && partName === "word/document.xml") {
        consecutiveEmptyParas++;
        if (consecutiveEmptyParas === 2) {
          addWarning(
            "TYPO_EMPTY_SPACERS",
            "Consecutive empty paragraphs used for spacing; use <w:spacing> or page breaks instead.",
            loc
          );
        }
      } else {
        consecutiveEmptyParas = 0;
      }

      // Check Heading level hierarchy on main document
      if (partName === "word/document.xml") {
        const hLvl = getHeadingLevel(styleId, styleMap);
        if (hLvl !== null) {
          if (prevHeadingLevel > 0 && hLvl > prevHeadingLevel + 1) {
            addWarning(
              "A11Y_SKIPPED_HEADING",
              `Heading level jumped from H${prevHeadingLevel} to H${hLvl} (${styleId}).`,
              loc
            );
          }
          prevHeadingLevel = hLvl;
        }
      }

      // CRITICAL RTL CHECK: paragraph contains RTL chars without w:bidi
      if (hasRtlChars && !effectiveBidi) {
        addError(
          "BIDI_MISSING_P_BIDI",
          `Paragraph contains Persian/Arabic text but lacks <w:bidi/> (sample: "${paraText.slice(0, 40)}").`,
          loc
        );
      }

      // RTL paragraphs with physical w:jc="right" break/flip alignment in Word (especially lists and tables)
      const pJc = pPr ? firstChild(pPr, "jc")?.attrs?.["w:val"] : null;
      if (effectiveBidi && pJc === "right") {
        addError(
          "BIDI_PHYSICAL_RIGHT_JC",
          `RTL paragraph uses <w:jc w:val="right"/> instead of "start"; Word flips physical "right" inside <w:bidi/> paragraphs (breaks list/table alignment).`,
          loc
        );
      }

      // Check ISIRI 9147 Arabic Kaf/Yeh inside Persian documents
      if (stats.isPersianDoc && /[\u0643\u064A\u0649]/.test(paraText)) {
        addWarning(
          "ISIRI_ARABIC_CHAR",
          `Arabic Kaf/Yeh (ك/ي/ى) found in Persian document; normalize to Persian ک/ی (${loc}).`,
          loc
        );
      }

      // Check runs inside paragraph
      const runs = [];
      walkElements(pNode, (rNode) => {
        if (localName(rNode.name) === "r") runs.push(rNode);
      });

      for (const rNode of runs) {
        stats.runs++;
        const rPr = firstChild(rNode, "rPr");
        const rText = childElements(rNode, "t").map(getTextContent).join("");
        const tNodes = childElements(rNode, "t");

        // Check xml:space="preserve" on whitespace-bounded <w:t>
        for (const tNode of tNodes) {
          const tv = getTextContent(tNode);
          if ((/^\s|\s$/.test(tv) || /\s{2,}/.test(tv)) && tNode.attrs["xml:space"] !== "preserve") {
            addError(
              "XML_WHITESPACE_NOT_PRESERVED",
              `<w:t> has leading/trailing/multiple spaces without xml:space="preserve" ("${tv}").`,
              loc
            );
          }
        }

        const rHasRtlChar = RTL_CHAR_RE.test(rText);
        const rHasLatin = LATIN_LETTER_RE.test(rText);
        const rRtlFlag = rPr ? isOnOffTrue(firstChild(rPr, "rtl")) : false;
        const rCsFlag = rPr ? isOnOffTrue(firstChild(rPr, "cs")) : false;

        // Check field instructions for invalid \* hindi switch
        for (const instr of childElements(rNode, "instrText")) {
          const iv = getTextContent(instr);
          if (/\\\*\s*hindi\b/i.test(iv)) {
            addError(
              "FIELD_INVALID_HINDI_SWITCH",
              `Field instruction uses invalid "\\* hindi" switch ("${iv.trim()}"); Word renders an error. Use "\\* ARABIC".`,
              loc
            );
          }
        }

        // Pure English/Latin run mistakenly flagged with <w:rtl/> or <w:cs/>
        if (rHasLatin && !rHasRtlChar && (rRtlFlag || rCsFlag)) {
          addError(
            "BIDI_LTR_RUN_HAS_RTL_OR_CS",
            `English/Latin run ("${rText.slice(0, 35)}") has <w:rtl/> or <w:cs/> set, which breaks punctuation and font routing.`,
            loc
          );
        }

        // Mixed Persian + multi-letter English inside single run
        if (rHasRtlChar && /[A-Za-z]{2,}/.test(rText)) {
          addWarning(
            "BIDI_UNSPLIT_MIXED_RUN",
            `Single <w:r> mixes Persian/Arabic and English ("${rText.slice(0, 45)}"); split into separate RTL and LTR runs.`,
            loc
          );
        }

        // Weak operator trailing in RTL context without LRM
        if (effectiveBidi && /(?:C\+\+|C#)(?!\u200E)/.test(rText)) {
          addWarning(
            "BIDI_WEAK_OPERATOR_NO_LRM",
            `Token like C++/C# inside RTL paragraph lacks trailing LRM (\\u200E) and may visually flip.`,
            loc
          );
        }

        // Unparsed inline markdown asterisks in non-code runs
        const isCodePara = /code/i.test(styleId || "");
        const rFontName = rPr ? (firstChild(rPr, "rFonts")?.attrs?.["w:ascii"] || "") : "";
        const isMonoFont = /(consolas|courier|cascadia|fira\s*code|jetbrains|monaco|menlo)/i.test(rFontName);
        if (!isCodePara && !isMonoFont && /\*\*[^*\n]{2,}\*\*/.test(rText)) {
          addWarning(
            "TYPO_RAW_MARKDOWN_SYNTAX",
            `Literal "**bold**" markdown syntax leaked into Word run ("${rText.slice(0, 40)}"); convert to bold <w:b/>+<w:bCs/> runs.`,
            loc
          );
        }

        if (rPr) {
          const rFonts = firstChild(rPr, "rFonts");
          if (rFonts) {
            const hasAscii = Boolean(rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"]);
            const hasCs = Boolean(rFonts.attrs["w:cs"]);
            const hasTheme = Boolean(rFonts.attrs["w:asciiTheme"] || rFonts.attrs["w:hAnsiTheme"] || rFonts.attrs["w:cstheme"]);
            if (hasTheme && (hasAscii || hasCs)) {
              addError(
                "FONT_RUN_THEME_CONFLICT",
                `Run <w:rFonts> mixes explicit font names with *Theme attributes.`,
                loc
              );
            }
            if (rHasRtlChar && hasAscii && !hasCs) {
              addError(
                "FONT_RTL_RUN_MISSING_CS",
                `RTL run sets w:ascii/w:hAnsi without w:cs; Persian/Arabic text will use fallback font.`,
                loc
              );
            }
          }
          const sz = firstChild(rPr, "sz");
          const szCs = firstChild(rPr, "szCs");
          if (sz && !szCs && rHasRtlChar) {
            addError(
              "FONT_RTL_RUN_MISSING_SZCS",
              `RTL run sets <w:sz> without <w:szCs>; Persian/Arabic font size will not match English.`,
              loc
            );
          }
          const b = firstChild(rPr, "b");
          const bCs = firstChild(rPr, "bCs");
          if (b && isOnOffTrue(b) && !bCs && rHasRtlChar) {
            addWarning(
              "FONT_RTL_RUN_MISSING_BCS",
              `RTL run sets <w:b/> without <w:bCs/>; Persian bold weight may not apply.`,
              loc
            );
          }
        }
      }
    });

    // Check tables
    walkElements(root, (tblNode, ancestors) => {
      if (localName(tblNode.name) !== "tbl") return;
      stats.tables++;
      const loc = `${partName}#tbl${stats.tables}`;
      if (ancestors.some((a) => localName(a.name) === "tc")) {
        addWarning("A11Y_NESTED_TABLE", "Nested table detected inside <w:tc>; flatten into separate tables for WCAG/PDF-UA.", loc);
      }

      const tblPr = firstChild(tblNode, "tblPr");
      const tblGrid = firstChild(tblNode, "tblGrid");
      const tblText = getTextContent(tblNode);
      const hasRtl = RTL_CHAR_RE.test(tblText);

      // Verify tbl -> tblPr -> tblGrid -> tr child sequence
      const tblOrderIdx = (n) => (n === "tblPr" ? 0 : n === "tblGrid" ? 1 : n === "tr" ? 2 : -1);
      let maxTblOrder = -1;
      for (const ch of tblNode.children || []) {
        if (ch.type !== "element") continue;
        const oi = tblOrderIdx(localName(ch.name));
        if (oi === -1) continue;
        if (oi < maxTblOrder) {
          addError("XSD_ELEMENT_ORDER", `Out-of-order <${ch.name}> inside <w:tbl> (must be tblPr -> tblGrid -> tr).`, loc);
        } else {
          maxTblOrder = oi;
        }
      }

      const gridCols = tblGrid ? childElements(tblGrid, "gridCol") : [];
      const gridColCount = gridCols.length;
      const totalGridW = gridCols.reduce((s, g) => s + Number(g.attrs?.["w:w"] || 0), 0);

      if (!tblGrid || gridColCount === 0) {
        addWarning("TBL_NO_GRID", "Table lacks <w:tblGrid> column width definitions.", loc);
      }
      if (hasRtl && (!tblPr || !isOnOffTrue(firstChild(tblPr, "bidiVisual")))) {
        addError(
          "BIDI_TABLE_MISSING_BIDIVISUAL",
          "Table contains RTL text but <w:tblPr> lacks <w:bidiVisual/>; columns render left-to-right.",
          loc
        );
      }

      const hasTblCellMar = Boolean(tblPr && firstChild(tblPr, "tblCellMar"));
      const hasTblAlt = Boolean(tblPr && (firstChild(tblPr, "tblCaption") || firstChild(tblPr, "tblDescription")));
      if (!hasTblAlt) {
        addWarning("A11Y_TABLE_NO_ALT", "Table lacks <w:tblCaption> or <w:tblDescription> alt text.", loc);
      }
      if (tblPr && !firstChild(tblPr, "tblLayout")) {
        addWarning("TBL_NO_LAYOUT_MODE", "Table <w:tblPr> lacks explicit <w:tblLayout> (recommend fixed).", loc);
      }

      const rows = childElements(tblNode, "tr");
      let sawMergedCells = false;
      let sawLegacyHMerge = false;
      let anyCellMargin = hasTblCellMar;

      if (rows.length > 0) {
        const firstTrPr = firstChild(rows[0], "trPr");
        if (!firstTrPr || !isOnOffTrue(firstChild(firstTrPr, "tblHeader"))) {
          addWarning("A11Y_TABLE_NO_HEADER", "Table first row lacks <w:tblHeader/> for accessibility/page-break repeat.", loc);
        }
        rows.forEach((tr, idx) => {
          const trLoc = `${loc}#r${idx + 1}`;
          const trPr = firstChild(tr, "trPr");
          if (!trPr || !isOnOffTrue(firstChild(trPr, "cantSplit"))) {
            addWarning("TYPO_TABLE_NO_CANTSPLIT", `Table row ${idx + 1} lacks <w:cantSplit/>.`, trLoc);
          }
          const trHeight = trPr ? firstChild(trPr, "trHeight") : null;
          if (trHeight && trHeight.attrs?.["w:hRule"] === "exact") {
            addWarning("TYPO_TABLE_EXACT_ROW_HEIGHT", `Row ${idx + 1} uses exact <w:trHeight>; wrapped RTL text may clip.`, trLoc);
          }

          const tcs = childElements(tr, "tc");
          let rowSpanSum = 0;
          let rowTcW = 0;
          let allTcWDxa = true;
          let rowHasContent = false;
          let rowHasContinuation = false;

          for (const tc of tcs) {
            if (childElements(tc, "p").length === 0) {
              addError("TBL_CELL_MISSING_PARAGRAPH", `Cell in row ${idx + 1} lacks mandatory <w:p> element.`, trLoc);
            }
            const tcPr = firstChild(tc, "tcPr");
            if (tcPr && firstChild(tcPr, "tcMar")) anyCellMargin = true;
            const gridSpan = Number(tcPr ? (firstChild(tcPr, "gridSpan")?.attrs?.["w:val"] || 1) : 1);
            rowSpanSum += gridSpan;
            if (gridSpan > 1) sawMergedCells = true;

            const vMerge = tcPr ? firstChild(tcPr, "vMerge") : null;
            if (vMerge) {
              sawMergedCells = true;
              if (!vMerge.attrs?.["w:val"]) rowHasContinuation = true;
            }
            if (tcPr && firstChild(tcPr, "hMerge")) sawLegacyHMerge = true;

            const tcW = tcPr ? firstChild(tcPr, "tcW") : null;
            if (tcW && (!tcW.attrs?.["w:type"] || tcW.attrs["w:type"] === "dxa")) {
              rowTcW += Number(tcW.attrs?.["w:w"] || 0);
            } else {
              allTcWDxa = false;
            }

            if (getTextContent(tc).trim()) rowHasContent = true;
            walkElements(tc, (sub) => {
              if (localName(sub.name) === "drawing") rowHasContent = true;
            });
          }

          if (gridColCount > 0 && rowSpanSum !== gridColCount) {
            addError(
              "TBL_INVALID_GRID_SPAN",
              `Row ${idx + 1} spans ${rowSpanSum} grid columns, but <w:tblGrid> defines ${gridColCount}.`,
              trLoc
            );
          }
          if (allTcWDxa && totalGridW > 0 && rowTcW > 0 && Math.abs(rowTcW - totalGridW) > gridColCount * 2) {
            addWarning(
              "TBL_WIDTH_MISMATCH",
              `Row ${idx + 1} cell widths sum (${rowTcW} dxa) differs from <w:tblGrid> sum (${totalGridW} dxa).`,
              trLoc
            );
          }
          if (!rowHasContent && !rowHasContinuation) {
            addWarning("A11Y_TABLE_EMPTY_ROW", `Row ${idx + 1} is completely blank (avoid blank spacer rows in tables).`, trLoc);
          }
        });
      }

      if (!anyCellMargin) {
        addWarning("TBL_MISSING_CELL_MARGINS", "Table defines neither <w:tblCellMar> nor cell <w:tcMar> padding.", loc);
      }
      if (sawMergedCells) {
        addWarning("A11Y_TABLE_MERGED_CELLS", "Table uses merged cells (gridSpan/vMerge); avoid merges in data tables for WCAG/PDF-UA.", loc);
      }
      if (sawLegacyHMerge) {
        addWarning("A11Y_TABLE_LEGACY_HMERGE", "Table uses deprecated <w:hMerge>; replace with <w:gridSpan>.", loc);
      }

      // Check narrow header columns likely to split Persian words mid-character
      if (rows.length > 0) {
        const hdrCells = childElements(rows[0], "tc");
        for (const hTc of hdrCells) {
          const hTcPr = firstChild(hTc, "tcPr");
          const hW = Number(firstChild(hTcPr || {}, "tcW")?.attrs?.["w:w"] || 0);
          const hWords = getTextContent(hTc).trim().split(/\s+/).filter(Boolean);
          const longRtlWord = hWords.find((w) => RTL_CHAR_RE.test(w) && w.replace(/[\u200c\u200e\u200f]/g, "").length >= 4);
          if (hW > 0 && hW < 780 && longRtlWord) {
            addWarning(
              "TBL_NARROW_COLUMN_WRAP",
              `Header column width (${hW} dxa) is too narrow for "${longRtlWord}" and risks mid-word wrapping; widen to >=800 dxa or use short label like "کد".`,
              loc
            );
          }
        }
      }

      // Determine active section width for this table (only in document.xml)
      if (partName === "word/document.xml" && gridColCount >= 5) {
        const docBody = firstChild(firstChild(root, "document") || root, "body");
        if (docBody) {
          let activePgW = 0;
          let seenTarget = false;
          for (const bCh of docBody.children || []) {
            if (bCh === tblNode) seenTarget = true;
            if (bCh.type === "element" && localName(bCh.name) === "p") {
              const bPPr = firstChild(bCh, "pPr");
              const midSect = bPPr ? firstChild(bPPr, "sectPr") : null;
              if (midSect && seenTarget) {
                activePgW = Number(firstChild(midSect, "pgSz")?.attrs?.["w:w"] || 0);
                break;
              }
            }
            if (bCh.type === "element" && localName(bCh.name) === "sectPr" && seenTarget) {
              activePgW = Number(firstChild(bCh, "pgSz")?.attrs?.["w:w"] || 0);
              break;
            }
          }
          if (activePgW > 0 && activePgW < 13000) {
            const narrowProseCols = gridCols.filter((g, gi) => {
              const gw = Number(g.attrs?.["w:w"] || 0);
              if (gw <= 0 || gw >= 1500) return false;
              return rows.some((r) => getTextContent(childElements(r, "tc")[gi] || {}).trim().length > 15);
            });
            if (narrowProseCols.length > 0) {
              addWarning(
                "TBL_WIDE_PORTRAIT_CANDIDATE",
                `Table has ${gridColCount} columns with narrow prose cells inside a Portrait section (${activePgW} dxa wide); consider switching this table to Landscape A4 (16838 dxa).`,
                loc
              );
            }
          }
        }
      }
    });

    // Check drawings (images alt text)
    walkElements(root, (node) => {
      if (localName(node.name) !== "docPr") return;
      stats.images++;
      const loc = `${partName}#img${stats.images}`;
      const descr = (node.attrs.descr || "").trim();
      let isDecorative = false;
      walkElements(node, (sub) => {
        if (localName(sub.name) === "decorative" && (sub.attrs.val === "1" || sub.attrs.val === "true")) {
          isDecorative = true;
        }
      });
      if (!descr && !isDecorative) {
        addWarning("A11Y_IMAGE_NO_ALT", "Image <wp:docPr> lacks descriptive alt text (descr attribute).", loc);
      }
    });
  }

  // Check numbering.xml for Devanagari-producing hindiNumbers
  const numberingRoot = parsedXml.get("word/numbering.xml");
  if (numberingRoot) {
    walkElements(numberingRoot, (node) => {
      if (localName(node.name) === "numFmt" && node.attrs?.["w:val"] === "hindiNumbers") {
        addWarning(
          "BIDI_HINDI_NUMBERS_DEVANAGARI",
          `<w:numFmt w:val="hindiNumbers"/> renders Devanagari digits (१, २, ३) in Word; use "decimal".`,
          "word/numbering.xml"
        );
      }
    });
  }

  // Check section properties in document.xml
  const docXml = parsedXml.get("word/document.xml");
  if (docXml) {
    walkElements(docXml, (sectPr) => {
      if (localName(sectPr.name) !== "sectPr") return;
      const pgSz = firstChild(sectPr, "pgSz");
      if (pgSz && stats.isRtlDoc) {
        const w = Number(pgSz.attrs["w:w"]);
        const h = Number(pgSz.attrs["w:h"]);
        if (w === 12240 && h === 15840) {
          addWarning(
            "PAGE_US_LETTER_ON_RTL",
            "Section uses US Letter (12240x15840 dxa); consider ISO A4 (11906x16838 dxa) for Persian/international documents.",
            "word/document.xml"
          );
        }
      }
      if (stats.isRtlDoc && !isOnOffTrue(firstChild(sectPr, "bidi"))) {
        addWarning(
          "BIDI_SECTPR_MISSING_BIDI",
          "Section properties <w:sectPr> lack <w:bidi/> in an RTL document.",
          "word/document.xml"
        );
      }
    });
  }

  return {
    ok: errors.length === 0,
    errors,
    warnings,
    stats,
  };
}

// CLI entrypoint
if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  const args = process.argv.slice(2);
  const filePath = args.find((a) => !a.startsWith("--"));
  const asJson = args.includes("--json");
  const strict = args.includes("--strict");

  if (!filePath) {
    console.error("Usage: node scripts/audit_docx.mjs <file.docx> [--json] [--strict]");
    process.exit(2);
  }

  const buf = fs.readFileSync(filePath);
  const report = auditDocxBuffer(buf);

  if (asJson) {
    console.log(JSON.stringify(report, null, 2));
  } else {
    console.log(`=== Audit: ${path.basename(filePath)} ===`);
    console.log(
      `Paragraphs: ${report.stats.paragraphs} (RTL: ${report.stats.rtlParagraphs}, LTR: ${report.stats.ltrParagraphs}) | ` +
      `Runs: ${report.stats.runs} | Tables: ${report.stats.tables} | Images: ${report.stats.images}`
    );
    console.log(`Errors: ${report.errors.length} | Warnings: ${report.warnings.length}`);
    for (const e of report.errors) {
      console.log(`  [ERROR] ${e.code} (${e.location}): ${e.message}`);
    }
    for (const w of report.warnings) {
      console.log(`  [WARN]  ${w.code} (${w.location}): ${w.message}`);
    }
    if (report.errors.length === 0 && report.warnings.length === 0) {
      console.log("PASS: All OOXML, BiDi, font-isolation, and accessibility checks passed.");
    }
  }

  const failed = report.errors.length > 0 || (strict && report.warnings.length > 0);
  process.exit(failed ? 1 : 0);
}
