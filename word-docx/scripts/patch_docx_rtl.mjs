#!/usr/bin/env node
/**
 * Zero-dependency OOXML (.docx) RTL/BiDi & Font Hardening Post-Processor.
 * Repairs outputs from python-docx, docx (npm), Pandoc, or templates so that
 * mixed Persian/Arabic + English text preserves fonts, sizes, RTL flow, and
 * strict ECMA-376 element ordering.
 *
 * Usage:
 *   node scripts/patch_docx_rtl.mjs <input.docx> <output.docx> [options]
 * Options:
 *   --ascii-font <name>   Latin font (default: Calibri)
 *   --cs-font <name>      Complex Script font (default: B Nazanin)
 *   --code-font <name>    Monospace font (default: Consolas)
 *   --lang-bidi <code>    BiDi language tag (default: fa-IR)
 *   --a4                  Convert US Letter sectPr to ISO A4 (11906x16838 dxa)
 *   --persian-digits      Convert prose digits to Persian (۰-۹)
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { readZip, writeZip } from "./lib/zip.mjs";
import {
  parseXml, serializeXml, el, textNode, localName,
  childElements, firstChild, getTextContent, walkElements
} from "./lib/xml.mjs";
import {
  CONTAINER_ORDER_MAP, PPR_ORDER, RPR_ORDER, TBLPR_ORDER,
  TRPR_ORDER, SECTPR_ORDER, SETTINGS_ORDER,
  sortContainerChildren, upsertOrderedChild
} from "./lib/ooxml_schema.mjs";
import {
  RTL_CHAR_RE, LATIN_LETTER_RE, splitBidiSegments, escapeXml
} from "./bidi_text.mjs";

function cloneNode(node) {
  return JSON.parse(JSON.stringify(node));
}

function getOrAddChild(parent, name, orderList = null) {
  let ch = firstChild(parent, localName(name));
  if (!ch) {
    ch = el(name, {}, []);
    parent.children.push(ch);
    if (orderList) sortContainerChildren(parent, orderList);
  }
  return ch;
}

function removeChildByLocal(parent, targetLocal) {
  parent.children = (parent.children || []).filter(
    (ch) => !(ch.type === "element" && localName(ch.name) === targetLocal)
  );
}

function isMonospaceRPr(rPr) {
  if (!rPr) return false;
  const rStyle = firstChild(rPr, "rStyle")?.attrs?.["w:val"] || "";
  if (/code/i.test(rStyle)) return true;
  const rf = firstChild(rPr, "rFonts");
  if (!rf) return false;
  const f = rf.attrs["w:ascii"] || rf.attrs["w:hAnsi"] || rf.attrs["w:cs"] || "";
  return /(consolas|courier|cascadia|fira\s*code|jetbrains|monaco|menlo|monospace)/i.test(f);
}

function hardenRFonts(rPr, asciiFont, csFont) {
  const rFonts = getOrAddChild(rPr, "w:rFonts", RPR_ORDER);
  for (const k of ["w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"]) {
    delete rFonts.attrs[k];
  }
  if (isMonospaceRPr(rPr)) {
    const mono = rFonts.attrs["w:ascii"] || rFonts.attrs["w:hAnsi"] || rFonts.attrs["w:cs"] || "Consolas";
    rFonts.attrs["w:ascii"] = mono;
    rFonts.attrs["w:hAnsi"] = mono;
    rFonts.attrs["w:cs"] = mono;
    rFonts.attrs["w:eastAsia"] = mono;
    return rFonts;
  }
  rFonts.attrs["w:ascii"] = asciiFont;
  rFonts.attrs["w:hAnsi"] = asciiFont;
  rFonts.attrs["w:cs"] = csFont;
  if (!rFonts.attrs["w:eastAsia"]) rFonts.attrs["w:eastAsia"] = asciiFont;
  return rFonts;
}

function syncSzAndBold(rPr) {
  const sz = firstChild(rPr, "sz");
  const szCs = firstChild(rPr, "szCs");
  if (sz && !szCs && sz.attrs["w:val"]) {
    upsertOrderedChild(rPr, RPR_ORDER, el("w:szCs", { "w:val": sz.attrs["w:val"] }));
  } else if (szCs && !sz && szCs.attrs["w:val"]) {
    upsertOrderedChild(rPr, RPR_ORDER, el("w:sz", { "w:val": szCs.attrs["w:val"] }));
  }
  const b = firstChild(rPr, "b");
  const bCs = firstChild(rPr, "bCs");
  if (b && !bCs) {
    upsertOrderedChild(rPr, RPR_ORDER, el("w:bCs", { ...b.attrs }));
  }
}

export function patchDocxBuffer(buf, opts = {}) {
  const {
    asciiFont = "Calibri",
    csFont = "B Nazanin",
    langLatin = "en-US",
    langBidi = "fa-IR",
    forceA4 = false,
    persianDigits = false,
  } = opts;

  const entries = readZip(buf);

  // 1. Patch word/styles.xml
  if (entries.has("word/styles.xml")) {
    const stylesDoc = parseXml(entries.get("word/styles.xml").toString("utf8"));
    const stylesEl = firstChild(stylesDoc, "styles");
    if (stylesEl) {
      const docDefaults = getOrAddChild(stylesEl, "w:docDefaults");
      const rPrDefault = getOrAddChild(docDefaults, "w:rPrDefault");
      const rPrDef = getOrAddChild(rPrDefault, "w:rPr");
      hardenRFonts(rPrDef, asciiFont, csFont);
      syncSzAndBold(rPrDef);
      if (!firstChild(rPrDef, "lang")) {
        upsertOrderedChild(rPrDef, RPR_ORDER, el("w:lang", { "w:val": langLatin, "w:bidi": langBidi }));
      }
      sortContainerChildren(rPrDef, RPR_ORDER);

      const pPrDefault = getOrAddChild(docDefaults, "w:pPrDefault");
      const pPrDef = getOrAddChild(pPrDefault, "w:pPr");
      if (!firstChild(pPrDef, "widowControl")) {
        upsertOrderedChild(pPrDef, PPR_ORDER, el("w:widowControl"));
      }
      sortContainerChildren(pPrDef, PPR_ORDER);

      for (const st of childElements(stylesEl, "style")) {
        const styleId = st.attrs["w:styleId"] || "";
        const isCodeStyle = /code/i.test(styleId);
        const rPr = firstChild(st, "rPr");
        if (rPr && !isCodeStyle) {
          hardenRFonts(rPr, asciiFont, csFont);
          syncSzAndBold(rPr);
          sortContainerChildren(rPr, RPR_ORDER);
        }
        const pPr = firstChild(st, "pPr");
        if (pPr) {
          if (/^(Normal|Heading\d+|Title|Subtitle|ListParagraph)$/i.test(styleId) && !firstChild(pPr, "bidi")) {
            upsertOrderedChild(pPr, PPR_ORDER, el("w:bidi"));
          }
          const stJc = firstChild(pPr, "jc");
          if (stJc && firstChild(pPr, "bidi") && stJc.attrs["w:val"] === "right") {
            stJc.attrs["w:val"] = "start";
          }
          sortContainerChildren(pPr, PPR_ORDER);
        }
      }
    }
    entries.set("word/styles.xml", Buffer.from(serializeXml(stylesDoc), "utf8"));
  }

  // 2. Patch word/settings.xml
  if (entries.has("word/settings.xml")) {
    const settingsDoc = parseXml(entries.get("word/settings.xml").toString("utf8"));
    const settingsEl = firstChild(settingsDoc, "settings");
    if (settingsEl) {
      upsertOrderedChild(settingsEl, SETTINGS_ORDER, el("w:updateFields", { "w:val": "true" }));
      upsertOrderedChild(settingsEl, SETTINGS_ORDER, el("w:themeFontLang", { "w:val": langLatin, "w:bidi": langBidi }));
      sortContainerChildren(settingsEl, SETTINGS_ORDER);
    }
    entries.set("word/settings.xml", Buffer.from(serializeXml(settingsDoc), "utf8"));
  }

  // 3. Patch document.xml, header*.xml, footer*.xml
  for (const [name, data] of entries.entries()) {
    if (name !== "word/document.xml" && !/^word\/(header|footer)\d+\.xml$/.test(name)) {
      continue;
    }
    const xmlDoc = parseXml(data.toString("utf8"));

    // Fix paragraphs and split/harden mixed runs
    walkElements(xmlDoc, (pNode) => {
      if (localName(pNode.name) !== "p") return;
      const paraText = getTextContent(pNode);
      const hasRtl = RTL_CHAR_RE.test(paraText);
      const pPr = getOrAddChild(pNode, "w:pPr");

      const bidiNode = firstChild(pPr, "bidi");
      const isCodeStyle = /code/i.test(firstChild(pPr, "pStyle")?.attrs?.["w:val"] || "");
      const hasExplicitBidi = Boolean(bidiNode && !["0", "false", "off"].includes(String(bidiNode.attrs["w:val"] ?? "").toLowerCase()));

      if (hasRtl) {
        if (!bidiNode) {
          upsertOrderedChild(pPr, PPR_ORDER, el("w:bidi"));
        }
        const jc = firstChild(pPr, "jc");
        if (!jc) {
          upsertOrderedChild(pPr, PPR_ORDER, el("w:jc", { "w:val": "start" }));
        } else if (jc.attrs["w:val"] === "right") {
          jc.attrs["w:val"] = "start";
        }
      } else if (isCodeStyle) {
        upsertOrderedChild(pPr, PPR_ORDER, el("w:bidi", { "w:val": "0" }));
      } else if (hasExplicitBidi) {
        const jc = firstChild(pPr, "jc");
        if (jc && jc.attrs["w:val"] === "right") {
          jc.attrs["w:val"] = "start";
        }
      }

      // Rebuild direct <w:r> children: split mixed runs & fix rPr
      const newChildren = [];
      for (const ch of pNode.children) {
        if (ch.type !== "element" || localName(ch.name) !== "r") {
          newChildren.push(ch);
          continue;
        }
        const nonTextChildren = (ch.children || []).filter(
          (sub) => !(sub.type === "element" && (localName(sub.name) === "t" || localName(sub.name) === "rPr"))
        );
        const origRPr = firstChild(ch, "rPr");
        const tNodes = childElements(ch, "t");
        if (nonTextChildren.length > 0 || tNodes.length !== 1) {
          // Non-simple run (drawing, br, field): still sanitize rPr if present
          if (origRPr) {
            hardenRFonts(origRPr, asciiFont, csFont);
            syncSzAndBold(origRPr);
            sortContainerChildren(origRPr, RPR_ORDER);
          }
          newChildren.push(ch);
          continue;
        }

        const runText = getTextContent(tNodes[0]);
        if (!runText) {
          newChildren.push(ch);
          continue;
        }

        // If paragraph is pure LTR (no RTL chars), ensure no stray <w:rtl/> or <w:cs/>
        if (!hasRtl && !RTL_CHAR_RE.test(runText)) {
          const rClone = cloneNode(ch);
          const rPr = getOrAddChild(rClone, "w:rPr", RPR_ORDER);
          removeChildByLocal(rPr, "rtl");
          removeChildByLocal(rPr, "cs");
          hardenRFonts(rPr, asciiFont, csFont);
          syncSzAndBold(rPr);
          upsertOrderedChild(rPr, RPR_ORDER, el("w:lang", { "w:val": langLatin }));
          sortContainerChildren(rPr, RPR_ORDER);
          const tEl = firstChild(rClone, "t");
          if (tEl && (/^\s|\s$/.test(runText) || /\s{2,}/.test(runText))) {
            tEl.attrs["xml:space"] = "preserve";
          }
          newChildren.push(rClone);
          continue;
        }

        // Paragraph is RTL or run contains RTL: split mixed segments cleanly
        const segs = splitBidiSegments(runText, {
          normalizePersian: true,
          persianDigitsInProse: persianDigits,
          anchorEdges: false,
          parseInlineMarkdown: false,
        });
        for (const seg of segs) {
          const rPrNew = origRPr ? cloneNode(origRPr) : el("w:rPr");
          if (seg.kind !== "code") {
            hardenRFonts(rPrNew, asciiFont, csFont);
          }
          syncSzAndBold(rPrNew);
          if (seg.kind === "rtl") {
            const rf = firstChild(rPrNew, "rFonts");
            if (rf) rf.attrs["w:hint"] = "cs";
            upsertOrderedChild(rPrNew, RPR_ORDER, el("w:rtl"));
            removeChildByLocal(rPrNew, "cs");
            upsertOrderedChild(rPrNew, RPR_ORDER, el("w:lang", { "w:bidi": langBidi }));
          } else {
            removeChildByLocal(rPrNew, "rtl");
            removeChildByLocal(rPrNew, "cs");
            upsertOrderedChild(rPrNew, RPR_ORDER, el("w:lang", { "w:val": langLatin }));
          }
          sortContainerChildren(rPrNew, RPR_ORDER);

          const tAttrs = (/^\s|\s$/.test(seg.text) || /\s{2,}/.test(seg.text))
            ? { "xml:space": "preserve" }
            : {};
          newChildren.push(el("w:r", {}, [rPrNew, el("w:t", tAttrs, [textNode(seg.text)])]));
        }
      }
      pNode.children = newChildren;
      // Ensure pPr stays first inside <w:p> and properly sorted
      pNode.children = [
        pPr,
        ...pNode.children.filter((c) => c !== pPr),
      ];
      sortContainerChildren(pPr, PPR_ORDER);
    });

    // Fix tables
    walkElements(xmlDoc, (tblNode) => {
      if (localName(tblNode.name) !== "tbl") return;
      const tblPr = getOrAddChild(tblNode, "w:tblPr");
      if (RTL_CHAR_RE.test(getTextContent(tblNode)) && !firstChild(tblPr, "bidiVisual")) {
        upsertOrderedChild(tblPr, TBLPR_ORDER, el("w:bidiVisual"));
      }
      if (firstChild(tblNode, "tblGrid") && !firstChild(tblPr, "tblLayout")) {
        upsertOrderedChild(tblPr, TBLPR_ORDER, el("w:tblLayout", { "w:type": "fixed" }));
      }
      if (!firstChild(tblPr, "tblCellMar")) {
        upsertOrderedChild(
          tblPr,
          TBLPR_ORDER,
          el("w:tblCellMar", {}, [
            el("w:top", { "w:w": "100", "w:type": "dxa" }),
            el("w:left", { "w:w": "140", "w:type": "dxa" }),
            el("w:bottom", { "w:w": "100", "w:type": "dxa" }),
            el("w:right", { "w:w": "140", "w:type": "dxa" }),
          ])
        );
      }
      if (!firstChild(tblPr, "tblLook")) {
        upsertOrderedChild(
          tblPr,
          TBLPR_ORDER,
          el("w:tblLook", {
            "w:val": "0420",
            "w:firstRow": "1",
            "w:lastRow": "0",
            "w:firstColumn": "0",
            "w:lastColumn": "0",
            "w:noHBand": "0",
            "w:noVBand": "1",
          })
        );
      }
      sortContainerChildren(tblPr, TBLPR_ORDER);
      tblNode.children = [
        tblPr,
        ...tblNode.children.filter((c) => c !== tblPr),
      ];

      const rows = childElements(tblNode, "tr");
      rows.forEach((tr, idx) => {
        const trPr = getOrAddChild(tr, "w:trPr");
        if (!firstChild(trPr, "cantSplit")) upsertOrderedChild(trPr, TRPR_ORDER, el("w:cantSplit"));
        if (idx === 0 && !firstChild(trPr, "tblHeader")) upsertOrderedChild(trPr, TRPR_ORDER, el("w:tblHeader"));
        sortContainerChildren(trPr, TRPR_ORDER);
        tr.children = [trPr, ...tr.children.filter((c) => c !== trPr)];
      });
    });

    // Fix sectPr
    walkElements(xmlDoc, (sectPr) => {
      if (localName(sectPr.name) !== "sectPr") return;
      if (RTL_CHAR_RE.test(getTextContent(xmlDoc)) && !firstChild(sectPr, "bidi")) {
        upsertOrderedChild(sectPr, SECTPR_ORDER, el("w:bidi"));
      }
      if (forceA4) {
        upsertOrderedChild(sectPr, SECTPR_ORDER, el("w:pgSz", { "w:w": "11906", "w:h": "16838" }));
      }
      sortContainerChildren(sectPr, SECTPR_ORDER);
    });

    // Final schema-sort pass on all known containers
    walkElements(xmlDoc, (node) => {
      const order = CONTAINER_ORDER_MAP[localName(node.name)];
      if (order) sortContainerChildren(node, order);
    });

    entries.set(name, Buffer.from(serializeXml(xmlDoc), "utf8"));
  }

  return writeZip(entries);
}

// CLI entrypoint
if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(fileURLToPath(import.meta.url))) {
  const args = process.argv.slice(2);
  const pos = [];
  const opts = {};
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === "--ascii-font") opts.asciiFont = args[++i];
    else if (a === "--cs-font") opts.csFont = args[++i];
    else if (a === "--lang-bidi") opts.langBidi = args[++i];
    else if (a === "--a4") opts.forceA4 = true;
    else if (a === "--persian-digits") opts.persianDigits = true;
    else pos.push(a);
  }
  if (pos.length < 2) {
    console.error("Usage: node scripts/patch_docx_rtl.mjs <input.docx> <output.docx> [--ascii-font Calibri] [--cs-font \"B Nazanin\"] [--lang-bidi fa-IR] [--a4] [--persian-digits]");
    process.exit(2);
  }
  const inBuf = fs.readFileSync(pos[0]);
  const outBuf = patchDocxBuffer(inBuf, opts);
  fs.writeFileSync(pos[1], outBuf);
  console.log(`Patched DOCX written to: ${pos[1]}`);
}
