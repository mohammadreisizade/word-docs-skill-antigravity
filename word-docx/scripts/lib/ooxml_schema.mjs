/**
 * ECMA-376 / ISO 29500 WordprocessingML strict child sequence definitions
 * and ordered-insertion / sorting helpers.
 */
import { localName } from "./xml.mjs";

export const PPR_ORDER = [
  "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
  "numPr", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
  "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
  "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
  "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
  "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
];

export const RPR_ORDER = [
  "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
  "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
  "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
  "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
  "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange",
];

export const TBLPR_ORDER = [
  "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
  "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
  "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
  "tblPrChange",
];

export const TRPR_ORDER = [
  "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
  "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
  "ins", "del", "trPrChange",
];

export const TCPR_ORDER = [
  "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
  "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
  "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
];

export const SECTPR_ORDER = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type",
  "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols",
  "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi",
  "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
];

export const SETTINGS_ORDER = [
  "writeProtection", "view", "zoom", "removePersonalInformation",
  "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape",
  "printPostScriptOverText", "printFractionalCharacterWidth", "printFormsData",
  "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData",
  "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader",
  "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors",
  "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign",
  "attachedTemplate", "linkStyles", "stylePaneFormatFilter",
  "stylePaneSortMethod", "documentType", "mailMerge", "revisionView",
  "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting",
  "documentProtection", "autoFormatOverride", "styleLockTheme",
  "styleLockQFSet", "defaultTabStop", "autoHyphenation",
  "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps",
  "showEnvelope", "summaryLength", "clickAndTypeStyle", "defaultTableStyle",
  "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting",
  "bookFoldPrintingSheets", "drawingGridHorizontalSpacing",
  "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery",
  "displayVerticalDrawingGridEvery", "doNotUseMarginsForDrawingGridOrigin",
  "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin",
  "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl",
  "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter",
  "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema",
  "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText",
  "doNotUnderlineInvalidXml", "removePersonalInfoOnSave", "updateFields",
  "hdrShapeDefaults", "footnotePr", "endnotePr", "compat",
  "docVars", "rsids", "mathPr", "uiCompat97To2003", "attachedSchema",
  "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
  "doNotAutoCompressPictures", "forceUpgrade", "captions",
  "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults",
  "doNotEmbedSmartTags", "decimalSymbol", "listSeparator",
];

export const TBLBORDERS_ORDER = [
  "top", "left", "start", "bottom", "right", "end", "insideH", "insideV",
];

export const TBLCELLMAR_ORDER = [
  "top", "left", "start", "bottom", "right", "end",
];

export const CONTAINER_ORDER_MAP = {
  pPr: PPR_ORDER,
  rPr: RPR_ORDER,
  tblPr: TBLPR_ORDER,
  trPr: TRPR_ORDER,
  tcPr: TCPR_ORDER,
  tblBorders: TBLBORDERS_ORDER,
  tcBorders: TBLBORDERS_ORDER,
  tblCellMar: TBLCELLMAR_ORDER,
  tcMar: TBLCELLMAR_ORDER,
  sectPr: SECTPR_ORDER,
  settings: SETTINGS_ORDER,
};

/**
 * Checks if element children match the given XSD order array.
 * Returns list of violations: { prev, curr, container }.
 */
export function checkElementOrder(containerNode, orderList) {
  const issues = [];
  let maxIdx = -1;
  let prevName = null;
  for (const ch of containerNode.children || []) {
    if (ch.type !== "element") continue;
    const name = localName(ch.name);
    const idx = orderList.indexOf(name);
    if (idx === -1) continue; // ignore extension/custom elements outside base list
    if (idx < maxIdx) {
      issues.push({
        container: containerNode.name,
        prev: prevName,
        curr: name,
      });
    } else {
      maxIdx = idx;
      prevName = name;
    }
  }
  return issues;
}

/**
 * Sorts known schema child elements in-place according to orderList.
 */
export function sortContainerChildren(containerNode, orderList) {
  const elems = [];
  const other = [];
  for (const ch of containerNode.children || []) {
    if (ch.type === "element") elems.push(ch);
    else if (ch.type === "comment") other.push(ch);
  }
  elems.sort((a, b) => {
    const ia = orderList.indexOf(localName(a.name));
    const ib = orderList.indexOf(localName(b.name));
    const ra = ia === -1 ? 9999 : ia;
    const rb = ib === -1 ? 9999 : ib;
    return ra - rb;
  });
  containerNode.children = [...elems, ...other];
}

export function upsertOrderedChild(containerNode, orderList, newEl) {
  const targetLocal = localName(newEl.name);
  containerNode.children = (containerNode.children || []).filter(
    (ch) => !(ch.type === "element" && localName(ch.name) === targetLocal)
  );
  containerNode.children.push(newEl);
  sortContainerChildren(containerNode, orderList);
  return newEl;
}
