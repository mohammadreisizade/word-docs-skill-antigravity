# Python `python-docx` RTL & OOXML Standards Guide

`python-docx` does **not** expose native properties for `w:bidi`, `w:rtl`, `w:cs`, `w:szCs`, `w:bCs`, `w:bidiVisual`, `w:tblHeader`, or `w:sectPr/w:bidi`. Moreover, blindly calling `element.append()` in `lxml` can violate OOXML `<xsd:sequence>` order!

Use the schema-safe helpers below (or post-process with [../scripts/patch_docx_rtl.mjs](../scripts/patch_docx_rtl.mjs) and verify with [../scripts/audit_docx.mjs](../scripts/audit_docx.mjs)).

---

## 1. Schema-Safe Child Insertion Helper

Never just `.append()` into `pPr`, `rPr`, `tblPr`, or `sectPr`! Insert elements at their exact OOXML sequence position (or let `patch_docx_rtl.mjs` reorder after saving):

```python
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
    "numPr", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi",
    "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
    "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"
]

RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike",
    "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
    "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
    "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs",
    "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"
]

def set_ordered_child(parent, tag_local, order_list, attrs=None):
    full_tag = qn(f"w:{tag_local}")
    existing = parent.find(full_tag)
    if existing is not None:
        parent.remove(existing)
    el = OxmlElement(f"w:{tag_local}")
    for k, v in (attrs or {}).items():
        el.set(qn(k) if ":" in k else qn(f"w:{k}"), str(v))
    target_idx = order_list.index(tag_local)
    for idx, child in enumerate(list(parent)):
        local = child.tag.split("}")[-1]
        if local in order_list and order_list.index(local) > target_idx:
            parent.insert(idx, el)
            return el
    parent.append(el)
    return el
```

---

## 2. Configure `docDefaults`, `Normal`, and Headings (Kill Theme Overrides!)

`python-docx`'s default template binds `w:asciiTheme="minorHAnsi"` and `w:cstheme="minorBidi"`. Clear them and set all font slots + `sz`/`szCs` + `lang`:

```python
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH

def configure_rtl_defaults(doc, ascii_font="Calibri", cs_font="B Nazanin", size_pt=11, cs_size_pt=13, lang_bidi="fa-IR"):
    # 1. A4 Page Geometry + RTL Section
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(25)
        section.bottom_margin = Mm(25)
        section.left_margin = Mm(25)
        section.right_margin = Mm(25)
        sectPr = section._sectPr
        # Place w:bidi after titlePg/textDirection per CT_SectPr
        if sectPr.find(qn("w:bidi")) is None:
            sectPr.append(OxmlElement("w:bidi"))

    # 2. docDefaults in styles.xml
    styles_el = doc.styles.element
    docDefaults = styles_el.find(qn("w:docDefaults"))
    if docDefaults is not None:
        rPrDefault = docDefaults.find(qn("w:rPrDefault"))
        if rPrDefault is not None:
            rPr = rPrDefault.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                rPrDefault.append(rPr)
            rFonts = set_ordered_child(rPr, "rFonts", RPR_ORDER, {
                "ascii": ascii_font,
                "hAnsi": ascii_font,
                "cs": cs_font,
                "eastAsia": ascii_font,
            })
            half_pts = str(int(size_pt * 2))
            half_pts_cs = str(int(cs_size_pt * 2))
            set_ordered_child(rPr, "sz", RPR_ORDER, {"val": half_pts})
            set_ordered_child(rPr, "szCs", RPR_ORDER, {"val": half_pts_cs})
            set_ordered_child(rPr, "lang", RPR_ORDER, {"val": "en-US", "bidi": lang_bidi})

    # 3. Normal style
    normal = doc.styles["Normal"]
    normal_pPr = normal.element.get_or_add_pPr()
    set_ordered_child(normal_pPr, "widowControl", PPR_ORDER)
    set_ordered_child(normal_pPr, "bidi", PPR_ORDER)
    set_ordered_child(normal_pPr, "spacing", PPR_ORDER, {"after": "160", "line": "324", "lineRule": "auto"})
    set_ordered_child(normal_pPr, "jc", PPR_ORDER, {"val": "start"})

    normal_rPr = normal.element.get_or_add_rPr()
    set_ordered_child(normal_rPr, "rFonts", RPR_ORDER, {
        "ascii": ascii_font, "hAnsi": ascii_font, "cs": cs_font, "eastAsia": ascii_font
    })
```

---

## 3. Adding Mixed Persian + English Runs Safely

```python
import re

MIXED_TOKEN_RE = re.compile(r"([A-Za-z0-9][A-Za-z0-9._:/+#-]*[A-Za-z0-9+#/]?|`[^`]+`)")

def add_bidi_paragraph(doc, text, style="Normal", bold=False, size_pt=11, cs_size_pt=13,
                       ascii_font="Calibri", cs_font="B Nazanin"):
    p = doc.add_paragraph(style=style)
    pPr = p._p.get_or_add_pPr()
    set_ordered_child(pPr, "bidi", PPR_ORDER)
    set_ordered_child(pPr, "jc", PPR_ORDER, {"val": "start"})

    half_pts = str(int(size_pt * 2))
    half_pts_cs = str(int(cs_size_pt * 2))
    pos = 0
    for m in MIXED_TOKEN_RE.finditer(text):
        if m.start() > pos:
            _add_rtl_run(p, text[pos:m.start()], bold, half_pts, half_pts_cs, ascii_font, cs_font)
        token = m.group(0)
        if token.startswith("`") and token.endswith("`"):
            _add_code_run(p, token[1:-1], half_pts)
        else:
            # Protect trailing weak symbols like ++ or /
            if token[-1] in "+-/%":
                token += "\u200E"
            _add_ltr_run(p, token, bold, half_pts, half_pts_cs, ascii_font, cs_font)
        pos = m.end()
    if pos < len(text):
        _add_rtl_run(p, text[pos:], bold, half_pts, half_pts_cs, ascii_font, cs_font)
    return p

def _add_rtl_run(p, txt, bold, half_pts, half_pts_cs, ascii_font, cs_font):
    r = p.add_run(txt)
    rPr = r._element.get_or_add_rPr()
    set_ordered_child(rPr, "rFonts", RPR_ORDER, {
        "ascii": ascii_font, "hAnsi": ascii_font, "cs": cs_font, "hint": "cs"
    })
    if bold:
        set_ordered_child(rPr, "b", RPR_ORDER)
        set_ordered_child(rPr, "bCs", RPR_ORDER)
    set_ordered_child(rPr, "sz", RPR_ORDER, {"val": half_pts})
    set_ordered_child(rPr, "szCs", RPR_ORDER, {"val": half_pts_cs})
    set_ordered_child(rPr, "rtl", RPR_ORDER)
    set_ordered_child(rPr, "lang", RPR_ORDER, {"bidi": "fa-IR"})

def _add_ltr_run(p, txt, bold, half_pts, half_pts_cs, ascii_font, cs_font):
    r = p.add_run(txt)
    rPr = r._element.get_or_add_rPr()
    set_ordered_child(rPr, "rFonts", RPR_ORDER, {
        "ascii": ascii_font, "hAnsi": ascii_font, "cs": cs_font
    })
    if bold:
        set_ordered_child(rPr, "b", RPR_ORDER)
        set_ordered_child(rPr, "bCs", RPR_ORDER)
    set_ordered_child(rPr, "sz", RPR_ORDER, {"val": half_pts})
    set_ordered_child(rPr, "szCs", RPR_ORDER, {"val": half_pts_cs})
    # NO w:rtl and NO w:cs!
    set_ordered_child(rPr, "lang", RPR_ORDER, {"val": "en-US"})

def _add_code_run(p, txt, half_pts):
    r = p.add_run(txt)
    rPr = r._element.get_or_add_rPr()
    set_ordered_child(rPr, "rFonts", RPR_ORDER, {
        "ascii": "Consolas", "hAnsi": "Consolas", "cs": "Consolas"
    })
    code_sz = str(max(16, int(half_pts) - 2))
    set_ordered_child(rPr, "sz", RPR_ORDER, {"val": code_sz})
    set_ordered_child(rPr, "szCs", RPR_ORDER, {"val": code_sz})
    set_ordered_child(rPr, "lang", RPR_ORDER, {"val": "en-US"})
```

---

## 4. RTL Tables in `python-docx` (see [tables-standards.md](./tables-standards.md))

```python
TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
    "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription"
]
TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"
]

def configure_rtl_table(table, caption=None, description=None):
    tblPr = table._tbl.tblPr
    set_ordered_child(tblPr, "bidiVisual", TBLPR_ORDER)
    set_ordered_child(tblPr, "jc", TBLPR_ORDER, {"val": "center"})
    set_ordered_child(tblPr, "tblLayout", TBLPR_ORDER, {"type": "fixed"})

    tblCellMar = set_ordered_child(tblPr, "tblCellMar", TBLPR_ORDER)
    for side, val in [("top", "100"), ("left", "140"), ("bottom", "100"), ("right", "140")]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), val)
        el.set(qn("w:type"), "dxa")
        tblCellMar.append(el)

    set_ordered_child(tblPr, "tblLook", TBLPR_ORDER, {
        "val": "0420", "firstRow": "1", "lastRow": "0",
        "firstColumn": "0", "lastColumn": "0", "noHBand": "0", "noVBand": "1"
    })
    if caption:
        set_ordered_child(tblPr, "tblCaption", TBLPR_ORDER, {"val": caption})
    if description:
        set_ordered_child(tblPr, "tblDescription", TBLPR_ORDER, {"val": description})

    for row_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        set_ordered_child(trPr, "cantSplit", TRPR_ORDER)
        if row_idx == 0:
            set_ordered_child(trPr, "tblHeader", TRPR_ORDER)
```
