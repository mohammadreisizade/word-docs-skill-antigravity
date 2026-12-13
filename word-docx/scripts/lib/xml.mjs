/**
 * Minimal, strict, zero-dependency XML parser and serializer for OOXML parts.
 * Preserves element order, attributes, namespaces, and whitespace text nodes.
 */
import { escapeXml, stripInvalidXmlChars } from "../bidi_text.mjs";

export function decodeXmlEntities(str) {
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_, ent) => {
    if (ent === "amp") return "&";
    if (ent === "lt") return "<";
    if (ent === "gt") return ">";
    if (ent === "quot") return '"';
    if (ent === "apos") return "'";
    if (ent.startsWith("#x")) return String.fromCodePoint(parseInt(ent.slice(2), 16));
    if (ent.startsWith("#")) return String.fromCodePoint(parseInt(ent.slice(1), 10));
    return `&${ent};`;
  });
}

function parseAttributes(attrStr) {
  const attrs = {};
  const re = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let lastEnd = 0;
  for (const m of attrStr.matchAll(re)) {
    const gap = attrStr.slice(lastEnd, m.index).trim();
    if (gap) throw new Error(`Malformed XML attributes near: "${gap}"`);
    const key = m[1];
    if (Object.prototype.hasOwnProperty.call(attrs, key)) {
      throw new Error(`Duplicate XML attribute: ${key}`);
    }
    attrs[key] = decodeXmlEntities(m[2] ?? m[3] ?? "");
    lastEnd = m.index + m[0].length;
  }
  const trailing = attrStr.slice(lastEnd).trim();
  if (trailing) {
    throw new Error(`Malformed trailing XML attribute token: "${trailing}"`);
  }
  return attrs;
}

/**
 * Parses an XML string into a DOM node tree:
 * { type: "document", prolog: string, children: Node[] }
 * Element node: { type: "element", name: string, attrs: Record<string,string>, children: Node[] }
 * Text node: { type: "text", text: string }
 * Comment node: { type: "comment", text: string }
 */
export function parseXml(xmlStr) {
  const src = String(xmlStr).replace(/^\uFEFF/, "");
  let pos = 0;
  let prolog = "";

  const wsMatch = src.slice(pos).match(/^\s+/);
  if (wsMatch) pos += wsMatch[0].length;

  if (src.startsWith("<?xml", pos)) {
    const endPi = src.indexOf("?>", pos);
    if (endPi === -1) throw new Error("Unclosed <?xml declaration");
    prolog = src.slice(pos, endPi + 2);
    pos = endPi + 2;
  }

  const root = { type: "document", prolog, children: [] };
  const stack = [root];

  while (pos < src.length) {
    const lt = src.indexOf("<", pos);
    if (lt === -1) {
      const rest = src.slice(pos);
      if (rest.trim() && stack.length === 1) {
        throw new Error("Unexpected trailing text outside XML root");
      }
      if (rest) {
        stack[stack.length - 1].children.push({ type: "text", text: decodeXmlEntities(rest) });
      }
      break;
    }

    if (lt > pos) {
      const txt = src.slice(pos, lt);
      if (stack.length > 1) {
        stack[stack.length - 1].children.push({ type: "text", text: decodeXmlEntities(txt) });
      } else if (txt.trim()) {
        throw new Error(`Unexpected text outside root element: ${txt.slice(0, 40)}`);
      }
    }

    if (src.startsWith("<!--", lt)) {
      const endComment = src.indexOf("-->", lt + 4);
      if (endComment === -1) throw new Error("Unclosed XML comment");
      stack[stack.length - 1].children.push({
        type: "comment",
        text: src.slice(lt + 4, endComment),
      });
      pos = endComment + 3;
      continue;
    }

    if (src.startsWith("<![CDATA[", lt)) {
      const endCdata = src.indexOf("]]>", lt + 9);
      if (endCdata === -1) throw new Error("Unclosed CDATA section");
      stack[stack.length - 1].children.push({
        type: "text",
        text: src.slice(lt + 9, endCdata),
      });
      pos = endCdata + 3;
      continue;
    }

    if (src.startsWith("<?", lt)) {
      const endPi = src.indexOf("?>", lt + 2);
      if (endPi === -1) throw new Error("Unclosed processing instruction");
      pos = endPi + 2;
      continue;
    }

    // Find end of tag (respecting quotes)
    let gt = -1;
    let quote = null;
    for (let i = lt + 1; i < src.length; i++) {
      const ch = src[i];
      if (quote) {
        if (ch === quote) quote = null;
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === ">") {
        gt = i;
        break;
      }
    }
    if (gt === -1) throw new Error(`Unclosed tag starting at offset ${lt}`);

    const rawTag = src.slice(lt + 1, gt).trim();
    pos = gt + 1;

    if (rawTag.startsWith("/")) {
      const closeName = rawTag.slice(1).trim();
      const top = stack.pop();
      if (!top || top.type !== "element" || top.name !== closeName) {
        throw new Error(`Mismatched closing tag </${closeName}>; expected </${top?.name ?? "EOF"}>`);
      }
      continue;
    }

    const selfClosing = rawTag.endsWith("/");
    const tagBody = selfClosing ? rawTag.slice(0, -1).trim() : rawTag;
    const spaceIdx = tagBody.search(/\s/);
    const name = spaceIdx === -1 ? tagBody : tagBody.slice(0, spaceIdx);
    const attrStr = spaceIdx === -1 ? "" : tagBody.slice(spaceIdx + 1);
    if (!name) throw new Error("Empty XML tag name");

    const elem = {
      type: "element",
      name,
      attrs: attrStr ? parseAttributes(attrStr) : {},
      children: [],
    };
    stack[stack.length - 1].children.push(elem);
    if (!selfClosing) {
      stack.push(elem);
    }
  }

  if (stack.length !== 1) {
    throw new Error(`Unclosed XML element <${stack[stack.length - 1].name}>`);
  }
  return root;
}

export function serializeXml(node) {
  if (node.type === "document") {
    const header = node.prolog || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    return header + "\n" + node.children.map(serializeXml).join("");
  }
  if (node.type === "text") {
    return escapeXml(stripInvalidXmlChars(node.text));
  }
  if (node.type === "comment") {
    return `<!--${node.text}-->`;
  }
  if (node.type === "element") {
    const attrs = Object.entries(node.attrs || {})
      .map(([k, v]) => ` ${k}="${escapeXml(v)}"`)
      .join("");
    if (!node.children || node.children.length === 0) {
      return `<${node.name}${attrs}/>`;
    }
    return `<${node.name}${attrs}>${node.children.map(serializeXml).join("")}</${node.name}>`;
  }
  return "";
}

export function el(name, attrs = {}, children = []) {
  return { type: "element", name, attrs, children };
}

export function textNode(text) {
  return { type: "text", text };
}

export function localName(name) {
  const idx = name.indexOf(":");
  return idx === -1 ? name : name.slice(idx + 1);
}

export function childElements(node, matchName = null) {
  const out = [];
  for (const ch of node.children || []) {
    if (ch.type !== "element") continue;
    if (!matchName || ch.name === matchName || localName(ch.name) === matchName) {
      out.push(ch);
    }
  }
  return out;
}

export function firstChild(node, matchName) {
  for (const ch of node.children || []) {
    if (ch.type === "element" && (ch.name === matchName || localName(ch.name) === matchName)) {
      return ch;
    }
  }
  return null;
}

export function getTextContent(node) {
  if (!node) return "";
  if (node.type === "text") return node.text;
  if (!node.children) return "";
  return node.children.map(getTextContent).join("");
}

export function walkElements(node, visitor, ancestors = []) {
  if (node.type === "element") {
    visitor(node, ancestors);
    ancestors.push(node);
    for (const ch of node.children || []) {
      walkElements(ch, visitor, ancestors);
    }
    ancestors.pop();
  } else if (node.children) {
    for (const ch of node.children) {
      walkElements(ch, visitor, ancestors);
    }
  }
}
