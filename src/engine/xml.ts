// XML helpers shared by the engine. Works with the browser's DOMParser/XMLSerializer
// and with @xmldom/xmldom (installed as globals in Node tests). Only uses DOM Level 2/3
// APIs that both implement: childNodes, *NS methods, textContent.

export const NS = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  dc: "http://purl.org/dc/elements/1.1/",
  cp: "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  dcterms: "http://purl.org/dc/terms/",
  dcmitype: "http://purl.org/dc/dcmitype/",
  xsi: "http://www.w3.org/2001/XMLSchema-instance",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  adec: "http://schemas.microsoft.com/office/drawing/2017/decorative",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  v: "urn:schemas-microsoft-com:vml",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  xml: "http://www.w3.org/XML/1998/namespace",
} as const;

export type NsKey = keyof typeof NS;

/** Namespace used by "Strict Open XML" documents, which we don't support. */
export const STRICT_W_NS = "http://purl.oclc.org/ooxml/wordprocessingml/main";

/** Extension URI Word uses for the "Mark as decorative" flag on wp:docPr. */
export const DECORATIVE_EXT_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

export function parseXml(text: string, partName: string): Document {
  const src = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  let doc: Document;
  try {
    doc = new DOMParser().parseFromString(src, "application/xml");
  } catch {
    throw new Error(`This Word file is damaged: part "${partName}" is not valid XML.`);
  }
  // Browsers report errors with a <parsererror> element instead of throwing.
  if (!doc || !doc.documentElement || doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error(`This Word file is damaged: part "${partName}" is not valid XML.`);
  }
  return doc;
}

export function serializeXml(doc: Document): string {
  const s = new XMLSerializer().serializeToString(doc);
  // xmldom keeps the declaration, browsers drop it; normalise to one standard declaration.
  return XML_DECL + s.replace(/^\s*<\?xml[^?]*\?>\s*/, "");
}

// ---------- element navigation ----------

export function isEl(n: Node | null | undefined): n is Element {
  return !!n && n.nodeType === 1;
}

export function is(el: Node | null | undefined, ns: NsKey, local: string): el is Element {
  return isEl(el) && el.localName === local && el.namespaceURI === NS[ns];
}

/** Element children, optionally filtered by namespace + local name. */
export function kids(el: Element, ns?: NsKey, local?: string): Element[] {
  const out: Element[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (!isEl(n)) continue;
    if (ns && n.namespaceURI !== NS[ns]) continue;
    if (local && n.localName !== local) continue;
    out.push(n);
  }
  return out;
}

export function kid(el: Element | null | undefined, ns: NsKey, local: string): Element | null {
  if (!el) return null;
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (isEl(n) && n.localName === local && n.namespaceURI === NS[ns]) return n;
  }
  return null;
}

/** Follow a path of w: children, e.g. path(p, "pPr", "rPr"). */
export function wPath(el: Element | null, ...locals: string[]): Element | null {
  let cur = el;
  for (const l of locals) {
    if (!cur) return null;
    cur = kid(cur, "w", l);
  }
  return cur;
}

export function nextEl(el: Element): Element | null {
  for (let n = el.nextSibling; n; n = n.nextSibling) if (isEl(n)) return n;
  return null;
}

export function prevEl(el: Element): Element | null {
  for (let n = el.previousSibling; n; n = n.previousSibling) if (isEl(n)) return n;
  return null;
}

/**
 * Depth-first walk in document order. `visit` returns:
 *  "skip" to not descend into the element, anything else to continue.
 */
export function walk(root: Element, visit: (el: Element) => "skip" | void): void {
  const stack: Element[] = [];
  for (let n = root.lastChild; n; n = n.previousSibling) if (isEl(n)) stack.push(n);
  while (stack.length) {
    const el = stack.pop()!;
    if (visit(el) === "skip") continue;
    for (let n = el.lastChild; n; n = n.previousSibling) if (isEl(n)) stack.push(n);
  }
}

/** All descendants matching ns/local in document order, skipping subtrees where `skip` is true. */
export function findAll(
  root: Element,
  ns: NsKey,
  local: string,
  skip?: (el: Element) => boolean,
): Element[] {
  const out: Element[] = [];
  walk(root, (el) => {
    if (skip && skip(el)) return "skip";
    if (el.localName === local && el.namespaceURI === NS[ns]) out.push(el);
  });
  return out;
}

export function ancestor(el: Node, ns: NsKey, local: string): Element | null {
  for (let n = el.parentNode; n; n = n.parentNode) if (is(n, ns, local)) return n as Element;
  return null;
}

// ---------- attributes ----------

/** Read a w:-qualified attribute (falls back to an unqualified one written by some tools). */
export function wAttr(el: Element | null | undefined, local: string): string | null {
  if (!el) return null;
  if (el.hasAttributeNS(NS.w, local)) return el.getAttributeNS(NS.w, local);
  if (el.hasAttribute(local)) return el.getAttribute(local);
  return null;
}

export function setWAttr(el: Element, local: string, value: string): void {
  if (!el.hasAttributeNS(NS.w, local) && el.hasAttribute(local)) el.removeAttribute(local);
  el.setAttributeNS(NS.w, `w:${local}`, value);
}

export function removeWAttr(el: Element, local: string): void {
  if (el.hasAttributeNS(NS.w, local)) el.removeAttributeNS(NS.w, local);
  if (el.hasAttribute(local)) el.removeAttribute(local);
}

export function attr(el: Element | null | undefined, ns: NsKey | null, local: string): string | null {
  if (!el) return null;
  if (ns === null) return el.hasAttribute(local) ? el.getAttribute(local) : null;
  return el.hasAttributeNS(NS[ns], local) ? el.getAttributeNS(NS[ns], local) : null;
}

/** OOXML on/off value: element present and val not 0/false/off. */
export function isOn(el: Element | null | undefined): boolean {
  if (!el) return false;
  const v = wAttr(el, "val");
  return v === null || !["0", "false", "off", "none"].includes(v.toLowerCase());
}

// ---------- creation and schema-ordered insertion ----------

export function create(doc: Document, ns: NsKey, local: string): Element {
  return doc.createElementNS(NS[ns], `${ns}:${local}`);
}

export function createW(doc: Document, local: string, val?: string): Element {
  const el = create(doc, "w", local);
  if (val !== undefined) setWAttr(el, "val", val);
  return el;
}

// Child order from the ECMA-376 transitional schema. Elements from other namespaces
// (e.g. w14:*) go after the known w: elements; *Change (revision) elements go last.
export const ORDER = {
  rPr: [
    "ins", "del", "moveFrom", "moveTo", // only in paragraph-mark rPr
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
    "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
    "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath",
  ],
  pPr: [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
    "rPr", "sectPr",
  ],
  trPr: [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit",
    "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del",
  ],
  tr: ["tblPrEx", "trPr"], // then cells
  p: ["pPr"],              // then content
  r: ["rPr"],              // then content
  styles: ["docDefaults", "latentStyles", "style"],
  docDefaults: ["rPrDefault", "pPrDefault"],
  style: [
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority",
    "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose",
    "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr",
  ],
} as const;

function orderIndex(el: Element, order: readonly string[]): number {
  if (el.namespaceURI === NS.w) {
    const i = order.indexOf(el.localName!);
    if (i >= 0) return i;
    if (/Change$/.test(el.localName!)) return order.length + 1;
  }
  return order.length; // unknown / other namespace: after known elements
}

/** Insert `child` into `parent` at its schema position. Content after the ordered
 *  prefix (e.g. runs after w:pPr) counts as "later" so prefix elements go first. */
export function insertOrdered(parent: Element, child: Element, order: readonly string[]): Element {
  const idx = orderIndex(child, order);
  for (let n = parent.firstChild; n; n = n.nextSibling) {
    if (!isEl(n)) continue;
    if (orderIndex(n, order) > idx) {
      parent.insertBefore(child, n);
      return child;
    }
  }
  parent.appendChild(child);
  return child;
}

/** Find or create a w: child at its schema position. */
export function ensureW(parent: Element, local: string, order: readonly string[]): Element {
  const found = kid(parent, "w", local);
  if (found) return found;
  return insertOrdered(parent, createW(parent.ownerDocument!, local), order);
}

export function removeW(parent: Element | null, ...locals: string[]): number {
  if (!parent) return 0;
  let n = 0;
  for (const c of kids(parent, "w")) {
    if (locals.includes(c.localName!)) {
      parent.removeChild(c);
      n++;
    }
  }
  return n;
}

export function setText(el: Element, text: string): void {
  while (el.firstChild) el.removeChild(el.firstChild);
  el.appendChild(el.ownerDocument!.createTextNode(text));
}
