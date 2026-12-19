// The accessibility checker: walks the parsed package and produces a DocReport plus
// references to the XML nodes behind each item, which applyFixes uses.
import type { DocReport, HeadingCandidate, ImageItem, Issue, LinkItem, RuleId, Severity } from "./types";
import { type ContentPart, type Pkg, getXml, readBase64 } from "./package";
import { StyleSheet } from "./styles";
import { type RGB, BLACK_RGB, HIGHLIGHT, WHITE, contrastRatio, describe, mix, parseHex } from "./color";
import {
  DECORATIVE_EXT_URI, NS, ancestor, attr, findAll, is, isEl, isOn, kid, kids, nextEl, prevEl, walk, wAttr, wPath,
} from "./xml";

// ---------- public analysis shape ----------

export interface Para {
  el: Element;
  index: number;          // 1-based position among all body paragraphs (tables included)
  text: string;           // visible text
  inTable: boolean;
  tc: Element | null;
  styleId: string | null;
  level: number;          // heading level 1..9, 0 = not a heading
  isTitle: boolean;
  hasNum: boolean;
  runs: Element[];        // runs that hold visible text
}

export interface LinkRef {
  part: ContentPart;
  textRuns: Element[];        // runs holding the link's visible text
  container: Element | null;  // w:hyperlink / w:fldSimple, used when the link has no text runs
}

export interface ContrastHit {
  run: Element;
  fg: RGB;
  bg: RGB;
  required: number;
}

export interface Refs {
  images: Map<string, { docPr: Element; part: ContentPart }>;
  links: Map<string, LinkRef>;
  headings: Map<string, { p: Element; currentLevel: number }>;
  headerlessTables: Element[];
  contrast: ContrastHit[];
  extraEmpty: Element[][]; // per run of blank paragraphs: the ones after the first
}

export interface Analysis {
  report: DocReport;
  refs: Refs;
  sheet: StyleSheet;
}

// ---------- rule metadata ----------

const WCAG: Record<RuleId, string> = {
  "doc-title": "2.4.2 Page Titled (A)",
  "doc-language": "3.1.1 Language of Page (A)",
  "image-alt": "1.1.1 Non-text Content (A)",
  "no-headings": "1.3.1 Info and Relationships (A); 2.4.6 Headings and Labels (AA)",
  "fake-heading": "1.3.1 Info and Relationships (A)",
  "heading-skip": "1.3.1 Info and Relationships (A)",
  "table-header": "1.3.1 Info and Relationships (A)",
  "table-merged": "1.3.1 Info and Relationships (A)",
  "link-text": "2.4.4 Link Purpose (In Context) (A)",
  "contrast": "1.4.3 Contrast (Minimum) (AA)",
  "empty-paragraphs": "Best practice (related: 1.3.1 Info and Relationships)",
  "manual-list": "1.3.1 Info and Relationships (A)",
  "small-text": "Best practice (related: 1.4.4 Resize Text)",
  "floating-object": "1.3.2 Meaningful Sequence (A)",
};

const RULE_ORDER: RuleId[] = [
  "doc-title", "doc-language", "image-alt", "table-header", "contrast", "no-headings", "fake-heading",
  "heading-skip", "link-text", "table-merged", "manual-list", "floating-object", "empty-paragraphs", "small-text",
];
const SEVERITY_ORDER: Severity[] = ["error", "warning", "tip"];

/*
 * Score (0..100), designed to be stable and easy to explain:
 *   start at 100;
 *   each error costs 10 points, at most 30 per rule (e.g. 5 pictures without alt text = -30);
 *   each warning costs 3 points, at most 12 per rule;
 *   tips cost nothing; the score never goes below 0.
 * So a document with no errors or warnings scores 100, and one rule can't sink the
 * score on its own. Contrast problems count once per colour combination, not per run.
 */
const PENALTY: Record<Severity, { each: number; cap: number }> = {
  error: { each: 10, cap: 30 },
  warning: { each: 3, cap: 12 },
  tip: { each: 0, cap: 0 },
};

export function scoreIssues(issues: Issue[]): number {
  const perRule = new Map<RuleId, number>();
  for (const i of issues) {
    const p = PENALTY[i.severity];
    perRule.set(i.rule, Math.min(p.cap, (perRule.get(i.rule) ?? 0) + p.each));
  }
  let score = 100;
  for (const v of perRule.values()) score -= v;
  return Math.max(0, score);
}

// ---------- text helpers ----------

const skipHidden = (el: Element): boolean =>
  (el.namespaceURI === NS.w && (el.localName === "txbxContent" || el.localName === "del" || el.localName === "moveFrom")) ||
  (el.namespaceURI === NS.mc && el.localName === "Fallback");

const skipBoxes = (el: Element): boolean =>
  (el.namespaceURI === NS.w && el.localName === "txbxContent") || (el.namespaceURI === NS.mc && el.localName === "Fallback");

const skipFallback = (el: Element): boolean => el.namespaceURI === NS.mc && el.localName === "Fallback";

export function runText(r: Element): string {
  let s = "";
  for (const c of kids(r, "w")) {
    switch (c.localName) {
      case "t": s += c.textContent ?? ""; break;
      case "tab": case "ptab": s += "\t"; break;
      case "br": case "cr": s += "\n"; break;
      case "noBreakHyphen": s += "-"; break;
    }
  }
  return s;
}

/** Runs inside `container` that show text (skips text boxes, deleted text, fallbacks). */
export function textRunsIn(container: Element): Element[] {
  return findAll(container, "w", "r", skipHidden).filter((r) => runText(r).length > 0);
}

function clean(s: string): string {
  return s.replace(/[\s\u00a0]+/g, " ").trim();
}

function snippet(s: string, max = 60): string {
  const t = clean(s);
  return t.length > max ? `${t.slice(0, max - 1).trimEnd()}…` : t;
}

function wordCount(s: string): number {
  return clean(s).split(" ").filter((w) => /[\p{L}\p{N}]/u.test(w)).length;
}

const plural = (n: number, one: string, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;

// ---------- links ----------

const WEAK_LINK_TEXT = new Set([
  "click here", "here", "link", "read more", "more", "this", "click", "click this link", "this link",
  "click on this link", "go", "go here", "more info", "more information", "learn more", "details",
  "website", "web site", "page", "this page", "url", "download", "info", "see here", "press here",
  "tap here", "find out more", "click here for more information", "link here", "this website",
]);

export function normLinkText(text: string): string {
  return clean(text)
    .toLowerCase()
    .replace(/^[\s"'“”‘’([{<]+/, "")
    .replace(/[\s"'“”‘’)\]}>.,:;!?…]+$/, "");
}

export function looksLikeUrl(text: string): boolean {
  const t = clean(text);
  if (!t || /\s/.test(t)) return false;
  return /^(https?:\/\/|ftp:\/\/|www\.)\S+$/i.test(t) || /^(?:[a-z0-9-]+\.)+[a-z]{2,}(?:[/?#]\S*)?$/i.test(t);
}

export function isWeakLinkText(text: string): boolean {
  const n = normLinkText(text);
  return n === "" || WEAK_LINK_TEXT.has(n) || looksLikeUrl(text);
}

const DOC_TYPES: Record<string, string> = {
  pdf: "PDF", doc: "Word document", docx: "Word document", ppt: "PowerPoint", pptx: "PowerPoint",
  xls: "Excel spreadsheet", xlsx: "Excel spreadsheet", odt: "document", rtf: "document", csv: "spreadsheet",
  mp4: "video", mp3: "audio", zip: "zip file",
};
const STOP_SEGMENTS = new Set([
  "index", "default", "home", "main", "edit", "view", "viewform", "pub", "pages", "page", "file", "files",
  "open", "preview", "share", "sharing", "embed", "content", "site", "sites", "www", "html", "web", "en",
  "en us", "en gb", "uk", "us", "public", "docs", "download", "downloads",
]);

function decodeSafe(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

function capitalize(s: string): string {
  return s ? s[0].toUpperCase() + s.slice(1) : s;
}

/** A readable link name from a URL, e.g. "School attendance (gov.uk)". */
export function nameFromUrl(url: string): string {
  let u: URL;
  try {
    u = new URL(/^[a-z][a-z0-9+.-]*:/i.test(url) ? url : `http://${url}`);
  } catch {
    return "";
  }
  if (u.protocol === "mailto:") return `Email ${decodeSafe(u.pathname)}`;
  if (!/^(https?|ftp):$/.test(u.protocol)) return "";
  const host = u.hostname.replace(/^www\d*\./i, "").toLowerCase();
  const path = u.pathname;
  if (/(^|\.)youtube\.com$/.test(host) || host === "youtu.be") return "YouTube video";
  if (host === "docs.google.com") {
    if (path.startsWith("/document")) return "Google Doc";
    if (path.startsWith("/spreadsheets")) return "Google Sheet";
    if (path.startsWith("/presentation")) return "Google Slides presentation";
    if (path.startsWith("/forms")) return "Google Form";
  }
  if (host === "forms.gle") return "Google Form";
  if (host === "drive.google.com") return "Google Drive file";
  const segs = path.split("/").map(decodeSafe).filter(Boolean);
  for (let i = segs.length - 1; i >= 0; i--) {
    let seg = segs[i];
    let ext = "";
    const m = /^(.*)\.([a-z0-9]{2,5})$/i.exec(seg);
    if (m) {
      seg = m[1];
      ext = m[2].toLowerCase();
    }
    const label = clean(seg.replace(/[-_+.]+/g, " "));
    const lower = label.toLowerCase();
    const idLike =
      /^[0-9a-f-]{8,}$/i.test(label) || (/\d/.test(label) && /[a-z]/i.test(label) && !label.includes(" ") && label.length >= 10);
    if (label.length < 3 || !/\p{L}/u.test(label) || STOP_SEGMENTS.has(lower) || idLike || label.length > 60) continue;
    const kind = DOC_TYPES[ext];
    return `${capitalize(label)} (${kind ? `${kind}, ` : ""}${host})`;
  }
  return host ? `${host} website` : "";
}

const LEAD_FILLER = /^(?:please|kindly|simply|you can|you may|to|for|and|or|then|also)\b[\s,]*/i;
const TRAIL_FILLER =
  /[\s,]*\b(?:click|tap|press|see|visit|go|go to|is available|are available|can be found|available|found|please|or|and|at|on|via|by clicking|by visiting|by going to|by|from)$/i;

/** For "click here" style links: the sentence around the link, minus the filler. */
export function nameFromSentence(paraText: string, linkText: string): string {
  const text = clean(paraText);
  const lt = clean(linkText);
  if (!lt) return "";
  const pos = text.toLowerCase().indexOf(lt.toLowerCase());
  if (pos < 0) return "";
  let start = 0;
  for (let i = pos - 1; i > 0; i--) {
    if (/[.!?]/.test(text[i]) && /\s/.test(text[i + 1] ?? "")) {
      start = i + 1;
      break;
    }
  }
  let end = text.length;
  for (let i = pos + lt.length; i < text.length; i++) {
    if (/[.!?]/.test(text[i]) && (i + 1 === text.length || /\s/.test(text[i + 1]))) {
      end = i;
      break;
    }
  }
  let s = clean(`${text.slice(start, pos)} ${text.slice(pos + lt.length, end)}`);
  for (let guard = 0; guard < 6; guard++) {
    const before = s;
    s = s.replace(/^[\s,;:–—-]+|[\s,;:–—-]+$/g, "").replace(LEAD_FILLER, "").replace(TRAIL_FILLER, "");
    if (s === before) break;
  }
  const words = s.split(" ").filter(Boolean);
  if (words.length > 12) s = words.slice(0, 12).join(" ");
  return capitalize(s.slice(0, 100).trim());
}

function parseHyperlinkInstr(instr: string): string | null {
  const m = /^\s*HYPERLINK\b(.*)$/i.exec(instr);
  if (!m) return null;
  const rest = m[1];
  const anchor = /\\l\s+"([^"]*)"/i.exec(rest)?.[1] ?? null;
  const withoutSwitches = rest.replace(/\\[a-z]\s+"[^"]*"/gi, "").replace(/\\[a-z]\b/gi, "");
  const url = /"([^"]*)"/.exec(withoutSwitches)?.[1] ?? /(\S+)/.exec(withoutSwitches)?.[1] ?? "";
  if (url) return anchor ? `${url}#${anchor}` : url;
  return anchor ? `#${anchor}` : "";
}

/** HYPERLINK fields built from fldChar/instrText runs, kept to one paragraph. */
function complexHyperlinks(p: Element): { url: string; runs: Element[] }[] {
  const out: { url: string; runs: Element[] }[] = [];
  let depth = 0;
  let instr = "";
  let inResult = false;
  let result: Element[] = [];
  for (const r of findAll(p, "w", "r", skipHidden)) {
    for (const c of kids(r, "w")) {
      if (c.localName === "fldChar") {
        const t = wAttr(c, "fldCharType");
        if (t === "begin") {
          depth++;
          if (depth === 1) {
            instr = "";
            inResult = false;
            result = [];
          }
        } else if (t === "separate" && depth === 1) {
          inResult = true;
        } else if (t === "end" && depth > 0) {
          if (depth === 1) {
            const url = parseHyperlinkInstr(instr);
            if (url !== null && result.length) out.push({ url, runs: result });
          }
          depth--;
        }
      } else if (c.localName === "instrText" && depth === 1 && !inResult) {
        instr += c.textContent ?? "";
      } else if (depth >= 1 && inResult && (c.localName === "t" || c.localName === "tab")) {
        if (!result.includes(r)) result.push(r);
      }
    }
  }
  return out;
}

// ---------- images ----------

const PICTURE_URI = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const CHART_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DIAGRAM_URI = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const GROUP_URI = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";

type DrawingKind = "picture" | "chart" | "diagram" | "shape";

function drawingKind(container: Element): DrawingKind {
  const gd = kid(kid(container, "a", "graphic"), "a", "graphicData");
  const uri = gd?.getAttribute("uri") ?? "";
  if (uri === PICTURE_URI) return "picture";
  if (uri === CHART_URI) return "chart";
  if (uri === DIAGRAM_URI) return "diagram";
  if (uri === GROUP_URI && gd && findAll(gd, "pic", "pic").length > 0) return "picture";
  return "shape";
}

export function isDecorative(docPr: Element): boolean {
  const extLst = kid(docPr, "a", "extLst");
  if (!extLst) return false;
  for (const ext of kids(extLst, "a", "ext")) {
    const dec = kid(ext, "adec", "decorative");
    if (dec || (ext.getAttribute("uri") || "").toUpperCase() === DECORATIVE_EXT_URI) {
      const v = (dec?.getAttribute("val") ?? "").toLowerCase();
      if (v === "1" || v === "true") return true;
    }
  }
  return false;
}

const FILE_NAME_ALT = /^[\w\s()-]+\.(png|jpe?g|gif|bmp|tiff?|emf|wmf|svg|webp|heic)$/i;
const IMAGE_MIME: Record<string, string> = {
  png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp",
  webp: "image/webp", svg: "image/svg+xml",
};
const isBrowser = (): boolean => typeof window !== "undefined" && typeof document !== "undefined";

// ---------- the analysis ----------

export async function analyze(pkg: Pkg, fileName: string): Promise<Analysis> {
  const sheet = new StyleSheet(getXml(pkg, pkg.stylesPath), getXml(pkg, pkg.numberingPath));
  const body = kid(pkg.main.documentElement, "w", "body")!;
  const raw: Omit<Issue, "id" | "wcag">[] = [];
  const pos: number[] = [];
  const add = (issue: Omit<Issue, "id" | "wcag">, at = 0) => {
    raw.push(issue);
    pos.push(at);
  };
  const refs: Refs = {
    images: new Map(),
    links: new Map(),
    headings: new Map(),
    headerlessTables: [],
    contrast: [],
    extraEmpty: [],
  };

  // ----- paragraphs of the body (text boxes are reported separately) -----
  const paras: Para[] = [];
  const paraOf = new Map<Element, Para>();
  walk(body, (el) => {
    if (skipBoxes(el)) return "skip";
    if (is(el, "w", "p")) {
      const styleId = sheet.paraStyleId(el);
      const runs = textRunsIn(el);
      const tc = ancestor(el, "w", "tc");
      const p: Para = {
        el,
        index: paras.length + 1,
        text: runs.map(runText).join(""),
        inTable: !!tc,
        tc,
        styleId,
        level: sheet.paraHeadingLevel(el),
        isTitle: sheet.isTitleStyle(styleId),
        hasNum: sheet.paraHasNumbering(el),
        runs,
      };
      paras.push(p);
      paraOf.set(el, p);
      return "skip";
    }
  });
  const paraFor = (node: Node): Para | null => {
    for (let n: Node | null = node; n; n = n.parentNode) {
      const p = isEl(n) ? paraOf.get(n) : undefined;
      if (p) return p;
    }
    return null;
  };
  const nonEmpty = paras.filter((p) => clean(p.text) !== "");
  const prevText = (p: Para): Para | null => {
    for (let i = p.index - 2; i >= 0; i--) if (clean(paras[i].text)) return paras[i];
    return null;
  };
  const nextText = (p: Para): Para | null => {
    for (let i = p.index; i < paras.length; i++) if (clean(paras[i].text)) return paras[i];
    return null;
  };
  const whereP = (p: Para | null, label = "Paragraph"): string | undefined => {
    if (!p) return undefined;
    const t = snippet(p.text);
    if (t) return `${label} ${p.index}: "${t}"`;
    const before = prevText(p);
    return before ? `${label} ${p.index} (after "${snippet(before.text, 40)}")` : `${label} ${p.index}`;
  };
  const wherePart = (part: ContentPart, node: Node, label = ""): string | undefined => {
    if (part.kind === "body") {
      const p = paraFor(node);
      if (!p) return label || undefined;
      const t = snippet(p.text);
      if (!label) return whereP(p);
      return t ? `Paragraph ${p.index}: ${label} in "${t}"` : `Paragraph ${p.index}: ${label}`;
    }
    const where = part.kind === "header" ? "Header" : "Footer";
    return label ? `${where}: ${label}` : where;
  };

  // ----- formatting signature for heading detection -----
  const fmtCache = new Map<Element, { allBold: boolean; minSize: number; maxSize: number; sig: string } | null>();
  const fmt = (p: Para) => {
    if (fmtCache.has(p.el)) return fmtCache.get(p.el)!;
    const runs = p.runs.filter((r) => clean(runText(r)) !== "");
    let res: { allBold: boolean; minSize: number; maxSize: number; sig: string } | null = null;
    if (runs.length) {
      const sizes = runs.map((r) => sheet.runSize(r, p.styleId));
      const allBold = runs.every((r) => sheet.runBold(r, p.styleId));
      const minSize = Math.min(...sizes);
      const maxSize = Math.max(...sizes);
      res = { allBold, minSize, maxSize, sig: `${allBold}|${maxSize}` };
    }
    fmtCache.set(p.el, res);
    return res;
  };
  const SKIP_STYLE = /caption|^toc|subtitle|^header$|^footer$|footnote|endnote|table of figures|^index/;
  const looksLikeHeading = (p: Para): boolean => {
    const t = clean(p.text);
    if (!t || !/\p{L}/u.test(t) || t.length > 120 || wordCount(t) >= 12 || /\.$/.test(t)) return false;
    const f = fmt(p);
    return !!f && (f.allBold || f.minSize >= 14);
  };
  /** Next/previous block sibling with content (skips blank paragraphs and markers). */
  const siblingBlock = (el: Element, dir: "next" | "prev"): Element | null => {
    for (let n = dir === "next" ? nextEl(el) : prevEl(el); n; n = dir === "next" ? nextEl(n) : prevEl(n)) {
      if (is(n, "w", "p")) {
        const p = paraOf.get(n);
        if (p && clean(p.text) === "" && findAll(n, "w", "drawing").length === 0) continue;
        return n;
      }
      if (is(n, "w", "tbl") || is(n, "w", "sdt")) return n;
      if (is(n, "w", "sectPr")) return null;
    }
    return null;
  };

  const isFakeHeading = (p: Para): boolean => {
    if (p.inTable || p.level > 0 || p.isTitle || p.hasNum) return false;
    if (sheet.styleNames(p.styleId).some((n) => SKIP_STYLE.test(n))) return false;
    if (!looksLikeHeading(p)) return false;
    const me = fmt(p)!;
    const next = siblingBlock(p.el, "next");
    if (!next) return false;
    if (is(next, "w", "p")) {
      const np = paraOf.get(next);
      if (np && !(np.level > 0 || np.isTitle) && looksLikeHeading(np)) {
        const nf = fmt(np)!;
        if (!(nf.maxSize < me.maxSize)) return false; // a block of same-looking lines, not a heading
      }
    }
    const prev = siblingBlock(p.el, "prev");
    if (prev && is(prev, "w", "p")) {
      const pp = paraOf.get(prev);
      if (pp && pp.level === 0 && !pp.isTitle && looksLikeHeading(pp) && fmt(pp)!.sig === me.sig) return false;
    }
    return true;
  };

  // ----- document title & language -----
  const core = getXml(pkg, pkg.corePath);
  const title = clean(kid(core?.documentElement, "dc", "title")?.textContent ?? "");
  if (!title) {
    add({
      rule: "doc-title",
      severity: "error",
      title: "Document has no title",
      detail:
        "The file has no title in its properties, so screen readers and browsers show the file name instead. Add a short title that says what the document is.",
      fix: "input",
    });
  }
  const language = sheet.defaultLanguage();
  if (!language) {
    add({
      rule: "doc-language",
      severity: "error",
      title: "Document language is not set",
      detail:
        "Screen readers need to know the language to pronounce words correctly. Set the document's language (for example English (US)).",
      fix: "input",
    });
  }

  // ----- images (body, headers, footers) and floating objects (body) -----
  const images: ImageItem[] = [];
  const thumbJobs: Promise<void>[] = [];
  const contextFor = (part: ContentPart, node: Node): string => {
    if (part.kind !== "body") {
      const t = findAll(part.doc.documentElement, "w", "p", skipBoxes).map((p) => clean(textRunsIn(p).map(runText).join("")));
      return snippet(t.find(Boolean) ?? "", 200);
    }
    const p = paraFor(node);
    if (!p) return "";
    if (clean(p.text)) return snippet(p.text, 200);
    const next = nextText(p);
    const prev = prevText(p);
    const isCaption = (q: Para | null) =>
      !!q && (/^(figure|fig\.|image|photo|picture|diagram|chart|graph|map|source)\b/i.test(clean(q.text)) ||
        sheet.styleNames(q.styleId).includes("caption"));
    const pick = isCaption(next) ? next : prev ?? next;
    return pick ? snippet(pick.text, 200) : "";
  };

  for (const part of pkg.parts) {
    walk(part.doc.documentElement, (el) => {
      if (skipFallback(el)) return "skip";
      if (is(el, "w", "drawing")) {
        const container = kid(el, "wp", "inline") ?? kid(el, "wp", "anchor");
        if (!container) return;
        const anchored = container.localName === "anchor";
        const kind = drawingKind(container);
        const docPr = kid(container, "wp", "docPr");
        const hasTextBox = findAll(container, "w", "txbxContent").length > 0;
        if (anchored && part.kind === "body") {
          const what = hasTextBox ? "Text box" : kind === "shape" ? "Floating shape" : "Floating picture";
          add(
            {
              rule: "floating-object",
              severity: "warning",
              title: hasTextBox ? "Text box may be read out of order" : `${what} may be read out of order`,
              detail: hasTextBox
                ? "Screen readers often skip text boxes or read them at the wrong moment. Move the text into the main body, or set the box to 'In Line with Text'."
                : "Objects that float over the page can be read out of order. Right-click it, choose Wrap Text > In Line with Text.",
              where: wherePart(
                part,
                el,
                `${hasTextBox ? "text box" : kind === "shape" ? "shape" : "picture"} "${docPr?.getAttribute("name") || "unnamed"}"`,
              ),
              fix: "manual",
            },
            paraFor(el)?.index ?? 0,
          );
        }
        if (kind === "shape" || !docPr) return;
        const id = `img-${images.length + 1}`;
        const alt = clean(docPr.getAttribute("descr") ?? "") || clean(docPr.getAttribute("title") ?? "");
        const decorative = isDecorative(docPr);
        const item: ImageItem = {
          id,
          name: docPr.getAttribute("name") || (kind === "picture" ? "Picture" : kind === "chart" ? "Chart" : "SmartArt"),
          alt,
          decorative,
          context: contextFor(part, el),
        };
        images.push(item);
        refs.images.set(id, { docPr, part });
        if (!decorative && (!alt || FILE_NAME_ALT.test(alt))) {
          const noun = kind === "picture" ? "Picture" : kind === "chart" ? "Chart" : "SmartArt graphic";
          add(
            {
              rule: "image-alt",
              severity: "error",
              title: alt ? `${noun} alt text is just a file name` : `${noun} has no alt text`,
              detail: alt
                ? `The alt text "${snippet(alt, 40)}" is a file name, which tells a blind reader nothing. Describe what the ${noun.toLowerCase()} shows, or mark it as decorative.`
                : `People who can't see the ${noun.toLowerCase()} need a short description of it. Add alt text, or mark it as decorative if it's only for looks.`,
              where: wherePart(part, el, `${noun.toLowerCase()} "${item.name}"`),
              fix: "input",
              refId: id,
            },
            paraFor(el)?.index ?? 0,
          );
        }
        if (isBrowser() && kind === "picture") {
          const embed = findAll(container, "a", "blip")[0]?.getAttributeNS(NS.r, "embed");
          const rel = embed ? part.rels.get(embed) : undefined;
          const ext = rel?.path?.split(".").pop()?.toLowerCase() ?? "";
          if (rel?.path && IMAGE_MIME[ext] && thumbJobs.length < 60) {
            thumbJobs.push(
              readBase64(pkg, rel.path, 2_000_000).then((b64) => {
                if (b64) item.thumbnail = `data:${IMAGE_MIME[ext]};base64,${b64}`;
              }),
            );
          }
        }
        return;
      }
      // Legacy VML text boxes / absolutely positioned shapes in the body.
      if (is(el, "w", "pict") && part.kind === "body") {
        const shapes = kids(el, "v");
        const box = findAll(el, "v", "textbox").length > 0;
        const absolute = shapes.some((s) => /position\s*:\s*absolute/i.test(s.getAttribute("style") ?? ""));
        if (box || absolute) {
          add(
            {
              rule: "floating-object",
              severity: "warning",
              title: box ? "Text box may be read out of order" : "Floating shape may be read out of order",
              detail: box
                ? "Screen readers often skip text boxes or read them at the wrong moment. Move the text into the main body."
                : "Objects that float over the page can be read out of order. Set it to 'In Line with Text' or remove it.",
              where: wherePart(part, el, box ? "text box" : "shape"),
              fix: "manual",
            },
            paraFor(el)?.index ?? 0,
          );
        }
        return "skip";
      }
    });
  }

  // ----- links (body, headers, footers) -----
  const links: LinkItem[] = [];
  const addLink = (part: ContentPart, at: Element, url: string, runs: Element[], hasPicture: boolean, container: Element | null) => {
    const text = clean(runs.map(runText).join(""));
    if (!text && hasPicture) return; // a linked picture: its alt text names the link
    const id = `link-${links.length + 1}`;
    const weak = isWeakLinkText(text);
    let suggestion = text;
    if (weak) {
      const p = part.kind === "body" ? paraFor(at) : null;
      const fromSentence = !looksLikeUrl(text) && p ? nameFromSentence(p.text, text) : "";
      const fromUrl = nameFromUrl(url.startsWith("#") ? text : url) || nameFromUrl(text);
      suggestion = fromSentence && !isWeakLinkText(fromSentence) && wordCount(fromSentence) >= 2 ? fromSentence : fromUrl;
    }
    links.push({ id, text, url, weak, suggestion });
    refs.links.set(id, { part, textRuns: runs, container });
    if (weak) {
      const isUrl = looksLikeUrl(text);
      add(
        {
          rule: "link-text",
          severity: "warning",
          title: isUrl ? "Link shows a web address instead of a name" : text ? `Link text "${snippet(text, 30)}" is unclear` : "Link has no text",
          detail: isUrl
            ? "Screen readers read web addresses out letter by letter. Use a short name that says where the link goes."
            : "Links like \"click here\" don't say where they go, especially when read out on their own. Use words that describe the destination.",
          where: wherePart(part, at, `link "${snippet(text, 40)}"`),
          fix: "input",
          refId: id,
        },
        part.kind === "body" ? paraFor(at)?.index ?? 0 : 1e9,
      );
    }
  };
  for (const part of pkg.parts) {
    walk(part.doc.documentElement, (el) => {
      if (skipFallback(el)) return "skip";
      if (is(el, "w", "hyperlink")) {
        const rid = attr(el, "r", "id");
        const anchor = wAttr(el, "anchor");
        const rel = rid ? part.rels.get(rid) : undefined;
        const url = (rel?.target ?? "") + (anchor ? `#${anchor}` : "");
        addLink(part, el, url, textRunsIn(el), findAll(el, "w", "drawing").length > 0, el);
        return "skip";
      }
      if (is(el, "w", "fldSimple")) {
        const url = parseHyperlinkInstr(wAttr(el, "instr") ?? "");
        if (url !== null) {
          addLink(part, el, url, textRunsIn(el), findAll(el, "w", "drawing").length > 0, el);
          return "skip";
        }
      }
      if (is(el, "w", "p")) {
        for (const f of complexHyperlinks(el)) {
          addLink(part, el, f.url, f.runs, f.runs.some((r) => findAll(r, "w", "drawing").length > 0), null);
        }
      }
    });
  }

  // ----- headings: existing, fake, skips -----
  const headingParas = paras.filter((p) => !p.inTable && (p.level > 0 || p.isTitle) && clean(p.text));
  const headingSet = new Set(headingParas);
  const fakes = new Set(nonEmpty.filter(isFakeHeading));
  type Head = { p: Para; orig: number; size: number; fake: boolean };
  const heads: Head[] = paras
    .filter((p) => headingSet.has(p) || fakes.has(p))
    .map((p) => ({ p, orig: p.isTitle && p.level === 0 ? 1 : p.level, size: fmt(p)?.maxSize ?? 10, fake: fakes.has(p) }));
  // Suggested level for fake headings: match the size of existing headings, else rank sizes.
  const sizesByLevel = new Map<number, number[]>();
  for (const h of heads) if (!h.fake && !h.p.isTitle) sizesByLevel.set(h.orig, [...(sizesByLevel.get(h.orig) ?? []), h.size]);
  const fakeSizes = [...new Set(heads.filter((h) => h.fake).map((h) => Math.round(h.size * 2) / 2))].sort((a, b) => b - a);
  for (const h of heads) {
    if (!h.fake) continue;
    if (sizesByLevel.size) {
      let best = 1;
      let bestDiff = Infinity;
      for (const [lvl, sizes] of [...sizesByLevel.entries()].sort((a, b) => a[0] - b[0])) {
        const avg = sizes.reduce((x, y) => x + y, 0) / sizes.length;
        const d = Math.abs(avg - h.size);
        if (d < bestDiff) {
          bestDiff = d;
          best = lvl;
        }
      }
      h.orig = best;
    } else {
      h.orig = Math.min(3, fakeSizes.indexOf(Math.round(h.size * 2) / 2) + 1);
    }
  }
  // Normalise so levels never skip: each heading is at most one deeper than its parent.
  const stack: { orig: number; level: number }[] = [];
  const suggested = new Map<Para, number>();
  for (const h of heads) {
    while (stack.length && stack[stack.length - 1].orig >= h.orig) stack.pop();
    const level = (stack.length ? stack[stack.length - 1].level : 0) + 1;
    stack.push({ orig: h.orig, level });
    suggested.set(h.p, level);
  }
  const headingCandidates: HeadingCandidate[] = [];
  const candidateOf = new Map<Para, string>();
  for (const h of heads) {
    if (h.p.isTitle && h.p.level === 0) continue;
    const raw = suggested.get(h.p)!;
    if (!h.fake && h.p.level > 3 && raw === h.p.level) continue; // fine as is; plans only go to level 3
    const sug = Math.max(1, Math.min(3, raw));
    const id = `h-${headingCandidates.length + 1}`;
    headingCandidates.push({ id, text: snippet(h.p.text, 120), currentLevel: h.fake ? 0 : h.p.level, suggestedLevel: sug });
    refs.headings.set(id, { p: h.p.el, currentLevel: h.fake ? 0 : h.p.level });
    candidateOf.set(h.p, id);
  }
  for (const p of fakes) {
    const f = fmt(p)!;
    const look = f.allBold && f.minSize >= 14 ? "large bold text" : f.allBold ? "bold text" : "large text";
    add(
      {
        rule: "fake-heading",
        severity: "warning",
        title: "Looks like a heading but isn't marked as one",
        detail: `This line is formatted with ${look} so it looks like a heading, but it's normal text. Screen-reader users can't jump to it. Make it a Heading ${headingCandidates.find((c) => c.id === candidateOf.get(p))?.suggestedLevel ?? 1}.`,
        where: whereP(p),
        fix: "input",
        refId: candidateOf.get(p),
      },
      p.index,
    );
  }
  let prevLevel = 0;
  for (const p of headingParas) {
    const lvl = p.level > 0 ? p.level : 1;
    if (lvl > prevLevel + 1) {
      add(
        {
          rule: "heading-skip",
          severity: "warning",
          title: `Heading level jumps from ${prevLevel === 0 ? "the start" : `Heading ${prevLevel}`} to Heading ${lvl}`,
          detail: `Headings should go in order (Heading 1, then 2, then 3) so the outline makes sense. Change this one to Heading ${Math.min(prevLevel + 1, 3)}.`,
          where: whereP(p),
          fix: "input",
          refId: candidateOf.get(p),
        },
        p.index,
      );
    }
    prevLevel = lvl;
  }
  const words = paras.reduce((n, p) => n + wordCount(p.text), 0);
  if (headingParas.length === 0 && (nonEmpty.length >= 15 || words >= 300)) {
    add({
      rule: "no-headings",
      severity: "warning",
      title: "Long document with no headings",
      detail:
        fakes.size > 0
          ? `Headings let screen-reader users jump between sections. We found ${plural(fakes.size, "line")} that look like headings; confirm them to turn them into real headings.`
          : "Headings let screen-reader users jump between sections. Apply Heading 1, Heading 2 and so on from the Styles gallery to your section titles.",
      fix: fakes.size > 0 ? "input" : "manual",
    });
  }

  // ----- tables -----
  const tables = findAll(body, "w", "tbl", skipBoxes);
  tables.forEach((tbl, ti) => {
    const rows = tableRows(tbl);
    const firstCellPara = findAll(tbl, "w", "p", skipBoxes)[0];
    const fp = firstCellPara ? paraOf.get(firstCellPara) ?? null : null;
    const firstRowText = rows[0]
      ? kids(rows[0], "w", "tc").map((tc) => clean(textRunsIn(tc).map(runText).join(""))).filter(Boolean).join(" | ")
      : "";
    const where = `Table ${ti + 1}${fp ? ` (paragraph ${fp.index})` : ""}${firstRowText ? `: "${snippet(firstRowText, 50)}"` : ""}`;
    if (rows.length >= 2 && !isOn(wPath(rows[0], "trPr", "tblHeader"))) {
      refs.headerlessTables.push(tbl);
      add(
        {
          rule: "table-header",
          severity: "error",
          title: "Table has no header row",
          detail:
            "Screen readers use the header row to tell people which column they're in. Mark the first row as a header row (it also repeats on each page).",
          where,
          fix: "auto",
        },
        fp?.index ?? 0,
      );
    }
    const merged = cellsOf(tbl).some((tc) => {
      const tcPr = kid(tc, "w", "tcPr");
      const span = Number(wAttr(kid(tcPr, "w", "gridSpan"), "val") ?? "1");
      return span > 1 || !!kid(tcPr, "w", "vMerge") || !!kid(tcPr, "w", "hMerge");
    });
    if (merged) {
      add(
        {
          rule: "table-merged",
          severity: "warning",
          title: "Table has merged cells",
          detail:
            "Merged or split cells make it hard for screen readers to tell which header goes with which cell. Keep tables to a simple grid where you can.",
          where,
          fix: "manual",
        },
        fp?.index ?? 0,
      );
    }
  });

  // ----- contrast and small text (body text, tables included) -----
  type Group = { hits: ContrastHit[]; paras: Set<Para>; first: Para; ratio: number };
  const contrastGroups = new Map<string, Group>();
  const smallGroups = new Map<number, { count: number; first: Para; paras: Set<Para> }>();
  const pageBg = parseHex(wAttr(kid(pkg.main.documentElement, "w", "background"), "color"));
  for (const p of paras) {
    for (const r of p.runs) {
      const text = runText(r);
      if (!/[\p{L}\p{N}]/u.test(text)) continue;
      if (isOn(sheet.runProp(r, p.styleId, "vanish"))) continue;
      const size = sheet.runSize(r, p.styleId);
      const bold = sheet.runBold(r, p.styleId);
      const colorEl = sheet.runProp(r, p.styleId, "color");
      const fg = parseHex(wAttr(colorEl, "val"));
      if (fg) {
        const required = size >= 18 || (size >= 14 && bold) ? 3 : 4.5;
        // When the background isn't certain (e.g. shading from a table style), only flag
        // text that fails on every background it could be on, and judge it by the best one.
        let bg = WHITE;
        let ratio = 0;
        for (const c of backgrounds(sheet, r, p, pageBg)) {
          const cr = contrastRatio(fg, c);
          if (cr > ratio) {
            ratio = cr;
            bg = c;
          }
        }
        if (ratio < required) {
          const key = `${describe(fg)}|${describe(bg)}|${required}`;
          const g = contrastGroups.get(key) ?? { hits: [], paras: new Set<Para>(), first: p, ratio };
          g.hits.push({ run: r, fg, bg, required });
          g.paras.add(p);
          contrastGroups.set(key, g);
          refs.contrast.push({ run: r, fg, bg, required });
        }
      }
      const va = wAttr(sheet.runProp(r, p.styleId, "vertAlign"), "val");
      if (size < 9 && va !== "superscript" && va !== "subscript") {
        const g = smallGroups.get(size) ?? { count: 0, first: p, paras: new Set<Para>() };
        g.count++;
        g.paras.add(p);
        smallGroups.set(size, g);
      }
    }
  }
  for (const g of contrastGroups.values()) {
    const { fg, bg, required } = g.hits[0];
    const n = g.paras.size;
    add(
      {
        rule: "contrast",
        severity: "error",
        title: "Text colour is too faint to read easily",
        detail: `Text in ${describe(fg)} on ${describe(bg) === "white" ? "a white" : `a ${describe(bg)}`} background has a contrast of ${(Math.floor(g.ratio * 10) / 10).toFixed(1)}:1; it needs at least ${required}:1 for people with low vision.${n > 1 ? ` Found in ${plural(n, "paragraph")}.` : ""} We can adjust the colour for you.`,
        where: whereP(g.first),
        fix: "auto",
      },
      g.first.index,
    );
  }
  for (const [size, g] of smallGroups) {
    const n = g.paras.size;
    add(
      {
        rule: "small-text",
        severity: "tip",
        title: `Very small text (${size} pt)`,
        detail: `Some text is ${size} pt, which is hard to read for many people. Use at least 9 pt, ideally 11 pt or more for body text.${n > 1 ? ` Found in ${plural(n, "paragraph")}.` : ""}`,
        where: whereP(g.first),
        fix: "manual",
      },
      g.first.index,
    );
  }

  // ----- runs of blank paragraphs (outside tables) -----
  let run: Para[] = [];
  const flush = () => {
    if (run.length >= 2) {
      refs.extraEmpty.push(run.slice(1).map((p) => p.el));
      add(
        {
          rule: "empty-paragraphs",
          severity: "tip",
          title: `${run.length} blank lines used for spacing`,
          detail:
            "Screen readers announce every empty line as \"blank\", which is tiring to listen to. Use paragraph spacing or a page break instead. We can remove the extra blank lines.",
          where: whereP(run[0]),
          fix: "auto",
        },
        run[0].index,
      );
    }
    run = [];
  };
  for (const p of paras) {
    if (p.inTable || !isRemovableEmpty(p)) {
      flush();
      continue;
    }
    if (run.length && nextEl(run[run.length - 1].el) !== p.el) flush();
    run.push(p);
  }
  flush();

  // ----- typed bullets / numbers instead of real lists -----
  let list: Para[] = [];
  const flushList = () => {
    if (list.length >= 2) {
      const marker = clean(list[0].text).split(" ")[0];
      add(
        {
          rule: "manual-list",
          severity: "warning",
          title: "List typed by hand",
          detail: `${plural(list.length, "line")} start with a typed "${snippet(marker, 6)}" instead of using Word's list buttons, so screen readers don't announce a list or how many items it has. Select the lines and click Bullets or Numbering.`,
          where: whereP(list[0]),
          fix: "manual",
        },
        list[0].index,
      );
    }
    list = [];
  };
  for (const p of paras) {
    if (!clean(p.text)) continue; // blank lines don't break a typed list
    const item = !p.hasNum && MANUAL_LIST.test(p.text);
    if (item && (!list.length || list[list.length - 1].el.parentNode === p.el.parentNode)) {
      list.push(p);
    } else {
      flushList();
      if (item) list.push(p);
    }
  }
  flushList();

  await Promise.all(thumbJobs);

  // ----- assemble -----
  const order = raw.map((issue, i) => ({ issue, i }));
  order.sort(
    (a, b) =>
      SEVERITY_ORDER.indexOf(a.issue.severity) - SEVERITY_ORDER.indexOf(b.issue.severity) ||
      RULE_ORDER.indexOf(a.issue.rule) - RULE_ORDER.indexOf(b.issue.rule) ||
      pos[a.i] - pos[b.i] ||
      a.i - b.i,
  );
  const issues: Issue[] = order.map(({ issue }, n) => ({
    id: `issue-${n + 1}`,
    rule: issue.rule,
    severity: issue.severity,
    wcag: WCAG[issue.rule],
    title: issue.title,
    detail: issue.detail,
    ...(issue.where ? { where: issue.where } : {}),
    fix: issue.fix,
    ...(issue.refId ? { refId: issue.refId } : {}),
  }));

  const report: DocReport = {
    fileName,
    title,
    language,
    stats: {
      paragraphs: nonEmpty.length,
      words,
      images: images.length,
      tables: tables.length,
      links: links.length,
      headings: headingParas.length,
    },
    issues,
    images,
    links,
    headingCandidates,
    score: scoreIssues(issues),
    checkedAt: new Date().toISOString(),
  };
  return { report, refs, sheet };
}

// ---------- helpers used above ----------

const MANUAL_LIST =
  /^[\s\u00a0]*(?:[•·▪▫◦‣○●■□◆◇➢➤►▸✓✔\u2043\uf0b7\uf0a7]|[-–—*+>](?=[\s\u00a0])|\(?\d{1,3}[.)](?=[\s\u00a0])|\(?[a-z][.)](?=[\s\u00a0])|\(?(?:ii|iii|iv|vi|vii|viii|ix|xi|xii)[.)](?=[\s\u00a0]))[\s\u00a0]*\S/i;

/** Rows of a table, including rows wrapped in content controls. */
export function tableRows(tbl: Element): Element[] {
  const out: Element[] = [];
  const visit = (el: Element) => {
    for (const c of kids(el)) {
      if (is(c, "w", "tr")) out.push(c);
      else if (is(c, "w", "sdt")) visit(kid(c, "w", "sdtContent") ?? c);
      else if (is(c, "w", "customXml")) visit(c);
    }
  };
  visit(tbl);
  return out;
}

function cellsOf(tbl: Element): Element[] {
  return tableRows(tbl).flatMap((tr) => findAll(tr, "w", "tc", (el) => is(el, "w", "tbl")));
}

function shadingColor(shd: Element | null): RGB | null {
  if (!shd) return null;
  const val = (wAttr(shd, "val") ?? "clear").toLowerCase();
  const fill = parseHex(wAttr(shd, "fill"));
  const color = wAttr(shd, "color");
  const patternColor = parseHex(color) ?? (color === null || color === "auto" ? BLACK_RGB : null);
  if (val === "nil") return null;
  if (val === "clear") return fill;
  if (val === "solid") return patternColor ?? fill;
  const pct = /^pct(\d+)$/.exec(val);
  if (pct) return mix(fill ?? WHITE, patternColor ?? BLACK_RGB, Number(pct[1]) / 100);
  return fill;
}

/** Shading colours a table style can give its cells (whole table and conditional parts). */
function tableStyleShadings(sheet: StyleSheet, tbl: Element | null): RGB[] {
  const id = wAttr(wPath(tbl, "tblPr", "tblStyle"), "val");
  const out: RGB[] = [];
  for (const s of sheet.chain(id)) {
    const el = sheet.styleElement(s.id);
    if (!el) continue;
    for (const shd of findAll(el, "w", "shd")) {
      const c = shadingColor(shd);
      if (c) out.push(c);
    }
  }
  return out;
}

/**
 * What the text may sit on. Certain layers first: highlight > run shading > paragraph
 * shading > direct cell/table shading. Otherwise the page (white, or the page colour)
 * plus any shading the table style could apply.
 */
function backgrounds(sheet: StyleSheet, r: Element, p: Para, pageBg: RGB | null): RGB[] {
  const hl = wAttr(sheet.runProp(r, p.styleId, "highlight"), "val");
  if (hl && HIGHLIGHT[hl]) return [parseHex(HIGHLIGHT[hl])!];
  const runShd = shadingColor(sheet.runProp(r, p.styleId, "shd"));
  if (runShd) return [runShd];
  const paraShd = shadingColor(sheet.paraProp(p.el, p.styleId, "shd"));
  if (paraShd) return [paraShd];
  const base = pageBg ? [pageBg, WHITE] : [WHITE];
  if (!p.tc) return base;
  const cell = shadingColor(wPath(p.tc, "tcPr", "shd"));
  if (cell) return [cell];
  const tbl = ancestor(p.tc, "w", "tbl");
  const direct = shadingColor(wPath(tbl, "tblPr", "shd"));
  if (direct) return [direct];
  return [...base, ...tableStyleShadings(sheet, tbl)];
}

/** A blank paragraph that can be deleted without losing anything. */
function isRemovableEmpty(p: Para): boolean {
  if (clean(p.text) !== "") return false;
  const pPr = kid(p.el, "w", "pPr");
  if (pPr && ["sectPr", "numPr", "pBdr", "shd", "framePr"].some((n) => kid(pPr, "w", n))) return false;
  let ok = true;
  const marks = new Map<string, number>();
  walk(p.el, (el) => {
    if (!ok) return "skip";
    if (el.namespaceURI !== NS.w) {
      ok = false;
      return "skip";
    }
    switch (el.localName) {
      case "pPr":
      case "rPr":
        return "skip";
      case "r":
      case "t":
      case "tab":
      case "proofErr":
      case "lastRenderedPageBreak":
      case "softHyphen":
        return;
      case "bookmarkStart":
      case "bookmarkEnd": {
        const id = wAttr(el, "id") ?? "";
        marks.set(id, (marks.get(id) ?? 0) + (el.localName === "bookmarkStart" ? 1 : -1));
        return;
      }
      default:
        ok = false;
        return "skip";
    }
  });
  return ok && [...marks.values()].every((v) => v === 0);
}
