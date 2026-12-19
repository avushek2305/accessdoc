// Applies an approved FixPlan to a freshly parsed package. Every change keeps the XML
// valid for Word: new elements are inserted at their schema position (see ORDER in xml.ts).
import type { FixPlan } from "./types";
import { type Analysis, isDecorative, runText, tableRows } from "./check";
import { describe, fixContrast, luminance, toHex } from "./color";
import { type Pkg, ensureCore, ensureStyles, writeCoreTitle } from "./package";
import type { StyleSheet } from "./styles";
import {
  DECORATIVE_EXT_URI, NS, ORDER, create, createW, ensureW, findAll, insertOrdered, kid, kids, removeW, removeWAttr,
  setText, setWAttr, wAttr,
} from "./xml";

const BCP47 = /^[a-zA-Z]{2,3}(-[a-zA-Z0-9]{2,8})*$/;
const clean = (s: string) => s.replace(/[\s\u00a0]+/g, " ").trim();
const plural = (n: number, one: string, many = `${one}s`) => `${n} ${n === 1 ? one : many}`;
const skipBoxes = (el: Element) =>
  (el.namespaceURI === NS.w && el.localName === "txbxContent") || (el.namespaceURI === NS.mc && el.localName === "Fallback");

export async function applyPlan(pkg: Pkg, a: Analysis, plan: FixPlan): Promise<string[]> {
  const changes: string[] = [];
  const touch = (path: string | null) => path && pkg.dirty.add(path);

  // Title -> core.xml dc:title
  if (typeof plan.title === "string") {
    const t = clean(plan.title);
    if (t && t !== a.report.title) {
      writeCoreTitle(await ensureCore(pkg), t);
      touch(pkg.corePath);
      changes.push(`Set the document title to "${t}".`);
    }
  }

  // Language -> docDefaults rPrDefault w:lang (and the Normal style, if it sets one)
  if (typeof plan.language === "string") {
    const lang = plan.language.trim();
    if (!BCP47.test(lang)) {
      changes.push(`Language not changed: "${lang}" isn't a valid language code.`);
    } else if (lang.toLowerCase() !== a.report.language.toLowerCase()) {
      setLanguage(await ensureStyles(pkg), a.sheet, lang);
      touch(pkg.stylesPath);
      changes.push(`Set the document language to ${lang}.`);
    }
  }

  // Headings -> heading paragraph styles (created if the document lacks them)
  if (plan.headings) {
    const styleFor = new Map<number, string>();
    const made = [0, 0, 0, 0];
    let demoted = 0;
    for (const [id, raw] of Object.entries(plan.headings)) {
      const ref = a.refs.headings.get(id);
      const level = Number(raw);
      if (!ref || !Number.isInteger(level) || level < 0 || level > 3 || level === ref.currentLevel) continue;
      if (level === 0) {
        makeBodyText(ref.p);
        demoted++;
      } else {
        if (!styleFor.has(level)) styleFor.set(level, await ensureHeadingStyle(pkg, a.sheet, level));
        setHeading(ref.p, styleFor.get(level)!);
        made[level]++;
      }
      touch(pkg.mainPath);
    }
    for (const lvl of [1, 2, 3]) if (made[lvl]) changes.push(`Made ${plural(made[lvl], "line")} into Heading ${lvl}.`);
    if (demoted) changes.push(`Changed ${plural(demoted, "heading")} back to normal text.`);
  }

  // Table headers -> w:tblHeader on the first row
  if (plan.tableHeaders) {
    let n = 0;
    for (const tbl of a.refs.headerlessTables) {
      const tr = tableRows(tbl)[0];
      if (!tr) continue;
      const trPr = ensureW(tr, "trPr", ORDER.tr);
      const existing = kid(trPr, "w", "tblHeader");
      if (existing) removeWAttr(existing, "val");
      else insertOrdered(trPr, createW(tr.ownerDocument!, "tblHeader"), ORDER.trPr);
      n++;
    }
    if (n) {
      touch(pkg.mainPath);
      changes.push(`Marked the first row of ${plural(n, "table")} as a header row.`);
    }
  }

  // Contrast -> nearest colour of the same hue that passes (before links, which copy run formatting)
  if (plan.contrast && a.refs.contrast.length) {
    const memo = new Map<string, string>();
    const summary = new Map<string, string>();
    for (const hit of a.refs.contrast) {
      const key = `${toHex(hit.fg)}|${toHex(hit.bg)}|${hit.required}`;
      let hex = memo.get(key);
      if (!hex) {
        const fixed = fixContrast(hit.fg, hit.bg, hit.required);
        hex = toHex(fixed);
        memo.set(key, hex);
        const verb = luminance(fixed) < luminance(hit.fg) ? "Darkened" : "Lightened";
        summary.set(key, `${verb} text colour ${describe(hit.fg)} to #${hex} so it's easier to read.`);
      }
      const color = ensureW(ensureW(hit.run, "rPr", ORDER.r), "color", ORDER.rPr);
      setWAttr(color, "val", hex);
      for (const t of ["themeColor", "themeTint", "themeShade"]) removeWAttr(color, t);
    }
    touch(pkg.mainPath);
    changes.push(...new Set(summary.values()));
  }

  // Images -> alt text or decorative flag on wp:docPr
  if (plan.images) {
    let alts = 0;
    let decos = 0;
    for (const [id, v] of Object.entries(plan.images)) {
      const ref = a.refs.images.get(id);
      if (!ref || !v) continue;
      const current = clean(ref.docPr.getAttribute("descr") ?? "");
      if (v.decorative) {
        if (isDecorative(ref.docPr) && !current && !ref.docPr.getAttribute("title")) continue;
        markDecorative(ref.docPr);
        decos++;
      } else {
        const alt = clean(v.alt ?? "");
        if (!alt || (alt === current && !isDecorative(ref.docPr))) continue;
        setAlt(ref.docPr, alt);
        alts++;
      }
      touch(ref.part.path);
    }
    if (alts) changes.push(`Added alt text to ${plural(alts, "picture")}.`);
    if (decos) changes.push(`Marked ${plural(decos, "picture")} as decorative.`);
  }

  // Links -> one run with the new visible text, keeping the first run's formatting
  if (plan.links) {
    let n = 0;
    for (const [id, raw] of Object.entries(plan.links)) {
      const ref = a.refs.links.get(id);
      const text = clean(raw ?? "");
      if (!ref || !text) continue;
      if (ref.textRuns.length) {
        if (clean(ref.textRuns.map(runText).join("")) === text) continue;
        replaceRunText(ref.textRuns, text);
      } else if (ref.container) {
        ref.container.appendChild(textRun(ref.container.ownerDocument!, text, null)); // link had no text at all
      } else continue;
      touch(ref.part.path);
      n++;
    }
    if (n) changes.push(`Rewrote the text of ${plural(n, "link")}.`);
  }

  // Blank paragraphs -> keep one per run
  if (plan.emptyParagraphs) {
    let n = 0;
    for (const extra of a.refs.extraEmpty) {
      for (const p of extra) {
        if (p.parentNode) {
          p.parentNode.removeChild(p);
          n++;
        }
      }
    }
    if (n) {
      touch(pkg.mainPath);
      changes.push(`Removed ${plural(n, "extra blank line")}.`);
    }
  }

  return changes;
}

// ---------- helpers ----------

function setLanguage(styles: Document, sheet: StyleSheet, lang: string): void {
  const root = styles.documentElement;
  const rPr = ensureW(ensureW(ensureW(root, "docDefaults", ORDER.styles), "rPrDefault", ORDER.docDefaults), "rPr", ["rPr"]);
  setWAttr(ensureW(rPr, "lang", ORDER.rPr), "val", lang);
  // A language on the Normal style would override the default; keep them in step.
  for (const s of kids(root, "w", "style")) {
    if (wAttr(s, "styleId") !== sheet.defaultParaId) continue;
    const l = kid(kid(s, "w", "rPr"), "w", "lang");
    if (l && wAttr(l, "val") !== null) setWAttr(l, "val", lang);
  }
}

// Word 2013+ built-in heading definitions (explicit colours instead of theme colours, so
// they look right even in documents without a theme part).
const HEADING_DEF: Record<number, { before: string; sz: string; color: string }> = {
  1: { before: "240", sz: "32", color: "2F5496" },
  2: { before: "40", sz: "26", color: "2F5496" },
  3: { before: "40", sz: "24", color: "1F3763" },
};

async function ensureHeadingStyle(pkg: Pkg, sheet: StyleSheet, level: number): Promise<string> {
  const existing = sheet.findParagraphStyleByName(`heading ${level}`);
  if (existing) return existing.id;
  const styles = await ensureStyles(pkg);
  const root = styles.documentElement;
  const taken = new Set(kids(root, "w", "style").map((s) => wAttr(s, "styleId")));
  // Another run of this function may already have added it.
  for (const s of kids(root, "w", "style")) {
    if ((wAttr(kid(s, "w", "name"), "val") ?? "").toLowerCase() === `heading ${level}`) return wAttr(s, "styleId")!;
  }
  let id = `Heading${level}`;
  for (let k = 2; taken.has(id); k++) id = `Heading${level}x${k}`;
  const d = HEADING_DEF[level];
  const st = createW(styles, "style");
  setWAttr(st, "type", "paragraph");
  setWAttr(st, "styleId", id);
  st.appendChild(createW(styles, "name", `heading ${level}`));
  if (sheet.defaultParaId) {
    st.appendChild(createW(styles, "basedOn", sheet.defaultParaId));
    st.appendChild(createW(styles, "next", sheet.defaultParaId));
  }
  st.appendChild(createW(styles, "uiPriority", "9"));
  if (level > 1) st.appendChild(createW(styles, "unhideWhenUsed"));
  st.appendChild(createW(styles, "qFormat"));
  const pPr = createW(styles, "pPr");
  pPr.appendChild(createW(styles, "keepNext"));
  pPr.appendChild(createW(styles, "keepLines"));
  const spacing = createW(styles, "spacing");
  setWAttr(spacing, "before", d.before);
  setWAttr(spacing, "after", "0");
  pPr.appendChild(spacing);
  pPr.appendChild(createW(styles, "outlineLvl", String(level - 1)));
  st.appendChild(pPr);
  const rPr = createW(styles, "rPr");
  rPr.appendChild(createW(styles, "color", d.color));
  rPr.appendChild(createW(styles, "sz", d.sz));
  rPr.appendChild(createW(styles, "szCs", d.sz));
  st.appendChild(rPr);
  root.appendChild(st);
  pkg.dirty.add(pkg.stylesPath!);
  return id;
}

const FAKE_HEADING_FORMATTING = ["b", "bCs", "sz", "szCs"];

function setHeading(p: Element, styleId: string): void {
  const pPr = ensureW(p, "pPr", ORDER.p);
  setWAttr(ensureW(pPr, "pStyle", ORDER.pPr), "val", styleId);
  removeW(pPr, "outlineLvl"); // a direct outline level would override the style's
  removeW(kid(pPr, "w", "rPr"), ...FAKE_HEADING_FORMATTING);
  for (const r of findAll(p, "w", "r", skipBoxes)) {
    const rPr = kid(r, "w", "rPr");
    if (!rPr) continue;
    removeW(rPr, ...FAKE_HEADING_FORMATTING);
    if (!rPr.firstChild) r.removeChild(rPr);
  }
}

function makeBodyText(p: Element): void {
  const pPr = kid(p, "w", "pPr");
  removeW(pPr, "pStyle", "outlineLvl");
}

function setAlt(docPr: Element, alt: string): void {
  docPr.setAttribute("descr", alt);
  removeDecorativeFlag(docPr);
}

function removeDecorativeFlag(docPr: Element): void {
  const extLst = kid(docPr, "a", "extLst");
  if (!extLst) return;
  for (const ext of kids(extLst, "a", "ext")) {
    if ((ext.getAttribute("uri") ?? "").toUpperCase() === DECORATIVE_EXT_URI || kid(ext, "adec", "decorative")) {
      extLst.removeChild(ext);
    }
  }
  if (!kids(extLst).length) docPr.removeChild(extLst);
}

function markDecorative(docPr: Element): void {
  const doc = docPr.ownerDocument!;
  docPr.removeAttribute("descr");
  docPr.removeAttribute("title");
  let extLst = kid(docPr, "a", "extLst");
  if (!extLst) extLst = docPr.appendChild(create(doc, "a", "extLst")) as Element; // extLst is docPr's last child
  let ext = kids(extLst, "a", "ext").find((e) => (e.getAttribute("uri") ?? "").toUpperCase() === DECORATIVE_EXT_URI);
  if (!ext) {
    ext = create(doc, "a", "ext");
    ext.setAttribute("uri", DECORATIVE_EXT_URI);
    extLst.appendChild(ext);
  }
  let dec = kid(ext, "adec", "decorative");
  if (!dec) dec = ext.appendChild(create(doc, "adec", "decorative")) as Element;
  dec.setAttribute("val", "1");
}

const TEXT_CHILDREN = new Set(["t", "tab", "ptab", "br", "cr", "noBreakHyphen", "softHyphen"]);

function textRun(doc: Document, text: string, rPr: Element | null): Element {
  const run = createW(doc, "r");
  if (rPr) run.appendChild(rPr.cloneNode(true));
  const t = createW(doc, "t");
  if (/^\s|\s$/.test(text)) t.setAttributeNS(NS.xml, "xml:space", "preserve");
  setText(t, text);
  run.appendChild(t);
  return run;
}

function replaceRunText(runs: Element[], text: string): void {
  const first = runs[0];
  first.parentNode!.insertBefore(textRun(first.ownerDocument!, text, kid(first, "w", "rPr")), first);
  for (const r of runs) {
    const content = kids(r).filter((c) => !(c.namespaceURI === NS.w && (c.localName === "rPr" || c.localName === "lastRenderedPageBreak")));
    const onlyText = content.every((c) => c.namespaceURI === NS.w && TEXT_CHILDREN.has(c.localName!));
    if (onlyText) r.parentNode?.removeChild(r);
    else for (const c of content) if (c.namespaceURI === NS.w && TEXT_CHILDREN.has(c.localName!)) r.removeChild(c);
  }
}
