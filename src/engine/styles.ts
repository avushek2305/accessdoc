// Style resolution: heading levels by style *name* (ids vary by language), and effective
// run/paragraph properties (direct formatting > character style > paragraph style > defaults).
import { isOn, kid, kids, wAttr, wPath } from "./xml";

export interface StyleInfo {
  id: string;
  name: string; // lower-cased w:name, e.g. "heading 1"
  type: string; // paragraph | character | table | numbering
  basedOn: string | null;
  pPr: Element | null;
  rPr: Element | null;
  isDefault: boolean;
}

const MAX_CHAIN = 20;

export class StyleSheet {
  readonly byId = new Map<string, StyleInfo>();
  private readonly elements = new Map<string, Element>();
  readonly defaultParaId: string | null = null;
  readonly defaultRPr: Element | null = null;
  private readonly numIds = new Set<string>();

  constructor(styles: Document | null, numbering: Document | null) {
    if (styles) {
      const root = styles.documentElement;
      this.defaultRPr = wPath(root, "docDefaults", "rPrDefault", "rPr");
      for (const s of kids(root, "w", "style")) {
        const id = wAttr(s, "styleId") || "";
        const info: StyleInfo = {
          id,
          name: (wAttr(kid(s, "w", "name"), "val") || "").trim().toLowerCase(),
          type: wAttr(s, "type") || "paragraph",
          basedOn: wAttr(kid(s, "w", "basedOn"), "val"),
          pPr: kid(s, "w", "pPr"),
          rPr: kid(s, "w", "rPr"),
          isDefault: isOn2(wAttr(s, "default")),
        };
        if (!this.byId.has(id)) {
          this.byId.set(id, info);
          this.elements.set(id, s);
        }
        if (info.isDefault && info.type === "paragraph" && !this.defaultParaId) this.defaultParaId = id;
      }
      if (!this.defaultParaId) {
        for (const s of this.byId.values()) {
          if (s.type === "paragraph" && (s.name === "normal" || s.id === "Normal")) this.defaultParaId = s.id;
        }
      }
    }
    if (numbering) {
      for (const n of kids(numbering.documentElement, "w", "num")) {
        const id = wAttr(n, "numId");
        if (id) this.numIds.add(id);
      }
    }
  }

  /** Style chain starting at `id` (itself first), following basedOn. */
  chain(id: string | null): StyleInfo[] {
    const out: StyleInfo[] = [];
    const seen = new Set<string>();
    let cur = id;
    while (cur && !seen.has(cur) && out.length < MAX_CHAIN) {
      seen.add(cur);
      const s = this.byId.get(cur);
      if (!s) break;
      out.push(s);
      cur = s.basedOn;
    }
    return out;
  }

  paraStyleId(p: Element): string | null {
    const id = wAttr(wPath(p, "pPr", "pStyle"), "val");
    return id && this.byId.has(id) ? id : this.defaultParaId;
  }

  /** 1..9 for headings, 0 otherwise. Uses the style name ("heading N"), then outline level. */
  styleHeadingLevel(id: string | null): number {
    for (const s of this.chain(id)) {
      const m = /^heading ([1-9])$/.exec(s.name);
      if (m) return Number(m[1]);
      const lvl = wAttr(kid(s.pPr, "w", "outlineLvl"), "val");
      if (lvl !== null) return outlineToLevel(lvl);
    }
    return 0;
  }

  isTitleStyle(id: string | null): boolean {
    return this.chain(id).some((s) => s.name === "title");
  }

  /** Lower-cased style names in the paragraph's chain (for skipping captions, TOC, ...). */
  styleNames(id: string | null): string[] {
    return this.chain(id).map((s) => s.name);
  }

  /** Heading level of a paragraph: direct outline level beats the style's. */
  paraHeadingLevel(p: Element): number {
    const direct = wAttr(wPath(p, "pPr", "outlineLvl"), "val");
    if (direct !== null) return outlineToLevel(direct);
    return this.styleHeadingLevel(this.paraStyleId(p));
  }

  /** True if the paragraph is in a real Word list (direct or style numbering). */
  paraHasNumbering(p: Element): boolean {
    const direct = wPath(p, "pPr", "numPr");
    if (direct) return this.validNumPr(direct);
    for (const s of this.chain(this.paraStyleId(p))) {
      const n = kid(s.pPr, "w", "numPr");
      if (n) return this.validNumPr(n);
    }
    return false;
  }

  private validNumPr(numPr: Element): boolean {
    const id = wAttr(kid(numPr, "w", "numId"), "val");
    if (!id || id === "0") return false;
    return this.numIds.size === 0 || this.numIds.has(id);
  }

  /** Effective run property element (first found along the inheritance order). */
  runProp(r: Element, paraStyle: string | null, local: string): Element | null {
    const rPr = kid(r, "w", "rPr");
    const direct = kid(rPr, "w", local);
    if (direct) return direct;
    const rStyle = wAttr(kid(rPr, "w", "rStyle"), "val");
    for (const s of this.chain(rStyle)) {
      const e = kid(s.rPr, "w", local);
      if (e) return e;
    }
    for (const s of this.chain(paraStyle)) {
      const e = kid(s.rPr, "w", local);
      if (e) return e;
    }
    return kid(this.defaultRPr, "w", local);
  }

  /** Effective paragraph property element (direct, then paragraph style chain). */
  paraProp(p: Element, paraStyle: string | null, local: string): Element | null {
    const direct = wPath(p, "pPr", local);
    if (direct) return direct;
    for (const s of this.chain(paraStyle)) {
      const e = kid(s.pPr, "w", local);
      if (e) return e;
    }
    return null;
  }

  /** Font size in points (w:sz is in half-points; Word's built-in default is 10 pt). */
  runSize(r: Element, paraStyle: string | null): number {
    const v = Number(wAttr(this.runProp(r, paraStyle, "sz"), "val"));
    return Number.isFinite(v) && v > 0 ? v / 2 : 10;
  }

  runBold(r: Element, paraStyle: string | null): boolean {
    return isOn(this.runProp(r, paraStyle, "b"));
  }

  /** Default document language: docDefaults first, then the Normal style. */
  defaultLanguage(): string {
    const fromDefaults = cleanLang(wAttr(kid(this.defaultRPr, "w", "lang"), "val"));
    if (fromDefaults) return fromDefaults;
    for (const s of this.chain(this.defaultParaId)) {
      const v = cleanLang(wAttr(kid(s.rPr, "w", "lang"), "val"));
      if (v) return v;
    }
    return "";
  }

  styleElement(id: string): Element | null {
    return this.elements.get(id) ?? null;
  }

  findParagraphStyleByName(name: string): StyleInfo | null {
    for (const s of this.byId.values()) if (s.type === "paragraph" && s.name === name) return s;
    return null;
  }
}

function cleanLang(v: string | null): string {
  const t = (v || "").trim();
  return t && t.toLowerCase() !== "x-none" ? t : "";
}

function isOn2(v: string | null): boolean {
  return v !== null && ["1", "true", "on"].includes(v.toLowerCase());
}

function outlineToLevel(val: string): number {
  const n = Number(val);
  return Number.isInteger(n) && n >= 0 && n <= 8 ? n + 1 : 0;
}

