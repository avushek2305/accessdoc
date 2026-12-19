// Free PDF accessibility checker (WCAG 2.1 AA, document-level checks).
// Runs fully in the browser with pdf.js: the file never leaves the device.
// Also runs in Node (tests) with the same modern pdfjs-dist build; there pdf.js uses its
// built-in "fake worker" and finds pdf.worker.mjs next to pdf.mjs by itself.
//
// Browser usage:
//   import { checkPdf } from "./pdf/check";
//   const report = await checkPdf(await file.arrayBuffer(), file.name,
//     { workerSrc: "/assets/pdf.worker.min.mjs", onProgress: p => bar.value = p });
//
// SCORE FORMULA (0-100)
//   Each check has a weight (SCORE_WEIGHTS). Checks with status "info" are not scored
//   (not applicable, or could not be determined). For scored checks:
//     credit = 1 for "pass", 0.5 for "warn", 0 for "fail"
//     score  = round(100 * sum(weight * credit) / sum(weight))
//   Cap: if the PDF is untagged ("tagged" fails) or has scanned pages ("scanned-text" fails)
//   the score is capped at 49, because either problem alone shuts screen-reader users out.

import { getDocument, GlobalWorkerOptions, OPS, PermissionFlag } from "pdfjs-dist";
import type { PDFDocumentProxy, PDFPageProxy } from "pdfjs-dist";

export interface PdfCheck {
  id: string;
  title: string;
  status: "pass" | "fail" | "warn" | "info";
  wcag?: string;
  detail: string;
  howToFix: string;
}

export interface PdfReport {
  fileName: string;
  pages: number;
  score: number;
  checks: PdfCheck[];
  meta: { title: string; language: string; tagged: boolean; producer: string };
}

export interface CheckPdfOptions {
  /** URL of pdf.worker.min.mjs. Browser default: "/assets/pdf.worker.min.mjs". Ignored if already set globally. */
  workerSrc?: string;
  /** Called with 0..1 as pages are analysed. */
  onProgress?: (p: number) => void;
}

/** Error thrown when the PDF cannot be opened. code: "password" | "invalid". */
export class PdfOpenError extends Error {
  code: "password" | "invalid";
  constructor(code: "password" | "invalid", message: string) {
    super(message);
    this.name = "PdfOpenError";
    this.code = code;
  }
}

export const SCORE_WEIGHTS: Record<string, number> = {
  tagged: 25,
  "scanned-text": 20,
  "alt-text": 15,
  title: 10,
  language: 10,
  headings: 10,
  "form-fields": 10,
  bookmarks: 5,
  security: 5,
  links: 0,
};

const DEFAULT_WORKER_SRC = "/assets/pdf.worker.min.mjs";
const IS_NODE = String((globalThis as { process?: unknown }).process) === "[object process]";

const IMAGE_OPS = new Set<number>([
  OPS.paintImageXObject,
  OPS.paintInlineImageXObject,
  OPS.paintInlineImageXObjectGroup,
  OPS.paintImageXObjectRepeat,
  OPS.paintImageMaskXObject,
  OPS.paintImageMaskXObjectGroup,
  OPS.paintImageMaskXObjectRepeat,
]);
const HEADING_ROLE = /^H([1-6])?$/;
const ALT_ROLES = new Set(["Figure", "Formula"]);

interface SNode {
  role?: string;
  alt?: string;
  children?: SNode[];
  type?: string; // "content" | "object" | "annotation" for leaf content items
  id?: string;
}

interface PageFacts {
  textChars: number;
  images: number;
  paths: number;
  /** images needing alt (tagged docs): keys of figures/images that have none */
  missingAlt: string[];
  altOk: number;
  decorative: number;
  unresolved: number;
  headings: number[]; // heading levels in reading order (0 = plain H)
  structElems: number;
  links: number;
  linkTags: number;
  fieldsMissingTU: string[];
  radiosMissingTU: string[];
  fields: number;
}

// ---------------------------------------------------------------------------------------

export async function checkPdf(
  data: ArrayBuffer,
  fileName: string,
  opts: CheckPdfOptions = {},
): Promise<PdfReport> {
  if (opts.workerSrc) GlobalWorkerOptions.workerSrc = opts.workerSrc;
  else if (!IS_NODE && !GlobalWorkerOptions.workerSrc) GlobalWorkerOptions.workerSrc = DEFAULT_WORKER_SRC;
  const progress = (p: number) => opts.onProgress?.(Math.max(0, Math.min(1, p)));
  progress(0);

  // pdf.js transfers (detaches) the buffer it is given: pass a copy so the caller keeps theirs.
  const loadingTask = getDocument({
    data: new Uint8Array(data.slice(0)),
    isEvalSupported: false,
    disableFontFace: true,
    useSystemFonts: false,
    verbosity: 0,
  });
  let pdf: PDFDocumentProxy;
  try {
    pdf = await loadingTask.promise;
  } catch (e: any) {
    await loadingTask.destroy().catch(() => {});
    if (e?.name === "PasswordException") {
      throw new PdfOpenError("password", "This PDF needs a password to open, so it can't be checked. Screen readers can't open it either: remove the open password and try again.");
    }
    throw new PdfOpenError("invalid", "This file couldn't be read as a PDF. It may be damaged or not really a PDF.");
  }

  try {
    return await analyse(pdf, fileName, progress);
  } finally {
    await loadingTask.destroy().catch(() => {});
  }
}

async function analyse(pdf: PDFDocumentProxy, fileName: string, progress: (p: number) => void): Promise<PdfReport> {
  const numPages = pdf.numPages;
  const [metaRes, markInfo, viewerPrefs, outline, permissions] = await Promise.all([
    pdf.getMetadata().catch(() => null),
    pdf.getMarkInfo().catch(() => null),
    pdf.getViewerPreferences().catch(() => null) as Promise<Record<string, unknown> | null>,
    pdf.getOutline().catch(() => null),
    pdf.getPermissions().catch(() => null),
  ]);
  const info = (metaRes?.info ?? {}) as Record<string, any>;
  const xmpTitle = safeStr(() => (metaRes?.metadata as any)?.get?.("dc:title"));
  const infoTitle = typeof info.Title === "string" ? info.Title.trim() : "";
  const title = infoTitle || xmpTitle.trim();
  const language = typeof info.Language === "string" ? info.Language.trim() : "";
  const producer = [info.Producer, info.Creator].find((s) => typeof s === "string" && s.trim())?.trim() ?? "";

  // Structure tree: getStructTree() returns null when the catalog has no StructTreeRoot.
  let hasStructRoot = false;
  const facts: PageFacts[] = [];
  for (let i = 1; i <= numPages; i++) {
    const page = await pdf.getPage(i);
    try {
      const f = await pageFacts(page);
      if (f.tree) hasStructRoot = true;
      facts.push(f.facts);
    } finally {
      page.cleanup();
    }
    progress((i / numPages) * 0.97);
  }

  const marked = markInfo?.Marked === true;
  const structElems = sum(facts, (f) => f.structElems);
  const tagged = marked && hasStructRoot && structElems > 0;

  const checks: PdfCheck[] = [
    checkTagged(marked, hasStructRoot, structElems),
    checkTitle(title, viewerPrefs?.DisplayDocTitle === true, fileName),
    checkLanguage(language),
    checkScanned(facts, numPages),
    checkAlt(facts, tagged),
    checkHeadings(facts, numPages, tagged),
    checkBookmarks(outline, numPages),
    checkForms(facts, info.IsXFAPresent === true),
    checkSecurity(permissions, typeof info.EncryptFilterName === "string" || permissions !== null),
    checkLinks(facts, tagged),
  ];

  progress(1);
  return {
    fileName,
    pages: numPages,
    score: computeScore(checks),
    checks,
    meta: { title, language, tagged, producer },
  };
}

// ---------------------------------------------------------------------------------------
// Per-page facts

async function pageFacts(page: PDFPageProxy): Promise<{ tree: boolean; facts: PageFacts }> {
  const facts: PageFacts = {
    textChars: 0, images: 0, paths: 0, missingAlt: [], altOk: 0, decorative: 0, unresolved: 0,
    headings: [], structElems: 0, links: 0, linkTags: 0, fieldsMissingTU: [], radiosMissingTU: [], fields: 0,
  };
  const pageNo = page.pageNumber;

  const [text, tree, opList, annots] = await Promise.all([
    page.getTextContent().catch(() => null),
    (page.getStructTree() as Promise<SNode | null>).catch(() => null),
    page.getOperatorList().catch(() => null),
    page.getAnnotations().catch(() => [] as any[]),
  ]);

  for (const item of (text?.items ?? []) as any[]) {
    if (typeof item.str === "string") facts.textChars += item.str.replace(/\s+/g, "").length;
  }

  // Walk the structure tree: parent links, content-id -> element, figures, headings.
  const parent = new Map<SNode, SNode | null>();
  const byContent = new Map<string, SNode>();
  const figures: SNode[] = [];
  if (tree) {
    const walk = (node: SNode) => {
      for (const kid of node.children ?? []) {
        if (kid.type) {
          if (kid.type === "content" && kid.id) byContent.set(kid.id, node);
          continue;
        }
        parent.set(kid, node === tree ? null : node);
        facts.structElems++;
        const role = kid.role ?? "";
        const h = HEADING_ROLE.exec(role);
        if (h) facts.headings.push(h[1] ? Number(h[1]) : 0);
        if (ALT_ROLES.has(role)) figures.push(kid);
        if (role === "Link") facts.linkTags++;
        walk(kid);
      }
    };
    walk(tree);
  }
  const hasAlt = (n: SNode) => typeof n.alt === "string" && n.alt.trim().length > 0;
  const missing = new Set<SNode>();
  for (const fig of figures) {
    if (hasAlt(fig)) facts.altOk++;
    else missing.add(fig);
  }

  // Operator list: images (and the marked content around them) and vector paths.
  if (opList) {
    const pageRef = (page as any).ref as { num: number; gen: number } | undefined;
    const pagePrefix = pageRef ? `p${pageRef.num}R${pageRef.gen ? pageRef.gen : ""}_mc` : null;
    const stack: { tag: string; mcid: number | null }[] = [];
    const { fnArray, argsArray } = opList;
    for (let k = 0; k < fnArray.length; k++) {
      const fn = fnArray[k];
      if (fn === OPS.beginMarkedContent) {
        stack.push({ tag: tagName(argsArray[k]?.[0]), mcid: null });
      } else if (fn === OPS.beginMarkedContentProps) {
        const a = argsArray[k] ?? [];
        stack.push({ tag: tagName(a[0]), mcid: Number.isInteger(a[1]) ? a[1] : null });
      } else if (fn === OPS.endMarkedContent) {
        stack.pop();
      } else if (fn === OPS.constructPath) {
        facts.paths++;
      } else if (IMAGE_OPS.has(fn)) {
        facts.images++;
        if (!tree) continue;
        if (stack.some((s) => s.tag === "Artifact")) { facts.decorative++; continue; }
        const mc = [...stack].reverse().find((s) => s.mcid !== null);
        if (!mc) { missing.add({ role: "untagged-image", id: `p${pageNo}-op${k}` }); continue; }
        let node: SNode | undefined | null = pagePrefix ? byContent.get(pagePrefix + mc.mcid) : undefined;
        if (!node) for (const [id, n] of byContent) if (id.endsWith(`_mc${mc.mcid}`)) { node = n; break; }
        if (!node) { facts.unresolved++; continue; }
        let covered = false;
        let fig: SNode | null = null;
        for (let n: SNode | null | undefined = node; n; n = parent.get(n)) {
          if (hasAlt(n)) { covered = true; break; }
          if (!fig && ALT_ROLES.has(n.role ?? "")) fig = n;
        }
        if (covered) continue;
        if (fig) missing.add(fig); // already counted if it is a figure without alt
        else missing.add(node);   // image inside e.g. a <P> with no alt
      }
    }
  }
  if (tree) facts.missingAlt = [...missing].map((n) => `p${pageNo}:${n.role ?? "?"}`);

  // Annotations: links and form widgets.
  for (const a of annots as any[]) {
    if (a.subtype === "Link") facts.links++;
    if (a.subtype !== "Widget" || a.fieldType === "Sig" || a.hidden) continue;
    facts.fields++;
    if (typeof a.alternativeText === "string" && a.alternativeText.trim()) continue;
    const name = String(a.fieldName || `field on page ${pageNo}`);
    (a.radioButton ? facts.radiosMissingTU : facts.fieldsMissingTU).push(name);
  }

  return { tree: tree !== null, facts };
}

// ---------------------------------------------------------------------------------------
// Checks

function checkTagged(marked: boolean, hasRoot: boolean, elems: number): PdfCheck {
  const base = { id: "tagged", title: "Tagged PDF", wcag: "1.3.1 Info and Relationships (A)" };
  const howToFix =
    "Re-export the PDF with tags turned on. Word: File > Save As > PDF > Options > tick \"Document structure tags for accessibility\" (or File > Export > Create PDF/XPS with \"Best for electronic distribution and accessibility\"). " +
    "Google Docs: download as PDF does not tag; open the file in Word or use our Word fixer, then export. Acrobat Pro: All tools > Prepare for accessibility > Automatically tag PDF, then review the Tags panel.";
  if (marked && hasRoot && elems > 0) {
    return { ...base, status: "pass", detail: `The PDF is tagged: it has a structure tree (${elems} tagged elements) that tells screen readers what is a heading, paragraph, list, table or image.`, howToFix: "Nothing to do." };
  }
  if (hasRoot && elems > 0 && !marked) {
    return { ...base, status: "warn", detail: "The PDF has a tag tree, but it isn't flagged as a tagged PDF (MarkInfo /Marked is missing), so some readers and checkers will ignore the tags.", howToFix };
  }
  if (marked || hasRoot) {
    return { ...base, status: "fail", detail: "The PDF claims to be tagged, but its tag tree is missing or empty, so screen readers get no structure (no headings, lists or reading order).", howToFix };
  }
  return { ...base, status: "fail", detail: "The PDF is not tagged. Screen readers can only guess at the reading order and can't tell headings, lists, tables or images apart.", howToFix };
}

const PLACEHOLDER_TITLE = /^(untitled|unknown|title|document\s*\d*|presentation\s*\d*|book\s*\d*|slide\s*\d*|new document|untitled document)$/i;
const FILENAME_TITLE = /(^microsoft (word|powerpoint|excel) - )|\.(docx?|pptx?|xlsx?|pdf|odt|rtf|indd|txt)$/i;

function checkTitle(title: string, displayDocTitle: boolean, fileName: string): PdfCheck {
  const base = { id: "title", title: "Document title", wcag: "2.4.2 Page Titled (A)" };
  const setTitle =
    "Word: File > Info > Properties > Title, then save as PDF again. Google Docs: the PDF takes the document name, so rename the doc to a real title before File > Download > PDF (or set it in Acrobat). " +
    "Acrobat: File > Properties > Description > Title.";
  const showTitle = "Acrobat: File > Properties > Initial View > Show: Document Title. Word's \"Save as PDF\" with tags turned on usually sets this for you.";
  if (!title || PLACEHOLDER_TITLE.test(title)) {
    return { ...base, status: "fail", detail: title ? `The title is a placeholder ("${title}"), so it doesn't tell anyone what the document is.` : "The PDF has no title in its properties. Screen readers and browser tabs will announce the file name instead.", howToFix: setTitle + " Then: " + showTitle };
  }
  if (FILENAME_TITLE.test(title) || title === fileName) {
    return { ...base, status: "warn", detail: `The title "${title}" looks like a file name, not a descriptive title.`, howToFix: setTitle };
  }
  if (!displayDocTitle) {
    return { ...base, status: "warn", detail: `The title "${title}" is set, but the PDF tells readers to show the file name in the title bar instead (DisplayDocTitle is off).`, howToFix: showTitle };
  }
  return { ...base, status: "pass", detail: `The title is "${title}" and PDF readers are told to display it.`, howToFix: "Nothing to do." };
}

function checkLanguage(lang: string): PdfCheck {
  const base = { id: "language", title: "Document language", wcag: "3.1.1 Language of Page (A)" };
  const howToFix =
    "Word: Review > Language > Set Proofing Language, select all text and choose the language, then save as PDF again. Google Docs: File > Language. " +
    "Acrobat: File > Properties > Advanced > Reading Options > Language.";
  if (!lang) return { ...base, status: "fail", detail: "The PDF doesn't say what language it is in, so screen readers may read it with the wrong voice and pronunciation.", howToFix };
  if (!/^[a-z]{2,3}(-[a-z0-9]{1,8})*$/i.test(lang)) {
    return { ...base, status: "warn", detail: `The language is set to "${lang}", which isn't a standard language code (like "en-US" or "es").`, howToFix };
  }
  return { ...base, status: "pass", detail: `The document language is set to "${lang}".`, howToFix: "Nothing to do." };
}

function checkScanned(facts: PageFacts[], numPages: number): PdfCheck {
  const base = { id: "scanned-text", title: "Real text (not a scan)", wcag: "1.4.5 Images of Text (AA) / 1.1.1 Non-text Content (A)" };
  const scanned: number[] = [];
  const outlined: number[] = [];
  facts.forEach((f, i) => {
    if (f.textChars === 0 && f.images > 0) scanned.push(i + 1);
    else if (f.textChars === 0 && f.paths > 50) outlined.push(i + 1);
  });
  const ocr =
    "Best: export the PDF again from the original Word or Google Docs file instead of scanning a printout. If you only have the scan, run OCR: Acrobat Pro > All tools > Scan & OCR > Recognize text > In this file, then tag it and check the recognised text.";
  if (scanned.length) {
    const all = scanned.length === numPages;
    return { ...base, status: "fail", detail: `${all ? "Every page is" : `${scanned.length} of ${numPages} pages are`} only a picture with no selectable text (page${scanned.length > 1 ? "s" : ""} ${ranges(scanned)}). Screen readers find nothing to read there: it needs OCR.`, howToFix: ocr };
  }
  if (outlined.length) {
    return { ...base, status: "warn", detail: `Page${outlined.length > 1 ? "s" : ""} ${ranges(outlined)} have no text but lots of drawn shapes. The text may have been converted to outlines, which screen readers can't read.`, howToFix: "Export again from the source file without \"convert text to outlines/curves\". If the page is a diagram, give it alt text instead." };
  }
  return { ...base, status: "pass", detail: "Every page with content has real, selectable text.", howToFix: "Nothing to do." };
}

function checkAlt(facts: PageFacts[], tagged: boolean): PdfCheck {
  const base = { id: "alt-text", title: "Alt text for images", wcag: "1.1.1 Non-text Content (A)" };
  const howToFix =
    "Word: right-click each picture > View Alt Text, describe it (or tick \"Mark as decorative\"), then save as PDF with tags on. Google Docs: select the image > Alt text (Ctrl+Alt+Y). " +
    "Acrobat Pro: All tools > Prepare for accessibility > Fix reading order or Set alternative text, and type a description for each figure.";
  const images = sum(facts, (f) => f.images);
  if (!tagged) {
    if (images === 0) return { ...base, status: "info", detail: "No images were found.", howToFix: "Nothing to do." };
    const pages = facts.flatMap((f, i) => (f.images > 0 && f.textChars > 0 ? [i + 1] : []));
    if (!pages.length) return { ...base, status: "info", detail: "The only images are full-page scans (see \"Real text\").", howToFix: "Fix the scanned pages first." };
    return { ...base, status: "fail", detail: `The PDF has images (page${pages.length > 1 ? "s" : ""} ${ranges(pages)}) but no tags, so none of them can carry alt text. Screen-reader users get nothing for them.`, howToFix };
  }
  const missing = facts.flatMap((f) => f.missingAlt);
  const ok = sum(facts, (f) => f.altOk);
  const decorative = sum(facts, (f) => f.decorative);
  const unresolved = sum(facts, (f) => f.unresolved);
  const extra = decorative ? ` ${decorative} decorative image${decorative > 1 ? "s are" : " is"} correctly hidden from screen readers.` : "";
  if (missing.length) {
    const pages = [...new Set(missing.map((m) => Number(m.slice(1, m.indexOf(":")))))];
    return { ...base, status: "fail", detail: `${missing.length} image${missing.length > 1 ? "s or figures have" : " or figure has"} no alt text (page${pages.length > 1 ? "s" : ""} ${ranges(pages)}); ${ok} ha${ok === 1 ? "s" : "ve"} it.${extra}`, howToFix };
  }
  if (ok === 0 && unresolved > 0) {
    return { ...base, status: "info", detail: `Found ${unresolved} image${unresolved > 1 ? "s" : ""} whose tags couldn't be matched to alt text automatically. Check them in Acrobat's Tags panel.`, howToFix };
  }
  if (ok === 0 && images === 0) return { ...base, status: "info", detail: "No images or figures were found.", howToFix: "Nothing to do." };
  if (ok === 0) return { ...base, status: "pass", detail: `No informative images were found.${extra}`, howToFix: "Nothing to do." };
  return { ...base, status: "pass", detail: `${ok === 1 ? "The tagged figure has" : `All ${ok} tagged figures have`} alt text.${extra}${unresolved ? ` ${unresolved} more couldn't be matched automatically.` : ""}`, howToFix: "Check that each description says what the image shows, not just \"image\"." };
}

function checkHeadings(facts: PageFacts[], numPages: number, tagged: boolean): PdfCheck {
  const base = { id: "headings", title: "Headings", wcag: "1.3.1 Info and Relationships (A) / 2.4.6 Headings and Labels (AA)" };
  const howToFix =
    "Word: apply the built-in Heading 1, Heading 2… styles (Home > Styles) to your section titles instead of just making text bold or big, then save as PDF with tags on. " +
    "Google Docs: Format > Paragraph styles > Heading 1/2/3. Acrobat Pro: retag the headings in the Tags or Reading Order panel.";
  const levels = facts.flatMap((f) => f.headings);
  if (numPages <= 3) {
    return { ...base, status: "info", detail: `Short document (${numPages} page${numPages > 1 ? "s" : ""}): headings are recommended but not checked. Found ${levels.length}.`, howToFix };
  }
  if (!tagged) return { ...base, status: "fail", detail: `This ${numPages}-page PDF has no tags, so it has no headings for screen-reader users to jump between.`, howToFix };
  if (!levels.length) return { ...base, status: "fail", detail: `This ${numPages}-page PDF has no tagged headings, so screen-reader users can't skim or jump between sections.`, howToFix };
  const numbered = levels.filter((l) => l > 0);
  let skip = "";
  for (let i = 1; i < numbered.length; i++) {
    if (numbered[i] > numbered[i - 1] + 1) { skip = `H${numbered[i - 1]} to H${numbered[i]}`; break; }
  }
  if (skip) return { ...base, status: "warn", detail: `Found ${levels.length} headings, but the levels skip (${skip}), which makes the outline confusing.`, howToFix: "Use heading levels in order: Heading 1 for the main title, Heading 2 for sections, Heading 3 inside those." };
  return { ...base, status: "pass", detail: `Found ${levels.length} tagged heading${levels.length > 1 ? "s" : ""}.`, howToFix: "Nothing to do." };
}

function checkBookmarks(outline: unknown[] | null, numPages: number): PdfCheck {
  const base = { id: "bookmarks", title: "Bookmarks", wcag: "2.4.5 Multiple Ways (AA)" };
  const howToFix =
    "Word: Save As > PDF > Options > tick \"Create bookmarks using: Headings\" (needs Heading styles). Google Docs: headings become bookmarks only via Word or Acrobat. " +
    "Acrobat Pro: Bookmarks panel > Options > New Bookmarks from Structure.";
  const count = Array.isArray(outline) ? outline.length : 0;
  if (numPages <= 9) return { ...base, status: "info", detail: `Bookmarks are expected for documents over 9 pages; this one has ${numPages}.`, howToFix };
  if (!count) return { ...base, status: "warn", detail: `This ${numPages}-page PDF has no bookmarks, so readers can't jump to sections from the side panel.`, howToFix };
  return { ...base, status: "pass", detail: `The PDF has bookmarks (${count} top-level).`, howToFix: "Nothing to do." };
}

function checkForms(facts: PageFacts[], xfa: boolean): PdfCheck {
  const base = { id: "form-fields", title: "Form field labels", wcag: "4.1.2 Name, Role, Value (A) / 3.3.2 Labels or Instructions (A)" };
  const howToFix =
    "Acrobat Pro: All tools > Prepare a form, right-click each field > Properties > General > Tooltip, and type the label a screen reader should say (e.g. \"Student ID\"). " +
    "Word and Google Docs can't create accessible PDF form fields; add them in Acrobat after exporting.";
  const fields = sum(facts, (f) => f.fields);
  const missing = [...new Set(facts.flatMap((f) => f.fieldsMissingTU))];
  const radios = [...new Set(facts.flatMap((f) => f.radiosMissingTU))];
  const xfaNote = xfa ? " It also contains an XFA (LiveCycle) form, which most screen readers and browsers can't use." : "";
  if (!fields) {
    if (xfa) return { ...base, status: "warn", detail: "The PDF uses an XFA (LiveCycle) form, which most screen readers and browsers can't use.", howToFix: "Rebuild the form as a standard Acrobat form (AcroForm) and give every field a tooltip." };
    return { ...base, status: "info", detail: "No form fields were found.", howToFix: "Nothing to do." };
  }
  if (missing.length) {
    return { ...base, status: "fail", detail: `${missing.length} of ${fields} form field${fields > 1 ? "s" : ""} ${missing.length > 1 ? "have" : "has"} no tooltip, so screen readers can't say what to type: ${list(missing)}.${xfaNote}`, howToFix };
  }
  if (radios.length) {
    return { ...base, status: "warn", detail: `Radio-button groups ${list(radios)} have no tooltip on their buttons. If the group itself has one this is fine; check in Acrobat.${xfaNote}`, howToFix };
  }
  return { ...base, status: xfa ? "warn" : "pass", detail: `All ${fields} form field${fields > 1 ? "s have" : " has"} a tooltip (accessible name).${xfaNote}`, howToFix: xfa ? "Rebuild the XFA form as a standard Acrobat form." : "Nothing to do." };
}

function checkSecurity(permissions: number[] | null, encrypted: boolean): PdfCheck {
  const base = { id: "security", title: "Security settings", wcag: "4.1.2 Name, Role, Value (A)" };
  const howToFix =
    "Acrobat: File > Properties > Security > Change Settings, and tick \"Enable text access for screen reader devices for the visually impaired\" (or remove the security). Word: don't use \"Restrict editing\" or password protection when exporting a public PDF.";
  if (!permissions) {
    return { ...base, status: "pass", detail: encrypted ? "The PDF is encrypted but no permission restrictions block assistive technology." : "No security restrictions: screen readers can read the content.", howToFix: "Nothing to do." };
  }
  if (!permissions.includes(PermissionFlag.COPY_FOR_ACCESSIBILITY)) {
    return { ...base, status: "warn", detail: "The PDF's security settings block text access for assistive technology, so some screen readers will refuse to read it.", howToFix };
  }
  const copy = permissions.includes(PermissionFlag.COPY);
  return { ...base, status: "pass", detail: copy ? "The PDF has security settings, but screen-reader access is allowed." : "Copying is blocked, but screen-reader access is allowed.", howToFix: "Nothing to do." };
}

function checkLinks(facts: PageFacts[], tagged: boolean): PdfCheck {
  const links = sum(facts, (f) => f.links);
  const linkTags = sum(facts, (f) => f.linkTags);
  const tagNote = tagged && links > 0 ? ` ${linkTags} Link tag${linkTags === 1 ? "" : "s"} found in the structure.` : "";
  return {
    id: "links",
    title: "Links",
    status: "info",
    wcag: "2.4.4 Link Purpose (In Context) (A)",
    detail: links ? `Found ${links} link${links > 1 ? "s" : ""}.${tagNote} Check that each link's text says where it goes.` : "No links were found.",
    howToFix:
      "Use link text that makes sense on its own (\"2026 fee schedule\", not \"click here\" or a bare URL). Word and Google Docs: select the words, Insert > Link. Acrobat Pro: make sure each link has a Link tag (Prepare for accessibility > Fix reading order).",
  };
}

// ---------------------------------------------------------------------------------------
// Score + helpers

export function computeScore(checks: PdfCheck[]): number {
  let earned = 0;
  let possible = 0;
  for (const c of checks) {
    const w = SCORE_WEIGHTS[c.id] ?? 0;
    if (c.status === "info" || w === 0) continue;
    possible += w;
    earned += w * (c.status === "pass" ? 1 : c.status === "warn" ? 0.5 : 0);
  }
  let score = possible ? Math.round((100 * earned) / possible) : 0;
  const blocked = checks.some((c) => (c.id === "tagged" || c.id === "scanned-text") && c.status === "fail");
  if (blocked) score = Math.min(score, 49);
  return score;
}

function tagName(t: unknown): string {
  if (typeof t === "string") return t;
  if (t && typeof t === "object" && typeof (t as any).name === "string") return (t as any).name;
  return "";
}

function safeStr(fn: () => unknown): string {
  try {
    const v = fn();
    return typeof v === "string" ? v : "";
  } catch {
    return "";
  }
}

function sum<T>(xs: T[], f: (x: T) => number): number {
  return xs.reduce((a, x) => a + f(x), 0);
}

function list(names: string[], max = 5): string {
  const shown = names.slice(0, max).map((n) => `"${n}"`).join(", ");
  return names.length > max ? `${shown} and ${names.length - max} more` : shown;
}

/** [1,2,3,5] -> "1–3, 5" */
export function ranges(pages: number[]): string {
  const s = [...new Set(pages)].sort((a, b) => a - b);
  const out: string[] = [];
  for (let i = 0; i < s.length; i++) {
    let j = i;
    while (j + 1 < s.length && s[j + 1] === s[j] + 1) j++;
    out.push(j > i ? `${s[i]}–${s[j]}` : `${s[i]}`);
    i = j;
  }
  return out.join(", ");
}
