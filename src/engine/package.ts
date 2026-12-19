// Loading and saving the .docx package (an OPC zip): parts, relationships, content types.
import JSZip from "jszip";
import { NS, STRICT_W_NS, create, is, kid, kids, parseXml, serializeXml, setText } from "./xml";

export const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const REL = {
  officeDocument: "/officeDocument",
  styles: "/styles",
  numbering: "/numbering",
  header: "/header",
  footer: "/footer",
  core: "/metadata/core-properties",
};
const REL_TYPE_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CORE_REL_TYPE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const CT_CORE = "application/vnd.openxmlformats-package.core-properties+xml";
const CT_STYLES = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";

export interface Rel {
  id: string;
  type: string;
  target: string;     // raw Target attribute
  external: boolean;
  path: string | null; // resolved package path for internal targets
}

/** A part holding document content we scan: the body, headers and footers. */
export interface ContentPart {
  path: string;
  kind: "body" | "header" | "footer";
  doc: Document;
  rels: Map<string, Rel>;
}

export interface Pkg {
  zip: JSZip;
  xml: Map<string, Document>; // parsed parts by path
  dirty: Set<string>;
  mainPath: string;
  main: Document;
  mainRels: Map<string, Rel>;
  stylesPath: string | null;
  numberingPath: string | null;
  corePath: string | null;
  parts: ContentPart[];
}

// ---------- paths ----------

function dirOf(path: string): string {
  const i = path.lastIndexOf("/");
  return i < 0 ? "" : path.slice(0, i + 1);
}

function relsPathFor(partPath: string): string {
  const i = partPath.lastIndexOf("/");
  return `${partPath.slice(0, i + 1)}_rels/${partPath.slice(i + 1)}.rels`;
}

/** Resolve a relationship target relative to its source part. */
export function resolveTarget(sourcePart: string, target: string): string {
  let raw = target.split("#")[0];
  try {
    raw = decodeURI(raw);
  } catch {
    /* keep raw */
  }
  const segs = raw.startsWith("/") ? [] : dirOf(sourcePart).split("/").filter(Boolean);
  for (const s of raw.split("/")) {
    if (!s || s === ".") continue;
    if (s === "..") segs.pop();
    else segs.push(s);
  }
  return segs.join("/");
}

// ---------- zip helpers ----------

function findFile(zip: JSZip, path: string): JSZip.JSZipObject | null {
  const f = zip.file(path);
  if (f) return f;
  // Part names are case-insensitive in OPC.
  const lower = path.toLowerCase();
  let hit: JSZip.JSZipObject | null = null;
  zip.forEach((p, file) => {
    if (!hit && !file.dir && p.toLowerCase() === lower) hit = file;
  });
  return hit;
}

async function readText(file: JSZip.JSZipObject): Promise<string> {
  const bytes = await file.async("uint8array");
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes.subarray(2));
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes.subarray(2));
  return new TextDecoder("utf-8").decode(bytes);
}

export async function loadXmlPart(pkg: Pick<Pkg, "zip" | "xml">, path: string): Promise<Document | null> {
  const cached = pkg.xml.get(path);
  if (cached) return cached;
  const f = findFile(pkg.zip, path);
  if (!f) return null;
  const doc = parseXml(await readText(f), path);
  pkg.xml.set(path, doc);
  return doc;
}

async function loadRels(pkg: Pick<Pkg, "zip" | "xml">, partPath: string): Promise<Map<string, Rel>> {
  const out = new Map<string, Rel>();
  const doc = await loadXmlPart(pkg, partPath === "" ? "_rels/.rels" : relsPathFor(partPath));
  if (!doc) return out;
  for (const r of kids(doc.documentElement, "pr", "Relationship")) {
    const id = r.getAttribute("Id") || "";
    const target = r.getAttribute("Target") || "";
    const external = (r.getAttribute("TargetMode") || "").toLowerCase() === "external";
    out.set(id, {
      id,
      type: r.getAttribute("Type") || "",
      target,
      external,
      path: external ? null : resolveTarget(partPath, target),
    });
  }
  return out;
}

function findRel(rels: Map<string, Rel>, suffix: string): Rel | null {
  for (const r of rels.values()) if (!r.external && r.type.endsWith(suffix)) return r;
  return null;
}

// ---------- open ----------

function sniff(bytes: Uint8Array): void {
  const b = bytes;
  if (b.length < 4) throw new Error("This file is empty or too small to be a Word document.");
  if (b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) {
    throw new Error(
      "This is an older Word file (.doc) or a password-protected document. Open it in Word, remove any password, and use File > Save As > Word Document (.docx), then try again.",
    );
  }
  if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) {
    throw new Error("This is a PDF file, not a Word document. Please choose a .docx file.");
  }
  if (!(b[0] === 0x50 && b[1] === 0x4b)) {
    throw new Error("This file isn't a Word document (.docx). Please choose a file saved from Word as .docx.");
  }
}

export async function loadPackage(data: ArrayBuffer | Uint8Array): Promise<Pkg> {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  sniff(bytes);
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    throw new Error("This Word file seems to be damaged and couldn't be opened. Try opening it in Word and saving it again.");
  }
  const base = { zip, xml: new Map<string, Document>() };
  if (!findFile(zip, "[Content_Types].xml")) {
    throw new Error("This file isn't a Word document (.docx). Please choose a file saved from Word as .docx.");
  }
  const pkgRels = await loadRels(base, "");
  const mainRel = findRel(pkgRels, REL.officeDocument);
  const mainPath = mainRel?.path || "word/document.xml";
  const main = await loadXmlPart(base, mainPath);
  if (!main) {
    throw new Error("This file isn't a Word document (.docx). It may be a different kind of Office file.");
  }
  const root = main.documentElement;
  if (root.namespaceURI === STRICT_W_NS) {
    throw new Error(
      'This document is saved in "Strict Open XML" format. In Word, use File > Save As and choose "Word Document (.docx)", then try again.',
    );
  }
  if (!is(root, "w", "document") || !kid(root, "w", "body")) {
    throw new Error("This file isn't a Word document (.docx). It may be an Excel or PowerPoint file.");
  }
  const mainRels = await loadRels(base, mainPath);
  const stylesPath = findRel(mainRels, REL.styles)?.path ?? null;
  const numberingPath = findRel(mainRels, REL.numbering)?.path ?? null;
  const coreRel = findRel(pkgRels, REL.core);
  const corePath = coreRel?.path && findFile(zip, coreRel.path) ? coreRel.path : null;
  if (stylesPath) await loadXmlPart(base, stylesPath);
  if (numberingPath) await loadXmlPart(base, numberingPath);
  if (corePath) await loadXmlPart(base, corePath);

  const parts: ContentPart[] = [{ path: mainPath, kind: "body", doc: main, rels: mainRels }];
  for (const rel of mainRels.values()) {
    if (rel.external || !rel.path) continue;
    const kind = rel.type.endsWith(REL.header) ? "header" : rel.type.endsWith(REL.footer) ? "footer" : null;
    if (!kind) continue;
    try {
      const doc = await loadXmlPart(base, rel.path);
      if (doc) parts.push({ path: rel.path, kind, doc, rels: await loadRels(base, rel.path) });
    } catch {
      /* a broken header/footer shouldn't stop the check of the body */
    }
  }
  return { ...base, dirty: new Set(), mainPath, main, mainRels, stylesPath, numberingPath, corePath, parts };
}

export function getXml(pkg: Pkg, path: string | null): Document | null {
  return path ? pkg.xml.get(path) ?? null : null;
}

// ---------- creating missing parts ----------

function nextRelId(relsRoot: Element): string {
  const used = new Set(kids(relsRoot, "pr", "Relationship").map((r) => r.getAttribute("Id")));
  let n = used.size + 1;
  while (used.has(`rId${n}`)) n++;
  return `rId${n}`;
}

async function addRelationship(pkg: Pkg, sourcePart: string, type: string, target: string): Promise<void> {
  const relsPath = sourcePart === "" ? "_rels/.rels" : relsPathFor(sourcePart);
  let doc = await loadXmlPart(pkg, relsPath);
  if (!doc) {
    doc = parseXml(`<Relationships xmlns="${NS.pr}"/>`, relsPath);
    pkg.xml.set(relsPath, doc);
  }
  const rel = doc.createElementNS(NS.pr, "Relationship");
  rel.setAttribute("Id", nextRelId(doc.documentElement));
  rel.setAttribute("Type", type);
  rel.setAttribute("Target", target);
  doc.documentElement.appendChild(rel);
  pkg.dirty.add(relsPath);
}

async function addContentTypeOverride(pkg: Pkg, partPath: string, contentType: string): Promise<void> {
  const ct = await loadXmlPart(pkg, "[Content_Types].xml");
  if (!ct) throw new Error("This Word file is damaged: [Content_Types].xml is missing.");
  const name = `/${partPath}`;
  const exists = kids(ct.documentElement, "ct", "Override").some(
    (o) => (o.getAttribute("PartName") || "").toLowerCase() === name.toLowerCase(),
  );
  if (exists) return;
  const o = ct.createElementNS(NS.ct, "Override");
  o.setAttribute("PartName", name);
  o.setAttribute("ContentType", contentType);
  ct.documentElement.appendChild(o);
  pkg.dirty.add("[Content_Types].xml");
}

function freePath(pkg: Pkg, wanted: string): string {
  if (!findFile(pkg.zip, wanted) && !pkg.xml.has(wanted)) return wanted;
  const dot = wanted.lastIndexOf(".");
  for (let i = 2; ; i++) {
    const p = `${wanted.slice(0, dot)}${i}${wanted.slice(dot)}`;
    if (!findFile(pkg.zip, p) && !pkg.xml.has(p)) return p;
  }
}

/** core.xml (document properties), created and registered if the file has none. */
export async function ensureCore(pkg: Pkg): Promise<Document> {
  const existing = getXml(pkg, pkg.corePath);
  if (existing) return existing;
  const path = freePath(pkg, "docProps/core.xml");
  const doc = parseXml(
    `<cp:coreProperties xmlns:cp="${NS.cp}" xmlns:dc="${NS.dc}" xmlns:dcterms="${NS.dcterms}" xmlns:dcmitype="${NS.dcmitype}" xmlns:xsi="${NS.xsi}"/>`,
    path,
  );
  pkg.xml.set(path, doc);
  pkg.dirty.add(path);
  pkg.corePath = path;
  await addRelationship(pkg, "", CORE_REL_TYPE, path);
  await addContentTypeOverride(pkg, path, CT_CORE);
  return doc;
}

/** styles.xml, created and registered if the file has none. */
export async function ensureStyles(pkg: Pkg): Promise<Document> {
  const existing = getXml(pkg, pkg.stylesPath);
  if (existing) return existing;
  const path = freePath(pkg, `${dirOf(pkg.mainPath)}styles.xml`);
  const doc = parseXml(`<w:styles xmlns:w="${NS.w}"/>`, path);
  pkg.xml.set(path, doc);
  pkg.dirty.add(path);
  pkg.stylesPath = path;
  const rel = path.startsWith(dirOf(pkg.mainPath)) ? path.slice(dirOf(pkg.mainPath).length) : `/${path}`;
  await addRelationship(pkg, pkg.mainPath, `${REL_TYPE_BASE}/styles`, rel);
  await addContentTypeOverride(pkg, path, CT_STYLES);
  return doc;
}

/** Set dc:title in core.xml. */
export function writeCoreTitle(core: Document, title: string): void {
  const root = core.documentElement;
  let el = kid(root, "dc", "title");
  if (!el) {
    el = create(core, "dc", "title");
    root.insertBefore(el, root.firstChild);
  }
  if (el.hasAttributeNS(NS.xsi, "nil")) el.removeAttributeNS(NS.xsi, "nil");
  setText(el, title);
}

// ---------- save ----------

export async function savePackage(pkg: Pkg): Promise<Uint8Array> {
  for (const path of pkg.dirty) {
    const doc = pkg.xml.get(path);
    if (doc) pkg.zip.file(findFile(pkg.zip, path)?.name ?? path, serializeXml(doc));
  }
  return pkg.zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
    mimeType: DOCX_MIME,
  });
}

/** Read a binary part (e.g. an image) as base64, or null if missing / too big. */
export async function readBase64(pkg: Pkg, path: string, maxBytes: number): Promise<string | null> {
  const f = findFile(pkg.zip, path);
  if (!f) return null;
  const bytes = await f.async("uint8array");
  if (bytes.length > maxBytes) return null;
  let bin = "";
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, Array.from(bytes.subarray(i, i + 0x8000)));
  }
  return btoa(bin);
}
