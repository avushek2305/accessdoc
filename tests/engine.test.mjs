// Engine tests. Run: npm test  (or: node --import tsx --test tests/)
import "./setup.mjs";
import { before, describe, test } from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import { openDocx } from "../src/engine/docx.ts";
import { fixContrast, contrastRatio, parseHex, toHex } from "../src/engine/color.ts";
import { nameFromSentence, nameFromUrl, isWeakLinkText } from "../src/engine/check.ts";
import { ORDER } from "../src/engine/xml.ts";

const HERE = dirname(fileURLToPath(import.meta.url));
const FIXTURES = join(HERE, "fixtures");
const NAMES = ["messy", "clean", "nocore", "skips"];
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const TMP = mkdtempSync(join(tmpdir(), "accessdoc-test-"));

before(() => {
  if (NAMES.some((n) => !existsSync(join(FIXTURES, `${n}.docx`)))) {
    execFileSync("python3", [join(HERE, "make_fixtures.py")], { stdio: "inherit" });
  }
});

// ---------- helpers ----------

const toArrayBuffer = (buf) => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
const fixture = (name) => toArrayBuffer(readFileSync(join(FIXTURES, `${name}.docx`)));
const open = (name) => openDocx(fixture(name), `${name}.docx`);
const rules = (report, rule) => report.issues.filter((i) => i.rule === rule);
const blobBytes = async (blob) => new Uint8Array(await blob.arrayBuffer());

/** Every plan field filled from the report's own suggestions. */
function fullPlan(report) {
  return {
    title: "Year 9 Science Handbook",
    language: "en-GB",
    images: Object.fromEntries(
      report.images.map((img, i) => [img.id, i === 0 ? { alt: "Diagram of a plant cell", decorative: false } : { alt: "", decorative: true }]),
    ),
    links: Object.fromEntries(report.links.filter((l) => l.weak).map((l) => [l.id, l.suggestion])),
    headings: Object.fromEntries(report.headingCandidates.map((h) => [h.id, h.suggestedLevel])),
    tableHeaders: true,
    contrast: true,
    emptyParagraphs: true,
  };
}

/** Parse every XML part with the strict parser; returns path -> Document. */
async function parseAllParts(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const out = new Map();
  for (const path of Object.keys(zip.files)) {
    if (!/\.(xml|rels)$/.test(path)) continue;
    const text = await zip.file(path).async("string");
    out.set(path, new DOMParser().parseFromString(text, "application/xml"));
  }
  return out;
}

function elementsNS(doc, local) {
  return Array.from(doc.getElementsByTagNameNS(W, local));
}

function childNames(el) {
  return Array.from(el.childNodes).filter((n) => n.nodeType === 1);
}

/** Open a .docx with python-docx and return a few facts about it. */
function pythonDocx(bytes) {
  const file = join(TMP, `py-${Math.random().toString(36).slice(2)}.docx`);
  writeFileSync(file, bytes);
  const script = [
    "import docx, json, sys",
    "d = docx.Document(sys.argv[1])",
    "print(json.dumps({'title': d.core_properties.title, 'paragraphs': len(d.paragraphs),",
    "  'headings': [p.style.name for p in d.paragraphs if p.style is not None and p.style.name.lower().startswith('heading')],",
    "  'tables': len(d.tables)}))",
  ].join("\n");
  const res = spawnSync("python3", ["-c", script, file], { encoding: "utf8" });
  assert.equal(res.status, 0, `python-docx failed: ${res.stderr}`);
  return JSON.parse(res.stdout);
}

/** A tiny .docx built by hand, for focused cases. */
async function buildDocx(bodyXml, { rels = "", styles = null, overrides = "", files = {} } = {}) {
  const zip = new JSZip();
  for (const [path, content] of Object.entries(files)) zip.file(path, content);
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${styles ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' : ""}${overrides}</Types>`,
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${styles ? '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' : ""}${rels}</Relationships>`,
  );
  if (styles) zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="${W}">${styles}</w:styles>`);
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`,
  );
  return zip.generateAsync({ type: "arraybuffer" });
}

const para = (text, rPr = "", pPr = "") =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

// ---------- detection ----------

describe("detection", () => {
  test("messy document: every rule it contains is found", async () => {
    const { report } = await open("messy");
    const expected = {
      "doc-title": 1, "doc-language": 1, "image-alt": 2, "no-headings": 1, "fake-heading": 4,
      "table-header": 1, "table-merged": 1, "link-text": 2, "contrast": 1, "empty-paragraphs": 1,
      "manual-list": 1, "small-text": 1, "floating-object": 2, "heading-skip": 0,
    };
    for (const [rule, n] of Object.entries(expected)) assert.equal(rules(report, rule).length, n, `rule ${rule}`);
    assert.equal(report.title, "");
    assert.equal(report.language, "");
    assert.ok(report.score < 30, `messy score ${report.score}`);
  });

  test("issues are complete and refer to real items", async () => {
    const { report } = await open("messy");
    const ids = new Set();
    const refIds = new Set([...report.images, ...report.links, ...report.headingCandidates].map((x) => x.id));
    for (const i of report.issues) {
      assert.ok(!ids.has(i.id), `duplicate id ${i.id}`);
      ids.add(i.id);
      assert.ok(i.title && i.detail && i.wcag, `issue ${i.id} has text`);
      assert.ok(["auto", "input", "manual"].includes(i.fix));
      if (i.refId) assert.ok(refIds.has(i.refId), `refId ${i.refId} exists`);
      if (!["doc-title", "doc-language", "no-headings"].includes(i.rule)) assert.match(i.where ?? "", /^(Paragraph|Table|Header|Footer) /);
    }
    for (const r of ["image-alt", "link-text", "fake-heading"]) {
      assert.ok(rules(report, r).every((i) => i.refId), `${r} issues carry refId`);
    }
  });

  test("messy document: items, suggestions and stats", async () => {
    const { report } = await open("messy");
    assert.equal(report.images.length, 2);
    assert.ok(report.images.every((i) => i.alt === "" && !i.decorative && i.thumbnail === undefined));
    assert.equal(report.images[0].context, "Figure 1 shows the structure of a plant cell.");
    const [click, bare] = report.links;
    assert.equal(click.text, "click here");
    assert.ok(click.weak);
    assert.equal(click.suggestion, "See the exam timetable");
    assert.ok(bare.weak);
    assert.equal(bare.suggestion, "Biology (bbc.co.uk)");
    assert.deepEqual(
      report.headingCandidates.map((h) => [h.text, h.currentLevel, h.suggestedLevel]),
      [["Year 9 Science Handbook", 0, 1], ["Course objectives", 0, 2], ["Assessment", 0, 2], ["Equipment", 0, 3]],
    );
    assert.equal(report.stats.images, 2);
    assert.equal(report.stats.tables, 2);
    assert.equal(report.stats.links, 2);
    assert.equal(report.stats.headings, 0);
    assert.ok(report.stats.words >= 300);
    assert.match(rules(report, "contrast")[0].detail, /#AAAAAA.*2\.3:1.*4\.5:1/);
  });

  test("clean document scores >= 95 with no errors", async () => {
    const { report } = await open("clean");
    assert.ok(report.score >= 95, `score ${report.score}: ${report.issues.map((i) => i.rule).join(", ")}`);
    assert.equal(report.issues.filter((i) => i.severity === "error").length, 0);
    assert.equal(report.title, "Year 9 Science Handbook");
    assert.equal(report.language, "en-US");
    assert.equal(report.stats.headings, 4); // Title + 3 headings
  });

  test("heading skips, localised heading style ids, language from the Normal style", async () => {
    const { report } = await open("skips");
    const skips = rules(report, "heading-skip");
    assert.equal(skips.length, 1);
    assert.match(skips[0].where, /Details jump straight/);
    const cand = report.headingCandidates.find((h) => h.id === skips[0].refId);
    assert.equal(cand.currentLevel, 3);
    assert.equal(cand.suggestedLevel, 2);
    assert.equal(report.stats.headings, 3, "headings found by style name despite ids like 'berschrift1'");
    assert.equal(rules(report, "no-headings").length, 0);
    assert.equal(report.language, "en-GB");
    assert.equal(rules(report, "doc-language").length, 0);
  });

  test("document without core.xml: no title reported, nothing crashes", async () => {
    const { report } = await open("nocore");
    assert.equal(report.title, "");
    assert.equal(rules(report, "doc-title").length, 1);
  });

  test("hyperlink fields (complex and simple) are checked like links", async () => {
    const body =
      `<w:p><w:r><w:t xml:space="preserve">Reports are online, </w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK "https://example.org/reports/annual-report" </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>read more</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:t>.</w:t></w:r></w:p>` +
      `<w:p><w:fldSimple w:instr=" HYPERLINK &quot;https://www.example.org/term-dates&quot; "><w:r><w:t>www.example.org/term-dates</w:t></w:r></w:fldSimple></w:p>`;
    const s = await openDocx(await buildDocx(body), "fields.docx");
    assert.equal(s.report.links.length, 2);
    assert.ok(s.report.links.every((l) => l.weak));
    assert.equal(s.report.links[0].url, "https://example.org/reports/annual-report");
    assert.equal(s.report.links[1].suggestion, "Term dates (example.org)");
    const res = await s.applyFixes({ links: { "link-1": "Annual report 2024", "link-2": "Term dates" } });
    assert.equal(res.after.links.filter((l) => l.weak).length, 0);
    assert.deepEqual(res.after.links.map((l) => l.text), ["Annual report 2024", "Term dates"]);
    const doc = (await parseAllParts(await blobBytes(res.blob))).get("word/document.xml");
    assert.equal(elementsNS(doc, "fldChar").length, 3, "field structure kept");
    assert.equal(elementsNS(doc, "instrText").length, 1);
  });

  test("contrast: shading, highlight, large-text threshold, table styles", async () => {
    const body =
      para("Grey on light grey shading.", '<w:color w:val="777777"/>', '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/>') +
      para("Black on dark blue highlight.", '<w:color w:val="000000"/><w:highlight w:val="darkBlue"/>') +
      para("Large grey heading-sized text", '<w:color w:val="949494"/><w:sz w:val="36"/>') +
      para("Small grey text at the same colour", '<w:color w:val="949494"/>') +
      `<w:tbl><w:tblPr><w:tblStyle w:val="Dark"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>` +
      `<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>${para("White text on the style's dark header", '<w:color w:val="FFFFFF"/>')}</w:tc></w:tr>` +
      `<w:tr><w:tc>${para("Body cell")}</w:tc></w:tr></w:tbl>` + para("End");
    const styles =
      `<w:style w:type="table" w:styleId="Dark"><w:name w:val="Dark Table"/><w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr></w:tblStylePr></w:style>`;
    const s = await openDocx(await buildDocx(body, { styles }), "contrast.docx");
    const hits = rules(s.report, "contrast");
    const text = hits.map((h) => h.detail).join("\n");
    assert.equal(hits.length, 3, text);
    assert.match(text, /#777777 on a #D9D9D9/);
    assert.match(text, /black on a #000080/);
    assert.match(text, /#949494 on a white.*4\.5:1/);
    assert.doesNotMatch(text, /at least 3:1/, "18 pt text at 3.0:1 passes the large-text rule");
    assert.doesNotMatch(text, /white on/, "white text on a table-style header is not flagged");
    const res = await s.applyFixes({ contrast: true });
    assert.equal(rules(res.after, "contrast").length, 0);
    assert.ok(res.changes.some((c) => c.startsWith("Lightened")), "dark highlight -> lighter text");
  });

  test("heading candidates: deep headings kept, empty links fixable", async () => {
    const styles =
      [1, 2, 3, 4].map((n) => `<w:style w:type="paragraph" w:styleId="H${n}"><w:name w:val="heading ${n}"/><w:pPr><w:outlineLvl w:val="${n - 1}"/></w:pPr></w:style>`).join("") +
      '<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>';
    const body =
      ["H1", "H2", "H3", "H4"].map((st, i) => para(`Level ${i + 1} heading`, "", `<w:pStyle w:val="${st}"/>`) + para("Body text.")).join("") +
      '<w:p><w:hyperlink r:id="rIdX"/></w:p>';
    const s = await openDocx(
      await buildDocx(body, { styles, rels: '<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/rules" TargetMode="External"/>' }),
      "deep.docx",
    );
    assert.deepEqual(s.report.headingCandidates.map((h) => h.currentLevel), [1, 2, 3], "a correct Heading 4 isn't offered for flattening");
    assert.equal(rules(s.report, "heading-skip").length, 0);
    assert.equal(s.report.links[0].text, "");
    assert.ok(s.report.links[0].weak);
    const res = await s.applyFixes({ links: { "link-1": s.report.links[0].suggestion } });
    assert.equal(res.after.links[0].text, "Rules (example.org)");
    assert.equal(rules(res.after, "link-text").length, 0);
  });

  test("typed lists: bullets and numbers, but not decimals", async () => {
    const body = para("1. Mix the solution") + para("2. Heat it gently") + para("1.5 litres of water") + para("2.5 litres of milk") + para("End");
    const s = await openDocx(await buildDocx(body), "lists.docx");
    const lists = rules(s.report, "manual-list");
    assert.equal(lists.length, 1);
    assert.match(lists[0].detail, /2 lines/);
  });

  test("blank paragraphs: balanced bookmarks are removable, section breaks are not", async () => {
    const body =
      para("Before") +
      `<w:p><w:bookmarkStart w:id="0" w:name="_GoBack"/><w:bookmarkEnd w:id="0"/></w:p><w:p/><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p/>` +
      para("After");
    const s = await openDocx(await buildDocx(body), "blank.docx");
    assert.equal(rules(s.report, "empty-paragraphs").length, 1);
    const res = await s.applyFixes({ emptyParagraphs: true });
    const doc = (await parseAllParts(await blobBytes(res.blob))).get("word/document.xml");
    assert.equal(elementsNS(doc, "p").length, 5, "one blank removed, section-break paragraph kept");
    assert.equal(elementsNS(doc, "sectPr").length, 2);
  });

  test("not a .docx: friendly errors", async () => {
    const cases = [
      [new Uint8Array([1, 2, 3, 4, 5]), /isn't a Word document/],
      [new TextEncoder().encode("%PDF-1.7 ..."), /PDF/],
      [new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), /older Word file/],
      [new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0]), /damaged/],
    ];
    for (const [bytes, msg] of cases) await assert.rejects(openDocx(bytes.buffer, "x.docx"), msg);
    const zip = new JSZip();
    zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
    zip.file("xl/workbook.xml", "<workbook/>");
    await assert.rejects(openDocx(await zip.generateAsync({ type: "arraybuffer" }), "x.docx"), /isn't a Word document/);
  });
});

describe("parts and browser behaviour", () => {
  test("links and pictures in headers and footers are checked and fixed", async () => {
    const header =
      `<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
      `<w:p><w:hyperlink r:id="rIdL"><w:r><w:t>www.example-school.org</w:t></w:r></w:hyperlink></w:p></w:hdr>`;
    const buf = await buildDocx(para("Body text") + para("More body text"), {
      rels:
        '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      overrides: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      files: {
        "word/header1.xml": header,
        "word/_rels/header1.xml.rels":
          '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://www.example-school.org/" TargetMode="External"/></Relationships>',
      },
    });
    const s = await openDocx(buf, "header.docx");
    const issue = rules(s.report, "link-text")[0];
    assert.match(issue.where, /^Header: link "www\.example-school\.org"/);
    assert.equal(s.report.links[0].suggestion, "example-school.org website");
    const res = await s.applyFixes({ links: { "link-1": s.report.links[0].suggestion } });
    assert.equal(rules(res.after, "link-text").length, 0);
    const hdr = (await parseAllParts(await blobBytes(res.blob))).get("word/header1.xml");
    assert.equal(elementsNS(hdr, "t")[0].textContent, "example-school.org website");
  });

  test("thumbnails are made in the browser only", async () => {
    const hadWindow = "window" in globalThis;
    const hadDocument = "document" in globalThis;
    globalThis.window = globalThis.window ?? {};
    globalThis.document = globalThis.document ?? {};
    try {
      const { report } = await open("messy");
      assert.ok(report.images.every((i) => /^data:image\/png;base64,[A-Za-z0-9+/=]+$/.test(i.thumbnail ?? "")));
    } finally {
      if (!hadWindow) delete globalThis.window;
      if (!hadDocument) delete globalThis.document;
    }
    const { report } = await open("messy");
    assert.ok(report.images.every((i) => i.thumbnail === undefined));
  });

  test("contrast stays fixed when a heading change makes text smaller", async () => {
    // 14 pt bold only needs 3:1; as a Heading 2 (13 pt, not bold) it needs 4.5:1.
    const body = para("Safety rules", '<w:b/><w:color w:val="949494"/><w:sz w:val="28"/>') + para("Wear goggles at all times during experiments.");
    const s = await openDocx(await buildDocx(body), "shrink.docx");
    assert.equal(rules(s.report, "contrast").length, 0);
    const res = await s.applyFixes({ headings: { "h-1": 2 }, contrast: true });
    assert.equal(res.after.stats.headings, 1);
    assert.equal(rules(res.after, "contrast").length, 0);
  });
});

// ---------- fixing ----------

describe("fixing", () => {
  test("fixes clear every fixable issue on the messy document", async () => {
    const s = await open("messy");
    const res = await s.applyFixes(fullPlan(s.report));
    assert.equal(res.before, s.report);
    const fixable = ["doc-title", "doc-language", "image-alt", "no-headings", "fake-heading", "heading-skip", "table-header", "contrast", "link-text", "empty-paragraphs"];
    for (const r of fixable) assert.equal(rules(res.after, r).length, 0, `${r} fixed`);
    for (const r of ["table-merged", "manual-list", "floating-object", "small-text"]) {
      assert.ok(rules(res.after, r).length > 0, `${r} needs manual work and remains`);
    }
    assert.equal(res.after.title, "Year 9 Science Handbook");
    assert.equal(res.after.language, "en-GB");
    assert.equal(res.after.images[1].decorative, true);
    assert.equal(res.after.images[0].alt, "Diagram of a plant cell");
    assert.equal(res.after.stats.headings, 4);
    assert.ok(res.after.score >= 85, `after score ${res.after.score}`);
    assert.ok(res.changes.length >= 8, res.changes.join("\n"));
    assert.equal(res.blob.type, "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  });

  test("fixed file is valid: every part parses, python-docx opens it", async () => {
    const s = await open("messy");
    const res = await s.applyFixes(fullPlan(s.report));
    const bytes = await blobBytes(res.blob);
    const parts = await parseAllParts(bytes); // throws on any XML error
    assert.ok(parts.has("word/document.xml") && parts.has("word/styles.xml"));
    const py = pythonDocx(bytes);
    assert.equal(py.title, "Year 9 Science Handbook");
    assert.deepEqual(py.headings, ["Heading 1", "Heading 2", "Heading 2", "Heading 3"]);
    assert.equal(py.tables, 2);
  });

  test("new elements are in OOXML schema order (rPr, pPr, trPr, style)", async () => {
    const s = await open("messy");
    const res = await s.applyFixes(fullPlan(s.report));
    const parts = await parseAllParts(await blobBytes(res.blob));
    let checked = 0;
    for (const path of ["word/document.xml", "word/styles.xml"]) {
      const doc = parts.get(path);
      for (const [local, order] of [["rPr", ORDER.rPr], ["pPr", ORDER.pPr], ["trPr", ORDER.trPr], ["style", ORDER.style]]) {
        for (const el of elementsNS(doc, local)) {
          const idx = childNames(el).filter((c) => c.namespaceURI === W && order.includes(c.localName)).map((c) => order.indexOf(c.localName));
          assert.deepEqual(idx, [...idx].sort((a, b) => a - b), `${path} ${local} children out of order`);
          checked++;
        }
      }
    }
    assert.ok(checked > 20);
    const styles = parts.get("word/styles.xml");
    const rPrDefault = elementsNS(styles, "rPrDefault")[0];
    const names = childNames(childNames(rPrDefault)[0]).map((c) => c.localName);
    assert.equal(names[names.length - 1], "lang", "w:lang after sz in docDefaults");
  });

  test("headings: missing heading styles are created; direct bold/size removed", async () => {
    const s = await open("messy");
    const res = await s.applyFixes({ headings: { "h-1": 1, "h-2": 2, "h-4": 3 } });
    const parts = await parseAllParts(await blobBytes(res.blob));
    const styles = elementsNS(parts.get("word/styles.xml"), "style");
    const named = (n) => styles.filter((st) => elementsNS(st, "name")[0]?.getAttributeNS(W, "val") === n);
    for (const n of ["heading 1", "heading 2", "heading 3"]) assert.equal(named(n).length, 1, n);
    const doc = parts.get("word/document.xml");
    const first = elementsNS(doc, "p")[0];
    assert.equal(elementsNS(first, "pStyle")[0].getAttributeNS(W, "val"), "Heading1");
    assert.equal(elementsNS(first, "b").length + elementsNS(first, "sz").length, 0);
    assert.equal(rules(res.after, "fake-heading").length, 1, "only the unconfirmed one is left");
  });

  test("existing heading can be re-levelled or turned back into body text", async () => {
    const s = await open("skips");
    const relevel = await s.applyFixes({ headings: { "h-2": 2 } });
    assert.equal(rules(relevel.after, "heading-skip").length, 0);
    const demote = await s.applyFixes({ headings: { "h-2": 0 } });
    assert.equal(demote.after.stats.headings, 2);
    assert.equal(rules(demote.after, "heading-skip").length, 0);
  });

  test("missing core.xml is created and registered", async () => {
    const s = await open("nocore");
    const res = await s.applyFixes({ title: "Science Handbook" });
    const bytes = await blobBytes(res.blob);
    const parts = await parseAllParts(bytes);
    assert.ok(parts.has("docProps/core.xml"));
    const ct = parts.get("[Content_Types].xml").documentElement;
    assert.ok(Array.from(ct.getElementsByTagName("Override")).some((o) => o.getAttribute("PartName") === "/docProps/core.xml"));
    const rels = parts.get("_rels/.rels").documentElement;
    assert.ok(Array.from(rels.getElementsByTagName("Relationship")).some((r) => r.getAttribute("Target") === "docProps/core.xml" && /core-properties$/.test(r.getAttribute("Type"))));
    assert.equal(res.after.title, "Science Handbook");
    assert.equal(pythonDocx(bytes).title, "Science Handbook");
  });

  test("missing styles.xml is created for language and heading fixes", async () => {
    const body = para("Unit 1: Forces", "<w:b/><w:sz w:val=\"32\"/>") + para("Forces push or pull objects and change how they move.");
    const s = await openDocx(await buildDocx(body), "nostyles.docx");
    assert.equal(rules(s.report, "doc-language").length, 1);
    const res = await s.applyFixes({ language: "en-US", headings: { "h-1": 1 }, title: "Forces" });
    assert.equal(res.after.language, "en-US");
    assert.equal(res.after.stats.headings, 1);
    assert.equal(res.after.issues.filter((i) => i.severity === "error").length, 0);
    const bytes = await blobBytes(res.blob);
    const parts = await parseAllParts(bytes);
    assert.ok(parts.has("word/styles.xml"));
    assert.equal(pythonDocx(bytes).headings[0], "Heading 1");
  });

  test("invalid or empty plan values change nothing", async () => {
    const s = await open("clean");
    const res = await s.applyFixes({ title: "  ", images: { "img-1": { alt: "", decorative: false }, "nope": { alt: "x", decorative: false } }, links: { "link-9": "x" } });
    assert.deepEqual(res.changes, []);
    assert.deepEqual(await blobBytes(res.blob), new Uint8Array(fixture("clean")), "unchanged file returned as-is");
    const bad = await s.applyFixes({ language: "not a language!" });
    assert.match(bad.changes[0], /not changed/);
  });
});

// ---------- idempotence ----------

describe("idempotence", () => {
  test("applying the same plan twice from one session gives the same document", async () => {
    const s = await open("messy");
    const plan = fullPlan(s.report);
    const a = await parseAllParts(await blobBytes((await s.applyFixes(plan)).blob));
    const b = await parseAllParts(await blobBytes((await s.applyFixes(plan)).blob));
    const ser = new XMLSerializer();
    for (const p of ["word/document.xml", "word/styles.xml", "docProps/core.xml"]) {
      assert.equal(ser.serializeToString(a.get(p)), ser.serializeToString(b.get(p)), p);
    }
  });

  test("fixing the fixed file again duplicates nothing", async () => {
    const s1 = await open("messy");
    const first = await s1.applyFixes(fullPlan(s1.report));
    const bytes1 = await blobBytes(first.blob);
    const s2 = await openDocx(bytes1.buffer, "messy-fixed.docx");
    const again = await s2.applyFixes({
      ...fullPlan(s2.report),
      images: { "img-1": { alt: "Diagram of a plant cell", decorative: false }, "img-2": { alt: "", decorative: true } },
      links: Object.fromEntries(s2.report.links.map((l) => [l.id, l.text])),
    });
    assert.deepEqual(again.changes, [], "nothing left to change");
    // Force the writers to run on already-fixed content, then count elements.
    const s3 = await openDocx(bytes1.buffer, "messy-fixed.docx");
    const forced = await s3.applyFixes({ language: "en-US", images: { "img-2": { alt: "", decorative: true } }, tableHeaders: true });
    const parts = await parseAllParts(await blobBytes(forced.blob));
    const doc = parts.get("word/document.xml");
    for (const tr of elementsNS(doc, "tr")) {
      assert.ok(elementsNS(tr, "tblHeader").length <= 1);
      assert.ok(elementsNS(tr, "trPr").length <= 1);
    }
    const styles = parts.get("word/styles.xml");
    assert.equal(elementsNS(elementsNS(styles, "docDefaults")[0], "lang").length, 1);
    assert.equal(elementsNS(styles, "docDefaults").length, 1);
    const names = elementsNS(styles, "style").map((st) => elementsNS(st, "name")[0]?.getAttributeNS(W, "val"));
    for (const n of ["heading 1", "heading 2", "heading 3"]) assert.equal(names.filter((x) => x === n).length, 1, n);
    assert.equal(doc.getElementsByTagNameNS("http://schemas.microsoft.com/office/drawing/2017/decorative", "decorative").length, 1);
    assert.equal(forced.after.language, "en-US");
  });

  test("decorative -> alt text removes the decorative flag", async () => {
    const s1 = await open("messy");
    const bytes1 = await blobBytes((await s1.applyFixes(fullPlan(s1.report))).blob);
    const s2 = await openDocx(bytes1.buffer, "messy-fixed.docx");
    assert.equal(s2.report.images[1].decorative, true);
    const res = await s2.applyFixes({ images: { "img-2": { alt: "Blue square logo", decorative: false } } });
    assert.equal(res.after.images[1].decorative, false);
    assert.equal(res.after.images[1].alt, "Blue square logo");
    const doc = (await parseAllParts(await blobBytes(res.blob))).get("word/document.xml");
    assert.equal(doc.getElementsByTagNameNS("http://schemas.microsoft.com/office/drawing/2017/decorative", "decorative").length, 0);
  });
});

// ---------- units ----------

describe("units", () => {
  test("contrast fix keeps the hue and just passes", () => {
    for (const [hex, req] of [["AAAAAA", 4.5], ["FF9900", 4.5], ["66CCFF", 3], ["E06666", 4.5]]) {
      const fg = parseHex(hex);
      const fixed = fixContrast(fg, [255, 255, 255], req);
      const ratio = contrastRatio(fixed, [255, 255, 255]);
      assert.ok(ratio >= req, `${hex} -> ${toHex(fixed)} = ${ratio}`);
      assert.ok(ratio < req + 0.3, `${hex} -> ${toHex(fixed)} is the nearest passing shade (${ratio})`);
    }
    assert.equal(toHex(fixContrast(parseHex("AAAAAA"), [255, 255, 255], 4.5)), "767676");
    const orange = fixContrast(parseHex("FF9900"), [255, 255, 255], 4.5);
    assert.ok(orange[0] > orange[1] && orange[1] > orange[2], "still orange");
  });

  test("link text helpers", () => {
    assert.ok(isWeakLinkText("Click here!"));
    assert.ok(isWeakLinkText("www.example.com/page"));
    assert.ok(isWeakLinkText("https://example.com"));
    assert.ok(!isWeakLinkText("office@example.org"));
    assert.ok(!isWeakLinkText("Exam timetable"));
    assert.equal(nameFromUrl("https://www.gov.uk/school-attendance-absence"), "School attendance absence (gov.uk)");
    assert.equal(nameFromUrl("https://example.edu/files/Year-9-handbook.pdf"), "Year 9 handbook (PDF, example.edu)");
    assert.equal(nameFromUrl("https://www.youtube.com/watch?v=abc"), "YouTube video");
    assert.equal(nameFromUrl("https://docs.google.com/document/d/1AbCdEfGhIjKlMnOp/edit"), "Google Doc");
    assert.equal(nameFromUrl("https://www.nasa.gov/"), "nasa.gov website");
    assert.equal(nameFromSentence("Please click here to download the trip consent form.", "click here"), "Download the trip consent form");
    assert.equal(nameFromSentence("Term starts soon. For the full reading list, see here. Thanks.", "here"), "The full reading list");
  });
});

// ---------- packaging ----------

describe("packaging", () => {
  test("engine bundles for the browser with no Node built-ins", async () => {
    const esbuild = await import("esbuild");
    const out = await esbuild.build({
      entryPoints: [join(HERE, "..", "src", "engine", "docx.ts")],
      bundle: true,
      format: "esm",
      platform: "browser",
      write: false,
      metafile: true,
      logLevel: "silent",
    });
    const inputs = Object.keys(out.metafile.inputs);
    assert.ok(!inputs.some((i) => i.startsWith("node:") || /^(fs|path|stream|buffer|crypto)$/.test(i)), inputs.join(", "));
    assert.doesNotMatch(out.outputFiles[0].text, /require\(["'](fs|path|stream|buffer|crypto|node:)/);
  });

  test("LibreOffice can open the fixed file (skipped if not installed)", async (t) => {
    const which = spawnSync("sh", ["-c", "command -v soffice"], { encoding: "utf8" });
    if (which.status !== 0) return t.skip("soffice not installed");
    const s = await open("messy");
    const res = await s.applyFixes(fullPlan(s.report));
    const file = join(TMP, "messy-fixed.docx");
    writeFileSync(file, await blobBytes(res.blob));
    const conv = spawnSync("soffice", ["--headless", "--convert-to", "txt:Text", "--outdir", TMP, file], { encoding: "utf8", timeout: 120000 });
    assert.equal(conv.status, 0, conv.stderr);
    const text = readFileSync(join(TMP, "messy-fixed.txt"), "utf8");
    assert.match(text, /See the exam timetable/);
    assert.match(text, /Year 9 Science Handbook/);
  });
});
