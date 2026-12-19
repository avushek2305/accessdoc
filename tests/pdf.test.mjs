// PDF checker tests. Run: node --import tsx --test tests/pdf.test.mjs
// Fixtures come from: python3 tests/make_pdf_fixtures.py
import { test } from "node:test";
import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { checkPdf, computeScore, ranges, PdfOpenError } from "../src/pdf/check.ts";

const dir = fileURLToPath(new URL("./fixtures/pdf/", import.meta.url));

function load(name) {
  const buf = readFileSync(dir + name);
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}
async function run(name, opts) {
  const report = await checkPdf(load(name), name, opts);
  const by = Object.fromEntries(report.checks.map((c) => [c.id, c]));
  return { report, by };
}

test("report shape: every check has plain text, a fix and a valid status", async () => {
  const { report } = await run("untagged.pdf");
  assert.equal(report.fileName, "untagged.pdf");
  assert.equal(report.checks.length, 10);
  for (const c of report.checks) {
    assert.ok(["pass", "fail", "warn", "info"].includes(c.status), c.id);
    assert.ok(c.title && c.detail && c.howToFix, c.id);
  }
  assert.ok(report.score >= 0 && report.score <= 100);
});

test("untagged PDF with no title/lang: tagged, title, language, alt, headings fail; bookmarks warn", async () => {
  const { report, by } = await run("untagged.pdf");
  assert.equal(report.pages, 12);
  assert.equal(report.meta.tagged, false);
  assert.equal(report.meta.title, "");
  assert.equal(report.meta.language, "");
  assert.match(report.meta.producer, /ReportLab/);
  assert.equal(by.tagged.status, "fail");
  assert.equal(by.tagged.wcag.startsWith("1.3.1"), true);
  assert.equal(by.title.status, "fail");
  assert.equal(by.language.status, "fail");
  assert.equal(by["scanned-text"].status, "pass");
  assert.equal(by["alt-text"].status, "fail");
  assert.match(by["alt-text"].detail, /page 2/);
  assert.equal(by.headings.status, "fail");
  assert.equal(by.bookmarks.status, "warn");
  assert.equal(by["form-fields"].status, "info");
  assert.equal(by.security.status, "pass");
  assert.equal(by.links.status, "info");
  assert.ok(report.score <= 49, `untagged score is capped, got ${report.score}`);
});

test("scanned pages are reported by page number", async () => {
  const { by, report } = await run("scanned.pdf");
  assert.equal(by["scanned-text"].status, "fail");
  assert.match(by["scanned-text"].detail, /2 of 3 pages/);
  assert.match(by["scanned-text"].detail, /pages 2–3/);
  assert.match(by["scanned-text"].howToFix, /OCR/);
  assert.ok(report.score <= 49);
});

test("tagged PDF: title, language, tags pass; figure without Alt is caught, artifact image ignored", async () => {
  const { report, by } = await run("tagged-minimal.pdf");
  assert.equal(report.meta.tagged, true);
  assert.equal(report.meta.title, "Annual Report 2026");
  assert.equal(report.meta.language, "en-US");
  assert.equal(by.tagged.status, "pass");
  assert.equal(by.title.status, "pass");
  assert.equal(by.language.status, "pass");
  assert.equal(by["alt-text"].status, "fail");
  assert.match(by["alt-text"].detail, /^1 image or figure has no alt text/);
  assert.match(by["alt-text"].detail, /1 has it/);
  assert.match(by["alt-text"].detail, /1 decorative image/);
  assert.equal(by.headings.status, "info"); // 1 page: not required
  assert.match(by.headings.detail, /Found 1/);
});

test("Word-style tagged export (LibreOffice) scores 100", { skip: !existsSync(dir + "word-tagged.pdf") && "no soffice fixture" }, async () => {
  const { report, by } = await run("word-tagged.pdf");
  assert.equal(report.pages > 9, true);
  for (const id of ["tagged", "title", "language", "scanned-text", "alt-text", "headings", "bookmarks", "security"]) {
    assert.equal(by[id].status, "pass", `${id}: ${by[id].detail}`);
  }
  assert.equal(report.score, 100);
});

test("form fields without a tooltip (TU) fail and are named; placeholder title fails", async () => {
  const { by } = await run("form.pdf");
  assert.equal(by["form-fields"].status, "fail");
  assert.match(by["form-fields"].detail, /1 of 2 form fields has no tooltip/);
  assert.match(by["form-fields"].detail, /"studentId"/);
  assert.doesNotMatch(by["form-fields"].detail, /fullName/);
  assert.equal(by.title.status, "fail");
  assert.match(by.title.detail, /placeholder/);
});

test("encryption that blocks assistive technology warns", async () => {
  const { by } = await run("locked.pdf");
  assert.equal(by.security.status, "warn");
  assert.equal(by["scanned-text"].status, "pass"); // still opens and extracts text
});

test("progress goes from 0 to 1 and the caller's buffer is not detached", async () => {
  const seen = [];
  const data = load("untagged.pdf");
  const size = data.byteLength;
  await checkPdf(data, "untagged.pdf", { onProgress: (p) => seen.push(p) });
  assert.equal(seen[0], 0);
  assert.equal(seen.at(-1), 1);
  for (let i = 1; i < seen.length; i++) assert.ok(seen[i] >= seen[i - 1]);
  assert.equal(data.byteLength, size);
});

test("non-PDF input throws PdfOpenError(invalid)", async () => {
  const bytes = new TextEncoder().encode("this is not a pdf");
  await assert.rejects(checkPdf(bytes.buffer, "x.pdf"), (e) => e instanceof PdfOpenError && e.code === "invalid");
});

test("score formula: weighted, info ignored, warn = half, untagged/scanned cap at 49", () => {
  const c = (id, status) => ({ id, status, title: "", detail: "", howToFix: "" });
  assert.equal(computeScore([c("tagged", "pass"), c("title", "pass"), c("links", "info")]), 100);
  // tagged 25 pass + title 10 warn + language 10 fail -> (25 + 5) / 45
  assert.equal(computeScore([c("tagged", "pass"), c("title", "warn"), c("language", "fail")]), 67);
  assert.equal(computeScore([c("tagged", "fail"), c("title", "pass"), c("language", "pass"), c("security", "pass"), c("scanned-text", "pass")]), 49);
  assert.equal(ranges([5, 1, 2, 3, 9, 10]), "1–3, 5, 9–10");
});

test("password-protected PDF throws PdfOpenError(password)", async () => {
  await assert.rejects(checkPdf(load("password.pdf"), "password.pdf"), (e) => e instanceof PdfOpenError && e.code === "password");
});
