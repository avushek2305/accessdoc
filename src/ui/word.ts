// Word accessibility checker + fixer page.
import { openDocx } from "../engine/docx";
import type { DocReport, DocxSession, FixPlan, Issue } from "../engine/types";
import { $, esc, dropZone, download, scoreClass, track, fixesUsedToday, countFix, FREE_FIXES_PER_DAY, BASE } from "./common";

const LANGS: [string, string][] = [
  ["en-US", "English (United States)"], ["en-GB", "English (United Kingdom)"], ["es-US", "Spanish (United States)"],
  ["es-ES", "Spanish (Spain)"], ["fr-FR", "French"], ["fr-CA", "French (Canada)"], ["de-DE", "German"],
  ["it-IT", "Italian"], ["pt-BR", "Portuguese (Brazil)"], ["nl-NL", "Dutch"], ["zh-CN", "Chinese (Simplified)"],
  ["vi-VN", "Vietnamese"], ["ko-KR", "Korean"], ["ar-SA", "Arabic"], ["hi-IN", "Hindi"], ["ja-JP", "Japanese"],
];
const SEV_LABEL = { error: "Must fix", warning: "Should fix", tip: "Tip" } as const;

let session: DocxSession | null = null;
let fileName = "document.docx";

const status = (msg: string) => { $("#status").textContent = msg; };

function issueHtml(i: Issue) {
  return `<li class="issue ${i.severity}"><div class="h"><span class="t">${esc(i.title)}</span><span class="pill ${i.severity}">${SEV_LABEL[i.severity]}</span></div>
  <p>${esc(i.detail)}</p>${i.where ? `<p class="w">${esc(i.where)}</p>` : ""}<p class="w">WCAG ${esc(i.wcag)} · ${i.fix === "auto" ? "Fixed automatically" : i.fix === "input" ? "You add the text below" : "Fix by hand (see tip)"}</p></li>`;
}

function reportHtml(r: DocReport) {
  const order = { error: 0, warning: 1, tip: 2 };
  const issues = [...r.issues].sort((a, b) => order[a.severity] - order[b.severity]);
  const counts = { error: 0, warning: 0, tip: 0 };
  issues.forEach(i => counts[i.severity]++);
  return `<div class="scorebox ${scoreClass(r.score)}"><div class="num">${r.score}</div><div class="lbl">Accessibility score out of 100</div>
    <ul class="stats"><li>${counts.error} must fix</li><li>${counts.warning} should fix</li><li>${r.stats.images} images</li><li>${r.stats.tables} tables</li><li>${r.stats.links} links</li><li>${r.stats.headings} headings</li></ul></div>
    <div><h2 style="font-size:26px">${issues.length ? `${issues.length} problem${issues.length > 1 ? "s" : ""} found in ${esc(r.fileName)}` : `No problems found in ${esc(r.fileName)}`}</h2>
    ${issues.length ? `<ul class="issues">${issues.map(issueHtml).join("")}</ul>` : `<p>This file passes every check we run. Keep it that way by using Word's built-in heading styles and adding alt text to every picture.</p>`}</div>`;
}

function fixerHtml(r: DocReport) {
  const has = (rule: string) => r.issues.some(i => i.rule === rule);
  const langOpts = LANGS.map(([v, l]) => `<option value="${v}"${(r.language || "en-US") === v ? " selected" : ""}>${l}</option>`).join("");
  const imgs = r.images.filter(im => !im.alt && !im.decorative);
  const links = r.links.filter(l => l.weak);
  const heads = r.headingCandidates.filter(h => h.currentLevel === 0);
  const used = fixesUsedToday();
  return `<form class="fixer" id="fixForm" novalidate>
  <h2 style="font-size:28px">Fix it</h2>
  <p>Review the fixes below, then download the corrected file. Your original file is not changed.</p>
  <fieldset><legend>Document basics</legend>
    <div class="field"><label for="fx-title">Document title</label><input type="text" id="fx-title" value="${esc(r.title || r.headingCandidates[0]?.text || fileName.replace(/\.docx$/i, ""))}" aria-describedby="fx-title-h"><span id="fx-title-h" class="note">Screen readers announce this title first. Use a clear name like "Fall 2026 Syllabus: Biology 101".</span></div>
    <div class="field"><label for="fx-lang">Main language</label><select id="fx-lang">${langOpts}</select></div>
  </fieldset>
  ${imgs.length ? `<fieldset><legend>Describe ${imgs.length} image${imgs.length > 1 ? "s" : ""}</legend>
    <p class="note">Write what the image shows and why it matters, in one or two sentences. If it is only decoration, tick "Decorative".</p>
    ${imgs.map((im, n) => `<div class="img-item">${im.thumbnail ? `<img src="${esc(im.thumbnail)}" alt="">` : `<div class="ph">Image ${n + 1}</div>`}
      <div><div class="field"><label for="alt-${esc(im.id)}">Alt text for image ${n + 1}</label><textarea id="alt-${esc(im.id)}" data-img="${esc(im.id)}" maxlength="250" placeholder="For example: Bar chart showing enrolment rising from 1,200 in 2022 to 1,650 in 2026."></textarea></div>
      ${im.context ? `<p class="ctx">Text near this image: "${esc(im.context.slice(0, 160))}"</p>` : ""}
      <label class="check"><input type="checkbox" data-deco="${esc(im.id)}"> <span>Decorative (no description needed)</span></label></div></div>`).join("")}
  </fieldset>` : ""}
  ${heads.length ? `<fieldset><legend>Turn bold text into real headings</legend>
    <p class="note">These lines look like headings but are plain bold text, so screen reader users cannot jump between sections.</p>
    ${heads.map(h => `<div class="list-item"><label class="lab" for="hd-${esc(h.id)}">"${esc(h.text.slice(0, 90))}"</label>
      <select id="hd-${esc(h.id)}" data-head="${esc(h.id)}"><option value="0">Leave as normal text</option>${[1, 2, 3].map(l => `<option value="${l}"${l === h.suggestedLevel ? " selected" : ""}>Heading ${l}</option>`).join("")}</select></div>`).join("")}
  </fieldset>` : ""}
  ${links.length ? `<fieldset><legend>Make link text meaningful</legend>
    <p class="note">"Click here" and bare web addresses do not say where a link goes.</p>
    ${links.map(l => `<div class="list-item"><label class="lab" for="ln-${esc(l.id)}">Link to ${esc(l.url.slice(0, 80))}</label>
      <input type="text" id="ln-${esc(l.id)}" data-link="${esc(l.id)}" value="${esc(l.suggestion || l.text)}"><span class="note">Currently: "${esc(l.text.slice(0, 80))}"</span></div>`).join("")}
  </fieldset>` : ""}
  <fieldset><legend>Automatic fixes</legend>
    <label class="check"><input type="checkbox" id="fx-tables" ${has("table-header") ? "checked" : "disabled"}> <span>Mark the first row of each table as a header row${has("table-header") ? "" : " (nothing to fix)"}</span></label>
    <label class="check"><input type="checkbox" id="fx-contrast" ${has("contrast") ? "checked" : "disabled"}> <span>Darken low-contrast text so it is easy to read${has("contrast") ? "" : " (nothing to fix)"}</span></label>
    <label class="check"><input type="checkbox" id="fx-empty" ${has("empty-paragraphs") ? "checked" : "disabled"}> <span>Remove extra blank lines used for spacing${has("empty-paragraphs") ? "" : " (nothing to fix)"}</span></label>
  </fieldset>
  <button class="btn" type="submit" id="fixBtn">Fix and download</button>
  <p class="note" style="margin-top:10px">Free plan: ${Math.max(0, FREE_FIXES_PER_DAY - used)} of ${FREE_FIXES_PER_DAY} fixes left today. Checking is always free.</p>
  <div id="fixOut" aria-live="polite"></div>
  </form>`;
}

function collectPlan(): FixPlan {
  const plan: FixPlan = { images: {}, links: {}, headings: {} };
  plan.title = ($<HTMLInputElement>("#fx-title").value || "").trim() || undefined;
  plan.language = $<HTMLSelectElement>("#fx-lang").value;
  document.querySelectorAll<HTMLTextAreaElement>("textarea[data-img]").forEach(t => {
    const id = t.dataset.img!, deco = (document.querySelector(`input[data-deco="${CSS.escape(id)}"]`) as HTMLInputElement)?.checked;
    const alt = t.value.trim();
    if (deco) plan.images![id] = { alt: "", decorative: true };
    else if (alt) plan.images![id] = { alt, decorative: false };
  });
  document.querySelectorAll<HTMLInputElement>("input[data-link]").forEach(i => { const v = i.value.trim(); if (v) plan.links![i.dataset.link!] = v; });
  document.querySelectorAll<HTMLSelectElement>("select[data-head]").forEach(s => { const v = +s.value; if (v) plan.headings![s.dataset.head!] = v; });
  plan.tableHeaders = $<HTMLInputElement>("#fx-tables").checked;
  plan.contrast = $<HTMLInputElement>("#fx-contrast").checked;
  plan.emptyParagraphs = $<HTMLInputElement>("#fx-empty").checked;
  return plan;
}

/** A standalone HTML compliance report the user can keep or print to PDF. */
function reportFile(before: DocReport, after: DocReport, changes: string[]) {
  const rows = after.issues.map(i => `<tr><td>${esc(i.title)}</td><td>${esc(i.wcag)}</td><td>${SEV_LABEL[i.severity]}</td><td>${esc(i.where || "")}</td></tr>`).join("");
  const html = `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><title>Accessibility report: ${esc(after.fileName)}</title>
<style>body{font:16px/1.5 system-ui,sans-serif;max-width:860px;margin:40px auto;padding:0 20px;color:#14212b}h1{font-size:28px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #ccd5db;padding:8px;text-align:left;vertical-align:top}th{background:#f3f6f8}.s{font-size:44px;font-weight:800}</style></head><body>
<h1>Accessibility report: ${esc(after.fileName)}</h1>
<p>Checked against WCAG 2.1 Level AA document criteria by AccessDoc on ${new Date(after.checkedAt).toLocaleString()}.</p>
<p>Score before: <b>${before.score}</b> · Score after: <span class="s">${after.score}</span> / 100</p>
<h2>Changes made</h2><ul>${changes.map(c => `<li>${esc(c)}</li>`).join("") || "<li>None</li>"}</ul>
<h2>Remaining items</h2>${after.issues.length ? `<table><thead><tr><th>Problem</th><th>WCAG</th><th>Priority</th><th>Where</th></tr></thead><tbody>${rows}</tbody></table>` : "<p>No remaining problems found by automated checks.</p>"}
<h2>What automated checks cannot confirm</h2><ul><li>That alt text accurately describes each image.</li><li>That the reading order makes sense when read aloud.</li><li>That colour is not the only way information is shown.</li><li>That charts and complex images have a full text description where needed.</li></ul>
<p>Automated checks support, but do not replace, a human review. This report is not legal advice.</p></body></html>`;
  return new Blob([html], { type: "text/html" });
}

async function handleFile(f: File) {
  if (!/\.docx$/i.test(f.name)) { status("Please choose a Word .docx file. For PDFs, use the free PDF checker."); return; }
  if (f.size > 50 * 1024 * 1024) { status("That file is over 50 MB. Please try a smaller file."); return; }
  fileName = f.name;
  status(`Checking ${f.name}…`);
  $("#result").innerHTML = ""; $("#fixer").innerHTML = "";
  try {
    session = await openDocx(await f.arrayBuffer(), f.name);
    const r = session.report;
    $("#result").innerHTML = `<div class="result">${reportHtml(r)}</div>`;
    $("#fixer").innerHTML = fixerHtml(r);
    status(`Done. Score ${r.score} out of 100, ${r.issues.length} problem${r.issues.length === 1 ? "" : "s"} found.`);
    track("word-check");
    $("#fixForm").addEventListener("submit", onFix);
    $("#result").scrollIntoView({ behavior: "smooth", block: "start" });
  } catch (e: any) {
    status(e?.message || "We could not read that file. Is it a valid Word document?");
  }
}

async function onFix(e: Event) {
  e.preventDefault();
  if (!session) return;
  const out = $("#fixOut");
  if (fixesUsedToday() >= FREE_FIXES_PER_DAY) {
    out.innerHTML = `<div class="limit">You have used today's ${FREE_FIXES_PER_DAY} free fixes. Checking stays free. <a href="${BASE}pricing/">Pro</a> removes the limit.</div>`;
    return;
  }
  const btn = $<HTMLButtonElement>("#fixBtn");
  btn.disabled = true; btn.textContent = "Fixing…";
  try {
    const res = await session.applyFixes(collectPlan());
    countFix(); track("word-fix");
    const outName = fileName.replace(/\.docx$/i, "") + " (accessible).docx";
    download(res.blob, outName);
    out.innerHTML = `<div class="changes"><b>Downloaded "${esc(outName)}". Score ${res.before.score} → ${res.after.score}.</b>
      <ul>${res.changes.map(c => `<li>${esc(c)}</li>`).join("")}</ul>
      ${res.after.issues.length ? `<p style="margin-top:10px">${res.after.issues.length} item${res.after.issues.length > 1 ? "s" : ""} still need a person's attention (listed in the report).</p>` : ""}
      <div class="actions"><button class="btn" type="button" id="dlAgain">Download fixed file again</button><button class="btn ghost" type="button" id="dlReport">Download compliance report</button></div>
      <p class="note">Next: in Word, choose File, Save As, PDF, and keep "Document structure tags for accessibility" ticked to get a tagged PDF.</p></div>`;
    $("#dlAgain").addEventListener("click", () => download(res.blob, outName));
    $("#dlReport").addEventListener("click", () => download(reportFile(res.before, res.after, res.changes), fileName.replace(/\.docx$/i, "") + " accessibility report.html"));
    $("#result").innerHTML = `<div class="result">${reportHtml(res.after)}</div>`;
  } catch (err: any) {
    out.innerHTML = `<div class="limit">${esc(err?.message || "Something went wrong while fixing this file.")}</div>`;
  } finally {
    btn.disabled = false; btn.textContent = "Fix and download";
  }
}

dropZone($("#drop"), $<HTMLInputElement>("#file"), handleFile);
