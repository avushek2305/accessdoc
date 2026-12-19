// Free PDF accessibility checker page.
import { checkPdf } from "../pdf/check";
import { $, esc, dropZone, scoreClass, track, BASE } from "./common";

const LABEL = { pass: "Pass", fail: "Fail", warn: "Check", info: "Info" } as const;
const status = (m: string) => { $("#status").textContent = m; };

async function handleFile(f: File) {
  if (!/\.pdf$/i.test(f.name)) { status("Please choose a PDF file. For Word files, use the Word checker."); return; }
  if (f.size > 100 * 1024 * 1024) { status("That file is over 100 MB. Please try a smaller file."); return; }
  status(`Checking ${f.name}…`);
  $("#result").innerHTML = "";
  try {
    const r = await checkPdf(await f.arrayBuffer(), f.name, {
      workerSrc: BASE + "assets/pdf.worker.min.mjs",
      onProgress: p => status(`Checking ${f.name}… ${Math.round(p * 100)}%`),
    });
    const order = { fail: 0, warn: 1, info: 2, pass: 3 };
    const checks = [...r.checks].sort((a, b) => order[a.status] - order[b.status]);
    const fails = checks.filter(c => c.status === "fail").length;
    $("#result").innerHTML = `<div class="result"><div class="scorebox ${scoreClass(r.score)}"><div class="num">${r.score}</div><div class="lbl">Accessibility score out of 100</div>
      <ul class="stats"><li>${r.pages} page${r.pages === 1 ? "" : "s"}</li><li>${fails} failed</li><li>Tagged: ${r.meta.tagged ? "yes" : "no"}</li><li>Language: ${esc(r.meta.language || "none")}</li></ul></div>
      <div><h2 style="font-size:26px">Results for ${esc(r.fileName)}</h2><ul class="issues">${checks.map(c => `<li class="issue ${c.status === "fail" ? "error" : c.status === "warn" ? "warning" : "tip"}">
      <div class="h"><span class="t">${esc(c.title)}</span><span class="pill ${c.status}">${LABEL[c.status]}</span></div><p>${esc(c.detail)}</p>
      ${c.status !== "pass" && c.howToFix ? `<p><b>How to fix:</b> ${esc(c.howToFix)}</p>` : ""}${c.wcag ? `<p class="w">WCAG ${esc(c.wcag)}</p>` : ""}</li>`).join("")}</ul>
      <div class="changes" style="background:var(--panel)"><b>Have the Word file this PDF came from?</b> Fix it with the <a href="${BASE}word-accessibility-checker/">Word accessibility fixer</a>, then save it again as a tagged PDF. It is usually faster than repairing the PDF.</div></div></div>`;
    status(`Done. Score ${r.score} out of 100.`);
    track("pdf-check");
  } catch (e: any) {
    status(e?.message || "We could not read that PDF. It may be damaged or password protected.");
  }
}

dropZone($("#drop"), $<HTMLInputElement>("#file"), handleFile);
