// Small DOM helpers shared by the app pages.

/** Site base path ("/" or "/accessdoc/"), set on <html data-base> by the build. */
export const BASE = document.documentElement.dataset.base || "/";

export const $ = <T extends HTMLElement = HTMLElement>(sel: string, root: ParentNode = document) =>
  root.querySelector(sel) as T;

/** Escape text before it goes into an HTML string. */
export const esc = (s: unknown) =>
  String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]!));

/** Wire a drop zone + hidden file input. Calls onFile with the first file. */
export function dropZone(zone: HTMLElement, input: HTMLInputElement, onFile: (f: File) => void) {
  zone.addEventListener("click", () => input.click());
  zone.addEventListener("keydown", e => {
    if (e.key === "Enter" || e.key === " ") { e.preventDefault(); input.click(); }
  });
  input.addEventListener("change", () => { if (input.files?.[0]) onFile(input.files[0]); input.value = ""; });
  ["dragenter", "dragover"].forEach(t => zone.addEventListener(t, e => { e.preventDefault(); zone.classList.add("over"); }));
  ["dragleave", "drop"].forEach(t => zone.addEventListener(t, e => { e.preventDefault(); zone.classList.remove("over"); }));
  zone.addEventListener("drop", e => { const f = (e as DragEvent).dataTransfer?.files?.[0]; if (f) onFile(f); });
}

/** Trigger a download of a Blob. */
export function download(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

export function scoreClass(score: number) { return score >= 90 ? "good" : score >= 60 ? "mid" : "low"; }

/** Privacy-friendly, cookie-free event counter hook. No-op unless the site adds an analytics script. */
export function track(name: string) {
  try { (window as any).goatcounter?.count?.({ path: "event-" + name, title: name, event: true }); } catch { /* ignore */ }
}

/** Free-plan daily fix counter, kept in this browser only. */
const KEY = "accessdoc:fixes";
export const FREE_FIXES_PER_DAY = 3;
export function fixesUsedToday(): number {
  try {
    const d = JSON.parse(localStorage.getItem(KEY) || "{}");
    return d.day === new Date().toDateString() ? d.n | 0 : 0;
  } catch { return 0; }
}
export function countFix() {
  try { localStorage.setItem(KEY, JSON.stringify({ day: new Date().toDateString(), n: fixesUsedToday() + 1 })); } catch { /* ignore */ }
}
