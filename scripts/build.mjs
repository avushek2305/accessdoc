// Builds the static site into dist/: bundles the app scripts and renders every page.
// BASE_PATH: "/" for a custom domain, "/accessdoc/" for GitHub Pages project URL.
// SITE_URL: absolute origin + base, used for canonical links and the sitemap.
import { build } from "esbuild";
import { mkdir, rm, writeFile, copyFile, readFile, readdir, stat } from "node:fs/promises";
import { dirname, join } from "node:path";
import { pages, layout } from "./pages.mjs";

const BASE = process.env.BASE_PATH ?? "/accessdoc/";
const SITE = (process.env.SITE_URL ?? "https://avushek2305.github.io/accessdoc").replace(/\/$/, "");
const OUT = "dist";

await rm(OUT, { recursive: true, force: true });
await mkdir(join(OUT, "assets"), { recursive: true });

// 1. Scripts (ES modules, minified, with source maps for debugging).
await build({
  entryPoints: { word: "src/ui/word.ts", pdf: "src/ui/pdf.ts" },
  bundle: true, format: "esm", platform: "browser", target: ["es2020"],
  minify: true, sourcemap: true, outdir: join(OUT, "assets"), logLevel: "warning",
  external: [],
});
await copyFile("node_modules/pdfjs-dist/build/pdf.worker.min.mjs", join(OUT, "assets/pdf.worker.min.mjs"));
await copyFile("src/ui/site.css", join(OUT, "assets/site.css"));

// 2. Pages.
const today = new Date().toISOString().slice(0, 10);
for (const p of pages) {
  const html = layout({ ...p, base: BASE, site: SITE });
  const file = p.path === "404" ? join(OUT, "404.html") : join(OUT, p.path, "index.html");
  await mkdir(dirname(file), { recursive: true });
  await writeFile(file, html);
}

// 3. SEO files.
const urls = pages.filter(p => p.path !== "404" && !p.noindex)
  .map(p => `  <url><loc>${SITE}/${p.path ? p.path + "/" : ""}</loc><lastmod>${today}</lastmod></url>`).join("\n");
await writeFile(join(OUT, "sitemap.xml"), `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${urls}\n</urlset>\n`);
await writeFile(join(OUT, "robots.txt"), `User-agent: *\nAllow: /\n\nSitemap: ${SITE}/sitemap.xml\n`);
await writeFile(join(OUT, ".nojekyll"), "");
if (process.env.CNAME) await writeFile(join(OUT, "CNAME"), process.env.CNAME + "\n");
// Static files from public/ (search engine verification files etc.), copied as-is.
for (const f of await readdir("public")) {
  if ((await stat(join("public", f))).isFile()) await copyFile(join("public", f), join(OUT, f));
}
// Favicon (inline SVG file).
await writeFile(join(OUT, "favicon.svg"), (await readFile("scripts/logo.svg", "utf8")));
console.log(`Built ${pages.length} pages into ${OUT}/ (base ${BASE})`);
