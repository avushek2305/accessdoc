// Page content + shared layout. Facts checked against official sources on 2026-12-20:
// - DOJ Title II IFR, Federal Register 2026-07663 (Apr 20 2026): compliance dates
//   April 26 2027 (population >= 50,000) and April 26 2028 (< 50,000 and special districts).
// - Standard: WCAG 2.1 Level AA (28 CFR 35.200). ada.gov/title-ii-web-rule/

export const BRAND = "AccessDoc";
const FR = "https://www.federalregister.gov/documents/2026/04/20/2026-07663/extension-of-compliance-dates-for-nondiscrimination-on-the-basis-of-disability-accessibility-of-web";
const ADA = "https://www.ada.gov/title-ii-web-rule/";
const ADA_FS = "https://www.ada.gov/resources/2024-03-08-web-rule/";
const WCAG = "https://www.w3.org/TR/WCAG21/";

const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

const logo = `<svg viewBox="0 0 32 32" aria-hidden="true"><rect width="32" height="32" rx="7" fill="currentColor" style="color:var(--brand)"/><path d="M9 6h10l5 5v15H9z" fill="#fff"/><path d="M19 6v5h5" fill="#cde9ea"/><path d="M12.5 19.5l2.6 2.6 5.4-5.6" fill="none" stroke="#0b5d63" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/></svg>`;

export function layout(p) {
  const b = p.base;
  const url = `${p.site}/${p.path && p.path !== "404" ? p.path + "/" : ""}`;
  const nav = [["word-accessibility-checker", "Word fixer"], ["pdf-accessibility-checker", "PDF checker"], ["ada-title-ii-document-accessibility", "ADA Title II guide"], ["pricing", "Pricing"]];
  return `<!DOCTYPE html>
<html lang="en" data-base="${b}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${esc(p.title)}</title>
<meta name="description" content="${esc(p.description)}">
${p.noindex ? '<meta name="robots" content="noindex">' : `<link rel="canonical" href="${url}">`}
<meta property="og:type" content="website">
<meta property="og:title" content="${esc(p.title)}">
<meta property="og:description" content="${esc(p.description)}">
<meta property="og:url" content="${url}">
<meta name="twitter:card" content="summary">
<link rel="icon" href="${b}favicon.svg" type="image/svg+xml">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Atkinson+Hyperlegible:ital,wght@0,400;0,700;1,400&family=Public+Sans:wght@700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="${b}assets/site.css">
${p.jsonld ? `<script type="application/ld+json">${JSON.stringify(p.jsonld).replace(/</g, "\\u003c")}</script>` : ""}
<!-- Privacy-friendly analytics: paste a cookie-free snippet (GoatCounter / Plausible) here once the account exists. -->
</head>
<body>
<a class="skip" href="#main">Skip to main content</a>
<header class="top"><div class="wrap">
  <a class="logo" href="${b}">${logo}<span>${BRAND}</span></a>
  <nav class="nav" aria-label="Main">${nav.map(([h, l]) => `<a href="${b}${h}/"${p.path === h ? ' aria-current="page"' : ""}>${l}</a>`).join("")}<a class="btn" href="${b}word-accessibility-checker/">Check a file free</a></nav>
</div></header>
<main id="main">
${p.body(b)}
</main>
<footer><div class="wrap">
  <div><a class="logo" href="${b}" style="color:var(--ink)">${logo}<span>${BRAND}</span></a><p style="margin-top:10px">Check and fix document accessibility in your browser. Your files never leave your device.</p></div>
  <div><b>Tools</b><ul><li><a href="${b}word-accessibility-checker/">Word accessibility checker and fixer</a></li><li><a href="${b}pdf-accessibility-checker/">PDF accessibility checker</a></li></ul></div>
  <div><b>Learn</b><ul><li><a href="${b}ada-title-ii-document-accessibility/">ADA Title II and documents</a></li><li><a href="${b}pricing/">Pricing</a></li><li><a href="${b}privacy/">Privacy</a></li></ul></div>
  <div><p class="note">AccessDoc gives automated checks and fixes. It does not replace a human review and is not legal advice.</p></div>
</div></footer>
${p.script ? `<script type="module" src="${b}assets/${p.script}.js"></script>` : ""}
</body>
</html>`;
}

const dropZone = (kind, accept, label) => `
<div class="drop" id="drop" role="button" tabindex="0" aria-describedby="drop-help">
  <p class="big">${label}</p>
  <p id="drop-help">Drag a ${kind} file here, or press to choose one.</p>
</div>
<input type="file" id="file" accept="${accept}" class="sr" tabindex="-1" aria-hidden="true">
<p class="privacy"><span aria-hidden="true">🔒</span><span>Your file is opened inside this browser tab. It is never uploaded to a server, so it is safe for student records and internal documents.</span></p>
<p class="status" id="status" role="status" aria-live="polite"></p>`;

const faq = [
  ["Is my file uploaded anywhere?", "No. AccessDoc opens and fixes your file inside your browser. Nothing is sent to a server, so you can use it with student records, HR documents and draft reports."],
  ["What does it fix automatically?", "Document title and language, table header rows, low-contrast text and extra blank lines. It also turns bold text that looks like a heading into a real heading, and rewrites link text, after you confirm. You add the alt text for images, because only you know what each image is there to show."],
  ["What do I still need to do myself?", "Write good alt text, check that charts have a text description, and read the document once in order to make sure it makes sense. Automated tools cannot judge meaning, so a quick human review is always part of the job."],
  ["Does this make my PDF compliant?", "Fix the Word file first, then save it as PDF from Word with the accessibility tags option turned on. That gives you a tagged PDF built on a clean structure. Our free PDF checker tells you what an existing PDF is missing."],
  ["Who has to comply with ADA Title II?", "State and local governments and their agencies, including public school districts, public colleges and universities, libraries, courts and transit agencies. The deadline is April 26, 2027 for entities serving 50,000 people or more, and April 26, 2028 for smaller ones and special districts."],
  ["What does it cost?", "Checking Word and PDF files is free and unlimited. Fixing is free for up to 3 Word files a day. Pro, for people who fix documents every day, is coming soon."],
];
const faqHtml = faq.map(([q, a]) => `<details><summary>${q}</summary><p>${a}</p></details>`).join("");

export const pages = [
  {
    path: "",
    title: "AccessDoc: Fix Word Document Accessibility in Minutes",
    description: "Check and fix accessibility problems in Word files for WCAG 2.1 AA and ADA Title II. Alt text, headings, tables, contrast. Files never leave your browser.",
    jsonld: [
      { "@context": "https://schema.org", "@type": "SoftwareApplication", name: BRAND, applicationCategory: "BusinessApplication", operatingSystem: "Web browser", offers: { "@type": "Offer", price: "0", priceCurrency: "USD" }, description: "Checks and fixes accessibility problems in Word documents in the browser." },
      { "@context": "https://schema.org", "@type": "FAQPage", mainEntity: faq.map(([q, a]) => ({ "@type": "Question", name: q, acceptedAnswer: { "@type": "Answer", text: a } })) },
    ],
    body: b => `
<section class="hero"><div class="wrap">
  <div>
    <h1>Make your documents accessible before the deadline</h1>
    <p>AccessDoc finds the accessibility problems in your Word files and fixes most of them in one click. Your files never leave your computer.</p>
    <div class="cta"><a class="btn" href="${b}word-accessibility-checker/">Check a Word file free</a><a class="btn ghost" href="${b}pdf-accessibility-checker/">Check a PDF</a></div>
    <p class="small">Built for school districts, colleges, councils and anyone publishing documents under ADA Title II.</p>
  </div>
  <div class="doc" role="img" aria-label="Example report: a syllabus goes from a score of 42 to 96 after fixing missing alt text, fake headings, a table without a header row and low-contrast text.">
    <div class="bar"><span>Fall syllabus.docx</span><span class="score" style="background:#e7f4ec;color:#146c43">42 → 96</span></div>
    <div class="row"><span class="dot" style="background:#b42318">!</span><span>2 images have no alt text</span><span class="fixed">Fixed</span></div>
    <div class="row"><span class="dot" style="background:#b42318">!</span><span>Bold lines used instead of headings</span><span class="fixed">Fixed</span></div>
    <div class="row"><span class="dot" style="background:#b42318">!</span><span>Table has no header row</span><span class="fixed">Fixed</span></div>
    <div class="row"><span class="dot" style="background:#8a5300">!</span><span>Light grey text fails contrast</span><span class="fixed">Fixed</span></div>
    <div class="row"><span class="dot" style="background:#8a5300">!</span><span>"Click here" link text</span><span class="fixed">Fixed</span></div>
    <div class="row"><span class="dot" style="background:#b42318">!</span><span>No document title or language</span><span class="fixed">Fixed</span></div>
  </div>
</div></section>

<section class="band"><div class="wrap">
  <h2>Fix the problems people actually get flagged for</h2>
  <p class="lead">Most inaccessible documents fail on the same handful of issues. AccessDoc checks every one against WCAG 2.1 Level AA.</p>
  <div class="cards">
    <div class="card"><h3>Fixes, not just a list</h3><p>Other checkers tell you what is wrong. AccessDoc changes the file: real headings, table header rows, readable colours, a title and language. You download a corrected copy.</p></div>
    <div class="card"><h3>Private by design</h3><p>Everything runs in your browser. No upload, no account, nothing stored on our side. Safe for student work, case files and internal drafts.</p></div>
    <div class="card"><h3>A report you can keep</h3><p>Each fix comes with a plain-English report of what changed and what still needs a person to check, mapped to WCAG success criteria.</p></div>
  </div>
</div></section>

<section class="band alt"><div class="wrap">
  <h2>How it works</h2>
  <ol class="steps">
    <li><h3>Drop in a Word file</h3><p>AccessDoc reads it in a few seconds and gives it a score out of 100.</p></li>
    <li><h3>Review the fixes</h3><p>Confirm headings and link text, describe your images, and leave the automatic fixes switched on.</p></li>
    <li><h3>Download</h3><p>Get the fixed .docx and a compliance report. Save as PDF from Word to get a tagged, accessible PDF.</p></li>
  </ol>
</div></section>

<section class="band"><div class="wrap">
  <h2>The ADA Title II deadlines</h2>
  <p class="lead">The Department of Justice requires state and local governments to make web content, including documents they post online, meet WCAG 2.1 Level AA.</p>
  <div class="deadline">
    <div class="d"><b>April 26, 2027</b>Public entities serving a population of 50,000 or more</div>
    <div class="d"><b>April 26, 2028</b>Public entities under 50,000, and special district governments</div>
  </div>
  <p class="note" style="margin-top:14px">Source: <a href="${FR}">Federal Register, Interim Final Rule of April 20, 2026</a>. Read our <a href="${b}ada-title-ii-document-accessibility/">plain-English guide to what this means for documents</a>.</p>
</div></section>

<section class="band alt"><div class="wrap prose">
  <h2>Questions</h2>
  ${faqHtml}
</div></section>`,
  },
  {
    path: "word-accessibility-checker",
    title: "Word Accessibility Checker and Fixer (Free) | AccessDoc",
    description: "Free Word accessibility checker that also fixes problems: alt text, headings, table headers, contrast, link text, title and language. Runs in your browser.",
    script: "word",
    body: b => `
<div class="wrap app-head">
  <h1>Word accessibility checker and fixer</h1>
  <p class="lead">Find and fix the problems that make a Word document hard to use with a screen reader, magnifier or keyboard. Checks follow WCAG 2.1 Level AA.</p>
  ${dropZone("Word (.docx)", ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Drop a Word file to check it")}
  <div id="result"></div>
  <div id="fixer"></div>
</div>
<section class="band"><div class="wrap">
  <h2>What we check</h2>
  <table class="t"><thead><tr><th scope="col">Check</th><th scope="col">Why it matters</th><th scope="col">WCAG</th><th scope="col">Fix</th></tr></thead><tbody>
    <tr><td>Images without alt text</td><td>Screen reader users hear nothing, or a file name, instead of what the image shows.</td><td>1.1.1</td><td>You write it, we add it</td></tr>
    <tr><td>Headings</td><td>Real heading styles let people jump between sections. Bold text does not.</td><td>1.3.1, 2.4.6</td><td>Automatic after you confirm</td></tr>
    <tr><td>Table header rows</td><td>Without a header row, each cell is read without its column name.</td><td>1.3.1</td><td>Automatic</td></tr>
    <tr><td>Colour contrast</td><td>Light text on white is hard to read for people with low vision.</td><td>1.4.3</td><td>Automatic</td></tr>
    <tr><td>Link text</td><td>"Click here" gives no clue where a link goes when links are listed on their own.</td><td>2.4.4</td><td>Suggested, you confirm</td></tr>
    <tr><td>Document title and language</td><td>Assistive technology announces the title and needs the language to pronounce words correctly.</td><td>2.4.2, 3.1.1</td><td>Automatic</td></tr>
    <tr><td>Typed bullets, merged cells, text boxes, tiny text</td><td>These break the reading order or structure.</td><td>1.3.1, 1.3.2</td><td>Flagged with a how-to</td></tr>
  </tbody></table>
  <p class="note">Automated checks catch the common structural problems. A person still needs to confirm that alt text is accurate and that the reading order makes sense.</p>
</div></section>`,
  },
  {
    path: "pdf-accessibility-checker",
    title: "Free PDF Accessibility Checker (WCAG) | AccessDoc",
    description: "Check if a PDF is accessible: tags, title, language, scanned pages, headings, bookmarks, form labels. Free, instant, and your PDF never leaves your browser.",
    script: "pdf",
    body: b => `
<div class="wrap app-head">
  <h1>Free PDF accessibility checker</h1>
  <p class="lead">See in seconds whether a PDF can be read by screen readers, and exactly what to fix. No upload and no sign-up.</p>
  ${dropZone("PDF", ".pdf,application/pdf", "Drop a PDF to check it")}
  <div id="result"></div>
</div>
<section class="band"><div class="wrap prose">
  <h2>What this checker looks for</h2>
  <ul>
    <li><b>Tags.</b> An untagged PDF has no structure, so a screen reader cannot tell headings, lists and tables apart (WCAG 1.3.1).</li>
    <li><b>Title and language.</b> The document should have a real title and a set language (WCAG 2.4.2 and 3.1.1).</li>
    <li><b>Scanned pages.</b> A page that is only a picture of text cannot be read aloud until it is run through OCR (WCAG 1.1.1).</li>
    <li><b>Headings and bookmarks.</b> Longer documents need headings and bookmarks so people can find their way around (WCAG 2.4.5, 2.4.6).</li>
    <li><b>Form fields and security.</b> Fillable fields need labels, and security settings must not block assistive technology (WCAG 4.1.2).</li>
  </ul>
  <h2>How to fix an untagged PDF</h2>
  <p><b>If you have the Word file:</b> fix it with the <a href="${b}word-accessibility-checker/">AccessDoc Word fixer</a>, then choose File, Save As, PDF. In Options, keep "Document structure tags for accessibility" ticked. This is the fastest route to a properly tagged PDF.</p>
  <p><b>If it came from Google Docs:</b> use headings from the style menu and add alt text to images, then download as PDF. Check the result here, because Google Docs exports may still need tagging work.</p>
  <p><b>If you only have the PDF:</b> Adobe Acrobat Pro can add tags (Accessibility tool, then Autotag document) and run OCR on scanned pages. Review the tags afterwards, because automatic tagging is rarely perfect.</p>
</div></section>`,
  },
  {
    path: "ada-title-ii-document-accessibility",
    title: "ADA Title II Document Accessibility: A Practical Guide",
    description: "What the DOJ ADA Title II rule means for the PDFs and Word files you post: WCAG 2.1 AA, the 2027 and 2028 deadlines, exceptions, and a step-by-step plan.",
    body: b => `
<div class="wrap prose" style="padding-top:40px">
  <h1>ADA Title II and your documents: a practical guide</h1>
  <p class="lead">If you work for a public school district, college, city, county or other public body in the United States, the documents you post online must be accessible. Here is what that means and how to get it done.</p>
  <p class="note">Last checked against official sources on December 20, 2026. This guide is general information, not legal advice.</p>

  <h2>What the rule requires</h2>
  <p>In April 2024 the Department of Justice updated its rules under Title II of the Americans with Disabilities Act. State and local governments must make their web content and mobile apps meet the Web Content Accessibility Guidelines, <a href="${WCAG}">WCAG 2.1, Level AA</a>. The rule covers content they provide directly and content provided for them through contractors and vendors. See the <a href="${ADA}">ADA.gov overview of the rule</a>.</p>
  <p>Web content includes the documents you post: PDFs, Word files, slide decks and spreadsheets. An agenda, a syllabus, a permit form or a budget report posted online all count.</p>

  <h2>The deadlines</h2>
  <table class="t"><thead><tr><th scope="col">Who</th><th scope="col">Compliance date</th></tr></thead><tbody>
    <tr><td>Public entities with a total population of 50,000 or more</td><td>April 26, 2027</td></tr>
    <tr><td>Public entities with a population under 50,000, and special district governments</td><td>April 26, 2028</td></tr>
  </tbody></table>
  <p>These dates come from the <a href="${FR}">Interim Final Rule published on April 20, 2026</a>, which pushed each original deadline back by about a year. If you are not sure which date applies to your organisation, ask your counsel; the safest plan is to work toward the earlier date.</p>

  <h2>Documents that are excepted</h2>
  <p>The rule has a few narrow exceptions. In plain terms, as described in the <a href="${ADA_FS}">ADA.gov fact sheet</a>:</p>
  <ul>
    <li><b>Archived content</b> made before the compliance date, kept only for reference or records, stored in a clearly marked archive area and not changed since.</li>
    <li><b>Older documents</b> (PDFs, word processing files, presentations, spreadsheets) posted before the compliance date, unless people still use them to apply for, get, or take part in your services, or you update them after that date.</li>
    <li><b>Content posted by third parties</b> who are not acting for you, such as public comments.</li>
    <li><b>Individualised, password-protected documents</b> about one person or account, such as a specific utility bill.</li>
    <li><b>Older social media posts</b> made before the compliance date.</li>
  </ul>
  <p>Even when an exception applies, you must still provide an accessible version to a person with a disability who asks for one.</p>

  <h2>What "accessible" means for a Word or PDF file</h2>
  <ul>
    <li>Every meaningful image has alt text; decorative images are marked as decorative (WCAG 1.1.1).</li>
    <li>Headings, lists and tables use real structure, not just formatting (1.3.1).</li>
    <li>The reading order makes sense (1.3.2).</li>
    <li>Text has enough contrast with its background: 4.5 to 1 for normal text (1.4.3).</li>
    <li>The document has a title and a language (2.4.2, 3.1.1).</li>
    <li>Links say where they go (2.4.4), and headings describe their sections (2.4.6).</li>
    <li>PDFs are tagged, and form fields have labels (1.3.1, 4.1.2).</li>
  </ul>

  <h2>A plan for your office</h2>
  <ol>
    <li><b>Make an inventory.</b> List the documents on your site, with their page, owner and date. Most content systems can export this.</li>
    <li><b>Sort into three groups.</b> Documents people need to use a service now (forms, applications, current agendas, syllabi) come first. Old documents that qualify as archived come last, moved into a marked archive. Everything else is in the middle.</li>
    <li><b>Fix at the source.</b> Fix the Word file, then export a tagged PDF, rather than patching PDFs. The <a href="${b}word-accessibility-checker/">AccessDoc Word fixer</a> handles the common problems in minutes.</li>
    <li><b>Stop new problems.</b> Give staff a one-page checklist: headings, alt text, table header rows, real link text, contrast. Check every new document before it is posted.</li>
    <li><b>Publish an accessibility statement</b> with a way for people to request an accessible version, and respond quickly when they do.</li>
    <li><b>Keep records.</b> Save the report for each document you fix. It shows your progress and good faith.</li>
  </ol>

  <h2>Check a document now</h2>
  <p>Run a Word file through the <a href="${b}word-accessibility-checker/">free Word checker and fixer</a>, or test a PDF with the <a href="${b}pdf-accessibility-checker/">free PDF checker</a>. Both run in your browser, so your files stay private.</p>
</div>`,
  },
  {
    path: "pricing",
    title: "Pricing | AccessDoc",
    description: "AccessDoc is free for checking Word and PDF files and for fixing up to 3 Word files a day. Pro, with unlimited fixes and batch upload, is coming soon.",
    body: b => `
<div class="wrap" style="padding-top:40px">
  <h1>Pricing</h1>
  <p class="lead">Start free. Upgrade when fixing documents becomes part of your daily work.</p>
  <div class="plans">
    <div class="plan"><h2 style="font-size:26px">Free</h2><div class="price">$0</div>
      <ul><li>Unlimited Word and PDF checks</li><li>Fix up to 3 Word files a day</li><li>Compliance report for every fix</li><li>Runs in your browser, no account</li></ul>
      <a class="btn" href="${b}word-accessibility-checker/">Start checking</a></div>
    <div class="plan pro"><h2 style="font-size:26px">Pro <span class="tag">Coming soon</span></h2><div class="price">$19<span> per month</span></div>
      <ul><li>Unlimited fixes</li><li>Batch upload: fix a whole folder at once</li><li>AI suggestions for alt text</li><li>PDF to accessible Word conversion</li><li>Reports with your organisation's name</li></ul>
      <p class="note">Team of 5: $49 per month. Need a district or campus licence? Ask for a quote once Pro launches.</p></div>
  </div>
  <p class="note" style="margin-top:20px">Prices in US dollars. Pro is not available yet; the free plan is fully working today.</p>
</div>`,
  },
  {
    path: "privacy",
    title: "Privacy | AccessDoc",
    description: "AccessDoc processes your documents inside your browser. Files are never uploaded or stored by us.",
    body: () => `
<div class="wrap prose" style="padding-top:40px">
  <h1>Privacy</h1>
  <p><b>Your documents stay on your device.</b> When you check or fix a file, AccessDoc opens it with code running in your own browser tab. The file is not uploaded to us or to anyone else, and we cannot see it.</p>
  <p><b>What this site stores.</b> Your browser keeps a small counter of how many free fixes you used today. It never leaves your browser.</p>
  <p><b>Fonts.</b> Pages load fonts from Google Fonts, which receives your IP address when fonts are downloaded, as with any website using that service.</p>
  <p><b>Analytics.</b> If we add visitor statistics, we will use a cookie-free, privacy-friendly service that does not track you across sites, and we will update this page.</p>
  <p class="note">Last updated December 20, 2026.</p>
</div>`,
  },
  {
    path: "404", noindex: true,
    title: "Page not found | AccessDoc",
    description: "This page does not exist.",
    body: b => `<div class="wrap" style="padding:60px 20px"><h1>Page not found</h1><p>That page does not exist. Try the <a href="${b}word-accessibility-checker/">Word checker</a> or go to the <a href="${b}">home page</a>.</p></div>`,
  },
];
