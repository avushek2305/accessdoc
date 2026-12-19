# AccessDoc

Check and fix accessibility problems in Word (.docx) files, and check PDFs, against WCAG 2.1 Level AA. Everything runs in the browser: documents are never uploaded.

Built for US public bodies (school districts, colleges, cities, counties) facing the ADA Title II deadlines of 26 April 2027 (population 50,000+) and 26 April 2028 (smaller entities and special districts).

## What it does

- **Word fixer** (`src/engine/`): finds missing alt text, fake headings, skipped heading levels, tables without header rows, merged cells, low-contrast text, weak link text, missing title/language, typed bullets, blank-line spacing, tiny text and floating objects. Fixes most of them and writes a corrected .docx plus a compliance report.
- **PDF checker** (`src/pdf/`): tags, title, language, scanned pages, alt text, headings, bookmarks, form labels, security flags.
- **Site** (`scripts/pages.mjs`): landing pages, ADA Title II guide, pricing, privacy.

## Develop

```bash
npm ci
npm test          # engine + PDF tests (node:test)
npm run build     # outputs dist/
BASE_PATH=/ SITE_URL=https://example.com npm run build   # for a custom domain
```

Deploys to GitHub Pages on every push to `main` (`.github/workflows/deploy.yml`). For a custom domain set repository variables `BASE_PATH=/`, `SITE_URL=https://yourdomain` and `CNAME=yourdomain`.
