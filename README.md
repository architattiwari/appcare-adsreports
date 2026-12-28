# Performance Marketing Reports

A browser-only tool that turns campaign exports (.xlsx, .xls, .csv) or manual entries into client reports (Google Ads, Meta Ads, Sales, Performance Marketing), with PDF, PNG, Excel and print output.

No server, no build step, no API keys, **no environment variables**. Data stays in the browser (IndexedDB).

## Run
Double-click `index.html`, or run `npm start` and open http://localhost:8080.

## Use
1. **+ New Report**, then pick a template.
2. Enter the brand and campaign duration.
3. Upload a file (or enter campaigns manually for Google/Meta).
4. **Generate report**, then download, print, edit or regenerate. Past reports are in the sidebar.

History belongs to one browser and one site address. Reports saved while using the old HTML file may not appear at a new address.

## Deploy
**Before you push:** the repository contains your logo (in `js/logos.js`). Use a private repository if it must not be public.

First upload (command line keeps the hidden folders):

    git init && git add . && git commit -m "Initial version"
    git branch -M main
    git remote add origin https://github.com/YOUR-NAME/YOUR-REPO.git
    git push -u origin main

- **GitHub Pages:** Settings → Pages → Deploy from a branch → `main`, `/ (root)` → Save. Private repositories need a paid GitHub plan for Pages.
- **Vercel:** Add New → Project → import the repository → Framework "Other", no build command → Deploy.
- **Netlify:** Add new site → Import an existing project → pick the repository → Deploy (`netlify.toml` sets the rest).

`vercel.json` and `netlify.toml` add security headers. GitHub Pages ignores them; the CSP tag in `index.html` still applies.

## Configuration
| What | Where |
|---|---|
| Column name matching | `SYN` in `js/import.js` |
| Templates list | `TPL` in `js/form.js` |
| Colours | `C`, `PAL` in `js/util.js`; `assets/css/app.css` |
| Logos | `js/logos.js` (base64, so exports work from `file://`) |

## Structure
    index.html            page and script order
    assets/css/           app.css, fonts.css (embedded Montserrat)
    assets/favicon.svg
    js/util.js            helpers, formatting, icons
    js/core.js            parsing and metrics
    js/storage.js         IndexedDB, state
    js/history.js         sidebar, home screen
    js/import.js          column detection, data processing
    js/form.js            report form, file reading
    js/report.js          four report templates
    js/visuals.js         insight charts
    js/excel.js           Excel workbook writer
    js/export.js          PDF / PNG
    js/main.js            start-up
    js/logos.js
    vendor/               libraries (see NOTICE.md)
    tests/                core.test.js, e2e.py
    .github/workflows/    CI tests
    vercel.json, netlify.toml, package.json, LICENSE, TESTING.md

The scripts are plain (not ES modules) and share one scope, so keep their order in `index.html`.

## Test
    npm test
    pip install playwright && python -m playwright install chromium firefox webkit
    npm run test:e2e
