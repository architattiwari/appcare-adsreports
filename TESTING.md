# Testing report (28 December 2026)

## Verified in Chromium, over HTTP and file://
- All four templates from a CSV upload: generate, regenerate, edit, switch template
- PDF, PNG and Excel downloads (file signatures; Excel archive integrity and chart presence)
- Spend and click totals, daily dates, manual-entry cost per result
- History: persistence after reload, search, open, delete, clear all
- Invalid duration, unsupported file type
- No page or console errors; no horizontal overflow at 390, 820 and 1440 px

## Compared with the original HTML
With one 24-row .xlsx sample (one sheet, rupees), all four templates gave identical report text, identical report screenshots and identical Excel cell values. Excel styling and charts were not compared.

## Fixes
- "Rs. 500" was read as 0.5
- Month-first text dates gave impossible months
- CSV: UTF-8 names (₹, Hindi) and day-first dates are now read correctly
- Editing a saved report and switching template no longer forces a re-upload
- Fast navigation or repeated Regenerate could draw charts twice or into the wrong report
- Blocked browser storage now warns and keeps reports in memory
- The same file can be re-selected; a file dropped outside the box no longer replaces the page
- PNG/PDF file names keep non-English brand names
- Added a 25 MB upload limit, Content Security Policy and accessibility labels

The fixes above were not each given a dedicated test; only number parsing has a unit test.

## Not tested
- Firefox, WebKit/Safari and Edge (browsers unavailable here; CI covers Firefox and WebKit once pushed)
- Real phones and tablets, the Print dialog, drag and drop
- Opening the Excel file in Microsoft Excel
- Legacy .xls files and your real ad-platform exports
- A live GitHub Pages, Vercel or Netlify deployment

## Known limitations
- SheetJS 0.18.5 has published advisories (CVE-2023-30533, CVE-2024-22363). Upload only trusted files; upgrade `vendor/xlsx.min.js` to 0.20.2 or later from sheetjs.com and re-run tests.
- No sync or backup of history between devices.
- Very long reports can exceed browser canvas limits during PNG/PDF export.
