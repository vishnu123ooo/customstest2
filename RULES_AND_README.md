# Customs Description Generator — Fixed v4

## Files
- `index.html` — website page
- `app.js` — PDF extraction, reference matching, editing and Excel export
- `style.css` — linked stylesheet placeholder (main styles are in index.html)
- `reference.xlsx` — product reference workbook

## Fixes in v4
- Declares `REFERENCE_DB_NAME` and `REFERENCE_STORE_NAME` before initialization so IndexedDB loading cannot hit a JavaScript temporal-dead-zone error.
- Extracts rows from the invoice's left-most `SR NO` column instead of assuming an HS-code position or fixed vertical cutoff.
- Includes the full description column beginning at the left edge, including leading material percentages such as `100% MADE OF COTTON`.
- Captures multi-line product descriptions and multi-line manufacturer names/addresses.
- Continues extracting on all pages, including the last page.
- Excludes invoice totals and amount-in-words because they are outside numbered product rows.
- Keeps the existing homemade manufacturer declaration, reference matching and Excel output rules.

## Validation against Performa_6003849007.pdf
- 25 numbered invoice rows detected across 3 pages.
- 19 unique descriptions expected after duplicate removal.
- The repeated descriptions include blanket (2/12), ladies suit (4/20), ladies purse (17/23), and stainless-steel bowl utensils (15/16/25).
- The total and amount-in-words on page 3 are not product rows.

## Deploy
Upload/replace `index.html`, `app.js`, `style.css`, and `reference.xlsx` together in the GitHub Pages repository root. Commit, wait for Pages to deploy, then hard-refresh with Ctrl+Shift+R.

The PDF extraction has been checked against the uploaded invoice's selectable text and row coordinates. Always verify the generated customs descriptions and manufacturer details before submission.
