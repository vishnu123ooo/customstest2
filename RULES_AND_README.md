# Customs Description Generator — Included Rules

## Invoice extraction
1. Accept a commercial invoice PDF.
2. Read selectable PDF text with PDF.js. A scanned/image-only PDF may require OCR and can fail without OCR text.
3. Extract product descriptions from the invoice's `DESCRIPTION OF GOODS` column where the invoice layout can be identified.
4. Extract the matching manufacturer address from `MANUFACTURER NAME AND ADDRESS` on the same product row. Do not substitute another invoice column.
5. Keep invoice quantity, unit, HS code and country as extraction aids; they are not included in the final customs Excel.
6. Remove duplicate invoice product descriptions. If quantities differ but the product description is the same, include the product only once.

## Product matching and output
1. Match invoice product descriptions against the reference database using exact, prefix, containment and token-similarity matching.
2. When a reference product matches, use the reference workbook's exact `Description of Items` name.
3. Example cleanup: an invoice description such as `HOME MADE SWEET POWDER MIXED JAGGERY AND SUGAR POWDER` should use the matched reference product name where a match is found, rather than copying all extra invoice wording.
4. `End Use` and `Product Composition` must come only from the matching reference record. If no reference match is found, leave both blank.
5. Remove duplicates again after cleaning/matching product names.
6. Final Excel must contain exactly these five columns, in this order:
   - Description of Items
   - End Use
   - Product Composition
   - Manufacture Details
   - Packing Type

## Manufacturer details priority
1. If the invoice product description contains `homemade`, `home made`, or `home-made`, use exactly: `Self-made by the shipper @ his / her residence in INDIA .` Do not add an address.
2. Otherwise use the corresponding address from the invoice column `MANUFACTURER NAME AND ADDRESS`.
3. If no invoice address is available, use the matching reference workbook's `Manufacture Details`.
4. If neither is available, use: `DMart - Hyderguda, Sudheer Tapani Towers, Hyderguda-Basheerbagh Rd, Old MLA Quarters, King Koti, Himayatnagar, Hyderguda, Hyderabad, Telangana 500029`.

## Packing
Apply this exact packing text to every output row, regardless of the packing text in the reference workbook:
`All the materials are packed in a carton box with bubbled wrap cover`

## Reference database
- `reference.xlsx` is loaded automatically from the same GitHub Pages repository as `index.html` and `app.js`.
- It contains the five expected reference columns and the 1,749 unique product records available in the saved reference JSON supplied for this build.
- Keep the filename exactly `reference.xlsx` and place it in the repository root.

## User editing and backup
- Generated output cells can be edited before export.
- Rows can be removed from the on-screen result.
- Optional manufacturer records can be saved in browser local storage, exported to JSON and imported later.
- The downloaded Excel contains only the five customs columns; the on-screen Remove action is not exported.

## Important verification
PDF extraction depends on the invoice's layout and embedded text. The source code includes column-position, text and positional fallback extraction, but invoice layouts vary. Always verify extracted descriptions and manufacturer addresses before submitting customs documents. Scanned PDFs may need OCR. GitHub Pages serves the reference database publicly; do not put confidential data in the public repository.
