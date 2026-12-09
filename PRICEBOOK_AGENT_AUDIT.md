# Price book agent audit

Notes for the next pricing update. Customer PDFs never include wholesale amounts, dealer terms, or contact details. Vendor workbooks stay out of git.

## Lamb Woodworking (2026-12-09)

- Source is the Wholesale sheet only. Retail Unfinished and Retail Finished are not used for prices. The sheet is a wholesale list because its banner reads as a wholesale price list and an effective date.
- Confirmed effective date on that banner: 2027-01-01. Stored `price_list_date` is that date. `updated` is 2026-12-09. Multiplier stays 2.7 in `data/multipliers.json`.
- `scripts/add_sheet.py` takes the date from `lamb_price_list_date` so a retail tab cannot override it. `scripts/price_list_date.py` is unchanged.
- Finished prices only. Quick ship uses the cached finished column. Seating uses the Finished row. Catalog uses the cached finished wood columns. A published cached column is used as printed. One wood is never computed from another. Unfinished columns and finishing-cost columns are ignored.
- Retail is `ceil(finished wholesale × 2.7)` once, via `Decimal`, in whole dollars. Percent add-ons stay percentages.
- Dropped from the customer PDF: address and order-routing lines, the discontinued-item upcharge note, cancellation and order-policy text, and customization spreadsheet instructions. Product wording such as an unfinished back is kept. "Smart Phone" is printed as "Smartphone".
- Customer PDF is `sheets/Lamb_Woodworking.pdf`. A rebuild copies the logo to `/tmp/faf-lamb-logo.png` and draws it from that path, so the embedded image name does not depend on the repo path. ReportLab invariant mode is on for that build (UTC, fixed clock). `freeze_lamb_pdf` then rewrites any `D:YYYYMMDDHHmmss±HH'mm'` stamp to `D:20261209000000+00'00'` and replaces the trailer id with a content hash. A second pass does not change the file. No other PDF changed.
- Short option tables (lighting through materials) are subheads, so they share pages. A percent upcharge is the price cell only. "For Different Specie Top, add 5%" is one note, with no dash cells. Product names that contain the exact phrase "Wall Desk w/unfinished back" stay; any other "unfinished" is rejected.
- `Lamb_Woodworking.pdf` is no longer exempt from the bare "Add 0." upcharge check. Shared layout and pricing modules were not edited.
