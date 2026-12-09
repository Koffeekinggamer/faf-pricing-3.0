# Price book agent audit

Notes for the next pricing update. Customer PDFs never include wholesale amounts, dealer terms, or contact details. Vendor workbooks stay out of git.

## Lamb Woodworking (2026-12-09)

- Source is the Wholesale sheet only. Retail Unfinished and Retail Finished are not used for prices. The sheet is a wholesale list because its banner reads as a wholesale price list and an effective date.
- Confirmed effective date on that banner: 2027-01-01. Stored `price_list_date` is that date. `updated` is 2026-12-09. Multiplier stays 2.7 in `data/multipliers.json`.
- `scripts/add_sheet.py` takes the date from `lamb_price_list_date` so a retail tab cannot override it. `scripts/price_list_date.py` is unchanged.
- Finished prices only. Quick ship uses the cached finished column. Seating uses the Finished row. Catalog uses the cached finished wood columns. A published cached column is used as printed. One wood is never computed from another. Unfinished columns and finishing-cost columns are ignored.
- Retail is `ceil(finished wholesale × 2.7)` once, via `Decimal`, in whole dollars. Percent add-ons stay percentages.
- Dropped from the customer PDF: address and order-routing lines, the discontinued-item upcharge note, cancellation and order-policy text, and customization spreadsheet instructions. Product wording such as an unfinished back is kept. "Smart Phone" is printed as "Smartphone".
- Customer PDF is `sheets/Lamb_Woodworking.pdf`. ReportLab's clock and trailer id are frozen in `freeze_lamb_pdf` so a rebuild matches the committed file. No other PDF changed.
- `Lamb_Woodworking.pdf` is no longer exempt from the bare "Add 0." upcharge check. Shared layout and pricing modules were not edited.
