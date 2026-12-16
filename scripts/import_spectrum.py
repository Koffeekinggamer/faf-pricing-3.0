#!/usr/bin/env python3
"""Import the Spectrum Finishing workbook (finishing charges × 2.7)."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from scripts.builders_data import slugify, upsert_builder
from scripts.multipliers_data import set_stored_multiplier
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality
from scripts.spectrum_book import (
    BUILDER,
    MULTIPLIER,
    PRICE_LIST_DATE,
    process_spectrum_workbook,
    spectrum_forbidden,
    write_spectrum_retail_pdf,
)

SHEETS_DIR = REPO_ROOT / "sheets"


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Import Spectrum Finishing charges (dealer dollars × 2.7)."
    )
    parser.add_argument("xlsx", type=Path, help="Spectrum 2027 pricelist workbook")
    parser.add_argument("--date", default=date.today().isoformat())
    parser.add_argument("--price-list-date", default=PRICE_LIST_DATE)
    args = parser.parse_args()

    source = args.xlsx.expanduser().resolve()
    if not source.is_file():
        print(f"Not found: {source}", file=sys.stderr)
        return 1
    try:
        date.fromisoformat(args.date)
        date.fromisoformat(args.price_list_date)
    except ValueError:
        print("Dates must be YYYY-MM-DD", file=sys.stderr)
        return 1

    rows, stats = process_spectrum_workbook(source)
    bad = spectrum_forbidden(rows)
    if bad:
        print("Forbidden wording:", "; ".join(bad[:8]), file=sys.stderr)
        return 1

    slug = slugify(BUILDER)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    pages = write_spectrum_retail_pdf(rows, pdf_path, updated=args.date)
    assert_pdfs_no_overlap([pdf_path])
    assert_pdfs_quality([pdf_path])

    upsert_builder(
        BUILDER,
        f"sheets/{slug}.pdf",
        args.date,
        price_list_date=args.price_list_date,
    )
    set_stored_multiplier(BUILDER, MULTIPLIER)

    report = {
        "pages": pages,
        "priced_rows": stats["priced_rows"],
        "sections": stats["sections"],
        "dropped_net_price": stats["dropped_net_price"],
        "dropped_sample_rows": stats["dropped_sample_rows"],
        "pdf": str(pdf_path),
    }
    print(json.dumps(report, indent=2))
    print(
        f"Imported {BUILDER}: {pages} pages, {stats['priced_rows']} priced rows",
        file=sys.stderr,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
