#!/usr/bin/env python3
"""Import the Country Hill Rocker Shop retail sheet (wholesale × 2.7, whole dollars)."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from scripts.builders_data import slugify, upsert_builder
from scripts.country_hill_book import (
    BUILDER,
    MULTIPLIER,
    PRICE_LIST_DATE,
    country_hill_forbidden,
    process_country_hill_pdf,
    write_country_hill_retail_pdf,
)
from scripts.multipliers_data import set_stored_multiplier
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality

SHEETS_DIR = REPO_ROOT / "sheets"


def main() -> int:
    parser = argparse.ArgumentParser(description="Import Country Hill Rocker Shop retail PDF")
    parser.add_argument("pdf", type=Path, help="Country Hill one-page price list")
    parser.add_argument("--date", default=date.today().isoformat())
    parser.add_argument("--price-list-date", default=PRICE_LIST_DATE)
    args = parser.parse_args()

    source = args.pdf.expanduser().resolve()
    if not source.is_file():
        print(f"Not found: {source}", file=sys.stderr)
        return 1

    try:
        processed, stats = process_country_hill_pdf(source, multiplier=MULTIPLIER)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    bad = country_hill_forbidden(processed)
    if bad:
        print("Forbidden wording:", "; ".join(bad[:5]), file=sys.stderr)
        return 1

    slug = slugify(BUILDER)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    pages = write_country_hill_retail_pdf(
        processed,
        pdf_path,
        updated=args.date,
        builder_name=BUILDER,
    )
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
        "items": stats["items"],
        "blocks": stats["blocks"],
        "pdf": str(pdf_path),
    }
    print(json.dumps(report, indent=2))
    print(
        f"Imported {BUILDER}: {pages} pages, {stats['items']} priced items",
        file=sys.stderr,
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
