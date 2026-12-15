#!/usr/bin/env python3
"""Import the Sara Allen Furniture retail sheet (wholesale × 2.7, whole dollars)."""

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
from scripts.sara_allen_book import (
    BUILDER,
    MULTIPLIER,
    PRICE_LIST_DATE,
    process_sara_allen_workbook,
    sara_allen_forbidden,
    write_sara_allen_retail_pdf,
)

SHEETS_DIR = REPO_ROOT / "sheets"


def main() -> int:
    parser = argparse.ArgumentParser(description="Import Sara Allen Furniture retail PDF")
    parser.add_argument("xlsx", type=Path, help="Sara Allen pricelist workbook")
    parser.add_argument("--date", default=date.today().isoformat())
    parser.add_argument("--price-list-date", default=PRICE_LIST_DATE)
    args = parser.parse_args()

    xlsx = args.xlsx.expanduser().resolve()
    if not xlsx.is_file():
        print(f"Not found: {xlsx}", file=sys.stderr)
        return 1

    try:
        processed, stats = process_sara_allen_workbook(xlsx, multiplier=MULTIPLIER)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 1

    bad = sara_allen_forbidden(processed)
    if bad:
        print("Forbidden wording:", "; ".join(bad[:5]), file=sys.stderr)
        return 1

    slug = slugify(BUILDER)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    pages = write_sara_allen_retail_pdf(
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
        "options": stats["options"],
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
