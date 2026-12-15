#!/usr/bin/env python3
"""Import the West Point Woodworking retail sheet (already retail, 1.0×)."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from scripts.builders_data import slugify, sort_key, upsert_builder
from scripts.multipliers_data import (
    PASSTHROUGH_PATH,
    load_passthrough_builders,
    set_stored_multiplier,
)
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality
from scripts.west_point_book import (
    BUILDER,
    MULTIPLIER,
    PRICE_LIST_DATE,
    process_west_point_pdf,
    west_point_forbidden,
    write_west_point_retail_pdf,
)

SHEETS_DIR = REPO_ROOT / "sheets"


def _save_passthrough_builder(name: str) -> None:
    names = set(load_passthrough_builders())
    if sort_key(name) not in {sort_key(n) for n in names}:
        names.add(name)
        PASSTHROUGH_PATH.parent.mkdir(parents=True, exist_ok=True)
        ordered = sorted(names, key=sort_key)
        with PASSTHROUGH_PATH.open("w", encoding="utf-8") as f:
            json.dump(ordered, f, indent=2, ensure_ascii=False)
            f.write("\n")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Import West Point Woodworking retail PDF (prices pass through)."
    )
    parser.add_argument("pdf", type=Path, help="West Point 2026 retail price list PDF")
    parser.add_argument("--date", default=date.today().isoformat())
    parser.add_argument("--price-list-date", default=PRICE_LIST_DATE)
    args = parser.parse_args()

    pdf = args.pdf.expanduser().resolve()
    if not pdf.is_file():
        print(f"Not found: {pdf}", file=sys.stderr)
        return 1
    try:
        date.fromisoformat(args.date)
        date.fromisoformat(args.price_list_date)
    except ValueError:
        print("Dates must be YYYY-MM-DD", file=sys.stderr)
        return 1

    processed, stats = process_west_point_pdf(pdf)
    bad = west_point_forbidden(processed)
    if bad:
        print("Forbidden wording:", "; ".join(bad[:5]), file=sys.stderr)
        return 1

    slug = slugify(BUILDER)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    pages = write_west_point_retail_pdf(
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
    _save_passthrough_builder(BUILDER)

    report = {
        "pages": pages,
        "source_pages": stats["source_pages"],
        "products": stats["products"],
        "priced_rows": stats["priced_rows"],
        "unfinished_columns": stats["unfinished_columns"],
        "finished_columns": stats["finished_columns"],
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
