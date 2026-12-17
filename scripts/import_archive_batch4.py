#!/usr/bin/env python3
"""Import archive-batch 4 retail sheets.

Genuine Oak Designs and Salt Creek Tables are retail pass-through (1.0x).
Cents, including Genuine Oak's one-decimal option charges, round up to the
next whole dollar. Beaverdam Outdoor and Rustic Barrel Designs sit below
comparable retail already in this book, so each printed dollar is multiplied
by 2.7 and rounded up once. Percent add-ons stay percentages.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from scripts.archive_batch4_book import pdf_build_kwargs, process_path
from scripts.builders_data import slugify, sort_key, upsert_builder
from scripts.multipliers_data import (
    PASSTHROUGH_PATH,
    load_passthrough_builders,
    set_stored_multiplier,
)
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality

SHEETS_DIR = REPO_ROOT / "sheets"


def _write_passthrough(names: set[str]) -> None:
    ordered = sorted(names, key=sort_key)
    PASSTHROUGH_PATH.parent.mkdir(parents=True, exist_ok=True)
    with PASSTHROUGH_PATH.open("w", encoding="utf-8") as handle:
        json.dump(ordered, handle, indent=2, ensure_ascii=False)
        handle.write("\n")


def _save_passthrough_builder(name: str) -> None:
    names = set(load_passthrough_builders())
    if sort_key(name) not in {sort_key(n) for n in names}:
        names.add(name)
    _write_passthrough(names)


def _remove_passthrough_builder(name: str) -> None:
    key = sort_key(name)
    names = {n for n in load_passthrough_builders() if sort_key(n) != key}
    if len(names) != len(load_passthrough_builders()):
        _write_passthrough(names)


def collect_pdf_paths(raw_paths: list[str]) -> list[Path]:
    paths: list[Path] = []
    for raw in raw_paths:
        path = Path(raw).expanduser().resolve()
        if path.is_dir():
            paths.extend(sorted(path.glob("*.pdf")))
        elif path.is_file():
            paths.append(path)
        else:
            raise FileNotFoundError(f"Not found: {path}")
    if not paths:
        raise ValueError("No PDF inputs")
    return paths


def import_one(path: Path, updated: str) -> dict:
    processed, stats = process_path(path)
    name = stats["builder"]
    slug = slugify(name)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    pages = build_retail_pdf_processed(
        processed,
        builder_name=name,
        updated=updated,
        output_path=pdf_path,
        **pdf_build_kwargs(name),
    )
    assert_pdfs_no_overlap([pdf_path])
    assert_pdfs_quality([pdf_path])
    upsert_builder(
        name,
        f"sheets/{slug}.pdf",
        updated,
        price_list_date=stats["price_list_date"],
    )
    set_stored_multiplier(name, float(stats["multiplier"]))
    if stats["passthrough"]:
        _save_passthrough_builder(name)
    else:
        _remove_passthrough_builder(name)
    return {
        "builder": name,
        "slug": slug,
        "pages": pages,
        "source_pages": stats["source_pages"],
        "price_rows": stats["price_rows"],
        "multiplier": stats["multiplier"],
        "price_list_date": stats["price_list_date"],
        "passthrough": stats["passthrough"],
        "dropped_unfinished": stats["dropped_unfinished"],
        "dropped_rows": stats.get("dropped_rows", []),
        "duplicate_report": stats.get("duplicate_report", []),
        "outlier_notes": stats.get("outlier_notes", []),
        "pdf": str(pdf_path),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Import archive batch 4 retail sheets.")
    parser.add_argument("pdfs", nargs="+", help="Source PDFs or a directory of them")
    parser.add_argument("--date", default=date.today().isoformat(), help="Catalog updated YYYY-MM-DD")
    args = parser.parse_args()
    try:
        date.fromisoformat(args.date)
        reports = [import_one(path, args.date) for path in collect_pdf_paths(args.pdfs)]
    except (FileNotFoundError, ValueError, OSError) as exc:
        print(str(exc), file=sys.stderr)
        return 1
    print(json.dumps(reports, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
