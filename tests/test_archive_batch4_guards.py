"""Guards for archive batch 4 (four finished retail books).

Genuine Oak Designs and Salt Creek Tables pass through at 1.0. Cents round
up to the next whole dollar and are not multiplied again. Beaverdam Outdoor
and Rustic Barrel Designs are 2.7, rounded up once. Catalog and PDF checks
read the committed price book.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber

from scripts.archive_batch4_book import (
    BUILDERS,
    ceil_whole_dollars,
    find_row_price_outliers,
    price_of,
)
from scripts.builders_data import load_builders, slugify, sort_key
from scripts.multipliers_data import (
    is_retail_passthrough,
    load_multipliers,
    load_passthrough_builders,
)
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality, find_text_past_right_margin
from scripts.pricing_lib import retail_whole_dollar

REPO = Path(__file__).resolve().parents[1]

NEIGHBORS = {
    "Beaverdam Outdoor": ("Barnwood Furniture", "Berlin Woodworking"),
    "Genuine Oak Designs": ("Gable Valley", "Glenmont Furniture Company"),
    "Rustic Barrel Designs": ("Rock Country Furniture", "Salt Creek Tables"),
    "Salt Creek Tables": ("Rustic Barrel Designs", "Sandtree Heirloom Furniture"),
}

PAGE_COUNTS = {
    "Beaverdam_Outdoor.pdf": 10,
    "Genuine_Oak_Designs.pdf": 82,
    "Rustic_Barrel_Designs.pdf": 10,
    "Salt_Creek_Tables.pdf": 82,
}

SPOTS = {
    "Genuine_Oak_Designs.pdf": (
        "GO-AVNKG",
        "$3,594",
        "$921",
        "GO-CLYTW",
        "$2,114",
        "Two-Tone Stain and Paint",
        "G25-32",
        "$2,476",
    ),
    "Salt_Creek_Tables.pdf": (
        "42 x 60 in., Solid",
        "$1,991",
        "$1,469",
        "$1,026",
    ),
    "Beaverdam_Outdoor.pdf": (
        "CT-RC",
        "$681",
        "MA-A",
        "$567",
        "PT-RE6",
        "$2,187",
        "Standard",
        "Woodgrain",
    ),
    "Rustic_Barrel_Designs.pdf": (
        "149",
        "$3,558",
        "$1,283",
        "503",
        "$1,836",
        "102",
        "$321",
    ),
}

_FORBIDDEN = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*|"
    r"passwords?|suggested|unfinished|quick\s*ship)\b"
    r"|net\s*30"
    r"|net\s*price"
    r"|call\s+for"
    r"|contact"
    r"|[\u2013\u2014]",
    re.I,
)
_CONTACT = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bphone\b",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")


def test_passthrough_cents_ceil_without_a_second_markup():
    assert price_of(Decimal("920.7"), 1.0) == "$921"
    assert price_of(Decimal("920.7"), 2.7) != "$921"
    assert ceil_whole_dollars(Decimal("920.7")) == 921
    assert retail_whole_dollar(604, 2.7) == 1631
    assert retail_whole_dollar(504, 2.7) == 1361
    assert retail_whole_dollar(861, 2.7) == 2325
    assert retail_whole_dollar(1944, 2.7) == 5249
    assert retail_whole_dollar(475, 2.7) == 1283
    assert retail_whole_dollar(680, 2.7) == 1836
    assert retail_whole_dollar(320, 2.7) == 864
    assert retail_whole_dollar(3558, 2.7) == 9607


def test_catalog_entries_order_dates_and_passthrough():
    builders = load_builders(REPO / "data" / "builders.json")
    names = [row["name"] for row in builders]
    assert len(builders) == 180
    assert names == sorted(names, key=sort_key)
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    passthrough = set(load_passthrough_builders())
    by_name = {spec["name"]: spec for spec in BUILDERS}
    assert set(by_name) == set(NEIGHBORS)
    for name, (before, after) in NEIGHBORS.items():
        index = names.index(name)
        assert names[index - 1] == before
        assert names[index + 1] == after
        entry = builders[index]
        spec = by_name[name]
        assert entry["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert entry["price_list_date"] == spec["price_list_date"]
        if name in {"Beaverdam Outdoor", "Rustic Barrel Designs"}:
            assert entry["updated"] == "2026-12-28"
        else:
            assert entry["updated"] == "2026-12-17"
        assert "note" not in entry
        assert spec["title"] == (
            f"{name} Retail Price List, Effective "
            + {
                "Beaverdam Outdoor": "January 1, 2026",
                "Genuine Oak Designs": "July 1, 2025",
                "Rustic Barrel Designs": "April 1, 2026",
                "Salt Creek Tables": "January 1, 2026",
            }[name]
        )
        if spec["passthrough"]:
            assert multipliers[name] == 1.0
            assert name in passthrough
            assert is_retail_passthrough(name)
        else:
            assert multipliers[name] == 2.7
            assert name not in passthrough
            assert not is_retail_passthrough(name)
        assert (REPO / entry["pdf"]).is_file()


def test_committed_pdfs_are_finished_retail_only():
    for filename, spots in SPOTS.items():
        path = REPO / "sheets" / filename
        assert path.is_file()
        assert_pdfs_no_overlap([path])
        assert_pdfs_quality([path])
        assert find_text_past_right_margin(path) == []
        with pdfplumber.open(path) as doc:
            assert len(doc.pages) == PAGE_COUNTS[filename]
            assert all(page.width > page.height for page in doc.pages)
            body = "\n".join((page.extract_text() or "") for page in doc.pages)
        assert _CENTS.search(body) is None, filename
        assert "\u2014" not in body and "\u2013" not in body
        assert _FORBIDDEN.search(body) is None, filename
        assert _CONTACT.search(body) is None, filename
        assert "Eli Miller" not in body
        assert "3552" not in body
        assert "Senff" not in body
        assert "0740" not in body
        if filename == "Genuine_Oak_Designs.pdf":
            assert "1-5 in." not in body
        if filename == "Salt_Creek_Tables.pdf":
            assert "Bleachtone" in body
            assert "OCS-102" in body
        if filename == "Rustic_Barrel_Designs.pdf":
            assert "Add $135 for Distressing Tables" in body
            assert "Distressing Tables Add" not in body
        for token in spots:
            assert token in body, f"{filename} missing {token}"


def test_batch4_pdfs_have_no_3x_price_outliers():
    for filename in PAGE_COUNTS:
        path = REPO / "sheets" / filename
        with pdfplumber.open(path) as doc:
            for page in doc.pages:
                for table in page.extract_tables() or []:
                    cleaned = [
                        [(cell or "").replace("\n", " ") for cell in row]
                        for row in table
                        if row
                    ]
                    hits = find_row_price_outliers(cleaned)
                    assert hits == [], f"{filename} {hits}"
