"""Guards for archive batch 2 (five retail books) and the shared pricing rules.

Fixture amounts are the published wholesale figures these sheets multiply.
Catalog and PDF checks read the committed price book.
"""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber

from scripts.archive_batch2_book import (
    BUILDERS,
    finished_plus_add_retail,
    polish,
    should_drop_text,
)
from scripts.builders_data import load_builders, slugify, sort_key
from scripts.multipliers_data import is_retail_passthrough, load_multipliers, load_passthrough_builders
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality, find_text_past_right_margin
from scripts.pricing_lib import retail_whole_dollar

REPO = Path(__file__).resolve().parents[1]

NEIGHBORS = {
    "Gable Valley": ("Frog Pond Furniture", "Genuine Oak Designs"),
    "Glenmont Furniture Company": ("Genuine Oak Designs", "Heritage Wood Designs"),
    "Hickory Lane Woodworking": ("Hershy Way LTD", "Hillside Chair"),
    "Hobby Hill Woodworking": ("Hilltop Hickory Furniture", "Hochstetler Lawn Furniture"),
    "Pioneer Woodworking": ("Pines Wood Creations", "Playmor"),
}

PAGE_COUNTS = {
    "Gable_Valley.pdf": 3,
    "Glenmont_Furniture_Company.pdf": 90,
    "Hickory_Lane_Woodworking.pdf": 27,
    "Hobby_Hill_Woodworking.pdf": 14,
    "Pioneer_Woodworking.pdf": 12,
}

SPOTS = {
    "Hickory_Lane_Woodworking.pdf": (
        "Arlington Side Chair",
        "$406",
        "Athens Side Chair",
        "$621",
        "Richfield Side Chair",
        "$441",
        "$498",
        "$670",
        "$81",
        "$135",
        "$108",
    ),
    "Hobby_Hill_Woodworking.pdf": ("712SB", "$49", "SNEST", "$678", "Pie Safes - Finished"),
    "Pioneer_Woodworking.pdf": (
        "Millcreek Side Chair",
        "$306",
        "Splendor side with fabric",
        "$621",
        "Post Mission side",
        "$484",
        "Two Slat swivel bar side",
        "$384",
    ),
    "Gable_Valley.pdf": ("Cuyahoga", "$2,254", "Brush Creek", "$1,404", "Heartland", "$2,484"),
    "Glenmont_Furniture_Company.pdf": ("CR2399", "$2,757", "$405", "$621", "#2"),
}

_FORBIDDEN = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*|passwords?|unfinished)\b"
    r"|net\s*30"
    r"|call\s+for"
    r"|contact\s+us"
    r"|[\u2013\u2014]",
    re.I,
)
_CONTACT = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")


def test_markup_rounds_up_once_and_pioneer_adds_before_that_round():
    # Hickory Arlington side chair, oak, source page 2, $413.
    assert retail_whole_dollar(413, 2.7) == 1116
    # Hobby 712SB finished oak, $17.85.
    assert retail_whole_dollar(17.85, 2.7) == 49
    # Glenmont CR2399 red oak $1,021.0095, series adds $150 and $230.
    assert retail_whole_dollar(1021.0095, 2.7) == 2757
    assert retail_whole_dollar(150, 2.7) == 405
    assert retail_whole_dollar(230, 2.7) == 621
    # Chair finish dollars and drawer options.
    assert retail_whole_dollar(16, 2.7) == 44
    assert retail_whole_dollar(12, 2.7) == 33
    assert retail_whole_dollar(22, 2.7) == 60
    assert retail_whole_dollar(18, 2.7) == 49
    # Pioneer Millcreek arm chair oak is $96.767625 plus a $35 finish add.
    # Adding first rounds to $356. Rounding each part first would total $357.
    assert finished_plus_add_retail(96.767625, 35) == 356
    assert retail_whole_dollar(96.767625, 2.7) + retail_whole_dollar(35, 2.7) == 357
    # Splendor is already finished. $230 x 2.7.
    assert retail_whole_dollar(230, 2.7) == 621
    # A percent is not a dollar charge.
    assert "10%" in polish("Brown Maple 10%")


def test_customer_wording_drops_dealer_terms():
    assert polish("10\u201324 in.") == "10 to 24 in."
    assert "\u2014" not in polish("oak\u2014cherry")
    assert polish("Approx. 18 wide") == "18 wide"
    assert should_drop_text("2026 Wholesale Price List")
    assert should_drop_text("Contact us")
    assert should_drop_text("CONFIDENTIAL")
    assert should_drop_text("password pw9210")
    assert not should_drop_text("Arlington Side Chair")


def test_catalog_entries_order_dates_and_multipliers():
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
        slug = slugify(name)
        assert entry["pdf"] == f"sheets/{slug}.pdf"
        assert entry["price_list_date"] == spec["price_list_date"]
        if name in {
            "Glenmont Furniture Company",
            "Hickory Lane Woodworking",
            "Hobby Hill Woodworking",
            "Pioneer Woodworking",
        }:
            assert entry["updated"] == "2026-12-28"
        else:
            assert entry["updated"] == "2026-12-16"
        assert "note" not in entry
        assert spec["title"] == f"{name} Retail Price List"
        assert multipliers[name] == spec["multiplier"]
        if name == "Gable Valley":
            assert name in passthrough
            assert is_retail_passthrough(name)
            assert multipliers[name] == 1.0
        else:
            assert name not in passthrough
            assert multipliers[name] == 2.7
        assert (REPO / entry["pdf"]).is_file()


def test_committed_pdfs_wording_margins_and_spots():
    for filename, spots in SPOTS.items():
        path = REPO / "sheets" / filename
        assert path.is_file()
        assert_pdfs_no_overlap([path])
        assert_pdfs_quality([path])
        assert find_text_past_right_margin(path) == []
        with pdfplumber.open(path) as doc:
            assert len(doc.pages) == PAGE_COUNTS[filename]
            body = "\n".join((page.extract_text() or "") for page in doc.pages)
        assert _CENTS.search(body) is None
        assert "\u2014" not in body and "\u2013" not in body
        assert _FORBIDDEN.search(body) is None, filename
        assert _CONTACT.search(body) is None, filename
        assert "Price (2)" not in body
        for token in spots:
            assert token in body, f"{filename} missing {token}"
