"""Guards for archive batch 3 (five finished retail books).

A&J, Creative Wood Design, Schwartz Creations, and Schwartz Woodworking
pass through at 1.0. Creative Wood Design cents round up to the next whole
dollar, and only the single-unit price is kept. Weavers Custom Finishing
is 2.7, rounded up once. Catalog and PDF checks read the committed price book.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber

from scripts.archive_batch3_book import (
    BUILDERS,
    _title_heading,
    ceil_whole_dollars,
    find_row_price_outliers,
)
from scripts.pricing_lib import retail_whole_dollar
from scripts.builders_data import load_builders, slugify, sort_key
from scripts.multipliers_data import is_retail_passthrough, load_multipliers, load_passthrough_builders
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality, find_text_past_right_margin

REPO = Path(__file__).resolve().parents[1]

NEIGHBORS = {
    "A&J Woodworking": ("200 Woodcraft", "A&L Furniture (OH)"),
    "Creative Wood Design": ("Countryside Tables", "Criswell Furniture"),
    "Schwartz Creations": ("Schrock's Furniture", "Schwartz Woodworking"),
    "Schwartz Woodworking": ("Schwartz Creations", "Sharp Run Wood"),
    "Weavers Custom Finishing": ("Walnut Lane Poly", "Wengerd Wood Products"),
}

PAGE_COUNTS = {
    "A_J_Woodworking.pdf": 27,
    "Creative_Wood_Design.pdf": 14,
    "Schwartz_Creations.pdf": 30,
    "Schwartz_Woodworking.pdf": 57,
    "Weavers_Custom_Finishing.pdf": 95,
}

SPOTS = {
    "A_J_Woodworking.pdf": ("AJW1LWB", "$1,332", "AJW2LWD", "$1,726", "AJW4LWC", "$900"),
    "Creative_Wood_Design.pdf": ("Marble Towel Holder", "$26", "Sofa Mate", "$365", "$608"),
    "Schwartz_Creations.pdf": ("SC-66W", "$10,668", "SC-54W", "$10,184"),
    "Schwartz_Woodworking.pdf": ("ABD72", "$5,071", "FHDR6", "$49", "Adessa King", "$3,475"),
    "Weavers_Custom_Finishing.pdf": (
        "1-P Small Writing Table",
        "$951",
        "$1,045",
        "$1,140",
        "$967",
        "1-A Coffee Table",
        "$808",
        "1-ASQ Coffee Table",
        "$1,132",
        "36x48 HV ST",
        "$1,159",
        "$2,341",
        "$2,987",
        "$270",
        "$351",
    ),
}

_FORBIDDEN = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*|"
    r"passwords?|suggested|unfinished)\b"
    r"|net\s*30"
    r"|net\s*price"
    r"|call\s+for"
    r"|contact\s+us"
    r"|[\u2013\u2014]",
    re.I,
)
_CONTACT = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bphone\b(?!\s+(?:holder|stand)s?\b)",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")


def test_aj_headings_keep_skus_uppercase():
    assert _title_heading("BENCHES, AJW1LWB Lattice Weave Bench") == (
        "Benches, AJW1LWB Lattice Weave Bench"
    )
    path = REPO / "sheets" / "A_J_Woodworking.pdf"
    with pdfplumber.open(path) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert re.search(r"\bAjw", body) is None
    assert "AJW1LWB Lattice Weave Bench" in body


def test_creative_keeps_only_the_single_unit_price():
    path = REPO / "sheets" / "Creative_Wood_Design.pdf"
    with pdfplumber.open(path) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert re.search(r"\bcases?\b", body, re.I) is None
    assert re.search(r"12\s*\+", body) is None
    assert re.search(r"120\s*\+", body) is None
    assert re.search(r"per\s+case", body, re.I) is None
    assert "Counter Display" not in body
    assert re.search(r"Marble Towel Holder Mix or", body)
    assert re.search(r"(?m)^match$", body)
    assert "$26" in body


def test_weavers_floor_is_two_point_seven_once():
    assert retail_whole_dollar(950, 2.7) == 2565
    assert retail_whole_dollar(1045, 2.7) == 2822
    assert retail_whole_dollar(1139, 2.7) == 3076
    assert retail_whole_dollar(967, 2.7) == 2611
    assert retail_whole_dollar(807, 2.7) == 2179
    assert retail_whole_dollar(1158, 2.7) == 3127
    spec = next(row for row in BUILDERS if row["name"] == "Weavers Custom Finishing")
    assert spec["multiplier"] == 2.7
    assert spec["passthrough"] is False


def test_farmhouse_availability_is_a_note():
    path = REPO / "sheets" / "Schwartz_Creations.pdf"
    with pdfplumber.open(path) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert "Only available" not in body
    assert "SC-60 and SC-50 Farmhouse: available in Oak, Brown Maple and Rustic Hickory only." in body
    assert "Corner units (SC-050C, SC-061C): available in Oak and Rustic Hickory only." in body
    assert "SC-54 and SC-66 Farmhouse: available in Oak, Rustic Hickory and Brown Maple only." in body
    assert "SC-3848, SC-3860, and SC-3872 Farmhouse Bookcase: available in Oak and Rustic Hickory only." in body
    assert "$9,877" in body and "$10,336" in body
    assert "30,872" not in body and "30872" not in body
    assert (
        "SC-65 Harvest in Rustic QSWO or Sap Cherry: price pending vendor confirmation."
        in body
    )
    assert "Schwartz Creations Retail Price List, Effective April 1, 2025" in body
    assert "Wall Units" in body
    assert "WALL UNITS" not in body
    for line in body.splitlines():
        assert line.strip() not in {"2025", "2026"}
        assert "--" not in line
        if "available" in line.casefold() or "pending" in line.casefold():
            assert "$" not in line


def test_schwartz_woodworking_drops_included_finishing_charge():
    path = REPO / "sheets" / "Schwartz_Woodworking.pdf"
    with pdfplumber.open(path) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert "Finishing charge" not in body
    assert "Included finishing" not in body
    assert "Barnwood texture" in body
    assert "$5,071" in body
    assert "$49" in body


def test_creative_drops_dealer_display_kits():
    path = REPO / "sheets" / "Creative_Wood_Design.pdf"
    with pdfplumber.open(path) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert re.search(r"display kit", body, re.I) is None
    assert "Counter Display" not in body


def test_creative_cents_round_up_to_the_next_dollar():
    assert ceil_whole_dollars(Decimal("25.65")) == 26
    assert ceil_whole_dollars(Decimal("22.95")) == 23
    assert ceil_whole_dollars(Decimal("21.60")) == 22
    assert ceil_whole_dollars(Decimal("550.80")) == 551
    assert ceil_whole_dollars(Decimal("364.50")) == 365
    assert ceil_whole_dollars(Decimal("15.00")) == 15
    assert ceil_whole_dollars(Decimal("1332")) == 1332


def test_catalog_entries_order_dates_and_passthrough():
    builders = load_builders(REPO / "data" / "builders.json")
    names = [row["name"] for row in builders]
    assert len(builders) == 180
    assert names == sorted(names, key=sort_key)
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    passthrough = set(load_passthrough_builders())
    by_name = {spec["name"]: spec for spec in BUILDERS}
    assert set(by_name) == set(NEIGHBORS)
    assert "AJ's Furniture" in names
    assert "A&J Woodworking" in names
    aj = next(row for row in builders if row["name"] == "AJ's Furniture")
    assert aj["pdf"] != "sheets/A_J_Woodworking.pdf"
    for name, (before, after) in NEIGHBORS.items():
        index = names.index(name)
        assert names[index - 1] == before
        assert names[index + 1] == after
        entry = builders[index]
        spec = by_name[name]
        slug = slugify(name)
        assert entry["pdf"] == f"sheets/{slug}.pdf"
        assert entry["price_list_date"] == spec["price_list_date"]
        expected_updated = "2026-12-28" if name == "Weavers Custom Finishing" else "2026-12-16"
        assert entry["updated"] == expected_updated
        assert "note" not in entry
        if name == "Schwartz Creations":
            assert spec["title"] == (
                "Schwartz Creations Retail Price List, Effective April 1, 2025"
            )
        else:
            assert spec["title"] == f"{name} Retail Price List"
        if name == "Weavers Custom Finishing":
            assert multipliers[name] == 2.7
            assert name not in passthrough
            assert not is_retail_passthrough(name)
        else:
            assert multipliers[name] == 1.0
            assert name in passthrough
            assert is_retail_passthrough(name)
        assert "wholesale" not in name.casefold()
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
        assert "Price (2)" not in body
        assert "unfinished" not in body.casefold()
        for token in spots:
            assert token in body, f"{filename} missing {token}"


def test_batch3_pdfs_have_no_3x_price_outliers():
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
