"""Guards for archive batch 3 (five finished retail books).

Prices pass through at 1.0. Creative Wood Design cents round up to the
next whole dollar. Catalog and PDF checks read the committed price book.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber

from scripts.archive_batch3_book import BUILDERS, _title_heading, ceil_whole_dollars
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
    "Schwartz_Woodworking.pdf": 63,
    "Weavers_Custom_Finishing.pdf": 96,
}

SPOTS = {
    "A_J_Woodworking.pdf": ("AJW1LWB", "$1,332", "AJW2LWD", "$1,726", "AJW4LWC", "$900"),
    "Creative_Wood_Design.pdf": ("Marble Towel Holder", "$26", "$23", "$22", "Sofa Mate", "$365", "$608"),
    "Schwartz_Creations.pdf": ("SC-66W", "$10,668", "SC-54W", "$10,184"),
    "Schwartz_Woodworking.pdf": ("ABD72", "$5,071", "FHDR6", "$49", "Adessa King", "$3,475"),
    "Weavers_Custom_Finishing.pdf": ("1-A Coffee Table", "$807", "$888", "36x48 HV ST", "$1,158"),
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
    assert len(builders) == 176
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
        assert entry["updated"] == "2026-12-16"
        assert "note" not in entry
        assert spec["title"] == f"{name} Retail Price List"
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
