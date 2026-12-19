"""Guards for the Savannah Batch A retail price lists.

The staged workbooks stay outside git. Regen checks skip when those files
are not on the machine. The committed PDFs are always checked.
"""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import (
    ADD_UPCHARGE_EXEMPT_PDFS,
    CALL_FOR_CONTACT_EXEMPT_PDFS,
)
from scripts.savannah_batch_a_books import (
    BUILDERS,
    MULTIPLIER,
    UPDATED,
    default_sources,
    process_builder,
    retail_ceil,
    write_retail_pdf,
)

REPO = Path(__file__).resolve().parents[1]

FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|suggested|unfinished|quick\s*ships?|quickships?)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|\bcontact\b",
    re.I,
)
DASH_RE = re.compile(r"[\u2010-\u2015\u2212]|--")
CENTS_RE = re.compile(r"\$[\d,]+\.\d{2}")
SHEET_LABEL_RE = re.compile(r"(?i)\bsheet\s*\d+\b")

PAGE_COUNTS = {
    "sheets/Buckeye_Rockers.pdf": 10,
    "sheets/Criswell_Furniture.pdf": 143,
    "sheets/Crystal_Valley_Hardwoods.pdf": 27,
    "sheets/Ebony_Woodworking.pdf": 7,
    "sheets/Hillside_Chair.pdf": 15,
    "sheets/Indian_Trail_Furniture.pdf": 65,
    "sheets/INTEG_Wood_Products.pdf": 17,
}

# Markers that belong on product-table pages. Option and note pages can
# carry dollar amounts without a wood-price grid.
TABLE_MARKERS = {
    "Buckeye Rockers": ("Clark Executive Desk Chair", "Fabric", "Leather", "Walnut"),
    "Criswell Furniture": ("CWF2611", "Oak", "Cherry"),
    "Crystal Valley Hardwoods": ("AD1624E", "RED", "Walnut"),
    "Ebony Woodworking": ("BLM44X54RA", "Wormy", "Walnut"),
    "Hillside Chair": ("Side Chair", "Oak"),
    "Indian Trail Furniture": ("ITAB-032-T-CB", "Cherry", "Oak"),
    "INTEG Wood Products": ("5200", "Oak", "Walnut"),
}

CONTINUATION = {
    "Buckeye Rockers": ("Bar Chairs", "Fabric", "Leather", "Walnut"),
    "Criswell Furniture": ("Oak", "Cherry"),
    "Crystal Valley Hardwoods": ("RED", "Walnut", "1/4"),
    "Ebony Woodworking": ("Wormy", "Walnut"),
    "Hillside Chair": ("Oak", "Item"),
    "Indian Trail Furniture": ("Item #", "Cherry"),
    "INTEG Wood Products": ("Oak", "Walnut", "Item #"),
}

SPOTS = {
    "Buckeye Rockers": ("CE58", "Clark Executive Desk Chair", "$1,793"),
    "Criswell Furniture": ("CWF2611", "Tall Dresser", "$3,853"),
    "Crystal Valley Hardwoods": ("AD1624E", "End Table", "$794"),
    "Ebony Woodworking": ("BLM44X54RA", "Big Leaf Maple", "$6,075"),
    "Hillside Chair": ("AC364", "Side Chair", "$349"),
    "Indian Trail Furniture": ("ITAB-032-T-CB", "Complete Bed", "$3,141"),
    "INTEG Wood Products": ("5200", "45", "$7,574"),
}


def _pdf_pages(pdf: Path) -> list[str]:
    with pdfplumber.open(pdf) as doc:
        return [page.extract_text() or "" for page in doc.pages]


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources()[key].values())


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(664, MULTIPLIER) == 1793
    assert retail_ceil(1163, MULTIPLIER) == 3141
    assert retail_ceil(1427, MULTIPLIER) == 3853
    assert retail_ceil(294, MULTIPLIER) == 794


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        assert entry["updated"] == UPDATED == "2026-12-18"
        assert multipliers[spec["name"]] == 2.7
        pdf_name = Path(spec["pdf"]).name
        assert pdf_name not in CALL_FOR_CONTACT_EXEMPT_PDFS
        assert pdf_name not in ADD_UPCHARGE_EXEMPT_PDFS


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_committed_pdf_headers_wording_and_spots(spec):
    pdf = REPO / spec["pdf"]
    pages = _pdf_pages(pdf)
    blob = "\n".join(pages)
    assert len(pages) == PAGE_COUNTS[spec["pdf"]]
    assert spec["title"] in blob
    assert "Updated Dec 18, 2026" in blob
    assert not FORBIDDEN_RE.search(blob)
    assert not DASH_RE.search(blob)
    assert not CENTS_RE.search(blob)
    assert not SHEET_LABEL_RE.search(blob)
    assert "------" not in blob

    start_markers = TABLE_MARKERS[spec["name"]]
    assert any(all(marker in text for marker in start_markers) for text in pages)

    cont = CONTINUATION[spec["name"]]
    headed = [text for text in pages if all(marker in text for marker in cont)]
    assert len(headed) >= 2

    for token in SPOTS[spec["name"]]:
        assert token in blob, token


def test_buckeye_descriptions_and_leather_price():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Buckeye_Rockers.pdf"))
    assert "Clark Executive Desk Chair" in blob
    assert "L110 LAZY GREY" in blob
    assert "$11" in blob
    assert "Sheet1" not in blob
    assert "Heartland Ultra" in blob
    assert "Rustic Qswo" in blob
    assert "Priority Order" in blob
    assert "Combo Disc" in blob
    assert "Half Hide add" in blob
    for banned in (
        "Quantity Pricing",
        "5, 9 hides",
        "10, 19 hides",
        "20, 29 hides",
        "30 + hides",
        "Qty Disc",
        "Quantity Disc",
        "Qty discount",
        "Leather Sample Tools",
        "LEA-SAM",
        "NAIL-T BRD",
        "book per retail location is free",
        "50+ singles",
    ):
        assert banned not in blob, banned


def test_hillside_option_notes_are_retail():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Hillside_Chair.pdf"))
    assert "Profile Comfort Seat - Add $27" in blob
    assert "Leather Seat - Add $122" in blob
    assert "Double X Leather Seat & Back - Add $297" in blob
    assert "150%" in blob
    assert "Sheet3" not in blob
    assert "Sheet10" not in blob


def test_crystal_collection_titles_match_items():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Crystal_Valley_Hardwoods.pdf"))
    assert "ANZELLE - Occasional" in blob
    assert blob.index("ANZELLE - Occasional") < blob.index("AN1624E")
    assert "BRADY - Occasional" in blob
    assert blob.index("BRADY - Occasional") < blob.index("BD1626E")
    assert "FINISHED" not in blob


def test_criswell_pull_note_is_whole_dollars():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Criswell_Furniture.pdf"))
    assert ".oo" not in blob
    assert "$3.00" not in blob
    assert "Quick Ship" not in blob
    assert "cost of stain" not in blob.casefold()


def test_ebony_placeholders_are_not_dashes():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Ebony_Woodworking.pdf"))
    assert "N/A" in blob
    assert "Item #" in blob
    # The item number is not repeated as the description lead-in.
    assert "BLM44X54RA BLM44X54RA" not in blob


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_regen_matches_committed_pdf(spec, tmp_path: Path):
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} workbooks are not on this machine")
    rows = process_builder(spec["key"])
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_retail_pdf(spec["key"], rows, first)
    write_retail_pdf(spec["key"], rows, second)
    committed = (REPO / spec["pdf"]).read_bytes()
    assert first.read_bytes() == second.read_bytes() == committed
