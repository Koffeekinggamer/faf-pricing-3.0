"""Guards for the Savannah Batch E retail price lists.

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
from scripts.savannah_batch_e_books import (
    BUILDERS,
    MULTIPLIER,
    UPDATED,
    _blank_outlier_prices,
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
CENTS_RE = re.compile(r"\.00\b")

PAGE_COUNTS = {
    "sheets/Wengerd_Wood_Products.pdf": 154,
    "sheets/Hershy_Way_LTD.pdf": 6,
    "sheets/Hoosier_Poly.pdf": 7,
}

SPOTS = {
    "Wengerd Wood Products": ("3101", "$449", "$476", "$589", "OAK", "BROWN MAPLE"),
    "Hershy Way LTD": ("C6100", "Rocker (UPS)", "$511", "PolyAR76", "$2,957", "$3,235"),
    "Hoosier Poly": ("901", "Addison Counter Glider", "$851", "Dining", "Counter", "Bar"),
}

CONTINUATION = {
    "Wengerd Wood Products": ("OAK", "BROWN MAPLE", "CHERRY"),
    "Hershy Way LTD": ("Model #", "Description", "Price"),
    "Hoosier Poly": ("Item #", "Description", "Dining"),
}


def _pdf_pages(pdf: Path) -> list[str]:
    with pdfplumber.open(pdf) as doc:
        return [page.extract_text() or "" for page in doc.pages]


def _norm_space(text: str) -> str:
    return re.sub(r"\s+", " ", text)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources()[key].values())


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(166, MULTIPLIER) == 449
    assert retail_ceil(189, MULTIPLIER) == 511
    assert retail_ceil(315, MULTIPLIER) == 851
    assert retail_ceil(1095, MULTIPLIER) == 2957
    assert retail_ceil(18, MULTIPLIER) == 49


def test_outlier_check_blanks_only_the_bad_middle_price():
    kept, blanked = _blank_outlier_prices([1122.66, 112.266, 1369.872])
    assert blanked == [1]
    assert kept[1] is None
    high, high_blanked = _blank_outlier_prices([199, 2331, 231, 215])
    assert high_blanked == [1]
    assert high[1] is None


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        assert entry["updated"] == UPDATED == "2026-12-21"
        assert entry["price_list_date"] == spec["price_list_date"]
        assert multipliers[spec["name"]] == 2.7
        pdf_name = Path(spec["pdf"]).name
        assert pdf_name not in CALL_FOR_CONTACT_EXEMPT_PDFS
        assert pdf_name not in ADD_UPCHARGE_EXEMPT_PDFS


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_committed_pdf_headers_wording_and_spots(spec):
    pdf = REPO / spec["pdf"]
    pages = _pdf_pages(pdf)
    blob = "\n".join(pages)
    flat = _norm_space(blob)
    assert len(pages) == PAGE_COUNTS[spec["pdf"]]
    assert spec["title"] in blob
    assert "Updated Dec 21, 2026" in blob
    assert spec["subtitle"] in blob
    assert not FORBIDDEN_RE.search(blob)
    assert not DASH_RE.search(blob)
    assert not CENTS_RE.search(blob)
    assert all(page.strip() for page in pages)
    assert "#N/A" not in blob
    assert "#REF!" not in blob
    assert "#VALUE!" not in blob
    for token in SPOTS[spec["name"]]:
        assert token in flat, token

    markers = CONTINUATION[spec["name"]]
    headed = [
        text
        for text in pages
        if "$" in text and all(marker in _norm_space(text) for marker in markers)
    ]
    assert len(headed) >= 2


def test_wengerd_drops_quick_ship_and_repeats_wood_headers():
    pages = _pdf_pages(REPO / "sheets" / "Wengerd_Wood_Products.pdf")
    blob = "\n".join(pages)
    flat = _norm_space(blob)
    assert "quick ship" not in blob.casefold()
    assert "1.75 yds per chair" in blob
    assert "C.O.M - Deduct $54" in blob
    assert "For Customer Own Material - deduct $27" in blob
    assert "Birch Wood Now Available, Use Brown Maple Prices" in blob
    priced = [text for text in pages if "3101" in text or "42\" x 60\" Solid Top" in text]
    assert priced
    assert all("OAK" in text and "BROWN MAPLE" in text for text in priced)
    assert "BARLETTE" in flat and "RECLAIMED LUMBER" in flat
    assert "$2,700" in flat


def test_hershy_restores_descriptions_and_poly_headers():
    pages = _pdf_pages(REPO / "sheets" / "Hershy_Way_LTD.pdf")
    blob = "\n".join(pages)
    flat = _norm_space(blob)
    assert "Cypress & Treated" in blob
    assert "Poly Aurora" in blob
    assert "Poly Eclipse" in blob
    assert "Rocker (UPS)" in flat
    assert "Adirondack Chair (UPS)" in flat
    aurora = [text for text in pages if "PolyAR76" in text]
    eclipse = [text for text in pages if "POLY35" in text or "P4472D" in text]
    assert aurora and all("Woodgrain/Brights" in text and "Model #" in text for text in aurora)
    assert eclipse and all("Woodgrains/Brights" in text and "Description" in text for text in eclipse)
    assert "POLY35" in flat and "$1,110" in flat and "$1,302" in flat


def test_hoosier_restores_descriptions_and_height_headers():
    pages = _pdf_pages(REPO / "sheets" / "Hoosier_Poly.pdf")
    blob = "\n".join(pages)
    flat = _norm_space(blob)
    assert "DESCRIPTION --" not in blob
    assert "Addison Counter Glider" in flat
    assert "42 x 96 Rectangle" in flat
    assert "$1,745" in flat
    assert "Dining" in flat and "Counter" in flat and "Bar" in flat and "Ht" in flat
    assert "24\"" in flat and "30\"" in flat and "36\"" in flat
    assert "Swing-out cup holders" in flat and "$49" in flat
    priced = [text for text in pages if "$" in text]
    assert priced
    assert all("Item #" in text and "Description" in text for text in priced)


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_regen_matches_committed_pdf(spec, tmp_path: Path):
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} sources are not on this machine")
    rows = process_builder(spec["key"])
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_retail_pdf(spec["key"], rows, first)
    write_retail_pdf(spec["key"], rows, second)
    committed = (REPO / spec["pdf"]).read_bytes()
    assert first.read_bytes() == second.read_bytes() == committed
