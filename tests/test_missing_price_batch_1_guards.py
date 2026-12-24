"""Guards for the Missing-Price Batch 1 retail books.

Staged workbooks stay outside git. Regen checks skip when those files
are not on the machine. The committed PDFs are always checked.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.missing_price_batch_1_books import (
    BUILDERS,
    UPDATED,
    default_sources,
    forbidden_text,
    parse_builder,
    retail_ceil,
    write_retail_pdf,
)
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import (
    ADD_UPCHARGE_EXEMPT_PDFS,
    CALL_FOR_CONTACT_EXEMPT_PDFS,
    find_call_for_contact_wording,
    find_customer_contact_in_pdf,
    find_dealer_terms_in_pdf,
    find_pdf_markup_artifacts,
    find_text_past_right_margin,
)

REPO = Path(__file__).resolve().parents[1]

FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealers?\b|\bcosts?\b|markup|multiplier|net\s*30|net\s+price|"
    r"discontinued|approx|call\s+for|contact\s+us|\bcontact\b|password|suggested|"
    r"unfinished|quick\s+ship|#n/a|#ref!|#value!|\u2014|\u2013|--",
    re.I,
)
CENTS_RE = re.compile(r"\.00\b")
PRICE_RE = re.compile(r"\$[\d,]+")

PAGE_COUNTS = {
    "sheets/Dutch_Boy_Poly.pdf": 10,
    "sheets/Ashery_Oak.pdf": 19,
    "sheets/Black_Horse_Furniture.pdf": 16,
    "sheets/Brookside_Home_Furnishings.pdf": 101,
}

SPOTS = {
    "dutch-boy": ("AGC", "Adirondack Glider Chair", "$887", "$1,008", "$1,108", "Standard"),
    "ashery": ("BF-1648-DS", "Sofa Table", "$994", "Regular"),
    "black-horse": ("BBCST", "Chairside Table", "$543", "$640", "$765"),
    "brookside": ("MB2710K", "Bridgeport King Bed", "$4,657", "CO2710K", "$3,456", "RP2436", "$1,187"),
}


def _pdf_text(path: Path) -> str:
    with pdfplumber.open(path) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources(key))


def test_retail_ceil_is_applied_once():
    assert retail_ceil(Decimal("373")) == 1008
    assert retail_ceil(Decimal("328.24")) == 887
    assert retail_ceil(Decimal("368")) == 994
    assert retail_ceil(Decimal("201")) == 543
    assert retail_ceil(Decimal("1724.6308884131251")) == 4657
    assert retail_ceil(Decimal("1280")) == 3456


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        assert entry["updated"] == UPDATED == "2026-12-24"
        assert entry["price_list_date"] == spec["price_list_date"]
        assert multipliers[spec["name"]] == 2.7
        pdf_name = Path(spec["pdf"]).name
        assert pdf_name not in CALL_FOR_CONTACT_EXEMPT_PDFS
        assert pdf_name not in ADD_UPCHARGE_EXEMPT_PDFS


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_committed_pdf_headers_wording_and_spots(spec):
    pdf = REPO / spec["pdf"]
    text = _pdf_text(pdf)
    flat = " ".join(text.split())
    with pdfplumber.open(pdf) as doc:
        pages = len(doc.pages)
    assert pages == PAGE_COUNTS[spec["pdf"]]
    assert spec["title"] in text
    assert "Updated Dec 24, 2026" in text
    assert spec["subtitle"] in text
    assert not FORBIDDEN_RE.search(text)
    assert not CENTS_RE.search(text)
    assert "#N/A" not in text
    assert "#REF!" not in text
    assert "#VALUE!" not in text
    for token in SPOTS[spec["key"]]:
        assert token in flat, token
    assert PRICE_RE.search(text)


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_committed_pdf_quality(spec):
    pdf = REPO / spec["pdf"]
    assert find_pdf_markup_artifacts(pdf) == []
    assert find_text_past_right_margin(pdf) == []
    assert find_dealer_terms_in_pdf(pdf) == []
    assert find_customer_contact_in_pdf(pdf) == []
    assert find_call_for_contact_wording(pdf) == []


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_source_parse_when_present(spec):
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} workbook is not on this machine")
    rows = parse_builder(spec["key"])
    assert forbidden_text(rows) == []
    flat = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
    for token in SPOTS[spec["key"]]:
        assert token in flat, token
    priced = [
        row
        for row in rows
        if row.cells and any(str(c).startswith("$") for c in row.cells)
    ]
    assert priced
    missing = [
        row.cells
        for row in rows
        if row.cells
        and row.cells[0] not in {"SKU", "Model", "Item", "Part #", "Unit #", "Size", "Description", "Option"}
        and not any(str(c).startswith("$") or str(c).endswith("%") or str(c) == "N/C" for c in row.cells)
        and any(ch.isdigit() for ch in str(row.cells[0]))
        and len(row.cells) > 2
    ]
    assert missing == []


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_regen_matches_committed_pdf(spec, tmp_path: Path):
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} workbook is not on this machine")
    rows = parse_builder(spec["key"])
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_retail_pdf(rows, first, builder_name=spec["name"], title=spec["title"])
    write_retail_pdf(rows, second, builder_name=spec["name"], title=spec["title"])
    committed = (REPO / spec["pdf"]).read_bytes()
    assert first.read_bytes() == second.read_bytes() == committed
