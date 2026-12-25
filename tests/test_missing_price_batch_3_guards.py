"""Guards for the Missing-Price Batch 3 retail books.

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
from scripts.dealer_book import RowKind
from scripts.missing_price_batch_3_books import (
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
    r"unfinished|quick\s+ship|#n/a|#ref!|#value!|\u2014|\u2013|--|\bfax\b",
    re.I,
)
CENTS_RE = re.compile(r"\.00\b")
PRICE_RE = re.compile(r"\$[\d,]+")

PAGE_COUNTS = {
    "sheets/Hilltop_Hickory_Furniture.pdf": 64,
    "sheets/Fireside_Log.pdf": 14,
    "sheets/Nisley_Cabinet_LLC.pdf": 79,
    "sheets/J_M_Woodworking.pdf": 21,
}

PRICED_ROWS = {
    "hilltop": 717,
    "fireside": 258,
    "nisley": 1534,
    "jm": 296,
}

SPOTS = {
    "hilltop": ("1101", "$694", "$767", "1101A", "$775"),
    "fireside": ("LR700", "$5,130", "$5,344", "$6,702", "LR701", "$1,234", "LR702", "$1,172", "LR703", "$1,091"),
    "nisley": ("532-SR-K", "$2,044", "$2,115", "$2,430", "420-SR-F", "$2,849", "$2,989", "$3,440"),
    "jm": ("2800WH", "$2,768", "2600WH", "$932", "2500WH", "$837", "2700WH", "$2,403"),
}


def _pdf_text(path: Path) -> str:
    with pdfplumber.open(path) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources(key))


def test_retail_ceil_is_applied_once():
    assert retail_ceil(Decimal("257")) == 694
    assert retail_ceil(Decimal("284")) == 767
    assert retail_ceil(Decimal("287")) == 775
    assert retail_ceil(Decimal("1900")) == 5130
    assert retail_ceil(Decimal("1979")) == 5344
    assert retail_ceil(Decimal("2482")) == 6702
    assert retail_ceil(Decimal("457")) == 1234
    assert retail_ceil(Decimal("52")) == 141
    assert retail_ceil(Decimal("757")) == 2044
    assert retail_ceil(Decimal("783")) == 2115
    assert retail_ceil(Decimal("900")) == 2430
    assert retail_ceil(Decimal("1055")) == 2849
    assert retail_ceil(Decimal("1107")) == 2989
    assert retail_ceil(Decimal("1274")) == 3440
    assert retail_ceil(Decimal("1025")) == 2768
    assert retail_ceil(Decimal("345")) == 932
    assert retail_ceil(Decimal("310")) == 837
    assert retail_ceil(Decimal("890")) == 2403


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        assert entry["updated"] == UPDATED == "2026-12-25"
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
    assert "Updated Dec 25, 2026" in text
    assert spec["subtitle"] in text
    assert not FORBIDDEN_RE.search(text)
    assert not CENTS_RE.search(text)
    assert "#N/A" not in text
    assert "#REF!" not in text
    assert "#VALUE!" not in text
    for token in SPOTS[spec["key"]]:
        assert token in flat, token
    assert PRICE_RE.search(text)


def test_hilltop_each_sku_once_with_2026_retail():
    text = _pdf_text(REPO / "sheets" / "Hilltop_Hickory_Furniture.pdf")
    assert len(re.findall(r"(?m)^1101\b", text)) == 1
    assert text.count("1101A") == 1
    assert "$2,973" not in text
    assert "2024 prices" not in text
    assert "2% increase" not in text
    for sku in ("1348-2", "1348-4", "1348-6", "1635-HBO", "6629T/T", "W1951-01", "W2473-01"):
        assert sku in text, sku
        line = next(ln for ln in text.splitlines() if sku in ln)
        assert "$" in line, line


def test_fireside_item_prices_are_separate_from_stain_adds():
    text = _pdf_text(REPO / "sheets" / "Fireside_Log.pdf")
    lr700 = next(ln for ln in text.splitlines() if ln.startswith("LR700 "))
    assert "$5,130" in lr700 and "$5,344" in lr700 and "$6,702" in lr700
    lr701 = next(ln for ln in text.splitlines() if ln.startswith("LR701 "))
    assert "$1,234" in lr701
    assert lr701.index("$1,234") < lr701.index("$141")
    assert "Sofa $1,769" in text
    assert "Loveseat $1,202" in text
    assert "Chair $654" in text


def test_nisley_storage_rail_upgrades_are_priced():
    text = _pdf_text(REPO / "sheets" / "Nisley_Cabinet_LLC.pdf")
    skus = set(re.findall(r"\b\d{2,4}-(?:SR|FDS)-[A-Z]\b", text))
    assert len(skus) == 27
    for sku in sorted(skus):
        line = next(ln for ln in text.splitlines() if sku in ln)
        assert "$" in line, line
    rail = next(ln for ln in text.splitlines() if "420-SR-F" in ln)
    assert "Not Available" not in rail
    assert "Full 9 Drawers" in rail


def test_jm_wyndham_hills_rl_base_prices():
    text = _pdf_text(REPO / "sheets" / "J_M_Woodworking.pdf")
    expected = {
        "2800WH": "$2,768",
        "2600WH": "$932",
        "2500WH": "$837",
        "2700WH": "$2,403",
    }
    for sku, price in expected.items():
        line = next(ln for ln in text.splitlines() if ln.startswith(sku + " "))
        assert price in line, line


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
    if spec["key"] != "nisley":
        assert forbidden_text(rows) == []
    flat = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
    for token in SPOTS[spec["key"]]:
        assert token in flat, token
    priced = [
        row
        for row in rows
        if row.kind == RowKind.WIDE and any(str(c).startswith("$") for c in row.cells)
    ]
    assert len(priced) == PRICED_ROWS[spec["key"]]
    missing = [
        row.cells
        for row in rows
        if row.kind == RowKind.WIDE
        and row.cells
        and not any(
            "$" in str(c) or str(c).endswith("%") or str(c) == "N/C" for c in row.cells
        )
        and any(ch.isdigit() for ch in str(row.cells[0]))
        and str(row.cells[0]) not in {"Item #", "Size", "SKU", "Order Code", "Item"}
    ]
    assert missing == []
    if spec["key"] == "nisley":
        return
    prev_note = False
    for row in rows:
        if row.kind == RowKind.PROSE:
            prev_note = True
            continue
        if row.kind == RowKind.WIDE:
            cells = [str(c) for c in row.cells]
            is_header = not any(
                "$" in c or c.endswith("%") or c == "N/C" for c in cells
            )
            if prev_note:
                assert is_header, cells
            prev_note = False
        else:
            prev_note = False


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
