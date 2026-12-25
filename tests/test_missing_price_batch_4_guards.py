"""Guards for the Missing-Price Batch 4 retail books.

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
from scripts.missing_price_batch_4_books import (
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
    "sheets/Oakland_Wood.pdf": 111,
    "sheets/Curveside_Wood_Products.pdf": 11,
    "sheets/Country_Side_Rustic_Log_Furniture.pdf": 26,
}

PRICED_ROWS = {
    "oakland": 1943,
    "curveside": 141,
    "countryside": 390,
}

SPOTS = {
    "oakland": ("OPT-2T", "$243", "CHO-FAB", "$73", "OPT-125", "25%", "OPT-LD", "FREE", "TUR-36R-36H", "$2,025"),
    "curveside": ("GRFPE-28", "$5,436", "XHD23L", "$1,264", "VALFP", "BYWC"),
    "countryside": ("300", "$1,900", "314", "$1,120", "315", "$1,404", "501-A", "500-A", "490-A", "491-A"),
}


def _pdf_text(path: Path) -> str:
    with pdfplumber.open(path) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources(key))


def test_retail_ceil_is_applied_once():
    assert retail_ceil(Decimal("90")) == 243
    assert retail_ceil(Decimal("27")) == 73
    assert retail_ceil(Decimal("2013")) == 5436
    assert retail_ceil(Decimal("468")) == 1264
    assert retail_ceil(Decimal("703.5")) == 1900
    assert retail_ceil(Decimal("414.75")) == 1120
    assert retail_ceil(Decimal("519.75")) == 1404
    assert retail_ceil(Decimal("1244.25")) != 1120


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
        empty = []
        for index, page in enumerate(doc.pages, start=1):
            body = page.extract_text() or ""
            if "$" not in body and "FREE" not in body and not re.search(r"\d+%", body):
                empty.append(index)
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
    if spec["key"] == "oakland":
        assert empty == [1]
    else:
        assert empty == []


def test_oakland_table_options_and_chair_headers():
    text = _pdf_text(REPO / "sheets" / "Oakland_Wood.pdf")
    flat = " ".join(text.split())
    assert "OPT-2T" in flat and "$243" in flat
    assert "CHO-FAB" in flat and "$73" in flat
    assert "OPT-125" in flat and "25%" in flat
    assert "OPT-150" in flat and "40%" in flat
    assert "OPT-175" in flat and "55%" in flat
    assert "OPT-REC" in flat and "35%" in flat
    assert "OPT-LD" in flat and "FREE" in flat
    opt125 = next(line for line in text.splitlines() if "OPT-125" in line)
    assert "25%" in opt125
    assert "$" not in opt125
    with pdfplumber.open(REPO / "sheets" / "Oakland_Wood.pdf") as pdf:
        header_only = []
        orphan_option_headers = []
        table_option_tables = []
        for index, page in enumerate(pdf.pages, start=1):
            body = page.extract_text() or ""
            if "Finished Chair" in body and "$" not in body:
                header_only.append(index)
            for table in page.extract_tables() or []:
                rows = [
                    [(cell or "").replace("\n", " ").strip() for cell in row]
                    for row in table
                ]
                if not rows:
                    continue
                title = rows[0][0]
                if title == "Table Options":
                    table_option_tables.append((index, rows))
                # A section title plus only the column header, with no data.
                if (
                    len(rows) == 2
                    and rows[1][:3] == ["Item", "Description", "Add"]
                ):
                    orphan_option_headers.append((index, title))
        assert header_only == []
        assert orphan_option_headers == []
        assert len(table_option_tables) == 1
        _page, option_rows = table_option_tables[0]
        assert option_rows[1][:3] == ["Item", "Description", "Add"]
        assert option_rows[2][0] == "OPT-LD"
        assert "Light Distressed" in option_rows[2][1]
        assert option_rows[2][2] == "FREE"


def test_curveside_drops_quick_ship_and_keeps_finished_grinnel():
    text = _pdf_text(REPO / "sheets" / "Curveside_Wood_Products.pdf")
    assert "quick ship" not in text.casefold()
    assert "unfinished" not in text.casefold()
    line = next(ln for ln in text.splitlines() if "GRFPE-28" in ln)
    assert "$5,436" in line
    assert "2013" not in line


def test_countryside_pole_lights_use_wholesale_times_2_7():
    text = _pdf_text(REPO / "sheets" / "Country_Side_Rustic_Log_Furniture.pdf")
    pole = next(ln for ln in text.splitlines() if re.search(r"\b314\b", ln) and "Pole Light" in ln)
    assert "$1,120" in pole
    drawers = next(ln for ln in text.splitlines() if re.search(r"\b315\b", ln) and "Pole Light" in ln)
    assert "$1,404" in drawers
    for sku, price in (("501-A", "$1,120"), ("500-A", "$1,404"), ("490-A", "$1,337"), ("491-A", "$1,067")):
        line = next(ln for ln in text.splitlines() if sku in ln)
        assert price in line, line
    assert "$1,244" not in text
    assert "$1,559" not in text
    assert "Lights and Hope Chests" not in text or "501-A" in text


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
        if row.kind == RowKind.WIDE and any(str(c).startswith("$") for c in row.cells)
    ]
    assert len(priced) == PRICED_ROWS[spec["key"]]
    missing = [
        row.cells
        for row in rows
        if row.kind == RowKind.WIDE
        and row.cells
        and not any(
            "$" in str(c) or str(c).endswith("%") or str(c) in {"N/C", "FREE"} for c in row.cells
        )
        and any(ch.isdigit() for ch in str(row.cells[0]))
        and str(row.cells[0]) not in {"Item #", "Size", "SKU", "Order Code", "Item", "Model", "Option"}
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
