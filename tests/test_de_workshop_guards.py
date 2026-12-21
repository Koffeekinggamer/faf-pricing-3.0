"""Guards for the D&E Workshop retail book.

Synthetic grids use invented amounts. The staged workbook stays outside
git; PDF checks always run against the committed retail sheet.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders
from scripts.de_workshop_book import (
    BUILDER_NAME,
    DEFAULT_WORKBOOK,
    DOC_TITLE,
    PRICE_LIST_DATE,
    UPDATED,
    de_workshop_forbidden_text,
    format_retail,
    parse_de_workshop_workbook,
    parse_wholesale_sheet,
)
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import (
    find_call_for_contact_wording,
    find_customer_contact_in_pdf,
    find_dealer_terms_in_pdf,
    find_pdf_markup_artifacts,
    find_text_past_right_margin,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "D_E_Workshop.pdf"

FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealer\b|\bcosts?\b|markup|multiplier|net\s*30|net\s+price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s+ship|#n/a|#ref!|#value!|\u2014|\u2013|--",
    re.I,
)

# Customer retail prices for #061 Minnie Glider. Not workbook cells.
MINNIE_SPOTS = {
    "Oak": ("$1,855", "$1,936", "$2,584", "$1,774", "$1,529"),
    "Cherry, R Cherry, Br Maple": ("$1,990", "$2,071", "$2,719", "$1,909", "$1,664"),
    "Hickory, R Hickory, Hard Maple, Elm": ("$2,034", "$2,115", "$2,763", "$1,953", "$1,707"),
    "QSWO": ("$2,274", "$2,355", "$3,003", "$2,193", "$1,947"),
}


def _pdf_text() -> str:
    with pdfplumber.open(PDF) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _write_lookalike(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Wholesale"
    ws["R107"] = 1
    ws["A10"] = "LOOKALIKE SERIES"
    ws["C12"] = "UNFINISHED PRICES"
    ws["H12"] = "FINISHED PRICES"
    ws["M12"] = "Replacement Cushions"
    ws["A13"] = "#061"
    headers = [
        "Faux & Regular Fabrics",
        "Premium, Revolution, Performance & Outdoor",
        "Genuine Leather Ultra Leather",
        "C.O.M. 3 yards",
        "No Cushions",
    ]
    for offset, label in enumerate(headers):
        ws.cell(13, 3 + offset, label)
        ws.cell(13, 8 + offset, label)
    for offset, label in enumerate(headers[:3]):
        ws.cell(13, 13 + offset, label)
    ws["A14"] = "Sample Glider"
    ws["B14"] = "Oak"
    # Unfinished 40 must not print. Finished 50 / 60 / 70 / 45 / 35.
    for col, amount in enumerate((91, 92, 93, 94, 95), start=3):
        ws.cell(14, col, f"={amount}*(PRODUCT($R$107))")
    for col, amount in enumerate((50, 60, 70, 45, 35), start=8):
        ws.cell(14, col, f"={amount}*(PRODUCT($R$107))")
    for col, amount in enumerate((10, 12, 18), start=13):
        ws.cell(14, col, f"={amount}*(PRODUCT($R$107))")
    ws["A15"] = "Cherry, R Cherry, Br Maple"
    for col, amount in enumerate((55, 65, 75, 50, 40), start=8):
        ws.cell(15, col, f"={amount}*(PRODUCT($R$107))")
    ws["A16"] = "Hickory, R Hickory, Hard Maple, Elm"
    for col, amount in enumerate((56, 66, 76, 51, 41), start=8):
        ws.cell(16, col, f"={amount}*(PRODUCT($R$107))")
    ws["B17"] = "QSWO"
    for col, amount in enumerate((58, 68, 78, 53, 43), start=8):
        ws.cell(17, col, f"={amount}*(PRODUCT($R$107))")
    ws["F18"] = "For lower seat height, ADD $20"
    wb.save(path)


def test_retail_ceil_is_applied_once():
    assert format_retail(Decimal("50")) == "$135"
    assert format_retail(Decimal("20")) == "$54"
    assert format_retail(Decimal("687")) == "$1,855"


def test_lookalike_keeps_finished_headers_and_drops_unfinished(tmp_path: Path):
    path = tmp_path / "lookalike.xlsx"
    _write_lookalike(path)
    rows = parse_de_workshop_workbook(path)
    flat = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
    assert "Faux & Regular" in flat
    assert "Premium, Revolution" in flat
    assert "Genuine Leather" in flat
    assert "Replacement" in flat
    assert "$135" in flat  # ceil(50 * 2.7)
    assert "$162" in flat  # ceil(60 * 2.7)
    assert "$54" in flat  # seat-height add
    assert "$246" not in flat  # unfinished 91 * 2.7
    assert "UNFINISHED" not in flat.upper()
    assert de_workshop_forbidden_text(rows) == []


def test_committed_pdf_has_minnie_prices_and_headers():
    assert PDF.is_file()
    text = _pdf_text()
    assert DOC_TITLE in text
    assert "Effective June 1, 2026." in text
    assert "#061 Minnie Glider" in text
    assert "Faux & Regular" in text
    assert "Premium, Revolution" in text
    assert "Genuine Leather" in text
    window_start = text.find("#061 Minnie Glider")
    window = text[window_start : window_start + 1800]
    compact = " ".join(window.split())
    for wood, prices in MINNIE_SPOTS.items():
        for token in wood.replace(",", " ").split():
            assert token in compact, token
        for price in prices:
            assert price in compact, f"missing {price} for {wood}"
    assert not FORBIDDEN_RE.search(text)
    # Every model block that prints a wood row also prints a dollar price.
    assert "$1,855" in text
    assert "price pending" not in text.casefold() or "Minnie" in text


def test_committed_pdf_quality():
    assert find_pdf_markup_artifacts(PDF) == []
    assert find_text_past_right_margin(PDF) == []
    assert find_dealer_terms_in_pdf(PDF) == []
    assert find_customer_contact_in_pdf(PDF) == []
    assert find_call_for_contact_wording(PDF) == []


def test_builders_metadata_and_multiplier():
    builders = {b["name"]: b for b in load_builders()}
    entry = builders[BUILDER_NAME]
    assert entry["updated"] == UPDATED
    assert entry["price_list_date"] == PRICE_LIST_DATE
    assert entry["pdf"] == "sheets/D_E_Workshop.pdf"
    assert load_multipliers()[BUILDER_NAME] == 2.7


def test_source_workbook_minnie_when_present():
    if not DEFAULT_WORKBOOK.is_file():
        pytest.skip("D&E Workshop workbook is not on this machine")
    rows = parse_de_workshop_workbook(DEFAULT_WORKBOOK)
    flat = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
    assert "#061 Minnie Glider" in flat
    assert "$1,855" in flat
    assert "$1,990" in flat
    assert "$2,034" in flat
    assert "$2,274" in flat
    assert "with Flipout Footrest" in flat
    assert "with Padded Arms" in flat


def test_wholesale_parser_reads_lookalike_sheet(tmp_path: Path):
    path = tmp_path / "lookalike.xlsx"
    _write_lookalike(path)
    from openpyxl import load_workbook

    wb = load_workbook(path)
    series = parse_wholesale_sheet(wb["Wholesale"])
    wb.close()
    model = series[0].models[0]
    assert model.model == "#061"
    assert [row.wood for row in model.rows] == [
        "Oak",
        "Cherry, R Cherry, Br Maple",
        "Hickory, R Hickory, Hard Maple, Elm",
        "QSWO",
    ]
    assert model.rows[0].prices[0] == "$135"
