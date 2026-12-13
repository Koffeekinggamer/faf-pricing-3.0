"""Guards for the Barkman Furniture retail book.

Retail spot checks are the customer prices from the diagnosis, hardcoded
here so they cannot drift with the builder. Synthetic grids use invented
amounts and never copy workbook cells.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

from scripts.barkman_book import (
    format_retail,
    parse_quick_ship_sheet,
    parse_standard_sheet,
    scale_dollar_text,
    scrub_customer_text,
)
from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import CALL_FOR_CONTACT_EXEMPT_PDFS

REPO_ROOT = Path(__file__).resolve().parents[1]
PDF = REPO_ROOT / "sheets" / "Barkman_Furniture.pdf"

# Customer retail prices. These are not workbook cells.
SPOTS = (
    ("2016-0501DT-60", ("$4,847", "$5,819", "$7,169", "$297", "$594")),
    ("2000-0401SC", ("$918", "$972", "$972", "$95", "$176")),
    ("2014-0001DT-60", ("$3,119", "$3,456", "$4,091", "$297", "$594")),
    ("1460LE", ("$1,580", "$1,944")),
    ("WFF-FWU01-S2D33", ("$2,817", "$195", "$387")),
    ("48CAC-2DR", ("$3,956",)),
    ("2436EBC", ("$1,661", "$1,931", "$2,282", "$149", "$297")),
)

FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealer\b|markup|multiplier|call\s+for|contact\s+us|"
    r"225\s*%|barkman\s+markup|\u2014|\u2013",
    re.I,
)


def _pdf_text() -> str:
    import pdfplumber

    with pdfplumber.open(PDF) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _window(text: str, sku: str, span: int = 500) -> str:
    index = text.find(sku)
    assert index >= 0, sku
    return text[index : index + span]


def test_retail_ceil_is_applied_once():
    assert format_retail(Decimal("40")) == "$108"
    assert format_retail(Decimal("100.01")) == "$271"
    assert scale_dollar_text("Glass add $40") == "Glass add $108"
    assert scale_dollar_text("Add 10%") == "Add 10%"


def test_scrub_drops_markup_and_contact_lines():
    assert scrub_customer_text("Contact us for additional species") == ""
    assert scrub_customer_text("Please call for pricing") == ""
    assert "markup" not in scrub_customer_text(
        "A 100% markup reflects our prices."
    ).lower()
    assert scrub_customer_text("#114 Wireless Phone Charger") == "#114 Wireless Charger"


def test_standard_sheet_reads_visible_columns_only():
    wb = Workbook()
    ws = wb.active
    ws.title = "Sample"
    ws["A1"] = "Sample Dining Collection"
    ws["B1"] = "Barkman Markup"
    ws["C1"] = "Hidden cost"
    ws["D1"] = "Oak, Maple"
    ws["E1"] = "Hidden mirror"
    ws["F1"] = "Cherry"
    ws["J1"] = "2-Tone"
    ws["K1"] = "Paint"
    ws["A2"] = "Master Wholesale Price List"
    ws["A3"] = "ZZ-100"
    ws["A4"] = "Sample Table"
    ws["C4"] = 10
    ws["D4"] = 40
    ws["E4"] = 11
    ws["F4"] = 50
    ws["J4"] = "Add 10%"
    ws["K4"] = None
    ws["A5"] = '40"W x 20"D x 30"H'
    ws["A6"] = "Glass add $40"
    ws["A8"] = "ZZ-200"
    ws["A9"] = "Second Table"
    ws["D9"] = 40
    ws["F9"] = 50
    ws["K9"] = 40
    for letter in ("B", "C", "E", "G", "I"):
        ws.column_dimensions[letter].hidden = True

    sections = parse_standard_sheet(ws)
    items = [item for section in sections for item in section.items]
    assert [item.sku for item in items] == ["ZZ-100", "ZZ-200"]
    item = items[0]
    assert item.prices[0] == "$108"
    assert item.prices[1] == "$135"
    assert "Add 10%" in item.prices
    assert item.prices[-1] == ""
    assert "$27" not in item.prices
    assert "$30" not in item.prices
    assert all("\u2014" not in price and "\u2013" not in price for price in item.prices)
    blob = item.description
    assert "$108" in blob
    assert "wholesale" not in blob.lower()


def test_quick_ship_ignores_hidden_columns_and_call_for_lines():
    wb = Workbook()
    ws = wb.active
    ws.title = "Chairs"
    ws["A1"] = "Quick Ship Wholesale Price List"
    ws["A2"] = "Please call for pricing and availability"
    ws["A4"] = "Chairs"
    ws["A6"] = "ZZ-9"
    ws["B7"] = 40
    ws["C7"] = "Side Chair"
    ws["E7"] = 10
    ws["G7"] = 15
    ws["H7"] = 20
    for letter in ("E", "G", "H"):
        ws.column_dimensions[letter].hidden = True

    sections = parse_quick_ship_sheet(ws)
    items = [item for section in sections for item in section.items]
    assert [item.sku for item in items] == ["ZZ-9"]
    assert items[0].prices == ["$108"]
    blob = "\n".join(
        section.title + "\n" + "\n".join(item.description for item in section.items)
        for section in sections
    )
    assert "call for" not in blob.lower()
    assert "wholesale" not in blob.lower()


def test_committed_pdf_spot_prices():
    text = _pdf_text()
    for sku, prices in SPOTS:
        window = _window(text, sku)
        for price in prices:
            assert price in window, f"{sku} missing {price}"
    assert "2448EBC" in text
    assert "2436EBC" in text


def test_ellison_and_quick_ship_sections():
    text = _pdf_text()
    assert "Ellison" in text
    assert "2436EBC" in text
    assert "2448EBC" in text
    quick = text.lower()
    assert "quick ship" in quick
    assert "call for pricing" not in quick
    assert "call for" not in quick


def test_pdf_has_no_forbidden_wording_or_dashes():
    text = _pdf_text()
    match = FORBIDDEN_RE.search(text)
    assert match is None, match.group(0) if match else ""
    assert "\u2014" not in text
    assert "\u2013" not in text
    assert not re.search(r"(?i)\bfax\b", text)
    assert "@" not in text
    assert not re.search(r"\b\d{3}[-.)]\s*\d{3}[-.]\d{4}\b", text)
    assert "phone" not in text.lower()


def test_barkman_is_not_contact_exempt():
    assert "Barkman_Furniture.pdf" not in CALL_FOR_CONTACT_EXEMPT_PDFS


def test_builders_index_dates_and_multiplier():
    builders = load_builders(REPO_ROOT / "data" / "builders.json")
    barkman = next(row for row in builders if row["name"] == "Barkman Furniture")
    assert barkman["updated"] == "2026-12-12"
    assert barkman["price_list_date"] == "2026-06-01"
    assert barkman["pdf"] == "sheets/Barkman_Furniture.pdf"
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    assert multipliers["Barkman Furniture"] == 2.7
