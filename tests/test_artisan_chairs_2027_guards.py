"""Guards for the Artisan Chairs 2027 retail book.

The committed PDF and catalog metadata are checked here. The vendor workbook
is never loaded.
"""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Artisan_Chairs.pdf"
BUILDER = "Artisan Chairs"

_FORBIDDEN = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|net\s*price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s*ship",
    re.I,
)
_CONTACT = re.compile(
    r"username|indianawoodcrafters|art46|shipshewana|768-4488|marvin\s+mullet|"
    r"minimum\s+price\s+policy",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")
_DASH = re.compile(r"[\u2010-\u2015\u2212]|--")
_EXCEL_ERR = re.compile(r"#(?:REF|VALUE|N/A|DIV/0!|NAME\?|NULL!|NUM!)", re.I)


def _pdf_text() -> str:
    with pdfplumber.open(PDF) as doc:
        return "\n".join((page.extract_text() or "") for page in doc.pages)


def test_catalog_dates_and_multiplier():
    builders = load_builders(REPO / "data" / "builders.json")
    entry = next(row for row in builders if row["name"] == BUILDER)
    assert entry["pdf"] == "sheets/Artisan_Chairs.pdf"
    assert entry["price_list_date"] == "2027-01-01"
    assert entry["updated"] == "2026-12-30"
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == 2.7
    assert PDF.is_file()


def test_committed_pdf_sample_prices_addons_and_wording():
    body = _pdf_text()
    flat = re.sub(r"\s+", " ", body)
    assert "Effective January 1, 2027" in body
    assert "Updated Dec 30, 2026" in body

    assert "Aberdeen Side Chair" in flat
    aberdeen_side = next(
        line for line in body.splitlines() if line.startswith("Aberdeen Side Chair")
    )
    assert "$422" in aberdeen_side
    assert "$643" in aberdeen_side
    assert "Aberdeen Desk Arm Chair w/ Gas Lift" in flat
    aberdeen_desk = next(
        line
        for line in body.splitlines()
        if line.startswith("Aberdeen Desk Arm Chair w/ Gas Lift")
    )
    assert "$891" in aberdeen_desk

    asher_side = next(
        line for line in body.splitlines() if line.startswith("Asher Side Chair")
    )
    assert "$630" in asher_side

    cheyenne_side = next(
        line for line in body.splitlines() if line.startswith("Cheyenne Side Chair")
    )
    assert "$457" in cheyenne_side
    assert cheyenne_side.count("$") == 1
    assert "$335" not in cheyenne_side

    hurley = next(
        line
        for line in body.splitlines()
        if 'Hurley 30" Stationary Bar Stool' in line
    )
    assert "$427" in hurley

    assert "Fabric Seat" in flat and "$76" in flat
    assert "Faux Leather Seat" in flat and "$92" in flat
    assert "Ultra Leather Seat" in flat and "$130" in flat
    assert "Leather Seat" in flat and "$152" in flat
    assert "Kick Plates" in flat and "$41" in flat
    assert "Nail Heads" in flat and "$54" in flat
    assert "fabric or leather" in flat.lower()

    assert "Jaylor Desk Arm Chair" not in body
    assert "Jaylor Side Chair" in body

    assert _FORBIDDEN.search(body) is None
    assert _CONTACT.search(body) is None
    assert _CENTS.search(body) is None
    assert _DASH.search(body) is None
    assert _EXCEL_ERR.search(body) is None
