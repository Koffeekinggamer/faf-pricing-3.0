"""Guards for the Artisan Chairs 2027 retail book.

The committed PDF and catalog metadata are checked here. The vendor workbook
is never loaded.
"""

from __future__ import annotations

import hashlib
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
_PRICE = re.compile(r"\$\d[\d,]*")
# Sorted retail price tokens from the 2027 rebuild: 5,769 finished prices
# plus 25 priced add-ons. Layout may change; these amounts must not.
PRICE_TOKEN_COUNT = 5794
FINISHED_PRICE_COUNT = 5769
ADDON_COUNT = 27
PRICE_SORTED_SHA256 = "eb761b933447dc8cbd6dc8eadc837043c41a76cd2a2eca634d598639eb712ea5"
_PAGE1_ADDONS = (
    "Fabric Seat",
    "Premium Seat + Revolutionary +",
    "Faux Leather Seat",
    "Ultra Leather Seat",
    "Leather Seat",
    "Walnut Seat on Brown Maple",
    "Rustic Walnut Seat on Brown Maple",
    "Elm Seats on Brown Maple",
    "Quarter Sawn Seat on Brown Maple",
    "Hard Maple, Cherry, or Hickory Seat",
    "Seat with Breadboard",
    "Rustic Hickory Seat on Brown Maple",
    "Rustic Cherry Seat on Brown Maple",
    "Rustic Quarter Sawn Seat on Brown",
    "Elm Headrest and Elm Seat",
    "Hickory Headrest and Hickory Seat",
    "Chairs with Rough Sawn",
    "Nail Heads",
    "Benton Scoop",
    "Deep Scoop",
    "Roundover Edge",
    "Footrest on Barstools",
    "Arms on Barstools",
    "Memory Swivel",
    "Kick Plates Powder Coated",
)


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
    assert "Internet Policy" not in body
    assert "2024" not in body
    assert "Plain Sawn White Oak" not in body


def _page_texts() -> list[str]:
    with pdfplumber.open(PDF) as doc:
        return [(page.extract_text() or "") for page in doc.pages]


def test_page1_addon_sections_stay_separate_and_labeled():
    page1 = _page_texts()[0]
    flat = re.sub(r"\s+", " ", page1)
    assert "Finished" not in page1
    assert "Options" not in page1
    for label in (
        "Asher, Lenova, Martin",
        "Nail Heads",
        "Miscellaneous",
    ):
        assert label in page1

    asher_at = flat.find("Asher, Lenova, Martin")
    nail_at = flat.find("Nail Heads")
    misc_at = flat.find("Miscellaneous")
    assert 0 <= asher_at < nail_at < misc_at
    asher_block = flat[asher_at:nail_at]
    assert "Nail Heads" not in asher_block
    assert "Kick Plates" not in asher_block
    assert "ADD (to fabric or leather) $54" in flat[nail_at:]
    assert "Faux Leather Seat" in flat and "$92" in flat
    assert "Ultra Leather Seat" in flat and "$130" in flat
    assert "Leather Seat" in flat and "$152" in flat
    assert "Kick Plates Powder Coated" in flat and "$41 per plate" in flat

    found = [name for name in _PAGE1_ADDONS if name in flat]
    # Premium Seat appears in both Seats and the Asher group.
    assert len(found) == len(_PAGE1_ADDONS)
    assert flat.count("Premium Seat + Revolutionary +") == 2
    assert "Leather ADD $162" in flat
    # 25 distinct labels, plus the repeated Premium Seat and Asher Leather rows.
    assert len(found) + 2 == ADDON_COUNT


def test_standard_tables_keep_their_own_wood_headers():
    pages = _page_texts()
    standard_pages = 0
    for index, text in enumerate(pages, start=1):
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        priced = [
            line
            for line in lines
            if line.count("$") >= 8 and "Side Chair" in line
        ]
        if not priced:
            continue
        standard_pages += 1
        assert "Oak" in text and "Walnut" in text, f"page {index} missing wood headers"
        header = next(
            (line for line in lines if "Oak" in line and "Walnut" in line),
            "",
        )
        assert header, f"page {index} has no wood-column header"
        assert header.split()[0] == "Style", (
            f"page {index} header is {header.split()[0]!r}, not the neutral Style label"
        )
        for line in priced:
            assert not line.startswith("Style "), f"page {index} priced row lost its collection name"
        assert "Aberdeen" not in header
    assert standard_pages >= 1

    body = "\n".join(pages)
    akron_page = next(text for text in pages if "Akron Side Chair" in text)
    akron_header = next(
        line.strip()
        for line in akron_page.splitlines()
        if "Oak" in line and "Walnut" in line
    )
    assert akron_header.split()[0] == "Style"
    christina_page = next(text for text in pages if "Christina Side Chair" in text)
    assert "Christina Side Chair" in christina_page
    assert "Oak" in christina_page and "Walnut" in christina_page
    assert "Cheyenne" not in christina_page
    assert "Priced with Heartland standard fabric" in body
    for name in ("Asher", "Lenova", "Martin"):
        page = next(text for text in pages if f"{name} Side Chair" in text)
        assert "Priced with Heartland standard fabric" in page


def test_no_header_only_orphan_pages():
    for index, text in enumerate(_page_texts(), start=1):
        prices = _PRICE.findall(text)
        if "Oak" in text and "Walnut" in text:
            assert prices, f"page {index} has wood headers and no prices"
        content = [
            line.strip()
            for line in text.splitlines()
            if line.strip()
            and line.strip() != "Artisan Chairs"
            and not line.startswith("Updated")
            and not line.startswith("Page ")
            and "Foothills Amish Furniture" not in line
        ]
        assert content, f"page {index} is blank"
        assert prices or index == 1, f"page {index} has no prices"


def test_packed_pdf_stays_within_page_budget():
    with pdfplumber.open(PDF) as doc:
        assert len(doc.pages) <= 60
        assert (doc.pages[0].extract_text() or "").strip()


def test_finished_prices_and_addons_unchanged():
    body = _pdf_text()
    prices = _PRICE.findall(body)
    assert len(prices) == PRICE_TOKEN_COUNT
    digest = hashlib.sha256("\n".join(sorted(prices)).encode()).hexdigest()
    assert digest == PRICE_SORTED_SHA256
    # 5,769 finished chair prices remain after the 25 priced add-on tokens.
    assert PRICE_TOKEN_COUNT - 25 == FINISHED_PRICE_COUNT
    page1 = _page_texts()[0]
    assert page1.count("ADD $") + page1.count("No upcharge") >= ADDON_COUNT - 1
