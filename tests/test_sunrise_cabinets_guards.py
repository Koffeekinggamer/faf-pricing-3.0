"""Guards for the Sunrise Cabinets retail price list.

The staged workbook stays outside git. Regen checks skip when that file
is not on the machine. The committed PDF is always checked.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import openpyxl
import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import (
    CALL_FOR_CONTACT_EXEMPT_PDFS,
    assert_pdfs_quality,
    find_text_past_right_margin,
)
from scripts.sunrise_cabinets_book import (
    BUILDER_NAME,
    CALIFORNIA_KING_NOTE,
    CANTON_QSWO_NOTE,
    DEFAULT_SOURCE,
    EXPECTED_ITEMS,
    PAGE_SUBTITLE,
    PAGE_TITLE,
    PRICE_LIST_DATE,
    STORAGE_BED_RULE,
    STORAGE_FOOTBOARD_RULE,
    STORAGE_MODELS,
    UPDATED,
    finished_retail,
    process_sunrise_workbook,
    retail_ceil,
    write_sunrise_retail_pdf,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Sunrise_Cabinets.pdf"

FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued|approx|"
    r"password|suggested|unfinished)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|quick\s+ship|"
    r"lagrange|suncab@|463-2023|companyartwork",
    re.I,
)
CENTS_RE = re.compile(r"\$[\d,]+\.\d{2}")
DASH_RE = re.compile(r"[\u2010-\u2015\u2212]|--")
COLLECTIONS = (
    "Arlington Collection",
    "Canton Collection",
    "Carlston Collection",
    "(Wormy Maple) Carlston Collection",
    "Florence Collection",
    "Livingston Collection",
    "Madison Collection",
    "Audrey Collection",
    "Lincoln Collection",
    "Storage Units",
)


def _pdf_pages() -> list[str]:
    with pdfplumber.open(PDF) as pdf:
        return [page.extract_text() or "" for page in pdf.pages]


def _pdf_text() -> str:
    return "\n".join(_pdf_pages())


def _sources_ready() -> bool:
    return DEFAULT_SOURCE.is_file()


def _require_source() -> Path:
    if not _sources_ready():
        pytest.skip("Sunrise Cabinets workbook is not on this machine")
    return DEFAULT_SOURCE


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(Decimal("227"), 2.7) == 613
    assert retail_ceil(Decimal("60"), 2.7) == 162
    assert retail_ceil(Decimal("21"), 2.7) == 57
    assert retail_ceil(Decimal("75"), 2.7) == 203
    assert finished_retail(Decimal("227"), Decimal("60"), Decimal("0")) == 613
    assert finished_retail(Decimal("227"), Decimal("60"), Decimal("0.8")) == 743
    assert finished_retail(Decimal("227"), Decimal("60"), Decimal("1.4")) == 840
    assert finished_retail(Decimal("515"), Decimal("144"), Decimal("0")) == 1391
    assert finished_retail(Decimal("515"), Decimal("144"), Decimal("0.8")) == 1702
    assert finished_retail(Decimal("515"), Decimal("144"), Decimal("1.4")) == 1935


def test_builders_index_dates_multiplier_and_exemption():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    entry = builders[BUILDER_NAME]
    assert entry["pdf"] == "sheets/Sunrise_Cabinets.pdf"
    assert entry["updated"] == UPDATED == "2026-12-19"
    assert entry["price_list_date"] == PRICE_LIST_DATE == "2026-03-18"
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER_NAME] == 2.7
    assert "Sunrise_Cabinets.pdf" not in CALL_FOR_CONTACT_EXEMPT_PDFS


def test_committed_pdf_headers_items_and_wording():
    pages = _pdf_pages()
    blob = "\n".join(pages)
    compact = re.sub(r"\s+", " ", blob)
    assert PAGE_TITLE in blob
    assert PAGE_SUBTITLE in blob
    assert "Updated Dec 19, 2026" in blob
    assert "Price list" not in blob
    assert FORBIDDEN_RE.search(blob) is None
    assert DASH_RE.search(blob) is None
    assert CENTS_RE.search(blob) is None
    assert ".00" not in blob
    assert "$0" not in blob
    assert "Finishing cost" not in blob
    assert "#VALUE!" not in blob
    assert "Quick Ship" not in blob
    assert "21 Days available" not in blob
    assert "EXCEL SPREADSHEET" not in blob
    assert all(page.strip() for page in pages)

    for name in COLLECTIONS:
        assert name in blob, name
    assert CANTON_QSWO_NOTE in blob
    assert blob.count(CALIFORNIA_KING_NOTE) >= 9
    assert STORAGE_FOOTBOARD_RULE in compact
    assert STORAGE_BED_RULE in compact
    assert "Category 1" in blob and "Standard Wiping Stains" in blob
    assert "included in Cat 2 column" in compact
    assert "included in Cat 3 column" in compact
    assert "Add 10% of base finish charge" in compact
    assert "Add 40% of base finish charge" in compact
    assert "Add 15% of base finish charge" in compact
    assert "Less 50%" in blob
    assert "No Upcharge" in blob
    assert "Choice of Knobs Shown in Catalog" in blob

    for page in pages:
        if re.search(r"\b(?:X|W|R|Z|U|T|A)-\d", page) or any(
            model in page for model in STORAGE_MODELS
        ):
            assert "Model #" in page
            assert "Cat 1 Finished" in page
            assert "Cat 2 Finished" in page
            assert "Cat 3 Finished" in page

    # Hardware is a complete 2-column table, not a one-row leftover.
    hardware_pages = [text for text in pages if "Hardware Options" in text]
    assert hardware_pages
    assert "Choice of Knobs Shown in Catalog" in hardware_pages[0]
    assert "Any Hardware Not Shown in Catalog" in hardware_pages[0]

    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    assert_pdfs_quality([PDF])


def test_spot_prices_in_committed_pdf():
    blob = _pdf_text()
    spots = {
        "X-01": ("$613", "$743", "$840"),
        "T-06": ("$1,391", "$1,702", "$1,935"),
        "SFK": ("$2,425", "$2,702", "$2,909"),
        "SB4M": ("$2,417", "$2,786", "$3,063"),
        '8" rail': ("$57",),
        "12\" rail": ("$203",),
    }
    for token, prices in spots.items():
        assert token in blob, token
        for price in prices:
            assert price in blob, (token, price)


def test_source_prices_match_category_formulas():
    source = _require_source()
    rows, items = process_sunrise_workbook(source, multiplier=2.7)
    assert len(items) == EXPECTED_ITEMS
    assert {item.section for item in items} == set(COLLECTIONS)
    assert [item.model for item in items if item.section == "Storage Units"] == list(
        STORAGE_MODELS
    )

    wb = openpyxl.load_workbook(source, data_only=True)
    try:
        sheet = wb["Retail"]
        by_model_section = {(item.section, item.model): item for item in items}
        seen = 0
        current = None
        aliases = {
            "arlington collection": "Arlington Collection",
            "canton collection": "Canton Collection",
            "carlston collection": "Carlston Collection",
            "wormy maple carlston collection": "(Wormy Maple) Carlston Collection",
            "florence collection": "Florence Collection",
            "livingston collection": "Livingston Collection",
            "madison collection": "Madison Collection",
            "audrey collection": "Audrey Collection",
            "lincoln collection": "Lincoln Collection",
            "storage units": "Storage Units",
        }
        for row in range(1, sheet.max_row + 1):
            raw = sheet.cell(row, 1).value
            key = re.sub(r"[^a-z0-9]+", " ", str(raw or "").casefold()).strip()
            key = re.sub(r"\s+", " ", key)
            if key in aliases:
                current = aliases[key]
                continue
            if current is None:
                continue
            model = str(raw or "").strip()
            finish = sheet.cell(row, 9).value
            finished = sheet.cell(row, 10).value
            if not model or not isinstance(finish, (int, float)) or not isinstance(
                finished, (int, float)
            ):
                continue
            item = by_model_section[(current, model)]
            j = Decimal(str(finished))
            i = Decimal(str(finish))
            assert item.cat1 == f"${retail_ceil(j):,}"
            assert item.cat2 == f"${finished_retail(j, i, Decimal('0.8')):,}"
            assert item.cat3 == f"${finished_retail(j, i, Decimal('1.4')):,}"
            seen += 1
        assert seen == EXPECTED_ITEMS
    finally:
        wb.close()

    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    assert "Finishing" not in blob
    assert "cost" not in blob.casefold()
    option_prices = {
        str(pr.cells[0]): str(pr.cells[1])
        for pr in rows
        if pr.kind == RowKind.SKU and len(pr.cells) == 2
    }
    assert option_prices["Choice of Knobs Shown in Catalog"] == "No Upcharge"
    assert option_prices["Headboard Only (Use Low Footboard Price)"] == "Less 50%"
    assert option_prices['8" rail'] == "$57"
    headers = [
        pr.cells
        for pr in rows
        if pr.kind == RowKind.WIDE and pr.cells and pr.cells[0] == "Model #"
    ]
    assert headers
    assert all("Dimensions" in header or header[1] == "Description" for header in headers)
    storage_header = next(header for header in headers if "Dimensions" not in header)
    assert storage_header[0] == "Model #"
    assert "Cat 1 Finished" in storage_header[2]


def test_look_alike_workbook_prices_and_wording(tmp_path: Path):
    wb = openpyxl.Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["L19"] = 0
    retail["M19"] = 0
    retail["C50"] = "Category 1"
    retail["C51"] = "Standard Wiping Stains"
    retail["C52"] = "Category 2"
    retail["C53"] = "Paints"
    retail["C58"] = "Category 3"
    retail["C59"] = "Stain w/Distress & Handplane"
    retail["C46"] = "3 or 60 Sheen"
    retail["H46"] = 0.1
    retail["C47"] = "Two Tone"
    retail["H47"] = 0.4
    retail["C48"] = "Direct Ship"
    retail["H48"] = 0.15
    retail["A80"] = "Bed Options"
    retail["A82"] = '8" rail'
    retail["F82"] = 21
    retail["A86"] = "Headboard Only (Use Low Footboard Price)"
    retail["E86"] = "Subtract"
    retail["F86"] = 0.5
    retail["A97"] = "Bedroom Set Options"
    retail["A99"] = "Nightlight"
    retail["F99"] = 93
    retail["A107"] = "Hardware Options"
    retail["A109"] = "Choice of Knobs Shown in Catalog"
    retail["F109"] = "No Upcharge"
    retail["A113"] = "Arlington Collection"
    retail["H114"] = "Brown Maple,\nOak,\nSap Cherry"
    retail["A115"] = "Model #"
    retail["B115"] = "Description"
    retail["G116"] = "Dimensions"
    retail["A117"] = "X-01"
    retail["B117"] = "1-Drawer Nightstand"
    retail["G117"] = '29h x 20w x 17d'
    retail["H117"] = 167
    retail["I117"] = 60
    retail["J117"] = 227
    retail["A138"] = "California King = Same Price as King."
    path = tmp_path / "sunrise-look-alike.xlsx"
    wb.save(path)
    wb.close()

    rows, items = process_sunrise_workbook(path)
    assert len(items) == 1
    assert items[0].cat1 == "$613"
    assert items[0].cat2 == "$743"
    assert items[0].cat3 == "$840"
    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    assert "cost" not in blob.casefold()
    assert "No Upcharge" in blob
    assert "Less 50%" in blob
    pdf = tmp_path / "look-alike.pdf"
    write_sunrise_retail_pdf(rows, pdf)
    with pdfplumber.open(pdf) as doc:
        text = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert PAGE_TITLE in text
    assert "$613" in text
    assert "Finishing cost" not in text


def test_regen_matches_committed_pdf(tmp_path: Path):
    source = _require_source()
    rows, items = process_sunrise_workbook(source)
    assert len(items) == EXPECTED_ITEMS
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_sunrise_retail_pdf(rows, first)
    write_sunrise_retail_pdf(rows, second)
    assert first.read_bytes() == second.read_bytes() == PDF.read_bytes()
