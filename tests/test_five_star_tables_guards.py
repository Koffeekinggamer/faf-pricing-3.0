"""Guards for the Five Star Tables retail book.

Structural checks run against the staged dining and saw-marked workbooks when
those files are on the machine, and skip in CI when they are not. The
committed PDF is always checked. A small synthetic workbook covers the
two-up formula path without the real price lists.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest

from scripts.dealer_book import RowKind
from scripts.five_star_book import (
    UPDATED,
    WOOD_HEADERS,
    five_star_forbidden,
    pdf_build_options,
    process_five_star_workbooks,
    retail_ceil,
    write_five_star_retail_pdf,
)
from scripts.pdf_quality_check import CALL_FOR_CONTACT_EXEMPT_PDFS

REPO_ROOT = Path(__file__).resolve().parent.parent
PDF = REPO_ROOT / "sheets" / "Five_Star_Tables.pdf"
DINING = Path("/cursor/stores/bot/Five_Star_clean.xlsx")
SAW = Path("/cursor/stores/bot/Five_Star_SawMarked_clean.xlsx")

SPECIES = (
    ("Sap Cherry, Brown Maple & Wormy Maple", "Add 15%"),
    ("Cherry, Maple & Elm", "Add 35%"),
    ("Hickory & Rustic Cherry", "Add 25%"),
    ("QSWO, Rustic QSWO, Flat Sawn White Oak", "Add 45%"),
    ("Rustic Hickory", "Add 25%"),
    ("Walnut", "Add 80%"),
    ("Rustic Walnut", "Add 45%"),
    ("Wormy Maple & Walnut Combo", "Add 35%"),
    ("Rustic Hickory & Walnut Combo", "Add 35%"),
)
LEAF_HEADER_RE = re.compile(
    r"^(?:Solid(?: Top)?|Drops|\d+ Leaf|\d+ Leaves|"
    r"\d+-\d+ Leaves|\d+ & \d+ Leaves|"
    r'\d+-\d+" Leaf|\d+-\d+" Leaves|\d+" Leaf)$'
)
BARE_PAGE_PRICE_RE = re.compile(r"\$(?:3|6|9|11|14)(?![\d,])")
FORBIDDEN_PDF_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued)\b|"
    r"net\s*30|call\s+for|contact\s+us",
    re.I,
)


def _workbooks_ready() -> bool:
    return DINING.is_file() and SAW.is_file()


def _require_workbooks() -> tuple[Path, Path]:
    if not _workbooks_ready():
        pytest.skip("Five Star workbooks are not on this machine")
    return DINING, SAW


def _grids_by_section(rows) -> dict[str, list[tuple[str, list[list[str]]]]]:
    groups = {"Tables": [], "Chairs": [], "Saw Marked": []}
    section = ""
    title: str | None = None
    buf: list[list[str]] = []

    def flush() -> None:
        if title and buf and section in groups:
            groups[section].append((title, list(buf)))

    for pr in rows:
        if pr.kind == RowKind.SUBHEAD and str(pr.cells[0]) in groups:
            flush()
            title = None
            buf = []
            section = str(pr.cells[0])
            continue
        if pr.kind == RowKind.SECTION:
            flush()
            title = str(pr.cells[0])
            buf = []
            continue
        if pr.kind == RowKind.WIDE and title:
            buf.append([str(cell) for cell in pr.cells])
    flush()
    return groups


def _grid(groups, section: str, title: str) -> list[list[str]]:
    matches = [grid for name, grid in groups[section] if name == title]
    assert matches, f"missing {section} table {title}"
    return matches[0]


def _pdf_text() -> str:
    chunks: list[str] = []
    with pdfplumber.open(PDF) as pdf:
        for page in pdf.pages:
            chunks.append(page.extract_text() or "")
    return re.sub(r"\s+", " ", "\n".join(chunks))


def test_retail_ceil_spot_checks():
    assert retail_ceil(Decimal("569.486"), 2.7) == 1538
    assert retail_ceil(Decimal("197"), 2.7) == 532
    assert retail_ceil(Decimal("75"), 2.7) == 203
    assert retail_ceil(Decimal("125"), 2.7) == 338
    assert retail_ceil(Decimal("100"), 2.7) == 270


def test_builders_json_dates_and_contact_exemption():
    import json

    builders = json.loads((REPO_ROOT / "data" / "builders.json").read_text())
    five = next(row for row in builders if row["name"] == "Five Star Tables")
    assert five["price_list_date"] == "2026-05-01"
    assert five["updated"] == "2026-12-19"
    assert UPDATED == "2026-12-12"
    assert "Five_Star_Tables.pdf" not in CALL_FOR_CONTACT_EXEMPT_PDFS
    options = pdf_build_options()
    assert options["empty_table_cells_as_dash"] is False
    assert options["document_title"] == "Five Star Tables Effective May 1, 2026"
    assert "\u2014" not in options["document_title"]
    assert "\u2013" not in options["document_title"]


def test_committed_pdf_copy_prices_and_wording():
    text = _pdf_text()
    assert "Updated Dec 19, 2026" in text
    assert "Five Star Tables Retail Price List" in text
    assert "Effective May 1, 2026" in text
    for phrase in (
        "Sap Cherry",
        "Brown Maple",
        "Wormy Maple",
        "Cherry, Maple & Elm",
        "Hickory & Rustic Cherry",
        "Flat Sawn",
        "White Oak",
        "Rustic Hickory",
        "Walnut Combo",
        "Add 15%",
        "Add 35%",
        "Add 25%",
        "Add 45%",
        "Add 80%",
    ):
        assert phrase in text, phrase
    assert "Special Stain Match" in text and "$338" in text
    assert "All 2-Toning" in text and "$149" in text
    assert "Fancy Claw Feet" in text and "$95" in text
    assert "Drop Legs" in text and "$203" in text
    assert "Double Pedestal with Four Feet" in text
    assert "$1,538" in text
    assert "Bunker Hill Leg Table" in text and "$2,470" in text
    assert "Christy Chair" in text and "$532" in text and "$584" in text
    assert "Wormy Maple Chairs" in text
    assert "Karlisle" in text and "Empire" in text and "Jericho" in text
    for wood in WOOD_HEADERS:
        assert wood in text
    assert "Lahoma" not in text
    assert "DISCONTINUED" not in text
    assert text.count("\u2014") == 0
    assert text.count("\u2013") == 0
    assert FORBIDDEN_PDF_RE.search(text) is None
    assert not BARE_PAGE_PRICE_RE.search(text)
    customized = re.search(r"customized\.?(.*)", text, re.I)
    assert customized
    assert not BARE_PAGE_PRICE_RE.search(customized.group(1)[:80])


def test_committed_pdf_has_a_chair_page_with_all_wood_headers():
    """A chair grid page, not the species list, carries the wood columns."""
    found = False
    with pdfplumber.open(PDF) as pdf:
        for page in pdf.pages:
            text = re.sub(r"\s+", " ", page.extract_text() or "")
            if (
                "Style" in text
                and "#9 Mission Barstool" in text
                and all(token in text for token in ("Oak", "Cherry", "Hickory", "QSWO", "Elm"))
                and "$300" in text
            ):
                found = True
                break
    assert found


def test_synthetic_two_up_prices_once_and_drops_forbidden_lines(tmp_path: Path):
    import openpyxl

    dining = tmp_path / "dining.xlsx"
    saw = tmp_path / "saw.xlsx"
    wb = openpyxl.Workbook()
    tables = wb.active
    tables.title = "Tables"
    tables["N10"] = "Walnut"
    tables["S10"] = "Add 80%"
    tables["N21"] = "Special Stain Match"
    tables["S21"] = "Add $125"
    tables["N27"] = "Drop Legs"
    tables["S27"] = "Add $75"
    tables["A11"] = "Terms: Net 30"
    tables["A12"] = "2% finance charge on invoices more than 30 days past due"
    tables["A27"] = "Deduct 8% for Unfinished"
    tables["A30"] = "Please call us before ordering any tables not listed in our catalog"
    tables["A47"] = "Sample Pedestal"
    tables["B48"] = "Solid"
    tables["C48"] = "1 Leaf"
    tables["A49"] = '36" x 60"'
    tables["B49"] = "=H49*(1+$D$2)+$D$3"
    tables["H49"] = 569.486
    tables["C49"] = "=I49*(1+$D$2)+$D$3"
    tables["I49"] = 75
    tables["N60"] = "Twin Chair"
    tables["O61"] = "=X61*(1+$D$2)+$D$3"
    tables["P61"] = "=X61*(1+$D$2)+$D$3"
    tables["X61"] = 197
    tables["N61"] = "Side"
    chairs = wb.create_sheet("Chairs")
    for col, name in enumerate(WOOD_HEADERS, start=2):
        chairs.cell(7, col, "Hick-\nory" if name == "Hickory" else name)
    chairs["A8"] = "Sample Chair"
    chairs["A9"] = "side"
    chairs["B9"] = "=K9*(1+$D$5)+$D$6"
    chairs["K9"] = 100
    for col in range(3, 10):
        chairs.cell(9, col, "-")
    chairs["A13"] = "Deduct $20 per chair for Unfinished"
    chairs["A14"] = "Desk Chairs & Rockers Call for pricing"
    chairs["S9"] = "Arch Back note stays on the right"
    wb.save(dining)
    wb.close()

    saw_wb = openpyxl.Workbook()
    sheet = saw_wb.active
    sheet.title = "Sheet1"
    sheet["A10"] = "Auburn"
    sheet["B10"] = "Solid Top"
    sheet["C10"] = "2 \u2013 18\""
    sheet["D10"] = "2 \u2013 22\""
    sheet["A11"] = '36" x 48"'
    sheet["B11"] = "=MROUND(E11*(1+$D$2)+$D$4,5)"
    sheet["E11"] = 100
    sheet["H73"] = 1
    sheet["I20"] = "All tables can be customized."
    sheet["A30"] = "CHAIRS - in Wormy Maple"
    sheet["A31"] = "Lahoma - DISCONTINUED"
    sheet["B32"] = "SIDE"
    sheet["C32"] = "ARM"
    sheet["A33"] = "Auburn"
    sheet["B33"] = "=ROUND(N33*(1+$D$2)+$D$4,0)"
    sheet["N33"] = 210
    sheet["A40"] = "BENCHES"
    sheet["B41"] = "Karlisle"
    sheet["A42"] = '36"'
    sheet["B42"] = "=MROUND(E42*(1+$D$2)+$D$4,5)"
    sheet["E42"] = 280
    saw_wb.save(saw)
    saw_wb.close()

    rows = process_five_star_workbooks(dining, saw, multiplier=2.7)
    assert five_star_forbidden(rows) == []
    groups = _grids_by_section(rows)
    pedestal = _grid(groups, "Tables", "Sample Pedestal")
    assert pedestal[0] == ["Size", "Solid", "1 Leaf"]
    assert pedestal[1] == ['36" x 60"', "$1,538", "$203"]
    assert "$4,152" not in str(pedestal)
    twin = _grid(groups, "Tables", "Twin Chair")
    assert twin == [["Chair", "Price"], ["Side", "$532"]]
    intro = [tuple(row) for title, grid in _named(rows) if title == "Wood Species" for row in grid[1:]]
    assert ("Walnut", "Add 80%") in intro
    stain = [tuple(row) for title, grid in _named(rows) if title == "Staining" for row in grid[1:]]
    assert ("Special Stain Match", "Add $338") in stain
    extras = [tuple(row) for title, grid in _named(rows) if title == "Extras" for row in grid[1:]]
    assert ("Drop Legs", "Add $203") in extras
    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    for banned in (
        "Net 30",
        "past due",
        "Unfinished",
        "call for",
        "Please call",
        "Lahoma",
        "DISCONTINUED",
        "contact us",
        "wholesale",
    ):
        assert banned.casefold() not in blob.casefold()
    assert not BARE_PAGE_PRICE_RE.search(blob)
    assert "customized." in blob
    chair = _grid(groups, "Chairs", "Sample Chair")
    assert chair[0][1:] == list(WOOD_HEADERS)
    assert chair[1][1] == "$270"
    assert "Arch Back note stays on the right" not in " ".join(
        cell for row in chair for cell in row
    )


def _named(rows):
    title = None
    buf: list[list[str]] = []
    found: list[tuple[str, list[list[str]]]] = []
    for pr in rows:
        if pr.kind == RowKind.SECTION:
            if title and buf:
                found.append((title, buf))
            title = str(pr.cells[0])
            buf = []
        elif pr.kind == RowKind.WIDE and title:
            buf.append([str(cell) for cell in pr.cells])
    if title and buf:
        found.append((title, buf))
    return found


def test_staged_workbooks_split_blocks_and_match_committed_pdf(tmp_path: Path):
    dining, saw = _require_workbooks()
    rows = process_five_star_workbooks(dining, saw, multiplier=2.7)
    assert five_star_forbidden(rows) == []
    groups = _grids_by_section(rows)

    assert len(groups["Tables"]) > 10
    assert len(groups["Chairs"]) > 10
    single_price = {"Bunker Hill Leg Table", "Christy Chair"}
    for title, grid in groups["Tables"]:
        assert title.strip()
        headers = grid[0][1:]
        if title in single_price:
            assert headers == ["Price"]
            continue
        assert headers
        assert "Price" not in headers
        assert all(LEAF_HEADER_RE.match(header) for header in headers), (title, headers)
    for title, grid in groups["Chairs"]:
        assert grid[0][1:] == list(WOOD_HEADERS), title

    species = dict(_named(rows))["Wood Species"]
    assert [tuple(row) for row in species[1:]] == list(SPECIES)
    stain = dict(_named(rows))["Staining"]
    assert ["Special Stain Match", "Add $338"] in stain
    extras = dict(_named(rows))["Extras"]
    assert ["Drop Legs", "Add $203"] in extras

    double = _grid(groups, "Tables", "Double Pedestal with Four Feet")
    assert double[0] == ["Size", "Solid", "1 Leaf", "2 Leaves", "3 Leaves", "4 Leaves"]
    assert double[1][0] == '36" x 60"'
    assert double[1][1] == "$1,538"
    tulip = _grid(groups, "Tables", "Tulip Double Pedestal")
    assert tulip[0] == ["Size", "Solid", "1 Leaf", "2 Leaves", "3 Leaves", "4 Leaves"]
    bunker = _grid(groups, "Tables", "Bunker Hill Leg Table")
    christy = _grid(groups, "Tables", "Christy Chair")
    assert bunker[1] == ['42" x 66" with 1 Self-Storing Leaf', "$2,470"]
    assert christy == [["Chair", "Price"], ["Side", "$532"], ["Arm", "$584"]]
    assert _grid(groups, "Tables", "Keystone")[0][1:] == [
        "1-2 Leaves",
        "3-4 Leaves",
        "5-6 Leaves",
        "7-8 Leaves",
    ]
    assert _grid(groups, "Tables", "Butterfly Leaf")[0][1:] == ['24" Leaf']

    chairs = _grid(groups, "Saw Marked", "Wormy Maple Chairs")
    benches = _grid(groups, "Saw Marked", "Benches")
    names = [row[0] for row in chairs[1:]]
    assert "Lahoma" not in names and "Keystone" not in names
    assert chairs[0] == ["Chair", "SIDE", "ARM"]
    assert benches[0] == ["Length", "Karlisle", "Empire", "Jericho"]
    assert [row[0] for row in benches[1:]] == ['36"', '48"', '60"', '72"', '84"', '96"']
    assert benches[1][1:] == ["$756", "$608", "$959"]
    auburn = _grid(groups, "Saw Marked", "Auburn")
    assert auburn[0] == ["Size", "Solid Top", "2-18\"", "2-22\""]

    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    assert "customized." in blob
    assert not BARE_PAGE_PRICE_RE.search(blob.split("customized.", 1)[1][:80])
    assert blob.count("\u2014") == 0 and blob.count("\u2013") == 0

    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_five_star_retail_pdf(rows, first)
    write_five_star_retail_pdf(rows, second)
    assert first.read_bytes() == second.read_bytes()
    # The committed PDF is the Batch C rebuild, checked in test_savannah_batch_c_guards.
    assert PDF.is_file()
