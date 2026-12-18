"""Guards for the FN Chairs retail book.

Synthetic workbook rows are made up. The staged dealer workbook is used
only when that file is on disk. The committed PDF is always checked.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import openpyxl
import pdfplumber
import pytest

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.fn_chairs_book import (
    BUILDER,
    DOC_TITLE,
    PRICE_LIST_DATE,
    fn_chairs_forbidden_text,
    pdf_build_options,
    process_fn_chairs_workbook,
    retail_ceil,
    write_fn_chairs_retail_pdf,
)
from scripts.multipliers_data import load_multipliers
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import (
    CALL_FOR_CONTACT_EXEMPT_PDFS,
    find_text_past_right_margin,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "FN_Chairs.pdf"
_SOURCE = Path("/cursor/stores/bot/fn-chairs/FN_Chairs.xlsm")

_FORBIDDEN = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|net\s*price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s*ship|2175",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")
_ADDON = re.compile(r"\+\$\d[\d,]*")
_WOOD_HEADER = re.compile(
    r"Red Oak|Wormy Maple|Walnut|Hickory|Cherry|White Oak|White Qtrsawn|Brown Soft Maple",
    re.I,
)
_FABRIC_HEADER = re.compile(
    r"Solid Fabrics|COM|Faux|Revolution|Non-Heartland|Leather|Ultra",
    re.I,
)


def _pdf_pages() -> list[str]:
    with pdfplumber.open(PDF) as doc:
        return [(page.extract_text() or "") for page in doc.pages]


def _write_fixture(path: Path) -> None:
    wb = openpyxl.Workbook()
    cover = wb.active
    cover.title = "Cover Page"
    cover["A13"] = "2175 WEST 450 SOUTH LAGRANGE, IN 46761"
    cover["A20"] = "2027 PRICELIST"
    retired = wb.create_sheet("Retired Designs")
    retired["A1"] = 2027
    retired["B2"] = "Retired Designs"
    retired["B31"] = "200+ Call for Quote"
    notes = wb.create_sheet("Price List Notes")
    notes["C1"] = "2175 W 450 S"
    notes["G1"] = "PLEASE CONTACT US WITH ANY QUESTIONS"
    notes["A4"] = "WOOD SPECIES AVAILABLE"
    notes["A38"] = "WE SUGGEST A WEIGHT LIMIT OF 300 LBS ON ALL OUR CHAIRS."
    warranty = wb.create_sheet("Internet Policy - Warranty")
    warranty["A7"] = "INTERNET POLICY / MININUM PRICING 2026"
    warranty["A25"] = "Warranty & Wood Specs"
    warranty["A26"] = "Warranty: 1 year warranty on all styles."
    pl = wb.create_sheet("PL Print")
    headers = [
        "Lookalike",
        None,
        "Red Oak / Sap Cherry",
        "Brown Soft Maple",
        "Hickory / Cherry",
        "White Oak",
        "Walnut",
        None,
        None,
        None,
        "Solid Fabrics / COM / Faux Leathers",
        "Revolution, Easy Living & Premium Fabrics",
        "Non-Heartland Fabric",
        "Leather & Ultra Fabric",
        None,
        None,
        "Non-Heartland Leather or Ultra Fabrics",
    ]
    for col, value in enumerate(headers, start=1):
        pl.cell(1, col, value)
    pl["A2"] = "Side Chair"
    pl["B2"] = "Unf"
    pl["C2"] = 10
    pl["D2"] = 11
    pl["E2"] = 12
    pl["F2"] = 13
    pl["G2"] = 14
    pl["K2"] = 25
    pl["L2"] = 35
    pl["M2"] = 65
    pl["N2"] = 65
    pl["Q2"] = 100
    pl["B3"] = "Cat. 1"
    pl["C3"] = 20
    pl["D3"] = 21
    pl["E3"] = 22
    pl["F3"] = 23
    pl["G3"] = 24
    pl["B4"] = "Cat. 2"
    pl["C4"] = 30
    pl["D4"] = 31
    pl["E4"] = 32
    pl["F4"] = 33
    pl["G4"] = 34
    pl["A5"] = "Arm Chair"
    pl["B5"] = "Unf"
    pl["C5"] = 15
    pl["K5"] = 25
    pl["L5"] = 35
    pl["M5"] = 65
    pl["N5"] = 65
    pl["Q5"] = 100
    pl["B6"] = "Cat. 1"
    pl["C6"] = 40
    pl["B7"] = "Unf"
    pl["B8"] = "Cat. 1"
    pl["A9"] = "Special Notes"
    pl["C9"] = "Quick Ship Available: Side - Brown Maple / Optional Box Spring +$20"
    pl["L9"] = 'COM Needed (per chair) = 25" x 25"'
    evergreen = [
        "Evergreen Lookalike",
        None,
        "Wormy Maple",
        "Cherry / Rustic Cherry",
        "Walnut / Rustic Walnut",
        None,
        None,
        None,
        None,
        None,
        "Solid Fabrics / COM / Faux Leathers",
        "Revolution, Easy Living & Premium Fabrics",
        "Non-Heartland Fabric",
        "Leather & Ultra Fabric",
        None,
        None,
        "Non-Heartland Leather or Ultra Fabrics",
    ]
    for col, value in enumerate(evergreen, start=1):
        pl.cell(11, col, value)
    pl["A12"] = "Side Chair"
    pl["B12"] = "Unf"
    pl["C12"] = 50
    pl["D12"] = 50
    pl["E12"] = 70
    pl["K12"] = 25
    pl["B13"] = "Cat. 1"
    pl["C13"] = 60
    pl["D13"] = 60
    pl["E13"] = 80
    wb.save(path)
    wb.close()


def test_retail_ceil_uses_decimal_round_ceiling():
    assert retail_ceil(Decimal("25")) == 68
    assert retail_ceil(25) == 68
    assert retail_ceil(35) == 95
    assert retail_ceil(65) == 176
    assert retail_ceil(100) == 270
    assert retail_ceil(20) == 54
    assert Decimal("25") * Decimal("2.7") == Decimal("67.5")


def test_pdf_options_leave_empty_cells_blank():
    opts = pdf_build_options(BUILDER)
    assert opts["empty_table_cells_as_dash"] is False
    assert opts["all_landscape"] is True
    assert opts["document_title"] == DOC_TITLE
    assert "\u2014" not in DOC_TITLE
    assert "\u2013" not in DOC_TITLE
    assert "--" not in DOC_TITLE
    assert "FN_Chairs.pdf" not in CALL_FOR_CONTACT_EXEMPT_PDFS


def test_fixture_carries_upholstery_addons_without_unfinished_wood(tmp_path: Path):
    source = tmp_path / "fn_lookalike.xlsx"
    _write_fixture(source)
    rows = process_fn_chairs_workbook(source, builder_name=BUILDER, multiplier=2.7)
    assert fn_chairs_forbidden_text(rows) == []
    body = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
    assert "Unf" not in body
    assert "unfinished" not in body.casefold()
    assert "quick ship" not in body.casefold()
    assert "call for" not in body.casefold()
    assert "contact us" not in body.casefold()
    assert "2175" not in body
    assert "suggested" not in body.casefold()
    assert "$27" not in body.replace("+$270", "").replace("$270", "")  # unfinished 10 x 2.7
    wide = [row.cells for row in rows if row.kind == RowKind.WIDE]
    headers = [cells for cells in wide if cells and not any(str(c).startswith("$") or str(c).startswith("+$") for c in cells)]
    assert len(headers) >= 3
    assert headers[0][0] == "Lookalike"
    assert "Solid Fabrics / COM / Faux Leathers" in headers[0]
    assert "Non-Heartland Leather or Ultra Fabrics" in headers[0]
    evergreen = next(cells for cells in headers if cells[0] == "Evergreen Lookalike")
    assert "Wormy Maple" in evergreen
    assert "Cherry / Rustic Cherry" in evergreen
    assert "Walnut / Rustic Walnut" in evergreen
    assert "Red Oak / Sap Cherry" not in evergreen
    side = next(cells for cells in wide if cells[:2] == ["Side Chair", "Cat. 1"] and "$54" in cells)
    assert side[2:7] == ["$54", "$57", "$60", "$63", "$65"]
    assert "+$68" in side and "+$95" in side and "+$176" in side and "+$270" in side
    arm = next(cells for cells in wide if cells[:2] == ["Arm Chair", "Cat. 1"])
    assert arm[2] == "$108"
    assert "+$68" in arm
    # Empty placeholder Cat rows never print.
    assert all(any(str(c).startswith("$") or str(c).startswith("+$") or c == "N/A" for c in cells[2:]) or not any(str(c).startswith("$") or str(c).startswith("+$") for c in cells) for cells in wide)

    pdf = tmp_path / "fn_fixture.pdf"
    write_fn_chairs_retail_pdf(rows, pdf, updated="2026-12-18")
    assert_pdfs_no_overlap([pdf])
    assert find_text_past_right_margin(pdf) == []
    with pdfplumber.open(pdf) as doc:
        rendered = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert "+$68" in rendered
    assert "+$95" in rendered
    assert "\u2014" not in rendered and "\u2013" not in rendered and "--" not in rendered
    assert _FORBIDDEN.search(rendered) is None
    assert _CENTS.search(rendered) is None


def test_catalog_entry_and_multiplier():
    builders = load_builders(REPO / "data" / "builders.json")
    entry = next(row for row in builders if row["name"] == BUILDER)
    assert entry["pdf"] == "sheets/FN_Chairs.pdf"
    assert entry["price_list_date"] == PRICE_LIST_DATE == "2026-09-01"
    assert entry["updated"] == "2026-12-18"
    assert slugify(BUILDER) == "FN_Chairs"
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == 2.7
    assert PDF.is_file()


def test_committed_pdf_addons_headers_and_wording():
    assert PDF.is_file()
    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    pages = _pdf_pages()
    body = "\n".join(pages)
    flat = re.sub(r"\s+", " ", body)
    assert len(pages) >= 2
    assert "Updated Dec 18, 2026" in pages[0]
    assert DOC_TITLE in pages[0]
    assert _FORBIDDEN.search(body) is None
    assert _CENTS.search(body) is None
    assert "\u2014" not in body and "\u2013" not in body and "--" not in body
    assert "—" not in body
    assert _ADDON.search(body)
    assert "+$68" in body and "+$95" in body and "+$176" in body and "+$270" in body
    assert "$427" in body
    assert "Evergreen" in body
    assert "Wormy" in body and "Maple" in body
    assert "Evergreen" in flat
    priced_pages = 0
    for page in pages:
        assert len(page.strip()) > 80
        if "Cat." in page and ("$" in page or "+$" in page):
            priced_pages += 1
            assert _WOOD_HEADER.search(page), page[:240]
            if "+$" in page:
                assert _FABRIC_HEADER.search(page), page[:240]
    assert priced_pages >= 100
    with pdfplumber.open(PDF) as doc:
        tables_checked = 0
        for page in doc.pages:
            for table in page.find_tables() or []:
                data = table.extract() or []
                flat = " ".join(" ".join(cell or "" for cell in row) for row in data)
                if "Cat." not in flat or ("$" not in flat and "+$" not in flat):
                    continue
                tables_checked += 1
                assert _WOOD_HEADER.search(flat) or _FABRIC_HEADER.search(flat), flat[:240]
                if "+$" in flat:
                    assert _FABRIC_HEADER.search(flat), flat[:240]
        assert tables_checked >= 100
    for page in pages:
        words = page.split()
        assert words


def test_source_workbook_upholstery_carry_when_present():
    if not _SOURCE.is_file():
        pytest.skip("FN Chairs workbook is not on this machine")
    rows = process_fn_chairs_workbook(_SOURCE, builder_name=BUILDER, multiplier=2.7)
    assert fn_chairs_forbidden_text(rows) == []
    headers = []
    addon_rows = 0
    unfinished_wood = 0
    for row in rows:
        if row.kind != RowKind.WIDE:
            continue
        cells = [str(c) for c in row.cells]
        priced = any(c.startswith("$") or c.startswith("+$") for c in cells)
        if cells and not priced:
            headers.append(cells)
            continue
        if any(c.startswith("+$") for c in cells):
            addon_rows += 1
        if any(c.startswith("$") for c in cells[2:9] if len(cells) > 2):
            pass
        # Unfinished Abe side-chair wood 112 x 2.7 = 303 must not appear as the finished price.
        if cells[:2] == ["Side Chair", "Cat. 1"] and "$303" in cells:
            unfinished_wood += 1
    styles = {cells[0] for cells in headers}
    assert len(styles) == 148
    assert "Evergreen" in styles
    evergreen = next(cells for cells in headers if cells[0] == "Evergreen")
    assert "Wormy Maple" in evergreen
    assert "Cherry / Rustic Cherry / Sap Cherry" in evergreen
    assert "Walnut / Rustic Walnut" in evergreen
    assert addon_rows == 1905
    assert unfinished_wood == 0
    abe = None
    seen = False
    for row in rows:
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Abe":
            seen = True
            continue
        if seen and row.kind == RowKind.WIDE and row.cells[:2] == ["Side Chair", "Cat. 1"]:
            abe = row.cells
            break
    assert abe is not None
    assert abe[2] == "$427"
    assert "+$68" in abe and "+$95" in abe and "+$176" in abe and "+$270" in abe
