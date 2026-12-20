"""Guards for Viztech day20261214 extraction.

Sample costs are made-up look-alikes. They are not cells from the Y&T
Woodcraft, Yoder's Rocker Shop, or Yoder's Woodworking workbooks (hidden
sheets included). Retail expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261214 import (
    _rocker_price_header,
    _wood_header,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    pdf_build_options,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
PACK_ROOT = Path("/tmp/day20261214/day20261214")

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
VIZTECH_BOOK_SHA256 = "efb087caf1ecc1bcabaccd052a6d41e3a96d75cb71999231fed43b63c023410f"
IMPORT_VIZTECH_BATCH_SHA256 = "8517064d1fe697288cfb470b98390c57e0ca18f78d6bf19f843894322eff7f35"

# Invented costs. Confirmed absent from every cell of every sheet in the pack.
FIXTURE_COSTS = (
    Decimal("41.27"),
    Decimal("18.63"),
    Decimal("27.91"),
    Decimal("63.07"),
    Decimal("14.83"),
    Decimal("-14.83"),
    Decimal("33.17"),
    Decimal("52.49"),
    Decimal("6.41"),
    Decimal("19.07"),
    Decimal("88.13"),
    Decimal("7.31"),
    Decimal("104.29"),
    Decimal("23.47"),
    Decimal("31.59"),
    Decimal("44.81"),
    Decimal("58.03"),
    Decimal("9.17"),
    Decimal("16.41"),
    Decimal("21.83"),
    Decimal("37.09"),
)

PACK_FILES = {
    "Y&T Woodcraft": ["yt-woodcraft__YTWC_2026_Pricelist_0926.xlsx"],
    "Yoder's Rocker Shop": ["yoders-rocker-shop__Yoders Rocker Price List.xlsx"],
    "Yoder's Woodworking": ["yoders-woodworking__YWW_2026_Pricelist_0126.xlsx"],
}
# Priced catalog rows (item or description). Option lines are separate.
ITEM_COUNTS = {
    "Y&T Woodcraft": 1079,
    "Yoder's Rocker Shop": 26,
    "Yoder's Woodworking": 26,
}
# Y&T was 194 pages when every 3-column table started on its own page.
PAGE_COUNTS = {
    "Y&T Woodcraft": 97,
    "Yoder's Rocker Shop": 1,
    "Yoder's Woodworking": 5,
}
PRICE_LIST_DATES = {
    "Y&T Woodcraft": "2026-09-01",
    "Yoder's Rocker Shop": "2025-01-01",
    "Yoder's Woodworking": "2026-01-01",
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pack_or_skip() -> Path:
    if not (PACK_ROOT / "manifest.tsv").is_file():
        pytest.skip("day pack workbooks are not on this machine")
    return PACK_ROOT


def _blob(rows) -> str:
    return "\n".join(" | ".join(str(cell) for cell in row.cells) for row in rows)


def _catalog_items(rows) -> int:
    header = None
    count = 0
    for row in rows:
        if (
            row.kind == RowKind.WIDE
            and row.cells
            and row.cells[0] in {"Item", "Description", "Option", "Piece"}
            and not any("$" in str(cell) for cell in row.cells)
        ):
            header = row.cells[0]
            continue
        if row.kind == RowKind.WIDE and any("$" in str(cell) for cell in row.cells):
            if header in {"Item", "Description"}:
                count += 1
    return count


def test_retail_ceil_uses_decimal_and_rounds_up():
    # 41.27 x 2.7 = 111.429 -> 112. Not a vendor cell.
    assert retail_from_amount(Decimal("41.27"), 2.7) == 112
    assert retail_from_amount(Decimal("18.63"), 2.7) == 51
    assert retail_from_amount(Decimal("27.91"), Decimal("2.7")) == 76
    assert retail_from_amount(Decimal("-14.83"), 2.7) == -41
    assert retail_from_amount(Decimal("23.47"), 2.7) == 64


def test_rocker_price_header_separates_the_workbook_woods():
    """The three price-column cells, one wood per line, grouped as the columns read."""
    assert _rocker_price_header("Red Oak     Brown Maple") == "Red Oak\nBrown Maple"
    assert (
        _rocker_price_header(
            "QS White Oak  Rustic Hickory Cherry        Hickory\nGrey Elm"
        )
        == "QS White Oak\nRustic Hickory\nCherry\nHickory\nGrey Elm"
    )
    assert (
        _rocker_price_header("Rust.Cherry     Wormy Maple       Soft Maple ")
        == "Rustic Cherry\nWormy Maple\nSoft Maple"
    )


def test_wood_header_keeps_a_grouped_line_wide_enough():
    label = _wood_header("Red Oak     Brown Maple")
    assert label == "Red Oak Brown Maple"
    stacked = _wood_header("Cherry\nHickory")
    assert stacked == "Cherry Hickory"
    from scripts.viztech_day20261212 import _header_width

    lines = stacked.split("\n")
    assert _header_width(lines[0]) + 0.5 >= max(_header_width(line) for line in lines)


def test_filename_and_pricelist_title_dates(tmp_path):
    stamped = tmp_path / "yt__YTWC_2026_Pricelist_0926.xlsx"
    book = Workbook()
    book.active["A1"] = "2026 Price List"
    book.save(stamped)
    book.close()
    assert infer_for_viztech_files([stamped]).isoformat() == "2026-09-01"

    january = tmp_path / "yww__YWW_2026_Pricelist_0126.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Wholesale"
    sheet["A1"] = "2026 Price List"
    book.save(january)
    book.close()
    assert infer_for_viztech_files([january]).isoformat() == "2026-01-01"

    titled = tmp_path / "rocker.xlsx"
    book = Workbook()
    book.active["A1"] = "Wholesale Pricelist 2025"
    book.save(titled)
    book.close()
    assert infer_for_viztech_files([titled]).isoformat() == "2025-01-01"

    plain = tmp_path / "catalog.xlsx"
    book = Workbook()
    book.active["A1"] = "2026 Price List"
    book.save(plain)
    book.close()
    assert infer_for_viztech_files([plain]) is None


def test_yt_uses_wholesale_sheet_and_marks_dollars_once(tmp_path):
    path = tmp_path / "yt.xlsx"
    book = Workbook()
    wholesale = book.active
    wholesale.title = "Wholesale"
    wholesale.sheet_state = "hidden"
    wholesale["A2"] = "1-20"
    wholesale["B2"] = "Bench"
    wholesale["C2"] = '401/4"W'
    wholesale["D2"] = 41.27
    wholesale["A3"] = "1-21"
    wholesale["B3"] = "Unfinished bench"
    wholesale["D3"] = 18.63
    wholesale["F4"] = "OPTIONS"
    wholesale["F5"] = "WOOD SPECIES"
    wholesale["F6"] = "Sap Cherry"
    wholesale["I6"] = "25% Upcharge"
    wholesale["F7"] = "Unfinished"
    wholesale["I7"] = "5% Less"
    wholesale["F8"] = "Extra Drawer"
    wholesale["H8"] = 27.91
    wholesale["F11"] = "OPTIONS"
    wholesale["F12"] = "WOOD SPECIES"
    wholesale["F13"] = "Sap Cherry"
    wholesale["I13"] = "25% Upcharge"
    wholesale["F14"] = "Extra Drawer"
    wholesale["H14"] = 27.91
    wholesale["F17"] = "OPTIONS"
    wholesale["F18"] = "WOOD SPECIES"
    wholesale["F19"] = "Sap Cherry"
    wholesale["I19"] = "20% Upcharge"
    wholesale["A22"] = "LEATHER SEATING UPCHARGE"
    wholesale["F30"] = "Sofa"
    wholesale["G30"] = "8 Yds"
    wholesale["H30"] = -14.83
    retail = book.create_sheet("Retail")
    retail["A1"] = "Y & T Woodcraft RETAIL PRICE LIST"
    retail["A2"] = "=Wholesale!D2*Retail!$K$11"
    retail["D2"] = 88.13
    book.save(path)
    book.close()

    assert detect_basis(path, "Y&T Woodcraft") == "wholesale"
    result = merge_builder_files([path], builder_name="Y&T Woodcraft", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "1-20 | Bench, 40 1/4\"W | $112" in blob
    assert "1-21" not in blob
    assert "unfinished" not in blob.casefold()
    assert "Sap Cherry | 25%" in blob
    assert "Sap Cherry | 20%" in blob
    assert blob.count("Sap Cherry | 25%") == 1
    assert "5% Less" not in blob
    assert " | 5%" not in blob
    assert "Extra Drawer | $76" in blob
    assert "Sofa | 8 Yds | -$41" in blob
    # The visible retail cell is not the price, and a dollar is not marked up twice.
    assert "$238" not in blob
    assert "$303" not in blob
    assert "$206" not in blob
    assert "-$111" not in blob
    assert "88.13" not in blob
    assert "41.27" not in blob


def test_retail_only_sheet_does_not_apply_the_multiplier(tmp_path):
    path = tmp_path / "retail-only.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "RETAIL PRICE LIST"
    sheet["A2"] = "Item"
    sheet["B2"] = "Description"
    sheet["C2"] = "Oak"
    sheet["A3"] = "BC-1"
    sheet["B3"] = "Case"
    sheet["C3"] = 41.27
    book.save(path)
    book.close()
    assert detect_basis(path, "Yoder's Rocker Shop") == "retail"
    result = merge_builder_files([path], builder_name="Yoder's Rocker Shop", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    blob = _blob(result.rows)
    assert "$42" in blob
    assert "$112" not in blob


def test_rocker_keeps_each_wood_and_marks_a_glass_add_once(tmp_path):
    path = tmp_path / "rocker.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "Wholesale Pricelist 2025"
    sheet["A8"] = "Item"
    sheet["B8"] = "Description"
    sheet["C8"] = "Red Oak     Brown Maple"
    sheet["D8"] = "Cherry\nHickory"
    sheet["E8"] = "Walnut"
    sheet["A9"] = "BC-550"
    sheet["B9"] = "Bookcase"
    sheet["C9"] = 41.27
    sheet["D9"] = 18.63
    sheet["E9"] = 6.41
    sheet["A10"] = "Prices for unfinished furniture is 8% less"
    sheet["B11"] = "Beveled glass add $14.83"
    sheet["B12"] = "Call for walnut pricing"
    book.save(path)
    book.close()
    assert detect_basis(path, "Yoder's Rocker Shop") == "wholesale"
    result = merge_builder_files([path], builder_name="Yoder's Rocker Shop", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "Red Oak\nBrown Maple" in blob
    assert "Cherry\nHickory" in blob
    assert "BC-550 | Bookcase | $112 | $51 | $18" in blob
    assert "Beveled glass add $41" in blob
    assert "unfinished" not in blob.casefold()
    assert "call for" not in blob.casefold()
    assert "wholesale" not in blob.casefold()
    # 14.83 marked up a second time would be 111.
    assert "$111" not in blob


def test_yww_does_not_copy_a_wood_or_publish_unfinished(tmp_path):
    path = tmp_path / "yww.xlsx"
    book = Workbook()
    wholesale = book.active
    wholesale.title = "Wholesale"
    wholesale.sheet_state = "hidden"
    wholesale["A1"] = "Yoder's Woodworking"
    wholesale["A2"] = "Yoder's Craft Center"
    wholesale["C2"] = "Red Oak,\nBr. Maple"
    wholesale["D2"] = "Cherry"
    wholesale["E2"] = "Hickory"
    wholesale["A3"] = "Bench"
    wholesale["C3"] = 41.27
    wholesale["E3"] = 18.63
    wholesale["A4"] = "S-900"
    wholesale["B4"] = "Unfinished"
    wholesale["C4"] = 27.91
    wholesale["A5"] = "Add $23.47 for the treadle"
    retail = book.create_sheet("Retail")
    retail["A1"] = "RETAIL PRICE LIST"
    retail["A2"] = "=ROUNDUP((Wholesale!C3*Mark_Up)+Wholesale!C3,0)"
    retail["C3"] = 88.13
    book.save(path)
    book.close()
    assert detect_basis(path, "Yoder's Woodworking") == "wholesale"
    result = merge_builder_files([path], builder_name="Yoder's Woodworking", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "Bench | $112 |  | $51" in blob
    assert "S-900" not in blob
    assert "unfinished" not in blob.casefold()
    assert "Add $64 for the treadle" in blob
    assert "$173" not in blob  # 64 marked up again
    assert "$238" not in blob
    assert not any(
        row.kind == RowKind.SUBHEAD and row.cells == ["Yoder's Woodworking"]
        for row in result.rows
    )
    assert any(
        row.kind == RowKind.SUBHEAD and row.cells == ["Yoder's Craft Center"]
        for row in result.rows
    )


def test_dispatch_options_and_catalog_entries():
    assert is_day_pack_builder("Y&T Woodcraft")
    assert is_day_pack_builder("@Yoder's Rocker Shop")
    assert is_day_pack_builder("Yoder\u2019s Woodworking")
    assert not is_day_pack_builder("Y&M Chair")
    assert not uses_compact_first_page("Y&T Woodcraft")
    assert pdf_build_options("Yoder's Woodworking") == {
        "empty_table_cells_as_dash": False,
        "percent_cells_are_values": True,
        "fit_stacked_header_words": True,
        "fresh_narrow_page": False,
    }
    assert pdf_build_options("Y&T Woodcraft")["fresh_narrow_page"] is False
    assert pdf_build_options("Yoder's Rocker Shop")["fresh_narrow_page"] is False
    assert pdf_build_options("Someone Else") == {}
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256

    builders = {entry["name"]: entry for entry in load_builders(REPO_ROOT / "data" / "builders.json")}
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name, when in PRICE_LIST_DATES.items():
        expected_updated = "2026-12-19" if name == "Y&T Woodcraft" else "2026-12-14"
        assert builders[name]["updated"] == expected_updated
        assert builders[name]["price_list_date"] == when
        assert builders[name]["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / builders[name]["pdf"]).is_file()


def test_fixture_costs_are_absent_from_the_pack():
    root = _pack_or_skip()
    import openpyxl

    seen: set[Decimal] = set()

    def _take(value: object) -> None:
        if isinstance(value, bool) or value is None:
            return
        if isinstance(value, (int, float, Decimal)):
            seen.add(Decimal(str(value)))
            return
        if isinstance(value, str):
            for token in re.findall(r"-?\d+\.\d+", value):
                seen.add(Decimal(token))

    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        for data_only in (False, True):
            book = openpyxl.load_workbook(path, data_only=data_only, read_only=True)
            try:
                for name in book.sheetnames:
                    for row in book[name].iter_rows(values_only=True):
                        for value in row:
                            _take(value)
            finally:
                book.close()
    assert FIXTURE_COSTS
    assert set(FIXTURE_COSTS).isdisjoint(seen)


def test_pack_is_wholesale_with_pinned_counts_and_no_forbidden_text():
    root = _pack_or_skip()
    for name, filenames in PACK_FILES.items():
        paths = [root / filename for filename in filenames]
        assert all(detect_basis(path, name) == "wholesale" for path in paths)
        assert infer_for_viztech_files(paths).isoformat() == PRICE_LIST_DATES[name]
        result = merge_builder_files(paths, builder_name=name, multiplier=2.7)
        assert result.warnings == []
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows).casefold()
        assert "wholesale" not in blob
        assert "dealer" not in blob
        assert "unfinished" not in blob
        assert "approx" not in blob
        assert _catalog_items(result.rows) == ITEM_COUNTS[name]


def test_day_pdfs_are_whole_dollars_and_inside_the_margin():
    import pdfplumber

    from scripts.pdf_overlap_check import assert_pdfs_no_overlap
    from scripts.pdf_quality_check import find_text_past_right_margin

    cents = re.compile(r"\$\d[\d,]*\.\d")
    paths = []
    for name, pages in PAGE_COUNTS.items():
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        assert path.is_file()
        paths.append(path)
        with pdfplumber.open(path) as pdf:
            assert len(pdf.pages) == pages
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert cents.search(text) is None
        low = text.casefold()
        assert "wholesale" not in low
        assert "dealer" not in low
        assert "unfinished" not in low
        assert "approx" not in low
        assert "&amp;" not in text
        assert find_text_past_right_margin(path) == []
    assert_pdfs_no_overlap(paths)

    def _text(name: str) -> str:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    yt = _text("Y&T Woodcraft")
    assert "25%" in yt and "20%" in yt
    assert "Finished Backs on Desks" in yt
    assert "Prime price covers Oak / Brown Maple" in yt
    assert "8 Yds" in yt and "-$" in yt
    rocker = _text("Yoder's Rocker Shop")
    assert "BOOKCASES" in rocker and "WINE CABINETS" in rocker
    for wood in (
        "Red Oak",
        "Brown Maple",
        "QS White Oak",
        "Rustic Hickory",
        "Grey Elm",
        "Rustic Cherry",
        "Wormy Maple",
        "Soft Maple",
    ):
        assert wood in rocker
    assert "Rust.Cherry" not in rocker
    assert "Red Oak Brown Maple" not in rocker
    assert "Rustic Hickory Cherry" not in rocker
    yww = _text("Yoder's Woodworking")
    assert "Craft Center" in yww
    assert "Rough Sawn Wormy Maple ONLY" in yww
    assert "Aspen Wood ONLY" in yww
    assert PAGE_COUNTS["Y&T Woodcraft"] < 100


def _pdf_body_lines(text: str, page_no: int, banner: str) -> list[str]:
    skip = {banner, "Foothills Amish Furniture · Landrum, SC", f"Page {page_no}"}
    lines: list[str] = []
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line in skip or line.startswith("Updated "):
            continue
        lines.append(line)
    return lines


def test_style_headings_stay_with_their_tables():
    """A style heading is not the last line on a page, and named orphans stay with their rows."""
    import pdfplumber

    books: dict[str, list[list[str]]] = {}
    for name in PAGE_COUNTS:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        with pdfplumber.open(path) as pdf:
            assert len(pdf.pages) == PAGE_COUNTS[name]
            books[name] = [
                _pdf_body_lines(page.extract_text() or "", index, name)
                for index, page in enumerate(pdf.pages, start=1)
            ]
    assert len(books["Y&T Woodcraft"]) < 100

    for name, pages in books.items():
        kept_with_table: set[str] = set()
        for lines in pages:
            for prev, nxt in zip(lines, lines[1:]):
                if nxt == "Price list":
                    kept_with_table.add(prev)
        if name != "Y&T Woodcraft":
            assert kept_with_table, name
        for index, lines in enumerate(pages, start=1):
            assert lines, f"{name} page {index} is blank"
            assert lines[-1] != "Price list", f"{name} page {index} ends on the table banner"
            assert lines[-1] not in kept_with_table, (
                f"{name} page {index} ends on heading {lines[-1]!r}"
            )

    def _pages(name: str, needle: str) -> list[list[str]]:
        found = [lines for lines in books[name] if any(needle in line for line in lines)]
        assert found, needle
        return found

    for lines in _pages("Y&T Woodcraft", "6005"):
        blob = "\n".join(lines)
        assert "Sofa Beds" in blob
        assert "$6,368" in blob
    for lines in _pages("Y&T Woodcraft", "6008"):
        blob = "\n".join(lines)
        assert "Recliner" in blob
        assert "$6,160" in blob
    for lines in _pages("Yoder's Woodworking", "Sewing Cabinet Collection"):
        assert any("S-900" in line for line in lines)
    for lines in _pages("Yoder's Woodworking", "Yoder's Desks"):
        assert any("Country Lift Desk" in line or "S-700" in line for line in lines)
    for lines in _pages("Yoder's Rocker Shop", "WINE CABINETS"):
        assert any("WC621" in line for line in lines)
