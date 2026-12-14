"""Guards for Viztech day20261213 extraction.

Sample costs are made-up look-alikes. They are not cells from the Wildwood
Rustic Creations, Windy Acres, Wood Grains and Resin, Woodland Woodworking,
or Y&M Chair workbooks (hidden sheets included). Retail expectations go
through Decimal ceil.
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
from scripts.viztech_day20261213 import (
    _clean_label,
    _grain_description,
    _split_item_desc,
    customer_text,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    pdf_build_options,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
PACK_ROOT = Path("/tmp/day20261213")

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
    Decimal("12.73"),
)

PACK_FILES = {
    "Wildwood Rustic Creations": [
        "wildwood-rustic-creations__WWR_2026_Pricelist_1126_Corrected.xlsx"
    ],
    "Windy Acres": ["windy-acres__WAF_2026_Pricelist_011326.xlsx"],
    "Wood Grains and Resin": ["wood-grains-and-resin__WGR_2026_Pricelist_0326.xls"],
    "Woodland Woodworking": [
        "woodland-woodworking__2026_Main_Pricelist_0426.xlsx",
        "woodland-woodworking__2026_Bookcase_Pricelist_0426.xlsx",
        "woodland-woodworking__2026_Vernella_Pricelist_0426.xlsx",
    ],
    "Y&M Chair": ["ym-chair__Y-M-Chair-Price-Book-Revised_1026.xlsx"],
}
ITEM_COUNTS = {
    "wildwood-rustic-creations__WWR_2026_Pricelist_1126_Corrected.xlsx": 88,
    "windy-acres__WAF_2026_Pricelist_011326.xlsx": 202,
    "wood-grains-and-resin__WGR_2026_Pricelist_0326.xls": 414,
    "woodland-woodworking__2026_Main_Pricelist_0426.xlsx": 238,
    "woodland-woodworking__2026_Bookcase_Pricelist_0426.xlsx": 104,
    "woodland-woodworking__2026_Vernella_Pricelist_0426.xlsx": 382,
    "ym-chair__Y-M-Chair-Price-Book-Revised_1026.xlsx": 1372,
}
PRICE_LIST_DATES = {
    "Wildwood Rustic Creations": "2026-11-01",
    "Windy Acres": "2026-01-13",
    "Wood Grains and Resin": "2026-03-01",
    "Woodland Woodworking": "2026-04-01",
    "Y&M Chair": "2026-10-01",
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pack_or_skip() -> Path:
    if not (PACK_ROOT / "manifest.tsv").is_file():
        pytest.skip("day pack workbooks are not on this machine")
    return PACK_ROOT


def _items(rows) -> list:
    return [
        row
        for row in rows
        if row.kind == RowKind.WIDE
        and row.cells
        and row.cells[0] != "Item"
        and any(str(cell).startswith("$") or str(cell).startswith("-$") for cell in row.cells)
    ]


def _blob(rows) -> str:
    return "\n".join(" | ".join(str(cell) for cell in row.cells) for row in rows)


class _Sheet:
    nrows = 1

    def cell_value(self, row: int, col: int) -> str:
        return ""


def test_retail_ceil_uses_decimal_and_rounds_up():
    # 41.27 x 2.7 = 111.429 -> 112. Not a vendor cell.
    assert retail_from_amount(Decimal("41.27"), 2.7) == 112
    assert retail_from_amount(Decimal("18.63"), 2.7) == 51
    assert retail_from_amount(Decimal("27.91"), Decimal("2.7")) == 76
    # A fraction just above a dollar still rounds up.
    assert retail_from_amount(Decimal("19.07"), 2.7) == 52


def test_customer_text_slash_unfinished_and_percents():
    assert "/" in customer_text("-$95~Leather+$135", 1)
    assert "~" not in customer_text("-$95~Leather+$135", 1)
    assert customer_text("For Unfinished Beds: King deduct $33.17", 2.7) == ""
    kept = customer_text(
        "Convert to Platform Bed - Add: King $52.49 | Deduct $6.41 for Unfinished Platform Bed",
        2.7,
    )
    assert "$142" in kept
    assert "6.41" not in kept
    assert "$18" not in kept
    assert "unfinished" not in kept.casefold()
    assert customer_text("Walnut, add 60% over Oak", 2.7) == "Walnut, add 60% over Oak"
    assert customer_text("Once logged in, open the portal", 2.7) == ""
    assert customer_text("For two tone add 33.17", 2.7) == "For two tone add $90"
    # 5.00 x 2.7 = 13.5 -> 14. The source has no dollar sign.
    assert customer_text("Add 5.00 per drawer for other specie.", 2.7) == (
        "Add $14 per drawer for other specie"
    )
    # "$15." is fifteen dollars. ceil(15 x 2.7) = 41, and the period does not stay.
    assert customer_text("$15. per drawer surcharge", 2.7) == "$41 per drawer surcharge"
    assert customer_text("We will send to your local finisher for $2.00 per chair", 2.7) == ""
    assert (
        customer_text(
            "All Chairs will be sent to Ely Finishing unless otherwise specified.",
            2.7,
        )
        == ""
    )


def test_size_is_not_an_item_code_and_is_not_repeated():
    assert _split_item_desc("12 x 12") == ("12 x 12", "")
    assert _split_item_desc("AL710 Side Chair") == ("AL710", "Side Chair")
    desc, group = _grain_description([(0, "12 x 12")], "", 0, _Sheet(), set())
    assert desc == "12 x 12"
    assert group == ""
    label = _clean_label("shapes K & L R. Walnut")
    assert "Rustic" in label
    assert "\nR.\n" not in f"\n{label}\n"
    lines = label.split("\n")
    # The first header line is what sizes the column.
    from scripts.viztech_day20261212 import _header_width

    assert _header_width(lines[0]) + 0.5 >= max(_header_width(line) for line in lines)


def test_filename_stamp_allows_a_trailing_word(tmp_path):
    corrected = tmp_path / "wildwood__WWR_2026_Pricelist_1126_Corrected.xlsx"
    book = Workbook()
    book.active["A1"] = "Wholesale Price List"
    book.save(corrected)
    book.close()
    assert infer_for_viztech_files([corrected]).isoformat() == "2026-11-01"

    day = tmp_path / "windy__WAF_2026_Pricelist_011326.xlsx"
    book = Workbook()
    book.active["A1"] = "Wholesale"
    book.save(day)
    book.close()
    assert infer_for_viztech_files([day]).isoformat() == "2026-01-13"

    book = Workbook()
    book.active["A1"] = "Price list"
    xlsx = tmp_path / "grains__WGR_2026_Pricelist_0326.xlsx"
    book.save(xlsx)
    book.close()
    assert infer_for_viztech_files([xlsx]).isoformat() == "2026-03-01"


def test_wildwood_publishes_finished_only(tmp_path):
    path = tmp_path / "wildwood-rustic-creations__WWR_2026_Pricelist_1126_Corrected.xlsx"
    book = Workbook()
    mark = book.active
    mark.title = "MarkUp"
    mark["A1"] = 1
    prices = book.create_sheet("Prices")
    prices["A1"] = "Item"
    prices["B1"] = "Name"
    prices["C1"] = "Finished"
    prices["D1"] = "Price for 10 items or more"
    prices["A2"] = "4072"
    prices["B2"] = "Bookshelf"
    prices["C2"] = 41.27
    prices["D2"] = 18.63
    prices["A3"] = "Wholesale Price List"
    book.save(path)
    book.close()
    assert detect_basis(path, "Wildwood Rustic Creations") == "wholesale"
    result = merge_builder_files([path], builder_name="Wildwood Rustic Creations", multiplier=2.7)
    blob = _blob(result.rows)
    assert result.warnings == []
    assert ["4072", "Bookshelf", "$112"] in [row.cells for row in _items(result.rows)]
    assert "$51" not in blob
    assert "unfinished" not in blob.casefold()


def test_flag_grid_keeps_the_item_number_and_fraction_dimensions(tmp_path):
    path = tmp_path / "windy-acres__WAF_2026_Pricelist_011326.xlsx"
    book = Workbook()
    mark = book.active
    mark.title = "MarkUp"
    mark["A1"] = 1
    sheet = book.create_sheet("Bedroom Collection")
    sheet["B1"] = "Addie"
    sheet["F1"] = "Oak"
    sheet["B2"] = "ITEM #"
    sheet["C2"] = "Description"
    sheet["D2"] = 'D"'
    sheet["E2"] = 'W"'
    sheet["F2"] = "Finished"
    sheet["G2"] = "Unfinished"
    sheet["B3"] = 88001
    sheet["C3"] = "Night stand"
    sheet["D3"] = 14.83
    sheet["D3"].number_format = "# ?/?"
    sheet["E3"] = 6.41
    sheet["E3"].number_format = "# ?/?"
    sheet["F3"] = 27.91
    sheet["G3"] = 18.63
    sheet["B5"] = "For two tone add 33.17"
    sheet.print_area = "A1:G5"
    sheet["A6"] = "Wholesale list"
    book.save(path)
    book.close()
    result = merge_builder_files([path], builder_name="Windy Acres", multiplier=2.7)
    blob = _blob(result.rows)
    row = next(item.cells for item in _items(result.rows) if item.cells[0] == "88001")
    assert "14.83" in row[1]
    assert "6.41" in row[1]
    assert "$76" in row
    assert "$51" not in blob
    assert "For two tone add $90" in blob
    assert "logged" not in blob.casefold()


def test_retail_list_is_not_multiplied(tmp_path):
    path = tmp_path / "ym-chair__Y-M-Chair-Price-Book-Revised_1026.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Chairs"
    sheet["A1"] = "Retail Price List"
    sheet["A2"] = "Oak"
    sheet["A3"] = "SKU"
    sheet["B3"] = "Description"
    sheet["C3"] = "Fin."
    sheet["A4"] = "AL1"
    sheet["B4"] = "Side Chair"
    sheet["C4"] = 41.27
    sheet.print_area = "A1:C4"
    book.save(path)
    book.close()
    assert detect_basis(path, "Y&M Chair") == "retail"
    result = merge_builder_files([path], builder_name="Y&M Chair", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    blob = _blob(result.rows)
    assert "$42" in blob
    assert "$112" not in blob


def test_woodland_sections_skip_the_unfinished_block(tmp_path):
    def _bed(path: Path, finished: float, unfinished: float | None) -> None:
        book = Workbook()
        mark = book.active
        mark.title = "MarkUp"
        mark["A1"] = 1
        sheet = book.create_sheet("Open Belleview")
        sheet["A1"] = "Unfinished"
        sheet["B1"] = "Oak"
        sheet["A2"] = "King"
        if unfinished is not None:
            sheet["B2"] = unfinished
        sheet["A3"] = "Finished"
        sheet["B3"] = "Oak"
        sheet["A4"] = "King"
        sheet["B4"] = finished
        book.save(path)
        book.close()

    main = tmp_path / "woodland-woodworking__2026_Main_Pricelist_0426.xlsx"
    bookcase = tmp_path / "woodland-woodworking__2026_Bookcase_Pricelist_0426.xlsx"
    vernella = tmp_path / "woodland-woodworking__2026_Vernella_Pricelist_0426.xlsx"
    _bed(main, 14.83, 63.07)
    _bed(bookcase, 18.63, None)
    book = Workbook()
    mark = book.active
    mark.title = "MarkUp"
    mark["A1"] = 1
    sheet = book.create_sheet("Panel")
    sheet["A1"] = "Finished"
    sheet["B1"] = "Oak"
    sheet["A2"] = "King"
    sheet["B2"] = 27.91
    sheet["A3"] = "For Unfinished Beds: King deduct $33.17"
    sheet["A4"] = (
        "Convert to Platform Bed - Add: King $52.49 | Deduct $6.41 for Unfinished Platform Bed"
    )
    book.save(vernella)
    book.close()
    result = merge_builder_files(
        [bookcase, vernella, main],
        builder_name="Woodland Woodworking",
        multiplier=2.7,
    )
    sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    assert sections == ["Main", "Bookcase", "Vernella"]
    blob = _blob(result.rows)
    assert "$41" in blob
    assert "$51" in blob
    assert "$76" in blob
    assert "$171" not in blob
    assert "$142" in blob
    assert "unfinished" not in blob.casefold()
    assert "$18" not in blob


def test_woodland_drawer_specie_note_uses_retail_dollars(tmp_path):
    path = tmp_path / "woodland-woodworking__2026_Main_Pricelist_0426.xlsx"
    book = Workbook()
    mark = book.active
    mark.title = "MarkUp"
    mark["A1"] = 1
    sheet = book.create_sheet("Bloomdale Dresser")
    sheet["A1"] = "Finished"
    sheet["B1"] = "Oak"
    sheet["A2"] = "Dresser"
    sheet["B2"] = 100
    sheet["A3"] = "Add 5.00 per drawer for other specie."
    sheet["A4"] = "$15. per drawer surcharge"
    book.save(path)
    book.close()
    result = merge_builder_files(
        [path], builder_name="Woodland Woodworking", multiplier=2.7
    )
    blob = _blob(result.rows)
    assert "Add $14 per drawer for other specie" in blob
    assert "Add $5 per drawer" not in blob
    assert "5.00" not in blob
    assert "$41 per drawer surcharge" in blob
    assert "$41." not in blob


def test_ym_option_rows_keep_adjacent_prices(tmp_path):
    """Chair Options, Table Options, OptionsTable, and LegOptions row shapes.

    A price in the next cell is part of the option. A percent stays a percent.
    A note about hauling the chair to a finisher is not published.
    """
    path = tmp_path / "ym-chair__sample.xlsx"
    book = Workbook()
    mark = book.active
    mark.title = "MarkUp"
    mark["A1"] = 1

    chairs = book.create_sheet("Chair Options")
    chairs["A1"] = "Chair Options:"
    chairs["A2"] = "Fabric seats add $20"
    chairs["A3"] = "We will send to your local finisher for $2.00 per chair"
    chairs["A4"] = "All Chairs will be sent to Ely Finishing unless otherwise specified."

    tables = book.create_sheet("Table Options")
    tables["A1"] = "For a Stain Sample"
    tables["E1"] = 20
    tables["E1"].number_format = '"$"#,##0'
    tables["E2"] = 35
    tables["F2"] = "for other finishes"
    tables["E2"].number_format = '"$"#,##0_);[Red]\\("$"#,##0\\)'
    tables["A3"] = '1 3/4" Top'
    tables["D3"] = "Add:"
    tables["E3"] = 0.3
    tables["E3"].number_format = "0%"

    older = book.create_sheet("OptionsTable")
    older["A1"] = "For a Stain Sample"
    older["E1"] = 20
    older["E1"].number_format = '"$"#,##0'
    older["A2"] = "1-1/2\" top"
    older["D2"] = "Add:"
    older["E2"] = 0.3
    older["E2"].number_format = "0%"

    legs = book.create_sheet("LegOptions")
    legs["B1"] = "Add:"
    legs["C1"] = 35
    legs["C1"].number_format = '"$"#,##0'
    legs["D1"] = "for other finishes"
    legs["A2"] = "Walnut wood"
    legs["B2"] = "Add:"
    legs["C2"] = 0.75
    legs["C2"].number_format = "0%"
    legs["D2"] = "over Oak price"

    book.save(path)
    book.close()
    result = merge_builder_files([path], builder_name="Y&M Chair", multiplier=2.7)
    blob = _blob(result.rows)
    assert "Fabric seats add $54" in blob
    assert "For a Stain Sample $54" in blob
    assert "$95 for other finishes" in blob
    assert '1 3/4" Top Add: 30%' in blob
    assert "1-1/2\" top Add: 30%" in blob
    assert "Walnut wood Add: 75% over Oak price" in blob
    assert "local finisher" not in blob.casefold()
    assert "ely finishing" not in blob.casefold()
    # Wholesale 20 and 35 are not printed as themselves.
    assert "$20" not in blob
    assert "$35" not in blob


def test_dispatch_options_and_catalog_entries():
    assert is_day_pack_builder("Y&M Chair")
    assert is_day_pack_builder("@Woodland Woodworking")
    assert not uses_compact_first_page("Windy Acres")
    assert pdf_build_options("Wildwood Rustic Creations") == {"empty_table_cells_as_dash": False}
    assert pdf_build_options("Someone Else") == {}
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256

    builders = {entry["name"]: entry for entry in load_builders(REPO_ROOT / "data" / "builders.json")}
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name, when in PRICE_LIST_DATES.items():
        assert builders[name]["updated"] == "2026-12-13"
        assert builders[name]["price_list_date"] == when
        assert builders[name]["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / builders[name]["pdf"]).is_file()


def test_fixture_costs_are_absent_from_the_pack():
    root = _pack_or_skip()
    import openpyxl
    import xlrd

    seen: set[Decimal] = set()

    def _take(value: object) -> None:
        if isinstance(value, bool) or value is None:
            return
        if isinstance(value, (int, float, Decimal)):
            seen.add(Decimal(str(value)))
            return
        if isinstance(value, str):
            for token in re.findall(r"\d+\.\d+", value):
                seen.add(Decimal(token))

    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        if path.suffix.lower() == ".xls":
            book = xlrd.open_workbook(str(path))
            for index in range(book.nsheets):
                sheet = book.sheet_by_index(index)
                for row in range(sheet.nrows):
                    for col in range(sheet.ncols):
                        _take(sheet.cell_value(row, col))
            continue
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
    for name, filenames in PACK_FILES.items():
        for filename in filenames:
            result = merge_builder_files([root / filename], builder_name=name, multiplier=2.7)
            assert len(_items(result.rows)) == ITEM_COUNTS[filename]

    woodland = merge_builder_files(
        [root / name for name in PACK_FILES["Woodland Woodworking"]],
        builder_name="Woodland Woodworking",
        multiplier=2.7,
    )
    woodland_blob = _blob(woodland.rows)
    assert "Add $14 per drawer for other specie" in woodland_blob
    assert "Add $5 per drawer" not in woodland_blob
    assert "$41 per drawer surcharge" in woodland_blob
    assert "$41." not in woodland_blob
    chairs = merge_builder_files(
        [root / PACK_FILES["Y&M Chair"][0]],
        builder_name="Y&M Chair",
        multiplier=2.7,
    )
    chair_blob = _blob(chairs.rows)
    assert "For a Stain Sample $54" in chair_blob
    assert "$95 for other finishes" in chair_blob
    assert "local finisher" not in chair_blob.casefold()
    assert "ely finishing" not in chair_blob.casefold()


def test_day_pdfs_are_whole_dollars_and_inside_the_margin():
    import pdfplumber

    from scripts.pdf_overlap_check import assert_pdfs_no_overlap
    from scripts.pdf_quality_check import find_text_past_right_margin

    cents = re.compile(r"\$\d[\d,]*\.\d")
    paths = []
    for name in PRICE_LIST_DATES:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        assert path.is_file()
        paths.append(path)
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert cents.search(text) is None
        low = text.casefold()
        assert "wholesale" not in low
        assert "dealer" not in low
        assert "unfinished" not in low
        assert "approx" not in low
        assert find_text_past_right_margin(path) == []
    assert_pdfs_no_overlap(paths)

    def _text(name: str) -> str:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    wildwood = _text("Wildwood Rustic Creations")
    assert "Bookshelf" in wildwood and "$2,606" in wildwood
    assert "Shot Coasters" in wildwood and "$92" in wildwood
    windy = _text("Windy Acres")
    assert "1702" in windy and "16.25" in windy and "27.75" in windy and "$1,159" in windy
    grains = _text("Wood Grains and Resin")
    assert "12 x 12" in grains and "$378" in grains and "$2,171" in grains
    woodland = _text("Woodland Woodworking")
    assert "Main" in woodland and "Bookcase" in woodland and "Vernella" in woodland
    assert "$2,333" in woodland and "$513" in woodland
    assert "Add $14 per drawer for other specie" in woodland
    assert "Add $5 per drawer" not in woodland
    assert "$41 per drawer surcharge" in woodland
    assert "$41." not in woodland
    chairs = _text("Y&M Chair")
    assert "AL710" in chairs and "$651" in chairs
    assert "60%" in chairs
    assert "For a Stain Sample $54" in chairs
    assert "$95 for other finishes" in chairs
    assert "local finisher" not in chairs.casefold()
    assert "ely finishing" not in chairs.casefold()
