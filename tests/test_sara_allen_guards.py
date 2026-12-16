"""Guards for the Sara Allen Furniture retail book.

Synthetic grids only, except the test that reads the vendor workbook when
that file is on disk. Amounts in the fixture are made up. They must not
equal a numeric cell in the vendor workbook, including hidden sheets.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import find_text_past_right_margin
from scripts.sara_allen_book import (
    BUILDER,
    PRICE_LIST_DATE,
    format_wood_header,
    is_sara_allen_workbook,
    normalize_dimension,
    pdf_build_options,
    process_sara_allen_workbook,
    retail_ceil,
    sara_allen_forbidden,
    write_sara_allen_retail_pdf,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Sara_Allen_Furniture.pdf"
_WORKBOOK = Path("/cursor/stores/bot/sara-allen-20261214.xlsx")

# Made-up fixture amounts. None of these are vendor cells.
_OAK = Decimal("3.31")
_CHERRY = Decimal("4.41")
_MAPLE = Decimal("5.51")
_QSWO = Decimal("6.61")
_RUSTIC = Decimal("7.71")
_SAP = Decimal("8.81")
_ELM = Decimal("9.91")
_WALNUT = Decimal("11.01")
_ANY = Decimal("10.07")
_VELVET_LARGE = Decimal("6.06")
_VELVET_SMALL = Decimal("8.08")
_MIRROR_TRI = Decimal("2.02")
_MIRROR_ONE = Decimal("4.04")
_GLAZE = Decimal("12.12")
_SOLID = Decimal("7.07")
_GANG = Decimal("9.09")
_RING = Decimal("3.03")
_DRAWER = Decimal("5.05")
_DIVIDER = Decimal("4.44")

_FORBIDDEN_PDF = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|discontinued|"
    r"approx|call\s+for|contact",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")


def _money(amount: Decimal) -> str:
    return f"${retail_ceil(amount):,}"


def _neg(amount: Decimal) -> str:
    return f"-${abs(retail_ceil(-amount)):,}"


def _flat(rows) -> str:
    return "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE]


def _write_fixture(path: Path) -> None:
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = "Markup"
    markup["B1"] = 1
    markup["A5"] = "MARKUPTOKEN wholesale dealer net 30 call for cost"

    cover = wb.create_sheet("Cover")
    cover.sheet_state = "hidden"
    cover["C25"] = "COVERTOKEN 123 Sample Road"
    cover["C29"] = "Phone:555.010.0199"
    cover["B31"] = "Email: nobody@example.test"

    master = wb.create_sheet("Master")
    master.sheet_state = "hidden"
    master.append(
        [
            "ZZ-1",
            "ZZ-1",
            '9"',
            "Sample Pine Cabinet",
            float(_ANY),
            0,
            0,
            0,
            0,
            0,
            0,
            0,
        ]
    )
    master.append(
        [
            "ZZ-2",
            "ZZ-2",
            '8"',
            "Sample Hutch",
            float(_OAK),
            float(_CHERRY),
            float(_MAPLE),
            float(_QSWO),
            float(_RUSTIC),
            float(_SAP),
            float(_ELM),
            float(_WALNUT),
        ]
    )

    price = wb.create_sheet("Pricelist")
    price["D1"] = "Products"
    price["H1"] = "Prices effective July 4, 1999"
    headers = [
        "ITEM #",
        "Dimensions",
        "Description",
        "Oak",
        "Hickory Cherry",
        "Br. Maple Wormy Maple",
        "Rustic QSWO    Rustic Hickory",
        "Rustic Cherry Rustic Walnut",
        "Sap Cherry",
        "QSWO Elm",
        "Walnut",
    ]
    for col, name in enumerate(headers, start=1):
        price.cell(2, col, name)
        price.cell(5, col, name)

    price["A3"] = "ZZ-2"
    price["B3"] = "8''"
    price["C3"] = "Sample Hutch"
    for col, amount in enumerate(
        (_OAK, _CHERRY, _MAPLE, _QSWO, _RUSTIC, _SAP, _ELM, _WALNUT),
        start=4,
    ):
        price.cell(3, col, float(amount))

    price["A4"] = "Products Continued"
    price["A6"] = "ZZ-1"
    price["B6"] = "9\u201d"
    price["C6"] = "Sample Pine"
    price["D6"] = float(_ANY)
    price.merge_cells("D6:K6")

    price.row_dimensions[7].hidden = True
    price["A7"] = "ZZ-9"
    price["C7"] = "HIDDENTOKEN should stay off the sheet"
    price["D7"] = 99.99

    price["A8"] = "Options"
    price["A9"] = "To Customize Velvet from Black to:  Blue \u2013 Red \u2013 Brown"
    price["D9"] = (
        "No Mirror on Dressing Table; -$2.02 for Trifold Mirror and -$4.04 for Single Mirror"
    )
    price["A10"] = "   All Armories and Mirrored Armories add:   $6.06"
    price["A11"] = "   Small Cabinets add:   $8.08"
    price["A12"] = "Finish Options:"
    price["C12"] = "Paint & Glaze; $12.12/Solid Paint Add; $7.07"
    price["L12"] = "COLUMNLTOKEN Stain/Glaze 15%"
    price.column_dimensions["L"].hidden = True
    price.column_dimensions["M"].hidden = True
    price["M12"] = "ITEM #"
    price["A13"] = "Hidden Drawers:"
    price["A14"] = "Available in Models:"
    price["A15"] = "10, 11, 12"
    price["I15"] = "Gang Lock;"
    price["J15"] = float(_GANG)
    price["C16"] = "Armoires add:   $5.05"
    price["I16"] = "For Extra Ring Bar add:"
    price["J16"] = float(_RING)
    price["C17"] = "Dressing Tables add:   $5.05"
    price["I17"] = "For Extra Wood Divider add:"
    price["J17"] = float(_DIVIDER)
    price["A18"] = "Sample percent add 12%"
    price["A19"] = "Discontinued call for dealer cost"
    wb.save(path)
    wb.close()


def test_retail_ceil_uses_decimal_round_away_from_zero():
    assert retail_ceil(Decimal("10.01")) == 28
    assert Decimal("10.01") * Decimal("2.7") == Decimal("27.027")
    assert retail_ceil(Decimal("100"), "2.7") == 270
    assert retail_ceil(Decimal("-1.10")) == -3
    assert retail_ceil(Decimal("0.01")) == 1


def test_wood_headers_and_dimensions_do_not_run_together():
    assert format_wood_header("Br. Maple Wormy Maple") == "Br. Maple\nWormy Maple"
    assert format_wood_header("Rustic QSWO    Rustic Hickory") == "Rustic QSWO\nRustic Hickory"
    assert format_wood_header("QSWO Elm") == "QSWO\nElm"
    assert format_wood_header("Hickory Cherry") == "Hickory Cherry"
    assert format_wood_header("Alpha Pine    Beta Cedar") == "Alpha Pine\nBeta Cedar"
    assert format_wood_header("Red Oak / White Oak") == "Red Oak\nWhite Oak"
    assert normalize_dimension("8''") == '8"'
    assert normalize_dimension("9\u201d") == '9"'
    assert normalize_dimension('17 1/2"') == '17 1/2"'
    assert "\u2013" not in format_wood_header("Blue \u2013 Red")
    assert "\u2014" not in normalize_dimension("4\u20145")


def test_dispatch_options_keep_narrow_sections_with_their_rows():
    assert is_sara_allen_workbook.__name__
    opts = pdf_build_options(BUILDER)
    assert opts["fresh_narrow_page"] is False
    assert opts["empty_table_cells_as_dash"] is False
    assert "\u2014" not in opts["document_title"]
    assert "\u2013" not in opts["document_title"]
    assert PRICE_LIST_DATE == "2027-01-01"


def test_synthetic_book_marks_up_once_and_drops_hidden_text(tmp_path: Path):
    path = tmp_path / "lookalike.xlsx"
    _write_fixture(path)
    assert is_sara_allen_workbook(path)
    plain = tmp_path / "other.xlsx"
    other = Workbook()
    other.active.title = "Sheet1"
    other.active.append(["Item", 3.31])
    other.save(plain)
    other.close()
    assert not is_sara_allen_workbook(plain)

    rows, stats = process_sara_allen_workbook(path, multiplier=2.7)
    assert stats["items"] == 2
    assert stats["blocks"] == 2
    assert sara_allen_forbidden(rows) == []
    text = _flat(rows)
    assert "MARKUPTOKEN" not in text
    assert "COVERTOKEN" not in text
    assert "HIDDENTOKEN" not in text
    assert "COLUMNLTOKEN" not in text
    assert "ZZ-9" not in text
    assert "15%" not in text
    assert "12%" in text
    assert "Armories" not in text
    assert "Armoires" in text
    assert "Blue, Red or Brown" in text
    assert "\u2013" not in text and "\u2014" not in text
    assert "wholesale" not in text.casefold()
    assert "dealer" not in text.casefold()
    assert "555.010.0199" not in text
    assert "nobody@example.test" not in text

    headers = [row.cells for row in _wide(rows) if row.cells and row.cells[0] == "Item #"]
    assert len(headers) == 2
    assert "Br. Maple\nWormy Maple" in headers[0]
    assert "Hickory Cherry" in headers[0]
    assert "QSWO\nElm" in headers[0]

    items = {row.cells[0]: row.cells for row in _wide(rows) if row.cells and row.cells[0] in {"ZZ-1", "ZZ-2"}}
    assert items["ZZ-2"][1] == '8"'
    assert items["ZZ-2"][3:] == [
        _money(_OAK),
        _money(_CHERRY),
        _money(_MAPLE),
        _money(_QSWO),
        _money(_RUSTIC),
        _money(_SAP),
        _money(_ELM),
        _money(_WALNUT),
    ]
    assert items["ZZ-1"][1] == '9"'
    assert items["ZZ-1"][2] == "Sample Pine Cabinet (Any wood)"
    assert items["ZZ-1"][3] == _money(_ANY)
    assert items["ZZ-1"][4:] == [""] * 7
    assert items["ZZ-1"].count(_money(_ANY)) == 1

    assert _money(_VELVET_LARGE) in text
    assert _money(_VELVET_SMALL) in text
    assert _neg(_MIRROR_TRI) in text
    assert _neg(_MIRROR_ONE) in text
    assert _money(_GLAZE) in text
    assert _money(_SOLID) in text
    assert _money(_GANG) in text
    assert _money(_RING) in text
    assert _money(_DRAWER) in text
    assert text.count(_money(_DRAWER)) == 2
    assert _money(_DIVIDER) in text
    # 6.06 x 2.7 = 16.362 -> 17. A second pass would be 46.
    assert "$46" not in text
    assert "Hidden Drawers (available in models 10, 11, 12)" in text
    assert "Products Continued" in text
    assert "Prices effective July 4, 1999" in text

    pdf = tmp_path / "sara.pdf"
    write_sara_allen_retail_pdf(rows, pdf, updated="2026-12-15")
    assert_pdfs_no_overlap([pdf])
    assert find_text_past_right_margin(pdf) == []
    import pdfplumber

    with pdfplumber.open(pdf) as doc:
        body = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert _CENTS.search(body) is None
    assert "\u2014" not in body and "\u2013" not in body
    assert _FORBIDDEN_PDF.search(body) is None
    assert _money(_OAK) in body
    assert "Any wood" in body
    assert "12%" in body
    assert "15%" not in body


_RETAIL_OPTION_ROWS = (
    ("Velvet color change (from Black to Blue, Red or Brown)", ""),
    ("All Armoires and Mirrored Armoires", "$68"),
    ("Small Cabinets", "$41"),
    ("Finish Options", ""),
    ("Paint & Glaze", "$297"),
    ("Solid Paint", "$149"),
    (
        "Hidden Drawers (available in models 110, 111, 121, 122, 123, 220, "
        "510, 511, 610, 611, 621, 631)",
        "",
    ),
    ("Armoires", "$338"),
    ("Dressing Tables", "$338"),
    ("Locks", ""),
    ("Gang Lock", "$608"),
    ("Lock Per Drawer", "$81"),
    ("Extras", ""),
    ("Extra Ring Bar", "$68"),
    ("Extra Wood Divider", "$41"),
    ("Dressing Table Mirror", ""),
    ("No Trifold Mirror, credit", "-$176"),
    ("No Single Mirror, credit", "-$122"),
)
_PRICE_TOKEN = re.compile(r"-?\$[\d,]+")


def _option_pairs(rows):
    pairs = []
    in_options = False
    for row in rows:
        if row.kind == RowKind.SECTION and row.cells == ["Options"]:
            in_options = True
            continue
        if not in_options or row.kind != RowKind.WIDE:
            continue
        assert len(row.cells) == 2, row.cells
        pairs.append((str(row.cells[0]), str(row.cells[1])))
    return pairs


def _assert_price_on_label_row(pairs):
    assert pairs
    for label, price in pairs:
        assert label
        assert "\u2013" not in label + price and "\u2014" not in label + price
        assert _PRICE_TOKEN.search(label) is None
        if _PRICE_TOKEN.fullmatch(price):
            assert price
            assert price not in label


def _pdf_option_rows(path: Path):
    import pdfplumber

    found = []
    with pdfplumber.open(path) as doc:
        for page in doc.pages:
            for table in page.find_tables() or []:
                data = table.extract() or []
                if not data:
                    continue
                first = re.sub(r"\s+", " ", (data[0][0] or "")).strip()
                if first != "Options":
                    continue
                for raw in data[1:]:
                    cells = [re.sub(r"\s+", " ", (cell or "")).strip() for cell in raw]
                    label = cells[0] if cells else ""
                    price = cells[1] if len(cells) > 1 else ""
                    found.append((label, price))
    return found


def test_option_groups_keep_each_price_on_its_label(tmp_path: Path):
    path = tmp_path / "lookalike.xlsx"
    _write_fixture(path)
    rows, _stats = process_sara_allen_workbook(path, multiplier=2.7)
    fixture_rows = [
        ("Velvet color change (from Black to Blue, Red or Brown)", ""),
        ("All Armoires and Mirrored Armoires", _money(_VELVET_LARGE)),
        ("Small Cabinets", _money(_VELVET_SMALL)),
        ("Finish Options", ""),
        ("Paint & Glaze", _money(_GLAZE)),
        ("Solid Paint", _money(_SOLID)),
        ("Hidden Drawers (available in models 10, 11, 12)", ""),
        ("Armoires", _money(_DRAWER)),
        ("Dressing Tables", _money(_DRAWER)),
        ("Locks", ""),
        ("Gang Lock", _money(_GANG)),
        ("Extras", ""),
        ("Extra Ring Bar", _money(_RING)),
        ("Extra Wood Divider", _money(_DIVIDER)),
        ("Dressing Table Mirror", ""),
        ("No Trifold Mirror, credit", _neg(_MIRROR_TRI)),
        ("No Single Mirror, credit", _neg(_MIRROR_ONE)),
        ("Sample percent add", "12%"),
    ]
    pairs = _option_pairs(rows)
    assert pairs == fixture_rows
    _assert_price_on_label_row(pairs)
    headings = [label for label, price in pairs if not price]
    assert headings == [label for label, _price in fixture_rows if not _price]

    if _WORKBOOK.is_file():
        vendor_rows, _vendor_stats = process_sara_allen_workbook(_WORKBOOK, multiplier=2.7)
        vendor_pairs = _option_pairs(vendor_rows)
        assert vendor_pairs == list(_RETAIL_OPTION_ROWS)
        _assert_price_on_label_row(vendor_pairs)

    pdf_pairs = _pdf_option_rows(PDF)
    assert pdf_pairs == list(_RETAIL_OPTION_ROWS)
    _assert_price_on_label_row(pdf_pairs)


def test_catalog_entry_multiplier_and_sort_order():
    builders = load_builders(REPO / "data" / "builders.json")
    assert len(builders) == 170
    names = [row["name"] for row in builders]
    index = names.index(BUILDER)
    assert names[index - 1] == "Sandtree Heirloom Furniture"
    assert names[index + 1] == "Schrock's Furniture"
    entry = builders[index]
    assert entry["pdf"] == "sheets/Sara_Allen_Furniture.pdf"
    assert entry["price_list_date"] == "2027-01-01"
    assert entry["updated"] == "2026-12-15"
    assert "note" not in entry
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == 2.7
    assert set(multipliers) == set(names)
    assert PDF.is_file()
    assert slugify(BUILDER) == "Sara_Allen_Furniture"


def test_committed_pdf_spot_prices_wording_and_margins():
    import pdfplumber

    assert PDF.is_file()
    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    with pdfplumber.open(PDF) as doc:
        pages = [(page.extract_text() or "") for page in doc.pages]
    assert len(pages) == 3
    body = "\n".join(pages)
    flat = re.sub(r"\s+", " ", body)
    assert _CENTS.search(body) is None
    assert "\u2014" not in body and "\u2013" not in body
    assert _FORBIDDEN_PDF.search(body) is None
    for token in (
        "$4,876",
        "$6,205",
        "$7,384",
        "$324",
        "$883",
        "$517",
        "$440",
        "$7,092",
        "$68",
        "$41",
        "$297",
        "$149",
        "$338",
        "$608",
        "$81",
        "-$176",
        "-$122",
    ):
        assert token in body, token
    assert "Rustic Walnut/Wormy Maple Jewelry" in flat
    assert "Cabinet (Any wood)" in flat
    assert "Cherry/Curly Maple Jewelry Cabinet" in flat
    assert flat.count("(Any wood)") == 2
    assert body.count("$883") == 1
    assert body.count("$517") == 1
    assert "Armories" not in body
    assert "Armoires" in body
    assert "Blue, Red or Brown" in body
    assert "Stain/Glaze" not in body
    assert "15%" not in body
    assert "20207" not in body
    assert "330.473" not in body
    assert "saraallenfurniture" not in body.casefold()
    assert "Products Continued" in body
    assert "Prices effective January 1, 2027" in body
    for page in pages:
        assert len(page.strip()) > 80
        if "Products" in page or "Options" in page:
            assert "$" in page

    options_pages = [i for i, page in enumerate(pages, start=1) if "Options" in page and "Gang Lock" in page]
    assert options_pages


def test_fixture_amounts_are_absent_from_the_vendor_workbook():
    if not _WORKBOOK.is_file():
        pytest.skip("vendor workbook is not on this machine")
    import openpyxl

    seen: set[Decimal] = set()

    def take(value: object) -> None:
        if isinstance(value, bool) or value is None:
            return
        if isinstance(value, (int, float, Decimal)):
            seen.add(Decimal(str(value)))
            return
        if isinstance(value, str):
            for token in re.findall(r"-?\d+(?:\.\d+)?", value):
                seen.add(Decimal(token))

    for data_only in (False, True):
        book = openpyxl.load_workbook(_WORKBOOK, data_only=data_only, read_only=True)
        try:
            for name in book.sheetnames:
                for row in book[name].iter_rows(values_only=True):
                    for value in row:
                        take(value)
        finally:
            book.close()

    fixture = {
        _OAK,
        _CHERRY,
        _MAPLE,
        _QSWO,
        _RUSTIC,
        _SAP,
        _ELM,
        _WALNUT,
        _ANY,
        _VELVET_LARGE,
        _VELVET_SMALL,
        _MIRROR_TRI,
        _MIRROR_ONE,
        _GLAZE,
        _SOLID,
        _GANG,
        _RING,
        _DRAWER,
        _DIVIDER,
        Decimal("99.99"),
        Decimal("10.01"),
        Decimal("1.10"),
    }
    assert fixture.isdisjoint(seen)


def test_vendor_workbook_spot_checks_when_present():
    if not _WORKBOOK.is_file():
        pytest.skip("vendor workbook is not on this machine")
    rows, stats = process_sara_allen_workbook(_WORKBOOK, multiplier=2.7)
    assert stats["items"] == 60
    assert stats["blocks"] == 3
    assert sara_allen_forbidden(rows) == []
    text = _flat(rows)
    items = {
        row.cells[0]: row.cells
        for row in _wide(rows)
        if row.cells and row.cells[0] in {"100", "410", "421-1", "430", "811", "505"}
    }
    assert items["100"][3] == "$4,876"
    assert items["100"][4] == "$6,205"
    assert items["100"][10] == "$7,384"
    assert items["410"][3] == "$324"
    assert items["421-1"][2] == "Rustic Walnut/Wormy Maple Jewelry Cabinet (Any wood)"
    assert items["421-1"][3] == "$883"
    assert items["421-1"][4:] == [""] * 7
    assert items["430"][3] == "$517"
    assert items["430"][4:] == [""] * 7
    assert "(Any wood)" in items["430"][2]
    assert items["811"][3] == "$440"
    assert items["505"][10] == "$7,092"
    assert "Armories" not in text
    assert "-$176" in text and "-$122" in text
    assert "Stain/Glaze" not in text
    assert "330.473" not in text
    assert "saraallenfurniture.com" not in text.casefold()
    headers = next(row.cells for row in _wide(rows) if row.cells and row.cells[0] == "Item #")
    assert headers[5] == "Br. Maple\nWormy Maple"
    assert headers[6] == "Rustic QSWO\nRustic Hickory"
    assert headers[7] == "Rustic Cherry\nRustic Walnut"
    assert headers[9] == "QSWO\nElm"
    assert "\u2013" not in text and "\u2014" not in text
