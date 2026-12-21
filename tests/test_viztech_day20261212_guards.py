"""Guards for Viztech day20261212 extraction.

Sample costs are made-up look-alikes. They are not cells from the Unique
Creations, Veraluxe, Walnut Lane Poly, or Wengerd Wood Products workbooks
(hidden sheets included). Retail expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
import zipfile
from decimal import Decimal
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261212 import (
    _parse_unique_rows,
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
PACK_ROOT = Path("/tmp/day20261212")

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned onto main's Hogback and day20261211 dispatch hooks.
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
)

PACK_FILES = {
    "Unique Creations": ["unique-creations__UC_2026_Pricelist_0326.xls"],
    "Veraluxe": [
        "veraluxe__VF_2026_Bedroom_Pricelist_051126.xlsx",
        "veraluxe__VF_2026_Dining_Pricelist_040126.xlsx",
    ],
    "Walnut Lane Poly": ["walnut-lane-poly__WLP_2027_Pricelist_1126.xlsx"],
    "Wengerd Wood Products": [
        "wengerd-wood-products__WWP_2026_Pricelist_0426.xlsx",
        "wengerd-wood-products__WWP_2026_QuickShip_Pricing_0426.xlsx",
    ],
}
ITEM_COUNTS = {
    "unique-creations__UC_2026_Pricelist_0326.xls": 29,
    "veraluxe__VF_2026_Bedroom_Pricelist_051126.xlsx": 414,
    "veraluxe__VF_2026_Dining_Pricelist_040126.xlsx": 130,
    "walnut-lane-poly__WLP_2027_Pricelist_1126.xlsx": 176,
    "wengerd-wood-products__WWP_2026_Pricelist_0426.xlsx": 3550,
    "wengerd-wood-products__WWP_2026_QuickShip_Pricing_0426.xlsx": 29,
}
PRICE_LIST_DATES = {
    "Unique Creations": "2026-03-01",
    "Veraluxe": "2026-05-11",
    "Walnut Lane Poly": "2026-11-01",
    "Wengerd Wood Products": "2026-04-01",
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pack_or_skip() -> Path:
    if not (PACK_ROOT / "manifest.tsv").is_file():
        pytest.skip("day pack workbooks are not on this machine")
    return PACK_ROOT


def _items(rows):
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells[:1] != ["Item"]]


def _blob(rows) -> str:
    return "\n".join(" | ".join(str(cell) for cell in row.cells) for row in rows)


def _plant_cached_number(path: Path, coord: str, value: str) -> None:
    """Write a vendor cached formula result without recomputing the factor."""
    buf = BytesIO()
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and f'r="{coord}"'.encode() in data:
                pattern = re.compile(rf'(<c r="{coord}"[^>]*>)(.*?)(</c>)'.encode())

                def _insert(match: re.Match[bytes]) -> bytes:
                    body = match.group(2)
                    planted = f"<v>{value}</v>".encode()
                    if re.search(rb"<v\s*/>", body):
                        body = re.sub(rb"<v\s*/>", planted, body, count=1)
                    elif re.search(rb"<v>\s*</v>", body):
                        body = re.sub(rb"<v>\s*</v>", planted, body, count=1)
                    elif b"<v>" not in body:
                        body = body + planted
                    return match.group(1) + body + match.group(3)

                data = pattern.sub(_insert, data, count=1)
            zout.writestr(item, data)
    path.write_bytes(buf.getvalue())


def test_retail_ceil_uses_decimal_and_rounds_up():
    # 41.27 x 2.7 = 111.429 -> 112. Not a vendor cell.
    assert retail_from_amount(Decimal("41.27"), 2.7) == 112
    # 18.63 x 2.7 = 50.301 -> 51. A float product would be eligible to truncate.
    assert retail_from_amount("18.63", 2.7) == 51
    assert retail_from_amount(Decimal("104.29"), 1) == 105


def test_customer_text_drops_dealer_contact_and_keeps_percents():
    assert customer_text("6% less for unfinished", 2.7) == ""
    assert customer_text("Accounts past due 30 days are subject to a finance charge", 2.7) == ""
    assert customer_text("2027 wholesale price sheet", 2.7) == ""
    assert customer_text("Call Marcus Miller at (555) 010-0199", 2.7) == ""
    kept = customer_text("Walnut is 15% more then Cherry", 2.7)
    assert "15%" in kept
    assert "walnut" in kept.casefold()
    assert "unfinished" not in kept.casefold()
    assert customer_text("Fabric Seat & Back , add", 2.7) == "Fabric Seat & Back"
    assert customer_text("Yardage: 1.75 yds per chair", 2.7) == "Yardage: 1.75 yds per chair"
    assert customer_text("Enter Mark Up Percentage", 2.7) == ""
    assert customer_text("Enter $ Amount to add to Mark Up", 2.7) == ""
    assert customer_text("Columns H,I,J are the base to calculate columns C,D,E", 3.0) == ""
    assert customer_text("Base Price to Dealers", 3.0) == ""
    assert customer_text("Please contact us for pricing on all custom products", 2.7) == ""
    assert customer_text("Please", 2.7) == ""
    assert (
        customer_text("Birch Wood Now Available. Ask for availability, Use Brown Maple Prices", 2.7)
        == "Birch Wood Now Available, Use Brown Maple Prices"
    )
    assert (
        customer_text("Welcome to The _________ (choose last name), add $20", 2.7)
        == "Welcome to The _________ (choose last name), add $54"
    )


def test_unique_rows_use_the_price_column_not_markup():
    rows = [
        ["ID", "Name", "Dims", "Markup", "Price"],
        ["UC-1", "Barrel table", "52 round", 1, 41.27],
        ["UC-2", "Stave table", "36 round", 1, None],
    ]
    parsed = _parse_unique_rows(rows, 2.7)
    items = _items(parsed)
    assert len(items) == 1
    assert items[0].cells[0] == "UC-1"
    assert items[0].cells[2] == "$112"
    assert items[0].cells[1].startswith("Barrel table")


def test_catalog_keeps_cached_formulas_and_drops_base_and_hidden(tmp_path):
    path = tmp_path / "walnut-lane-poly__WLP_2027_Pricelist_1126.xlsx"
    book = Workbook()
    visible = book.active
    visible.title = "Sheet1"
    visible["A1"] = "2027 WHOLESALE PRICE SHEET"
    visible["C2"] = "Oak"
    visible["D2"] = "Cherry"
    visible["H2"] = "Oak base"
    visible["I2"] = "Cherry base"
    visible["A3"] = "PR9"
    visible["B3"] = "Porch rocker"
    visible["C3"] = "=H3"
    visible["D3"] = "=I3"
    visible["H3"] = 63.07
    visible["I3"] = 14.83
    visible["A4"] = "PR8"
    visible["B4"] = "Missing cache"
    visible["C4"] = "=H4"
    visible["D4"] = "=I4"
    visible["H4"] = 88.13
    visible["I4"] = 7.31
    visible.column_dimensions["E"].hidden = True
    visible["E2"] = "Hidden wood"
    visible["E3"] = 104.29
    secret = book.create_sheet("Master")
    secret.sheet_state = "hidden"
    secret["A1"] = "SKIP-9"
    secret["C1"] = 104.29
    book.save(path)
    book.close()
    _plant_cached_number(path, "C3", "27.91")
    _plant_cached_number(path, "D3", "18.63")
    _plant_cached_number(path, "C4", "7.31")

    # Caller still passes 2.7. Walnut Lane Poly retail is ceil(x * Decimal("3.0")).
    result = merge_builder_files([path], builder_name="Walnut Lane Poly", multiplier=2.7)
    assert result.warnings == []
    assert detect_basis(path, "Walnut Lane Poly") == "wholesale"
    items = _items(result.rows)
    assert len(items) == 2
    priced = next(row for row in items if row.cells[0] == "PR9")
    # 27.91 x 3.0 = 83.73 -> 84. 18.63 x 3.0 = 55.89 -> 56. Not the 63.07 base.
    assert priced.cells[2:] == ["$84", "$56"]
    missing = next(row for row in items if row.cells[0] == "PR8")
    # Cached 7.31 x 3.0 = 21.93 -> 22. The uncached formula stays blank.
    assert missing.cells[2:] == ["$22", ""]
    blob = _blob(result.rows)
    assert "SKIP-9" not in blob
    assert "Hidden wood" not in blob
    assert "Oak base" not in blob
    assert viztech_forbidden(result.rows) == []
    assert "wholesale" not in blob.casefold()


def test_finished_flag_drops_unfinished_column_and_percent_note_is_not_a_price(tmp_path):
    path = tmp_path / "wengerd-wood-products__WWP_2026_Pricelist_0426.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Chairs"
    sheet["A1"] = "Enter Mark Up Percentage"
    sheet["B1"] = 0
    sheet["A8"] = "Prices shown are Finished Prices"
    sheet["C2"] = "Oak"
    sheet["E2"] = "Cherry"
    sheet["C3"] = "Unfinished"
    sheet["D3"] = "Finished"
    sheet["E3"] = "Unfinished"
    sheet["F3"] = "Finished"
    sheet["A4"] = 100
    sheet["B4"] = "Side"
    sheet["C4"] = "=L4"
    sheet["D4"] = "=M4"
    sheet["E4"] = "=N4"
    sheet["F4"] = "=O4"
    sheet["L4"] = 33.17
    sheet["M4"] = 52.49
    sheet["N4"] = 6.41
    sheet["O4"] = 19.07
    sheet["B5"] = "Walnut is 15% more then Cherry"
    sheet["A6"] = 101
    sheet["B6"] = "Customer own material"
    sheet["C6"] = "deduct"
    sheet["D6"] = "=M6"
    sheet["M6"] = 18.63
    book.save(path)
    book.close()
    _plant_cached_number(path, "C4", "33.17")
    _plant_cached_number(path, "D4", "52.49")
    _plant_cached_number(path, "E4", "6.41")
    _plant_cached_number(path, "F4", "19.07")
    _plant_cached_number(path, "D6", "18.63")

    result = merge_builder_files([path], builder_name="Wengerd Wood Products", multiplier=2.7)
    assert result.warnings == []
    assert detect_basis(path, "Wengerd Wood Products") == "wholesale"
    items = _items(result.rows)
    side = next(row for row in items if row.cells[0] == "100")
    assert side.cells[1] == "Side"
    assert side.cells[2:] == ["$142", "$52"]
    com = next(row for row in items if row.cells[0] == "101")
    assert com.cells[2].startswith("-$")
    blob = _blob(result.rows)
    assert "15%" in blob
    assert "$90" not in blob
    assert "$18" not in blob
    assert "unfinished" not in blob.casefold()


def test_retail_list_is_not_multiplied(tmp_path):
    path = tmp_path / "veraluxe__retail.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Bedroom"
    sheet["A1"] = "Retail Price List"
    sheet["C2"] = "Oak"
    sheet["A3"] = "VL-1"
    sheet["B3"] = "Bench"
    sheet["C3"] = 41.27
    book.save(path)
    book.close()
    assert detect_basis(path, "Veraluxe") == "retail"
    result = merge_builder_files([path], builder_name="Veraluxe", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    items = _items(result.rows)
    assert len(items) == 1
    assert items[0].cells[2] == "$42"


def test_filename_stamp_ignores_the_catalog_year(tmp_path):
    walnut = tmp_path / "walnut-lane-poly__WLP_2027_Pricelist_1126.xlsx"
    book = Workbook()
    book.active["A1"] = "2027 WHOLESALE PRICE SHEET"
    book.save(walnut)
    book.close()
    assert infer_for_viztech_files([walnut]).isoformat() == "2026-11-01"

    bedroom = tmp_path / "veraluxe__VF_2026_Bedroom_Pricelist_051126.xlsx"
    book = Workbook()
    book.active["A1"] = "April 1st 2026 (Bedroom)"
    book.save(bedroom)
    book.close()
    assert infer_for_viztech_files([bedroom]).isoformat() == "2026-05-11"


def test_dispatch_options_and_catalog_entries():
    assert is_day_pack_builder("@Unique Creations")
    assert not uses_compact_first_page("Veraluxe")
    assert pdf_build_options("Walnut Lane Poly") == {"empty_table_cells_as_dash": False}
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256

    builders = {entry["name"]: entry for entry in load_builders(REPO_ROOT / "data" / "builders.json")}
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name, when in PRICE_LIST_DATES.items():
        expected_updated = "2026-12-21" if name == "Wengerd Wood Products" else "2026-12-12"
        assert builders[name]["updated"] == expected_updated
        assert builders[name]["price_list_date"] == when
        assert builders[name]["pdf"] == f"sheets/{slugify(name)}.pdf"
        if name == "Walnut Lane Poly":
            assert multipliers[name] == 3.0
        else:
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
        assert _items(result.rows)
        blob = _blob(result.rows).casefold()
        assert "wholesale" not in blob
        assert "dealer" not in blob
        assert "unfinished" not in blob
    for name, filenames in PACK_FILES.items():
        for filename in filenames:
            result = merge_builder_files([root / filename], builder_name=name, multiplier=2.7)
            assert len(_items(result.rows)) == ITEM_COUNTS[filename]


def test_day_pdfs_are_whole_dollars_without_dashes():
    import pdfplumber

    cents = re.compile(r"\$\d[\d,]*\.\d")
    for name in PRICE_LIST_DATES:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        assert path.is_file()
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert "\u2013" not in text
        assert cents.search(text) is None
        assert "wholesale" not in text.casefold()
        assert "dealer" not in text.casefold()


def _blank_add_deduct_lines(rows) -> list[str]:
    """An add/deduct line with neither $ nor % lost the amount in the next cell."""
    blank: list[str] = []
    for row in rows:
        text = " ".join(str(cell) for cell in row.cells)
        if re.search(r"\b(?:add|deduct)\b", text, re.I) and "$" not in text and "%" not in text:
            blank.append(text)
    return blank


def test_wengerd_add_deduct_lines_keep_a_price_or_percent():
    root = _pack_or_skip()
    paths = [root / name for name in PACK_FILES["Wengerd Wood Products"]]
    result = merge_builder_files(paths, builder_name="Wengerd Wood Products", multiplier=2.7)
    blank = _blank_add_deduct_lines(result.rows)
    assert blank == []


def test_spotcheck_prices_headers_and_margins():
    import pdfplumber

    from scripts.pdf_quality_check import find_text_past_right_margin

    wengerd = REPO_ROOT / "sheets" / "Wengerd_Wood_Products.pdf"
    unique = REPO_ROOT / "sheets" / "Unique_Creations.pdf"
    walnut = REPO_ROOT / "sheets" / "Walnut_Lane_Poly.pdf"
    with pdfplumber.open(wengerd) as pdf:
        wengerd_text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    side = next(line for line in wengerd_text.splitlines() if "3101" in line)
    assert "$449" in side and "$476" in side and "$589" in side
    assert "1.75 yds per chair" in wengerd_text
    assert "Yardage: $5" not in wengerd_text
    assert "Enter Mark Up" not in wengerd_text
    assert "Enter $ Amount" not in wengerd_text
    assert "Birch Wood Now Available, Use Brown Maple Prices" in wengerd_text
    assert "C.O.M - Deduct $54" in wengerd_text
    assert "For Customer Own Material - deduct $27" in wengerd_text
    # A wrapped description keeps the price on the line above. A line that
    # stands alone with add/deduct and no amount is the blank-price defect.
    lines = [line.strip() for line in wengerd_text.splitlines() if line.strip()]
    for index, line in enumerate(lines):
        if not re.search(r"\b(?:add|deduct)\b", line, re.I):
            continue
        if "$" in line or "%" in line:
            continue
        previous = lines[index - 1] if index else ""
        assert "$" in previous or "%" in previous, line

    with pdfplumber.open(unique) as pdf:
        unique_text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    assert not any(re.fullmatch(r"please", line.strip(), re.I) for line in unique_text.splitlines())
    assert "Welcome to The _________ (choose last name), add $54" in unique_text
    assert "\u2014" not in unique_text

    with pdfplumber.open(walnut) as pdf:
        page_texts = [(page.extract_text() or "") for page in pdf.pages]
    walnut_text = "\n".join(page_texts)
    for page_text in page_texts:
        assert "STANDARDSTANDARD" not in page_text
        assert "TROPICALTROPICAL" not in page_text
        assert "Columns H,I,J" not in page_text
        assert "calculate columns" not in page_text
        assert "Base Price to" not in page_text
    assert "2 TONE STANDARD" in walnut_text
    # Wholesale 297 / 319 / 351 at 3.0x, once: 891 / 957 / 1053.
    pr150 = next(line for line in walnut_text.splitlines() if "PR150" in line)
    assert "$891" in pr150 and "$957" in pr150 and "$1,053" in pr150
    assert "$802" not in pr150
    lines = walnut_text.splitlines()
    with_back = next(i for i, line in enumerate(lines) if "With Back" in line)
    with_back_chunk = " ".join(lines[with_back : with_back + 3])
    # 32 x 3.0 = 96 and 33 x 3.0 = 99. The inline add-on is the same 96, once.
    assert "$96" in with_back_chunk and "$99" in with_back_chunk
    assert "With Back Add $96" in walnut_text
    assert "With Back Add $87" not in walnut_text
    hammered = next(line for line in lines if "Hammered" in line and "$" in line)
    assert "$195" in hammered
    # The add-on wraps under the description, so the $210 retail is on both lines.
    border = next(line for line in lines if "Border For RT48" in line)
    assert "$210" in border
    assert "Add - $210" in walnut_text
    assert "Add Cup Holders in any Endtable for $45" in walnut_text
    assert "Deduct $150 If You Don't Want Border On DT42 Or DT44" in walnut_text

    for path in (wengerd, unique, walnut):
        assert find_text_past_right_margin(path) == []


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    root = _pack_or_skip()
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name, filenames in PACK_FILES.items():
        result = merge_builder_files(
            [root / filename for filename in filenames],
            builder_name=name,
            multiplier=multipliers[name],
        )
        assert not result.warnings
        built = tmp_path / f"{slugify(name)}.pdf"
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-12",
            output_path=built,
            compact_first_page=False,
            **pdf_build_options(name),
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / f"{slugify(name)}.pdf")
