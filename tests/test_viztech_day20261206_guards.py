"""Guards for the 2026-12-06 Viztech day pack.

Look-alike amounts are invented. They are checked against every workbook
cell, including hidden sheets, when the day pack is on disk.
"""

from __future__ import annotations

import ast
import hashlib
import re
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import find_builder_by_name
from scripts.dealer_book import RowKind
from scripts.price_list_date import evaluate_price_list_update
from scripts.viztech_day20261206 import (
    _UNFINISHED_SECTION,
    _finish_map,
    _parse_rock_matrix,
    customer_text,
    detect_basis,
    index_note,
    infer_for_viztech_files,
    merge_builder_files,
    retail_from_amount,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
PACK_ROOT = Path("/tmp/viztech-day20261206/day20261206")

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned for the day20261206 dispatch hook only.
VIZTECH_BOOK_SHA256 = "0c02b75edf87c35911c927c4759f47addf60f8a2c4b1e5ae1fc59f8ab3cc0914"
IMPORT_VIZTECH_BATCH_SHA256 = "968bd7c20b7e18a62d3a2f385c7633557100f47ddd43a5708bb2e053a89beea9"

OAK = Decimal("17.17")
WALNUT = Decimal("23.41")
MAPLE = Decimal("31.07")
FINISH = Decimal("8.06")
QUEEN_FINISH = Decimal("4.04")
OPTION = Decimal("4.04")
SLIVER = Decimal("0.10")
BASE = Decimal("10.10")


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _save(wb: Workbook, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells[:1] != ["Item"] and row.cells[:1] != ["Description"]]


def test_shared_hooks_keep_their_pinned_bytes():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_retail_ceils_with_decimal_and_finish_is_added_before_the_ceil():
    assert retail_from_amount(OAK, 2.7) == 47
    assert retail_from_amount(WALNUT, 2.7) == 64
    assert retail_from_amount(MAPLE, 2.7) == 84
    finished = retail_from_amount(BASE + SLIVER, 2.7)
    separate = retail_from_amount(BASE, 2.7) + retail_from_amount(SLIVER, 2.7)
    assert finished == 28
    assert separate == 29
    assert finished != separate


def test_customer_text_drops_dealer_language_and_multiplies_dollars():
    assert customer_text(f"Add ${OPTION} per item", 2.7) == "Add $11 per item"
    assert customer_text("Add 10% to standard cost", 2.7) == "+10%"
    assert customer_text("Call the dealer for wholesale pricing", 2.7) == ""
    assert customer_text("ph: 260-768-7244", 2.7) == ""
    assert "unfinished" not in customer_text("2026 Unfinished Price List Yukon", 2.7).casefold()


def test_prestige_note_does_not_mention_a_multiplier():
    note = index_note("Prestige Furniture")
    assert note == "Nov 25, 2026 update had no price changes; Rustic Walnut added."
    assert "multiplier" not in note.casefold()
    assert index_note("Quad M Rustics") is None


def test_filename_dates_prefer_the_specific_stamp():
    folder = Path("/tmp/viztech-day20261206-dates")
    folder.mkdir(parents=True, exist_ok=True)
    names = {
        "prestige-furniture__PF_2026_Pricelist_112326.xlsx": "2026-11-23",
        "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx": "2026-04-01",
        "quality-fabrications__QF-Price-List_June2026.xlsx": "2026-06-01",
        "rock-country-furniture__2026_Pricelist_Yukon.xls.xlsx": "2026-01-01",
    }
    # The rock name above is only a date fixture. The .xlsx suffix keeps openpyxl happy.
    for name in names:
        path = folder / name
        if not path.exists():
            wb = Workbook()
            _save(wb, path)
    assert infer_for_viztech_files([folder / "prestige-furniture__PF_2026_Pricelist_112326.xlsx"]).isoformat() == "2026-11-23"
    assert infer_for_viztech_files([folder / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"]).isoformat() == "2026-04-01"
    assert infer_for_viztech_files([folder / "quality-fabrications__QF-Price-List_June2026.xlsx"]).isoformat() == "2026-06-01"


def _prestige(path: Path, markup: float) -> None:
    wb = Workbook()
    mark = wb.active
    mark.title = "MARKUP"
    mark["A1"] = markup
    bed = wb.create_sheet("Brookfield Mission Collection")
    bed["A1"] = "Item #"
    bed["B1"] = "Brookfield Mission Collection"
    bed["C1"] = "Size"
    bed["D1"] = "Oak"
    bed["E1"] = "Rustic Walnut"
    bed["A2"] = "B-100"
    bed["B2"] = "Nightstand"
    bed["C2"] = "28H"
    bed["D2"] = "=ROUND(I2*(MARKUP!$A$1),0)"
    bed["E2"] = "=ROUND(J2*(MARKUP!$A$1),0)"
    bed["I2"] = float(OAK)
    bed["J2"] = float(WALNUT)
    _save(wb, path)


def test_prestige_uses_each_wood_source_only_when_markup_is_one(tmp_path):
    path = tmp_path / "prestige-furniture__PF_2026_Pricelist_112326.xlsx"
    _prestige(path, 1)
    assert detect_basis(path, "Prestige Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Prestige Furniture", multiplier=2.7)
    assert result.warnings == []
    items = _wide(result.rows)
    assert len(items) == 1
    assert items[0].cells[0] == "B-100"
    assert items[0].cells[-2:] == ["$47", "$64"]
    header = next(row.cells for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] == "Item")
    assert "Rustic Walnut" in header[-1]


def test_prestige_does_not_publish_when_markup_is_not_wholesale(tmp_path):
    path = tmp_path / "prestige-furniture__PF_2026_Pricelist_112326.xlsx"
    _prestige(path, 2)
    assert detect_basis(path, "Prestige Furniture") == "unknown"
    result = merge_builder_files([path], builder_name="Prestige Furniture", multiplier=2.7)
    assert result.rows == []
    assert any("could not confirm wholesale" in warning for warning in result.warnings)


def test_quad_skips_derived_sums_and_the_duplicate_pane(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Markup"
    mark["B12"] = 1
    sheet = wb.create_sheet("RM-100")
    sheet["A3"] = "ITEM#"
    sheet["B3"] = "DESCRIPTION"
    sheet["C3"] = "W"
    sheet["D3"] = "L"
    sheet["E3"] = "H"
    sheet["F3"] = "PRICE"
    sheet["G2"] = "BED WITH STORAGE RAILS"
    sheet["H3"] = "ITEM#"
    sheet["A4"] = "RM-101"
    sheet["B4"] = "Twin Bed"
    sheet["C4"] = "45"
    sheet["F4"] = "=M4*Markup!$B$12"
    sheet["G4"] = "=N4*Markup!$B$12"
    sheet["H4"] = "RM-101"
    sheet["M4"] = float(OAK)
    sheet["N4"] = "=M4+M10"
    sheet["M10"] = float(WALNUT)
    sheet["A5"] = "RM-121"
    sheet["B5"] = "Deluxe Twin Bed"
    sheet["F5"] = "=M5*Markup!$B$12"
    sheet["G5"] = "=N5*Markup!$B$12"
    sheet["H5"] = "RM-121"
    sheet["M5"] = float(MAPLE)
    sheet["N5"] = float(WALNUT)
    path = tmp_path / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Quad M Rustics") == "wholesale"
    result = merge_builder_files([path], builder_name="Quad M Rustics", multiplier=2.7)
    items = {row.cells[0]: row.cells for row in _wide(result.rows)}
    assert list(items) == ["RM-101", "RM-121"]
    assert items["RM-101"][3:] == ["$47", ""]
    assert items["RM-121"][-2:] == ["$84", "$64"]
    joined = " ".join(" ".join(map(str, row.cells)) for row in result.rows)
    assert f"${retail_from_amount(OAK + WALNUT, 2.7):,}" not in joined


def test_quality_keeps_percent_notes_and_does_not_copy_a_wood(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 0
    mark["D28"] = 0
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A3"] = "500 SERIES"
    wholesale["B3"] = "D"
    wholesale["C3"] = "W"
    wholesale["D3"] = "H"
    wholesale["E3"] = "Red Oak"
    wholesale["F3"] = "Cherry"
    wholesale["A4"] = "Chairside End Table"
    wholesale["B4"] = '24"'
    wholesale["C4"] = '18"'
    wholesale["D4"] = '24"'
    wholesale["E4"] = "=ROUND(M4*(1+'Mark Up!'!$D$25),0)"
    wholesale["F4"] = "=ROUND(N4*(1+'Mark Up!'!$D$25),0)"
    wholesale["M4"] = float(OAK)
    wholesale["N4"] = float(WALNUT)
    wholesale["A5"] = "Walnut use QSWO price + 10%"
    custom = wb.create_sheet("Customization")
    custom["A1"] = "Customization Information"
    custom["A2"] = f"Custom 2 Tone Finishing - Add ${OPTION} per item"
    custom["A3"] = "Elm use Brown Maple price"
    path = tmp_path / "quality-fabrications__QF-Price-List_June2026.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Quality Fabrications") == "wholesale"
    result = merge_builder_files([path], builder_name="Quality Fabrications", multiplier=2.7)
    items = _wide(result.rows)
    assert len(items) == 1
    assert items[0].cells[0] == "Chairside End Table"
    assert items[0].cells[-2:] == ["$47", "$64"]
    prose = " ".join(row.cells[0] for row in result.rows if row.kind == RowKind.PROSE)
    assert "use QSWO price + 10%" in prose
    assert "use Brown Maple price" in prose
    assert "Add $11 per item" in prose
    assert "$70" not in prose


def test_quality_unknown_when_the_markup_box_is_not_zero(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 1
    mark["D28"] = 0
    path = tmp_path / "quality.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Quality Fabrications") == "unknown"


def test_rock_adds_category_one_finish_to_each_woods_own_base():
    rows = [
        ["2026 Unfinished Price List Mobile Murphy Beds"],
        ["*not available without mattress*"],
        [None, None, None, "Oak", "Brown Maple"],
        ["Item", "Description", "Dimensions", "Sap Cherry", "Rustic QSWO"],
        ["GLENWOOD MOBILE MURPHY"],
        ["GLW-K", "King", "44h", float(OAK), float(WALNUT)],
        ["GLW-Q", "Queen", "44h", float(MAPLE), None],
        [None, None, None, "Oak", "Brown Maple"],
        ["CONCORD MOBILE MURPHY"],
        ["CO-K-MM", "King", "44h", float(MAPLE), None],
        ["FINISHING COST @ SPECTRUM FINISHING"],
        ["KING", f"${FINISH} cat.1"],
        ["QUEEN", f"${QUEEN_FINISH} cat.1"],
    ]
    finish = _finish_map(rows)
    assert finish["king"] == FINISH
    assert finish["queen"] == QUEEN_FINISH
    parsed = _parse_rock_matrix(rows, 2.7, finish)
    items = {row.cells[0]: row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] != "Item"}
    assert items["GLW-K"][-2:] == ["$69", "$85"]
    assert items["GLW-Q"][-2:] == ["$95", ""]
    assert items["CO-K-MM"][-2:] == ["$106", ""]
    assert items["GLW-K"][-1] != items["GLW-K"][-2]
    blob = " ".join(cell for row in parsed for cell in row.cells)
    assert "unfinished" not in blob.casefold()
    assert "cost" not in blob.casefold()
    assert "cat.1" not in blob.casefold()


def test_rock_collection_without_a_finish_schedule_is_not_priced():
    rows = [
        ["2026 Unfinished Price List Yukon"],
        ["Item", "Description", "Dimensions", "Sap Cherry"],
        ["YK-1", "King", "82", float(OAK)],
    ]
    assert _finish_map(rows) == {}
    assert _parse_rock_matrix(rows, 2.7, {}) == []


def test_rock_file_without_finish_keeps_a_section_and_a_warning(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Yukon Markup"
    mark["A1"] = "Markup"
    mark["A2"] = 0
    product = wb.create_sheet("Yukon")
    product["A1"] = "2026 Unfinished Price List Yukon"
    product["A2"] = "Item"
    product["B2"] = "Description"
    product["C2"] = "Dimensions"
    product["D2"] = "Sap Cherry"
    product["A3"] = "YK-1"
    product["B3"] = "King"
    product["D3"] = float(OAK)
    path = tmp_path / "rock-country-furniture__2026_Pricelist_Yukon.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Rock Country Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Rock Country Furniture", multiplier=2.7)
    assert any("unfinished only" in warning for warning in result.warnings)
    prose = [row.cells[0] for row in result.rows if row.kind == RowKind.PROSE]
    assert _UNFINISHED_SECTION in prose
    assert not any(row.kind == RowKind.WIDE for row in result.rows)
    blob = " ".join(cell for row in result.rows for cell in row.cells)
    assert "$47" not in blob
    assert "unfinished" not in blob.casefold()


def test_rainbow_pack_is_older_than_the_live_list_and_publishes_nothing(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quiet Night"
    ws["A1"] = "prices effective January 1st 2026"
    path = tmp_path / "rainbow-bedding__RB_2026_Pricelist_0726.xlsx"
    _save(wb, path)
    incoming = infer_for_viztech_files([path])
    assert incoming.isoformat() == "2026-07-01"
    allow, reason = evaluate_price_list_update(
        {"name": "Rainbow Bedding", "price_list_date": "2027-01-01"},
        incoming,
    )
    assert allow is False
    assert "older than stored 2027-01-01" in reason
    result = merge_builder_files([path], builder_name="Rainbow Bedding", multiplier=2.7)
    assert result.rows == []


def _pack_dir() -> Path | None:
    if (PACK_ROOT / "manifest.tsv").is_file():
        return PACK_ROOT
    return None


def _pack_cells(root: Path) -> set[str]:
    import xlrd
    from openpyxl import load_workbook

    cells: set[str] = set()
    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        if path.suffix.lower() == ".xls":
            book = xlrd.open_workbook(str(path))
            for name in book.sheet_names():
                sheet = book.sheet_by_name(name)
                for r in range(sheet.nrows):
                    for c in range(sheet.ncols):
                        cell = sheet.cell(r, c)
                        if cell.ctype == xlrd.XL_CELL_NUMBER:
                            cells.add(format(Decimal(str(cell.value)).normalize(), "f"))
                        elif cell.ctype == xlrd.XL_CELL_TEXT:
                            cells.add(str(cell.value).strip())
            continue
        for data_only in (True, False):
            wb = load_workbook(path, data_only=data_only)
            try:
                for name in wb.sheetnames:
                    for row in wb[name].iter_rows(values_only=True):
                        for value in row:
                            if isinstance(value, bool) or value is None:
                                continue
                            if isinstance(value, (int, float)):
                                cells.add(format(Decimal(str(value)).normalize(), "f"))
                            elif isinstance(value, str):
                                cells.add(value.strip())
            finally:
                wb.close()
    return cells


def test_pack_literals_do_not_match_workbook_cells():
    root = _pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    cells = _pack_cells(root)
    tree = ast.parse(Path(__file__).read_text(encoding="utf-8"))
    decimals: set[str] = set()
    for node in ast.walk(tree):
        if not isinstance(node, ast.Constant):
            continue
        if isinstance(node.value, float):
            decimals.add(format(Decimal(str(node.value)), "f"))
        elif isinstance(node.value, str):
            decimals.update(re.findall(r"\d+\.\d+", node.value))
    leaked = sorted(token for token in decimals if token in cells or str(Decimal(token)) in cells)
    assert leaked == []


def test_pack_basis_dates_and_rainbow_skip():
    root = _pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    expected = {
        "Prestige Furniture": ("2026-11-23", list(root.glob("prestige*"))),
        "Quad M Rustics": ("2026-04-01", list(root.glob("quad*"))),
        "Quality Fabrications": ("2026-06-01", list(root.glob("quality*"))),
        "Rainbow Bedding": ("2026-07-01", list(root.glob("rainbow*"))),
        "Rock Country Furniture": ("2026-01-01", list(root.glob("rock*"))),
    }
    for name, (iso, files) in expected.items():
        assert files
        assert infer_for_viztech_files(files).isoformat() == iso
        assert all(detect_basis(path, name) == "wholesale" for path in files)
    live = find_builder_by_name("Rainbow Bedding")
    allow, reason = evaluate_price_list_update(live, infer_for_viztech_files(expected["Rainbow Bedding"][1]))
    assert allow is False
    assert "2026-07-01" in reason
    assert "2027-01-01" in reason
    rock = merge_builder_files(expected["Rock Country Furniture"][1], builder_name="Rock Country Furniture", multiplier=2.7)
    sections = [row.cells[0] for row in rock.rows if row.kind == RowKind.SECTION]
    assert sections == ["Yukon", "Legacy", "Beaumont", "Mobile Murphy's", "Youth", "Edgewood"]
    assert sum("unfinished only" in warning for warning in rock.warnings) == 5
    blob = " ".join(cell for row in rock.rows for cell in row.cells)
    assert not re.search(r"wholesale|dealer|cost|unfinished|approx|contact|call for", blob, re.I)
    prestige = merge_builder_files(expected["Prestige Furniture"][1], builder_name="Prestige Furniture", multiplier=2.7)
    headers = " ".join(
        " ".join(row.cells) for row in prestige.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]
    )
    assert "Rustic Walnut" in headers
