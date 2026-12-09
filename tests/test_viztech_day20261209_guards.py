"""Guards for Viztech day20261209 extraction.

Sample costs are made-up look-alikes. They are not cells from the Spring
Valley Woodshop, Star Tech Poly, Stone River Furniture, Stoney Acres
Furniture, or Sunrise Cabinets workbooks (hidden sheets included). Retail
expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal, ROUND_UP
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261209 import (
    DAY20261209_PROFILE_BUILDERS,
    customer_text,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
VIZTECH_BOOK_SHA256 = "25627772872056965cdb6b5b0d53824589ac9c70bfc4a41f3f9422cd2e0de16f"
IMPORT_VIZTECH_BATCH_SHA256 = "a5fae01f86409bcdbc8a9f1bb48a40a1b84e01a2d3b3b4987ff9cd3df43e27b7"

# Look-alike amounts. None of these are vendor cells.
A = Decimal("41.27")
B = Decimal("18.63")
C = Decimal("27.91")
D = Decimal("63.07")
E = Decimal("14.83")
F = Decimal("33.17")
G = Decimal("52.49")
H = Decimal("8.59")
I = Decimal("5.23")
P = Decimal("3.17")
FACTOR = Decimal("1.17")
ROW_FACTOR = Decimal("1.07")
PERCENT = Decimal("0.17")

BUILDERS = (
    "Spring Valley Woodshop",
    "Star Tech Poly",
    "Stone River Furniture",
    "Stoney Acres Furniture",
    "Sunrise Cabinets",
)
DATES = {
    "Spring Valley Woodshop": "2026-04-01",
    "Star Tech Poly": "2026-09-01",
    "Stone River Furniture": "2026-08-11",
    "Stoney Acres Furniture": "2022-04-01",
    "Sunrise Cabinets": "2026-03-18",
}
PACK_FILES = {
    "Spring Valley Woodshop": "spring-valley__SVW_Pricelist_0426.xlsx",
    "Star Tech Poly": "star-tech-poly__STP_2026_Pricelist_0926.xlsx",
    "Stone River Furniture": "stone-river-furniture__SRF_2026_Pricelist_0826.xlsx",
    "Stoney Acres Furniture": "stoney-acres-furniture-2__2022_04 Pricelist_.xlsx",
    "Sunrise Cabinets": "sunrise-cabinets__SC_2026_Pricelist_0326.xlsx",
}
PACK_ITEMS = {
    "Spring Valley Woodshop": 329,
    "Star Tech Poly": 162,
    "Stone River Furniture": 503,
    "Stoney Acres Furniture": 273,
    "Sunrise Cabinets": 172,
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _money(amount: Decimal, multiplier: float = 2.7) -> str:
    return f"${retail_from_amount(amount, multiplier):,}"


def _wide(rows):
    return [
        row
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] not in {"Item", "Length"}
    ]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _day_pack_dir() -> Path | None:
    for folder in (
        Path("/tmp/day20261209/day20261209"),
        Path("/tmp/viztech-day20261209/day20261209"),
    ):
        if (folder / "manifest.tsv").is_file():
            return folder
    return None


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261209_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert not is_day_pack_builder("Spotts Road Woodworks LLC")
    assert normalize_builder_name("Sample\u2019s") == "Sample's"


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(A, 2.7) == int((A * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
    product = A * Decimal("2.7")
    assert product != product.to_integral_value()
    combined = retail_from_amount(A + B, 2.7)
    split = retail_from_amount(A, 2.7) + retail_from_amount(B, 2.7)
    assert combined != split


def test_customer_text_strips_dealer_language():
    assert customer_text(f"Deduct ${I} for no drawer", 2.7) == f"Deduct {_money(I)} for no drawer"
    assert customer_text("3% upcharge for mixed colors", 2.7) == "3% upcharge for mixed colors"
    assert customer_text("PH: (555) 555-0100", 2.7) == ""
    assert customer_text("9000 Sample Road, Sampletown", 2.7) == ""
    assert customer_text("Extra per purchase order", 2.7) == ""
    assert customer_text("viztech portal password", 2.7) == ""
    assert customer_text("After you've logged in, click on Builders", 2.7) == ""


def test_filename_dates_ignore_a_bare_year():
    assert infer_for_viztech_files([Path("SVW_Pricelist_0426.xlsx")]).isoformat() == "2026-04-01"
    assert infer_for_viztech_files([Path("STP_2026_Pricelist_0926.xlsx")]).isoformat() == "2026-09-01"
    assert infer_for_viztech_files([Path("SRF_2026_Pricelist_0826.xlsx")]).isoformat() == "2026-08-01"
    assert infer_for_viztech_files([Path("SC_2026_Pricelist_0326.xlsx")]).isoformat() == "2026-03-01"
    assert infer_for_viztech_files([Path("2022_04 Pricelist_.xlsx")]).isoformat() == "2022-04-01"
    assert infer_for_viztech_files([Path("CODE_2026_Pricelist.xlsx")]) is None


def _save(wb: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def test_spring_uses_stored_column_not_a_wood_factor(tmp_path):
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["B4"] = "Markup Amount"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SV-1"
    master["B2"] = "Sample Hutch"
    master["C2"] = float(D)
    master["E2"] = f"=ROUND(C2*{FACTOR},0)"
    sheet = wb.create_sheet("Ahlton")
    sheet["A2"] = "Ahlton"
    sheet["A3"] = "Hutch"
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["D4"] = "Sample Walnut"
    sheet["A5"] = "SV-1"
    sheet["B5"] = "=VLOOKUP($A5,Master!A:J,2,FALSE)"
    sheet["C5"] = "=VLOOKUP($A5,Master!A:J,3,FALSE)"
    sheet["D5"] = "=VLOOKUP($A5,Master!A:J,5,FALSE)"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    assert detect_basis(path, "Spring Valley Woodshop") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-04-01"
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    assert result.warnings == []
    row = _wide(result.rows)[0]
    assert row.cells[0] == "SV-1"
    assert row.cells[2] == _money(D)
    assert row.cells[3] == f"Add {int((FACTOR - 1) * 100)}%"
    assert _money(D * FACTOR) not in _blob(result.rows)


def test_spring_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Retail Price List"
    instructions["B4"] = "Markup Amount"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SV-1"
    master["B2"] = "Sample Hutch"
    master["C2"] = float(D)
    sheet = wb.create_sheet("Ahlton")
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["A5"] = "SV-1"
    sheet["B5"] = "=VLOOKUP($A5,Master!A:J,2,FALSE)"
    sheet["C5"] = "=VLOOKUP($A5,Master!A:J,3,FALSE)"
    path = _save(wb, tmp_path / "spring-retail.xlsx")
    assert detect_basis(path, "Spring Valley Woodshop") == "retail"
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    assert _wide(result.rows)[0].cells[2] == _money(D, 1.0)
    assert _money(D, 2.7) not in _blob(result.rows)


def test_star_premium_stays_a_percent(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    markup["A2"] = "EFFECTIVE JUNE 1ST, 2026"
    master = wb.create_sheet("Master")
    master["A2"] = "SG-1"
    master["B2"] = "Sample Glider"
    master["C2"] = float(C)
    master["D2"] = f"=ROUND(C2*{FACTOR},0)"
    comfort = wb.create_sheet("Comfort Back")
    comfort["B2"] = "Item #"
    comfort["C2"] = "SAMPLE GLIDERS"
    comfort["D2"] = "Standard Colors"
    comfort["E2"] = "Premium Colors"
    comfort["B3"] = "SG-1"
    comfort["C3"] = "Sample Glider"
    comfort["D3"] = "=VLOOKUP(B3,Master!A:D,3,FALSE())*markup"
    comfort["E3"] = "=VLOOKUP(B3,Master!A:D,4,FALSE())*markup"
    path = _save(wb, tmp_path / "STP_2026_Pricelist_0926.xlsx")
    assert detect_basis(path, "Star Tech Poly") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-09-01"
    result = merge_builder_files([path], builder_name="Star Tech Poly", multiplier=2.7)
    assert result.warnings == []
    row = _wide(result.rows)[0]
    assert row.cells[2] == _money(C)
    assert row.cells[3] == f"Add {int((FACTOR - 1) * 100)}%"
    assert _money(C * FACTOR) not in _blob(result.rows)


def test_star_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = "Retail Price List"
    markup["B1"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SG-1"
    master["C2"] = float(C)
    comfort = wb.create_sheet("Comfort Back")
    comfort["B2"] = "Item #"
    comfort["C2"] = "Description"
    comfort["D2"] = "Standard Colors"
    comfort["B3"] = "SG-1"
    comfort["C3"] = "Sample Glider"
    comfort["D3"] = "=VLOOKUP(B3,Master!A:D,3,FALSE())*markup"
    path = _save(wb, tmp_path / "star-retail.xlsx")
    assert detect_basis(path, "Star Tech Poly") == "retail"
    result = merge_builder_files([path], builder_name="Star Tech Poly", multiplier=2.7)
    assert _wide(result.rows)[0].cells[2] == _money(C, 1.0)


def test_stone_uses_same_row_factor_and_revision_date(tmp_path):
    wb = Workbook()
    control = wb.active
    control.title = "Multiplier"
    control["A6"] = "Multiplier"
    control["B6"] = 1
    control["A7"] = "6/19/2026, rev 081126"
    chairs = wb.create_sheet("Chairs")
    chairs["A1"] = "Item #"
    chairs["B1"] = "Description"
    chairs["C1"] = "Sample Oak"
    chairs["C2"] = '=IF(ISBLANK(E2),"",Multiplier*E2)'
    chairs["E2"] = float(F)
    chairs["A2"] = "CH-1"
    chairs["B2"] = "Sample Chair"
    uph = wb.create_sheet("UPH Chairs")
    uph["A1"] = "Item #"
    uph["B1"] = "Description"
    uph["C1"] = "Sample Walnut"
    uph["C2"] = '=IF(ISBLANK(H2),"",Multiplier*H2)'
    uph["H2"] = "=J2*$I2"
    uph["I2"] = float(ROW_FACTOR)
    uph["J2"] = float(G)
    uph["A2"] = "UP-1"
    uph["B2"] = "Sample Stool"
    path = _save(wb, tmp_path / "SRF_2026_Pricelist_0826.xlsx")
    assert detect_basis(path, "Stone River Furniture") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-08-11"
    result = merge_builder_files([path], builder_name="Stone River Furniture", multiplier=2.7)
    assert result.warnings == []
    rows = {row.cells[0]: row for row in _wide(result.rows)}
    assert rows["CH-1"].cells[2] == _money(F)
    assert rows["UP-1"].cells[2] == _money(G * ROW_FACTOR)
    assert _money(G) not in rows["UP-1"].cells


def test_stone_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    cover["A1"] = "Retail Price List"
    chairs = wb.create_sheet("Chairs")
    chairs["A1"] = "Item #"
    chairs["B1"] = "Description"
    chairs["C1"] = "Sample Oak"
    chairs["C2"] = '=IF(ISBLANK(E2),"",Multiplier*E2)'
    chairs["E2"] = float(F)
    chairs["A2"] = "CH-1"
    chairs["B2"] = "Sample Chair"
    path = _save(wb, tmp_path / "stone-retail.xlsx")
    assert detect_basis(path, "Stone River Furniture") == "retail"
    result = merge_builder_files([path], builder_name="Stone River Furniture", multiplier=2.7)
    assert _wide(result.rows)[0].cells[2] == _money(F, 1.0)


def test_stoney_publishes_finished_columns_only(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = "First Markup"
    markup["B1"] = 1
    markup["A2"] = "2026"
    century = wb.create_sheet("Century")
    century["D1"] = "Unfinished"
    century["F1"] = "Finished"
    century["A2"] = "Item #"
    century["B2"] = "Description"
    century["C2"] = "Dimensions"
    century["D2"] = "Plain Oak"
    century["F2"] = "Sample Oak"
    century["A3"] = "CM-1"
    century["B3"] = "Sample Bed"
    century["D3"] = float(A)
    century["F3"] = float(E)
    century["G3"] = "=ROUND(F3*Markup!$B$1,0)"
    path = _save(wb, tmp_path / "2022_04 Pricelist_.xlsx")
    assert detect_basis(path, "Stoney Acres Furniture") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2022-04-01"
    result = merge_builder_files([path], builder_name="Stoney Acres Furniture", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert _money(E) in blob
    assert _money(A) not in blob
    assert "unfinished" not in blob.casefold()
    assert "Plain Oak" not in blob


def test_stoney_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = "Retail Price List"
    markup["B1"] = 1
    century = wb.create_sheet("Century")
    century["D1"] = "Finished"
    century["A2"] = "Item #"
    century["B2"] = "Description"
    century["D2"] = "Sample Oak"
    century["A3"] = "CM-1"
    century["D3"] = float(E)
    path = _save(wb, tmp_path / "stoney-retail.xlsx")
    assert detect_basis(path, "Stoney Acres Furniture") == "retail"
    result = merge_builder_files([path], builder_name="Stoney Acres Furniture", multiplier=2.7)
    assert _wide(result.rows)[0].cells[2] == _money(E, 1.0)


def test_sunrise_adds_that_rows_finish_once(tmp_path):
    wb = Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["A1"] = "Sample RETAIL list"
    retail["A2"] = "R-9"
    retail["H2"] = float(C)
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A1"] = "Sample WHOLESALE list"
    wholesale["A2"] = "Pricing Effective March 18, 2026"
    wholesale["C4"] = "Finish Options"
    wholesale["C5"] = "Sample Sheen"
    wholesale["H5"] = float(PERCENT)
    wholesale["H5"].number_format = "0%"
    wholesale["H8"] = "Sample Maple"
    wholesale["I8"] = "Standard Finishing Cost"
    wholesale["A9"] = "Model #"
    wholesale["A10"] = "S-1"
    wholesale["B10"] = "Sample Bed"
    wholesale["G10"] = "Queen"
    wholesale["H10"] = float(A)
    wholesale["I10"] = float(B)
    wholesale["J10"] = "=H10+I10"
    wholesale["A12"] = "Example: Sample Bed"
    wholesale["H12"] = float(H)
    wholesale["A14"] = "Sample rail"
    wholesale["F14"] = float(P)
    path = _save(wb, tmp_path / "SC_2026_Pricelist_0326.xlsx")
    assert detect_basis(path, "Sunrise Cabinets") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-03-18"
    result = merge_builder_files([path], builder_name="Sunrise Cabinets", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert _money(A + B) in blob
    assert _money(A) not in blob
    assert _money(C) not in blob
    assert _money(H) not in blob
    assert f"Add {int(PERCENT * 100)}%" in blob
    assert "wholesale" not in blob.casefold()


def test_sunrise_retail_sheet_is_not_multiplied(tmp_path):
    wb = Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["A1"] = "Sample RETAIL list"
    retail["H3"] = "Sample Maple"
    retail["I3"] = "Standard Finishing Cost"
    retail["A4"] = "Model #"
    retail["A5"] = "S-1"
    retail["B5"] = "Sample Bed"
    retail["H5"] = float(A)
    retail["I5"] = float(B)
    retail["J5"] = "=H5+I5"
    path = _save(wb, tmp_path / "sunrise-retail.xlsx")
    assert detect_basis(path, "Sunrise Cabinets") == "retail"
    result = merge_builder_files([path], builder_name="Sunrise Cabinets", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    assert _money(A + B, 1.0) in _blob(result.rows)
    assert _money(A + B, 2.7) not in _blob(result.rows)


def test_builders_are_registered_with_dates_and_multiplier():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name, when in DATES.items():
        entry = builders[name]
        assert entry["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert entry["updated"] == "2026-12-09"
        assert entry["price_list_date"] == when
        assert "multiplier" not in entry
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / entry["pdf"]).is_file()


def test_pack_literals_do_not_match_workbook_cells():
    """Decimal look-alikes in this file are not numeric cells, hidden sheets included."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import ast

    import openpyxl

    cells: set[str] = set()

    def _add(value: object) -> None:
        if isinstance(value, bool) or value is None:
            return
        if isinstance(value, (int, float)):
            cells.add(format(Decimal(str(value)).normalize(), "f"))
        elif isinstance(value, str):
            cells.add(value.strip())

    for path in root.glob("*.xlsx"):
        for data_only in (True, False):
            wb = openpyxl.load_workbook(path, data_only=data_only)
            try:
                for name in wb.sheetnames:
                    for row in wb[name].iter_rows(values_only=True):
                        for value in row:
                            _add(value)
            finally:
                wb.close()
    tree = ast.parse(Path(__file__).read_text())
    decimals: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            decimals.update(re.findall(r"\d+\.\d+", node.value))
    leaked = sorted(token for token in decimals if token in cells or str(Decimal(token)) in cells)
    assert leaked == []


def test_pack_confirms_wholesale_and_row_counts():
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    for name, filename in PACK_FILES.items():
        path = root / filename
        assert detect_basis(path, name) == "wholesale"
        assert infer_for_viztech_files([path]).isoformat() == DATES[name]
        result = merge_builder_files([path], builder_name=name, multiplier=2.7)
        assert result.warnings == []
        sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
        assert sections[0] == "Price list"
        for index, row in enumerate(result.rows[:-1]):
            nxt = result.rows[index + 1]
            if row.kind not in (RowKind.SUBHEAD, RowKind.PROSE):
                continue
            if nxt.kind != RowKind.WIDE or nxt.cells[:1] not in (["Item"], ["Length"]):
                continue
            previous = None
            for earlier in reversed(result.rows[:index]):
                if earlier.kind in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK):
                    continue
                previous = earlier
                break
            assert previous is not None and previous.kind == RowKind.SECTION
        assert len(_wide(result.rows)) == PACK_ITEMS[name]
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows)
        assert not re.search(r"\$\d[\d,]*\.\d", blob)
        assert not re.search(
            r"\b(?:wholesale|dealers?|unfinished|markup|viztech|costs?|fax|portal)\b",
            blob,
            re.I,
        )


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    for name, filename in PACK_FILES.items():
        result = merge_builder_files([root / filename], builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / f"{slugify(name)}.pdf"
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-09",
            output_path=built,
            compact_first_page=False,
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / f"{slugify(name)}.pdf")
