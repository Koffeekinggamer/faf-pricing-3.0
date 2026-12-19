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
    SUNRISE_FINISH_HEADER,
    SUNRISE_OF_FINISHING_COST,
    merge_builder_files,
    pdf_build_options,
    normalize_builder_name,
    retail_from_amount,
    uses_compact_first_page,
)

# Exact strings the owner allowed to contain "cost". Nothing else may.
_COST_ALLOW = (SUNRISE_OF_FINISHING_COST, SUNRISE_FINISH_HEADER)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "efb087caf1ecc1bcabaccd052a6d41e3a96d75cb71999231fed43b63c023410f"
# Re-pinned for the day20261209 blank price-cell hook, then the day20261210 dispatch hook.
# Re-pinned again for the day20261212 dispatch hook only.
IMPORT_VIZTECH_BATCH_SHA256 = "8517064d1fe697288cfb470b98390c57e0ca18f78d6bf19f843894322eff7f35"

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
    "Spring Valley Woodshop": 338,
    "Star Tech Poly": 154,
    "Stone River Furniture": 505,
    "Stoney Acres Furniture": 273,
    "Sunrise Cabinets": 176,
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
    instructions["B4"] = "Sample markup rate"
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
    instructions["B4"] = "Sample markup rate"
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
    markup["A2"] = "Notice dated July 4, 2026"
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
    comfort["B8"] = "SG-1"
    comfort["C8"] = "Sample Glider"
    comfort["D8"] = "=VLOOKUP(B8,Master!$A$2:$F$4,3,FALSE())*markup"
    comfort["E8"] = "=VLOOKUP(B8,Master!$A$2:$F$4,4,FALSE())*markup"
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
    comfort["B8"] = "SG-1"
    comfort["C8"] = "Sample Glider"
    comfort["D8"] = "=VLOOKUP(B8,Master!$A$2:$F$4,3,FALSE())*markup"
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
    control["A7"] = "4/2/2026, rev 121526"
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
    assert infer_for_viztech_files([path]).isoformat() == "2026-12-15"
    result = merge_builder_files([path], builder_name="Stone River Furniture", multiplier=2.7)
    assert result.warnings == []
    rows = {row.cells[0]: row for row in _wide(result.rows)}
    assert rows["CH-1"].cells[2] == _money(F)
    assert rows["UP-1"].cells[2] == _money(G * ROW_FACTOR)
    assert _money(G) not in rows["UP-1"].cells


def test_stone_finish_rename_keeps_preface_as_notes(tmp_path):
    """A finish row renames columns. Preface and the wood header stay notes.

    A short line with no price after it is a note, not an empty section.
    """
    wb = Workbook()
    control = wb.active
    control.title = "Multiplier"
    control["A6"] = "Multiplier"
    control["B6"] = 1
    island = wb.create_sheet("Sample Island")
    island["A1"] = "Sample maple is the standard base on this sample collection"
    island["A2"] = "Specify a smooth face for the same sample amount"
    island["A3"] = "Item Number"
    island["B3"] = "Description"
    island["C3"] = "Dimensions"
    island["D3"] = "Sample maple base with sample walnut top"
    island["D4"] = "Tone A"
    island["E4"] = "Tone B"
    island["A5"] = "SI-1"
    island["B5"] = "Sample island"
    island["C5"] = "10 x 20"
    island["D5"] = '=IF(ISBLANK(H5),"",Multiplier*H5)'
    island["E5"] = '=IF(ISBLANK(I5),"",Multiplier*I5)'
    island["H5"] = float(F)
    island["I5"] = float(G)
    island["A6"] = "Sample group"
    island["A7"] = "SI-2"
    island["B7"] = "Sample cabinet"
    island["C7"] = "12 x 24"
    island["D7"] = '=IF(ISBLANK(H7),"",Multiplier*H7)'
    island["E7"] = '=IF(ISBLANK(I7),"",Multiplier*I7)'
    island["H7"] = float(E)
    island["I7"] = float(H)
    island["A8"] = "Sample hinge note"
    path = _save(wb, tmp_path / "SRF_2026_Pricelist_0826.xlsx")
    result = merge_builder_files([path], builder_name="Stone River Furniture", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "Sample maple is the standard base on this sample collection" in blob
    assert "Specify a smooth face for the same sample amount" in blob
    assert "Sample maple base with sample walnut top" in blob
    sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    assert "Sample Island · Sample hinge note" not in sections
    assert any(row.kind == RowKind.PROSE and row.cells == ["Sample hinge note"] for row in result.rows)
    assert any(section == "Sample Island · Sample group" for section in sections)
    priced = {row.cells[0]: row for row in _wide(result.rows)}
    assert priced["SI-1"].cells[-2:] == [_money(F), _money(G)]
    assert priced["SI-2"].cells[-2:] == [_money(E), _money(H)]
    header = next(row for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] == "Item")
    assert "Tone A" in header.cells
    assert "Tone B" in header.cells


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
    wholesale["A2"] = "Rates begin April 9, 2026"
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
    assert infer_for_viztech_files([path]).isoformat() == "2026-04-09"
    result = merge_builder_files([path], builder_name="Sunrise Cabinets", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert _money(A + B) in blob
    assert _money(B) in blob
    assert _money(A) not in blob
    assert _money(C) not in blob
    assert _money(H) not in blob
    assert f"Add {int(PERCENT * 100)}% {SUNRISE_OF_FINISHING_COST}" in blob
    assert SUNRISE_FINISH_HEADER in blob
    assert "wholesale" not in blob.casefold()


def test_sunrise_subtract_percent_renders_less(tmp_path):
    """A Subtract cell beside a percent is Less. A bare percent stays bare."""
    wb = Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["A1"] = "Sample RETAIL list"
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A1"] = "Sample WHOLESALE list"
    wholesale["C2"] = "Finish Options"
    wholesale["C3"] = "Sample glaze"
    wholesale["E3"] = "Subtract"
    wholesale["H3"] = float(PERCENT)
    wholesale["H3"].number_format = "0%"
    wholesale["A5"] = "Options"
    wholesale["A6"] = "Sample headboard option"
    wholesale["E6"] = "Subtract"
    wholesale["F6"] = float(PERCENT)
    wholesale["F6"].number_format = "0%"
    wholesale["A7"] = "Sample sheen option"
    wholesale["F7"] = float(PERCENT)
    wholesale["F7"].number_format = "0%"
    wholesale["A9"] = "Sample collection"
    path = _save(wb, tmp_path / "SC_2026_Pricelist_0326.xlsx")
    result = merge_builder_files([path], builder_name="Sunrise Cabinets", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert blob.count(f"Less {int(PERCENT * 100)}%") == 2
    assert blob.count(f"Less {int(PERCENT * 100)}% {SUNRISE_OF_FINISHING_COST}") == 1
    assert f"Add {int(PERCENT * 100)}%" not in blob
    assert f"| {int(PERCENT * 100)}%" in blob
    assert "Subtract" not in blob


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


def test_measurements_are_not_repriced():
    """A two-decimal measurement stays text. A bare amount is still retail."""
    assert customer_text('Span x 18.63" tall', 2.7) == 'Span x 18.63" tall'
    assert customer_text("Span 41.27 W clear", 2.7) == "Span 41.27 W clear"
    assert customer_text(f"{I} each", 2.7) == f"{_money(I)} each"


def test_finish_shop_note_is_dropped():
    assert customer_text("Our finish shop is a sample workshop", 2.7) == ""
    assert customer_text("Sample depth is 18 in", 2.7) == "Sample depth is 18 in"


def test_spring_row_keeps_its_own_header_when_the_next_header_shifts(tmp_path):
    """A row priced in an earlier header's columns is not slid under a later one."""
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SV-BED"
    master["B2"] = "Sample dresser"
    master["C2"] = float(D)
    master["E2"] = float(B)
    master["G2"] = float(H)
    master["A4"] = "SV-WINE"
    master["B4"] = "Sample server"
    master["E4"] = float(F)
    master["G4"] = float(G)
    sheet = wb.create_sheet("Sample Gardens")
    sheet["A3"] = "Bedroom"
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["D4"] = "Sample Elm"
    sheet["E4"] = "Sample Adder"
    sheet["A5"] = "SV-BED"
    sheet["B5"] = '=VLOOKUP($A5,Master!$A$2:$H$4,2,FALSE)'
    sheet["C5"] = '=VLOOKUP($A5,Master!$A$2:$H$4,3,FALSE)'
    sheet["D5"] = '=VLOOKUP($A5,Master!$A$2:$H$4,5,FALSE)'
    sheet["E5"] = '=VLOOKUP($A5,Master!$A$2:$H$4,7,FALSE)'
    sheet["A6"] = "Wine Server"
    sheet["A7"] = "Item #"
    sheet["B7"] = "Description"
    sheet["D7"] = "Sample Elm"
    sheet["E7"] = "Sample Cherry"
    # This row still prices the bedroom columns, including the oak column
    # the wine-server header left blank.
    sheet["A8"] = "SV-BED"
    sheet["B8"] = '=VLOOKUP($A8,Master!$A$2:$H$4,2,FALSE)'
    sheet["C8"] = '=VLOOKUP($A8,Master!$A$2:$H$4,3,FALSE)'
    sheet["D8"] = '=VLOOKUP($A8,Master!$A$2:$H$4,5,FALSE)'
    sheet["E8"] = '=VLOOKUP($A8,Master!$A$2:$H$4,7,FALSE)'
    sheet["A9"] = "SV-WINE"
    sheet["B9"] = '=VLOOKUP($A9,Master!$A$2:$H$4,2,FALSE)'
    sheet["D9"] = '=VLOOKUP($A9,Master!$A$2:$H$4,5,FALSE)'
    sheet["E9"] = '=VLOOKUP($A9,Master!$A$2:$H$4,7,FALSE)'
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    assert result.warnings == []
    beds = [row for row in result.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["SV-BED"]]
    assert len(beds) == 2
    assert all(row.cells[2:] == [_money(D), _money(B), _money(H)] for row in beds)
    wine = next(row for row in result.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["SV-WINE"])
    assert wine.cells[2:] == [_money(F), _money(G)]
    # Both bedroom rows stay ahead of the wine-server block, including the
    # row that sits under the shifted header in the sheet.
    wine_at = next(
        i
        for i, row in enumerate(result.rows)
        if row.kind == RowKind.SECTION and "Wine Server" in row.cells[0]
    )
    bed_at = [
        i
        for i, row in enumerate(result.rows)
        if row.kind == RowKind.WIDE and row.cells[:1] == ["SV-BED"]
    ]
    assert bed_at and all(i < wine_at for i in bed_at)


def test_sheet_code_yields_to_the_priced_master_row(tmp_path):
    """Description-keyed prices print the master row, even when the code is unique.

    A lookup keyed on the item column keeps the sheet code.
    """
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "OPT-A"
    master["B2"] = "Sample first shelf"
    master["C2"] = float(D)
    master["A3"] = "OPT-B"
    master["B3"] = "Sample glass shelf add"
    master["C3"] = float(E)
    master["A4"] = "OPT-D"
    master["B4"] = "Sample lone shelf"
    master["C4"] = float(H)
    sheet = wb.create_sheet("Sample Corner")
    sheet["A2"] = "Item #"
    sheet["B2"] = "Description"
    sheet["C2"] = "Sample Oak"
    sheet["A3"] = "OPT-A"
    sheet["B3"] = "=VLOOKUP($A3,Master!$A$2:$C$4,2,FALSE)"
    sheet["C3"] = "=VLOOKUP($A3,Master!$A$2:$C$4,3,FALSE)"
    sheet["A4"] = "OPT-A"
    sheet["B4"] = "Sample glass shelf add"
    sheet["C4"] = "=VLOOKUP($B4,Master!$B$3:$C$3,2,FALSE)"
    sheet["A5"] = "OPT-C"
    sheet["B5"] = "Sample lone shelf"
    sheet["C5"] = "=VLOOKUP($B5,Master!$B$4:$C$4,2,FALSE)"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    rows = [row for row in _wide(result.rows)]
    assert [row.cells[0] for row in rows] == ["OPT-A", "OPT-B", "OPT-D"]
    assert rows[0].cells[2] == _money(D)
    assert rows[1].cells[2] == _money(E)
    assert rows[2].cells[2] == _money(H)


def test_even_master_number_uses_the_previous_red_column(tmp_path):
    """A bare number in the markup column publishes the red column before it."""
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SV-SIDE"
    master["B2"] = "Sample sideboard"
    master["C2"] = float(D)
    master["D2"] = "=ROUND(C2*Instructions!$D$4,0)"
    master["E2"] = float(B)
    master["F2"] = float(H)
    sheet = wb.create_sheet("Sample Gardens")
    sheet["A3"] = "Item #"
    sheet["B3"] = "Description"
    sheet["C3"] = "Sample Oak"
    sheet["D3"] = "Sample Elm"
    sheet["A4"] = "SV-SIDE"
    sheet["B4"] = '=VLOOKUP($A4,Master!A:J,2,FALSE)'
    sheet["C4"] = '=VLOOKUP($A4,Master!A:J,4,FALSE)'
    sheet["D4"] = '=VLOOKUP($A4,Master!A:J,6,FALSE)'
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "SV-SIDE")
    assert row.cells[2:] == [_money(D), _money(B)]
    assert _money(H) not in _blob(result.rows)


def test_no_charge_cell_uses_the_master_number(tmp_path):
    """A no-charge sheet cell publishes the master number for that column."""
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "SV-1"
    master["B2"] = "Sample hutch"
    master["C2"] = float(D)
    master["D2"] = "=ROUND(C2*Instructions!$D$4,0)"
    master["E2"] = float(B)
    master["F2"] = "=ROUND(E2*Instructions!$D$4,0)"
    master["A3"] = "OPT-N"
    master["B3"] = "Sample panel"
    master["C3"] = "N" + "/C"
    master["D3"] = "=ROUND(C3*Instructions!$D$4,0)"
    master["E3"] = float(E)
    master["F3"] = "=ROUND(E3*Instructions!$D$4,0)"
    sheet = wb.create_sheet("Sample Gardens")
    sheet["A3"] = "Item #"
    sheet["B3"] = "Description"
    sheet["C3"] = "Sample Oak"
    sheet["D3"] = "Sample Elm"
    sheet["A4"] = "SV-1"
    sheet["B4"] = '=VLOOKUP($A4,Master!A:J,2,FALSE)'
    sheet["C4"] = '=VLOOKUP($A4,Master!A:J,4,FALSE)'
    sheet["D4"] = '=VLOOKUP($A4,Master!A:J,6,FALSE)'
    sheet["A5"] = "OPT-N"
    sheet["B5"] = "Sample panel"
    sheet["C5"] = "N" + "/C"
    sheet["D5"] = "N" + "/C"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "OPT-N")
    assert row.cells[2:] == ["$0", _money(E)]


def test_spring_deduct_rows_stay_priced_rows(tmp_path):
    from scripts.pdf_table_layout import _row_looks_like_header

    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "OPT-LESS"
    master["B2"] = "Sample shelves less"
    master["C2"] = -float(E)
    master["E2"] = -float(E)
    master["G2"] = -float(H)
    master["I2"] = -float(H)
    master["A3"] = "SV-1"
    master["B3"] = "Sample hutch"
    master["C3"] = float(D)
    master["E3"] = float(B)
    master["G3"] = float(F)
    master["I3"] = float(G)
    sheet = wb.create_sheet("Sample Mission")
    sheet["A2"] = "Item #"
    sheet["B2"] = "Description"
    sheet["C2"] = "Sample Oak"
    sheet["D2"] = "Sample Elm"
    sheet["E2"] = "Sample Cherry"
    sheet["F2"] = "Sample Walnut"
    for col, index in (("C", 3), ("D", 5), ("E", 7), ("F", 9)):
        sheet[f"{col}3"] = f"=VLOOKUP($A3,Master!$A$2:$J$3,{index},FALSE)"
        sheet[f"{col}4"] = f"=VLOOKUP($A4,Master!$A$2:$J$3,{index},FALSE)"
    sheet["A3"] = "OPT-LESS"
    sheet["B3"] = "Sample shelves less"
    sheet["A4"] = "SV-1"
    sheet["B4"] = "Sample hutch"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    rows = [row for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] not in {"Item", "Length"}]
    deduct = next(row for row in rows if row.cells[0] == "OPT-LESS")
    assert all(cell.startswith("-$") for cell in deduct.cells[2:])
    assert not _row_looks_like_header(deduct.cells)
    hutch = next(row for row in rows if row.cells[0] == "SV-1")
    assert hutch.cells[2] == _money(D)
    headers = [row.cells for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] == "Item"]
    assert headers
    assert all("Sample Oak" in header for header in headers)
    assert all(not any(cell.startswith("-$") for cell in header) for header in headers)


def test_spring_uncached_lookup_key_still_prices(tmp_path):
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "GL-1"
    master["B2"] = "Sample glass shelves"
    master["D2"] = float(D)
    sheet = wb.create_sheet("Sample Shaker")
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["A5"] = "GL-1"
    sheet["B5"] = "=VLOOKUP($A5,Master!$A$2:$H$3,2,FALSE)"
    sheet["C5"] = "=VLOOKUP($B5,Master!$B$2:$H$3,3,FALSE)"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    row = _wide(result.rows)[0]
    assert row.cells[0] == "GL-1"
    assert row.cells[1] == "Sample glass shelves"
    assert row.cells[2] == _money(D)


def test_catalog_visit_leadin_is_dropped_with_or_without_a_url():
    """Only the digital-photos catalog visit lead-in is meta, URL or no URL.

    A product note, a different visit sentence, and a website mention stay.
    """
    bare = "To view sample photos and a catalog, visit"
    linked = "To view sample photos and a catalog, visit example.com"
    assert customer_text(bare, 2.7) == bare
    assert customer_text(linked, 2.7) == linked
    kept = customer_text("Choice of sample knobs shown in a catalog", 2.7)
    assert kept == "Choice of sample knobs shown in a catalog"
    site = customer_text("Finish samples are listed on the studio website", 2.7)
    assert site == "Finish samples are listed on the studio website"


# Casefolded lead-in with the trailing colon removed. The sentence itself
# stays in the vendor pack, not in this file.
_CATALOG_LEADIN_SHA256 = "8720cbfb142e1cec42b61142e6d282b42e607260f20c26b3bc21bc8b0ba7bfa6"


def _normalize_catalog_leadin(text: str) -> str:
    collapsed = re.sub(r"\s+", " ", text).strip().casefold()
    return collapsed.rstrip(":").strip()


def test_catalog_visit_leadin_from_the_pack_is_dropped():
    """The digital-photos lead-in is dropped. The sentence is read from the pack."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import openpyxl

    found: list[str] = []
    for path in sorted(root.glob("*.xlsx")):
        wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in wb.sheetnames:
                for row in wb[name].iter_rows(values_only=True):
                    for value in row:
                        if not isinstance(value, str):
                            continue
                        digest = hashlib.sha256(
                            _normalize_catalog_leadin(value).encode()
                        ).hexdigest()
                        if digest == _CATALOG_LEADIN_SHA256:
                            found.append(value)
        finally:
            wb.close()
    assert found
    for text in found:
        assert customer_text(text, 2.7) == ""
        with_host = text.rstrip() + " sample.example"
        assert customer_text(with_host, 2.7) == ""


def test_dash_between_words_becomes_a_comma():
    assert customer_text("Sample knots\u2014marks stay", 2.7) == "Sample knots, marks stay"
    assert customer_text("Sample knots \u2013 marks stay", 2.7) == "Sample knots, marks stay"
    assert customer_text("Sample-code stays", 2.7) == "Sample-code stays"


def test_cross_wood_uncached_round_is_blank(tmp_path):
    """An uncached round of another wood is not a price. Own-wood rounds stay.

    Column 2 multiplies column 1 and has no cache. Columns 1, 3, and 4 are
    stored. A second row's first price only scales that row's own amount.
    """
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "LESS-1"
    master["B2"] = "Sample shelves less"
    master["C2"] = -float(E)
    master["D2"] = "=ROUND(C2/Instructions!$D$4,0)"
    master["E2"] = f"=ROUND(C2*{FACTOR},0)"
    master["F2"] = "=ROUND(E2/Instructions!$D$4,0)"
    master["G2"] = -float(H)
    master["H2"] = "=ROUND(G2/Instructions!$D$4,0)"
    master["I2"] = -float(P)
    master["J2"] = "=ROUND(I2/Instructions!$D$4,0)"
    master["A3"] = "LESS-2"
    master["B3"] = "Sample own shelf"
    master["C3"] = -float(B)
    master["D3"] = f"=ROUND(C3*{FACTOR},0)"
    master["E3"] = f"=ROUND(C3*{FACTOR},0)"
    master["F3"] = "=ROUND(E3/Instructions!$D$4,0)"
    master["G3"] = -float(H)
    master["H3"] = "=ROUND(G3/Instructions!$D$4,0)"
    master["I3"] = -float(P)
    master["J3"] = "=ROUND(I3/Instructions!$D$4,0)"
    sheet = wb.create_sheet("Sample Mission")
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["D4"] = "Sample Elm"
    sheet["E4"] = "Sample Cherry"
    sheet["F4"] = "Sample Walnut"
    for col, index in (("C", 4), ("D", 6), ("E", 8), ("F", 10)):
        sheet[f"{col}5"] = f"=VLOOKUP($A5,Master!$A$2:$J$3,{index},FALSE)"
        sheet[f"{col}6"] = f"=VLOOKUP($A6,Master!$A$2:$J$3,{index},FALSE)"
    sheet["A5"] = "LESS-1"
    sheet["B5"] = "Sample shelves less"
    sheet["A6"] = "LESS-2"
    sheet["B6"] = "Sample own shelf"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    rows = {row.cells[0]: row for row in _wide(result.rows)}
    copied = (E * FACTOR).quantize(Decimal("1"))
    own = (B * FACTOR).quantize(Decimal("1"))
    cross = rows["LESS-1"]
    assert cross.cells[2:] == [f"-{_money(E)}", "", f"-{_money(H)}", f"-{_money(P)}"]
    assert f"-{_money(copied)}" not in cross.cells
    assert f"Add {int((FACTOR - 1) * 100)}%" not in cross.cells
    scaled = rows["LESS-2"]
    assert scaled.cells[2] == f"-{_money(own)}"
    assert scaled.cells[3] == ""
    assert scaled.cells[4:] == [f"-{_money(H)}", f"-{_money(P)}"]


def _plant_cached_number(path: Path, coord: str, value: str) -> None:
    """Write a vendor cached formula result without recomputing the factor."""
    import zipfile
    from io import BytesIO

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


def test_cross_wood_cached_round_is_priced(tmp_path):
    """A vendor cache on a cross-wood round is the price. No cache stays blank."""
    wb = Workbook()
    instructions = wb.active
    instructions.title = "Instructions"
    instructions["A1"] = "Sample sheet is wholesale for this fixture"
    instructions["B4"] = "Sample markup rate"
    instructions["D4"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "LESS-C"
    master["B2"] = "Sample shelves less"
    master["C2"] = -float(E)
    master["E2"] = f"=ROUND(C2*{FACTOR},0)"
    master["G2"] = -float(H)
    master["A3"] = "LESS-U"
    master["B3"] = "Sample shelves plain"
    master["C3"] = -float(B)
    master["E3"] = f"=ROUND(C3*{FACTOR},0)"
    master["G3"] = -float(P)
    sheet = wb.create_sheet("Sample Mission")
    sheet["A4"] = "Item #"
    sheet["B4"] = "Description"
    sheet["C4"] = "Sample Oak"
    sheet["D4"] = "Sample Elm"
    sheet["E4"] = "Sample Cherry"
    for col, index in (("C", 3), ("D", 5), ("E", 7)):
        sheet[f"{col}5"] = f"=VLOOKUP($A5,Master!$A$2:$J$3,{index},FALSE)"
        sheet[f"{col}6"] = f"=VLOOKUP($A6,Master!$A$2:$J$3,{index},FALSE)"
    sheet["A5"] = "LESS-C"
    sheet["B5"] = "Sample shelves less"
    sheet["A6"] = "LESS-U"
    sheet["B6"] = "Sample shelves plain"
    path = _save(wb, tmp_path / "SVW_Pricelist_0426.xlsx")
    _plant_cached_number(path, "E2", format(-F, "f"))
    result = merge_builder_files([path], builder_name="Spring Valley Woodshop", multiplier=2.7)
    rows = {row.cells[0]: row for row in _wide(result.rows)}
    derived = (E * FACTOR).quantize(Decimal("1"))
    assert rows["LESS-C"].cells[2:] == [f"-{_money(E)}", f"-{_money(F)}", f"-{_money(H)}"]
    assert f"-{_money(derived)}" not in rows["LESS-C"].cells
    assert rows["LESS-U"].cells[2:] == [f"-{_money(B)}", "", f"-{_money(P)}"]


def test_star_hidden_rows_follow_the_master_key_and_heading(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    master = wb.create_sheet("Master")
    master["A2"] = "KEY-LONG"
    master["B2"] = "Sample firepit table"
    master["C2"] = float(C)
    master["A3"] = "KEY-FEAT"
    master["B3"] = "Includes a sample burner pan"
    master["C3"] = float(C)
    master["A4"] = "TRAY-1"
    master["B4"] = "Classic sample tray"
    master["C4"] = float(F)
    master["B6"] = "Hidden fasteners on sample seats only other notes available later"
    master["A7"] = "HF-1"
    master["B7"] = "Sample hidden fastener"
    master["C7"] = float(H)
    comfort = wb.create_sheet("Comfort Back")
    comfort["B2"] = "Item #"
    comfort["C2"] = "SAMPLE SETS"
    comfort["D2"] = "Standard Colors"
    comfort["A3"] = "TRAY-1"
    comfort["B3"] = "TRAY-1"
    comfort["C3"] = "Classic sample tray"
    comfort["D3"] = "=VLOOKUP(A3,Master!$A$2:$F$8,3,FALSE())*markup"
    comfort["A5"] = "Sample border note"
    comfort["B5"] = "Sample border note"
    classic = wb.create_sheet("Classic")
    classic["B2"] = "Item #"
    classic["C2"] = "Description"
    classic["D2"] = "Standard Colors"
    classic["A3"] = "KEY-LONG"
    classic["B3"] = "SHOW-1"
    classic["C3"] = "Sample firepit table"
    classic["D3"] = "=VLOOKUP(A3,Master!$A$2:$F$8,3,FALSE())*markup"
    classic["A4"] = "TRAY-1"
    classic["B4"] = "TRAY-1"
    classic["C4"] = "Classic sample tray"
    classic["D4"] = "=VLOOKUP(A4,Master!$A$2:$F$8,3,FALSE())*markup"
    path = _save(wb, tmp_path / "STP_2026_Pricelist_0926.xlsx")
    result = merge_builder_files([path], builder_name="Star Tech Poly", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert blob.count("SHOW-1") == 1
    assert "KEY-LONG" not in blob
    assert "Includes a sample burner pan" not in blob
    assert blob.count("Classic sample tray") == 1
    assert "Sample border note Sample border note" not in blob
    assert "Sample border note" in blob
    sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    assert any(section == "Hidden fasteners on sample seats" for section in sections)
    fastener = next(row for row in _wide(result.rows) if row.cells[0] == "HF-1")
    assert fastener.cells[2] == _money(H)
    tray_at = next(i for i, row in enumerate(result.rows) if "Classic sample tray" in row.cells)
    section = next(
        row.cells[0]
        for row in reversed(result.rows[:tray_at])
        if row.kind == RowKind.SECTION
    )
    assert "Classic" in section
    assert "Comfort" not in section


def test_builders_are_registered_with_dates_and_multiplier():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name, when in DATES.items():
        entry = builders[name]
        assert entry["pdf"] == f"sheets/{slugify(name)}.pdf"
        if name == "Sunrise Cabinets":
            assert entry["updated"] == "2026-12-19"
        else:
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
            r"\b(?:wholesale|dealers?|unfinished|markup|viztech|fax|portal)\b",
            blob,
            re.I,
        )
        scrubbed = blob
        for phrase in _COST_ALLOW:
            scrubbed = scrubbed.replace(phrase, " ")
        assert not re.search(r"\bcosts?\b", scrubbed, re.I)
        from scripts.pdf_table_layout import _row_looks_like_header

        for row in result.rows:
            if row.kind != RowKind.WIDE or not row.cells:
                continue
            if row.cells[0] in {"Item", "Length"}:
                continue
            assert not _row_looks_like_header(row.cells), row.cells
        assert not re.search(
            r"[xX×][ \t]*\$\d+|\$\d+(?:\.\d+)?[ \t]*[\"″”']|\$\d+(?:\.\d+)?[ \t]+[WDHLT]\b",
            blob,
        )
        assert "finish shop" not in blob.casefold()
        assert "ask for price" not in blob.casefold()


def test_day_pdfs_have_no_em_or_en_dash():
    import pdfplumber

    for name in BUILDERS:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        assert path.is_file()
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert "\u2013" not in text


def test_spring_item_code_is_not_printed_twice_with_different_prices():
    """One Spring Valley code does not carry two different price rows."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    result = merge_builder_files(
        [root / PACK_FILES["Spring Valley Woodshop"]],
        builder_name="Spring Valley Woodshop",
        multiplier=2.7,
    )
    assert result.warnings == []
    seen: dict[str, tuple[str, ...]] = {}
    for row in _wide(result.rows):
        code = row.cells[0].strip()
        if not code:
            continue
        prices = tuple(row.cells[2:])
        previous = seen.setdefault(code, prices)
        assert previous == prices, (code, previous, prices)
    import pdfplumber

    pdf_path = REPO_ROOT / "sheets" / f"{slugify('Spring Valley Woodshop')}.pdf"
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    for code, prices in seen.items():
        assert code in text
        for price in prices:
            if price:
                assert price in text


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
        # Sunrise Cabinets was rebuilt from the visible Retail sheet after
        # this day pack. The dedicated book script owns that PDF now.
        if name == "Sunrise Cabinets":
            continue
        result = merge_builder_files([root / filename], builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / f"{slugify(name)}.pdf"
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-09",
            output_path=built,
            compact_first_page=False,
            **pdf_build_options(name),
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / f"{slugify(name)}.pdf")
