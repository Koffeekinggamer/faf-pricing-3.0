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
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.viztech_day20261206 import (
    QUAD_M_DECOR_TITLE_COUNT,
    QUAD_M_TABLE_BANNER_COUNT,
    QUAD_M_UPGRADES_FONT_PT,
    QUAD_M_UPGRADES_LINE_COUNT,
    QUAD_M_WOOD_SPECIES_FONT_PT,
    QUAD_M_WOOD_SPECIES_LINE_COUNT,
    QUAD_PULL_NOTE_PREFIXES,
    quad_m_decor_title_count,
    _QF_YARDAGE_HDR,
    _demath_bold,
    _finish_map,
    is_wood_species_banner,
    _parse_rock_matrix,
    _rock_base_rows,
    _rock_entries,
    _rock_finish_rows,
    _resolve_amount,
    _rock_title,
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
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "5c96041a8909381c886f4763c79f0b6ecc78085a98869368d25fb3eae6b4bf80"
IMPORT_VIZTECH_BATCH_SHA256 = "76deb490023b9caac810d2d03af425b2ac3c7cfe3ad59e74d1220a049f61f6f7"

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
    assert customer_text(f"Add ${OPTION} per piece", 2.7) == "Add $11 per piece"
    assert customer_text("Add 9% to standard cost", 2.7) == "+9%"
    assert customer_text("Call the dealer for wholesale pricing", 2.7) == ""
    assert customer_text("ph: 555-0148", 2.7) == ""
    assert customer_text("King board sample only", 2.7) == "King board sample only"
    assert customer_text("Sample cushion, Stat.", 2.7) == "Sample cushion, Stat."
    assert customer_text("King board sample only.", 2.7) == "King board sample only"
    assert "unfinished" not in customer_text("2024 Unfinished Price List Sample Ridge", 2.7).casefold()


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
    bed = wb.create_sheet("Sample Mission Group")
    bed["A1"] = "Item #"
    bed["B1"] = "Sample Mission Group"
    bed["C1"] = "Size"
    bed["D1"] = "Sample Oak"
    bed["E1"] = "Sample Walnut"
    bed["A2"] = "B-910"
    bed["B2"] = "Sample board only"
    bed["C2"] = "28H"
    bed["D2"] = "=ROUND(AA12*(MARKUP!$A$1),0)"
    bed["E2"] = "=ROUND(AB12*(MARKUP!$A$1),0)"
    bed["AA12"] = float(OAK)
    bed["AB12"] = float(WALNUT)
    bed["B3"] = "Specify if you want sample door option"
    _save(wb, path)


def test_prestige_uses_each_wood_source_only_when_markup_is_one(tmp_path):
    path = tmp_path / "prestige-furniture__PF_2026_Pricelist_112326.xlsx"
    _prestige(path, 1)
    assert detect_basis(path, "Prestige Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Prestige Furniture", multiplier=2.7)
    assert result.warnings == []
    items = _wide(result.rows)
    assert len(items) == 1
    assert items[0].cells[0] == "B-910"
    assert items[0].cells[1] == "Sample board only (specify if you want sample door option)"
    assert not items[0].cells[1].endswith("only.")
    assert items[0].cells[-2:] == ["$47", "$64"]
    assert not any(row.cells[0].casefold().startswith("specify if you want") for row in result.rows)
    header = next(row.cells for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] == "Item")
    assert "Sample Walnut" in header[-1]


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
    sheet["A1"] = "Wood Species: Sample Aspen"
    sheet["A3"] = "ITEM#"
    sheet["B3"] = "DESCRIPTION"
    sheet["C3"] = "W"
    sheet["D3"] = "L"
    sheet["E3"] = "H"
    sheet["F2"] = "Sample Octagon"
    sheet["F3"] = "PRICE"
    sheet["G2"] = "Straight Sample"
    sheet["H3"] = "ITEM#"
    sheet["A4"] = "RM-901"
    sheet["B4"] = "Sample Twin"
    sheet["C4"] = "45"
    sheet["F4"] = "=AA14*Markup!$B$12"
    sheet["G4"] = "=AB14*Markup!$B$12"
    sheet["H4"] = "RM-901"
    sheet["AA14"] = float(OAK)
    sheet["AB14"] = "=AA14+AA20"
    sheet["AA20"] = float(WALNUT)
    sheet["A5"] = "RM-921"
    sheet["B5"] = "Sample Deluxe"
    sheet["F5"] = "=AA15*Markup!$B$12"
    sheet["G5"] = "=AB15*Markup!$B$12"
    sheet["H5"] = "RM-921"
    sheet["AA15"] = float(MAPLE)
    sheet["AB15"] = float(WALNUT)
    sheet["B6"] = "Optional lights in sample cabinet"
    sheet["F6"] = float(BASE)
    lamps = wb.create_sheet("Lamps")
    lamps["A1"] = "Wood Species: Sample Aspen"
    lamps["A2"] = "Sample antler pull"
    lamps["F2"] = float(FINISH)
    lamps["A3"] = "Sample Antler Lamps"
    lamps["A4"] = "Description"
    lamps["B4"] = "Moose Sample"
    lamps["A5"] = "Sample floor lamp"
    lamps["B5"] = f"${BASE}-${OAK}"
    lamps["A7"] = "Sample Burl Tables"
    lamps["A8"] = "Burl top"
    lamps["B8"] = f"${SLIVER}-${SLIVER}"
    path = tmp_path / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Quad M Rustics") == "wholesale"
    result = merge_builder_files([path], builder_name="Quad M Rustics", multiplier=2.7)
    items = {row.cells[0]: row.cells for row in _wide(result.rows)}
    assert items["RM-901"][3:] == ["$47", ""]
    assert items["RM-921"][-2:] == ["$84", "$64"]
    header = next(row.cells for row in result.rows if row.kind == RowKind.WIDE and "Sample Octagon" in row.cells)
    assert "Straight Sample" in header
    joined = " ".join(_demath_bold(" ".join(map(str, row.cells))) for row in result.rows)
    assert f"${retail_from_amount(OAK + WALNUT, 2.7):,}" not in joined
    assert joined.count("Wood Species: Sample Aspen") == 2
    assert f"Optional lights in sample cabinet: ${retail_from_amount(BASE, 2.7)}" in joined
    # Estimate ranges are not a finished price, so the whole block stays out.
    assert f"${retail_from_amount(BASE, 2.7)} - ${retail_from_amount(OAK, 2.7)}" not in joined
    assert "Sample Antler Lamps" not in joined
    assert "Moose Sample" not in joined
    assert "Sample floor lamp" not in joined
    assert f"Sample antler pull: ${retail_from_amount(FINISH, 2.7)}" in joined
    assert "burl" not in joined.casefold()
    assert "$1" not in joined


def test_quad_keeps_a_merged_price_column_and_a_side_note_on_that_table(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Markup"
    mark["B12"] = 1
    sheet = wb.create_sheet("RM-100")
    sheet["B4"] = "Sample Prior"
    sheet.merge_cells("G4:G5")
    sheet["G4"] = "WITH SAMPLE RAIL"
    sheet["A5"] = "ITEM#"
    sheet["B5"] = "DESCRIPTION"
    sheet["F5"] = "PRICE"
    sheet["A6"] = "RM-441"
    sheet["B6"] = "Sample Bed"
    sheet["F6"] = "=AA61*Markup!$B$12"
    sheet["G6"] = "=AB61*Markup!$B$12"
    sheet["AA61"] = float(OAK)
    sheet["AB61"] = float(MAPLE)
    sheet["A8"] = "ITEM#"
    sheet["B8"] = "DESCRIPTION"
    sheet["F8"] = "PRICE"
    sheet["A9"] = "CC-441"
    sheet["B9"] = "Sample Rail"
    sheet["F9"] = "=AA62*Markup!$B$12"
    sheet["AA62"] = float(BASE)
    sheet["B10"] = "Sample Footboard"
    sheet["F10"] = "kept with order"
    sheet["A11"] = "ITEM#"
    sheet["B11"] = "DESCRIPTION"
    sheet["F11"] = "PRICE"
    sheet["A12"] = "NX-12"
    sheet["B12"] = "Sample Stand"
    sheet["F12"] = "=AA63*Markup!$B$12"
    sheet["AA63"] = float(FINISH)
    sheet["B14"] = "SAMPLE HARBOR COLLECTION"
    sheet["A15"] = "Sample top with a live rim"
    sheet["F15"] = "Oak"
    sheet["G15"] = "Hazel"
    sheet["H15"] = "Birch"
    sheet["A16"] = "ITEM#"
    sheet["B16"] = "DESCRIPTION"
    sheet["F16"] = "PRICE"
    sheet["A17"] = "RX-17"
    sheet["B17"] = "Sample Table"
    sheet["F17"] = "=AA64*Markup!$B$12"
    sheet["AA64"] = float(OPTION)
    lamps = wb.create_sheet("Lamps")
    lamps["A3"] = "ITEM#"
    lamps["B3"] = "DESCRIPTION"
    lamps["F3"] = "PRICE"
    lamps["A4"] = "L-10"
    lamps["B4"] = "Sample lamp"
    lamps["F4"] = "=AA65*Markup!$B$12"
    lamps["AA65"] = float(BASE)
    lamps["B5"] = "Shades sold as extras"
    lamps["B6"] = "SHADE BOARD"
    lamps["A7"] = "ITEM#"
    lamps["B7"] = "DESCRIPTION"
    lamps["F7"] = "PRICE"
    lamps["A8"] = "S-10"
    lamps["B8"] = "Sample shade"
    lamps["F8"] = "=AA66*Markup!$B$12"
    lamps["AA66"] = float(SLIVER)
    path = tmp_path / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quad M Rustics", multiplier=2.7)
    header = next(row.cells for row in result.rows if row.kind == RowKind.WIDE and "RM-441" in " ".join(result.rows[result.rows.index(row) + 1].cells))
    squashed = header[-1].replace("\n", "").replace("-", "")
    assert squashed.replace(" ", "") == "WithSampleRail"
    bed = next(row.cells for row in result.rows if row.cells[:1] == ["RM-441"])
    assert bed[-2:] == [f"${retail_from_amount(OAK, 2.7)}", f"${retail_from_amount(MAPLE, 2.7)}"]
    note_at = next(
        i
        for i, row in enumerate(result.rows)
        if row.kind == RowKind.WIDE and "Sample Footboard: kept with order" in row.cells
    )
    stand_at = next(i for i, row in enumerate(result.rows) if row.cells[:1] == ["NX-12"])
    assert note_at < stand_at
    assert not any(
        row.kind == RowKind.SUBHEAD and "Sample Footboard" in " ".join(row.cells) for row in result.rows
    )
    section_at = next(
        i for i, row in enumerate(result.rows) if row.kind == RowKind.SECTION and "HARBOR" in row.cells[0]
    )
    assert result.rows[section_at + 1].kind == RowKind.PROSE
    assert "live rim" in result.rows[section_at + 1].cells[0]
    assert result.rows[section_at + 2].kind == RowKind.WIDE
    shade_at = next(i for i, row in enumerate(result.rows) if row.cells[:1] == ["S-10"])
    extra_at = next(
        i
        for i, row in enumerate(result.rows)
        if row.kind == RowKind.PROSE and "Shades sold as extras" in row.cells[0]
    )
    assert extra_at < shade_at
    assert result.rows[extra_at + 1].kind == RowKind.SECTION
    assert result.rows[extra_at + 1].cells == ["SHADE BOARD"]
    assert not any(
        row.kind == RowKind.WIDE and "Shades sold as extras" in row.cells for row in result.rows
    )


def test_quad_pull_note_before_the_next_collection_is_prefixed(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Markup"
    mark["B12"] = 1
    sheet = wb.create_sheet("RM-100")
    sheet["A1"] = "SAMPLE COUNTRY CLASSIC COLLECTION"
    sheet["A2"] = "ITEM#"
    sheet["B2"] = "DESCRIPTION"
    sheet["F2"] = "PRICE"
    sheet["A3"] = "CC-9"
    sheet["B3"] = "Sample night"
    sheet["F3"] = "=AA79*Markup!$B$12"
    sheet["AA79"] = float(BASE)
    sheet["A4"] = "Sample twig pull add $6.23 each"
    sheet["A5"] = "SAMPLE GRAND TETON COLLECTION"
    sheet["A6"] = "ITEM#"
    sheet["B6"] = "DESCRIPTION"
    sheet["F6"] = "PRICE"
    sheet["A7"] = "GT-9"
    sheet["B7"] = "Sample bed"
    sheet["F7"] = "=AA80*Markup!$B$12"
    sheet["AA80"] = float(FINISH)
    path = tmp_path / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quad M Rustics", multiplier=2.7)
    note = next(
        row
        for row in result.rows
        if row.kind == RowKind.PROSE and "twig pull" in row.cells[0]
    )
    assert note.cells[0].startswith("Sample Country Classic:")
    teton = next(i for i, row in enumerate(result.rows) if row.kind == RowKind.SECTION and "GRAND TETON" in row.cells[0])
    assert result.rows.index(note) < teton


def test_quad_pull_note_is_retailed_once_and_groups_keep_their_own_banner(tmp_path):
    """A dollar already converted to retail must not be converted again.

    Look-alike $6.23 retails to ceil(6.23 x 2.7) = 17. Applying 2.7 a second
    time would print 46. The note is a line under its table, and the next
    group title replaces the collection banner.
    """
    wb = Workbook()
    mark = wb.active
    mark.title = "Markup"
    mark["B12"] = 1
    sheet = wb.create_sheet("RM-100")
    sheet["A1"] = "SAMPLE WICK COLLECTION"
    sheet["A2"] = "ITEM#"
    sheet["B2"] = "DESCRIPTION"
    sheet["F2"] = "PRICE"
    sheet["A3"] = "QL-3"
    sheet["B3"] = "Sample cot"
    sheet["F3"] = "=AA70*Markup!$B$12"
    sheet["AA70"] = float(BASE)
    sheet["A4"] = "Sample latch pull add $6.23 each"
    sheet["A5"] = "SAMPLE GLOBE"
    sheet["A6"] = "ITEM#"
    sheet["B6"] = "DESCRIPTION"
    sheet["F6"] = "PRICE"
    sheet["A7"] = "QL-4"
    sheet["B7"] = "Sample globe"
    sheet["F7"] = "=AA71*Markup!$B$12"
    sheet["AA71"] = float(FINISH)
    sheet["A9"] = "SAMPLE BASES"
    sheet["A10"] = "4400 Series"
    sheet["A11"] = "ITEM#"
    sheet["B11"] = "DESCRIPTION"
    sheet["C11"] = "W"
    sheet["D11"] = "D"
    sheet["E11"] = "H"
    sheet["F11"] = "Cap Size"
    sheet["G11"] = "PRICE"
    sheet["A12"] = "QB-3"
    sheet["B12"] = "Sample base"
    sheet["C12"] = '9"'
    sheet["D12"] = '3"'
    sheet["E12"] = '9"'
    sheet["F12"] = '9" x 3"'
    sheet["G12"] = "=AA72*Markup!$B$12"
    sheet["AA72"] = float(OPTION)
    path = tmp_path / "quad-m-rustics__QMW_2026_Pricelist_0426.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quad M Rustics", multiplier=2.7)
    once = retail_from_amount(Decimal("6.23"), 2.7)
    twice = retail_from_amount(once, 2.7)
    assert once == 17
    assert twice == 46
    note = next(
        row for row in result.rows if row.kind == RowKind.PROSE and "latch pull" in row.cells[0]
    )
    assert note.cells == [f"Sample latch pull add ${once} each"]
    assert f"${twice}" not in note.cells[0]
    assert not any(row.kind == RowKind.WIDE and "latch pull" in " ".join(row.cells) for row in result.rows)
    current = None
    banners = {}
    for row in result.rows:
        if row.kind == RowKind.SECTION:
            current = row.cells[0]
        elif row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            banners.setdefault("last", current)
        if row.cells[:1] == ["QL-4"]:
            banners["globe"] = current
        if row.cells[:1] == ["QB-3"]:
            banners["base"] = current
    assert banners["globe"] == "SAMPLE GLOBE"
    assert banners["base"] == "SAMPLE BASES - 4400 Series"
    base = next(row.cells for row in result.rows if row.cells[:1] == ["QB-3"])
    assert '9" x 3"' in base
    header = next(
        row.cells
        for row in result.rows
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"] and "Cap Size" in row.cells
    )
    assert header.index("Cap Size") < header.index("Price")


def test_quality_pillow_heading_stays_on_its_table(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 0
    mark["D28"] = 0
    wholesale = wb.create_sheet("Wholesale")
    wholesale["B1"] = "Size"
    wholesale["E1"] = "Price"
    wholesale["A2"] = "Sample Pillow with Welt"
    wholesale["A3"] = "P-9"
    wholesale["B3"] = '9"'
    wholesale["E3"] = float(BASE)
    path = tmp_path / "quality-fabrications__QF-Price-List_June2026.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quality Fabrications", multiplier=2.7)
    heading = next(i for i, row in enumerate(result.rows) if row.cells == ["Sample Pillow with Welt"])
    assert result.rows[heading].kind == RowKind.SECTION
    assert result.rows[heading + 1].kind == RowKind.WIDE
    assert result.rows[heading + 1].cells[0] == "Description"
    assert any(row.cells[:1] == ["P-9"] for row in result.rows)


def test_quality_keeps_percent_notes_and_does_not_copy_a_wood(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 0
    mark["D28"] = 0
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A3"] = "900 SERIES"
    wholesale["B3"] = "D"
    wholesale["C3"] = "W"
    wholesale["D3"] = "H"
    wholesale["E3"] = "Sample Oak"
    wholesale["F3"] = "Sample Cherry"
    wholesale["A4"] = "Sample Side Table"
    wholesale["B4"] = '19"'
    wholesale["C4"] = '17"'
    wholesale["D4"] = '19"'
    wholesale["E4"] = "=ROUND(AA14*(1+'Mark Up!'!$D$25),0)"
    wholesale["F4"] = "=ROUND(AB14*(1+'Mark Up!'!$D$25),0)"
    wholesale["AA14"] = float(OAK)
    wholesale["AB14"] = float(WALNUT)
    wholesale["A5"] = "Sample Walnut use Sample Oak price + 9%"
    wholesale["A7"] = "Sample pair covers"
    wholesale["E7"] = "Price"
    wholesale["A8"] = "Sample pair order"
    wholesale["B8"] = '19"'
    wholesale["C8"] = '17"'
    wholesale["D8"] = '19"'
    wholesale["E8"] = "=ROUND(AA18*(1+'Mark Up!'!$D$25),0)"
    wholesale["J8"] = "99 yds"
    wholesale["AA18"] = float(OAK)
    custom = wb.create_sheet("Customization")
    custom["A1"] = "Sample option notes"
    custom["A2"] = f"Sample tone finish - Add ${OPTION} per piece"
    custom["A3"] = "Sample Elm use Sample Maple price"
    custom["A10"] = "Down sizing sample width"
    custom["A11"] = "Add 9% to standard cost"
    custom["E10"] = "Sample leg height"
    path = tmp_path / "quality-fabrications__QF-Price-List_June2026.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Quality Fabrications") == "wholesale"
    result = merge_builder_files([path], builder_name="Quality Fabrications", multiplier=2.7)
    items = _wide(result.rows)
    assert len(items) == 2
    assert items[0].cells[0] == "Sample Side Table"
    assert items[0].cells[-2:] == ["$47", "$64"]
    assert items[1].cells[0] == "Sample pair order"
    assert "19\"" in items[1].cells
    assert "99 yds" in items[1].cells
    assert items[1].cells[items[1].cells.index("99 yds") - 1] == "$47"
    prose_rows = [row.cells[0] for row in result.rows if row.kind in {RowKind.PROSE, RowKind.SUBHEAD}]
    prose = " ".join(prose_rows)
    assert "use Sample Oak price" not in prose
    assert "use Sample Maple price" not in prose
    assert "Add $11 per piece" in prose
    assert "$70" not in prose
    assert prose_rows.index("+9%") < prose_rows.index("Sample leg height")


def test_quality_sectionals_keep_repeated_upcharges_and_break_long_headers(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 0
    mark["D28"] = 0
    wholesale = wb.create_sheet("Wholesale")
    wholesale["B2"] = "D"
    wholesale["C2"] = "W"
    wholesale["D2"] = "H"
    wholesale["F2"] = "Superfabricword"
    wholesale["G2"] = "Sample Premium Cloth"
    wholesale["H2"] = "Yardage"
    wholesale["A3"] = "Sample sofa"
    wholesale["B3"] = '19"'
    wholesale["C3"] = '17"'
    wholesale["D3"] = '19"'
    wholesale["F3"] = float(OAK)
    wholesale["G3"] = float(MAPLE)
    wholesale["H3"] = "14 yds"
    wholesale["B4"] = "D"
    wholesale["C4"] = "W"
    wholesale["D4"] = "W"
    wholesale["E4"] = "H"
    wholesale["A5"] = "Sample left sofa"
    wholesale["B5"] = '19"'
    wholesale["C5"] = '17"'
    wholesale["D5"] = '40"'
    wholesale["E5"] = '20"'
    wholesale["F5"] = float(WALNUT)
    wholesale["G5"] = float(MAPLE)
    wholesale["H5"] = "14 yds"
    wholesale["A6"] = "Sample right sofa"
    wholesale["B6"] = '19"'
    wholesale["C6"] = '17"'
    wholesale["D6"] = '40"'
    wholesale["E6"] = '20"'
    wholesale["F6"] = float(WALNUT)
    wholesale["G6"] = float(MAPLE)
    wholesale["H6"] = "14 yds"
    wholesale["A8"] = "Wall sample"
    wholesale["B8"] = "Add"
    wholesale["C8"] = float(OPTION)
    wholesale["D8"] = "per place"
    wholesale["G8"] = "Foot bin - Add"
    wholesale["H8"] = float(BASE)
    path = tmp_path / "quality-fabrications__QF-Price-List_June2026.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quality Fabrications", multiplier=2.7)
    sectionals = [row for row in result.rows if row.kind == RowKind.WIDE and "sofa" in row.cells[0].casefold()]
    assert [row.cells[0] for row in sectionals] == ["Sample sofa", "Sample left sofa", "Sample right sofa"]
    money = f"${retail_from_amount(WALNUT, 2.7)}"
    assert all(money in row.cells and "14 yds" in row.cells for row in sectionals[1:])
    header = next(row.cells for row in result.rows if row.kind == RowKind.WIDE and row.cells[:5] == ["Description", "D", "W", "W", "H"])
    # A single long word stays whole. A spaced name breaks on spaces, not letters.
    assert any(cell == "Superfabricword" for cell in header)
    premium = next(cell for cell in header if "Premium" in cell)
    assert "Premium" in premium
    assert not re.search(r"[A-Za-z]-\n[A-Za-z]", premium)
    assert "\n" in premium
    lines = [row.cells[0] for row in result.rows if row.kind == RowKind.PROSE]
    assert f"Wall sample Add: ${retail_from_amount(OPTION, 2.7)} per place" in lines
    assert f"Foot bin - Add: ${retail_from_amount(BASE, 2.7)}" in lines
    assert not any(line.casefold().startswith("per place") for line in lines)


def test_quality_customization_blocks_keep_their_own_headings(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Mark Up!"
    mark["D25"] = 0
    mark["D28"] = 0
    custom = wb.create_sheet("Customization")
    custom.merge_cells("A1:F1")
    custom["A1"] = "Sample Room Options Information"
    custom["A2"] = "Sample Depth"
    custom["B2"] = "N/A"
    custom["A3"] = f"Sample two tone - Add ${OPTION} per piece"
    custom["A4"] = "Sample includes line"
    custom["A5"] = "  & 9100 Series"
    custom["A6"] = "Sample Height on Cases"
    custom["A7"] = "Add per span"
    custom["B7"] = float(BASE)
    custom["A8"] = "Adding Sample Racks"
    custom["D8"] = "Add per bin"
    custom["E8"] = float(OPTION)
    path = tmp_path / "quality-fabrications__QF-Price-List_June2026.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Quality Fabrications", multiplier=2.7)
    rows = [(row.kind, " ".join(row.cells)) for row in result.rows]
    assert (RowKind.SUBHEAD, "Sample Room Options Information") in rows
    depth = next(i for i, (kind, text) in enumerate(rows) if text == "Sample Depth: N/A")
    assert rows[depth][0] == RowKind.PROSE
    tone = next(i for i, (_kind, text) in enumerate(rows) if text.startswith("Sample two tone"))
    assert rows[tone - 1][1] != "Sample Depth"
    assert rows[tone][0] == RowKind.PROSE
    assert not any(text == "& 9100 Series" or text == "9100 Series" for _kind, text in rows)
    assert any("Sample includes line & 9100 Series" in text for _kind, text in rows)
    rack = next(i for i, (kind, text) in enumerate(rows) if kind == RowKind.SUBHEAD and text == "Adding Sample Racks")
    assert rows[rack + 1] == (RowKind.PROSE, f"${retail_from_amount(OPTION, 2.7)} per bin")
    height = next(i for i, (_kind, text) in enumerate(rows) if "Sample Height on Cases" in text)
    assert "Adding Sample Racks" not in rows[height][1]
    assert rack > height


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
        ["2024 Unfinished Price List Sample Murphy Beds"],
        ["*sample mattress note*"],
        [None, None, None, "Sample Oak", "Sample Maple"],
        ["Item", "Description", "Dimensions", "Sample Cherry", "Sample Quartered"],
        ["SAMPLE GLEN GROUP"],
        ["GLX-K", "King", "44h", float(OAK), float(WALNUT)],
        ["GLX-Q", "Queen", "44h", float(MAPLE), None],
        [None, None, None, "Sample Oak", "Sample Maple"],
        ["SAMPLE CONCORD GROUP"],
        ["CX-K-MM", "King", "44h", float(MAPLE), None],
        ["Finishing cost @ sample shop"],
        ["KING", f"${FINISH} cat.1"],
        ["QUEEN", f"${QUEEN_FINISH} cat.1"],
    ]
    finish = _finish_map(rows)
    assert finish["king"] == FINISH
    assert finish["queen"] == QUEEN_FINISH
    parsed = _parse_rock_matrix(rows, 2.7, finish)
    items = {row.cells[0]: row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] != "Item"}
    assert items["GLX-K"][-2:] == ["$69", "$85"]
    assert items["GLX-Q"][-2:] == ["$95", ""]
    assert items["CX-K-MM"][-2:] == ["$106", ""]
    assert items["GLX-K"][-1] != items["GLX-K"][-2]
    blob = " ".join(cell for row in parsed for cell in row.cells)
    assert "unfinished" not in blob.casefold()
    assert "cost" not in blob.casefold()
    assert "cat.1" not in blob.casefold()


def test_rock_collection_without_a_finish_schedule_is_not_priced():
    rows = [
        ["2024 Unfinished Price List Sample Ridge"],
        ["Item", "Description", "Dimensions", "Sample Cherry"],
        ["YX-9", "King", "82", float(OAK)],
    ]
    assert _finish_map(rows) == {}
    assert _parse_rock_matrix(rows, 2.7, {}) == []


def test_rock_file_without_finish_keeps_a_section_and_a_warning(tmp_path):
    wb = Workbook()
    mark = wb.active
    mark.title = "Sample Ridge Markup"
    mark["A1"] = "Markup"
    mark["A2"] = 0
    product = wb.create_sheet("Sample Ridge")
    product["A1"] = "2024 Unfinished Price List Sample Ridge"
    product["A2"] = "Item"
    product["B2"] = "Description"
    product["C2"] = "Dimensions"
    product["D2"] = "Sample Cherry"
    product["A3"] = "YX-9"
    product["B3"] = "King"
    product["D3"] = float(OAK)
    path = tmp_path / "rock-country-furniture__2026_Pricelist_Yukon.xlsx"
    _save(wb, path)
    assert detect_basis(path, "Rock Country Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Rock Country Furniture", multiplier=2.7)
    assert result.rows == []
    assert any("unfinished only" in warning for warning in result.warnings)
    assert not any("No finished prices are listed" in warning for warning in result.warnings)


def test_rock_uses_the_visible_markup_finish(tmp_path):
    wb = Workbook()
    hidden = wb.active
    hidden.title = "Sample Ridge"
    hidden.sheet_state = "hidden"
    hidden["A1"] = "2024 Unfinished Price List Sample Ridge"
    hidden["A2"] = "Item"
    hidden["B2"] = "Description"
    hidden["C2"] = "Dimensions"
    hidden["D2"] = "Sample Oak"
    hidden["A3"] = "GLX-K"
    hidden["B3"] = "King"
    hidden["D3"] = float(OAK)
    hidden["A8"] = "Finishing cost @ sample shop"
    hidden["A9"] = "KING"
    hidden["B9"] = f"${QUEEN_FINISH} cat.1"
    mark = wb.create_sheet("Sample Ridge Markup")
    mark["A1"] = "Markup"
    mark["A2"] = 0
    mark["A3"] = "GLX-K"
    mark["B3"] = "King"
    mark["D3"] = float(MAPLE)
    mark["A8"] = "Finishing cost @ sample shop"
    mark["A9"] = "KING"
    mark["B9"] = f"${FINISH} cat.1"
    path = tmp_path / "rock-country-furniture__2026_Pricelist_Sample.xlsx"
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Rock Country Furniture", multiplier=2.7)
    items = {row.cells[0]: row.cells for row in _wide(result.rows)}
    assert items["GLX-K"][-1] == f"${retail_from_amount(OAK + FINISH, 2.7):,}"


def test_rainbow_pack_is_older_than_the_live_list_and_publishes_nothing(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sample Night"
    ws["A1"] = "sample note for the skip path"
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


def _positive_cell(row: list, index: int) -> bool:
    if index >= len(row):
        return False
    cell = row[index]
    return isinstance(cell, (int, float)) and not isinstance(cell, bool) and cell > 0


def _size_from_row(row: list) -> str:
    text = str(row[1] or "").casefold() if len(row) > 1 else ""
    if "king" in text:
        return "king"
    return ""


def _labels_above_item(path: Path) -> set[str]:
    from openpyxl import load_workbook

    found: set[str] = set()
    wb = load_workbook(path, data_only=False)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            for cells in ws.iter_rows(min_row=2, max_row=min(ws.max_row or 1, 80), max_col=10):
                if not any(
                    isinstance(cell.value, str) and cell.value.strip().casefold().replace(" ", "") == "item#"
                    for cell in cells
                ):
                    continue
                if cells[0].column != 1:
                    continue
                above = list(
                    ws.iter_rows(
                        min_row=cells[0].row - 1,
                        max_row=cells[0].row - 1,
                        max_col=cells[-1].column,
                    )
                )[0]
                code = above[0].value if above else ""
                desc = above[1].value if len(above) > 1 else ""
                blob = f"{code or ''} {desc or ''}".casefold()
                if "wood species" not in blob and str(desc or "").strip():
                    continue
                for cell, item_cell in zip(above, cells):
                    item_text = item_cell.value.strip() if isinstance(item_cell.value, str) else ""
                    if item_text.casefold() != "price":
                        continue
                    text = cell.value.strip() if isinstance(cell.value, str) else ""
                    if (
                        not text
                        or text.startswith("=")
                        or text.casefold() in {"price", "item#", "item #", "description"}
                        or len(text) >= 48
                        or "$" in text
                        or customer_text(text, 2.7) != text
                    ):
                        continue
                    has_amount = False
                    for offset in range(1, 16):
                        value = ws.cell(cells[0].row + offset, cell.column).value
                        if isinstance(value, str) and value.strip().casefold().replace(" ", "") == "item#":
                            break
                        if _resolve_amount(ws, value) is not None:
                            has_amount = True
                            break
                    if has_amount:
                        found.add(text)
    finally:
        wb.close()
    return found


def _assert_pack_layout(cells: set[str], prestige, expected: dict) -> None:
    notes = [cell for cell in cells if "specify if you want" in cell.casefold()]
    assert notes
    for note in notes:
        folded = note.casefold()
        assert any(
            folded in " ".join(row.cells).casefold() and row.kind == RowKind.WIDE for row in prestige.rows
        )
        assert not any(row.cells and row.cells[0].casefold() == folded for row in prestige.rows)
    assert not any(
        cell.endswith("Only.") or cell.endswith("only.") for row in prestige.rows for cell in row.cells
    )
    quad = merge_builder_files(expected["Quad M Rustics"][1], builder_name="Quad M Rustics", multiplier=2.7)
    quad_blob = "\n".join(" ".join(row.cells) for row in quad.rows)
    species = sum(
        1 for row in quad.rows if row.cells and is_wood_species_banner(row.cells[0])
    )
    assert species == 11
    optional = next(cell for cell in cells if "optional lights" in cell.casefold())
    assert any(optional in " ".join(row.cells) and "$" in " ".join(row.cells) for row in quad.rows)
    antlers = [
        cell
        for cell in cells
        if "antler" in cell.casefold() and "lamp" in cell.casefold() and len(cell) <= 20
    ]
    assert antlers
    assert all(cell.casefold() not in quad_blob.casefold() for cell in antlers)
    assert not any(re.search(r"\$[\d,]+ - \$[\d,]+", " ".join(row.cells)) for row in quad.rows)
    assert any(
        "antler" in " ".join(row.cells).casefold() and "$" in " ".join(row.cells) for row in quad.rows
    )
    burls = [
        cell
        for cell in cells
        if "burl" in cell.casefold() and "table" in cell.casefold() and len(cell) <= 30
    ]
    assert burls
    assert all(cell.casefold() not in quad_blob.casefold() for cell in burls)
    labels = _labels_above_item(expected["Quad M Rustics"][1][0])
    assert labels
    for label in labels:
        assert label in quad_blob
    quality = merge_builder_files(
        expected["Quality Fabrications"][1], builder_name="Quality Fabrications", multiplier=2.7
    )
    quality_blob = "\n".join(" ".join(row.cells) for row in quality.rows)
    derivations = [cell for cell in cells if re.search(r"\buse\b.+\bprices?\b", cell, re.I) and len(cell) <= 80]
    assert derivations
    for note in derivations:
        assert note.casefold() not in quality_blob.casefold()
    assert "Add, Add" not in quality_blob
    series = [cell for cell in cells if re.search(r"\b(?:2025|2026|4575)\s+series\b", cell, re.I)]
    assert series
    for title in series:
        match = re.search(r"(?:2025|2026|4575)\s+series", title, re.I)
        assert match
        assert match.group(0).casefold() in quality_blob.casefold()
    headers = [row.cells for row in quality.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["Description"]]
    assert any(
        header[:4] == ["Description", "D", "W", "H"] and _QF_YARDAGE_HDR in header
        for header in headers
    )
    for header in headers:
        for cell in header:
            assert not re.search(r"[A-Za-z]-\n[A-Za-z]", cell)
    assert any(
        row.kind == RowKind.PROSE and "25 per pull" in " ".join(row.cells) for row in quad.rows
    )
    assert not any("68 per pull" in " ".join(row.cells) for row in quad.rows)
    current = None
    lamp_banner = None
    size_banner = None
    for row in quad.rows:
        if row.kind == RowKind.SECTION:
            current = row.cells[0]
        elif row.kind == RowKind.WIDE and row.cells and row.cells[0].startswith("MTL-"):
            lamp_banner = current
        elif row.kind == RowKind.WIDE and any(re.fullmatch(r'\d+" x \d+"', cell) for cell in row.cells):
            size_banner = current
    assert lamp_banner and "FAITHFUL" not in lamp_banner.upper() and "DRIFT" not in lamp_banner.upper()
    assert size_banner and "FAITHFUL" not in size_banner.upper() and "DRIFT" not in size_banner.upper()
    assert any(
        row.kind == RowKind.WIDE
        and row.cells[:3] == ["Item", "Description", "Size"]
        and any("size" in cell.casefold() and cell.casefold() != "size" for cell in row.cells)
        for row in quad.rows
    )
    pillow = next(
        i
        for i, row in enumerate(quality.rows)
        if row.kind == RowKind.SECTION and "welt" in row.cells[0].casefold()
    )
    assert quality.rows[pillow + 1].kind == RowKind.WIDE
    assert quality.rows[pillow + 1].cells[0] == "Description"
    from pypdf import PdfReader

    quad_pdf = REPO_ROOT / "sheets" / "Quad_M_Rustics.pdf"
    if quad_pdf.is_file():
        built = Path("/tmp/quad-m-pack-pagecheck.pdf")
        build_retail_pdf_processed(
            quad.rows,
            builder_name="Quad M Rustics",
            updated="2026-12-06",
            output_path=built,
            compact_first_page=False,
        )
        reader = PdfReader(built)
        last_body = (reader.pages[-1].extract_text() or "").strip()
        assert len(reader.pages) == 10
        sofa_row = "YS" + "-613"
        assert sofa_row in last_body
        assert len(last_body) > 120


def _quad_table_banner_titles(rows) -> list[str | None]:
    banners: list[str | None] = []
    current: str | None = None
    for row in rows:
        if row.kind == RowKind.SECTION and row.cells:
            current = row.cells[0]
        elif row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            banners.append(current)
    return banners


def _upgrades_char_runs(pdf_path: Path) -> list[list[dict]]:
    from collections import defaultdict

    import pdfplumber

    runs: list[list[dict]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            by_top: dict[int, list[dict]] = defaultdict(list)
            for ch in page.chars:
                by_top[round(ch["top"])].append(ch)
            for top in sorted(by_top):
                line = "".join(
                    c["text"] for c in sorted(by_top[top], key=lambda item: item["x0"])
                )
                if line.strip().casefold() in {"upgrades", "upgrade"}:
                    runs.append(by_top[top])
    return runs


def _wood_species_char_runs(pdf_path: Path) -> list[list[dict]]:
    from collections import defaultdict

    import pdfplumber

    runs: list[list[dict]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            by_top: dict[int, list[dict]] = defaultdict(list)
            for ch in page.chars:
                by_top[round(ch["top"])].append(ch)
            for top in sorted(by_top):
                line = "".join(
                    c["text"] for c in sorted(by_top[top], key=lambda item: item["x0"])
                )
                if line.casefold().startswith("wood species"):
                    runs.append(by_top[top])
    return runs


def test_quad_m_pdf_wood_species_text_layer_is_winansi_safe():
    quad_pdf = REPO_ROOT / "sheets" / "Quad_M_Rustics.pdf"
    root = _pack_dir()
    if root is None or not quad_pdf.is_file():
        pytest.skip("day pack workbooks or Quad M PDF are not on this machine")
    quad_path = next(root.glob("quad*"))
    quad = merge_builder_files([quad_path], builder_name="Quad M Rustics", multiplier=2.7)
    species_lines = [
        row.cells[0]
        for row in quad.rows
        if row.cells and is_wood_species_banner(row.cells[0])
    ]
    assert len(species_lines) == QUAD_M_WOOD_SPECIES_LINE_COUNT
    table_banners = _quad_table_banner_titles(quad.rows)
    assert len(table_banners) == QUAD_M_TABLE_BANNER_COUNT
    assert not any(is_wood_species_banner(title or "") for title in table_banners)
    from pypdf import PdfReader

    reader = PdfReader(quad_pdf)
    assert len(reader.pages) == 10
    blob = "\n".join((page.extract_text() or "") for page in reader.pages)
    assert "@@QBOLD@@" not in blob
    species_pt = QUAD_M_WOOD_SPECIES_FONT_PT
    char_runs = _wood_species_char_runs(quad_pdf)
    assert len(char_runs) == QUAD_M_WOOD_SPECIES_LINE_COUNT
    for line in species_lines:
        assert line.casefold().startswith("wood species:")
        species_tail = line.split(":", 1)[1].strip()
        assert species_tail
        assert species_tail in blob
    for run in char_runs:
        for ch in run:
            assert "Bold" in (ch.get("fontname") or "")
            assert abs(float(ch.get("size") or 0) - species_pt) < 0.25
    upgrades_pt = QUAD_M_UPGRADES_FONT_PT
    upgrades_runs = _upgrades_char_runs(quad_pdf)
    assert len(upgrades_runs) == QUAD_M_UPGRADES_LINE_COUNT
    for run in upgrades_runs:
        for ch in run:
            assert "Bold" in (ch.get("fontname") or "")
            assert abs(float(ch.get("size") or 0) - upgrades_pt) < 0.25
    assert quad_m_decor_title_count(blob) == QUAD_M_DECOR_TITLE_COUNT
    for prefix in QUAD_PULL_NOTE_PREFIXES:
        assert prefix in blob
    import pdfplumber

    regen = Path("/tmp/quad-m-committed-regen.pdf")
    build_retail_pdf_processed(
        quad.rows,
        builder_name="Quad M Rustics",
        updated="2026-12-06",
        output_path=regen,
        compact_first_page=False,
    )

    def _pdf_text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    assert _pdf_text(regen) == _pdf_text(quad_pdf)


def test_quad_m_import_batch_matches_committed_pdf_text_and_styling(
    tmp_path, monkeypatch
):
    quad_pdf = REPO_ROOT / "sheets" / "Quad_M_Rustics.pdf"
    root = _pack_dir()
    if root is None or not quad_pdf.is_file():
        pytest.skip("day pack workbooks or Quad M PDF are not on this machine")
    quad_file = next(root.glob("quad*"))
    manifest = tmp_path / "manifest.tsv"
    manifest.write_text(
        f"builder_name\tfile\tmultiplier\n"
        f"Quad M Rustics\t{quad_file.name}\t2.7\n",
        encoding="utf-8",
    )
    sheets_out = tmp_path / "sheets"
    sheets_out.mkdir()
    monkeypatch.setattr("scripts.import_viztech_batch.SHEETS_DIR", sheets_out)
    monkeypatch.setattr(
        "sys.argv",
        [
            "import_viztech_batch",
            "--manifest",
            str(manifest),
            "--sources",
            str(root),
            "--date",
            "2026-12-06",
            "--force-replace",
        ],
    )
    from scripts.import_viztech_batch import main as import_main

    assert import_main() == 0
    built = sheets_out / "Quad_M_Rustics.pdf"
    assert built.is_file()
    import pdfplumber
    from pypdf import PdfReader

    assert len(PdfReader(built).pages) == 10

    def _pdf_text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    assert _pdf_text(built) == _pdf_text(quad_pdf)
    species_pt = QUAD_M_WOOD_SPECIES_FONT_PT
    regen_runs = _wood_species_char_runs(built)
    committed_runs = _wood_species_char_runs(quad_pdf)
    assert len(regen_runs) == len(committed_runs) == QUAD_M_WOOD_SPECIES_LINE_COUNT
    for run in regen_runs:
        for ch in run:
            assert "Bold" in (ch.get("fontname") or "")
            assert abs(float(ch.get("size") or 0) - species_pt) < 0.25
    upgrades_pt = QUAD_M_UPGRADES_FONT_PT
    regen_upgrades = _upgrades_char_runs(built)
    committed_upgrades = _upgrades_char_runs(quad_pdf)
    assert (
        len(regen_upgrades)
        == len(committed_upgrades)
        == QUAD_M_UPGRADES_LINE_COUNT
    )
    for run in regen_upgrades:
        for ch in run:
            assert "Bold" in (ch.get("fontname") or "")
            assert abs(float(ch.get("size") or 0) - upgrades_pt) < 0.25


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
    structural = {
        "MARKUP",
        "Markup",
        "Item #",
        "ITEM#",
        "Size",
        "DESCRIPTION",
        "Description",
        "Dimensions",
        "Item",
        "PRICE",
        "Price",
        "price",
        "description",
        "King",
        "Queen",
        "KING",
        "QUEEN",
        "W",
        "L",
        "H",
        "D",
    }
    copied = sorted(
        {
            node.value.strip()
            for node in ast.walk(tree)
            if isinstance(node, ast.Constant)
            and isinstance(node.value, str)
            and node.value.strip() in cells
            and node.value.strip() not in structural
            and len(node.value.strip()) >= 4
        }
    )
    assert copied == []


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
    rock_files = expected["Rock Country Furniture"][1]
    priced_titles = [
        _rock_title(path)
        for path in sorted(rock_files, key=lambda item: item.name)
        if _finish_map(_rock_finish_rows(_rock_entries(path)))
    ]
    rock = merge_builder_files(rock_files, builder_name="Rock Country Furniture", multiplier=2.7)
    sections = [row.cells[0] for row in rock.rows if row.kind == RowKind.SECTION]
    assert sections[0] == priced_titles[0]
    assert len(priced_titles) == 1
    unpublished = [
        _rock_title(path)
        for path in rock_files
        if not _finish_map(_rock_finish_rows(_rock_entries(path)))
    ]
    assert unpublished
    assert not any(title in sections for title in unpublished)
    assert sum("unfinished only" in warning for warning in rock.warnings) == 5
    blob = " ".join(cell for row in rock.rows for cell in row.cells)
    assert "No finished prices are listed" not in blob
    assert not re.search(r"wholesale|dealer|cost|unfinished|approx|contact|call for|markup", blob, re.I)
    murphy = next(path for path in rock_files if _finish_map(_rock_finish_rows(_rock_entries(path))))
    entries = _rock_entries(murphy)
    finish = _finish_map(_rock_finish_rows(entries))
    hidden_finish = _finish_map(_rock_base_rows(entries))
    assert finish["king"] != hidden_finish["king"]
    base = next(
        Decimal(str(row[3]))
        for row in _rock_base_rows(entries)
        if row and isinstance(row[0], str) and _size_from_row(row) == "king" and _positive_cell(row, 3)
    )
    published = next(row.cells[3] for row in rock.rows if row.kind == RowKind.WIDE and row.cells[3].startswith("$"))
    assert published == f"${retail_from_amount(base + finish['king'], 2.7):,}"
    assert published != f"${retail_from_amount(base + hidden_finish['king'], 2.7):,}"
    cells = _pack_cells(root)
    prestige = merge_builder_files(expected["Prestige Furniture"][1], builder_name="Prestige Furniture", multiplier=2.7)
    headers = " ".join(
        " ".join(row.cells) for row in prestige.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]
    )
    walnuts = [cell for cell in cells if "walnut" in cell.casefold() and len(cell) < 24]
    assert any(cell in headers for cell in walnuts)
    _assert_pack_layout(cells, prestige, expected)
