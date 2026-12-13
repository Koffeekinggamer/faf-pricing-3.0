"""Guards for Viztech day20261203 extraction (no upload dependency).

Sample costs are made-up look-alikes. They are not cells from the
Northpole, Oakland Wood, Oakwood, Old Town Oak, or Outdoor Retreat
workbooks (hidden sheets included). Retail expectations go through
Decimal ceil, including Outdoor Retreat's 1.05 upcharge.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal
from pathlib import Path

import pytest

from openpyxl import Workbook

from scripts.dealer_book import RowKind
from scripts.viztech_day20261203 import (
    DAY20261203_PROFILE_BUILDERS,
    OUTDOOR_RETAIL_UPCHARGE,
    _eval_display_formula,
    _parse_finished_master,
    _parse_oakland_chair,
    _wrap_wood_header,
    finished_wholesale,
    five_percent_already_included,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    parse_oakwood_master,
    parse_old_town_wholesale,
    parse_simple_price_rows,
    option_add_from_finished,
    parse_lookup_sheet,
    parse_two_up_grid,
    retail_from_amount,
    customer_text,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned again for the day20261206 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "5c96041a8909381c886f4763c79f0b6ecc78085a98869368d25fb3eae6b4bf80"
IMPORT_VIZTECH_BATCH_SHA256 = "76deb490023b9caac810d2d03af425b2ac3c7cfe3ad59e74d1220a049f61f6f7"

# Look-alike wholesale amounts. None of these are vendor cells.
# Grids store floats, which is what openpyxl yields for numeric cells.
OAK = Decimal("88.41")
MAPLE = Decimal("23.09")
CHERRY = Decimal("91.07")
SUBTRACT = Decimal("4.27")
FINISH = Decimal("23.09")
SEATS = 61
OAK_N = float(OAK)
MAPLE_N = float(MAPLE)
CHERRY_N = float(CHERRY)
SUBTRACT_N = float(SUBTRACT)
FINISH_N = float(FINISH)


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _wide(rows):
    return [r for r in rows if r.kind == RowKind.WIDE and r.cells and r.cells[0] != "Item"]


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    expected = frozenset(
        {
            "Northpole Furniture",
            "Oakland Wood",
            "Oakwood Designs",
            "Old Town Oak",
            "Outdoor Retreat",
        }
    )
    assert DAY20261203_PROFILE_BUILDERS == expected
    for name in expected:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert not is_day_pack_builder("Nisley Cabinet LLC")
    assert normalize_builder_name("Oakwood Designs\u2019s") == "Oakwood Designs's"


def test_retail_ceil_uses_decimal_and_optional_upcharge():
    assert retail_from_amount(OAK, 2.7) == 239
    assert retail_from_amount(MAPLE, 2.7) == 63
    # MAPLE times the multiplier is not a whole number, so ceil and banker's rounding differ.
    assert OUTDOOR_RETAIL_UPCHARGE == Decimal("1.05")
    assert retail_from_amount(OAK, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE) == 251


def test_five_percent_notice_is_not_treated_as_already_included():
    notice = "A 5% upcharge applies effective immediately and dealers should add 5% to retail."
    assert not five_percent_already_included([notice, "Price Update: December 1, 2026"])
    assert five_percent_already_included(["Prices include 5%."])
    assert five_percent_already_included(["5% already included in the price"])


def test_two_up_keeps_print_sku_and_drops_seats_and_subtract():
    rows = [
        [
            "Item #",
            "Description",
            "Overall size",
            "Seats",
            "Unfinished Subtract",
            "Item #",
            "Description",
            "Oak",
            "Maple",
            "Cherry",
        ],
        [
            "NPX-King Bed",
            "Sample night stand",
            "34 x 46",
            SEATS,
            SUBTRACT_N,
            "NPX-King Bed",
            "Sample night stand",
            OAK_N,
            MAPLE_N,
            CHERRY_N,
        ],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    cells = items[0].cells
    assert cells[0] == "NPX-King Bed"
    assert "Sample night stand" in cells[1]
    assert "34 x 46" in cells
    assert str(SEATS) in cells
    blob = " | ".join(cells)
    assert str(SUBTRACT) not in blob
    assert "unfinished" not in blob.casefold()
    assert "subtract" not in blob.casefold()
    assert f"${retail_from_amount(OAK, 2.7):,}" in cells
    assert f"${retail_from_amount(MAPLE, 2.7):,}" in cells
    assert f"${retail_from_amount(CHERRY, 2.7):,}" in cells
    assert f"${retail_from_amount(SEATS, 2.7):,}" not in cells
    assert f"${retail_from_amount(SUBTRACT, 2.7):,}" not in cells


def test_quick_ship_prefers_source_sku_over_a_bare_integer():
    # The integer sits in the print column; the catalog SKU is the next source cell.
    # Two finished prices on the source side keep that side as the price block.
    rows = [
        ["Quick Ship Items", "Description", "Quick Ship Items", "", "Description", "Oak", "Maple"],
        [SEATS, "Sample side chair", None, "QX-7A", "Sample side chair", OAK_N, MAPLE_N],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    assert items[0].cells[0] == "QX-7A"
    assert "Sample side chair" in items[0].cells[1]
    assert f"${retail_from_amount(OAK, 2.7):,}" in items[0].cells


def test_dining_master_hides_unfinished_subtract_column():
    rows = [
        ["ITEM #", "Description", "Dimensions", "Oak", "Maple"],
        ["Finished", "", "", "Finished", "Finished"],
        ["SAMPLE CHAIRS (COLUMN C = UNFINISHED SUBTRACT)"],
        ["QX-7A", "Side chair", SUBTRACT_N, OAK_N, MAPLE_N],
        ["SAMPLE TABLES"],
        ["QX-7B", "Square top", "34 x 46", OAK_N, None],
    ]
    parsed = _parse_finished_master(rows, 2.7)
    blob = "\n".join(" | ".join(r.cells) for r in parsed)
    assert "unfinished" not in blob.casefold()
    assert "subtract" not in blob.casefold()
    assert str(SUBTRACT) not in blob
    chair = next(r for r in _wide(parsed) if r.cells[0] == "QX-7A")
    assert chair.cells[2] == ""
    assert f"${retail_from_amount(OAK, 2.7):,}" in chair.cells
    table = next(r for r in _wide(parsed) if r.cells[0] == "QX-7B")
    assert "34 x 46" in table.cells
    assert any(r.kind == RowKind.SUBHEAD and r.cells[0] == "SAMPLE CHAIRS" for r in parsed)


def test_oakwood_uses_base_wood_columns_not_markup():
    rows = [
        ["Product Number", "Name", "Description", "oak", "oak markup", "maple"],
        ["QX-7A", "Sample cabinet", "A sample piece", OAK_N, MAPLE_N, CHERRY_N],
        ["QX-7B", "Empty style", "No base price", "n/a", None, None],
    ]
    parsed = parse_oakwood_master(rows, 2.7)
    items = _wide(parsed)
    assert [r.cells[0] for r in items] == ["QX-7A"]
    assert f"${retail_from_amount(OAK, 2.7):,}" in items[0].cells
    assert f"${retail_from_amount(CHERRY, 2.7):,}" in items[0].cells
    # The markup column holds MAPLE's amount and must not be priced.
    assert items[0].cells.count(f"${retail_from_amount(MAPLE, 2.7):,}") == 0
    assert not any(r.kind == RowKind.SUBHEAD and "QX-7B" in r.cells[0] for r in parsed)


def test_old_town_adds_finish_cost_per_wood_only():
    rows = [
        ["Item #", "Description", "Sap Cherry", "Brown Maple", "Estimated Finishing Cost"],
        ["QX-7A", "Sample crib", OAK_N, None, FINISH_N],
        ["Call for pricing on walnut"],
    ]
    parsed = parse_old_town_wholesale(rows, 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    finished = finished_wholesale(OAK, FINISH)
    assert items[0].cells[0] == "QX-7A"
    assert items[0].cells[2] == f"${retail_from_amount(finished, 2.7):,}"
    assert items[0].cells[3] == ""
    blob = " | ".join(" | ".join(r.cells) for r in parsed)
    assert "call for" not in blob.casefold()
    assert "unfinished" not in blob.casefold()


def test_option_dollars_take_the_upcharge_before_the_multiplier():
    rows = [["Add a sample cushion", OAK_N]]
    parsed = parse_simple_price_rows(rows, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE)
    items = _wide(parsed)
    assert len(items) == 1
    assert items[0].cells[-1] == f"${retail_from_amount(OAK, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"


def test_filename_stamp_and_printed_date():
    # No prices in these workbooks. September 17 wins over a bare year.
    # December 1 printed text wins over a November filename stamp.
    stamped = Path("/tmp/day1203-oakwood__OWD_2026_Pricelist_091726.xlsx")
    printed = Path("/tmp/day1203-outdoor__OR_2026_PriceList_1126.xlsx")
    wb = Workbook()
    wb.active.title = "Office"
    wb.active["A1"] = "2026 Pricelist"
    wb.save(stamped)
    wb2 = Workbook()
    wb2.active.title = "Page 1"
    wb2.active["A1"] = "Price Update: December 1, 2026"
    wb2.save(printed)
    assert infer_for_viztech_files([stamped]).isoformat() == "2026-09-17"
    assert infer_for_viztech_files([printed]).isoformat() == "2026-12-01"
    stamped.unlink()
    printed.unlink()


def test_cost_percent_stays_a_percent_of_finished_cost():
    note = customer_text("Optional sample tops add 2% to the cost", 2.7)
    assert note == "Optional sample tops +2%"
    assert "cost" not in note.casefold()
    assert option_add_from_finished(MAPLE, Decimal("0.02"), 2.7) == retail_from_amount(
        MAPLE * Decimal("0.02"), 2.7
    )
    sliding = "For Sliding Top on a sample add: $" + format(SUBTRACT, "f")
    combined = "Optional sample tops add 2% to the cost " + sliding
    standard = "Standard sample tops " + sliding
    rows = [
        ["Item #", "Description", "Oak", "Item #", "Description", "Oak"],
        [combined, None, None, combined, None, OAK_N],
        ["QX-7A", "Sample night stand", None, "QX-7A", "Sample night stand", OAK_N],
        [standard, None, None, standard, None, None],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail_slide = f"${retail_from_amount(SUBTRACT, 2.7):,}"
    percent_notes = [p for p in prose if "+2%" in p]
    slide_notes = [p for p in prose if "Sliding Top" in p]
    assert percent_notes == ["Optional sample tops +2%"]
    assert all("add:" not in p.casefold() and "cost" not in p.casefold() for p in percent_notes)
    assert slide_notes == [
        "For Sliding Top on a sample add: " + retail_slide,
        "For Sliding Top on a sample add: " + retail_slide,
    ]
    assert any(p == "Standard sample tops" for p in prose)
    assert all("+2%" not in p for p in prose if p.startswith("Standard"))


def test_option_banner_after_an_item_stays_its_own_note():
    banner = "For a sample footboard deduct: $" + format(SUBTRACT, "f")
    rows = [
        ["Item #", "Description", "Oak", "Item #", "Description", "Oak"],
        ["QX-7A", "Sample bed", None, "QX-7A", "Sample bed", OAK_N],
        [banner, None, None, banner, None, None],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail = f"${retail_from_amount(SUBTRACT, 2.7):,}"
    assert prose == ["For a sample footboard deduct: " + retail]
    assert "deduct" in prose[0].casefold()


def test_header_picks_the_current_list_column_for_every_option():
    # Headers name the current list. The other column is not a rounded sibling.
    rows = [
        ["Description", "Current List", "Prior Base"],
        ["Sample cushion", float(MAPLE), OAK_N],
        ["Sample cover", float(CHERRY), FINISH_N],
    ]
    parsed = parse_simple_price_rows(rows, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE)
    items = _wide(parsed)
    assert [row.cells[0] for row in items] == ["Sample cushion", "Sample cover"]
    assert items[0].cells == [
        "Sample cushion",
        f"${retail_from_amount(MAPLE, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}",
    ]
    assert items[1].cells == [
        "Sample cover",
        f"${retail_from_amount(CHERRY, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}",
    ]


def test_rounded_list_column_wins_for_every_option_when_headers_match():
    # Both blocks can share one heading. The Excel-rounded cell is the list.
    rows = [
        ["Options", None, None, None, "Options"],
        ["Sample cushion", None, None, float(OAK.to_integral_value()), "Sample cushion", None, None, OAK_N],
        ["Sample cover", None, None, float(MAPLE.to_integral_value()), "Sample cover", None, None, MAPLE_N],
    ]
    parsed = parse_simple_price_rows(rows, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE)
    items = _wide(parsed)
    assert len(items) == 2
    assert all(len(row.cells) == 2 for row in items)
    assert items[0].cells[-1] == f"${retail_from_amount(OAK.to_integral_value(), 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"
    assert items[1].cells[-1] == f"${retail_from_amount(MAPLE.to_integral_value(), 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"


def test_old_town_preamble_keeps_a_per_drawer_option():
    note = (
        "Add $"
        + format(MAPLE, "f")
        + "/drawer for a sample close, $"
        + format(OAK, "f")
        + "/drawer for a second"
    )
    rows = [
        [None, None, None, note],
        ["Item #", "Description", "Oak", "Estimated Finishing Cost"],
        ["QX-7A", "Sample crib", OAK_N, FINISH_N],
    ]
    parsed = parse_old_town_wholesale(rows, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    assert prose == [
        "Add "
        + f"${retail_from_amount(MAPLE, 2.7):,}"
        + "/drawer for a sample close, "
        + f"${retail_from_amount(OAK, 2.7):,}"
        + "/drawer for a second"
    ]


def test_lookup_sheet_keeps_an_option_on_a_priced_row():
    aside = "Option: sample screwless seat add: $" + format(MAPLE, "f")
    parsed = parse_lookup_sheet(
        [["QX-7A", "Sample chair", aside]],
        {"QX-7A": ("Sample chair", [OAK])},
        2.7,
        upcharge=OUTDOOR_RETAIL_UPCHARGE,
        wood_names=["Oak"],
    )
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail = f"${retail_from_amount(MAPLE, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"
    assert prose == ["Option: sample screwless seat add: " + retail]


def test_same_cost_wording_and_a_shared_unfinished_clause():
    com = customer_text("C.O.M. (sample material) and fabric at the same cost", 2.7)
    assert com == "C.O.M. (sample material) and fabric at the same price"
    assert "cost" not in com.casefold()
    shared = (
        "With a sample ring - Add $"
        + format(MAPLE, "f")
        + " For Unfinished - Subtract $"
        + format(SUBTRACT, "f")
    )
    kept = customer_text(shared, 2.7)
    assert "unfinished" not in kept.casefold()
    assert f"${retail_from_amount(MAPLE, 2.7):,}" in kept
    assert f"${retail_from_amount(SUBTRACT, 2.7):,}" not in kept


def test_pedestal_note_stays_its_own_line():
    rows = [
        ["Item #", "Description", "Oak", "Item #", "Description", "Oak"],
        ["QX-7A", "Sample bed", None, "QX-7A", "Sample bed", OAK_N],
        ["Sample pedestal is included", None, None, None, None, None],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    texts = [r.cells[0] for r in parsed if r.kind in {RowKind.PROSE, RowKind.SUBHEAD}]
    assert "Sample pedestal is included" in texts
    item = next(r for r in _wide(parsed) if r.cells[0] == "QX-7A")
    assert "pedestal" not in item.cells[1].casefold()


def test_option_note_with_a_leftover_number_is_not_swallowed():
    banner = "With a sample ring - Add $" + format(MAPLE, "f")
    rows = [
        ["Item #", "Description", "Oak", "Item #", "Description", "Oak"],
        ["QX-7A", "Sample stool", None, "QX-7A", "Sample stool", OAK_N],
        [banner, None, None, banner, None, SUBTRACT_N],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail = f"${retail_from_amount(MAPLE, 2.7):,}"
    assert prose == ["With a sample ring - Add " + retail]
    item = next(r for r in _wide(parsed) if r.cells[0] == "QX-7A")
    assert "ring" not in item.cells[1].casefold()
    assert f"${retail_from_amount(SUBTRACT, 2.7):,}" not in " ".join(item.cells)


def test_option_row_prices_each_wood_column():
    rows = [
        ["Item #", "Description", "Oak", "Maple", "Cherry", "Finish", "Item #", "Description", "Oak", "Maple", "Cherry", "Finish"],
        ["QX-7A", "Sample side chair", None, None, None, None, "QX-7A", "Sample side chair", OAK_N, MAPLE_N, CHERRY_N, SUBTRACT_N],
        [
            "Sample gas lift base - Add",
            None,
            None,
            None,
            None,
            None,
            "Sample gas lift base - Add",
            None,
            OAK_N,
            MAPLE_N,
            CHERRY_N,
            SUBTRACT_N,
        ],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    option = next(row for row in _wide(parsed) if "gas lift" in " ".join(row.cells).casefold())
    assert option.cells[0] == ""
    assert option.cells[1] == "Sample gas lift base - Add"
    assert option.cells[2:] == [
        f"${retail_from_amount(OAK, 2.7):,}",
        f"${retail_from_amount(MAPLE, 2.7):,}",
        f"${retail_from_amount(CHERRY, 2.7):,}",
        f"${retail_from_amount(SUBTRACT, 2.7):,}",
    ]


def test_display_formula_keeps_a_priced_option_sentence():
    factors = {"options_markup": Decimal("0"), "markup": Decimal("0")}
    formula = '="Sample 2-tone finish - Add "&TEXT(' + format(SUBTRACT, "f") + '*(1+options_markup),"$#,##0.00")'
    shown = _eval_display_formula(formula, factors)
    assert shown == "Sample 2-tone finish - Add $" + format(SUBTRACT, "f")
    assert customer_text(str(shown), 2.7) == (
        "Sample 2-tone finish - Add " + f"${retail_from_amount(SUBTRACT, 2.7):,}"
    )


def test_wood_header_breaks_before_a_long_word():
    assert _wrap_wood_header("All WoodGrain") == "All\nWood\nGrain"
    wrapped = _wrap_wood_header("Standard - WoodGrain / Tropical")
    assert "WoodGrain" not in wrapped
    assert "\n" in wrapped
    assert "Tropical" in wrapped


def test_sheet_title_is_not_repeated_as_the_first_line(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Options"
    ws.append(["Options"])
    ws.append(["Sample wood option - Add $" + format(MAPLE, "f")])
    path = tmp_path / "oakland-wood__sample.xlsx"
    wb.save(path)
    parsed = _parse_oakland_chair(path, 2.7)
    texts = [row.cells[0] for row in parsed if row.kind in {RowKind.SUBHEAD, RowKind.PROSE}]
    assert texts.count("Options") == 1
    assert any("Sample wood option - Add" in text for text in texts)


def test_collection_option_keeps_a_neighboring_amount():
    rows = [
        ["Item #", "Description", "Oak", "Item #", "Description", "Oak"],
        ["QX-7A", "Sample table", None, "QX-7A", "Sample table", OAK_N],
        ["Sample 2-tone finish", None, None, None, None, MAPLE_N],
    ]
    parsed = parse_two_up_grid(rows, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail = f"${retail_from_amount(MAPLE, 2.7):,}"
    assert prose == ["Sample 2-tone finish - Add " + retail]


def test_parser_pdf_regen_matches(tmp_path):
    sliding = "For Sliding Top on a sample add: $" + format(SUBTRACT, "f")
    wb = Workbook()
    ws = wb.active
    ws.title = "Sample Suite"
    ws.append(["Item #", "Description", "Oak", "Item #", "Description", "Oak"])
    ws.append(["Optional sample tops add 2% to the cost " + sliding, None, None, None, None, None])
    ws.append(["QX-7A", "Sample night stand", None, "QX-7A", "Sample night stand", OAK_N])
    path = tmp_path / "northpole-furniture__sample.xlsx"
    wb.save(path)
    from scripts.viztech_day20261203 import _parse_northpole
    from scripts.pdf_builder import build_retail_pdf_processed
    import pdfplumber

    rows = _parse_northpole(path, 2.7)
    first = tmp_path / "first.pdf"
    second = tmp_path / "second.pdf"
    build_retail_pdf_processed(
        rows,
        builder_name="Northpole Furniture",
        updated="Dec 3, 2026",
        output_path=first,
    )
    build_retail_pdf_processed(
        rows,
        builder_name="Northpole Furniture",
        updated="Dec 3, 2026",
        output_path=second,
    )

    def _text(pdf_path: Path) -> str:
        with pdfplumber.open(pdf_path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    assert _text(first) == _text(second)
    blob = _text(first)
    assert "Optional sample tops +2%" in blob
    assert "For Sliding Top on a sample add:" in blob
    assert "cost" not in blob.casefold()


def test_process_notes_are_not_customer_text():
    assert customer_text("Sample prices were not present in the supplied scans.", 2.7) == ""
    assert customer_text("See the separate source sheet.", 2.7) == ""
    kept = customer_text("Sample table (source price groups)", 2.7)
    assert "source" not in kept.casefold()
    assert "Sample table" in kept


_PROCESS_LANGUAGE_RE = re.compile(r"scan|source|supplied|not present|agent", re.I)
_DAY_PDFS = (
    "Northpole_Furniture.pdf",
    "Oakland_Wood.pdf",
    "Oakwood_Designs.pdf",
    "Old_Town_Oak.pdf",
    "Outdoor_Retreat.pdf",
)


def test_committed_day_pdfs_keep_split_option_notes():
    import pdfplumber

    def _text(name: str) -> str:
        path = REPO_ROOT / "sheets" / name
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    north = _text("Northpole_Furniture.pdf")
    for line in north.splitlines():
        if "Standard 1" in line:
            assert "+2%" not in line
        if "Optional 1" in line:
            assert "+2%" in line
            assert "Sliding Top" not in line
    assert len(re.findall(r"For Sliding Top on Night Stand add:", north)) >= 9
    assert "low footboard, Deduct:" in north
    assert "pedestal" in north.casefold()
    oakland = _text("Oakland_Wood.pdf")
    assert "at the same price" in oakland.casefold()
    assert "at the same cost" not in oakland.casefold()
    assert "For Paint - Add" in oakland
    assert "For Wood Seat - Deduct" in oakland
    assert "For Wood Seat - Same Price as Fabric Seat" in oakland
    assert "For Hoof Legs" in oakland
    assert "Hickory Bark" in oakland
    assert "2-Tone Finish - Add" in oakland
    assert "Gas Lift Desk Chair Base" in oakland
    for line in oakland.splitlines():
        if "Gas Lift Desk Chair Base" in line:
            assert "$" in line
    with pdfplumber.open(REPO_ROOT / "sheets" / "Oakland_Wood.pdf") as pdf:
        first = pdf.pages[0].extract_text() or ""
        option_lines = [line.strip() for line in first.splitlines() if line.strip().casefold() == "options"]
        assert option_lines == ["Options"]
        assert "Metal Ring" not in first
        assert any("Metal Ring" in (page.extract_text() or "") for page in pdf.pages[1:])
        for page in pdf.pages:
            body = page.extract_text() or ""
            assert not re.search(r"(?m)^Oracle\s*$", body) or "2-Tone Finish - Add" in body
    outdoor = _text("Outdoor_Retreat.pdf")
    for collection in (
        "Galvaston",
        "Lindor",
        "Madison",
        "Paradise",
        "Shaker",
        "Talieson",
        "Williamson",
    ):
        assert any(
            collection in line and "screwless" in line.casefold()
            for line in outdoor.splitlines()
        )
    assert "For Round Tables Upcharge" in outdoor
    assert "WoodGrain" not in outdoor
    assert "Wood" in outdoor and "Grain" in outdoor
    old_town = _text("Old_Town_Oak.pdf")
    assert "soft close" in old_town.casefold()


def test_day_pdfs_have_no_process_language():
    import pdfplumber

    for name in _DAY_PDFS:
        path = REPO_ROOT / "sheets" / name
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        match = _PROCESS_LANGUAGE_RE.search(text)
        assert match is None, f"{name} contains {match.group()!r}"


def test_outdoor_formula_list_column_prices_every_option(tmp_path):
    from scripts.viztech_day20261203 import _parse_outdoor

    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["C6"] = 0
    options = wb.create_sheet("Options")
    options["A1"] = "Options"
    options["E1"] = "Options"
    options["A3"] = "Sample cushion"
    options["E3"] = "Sample cushion"
    options["H3"] = OAK_N
    options["D3"] = "=ROUND(H3+(H3*Markup!$C$6),0)"
    options["A4"] = "Sample cover"
    options["E4"] = "Sample cover"
    options["H4"] = MAPLE_N
    options["D4"] = "=ROUND(H4+(H4*Markup!$C$6),0)"
    path = tmp_path / "outdoor-retreat__sample.xlsx"
    wb.save(path)
    parsed = _parse_outdoor(path, 2.7)
    items = _wide(parsed)
    assert [row.cells[0] for row in items] == ["Sample cushion", "Sample cover"]
    assert items[0].cells[-1] == f"${retail_from_amount(OAK.to_integral_value(), 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"
    assert items[1].cells[-1] == f"${retail_from_amount(MAPLE.to_integral_value(), 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"
    assert all(len(row.cells) == 2 for row in items)


def test_screwless_option_is_kept_on_every_collection_sheet(tmp_path):
    from scripts.viztech_day20261203 import _parse_outdoor

    names = [
        "Galvaston",
        "Lindor",
        "Madison",
        "Paradise",
        "Shaker",
        "Talieson",
        "Williamson",
    ]
    wb = Workbook()
    master = wb.active
    master.title = "Master"
    master.append(["Item #", "Description", "Standard"])
    master.append(["QX-7A", "Sample chair", OAK_N])
    note = "Option: sample screwless seat with a $" + format(MAPLE, "f") + " upcharge"
    for name in names:
        sheet = wb.create_sheet(name)
        sheet.append(["Item #", f"{name} chairs"])
        sheet.append(["QX-7A", "Sample chair"])
        sheet["A4"] = note
    path = tmp_path / "outdoor-retreat__sample.xlsx"
    wb.save(path)
    parsed = _parse_outdoor(path, 2.7)
    prose = [r.cells[0] for r in parsed if r.kind == RowKind.PROSE]
    retail = f"${retail_from_amount(MAPLE, 2.7, upcharge=OUTDOOR_RETAIL_UPCHARGE):,}"
    expected = "Option: sample screwless seat with a " + retail + " upcharge"
    assert prose.count(expected) == len(names)


def _is_readable_file(path: Path) -> bool:
    """False when the optional pack path is missing or not stat-able (CI)."""
    try:
        return path.is_file()
    except OSError:
        return False


def _day_pack_dir() -> Path | None:
    candidates = [
        Path("/tmp/viztech-day20261203/day20261203"),
        Path("/tmp/p3src/day20261203"),
        Path("/tmp/p3src/day20261203_v2"),
    ]
    uploads = Path("/home/ubuntu/.cursor/projects/agent-repos-faf-pricing-3-0/uploads")
    for folder in candidates:
        if _is_readable_file(folder / "northpole-furniture__NPF_2026_Pricelist_0526.xlsx"):
            return folder
    zip_path = uploads / "day20261203_de98.zip"
    if _is_readable_file(zip_path):
        import zipfile

        dest = Path("/tmp/viztech-day20261203")
        with zipfile.ZipFile(zip_path) as archive:
            archive.extractall(dest)
        nested = dest / "day20261203"
        if (nested / "northpole-furniture__NPF_2026_Pricelist_0526.xlsx").exists():
            return nested
    return None


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    """Regen text of the four patched books equals the committed PDF text."""
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    books = {
        "Northpole Furniture": [root / "northpole-furniture__NPF_2026_Pricelist_0526.xlsx"],
        "Oakland Wood": [
            root / "oakland-wood__OW_2026_Finished_Chair_Pricelist_1126.xlsx",
            root / "oakland-wood__OW_2026_Table_Pricelist_1026.xlsx",
        ],
        "Old Town Oak": [root / "old-town-oak__OTO_2026_Pricelist_0226.xlsx"],
        "Outdoor Retreat": [root / "outdoor-retreat__OR_2026_PriceList_1126.xlsx"],
    }
    slugs = {
        "Northpole Furniture": "Northpole_Furniture.pdf",
        "Oakland Wood": "Oakland_Wood.pdf",
        "Old Town Oak": "Old_Town_Oak.pdf",
        "Outdoor Retreat": "Outdoor_Retreat.pdf",
    }

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    for name, files in books.items():
        assert all(path.exists() for path in files)
        result = merge_builder_files(files, builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / slugs[name]
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-03",
            output_path=built,
            compact_first_page=False,
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / slugs[name])


def test_unknown_builder_is_not_parsed_here():
    result = merge_builder_files(
        [Path("missing.xlsx")],
        builder_name="Nisley Cabinet LLC",
        multiplier=2.7,
    )
    assert result.rows == []
    assert result.warnings
