"""Guards for Viztech day20261129 extraction edge cases (no upload dependency)."""

from __future__ import annotations

import math
import re

from scripts.dealer_book import RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_book import (
    SKIP_SHEET_RE,
    _detect_finish_cost_layout,
    _eval_vlookup_formulas,
    _process_sheet,
    _transform_finish_cost_row,
    load_workbook_sheets,
    section_title_from_path,
)


def _r(wholesale: float) -> str:
    return f"${retail_whole_dollar(wholesale, 2.7):,}"


def test_finish_charge_composes_wood_plus_add():
    """Legendary-style: wood columns are unfinished; retail uses wood + FINISH CHARGE."""
    add = 11.0
    rows = [
        ["ID#", "Description", "Dimensions", "Oak", "Cherry", "Walnut", "FINISH CHARGE", "paint add"],
        ["CV36", "Sample Vanity", '36"', 100.0, 110.0, 120.0, add, 5.0],
    ]
    layout = _detect_finish_cost_layout(rows, 1)
    assert layout is not None
    assert layout.stain_col == 6
    cells = _transform_finish_cost_row(
        rows[1], layout, 2.7, spots=[], item_hint=""
    )
    assert cells[0] == "CV36"
    assert cells[1:] == [_r(111), _r(121), _r(131)]


def test_vlookup_prices_materialize_from_master():
    """LR-style Prices VLOOKUP grids read wholesale from Master when markup is 0%."""
    master = [
        ["SKU", "Name", "Oak", "Maple"],
        ["A1", "Desk", 200.0, 220.0],
        ["A2", "Chair", 80.0, 90.0],
    ]
    prices = [
        ["Item", "Description", "Oak", "Maple"],
        ["A1", None, None, None],
    ]
    instructions = [["MARK UP %", 0.0]]
    formulas = {
        "Prices": [
            [None, None, None, None],
            [
                None,
                None,
                "=VLOOKUP(A2,MASTER!$A:$D,3,FALSE)*(1+INSTRUCTIONS!$B$2)",
                "=VLOOKUP(A2,MASTER!$A:$D,4,FALSE)*(1+INSTRUCTIONS!$B$2)",
            ],
        ],
    }
    sheets = {"MASTER": master, "Prices": prices, "INSTRUCTIONS": instructions}
    _eval_vlookup_formulas(sheets, formulas)
    assert prices[1][2] == 200.0
    assert prices[1][3] == 220.0
    assert _r(200.0) == "$540"
    assert _r(220.0) == "$594"


def test_skip_10_percent_list_sheet_name():
    assert SKIP_SHEET_RE.search("10% List")


def test_section_title_from_lr_upload_name():
    path = __import__("pathlib").Path(
        "lr-furniture__LR_2026_Pricelist_0126.xlsx"
    )
    assert section_title_from_path(path) == "Price list"


def test_priced_cells_equal_ceil_wholesale_times_2_7():
    for w in (50.0, 722.0, 690.1):
        assert math.ceil(w * 2.7 - 1e-12) == retail_whole_dollar(w, 2.7)


def test_item_number_header_not_emitted_as_wide_row():
    rows = [
        ["Item Number", "Description", "Oak"],
        ["B1", "Bench", 41.0],
    ]
    out = _process_sheet("Prices", rows, multiplier=2.7, spots=[])
    assert all(r.cells[0] != "Item Number" for r in out if r.kind == RowKind.WIDE)

