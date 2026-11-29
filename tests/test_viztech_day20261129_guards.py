"""Guards for Viztech day20261129 extraction edge cases (no upload dependency)."""

from __future__ import annotations

import math
import re

from scripts.dealer_book import RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_book import (
    SKIP_SHEET_RE,
    _detect_finish_cost_layout,
    _drop_row,
    _eval_vlookup_formulas,
    _order_form_right_panel_start,
    _process_sheet,
    _stone_surface_price_cols,
    _transform_finish_cost_row,
    _transform_row_prices,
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
        [
            "ID#",
            "Description",
            "Width",
            "Length",
            "Sinks",
            "Nublado",
            "Rice Cookie",
            "Cascade Black",
            "Romano",
            "Deep Black Quartz",
            "Weathered Aggregate",
        ],
        ["TOP36", "Vanity top", "36", 37, 1, 200.0, 201.0, 202.0, 203.0, 204.0, 205.0],
    ]
    layout = _detect_finish_cost_layout(rows, 1)
    assert layout is not None
    assert layout.stain_col == 6
    assert layout.paint_col is None
    cells = _transform_finish_cost_row(
        rows[1], layout, 2.7, spots=[], item_hint=""
    )
    assert cells[0] == "CV36"
    assert cells[1:] == [_r(111), _r(121), _r(131)]

    # Second wood block row still composes (header must not use stone band below).
    layout2 = _detect_finish_cost_layout(rows, 1)
    assert layout2 is not None


def test_finish_charge_survives_many_data_rows():
    woods = [
        1179.35,
        1271.5,
        1374.2,
        1491.8,
        1678.5,
    ]
    finish = 183.34
    rows = [
        [
            "ID#",
            "Description",
            None,
            "Cherry",
            "Brown Maple",
            "Quartersawn Oak",
            "Rough Sawn Hickory",
            "Rough Sawn Maple",
            "FINISH CHARGE",
            "ADD below to finish charge for paint, stain",
        ],
        ["LMMIR", "Mirror", None, 160.26, 173.33, 182.33, 197.54, 217.53, 49, 11.3],
        ["CELV60NT", "Vanity", "60", *woods, finish, 11.3],
    ]
    layout = _detect_finish_cost_layout(rows, 2)
    assert layout is not None
    cells = _transform_finish_cost_row(rows[2], layout, 2.7, spots=[], item_hint="")
    expected = [_r(w + finish) for w in woods]
    assert cells[1:] == expected
    assert cells[1] == "$3,680"


def test_solid_surface_tops_skip_length_and_sinks():
    rows = [
        [
            "ID#",
            "Description",
            "Width",
            "Length",
            "Sinks",
            "Nublado",
            "Rice Cookie",
            "Cascade Black",
            "Romano",
            "Deep Black Quartz",
            "Weathered Aggregate",
        ],
        [
            "RTLV36NT",
            "Vanity top",
            "36",
            "36 1/4",
            1,
            673.62,
            676.71,
            673.62,
            676.71,
            676.71,
            696.32,
        ],
    ]
    stone = _stone_surface_price_cols([rows[0]], len(rows[0]))
    assert stone == {5, 6, 7, 8, 9, 10}
    wide = _process_sheet("Price Sheet", rows, multiplier=2.7, spots=[])
    priced = [r for r in wide if r.kind == RowKind.WIDE][0]
    prices = [c for c in priced.cells if c.startswith("$")]
    assert prices == ["$1,819", "$1,828", "$1,819", "$1,828", "$1,828", "$1,881"]
    assert "$3" not in prices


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


def test_lr_keeps_blank_wood_slots_between_prices():
    row = ["P58-D", "Desk", 448.2, None, 613.4]
    cells = _transform_row_prices(
        row, 2.7, {2, 3, 4}, spots=[], item_hint=""
    )
    assert cells == ["P58-D", "$1,211", "", "$1,657"]


def test_lr_option_code_and_percent_display():
    rows = [
        ["Code", "Description", "Price"],
        ["AJF", "Assembly", 12.2],
        ["Add", "Raised Panel Back", 0.12],
    ]
    out = _process_sheet("Options", rows, multiplier=2.7, spots=[])
    wide = [r for r in out if r.kind == RowKind.WIDE]
    assert wide[0].cells[0] == "AJF"
    assert wide[0].cells[-1] == "$33"
    assert any("12%" in c for r in out for c in r.cells)


def test_mm_order_form_emits_category_size_rows():
    rows = [
        ["Wishing Wells", None, None, None, None, None, None, "23\" Chair", None, None, 50.0],
        ["60\"", None, None, 375, None, "$", None, "24\" Chair", None, None, 60.0],
    ]
    out = _process_sheet("Wholesale", rows, multiplier=2.7, spots=[])
    wide = [r for r in out if r.kind == RowKind.WIDE]
    assert any(r.cells[:2] == ['Wishing Wells 60"', "$1,013"] for r in wide)


def test_mm_order_form_splits_without_left_price():
    row = [
        "Wishing Wells",
        None,
        None,
        None,
        None,
        None,
        None,
        "23\" Adi. Stationary Chair",
        None,
        None,
        None,
        103.0,
    ]
    assert _order_form_right_panel_start(row) == 7
    out = _process_sheet("Wholesale", [row], multiplier=2.7, spots=[])
    assert any(
        r.kind == RowKind.WIDE and "Adi" in r.cells[0] and r.cells[-1] == "$279"
        for r in out
    )
    assert not any(
        r.kind == RowKind.WIDE and r.cells[0] == "Wishing Wells" and "$279" in r.cells
        for r in out
    )
    assert any(r.kind == RowKind.PROSE and "Wishing Wells" in r.cells[0] for r in out)


def test_drop_client_portal_and_subtract_note():
    portal = [
        "Please complete the CAPTCHA before file downloads.",
        "Choose open or save when prompted.",
    ]
    assert _drop_row(portal, " ".join(portal))
    disc = ["Subtract 10% for products"]
    assert _drop_row(disc, " ".join(disc))


def test_skip_10_percent_list_sheet_name():
    assert SKIP_SHEET_RE.search("10% List")


def test_section_title_from_lr_upload_name():
    path = __import__("pathlib").Path(
        "lr-furniture__LR_2026_Pricelist_0126.xlsx"
    )
    assert section_title_from_path(path) == "Price list"


def test_priced_cells_equal_ceil_wholesale_times_2_7():
    """Look-alike wholesales only — not catalog numbers."""
    for w in (51.0, 721.0, 691.0):
        assert math.ceil(w * 2.7 - 1e-12) == retail_whole_dollar(w, 2.7)


def test_item_number_header_not_emitted_as_wide_row():
    rows = [
        ["Item Number", "Description", "Oak"],
        ["B1", "Bench", 42.0],
    ]
    out = _process_sheet("Prices", rows, multiplier=2.7, spots=[])
    assert all(r.cells[0] != "Item Number" for r in out if r.kind == RowKind.WIDE)