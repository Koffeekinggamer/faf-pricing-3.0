"""Guards for Viztech day20261129 extraction edge cases (no upload dependency)."""

from __future__ import annotations

import math
import re

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.viztech_book import (
    _eval_round_product_formulas,
    _process_sheet as _process_sheet_main,
)
from scripts.viztech_day20261129 import (
    DAY20261129_PROFILE_BUILDERS,
    SKIP_SHEET_DAY_EXTRA_RE,
    SKIP_SHEET_RE,
    _builder_in_day_profile,
    _detect_finish_cost_layout,
    _drop_row,
    _eval_vlookup_formulas,
    _is_na_cell,
    _is_wholesale_price,
    _order_form_right_panel_start,
    _process_sheet,
    _skip_viztech_sheet_name,
    _stone_surface_price_cols,
    _transform_finish_cost_row,
    _transform_row_prices,
    day20261129_rules_context,
    section_title_from_path,
)

EXPECTED_DAY_PROFILE_BUILDERS = frozenset(
    {
        "Legendary Hardwoods",
        "Lehman's Lawn Furniture",
        "LR Furniture",
        "M&M Enterprises",
    }
)

JERICHO_MASTER_MAIN_SNAPSHOT = [
    ("SUBHEAD", ["Master"]),
    (
        "WIDE",
        [
            "M38",
            "Small Wedge Table",
            '10" front x 18" back',
            "$435",
            "$500",
            "$522",
            "$543",
            "$586",
            "$630",
        ],
    ),
]


def _r(wholesale: float) -> str:
    return f"${retail_whole_dollar(wholesale, 2.7):,}"


def test_day_profile_builder_allowlist_is_exact():
    assert DAY20261129_PROFILE_BUILDERS == EXPECTED_DAY_PROFILE_BUILDERS
    for name in EXPECTED_DAY_PROFILE_BUILDERS:
        assert _builder_in_day_profile(name)
    assert not _builder_in_day_profile("Jericho Woodworking")


def test_wholesale_extensions_only_under_day_profile():
    assert not _is_wholesale_price(-10)
    assert not _is_wholesale_price(0.08)
    assert not _is_wholesale_price(2019.0)
    assert _is_wholesale_price(2019.0, allow_yearish=True)
    with day20261129_rules_context("LR Furniture"):
        assert _is_wholesale_price(-10)
        assert not _is_wholesale_price(0.08)
        assert _is_wholesale_price(2019.0, allow_yearish=True)


def test_yearish_wholesale_prices_in_finished_column_off_profile():
    row = ["KKT", "Chair", 2019.0, 2500.0]
    cells = _transform_row_prices(row, 2.7, {2, 3}, spots=[], item_hint="")
    assert cells[1] == _r(2019.0)


def test_jericho_parse_matches_main_without_profile():
    headers = [
        [None, None, "Size", "Oak", "Br. Maple", "RQSWO", "Ash", "Alder", "QSWO", "Finished\nPrices\nAdd"],
        ["Item No.", "Description", None, None, "Sap Cherry", None, None, None, None, None],
        [None, None, None, None, 1.15, 1.2, 1.25, 1.35, 1.45, None],
    ]
    master_rows = headers + [
        ["M38", "Small Wedge Table", '10" front x 18" back', 161, None, None, None, None, None, 33],
        ["    Tables"],
    ]
    formulas = [[None] * 10 for _ in headers] + [
        [
            None,
            None,
            None,
            None,
            "=ROUND(D4*$E$3,0)",
            "=ROUND(D4*$F$3,0)",
            "=ROUND(D4*$G$3,0)",
            "=ROUND(D4*$H$3,0)",
            "=ROUND(D4*$I$3,0)",
            None,
        ],
        [None] * 10,
    ]
    _eval_round_product_formulas(
        master_rows, formulas, sheet_name="Master", cross={"Master": master_rows}
    )
    out = _process_sheet_main("Master", master_rows, multiplier=2.7, spots=[])
    snap = [(r.kind.name, list(r.cells)) for r in out]
    assert snap == JERICHO_MASTER_MAIN_SNAPSHOT


def test_finish_charge_composes_wood_plus_add():
    """Legendary-style: wood columns are unfinished; retail uses wood + FINISH CHARGE."""
    # Finish-charge header matching is day-pack only.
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
    with day20261129_rules_context("Legendary Hardwoods"):
        layout = _detect_finish_cost_layout(rows, 1)
    assert layout is not None
    assert layout.stain_col == 6
    assert layout.paint_col is None
    with day20261129_rules_context("Legendary Hardwoods"):
        cells = _transform_finish_cost_row(
            rows[1], layout, 2.7, spots=[], item_hint=""
        )
    assert cells[0] == "CV36"
    assert cells[1:] == [_r(111), _r(121), _r(131)]

    with day20261129_rules_context("Legendary Hardwoods"):
        layout2 = _detect_finish_cost_layout(rows, 1)
    assert layout2 is not None


def test_finish_charge_survives_many_data_rows():
    woods = [400.0, 410.0, 420.0, 430.0, 440.0]
    finish = 50.0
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
    with day20261129_rules_context("Legendary Hardwoods"):
        layout = _detect_finish_cost_layout(rows, 2)
    assert layout is not None
    with day20261129_rules_context("Legendary Hardwoods"):
        cells = _transform_finish_cost_row(rows[2], layout, 2.7, spots=[], item_hint="")
    expected = [_r(w + finish) for w in woods]
    assert cells[1:] == expected
    assert cells[1] == _r(450.0)


def test_solid_surface_tops_skip_length_and_sinks():
    stone_prices = [201.0, 202.0, 203.0, 204.0, 205.0, 206.0]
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
            "TOP36",
            "Vanity top",
            "36",
            "36 1/4",
            1,
            *stone_prices,
        ],
    ]
    with day20261129_rules_context("Legendary Hardwoods"):
        stone = _stone_surface_price_cols([rows[0]], len(rows[0]))
    assert stone == {5, 6, 7, 8, 9, 10}
    with day20261129_rules_context("Legendary Hardwoods"):
        wide = _process_sheet("Price Sheet", rows, multiplier=2.7, spots=[])
    priced = [r for r in wide if r.kind == RowKind.WIDE][0]
    prices = [c for c in priced.cells if c.startswith("$")]
    assert prices == [_r(w) for w in stone_prices]
    assert len(prices) == 6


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
    row = ["P58-D", "Desk", 400.0, None, 500.0]
    with day20261129_rules_context("LR Furniture"):
        cells = _transform_row_prices(
            row, 2.7, {2, 3, 4}, spots=[], item_hint=""
        )
    assert cells == ["P58-D", _r(400.0), "", _r(500.0)]


def test_lr_option_code_and_percent_display():
    rows = [
        ["Code", "Description", "Price"],
        ["AJF", "Assembly", 10.0],
        ["Add", "Raised Panel Back", 0.08],
    ]
    with day20261129_rules_context("LR Furniture"):
        out = _process_sheet("Options", rows, multiplier=2.7, spots=[])
    wide = [r for r in out if r.kind == RowKind.WIDE]
    assert wide[0].cells[0] == "AJF"
    assert wide[0].cells[-1] == _r(10.0)
    assert any("8%" in c for r in out for c in r.cells)


def test_mm_order_form_emits_category_size_rows():
    rows = [
        ["Wishing Wells", None, None, None, None, None, None, "23\" Chair", None, None, 50.0],
        ["60\"", None, None, 100.0, None, "$", None, "24\" Chair", None, None, 60.0],
    ]
    with day20261129_rules_context("M&M Enterprises"):
        out = _process_sheet("Wholesale", rows, multiplier=2.7, spots=[])
    wide = [r for r in out if r.kind == RowKind.WIDE]
    assert any(r.cells[:2] == ['Wishing Wells 60"', _r(100.0)] for r in wide)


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
        88.0,
    ]
    assert _order_form_right_panel_start(row) == 7
    with day20261129_rules_context("M&M Enterprises"):
        out = _process_sheet("Wholesale", [row], multiplier=2.7, spots=[])
    assert any(
        r.kind == RowKind.WIDE and "Adi" in r.cells[0] and r.cells[-1] == _r(88.0)
        for r in out
    )
    assert not any(
        r.kind == RowKind.WIDE and r.cells[0] == "Wishing Wells" and _r(88.0) in r.cells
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
    assert not _drop_row(disc, " ".join(disc))
    with day20261129_rules_context("LR Furniture"):
        assert _drop_row(disc, " ".join(disc))


def test_skip_10_percent_list_sheet_name():
    assert not SKIP_SHEET_RE.search("10% List")
    assert SKIP_SHEET_DAY_EXTRA_RE.search("10% List")
    with day20261129_rules_context("LR Furniture"):
        assert _skip_viztech_sheet_name("10% List")


def test_section_title_from_lr_upload_name():
    path = __import__("pathlib").Path(
        "lr-furniture__LR_2026_Pricelist_0126.xlsx"
    )
    assert section_title_from_path(path) == "Price list"


def test_priced_cells_equal_ceil_wholesale_times_2_7():
    """Look-alike wholesales only — not catalog numbers."""
    for w in (51.0, 721.0, 691.0):
        assert math.ceil(w * 2.7 - 1e-12) == retail_whole_dollar(w, 2.7)


def test_day_rules_zero_retail_dash_only_under_profile():
    row = ["P58-D", "Desk", 400.0, 0.0]
    with day20261129_rules_context("LR Furniture"):
        cells = _transform_row_prices(row, 2.7, {2, 3}, spots=[], item_hint="")
    assert cells[1] == _r(400.0)
    assert cells[2] == "—"
    plain = _transform_row_prices(row, 2.7, {2, 3}, spots=[], item_hint="")
    assert plain[2] != "—"


def test_na_first_column_drop_only_under_profile():
    row = ["#N/A", "stray"]
    joined = " ".join(row)
    assert not _drop_row(row, joined)
    with day20261129_rules_context("LR Furniture"):
        assert _drop_row(row, joined)
    assert _is_na_cell("#N/A")


def test_mm_pdf_page_one_has_table_body(tmp_path):
    rows = [
        ProcessedRow(RowKind.TITLE, ["M&M Enterprises Retail Price List"]),
        ProcessedRow(RowKind.BLANK, []),
        ProcessedRow(RowKind.BLANK, []),
        ProcessedRow(RowKind.SECTION, ["Windows"]),
        ProcessedRow(RowKind.WIDE, ["Size", "Cedar", "$135"]),
        ProcessedRow(RowKind.WIDE, ['36"', "$175", "$185"]),
    ]
    pdf = tmp_path / "mm_compact.pdf"
    build_retail_pdf_processed(
        rows,
        builder_name="M&M Enterprises",
        updated="2025-11-01",
        output_path=pdf,
        compact_first_page=True,
    )
    pdfplumber = __import__("pdfplumber")
    with pdfplumber.open(pdf) as doc:
        text = doc.pages[0].extract_text() or ""
    assert "$" in text
    assert "Cedar" in text or "Windows" in text


def test_item_number_header_not_emitted_as_wide_row():
    rows = [
        ["Item Number", "Description", "Oak"],
        ["B1", "Bench", 42.0],
    ]
    out = _process_sheet("Prices", rows, multiplier=2.7, spots=[])
    assert all(r.cells[0] != "Item Number" for r in out if r.kind == RowKind.WIDE)