"""Guards for the West Point, Hickory Lane, and Weavers wholesale reprice.

Workbook matching runs only when the read-only inputs are present. The
committed PDFs are checked in every environment.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from openpyxl import load_workbook

from scripts.wholesale_reprice import (
    DEFAULT_INPUT,
    HICKORY,
    UPDATED,
    WEAVERS,
    _hidden_columns,
    load_west_point_rows,
    match_only,
    retail_once,
    wholesale_decimal,
)
from scripts.west_point_book import process_west_point_pdf
from scripts.dealer_book import RowKind
from scripts.west_point_book import BUILDER as WEST_POINT

REPO = Path(__file__).resolve().parents[1]
INPUT = DEFAULT_INPUT

PDFS = {
    WEST_POINT: REPO / "sheets" / "West_Point_Woodworking.pdf",
    HICKORY: REPO / "sheets" / "Hickory_Lane_Woodworking.pdf",
    WEAVERS: REPO / "sheets" / "Weavers_Custom_Finishing.pdf",
}

_CENTS = re.compile(r"\$\d[\d,]*\.\d")
_FORBIDDEN = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|suggested|unfinished)\b"
    r"|net\s*30|net\s*price|call\s+for|contact\s+us|quick\s*ship",
    re.I,
)


def _body(path: Path) -> str:
    with pdfplumber.open(path) as doc:
        return "\n".join((page.extract_text() or "") for page in doc.pages)


def test_retail_is_decimal_ceil_once_after_float_cleanup():
    assert wholesale_decimal(163.0644) == Decimal("163.0644")
    assert wholesale_decimal(248.059014) == Decimal("248.059014")
    assert retail_once(629) == 1699
    assert retail_once(964) == 2603
    assert retail_once(163.0644) == 441
    assert retail_once(184.2824) == 498
    assert retail_once(248.059014) == 670
    assert retail_once(419) == 1132
    assert retail_once(867) == 2341
    assert retail_once(1106) == 2987
    assert retail_once(120) == 324
    assert retail_once(75) == 203
    assert retail_once(30) == 81
    assert retail_once(50) == 135
    assert retail_once(40) == 108
    assert retail_once(100) == 270
    assert retail_once(130) == 351
    assert retail_once(89) == 241
    assert retail_once(107) == 289
    assert retail_once(116) == 314


def test_catalog_dates_and_multiplier_stay_put():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for name in (WEST_POINT, HICKORY, WEAVERS):
        assert builders[name]["updated"] == UPDATED == "2026-12-28"
        assert multipliers[name] == 2.7


def test_committed_pdfs_show_once_marked_spots_and_unchanged_addons():
    west = _body(PDFS[WEST_POINT])
    assert "Solid top 30 x 42 in. $1,699" in west
    assert "$2,603" in west
    assert "Add $324" in west
    assert "There is a $203 minimum charge for a customization." in west
    addison = west.split("ADDISON SINGLE", 1)[1]
    addison_solid = next(line for line in addison.splitlines() if "Solid top 30 x 42" in line)
    assert "$1,699" in addison_solid
    assert "$4,588" not in addison_solid

    hickory = _body(PDFS[HICKORY])
    assert "Richfield Side Chair $441" in hickory
    assert "Richfield Arm Chair $498" in hickory
    assert '24" Richfield Side Swivel Barstool $670' in hickory
    assert "For Fabric Seat, add $81" in hickory or "For Fabric Seat, Add $81" in hickory
    assert "$135" in hickory and "$108" in hickory
    assert "$1,210" not in hickory
    assert "$1,842" not in hickory

    west_pages = []
    with pdfplumber.open(PDFS[WEST_POINT]) as doc:
        west_pages = [(page.extract_text() or "") for page in doc.pages]
    alana = next(text for text in west_pages if "ALANA SINGLE PEDESTAL" in text)
    assert "2-12 in. leaves 54 x 54 in. $3,087" in alana
    assert "5-12 in. leaves 48 in. $1,350" in west
    mccoy = next(text for text in west_pages if "McCOY BENCH" in text)
    assert "Solid top 12 1/2 x 72 in." in mccoy
    lamesa = next(text for text in west_pages if "LAMESA TRESTLE" in text)
    lamesa_row = next(line for line in lamesa.splitlines() if "Solid top 42 x 72" in line)
    assert "$4,326" in lamesa_row
    assert "N/A" in lamesa_row
    assert "$4,393" not in lamesa_row
    fabric = next(text for text in west_pages if "Fabric and leather bench tops" in text)
    assert "$227" in fabric and "$454" in fabric and "$284" in fabric
    assert "$905 plus a $284 upcharge, $1,189" in fabric

    weavers = _body(PDFS[WEAVERS])
    assert "1-ASQ Coffee Table" in weavers and "$1,132" in weavers
    assert "42x60 HH ST Solid Top 42x60 $2,341" in weavers
    assert "HHDR Dresser 20 x 66 x 36 in. high $2,987" in weavers
    assert "Doors on Bottom Only Add $270" in weavers
    assert "Leather Add $351" in weavers
    assert "50-S Sofa Server" in weavers
    assert "$241" in weavers and "$289" in weavers and "$314" in weavers
    assert "51-N Plant Stand" in weavers and "$276" in weavers
    assert "$3,054" not in weavers
    assert "$6,321" not in weavers
    assert re.search(r"quick\s*ship", weavers, re.I) is None
    assert "AR SC Side Chair $416 $465 $540" in weavers
    assert "AR SC Side Chair $416 $416" not in weavers
    weaver_pages = []
    with pdfplumber.open(PDFS[WEAVERS]) as doc:
        weaver_pages = [(page.extract_text() or "") for page in doc.pages]
    harvest_main = next(
        text for text in weaver_pages if "Harvest Tables" in text and "36x48 HV ST Solid Top 36x48" in text
    )
    assert "36x48 HV ST Solid Top 36x48 $1,159 $1,391 $1,507" in harvest_main
    chairs_main = next(text for text in weaver_pages if "Harvest Chairs" in text and "2S HV SC Slat Side" in text)
    assert "2S HV SC Slat Side 2 $416 $465 $540" in chairs_main
    hvmr = next(text for text in weaver_pages if "HVMR Mirror" in text)
    assert "HVMR Mirror 52 in. wide x 38 in. high $640 $705 $767 $832" in hvmr
    assert "HVMR Mirror 52 in. wide x 32 in. high $584 $643 $700 $759" in hvmr
    assert "HVMR wide Mirror" not in hvmr
    assert re.search(r"HVMR Mirror[^\n]*\b259\b", hvmr) is None
    harvest_after = [
        text
        for text in weaver_pages
        if "36x48 HV ST Solid Top 36 x 48" in text or "2S HV SC slat Side Chair" in text
    ]
    after_blob = "\n".join(harvest_after)
    assert "36x48 HV ST Solid Top 36 x 48 $1,159 $1,391 $1,669" in after_blob
    assert "2S HV SC slat Side Chair 2 n/a n/a $557" in after_blob
    assert "3S HV SC slat Side Chair 3 n/a $465 n/a" in after_blob
    assert "55 HV SC slat Side Chair 5 $416 n/a n/a" in after_blob
    assert "HV BT SC Bow Top Side Chair n/a $465 n/a" in after_blob

    for name, path in PDFS.items():
        body = _body(path)
        assert _CENTS.search(body) is None, name
        assert "\u2014" not in body and "\u2013" not in body
        if name != WEST_POINT:
            assert _FORBIDDEN.search(body) is None, name


@pytest.mark.skipif(not INPUT.is_dir(), reason="wholesale workbooks are not in this environment")
def test_every_priced_row_matches_a_visible_workbook_cell():
    report = match_only(INPUT)
    expected = {
        WEST_POINT: (1904, 5248),
        HICKORY: (503, 2021),
        WEAVERS: (1865, 6006),
    }
    for name, (rows, cells) in expected.items():
        stats = report[name]
        assert stats["unmatched_count"] == 0, stats["unmatched"]
        assert stats["matched_rows"] == stats["priced_rows"] == rows
        assert stats["priced_cells"] == cells
        assert stats["matched_cells"] >= cells
    assert report[WEST_POINT]["addons_kept"] >= 2
    assert report[HICKORY]["addons_kept"] >= 3
    assert report[WEAVERS]["addons_kept"] >= 2


@pytest.mark.skipif(not INPUT.is_dir(), reason="wholesale workbooks are not in this environment")
def test_hidden_column_ranges_and_west_point_source_cells():
    west = load_workbook(INPUT / "West_Point_2026_Wholesale_values_only.xlsx")
    hidden = _hidden_columns(west["Finished & Unfinished Prices"])
    assert {"E", "F", "G", "K", "L", "M"} <= hidden
    quick = load_workbook(INPUT / "Weavers_2026_June10_Wholesale_values_only.xlsx")
    assert {"D", "E", "M", "N", "O", "P"} <= _hidden_columns(quick["Quick Ship"])
    rows, extras = load_west_point_rows(INPUT / "West_Point_2026_Wholesale_values_only.xlsx")
    fabric = extras["fabric"][0]
    assert [cell.cell for cell in fabric.prices] == ["H174", "N174", "Q174"]
    denver = next(rec for rec in rows if rec.row == 1505)
    assert denver.prices[0].cell == "N1505"
    assert denver.prices[0].wholesale == 335
    chart = next(rec for rec in rows if rec.row == 218)
    assert chart.prices[0].wholesale == 500
    leaves = next(rec for rec in rows if rec.row == 360)
    assert leaves.prices[0].wholesale == 1143
    mccoy = next(rec for rec in rows if rec.row == 2704)
    assert "12" in mccoy.size
    lamesa = next(rec for rec in rows if rec.row == 2182)
    assert lamesa.prices[1].cell == "O2182"
    assert lamesa.prices[1].wholesale == 1602


@pytest.mark.skipif(not INPUT.is_dir(), reason="wholesale workbooks are not in this environment")
def test_west_point_layout_prices_are_about_two_point_seven_times_new_prices():
    layout, _stats = process_west_point_pdf(INPUT / "layout-sources" / "west-point-2026.pdf")
    from scripts.wholesale_reprice import reprice_west_point

    repriced, _match = reprice_west_point(
        INPUT / "layout-sources" / "west-point-2026.pdf",
        INPUT / "West_Point_2026_Wholesale_values_only.xlsx",
    )

    def item_prices(rows):
        found = []
        for row in rows:
            if row.kind != RowKind.WIDE or str(row.cells[0]) in {"Item", "Size"}:
                continue
            if "**Note" in " ".join(str(c) for c in row.cells):
                continue
            dollars = [c for c in row.cells if str(c).startswith("$")]
            if dollars:
                found.append(dollars)
        return found

    old_rows = item_prices(layout)
    new_rows = item_prices(repriced)
    assert len(old_rows) == len(new_rows)
    for old, new in zip(old_rows, new_rows):
        assert len(old) == len(new)
        for before, after in zip(old, new):
            ratio = int(before.replace("$", "").replace(",", "")) / int(
                after.replace("$", "").replace(",", "")
            )
            assert 2.55 <= ratio <= 2.85
