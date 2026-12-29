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
from scripts.wholesale_reprice import (
    DEFAULT_INPUT,
    HICKORY,
    UPDATED,
    WEAVERS,
    match_only,
    retail_once,
    wholesale_decimal,
)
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
