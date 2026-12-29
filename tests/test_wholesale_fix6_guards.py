"""Guards for the six books repriced from true wholesale workbooks.

Committed PDF checks always run. Workbook match counts skip when the
read-only store files are not on this machine.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from scripts.wholesale_fix6_reprice import (
    DEFAULT_STORE,
    clean_decimal,
    format_percent,
    reprice_builder,
    retail_ceil,
)

REPO = Path(__file__).resolve().parents[1]
STORE = DEFAULT_STORE

PAGE_COUNTS = {
    "Glenmont_Furniture_Company.pdf": 90,
    "Beaverdam_Outdoor.pdf": 10,
    "Country_Hill_Rocker_Shop.pdf": 2,
    "Hobby_Hill_Woodworking.pdf": 14,
    "Pioneer_Woodworking.pdf": 12,
    "Rustic_Barrel_Designs.pdf": 10,
}

SPOTS = {
    "Glenmont_Furniture_Company.pdf": (
        "CR2399",
        "$2,757",
        "$405",
        "SL3648S",
        "$1,500",
        "VM212S",
        "$529",
        "CUSTPAINT",
        "$230",
        "BEDPLT",
        "$270",
        "Hand planed top",
        "$392",
        "BL2111",
        "CH7550",
        'add 6" to height',
        "$49",
        "$27",
        "$2,992",
    ),
    "Beaverdam_Outdoor.pdf": (
        "SU-BT10",
        "$4,015",
        "$4,415",
        "SU-DT10",
        "$3,192",
        "$3,537",
        "BA-CH-BA",
        "$929",
        "CCE-SH-24X68",
        "$203",
        "$219",
    ),
    "Country_Hill_Rocker_Shop.pdf": (
        "Glider",
        "$748",
        "Regular Split Hickory Rocker",
        "$492",
        "$543",
        "$2,228",
        "Seat and Back Combo",
        "$257",
        "$106",
    ),
    "Hobby_Hill_Woodworking.pdf": (
        "712SB",
        "$49",
        "$185",
        "3 Foot",
        "$252",
        "Pie Safes - Finished",
        "$979",
        "Pegs- add $3 each",
        "$44",
        "$68",
        "$60",
        "$135",
        "$14",
    ),
    "Pioneer_Woodworking.pdf": (
        "Millcreek Side Chair",
        "$306",
        "EWC Side # 66",
        "$323",
        "Two Slat swivel bar side",
        "$384",
        "High Arrow arm desk chair w/ gas lift",
        "$719",
        "Splendor side with fabric",
        "$621",
        "Add $95",
        "Add $122",
        "Add $108",
        "Add $3",
        "add $405",
        "add $27",
    ),
    "Rustic_Barrel_Designs.pdf": (
        "149",
        "$3,558",
        "150",
        "$3,488",
        "501",
        "$2,646",
        "$613",
        "$135",
        "$68",
        "$4,162",
    ),
}

UPDATED = {
    "Glenmont Furniture Company": "2026-12-28",
    "Beaverdam Outdoor": "2026-12-28",
    "Country Hill Rocker Shop": "2026-12-28",
    "Hobby Hill Woodworking": "2026-12-28",
    "Pioneer Woodworking": "2026-12-28",
    "Rustic Barrel Designs": "2026-12-28",
}

_CENTS = re.compile(r"\$\d[\d,]*\.\d")
_BAD_MONEY = re.compile(r"\$\d+,\$")


def _body(filename: str) -> tuple[int, str]:
    path = REPO / "sheets" / filename
    with pdfplumber.open(path) as doc:
        text = "\n".join((page.extract_text() or "") for page in doc.pages)
        return len(doc.pages), text


def test_retail_ceil_strips_float_noise_and_rounds_once():
    assert retail_ceil(clean_decimal(1021.0095)) == 2757
    assert retail_ceil(clean_decimal(555.45)) == 1500
    assert retail_ceil(clean_decimal(85)) == 230
    assert retail_ceil(Decimal("78.0141") + Decimal("35")) == 306
    assert format_percent(Decimal("0.1")) == "10%"
    assert format_percent(Decimal("0.05")) == "5%"


def test_committed_pdfs_show_repriced_spots_and_dates():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for name, updated in UPDATED.items():
        assert builders[name]["updated"] == updated
        assert multipliers[name] == 2.7
    for filename, spots in SPOTS.items():
        pages, body = _body(filename)
        assert pages == PAGE_COUNTS[filename]
        assert _CENTS.search(body) is None
        assert _BAD_MONEY.search(body) is None
        assert "UNF FIN" not in body
        assert "Price 2" not in body
        for token in spots:
            assert token in body, f"{filename} missing {token}"
    _, hobby = _body("Hobby_Hill_Woodworking.pdf")
    assert "1HCHM" in hobby and "$39" in hobby
    assert "$7,444" not in _body("Glenmont_Furniture_Company.pdf")[1]
    assert "$9,634" not in _body("Beaverdam_Outdoor.pdf")[1]
    assert "$2,020" not in _body("Country_Hill_Rocker_Shop.pdf")[1]
    assert "$9,607" not in _body("Rustic_Barrel_Designs.pdf")[1]


def test_unchanged_addons_stay_on_the_committed_pdfs():
    _, glenmont = _body("Glenmont_Furniture_Company.pdf")
    assert "10%" in glenmont and "5%" in glenmont and "15%" in glenmont
    assert "$44" in glenmont and "$33" in glenmont and "$60" in glenmont
    _, rustic = _body("Rustic_Barrel_Designs.pdf")
    assert "Add $135 for Distressing Tables" in rustic
    _, pioneer = _body("Pioneer_Woodworking.pdf")
    assert "For Tack on Fabric Seats Add $95" in pioneer
    assert "With Leather add $405" in pioneer
    _, country = _body("Country_Hill_Rocker_Shop.pdf")
    assert "Outdoor Finish available, add" in country and "$106" in country


@pytest.mark.skipif(not STORE.is_dir(), reason="wholesale workbooks are not on this machine")
def test_workbook_match_counts_and_expected_rows():
    expected_min = {
        "Glenmont Furniture Company": 1000,
        "Beaverdam Outdoor": 483,
        "Country Hill Rocker Shop": 52,
        "Hobby Hill Woodworking": 441,
        "Pioneer Woodworking": 1113,
        "Rustic Barrel Designs": 170,
    }
    for name, minimum in expected_min.items():
        rows, report = reprice_builder(name, STORE)
        assert report.unmatched == [], name
        assert report.matched >= minimum, (name, report.matched, report.total)
        assert report.matched == report.total or name == "Glenmont Furniture Company"
        blob = "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)
        if name == "Glenmont Furniture Company":
            assert "CR2399" in blob and "$2,757" in blob and "$405" in blob
            assert "$1,500" in blob and "$230" in blob
        if name == "Beaverdam Outdoor":
            assert "$4,015" in blob and "$4,415" in blob
        if name == "Hobby Hill Woodworking":
            assert "712SB" in blob and "$49" in blob
            assert "Price 2" not in blob
        if name == "Pioneer Woodworking":
            assert "$306" in blob and "$323" in blob and "$384" in blob
            assert "High Arrow arm desk chair w/ gas lift" in blob and "$719" in blob
        if name == "Rustic Barrel Designs":
            assert "$3,558" in blob and "$3,488" in blob and "$4,162" in blob
