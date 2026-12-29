"""Guards for the six books repriced from true wholesale workbooks.

Committed PDF checks always run. Workbook match counts skip when the
read-only store files are not on this machine.
"""

from __future__ import annotations

import hashlib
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

PDF_SHA256 = {
    "Glenmont_Furniture_Company.pdf": "0bfbcfcaf87e90c4fd0f62edf6397678adfaf7acf00d1006b729f17b26ae3e5c",
    "Pioneer_Woodworking.pdf": "8e15e626ad44f540f965e2202d10059e4e89058ecf48eb48b898eb902a766730",
    "Beaverdam_Outdoor.pdf": "0a8aab6931681d0c705f232ffabbf50a069b1886de367c0c2a33e3229be88e7d",
}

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
        "$4,500",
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
        "add $324",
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


def test_repriced_pdf_hashes():
    for name, expected in PDF_SHA256.items():
        digest = hashlib.sha256((REPO / "sheets" / name).read_bytes()).hexdigest()
        assert digest == expected, name


def test_unchanged_addons_stay_on_the_committed_pdfs():
    _, glenmont = _body("Glenmont_Furniture_Company.pdf")
    assert "10%" in glenmont and "5%" in glenmont and "15%" in glenmont
    assert "$44" in glenmont and "$33" in glenmont and "$60" in glenmont
    _, rustic = _body("Rustic_Barrel_Designs.pdf")
    assert "Add $135 for Distressing Tables" in rustic
    _, pioneer = _body("Pioneer_Woodworking.pdf")
    assert "For Tack on Fabric Seats Add $95" in pioneer
    assert "With Leather add $324" in pioneer
    assert "With Leather add $405" not in pioneer
    _, country = _body("Country_Hill_Rocker_Shop.pdf")
    assert "Outdoor Finish available, add" in country and "$106" in country


def _pdf_lines(filename: str) -> list[str]:
    _, body = _body(filename)
    return body.splitlines()


def _line_with(lines: list[str], *needles: str) -> str:
    for line in lines:
        if all(needle in line for needle in needles):
            return line
    raise AssertionError(f"no line containing {needles}")


def test_glenmont_review_fixes_keep_columns_and_option_groups():
    lines = _pdf_lines("Glenmont_Furniture_Company.pdf")
    body = "\n".join(lines)
    assert "Belmont Desk with Shelves" in body
    assert not any(line.strip() == "Belmont Desk with Shelves" for line in lines)
    vm = _line_with(lines, "VM212S")
    assert "76" in vm and "$529" in vm and "n/a" in vm
    louisa = _line_with(lines, "CH7568", "Louisa")
    assert "$748" in louisa and "Arden" not in louisa
    assert "$429" in _line_with(lines, "CH7550")
    # Option amounts follow the table group above them.
    text = body
    assert text.index("PRD48724") < text.index("PRD48724") + 400
    prd = text.split("PRD48724", 1)[1][:240]
    assert "$405" in prd
    prs = text.split("PRS42542", 1)[1][:280]
    assert "$203" in prs and "$365" in prs and "Self store leaves not" in prs
    chd = text.split("CHD48724", 1)[1][:200]
    assert "$297" in chd
    bpd = text.split("BPD48724", 1)[1][:200]
    assert "$203" in bpd
    ccs = text.split("CCS42542", 1)[1][:240]
    assert "$230" in ccs and "Self store leaves not" in ccs
    sl = text.split("SL48844", 1)[1][:240]
    assert "$135" in sl and "$392" in sl
    hm = _line_with(lines, "HM1515")
    assert "$4,500" in hm and "$2,992" not in hm


def test_hobby_hill_cheval_and_coffeenook_species_order():
    lines = _pdf_lines("Hobby_Hill_Woodworking.pdf")
    cheval = _line_with(lines, "MOCM", "Elm, Brown Maple")
    assert "$735" in cheval and "$780" in cheval
    assert "$2,226" in _line_with(lines, "COFFEENOOK", "R. 1/4wo")
    plain = next(line for line in lines if "COFFEENOOK" in line and "1/4wo" in line and "R. 1/4wo" not in line)
    assert "$3,332" in plain
    hickory = next(line for line in lines if "COFFEENOOK" in line and line.split()[1:2] == ["Hickory"])
    assert "$2,226" in hickory


def test_pioneer_repeated_names_and_split_barstool_label():
    lines = _pdf_lines("Pioneer_Woodworking.pdf")
    arrow_side = [line for line in lines if "Arrow swivel bar side" in line]
    spindle_bar = [line for line in lines if "Spindle side barchair" in line]
    assert len(arrow_side) >= 2 and "$411" in arrow_side[0] and "$405" in arrow_side[1]
    assert len(spindle_bar) >= 2 and "$395" in spindle_bar[0] and "$388" in spindle_bar[1]
    assert any(line.strip().startswith('30" Solid Barstools') and "Swivel" not in line for line in lines)
    assert any('24" or 30" Swivel round tops' in line for line in lines)
    assert not any('30" Solid Barstools 24"' in line for line in lines)
    assert "With Leather add $324" in "\n".join(lines)
    assert "$356" in _line_with(lines, "Millcreek Arm Chair")


@pytest.mark.skipif(not STORE.is_dir(), reason="wholesale workbooks are not on this machine")
def test_glenmont_price_cells_keep_live_column_positions():
    rows, report = reprice_builder("Glenmont Furniture Company", STORE)
    assert report.unmatched == []
    by_sku = {}
    for row in rows:
        if not row.cells:
            continue
        key = str(row.cells[0])
        by_sku.setdefault(key, row.cells)
    wg = next(cells for key, cells in by_sku.items() if key.startswith("WG5317"))
    assert wg[1] == ""
    assert wg[2] == "$1,085"
    vm = next(cells for key, cells in by_sku.items() if key.startswith("VM212S"))
    assert vm[1] == "76"
    assert vm[2] == "$529"
    assert "n/a" in vm
    table = next(cells for row in rows if row.cells and str(row.cells[0]) == "SL48844" for cells in [row.cells])
    assert table[-1] == "4"
    assert table[2].startswith("$")
    louisa = next(cells for key, cells in by_sku.items() if "Louisa Side Chair w/ Spring Seat" in key)
    assert louisa[1] == ""
    assert louisa[2] == "$748"
    chairs = [
        row.cells
        for row in rows
        if row.cells and str(row.cells[0]).split()[0] in {
            "CH7550", "CH7551", "CH7566", "CH7568", "CH7558", "CH7559",
        }
        and len(row.cells) > 2
        and row.cells[1] == ""
        and str(row.cells[2]).startswith("$")
    ]
    assert chairs
    assert all(cells[1] == "" and str(cells[2]).startswith("$") for cells in chairs)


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
            hm = next(line for line in blob.splitlines() if line.startswith("HM1515"))
            assert "$4,500" in hm and "$2,992" not in hm
        if name == "Beaverdam Outdoor":
            assert "$4,015" in blob and "$4,415" in blob
        if name == "Hobby Hill Woodworking":
            assert "712SB" in blob and "$49" in blob
            assert "Price 2" not in blob
        if name == "Pioneer Woodworking":
            assert "$306" in blob and "$323" in blob and "$384" in blob
            assert "High Arrow arm desk chair w/ gas lift" in blob and "$719" in blob
            assert "With Leather add $324" in blob
            assert "Millcreek Arm Chair" in blob and "$356" in blob
        if name == "Rustic Barrel Designs":
            assert "$3,558" in blob and "$3,488" in blob and "$4,162" in blob
