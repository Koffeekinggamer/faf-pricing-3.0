"""Guards for the Savannah Batch C retail price lists.

The staged workbooks stay outside git. Regen checks skip when those files
are not on the machine. The committed PDFs are always checked.
"""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import (
    ADD_UPCHARGE_EXEMPT_PDFS,
    CALL_FOR_CONTACT_EXEMPT_PDFS,
)
from scripts.savannah_batch_c_books import (
    BUILDERS,
    MULTIPLIER,
    UPDATED,
    _blank_outlier_prices,
    default_sources,
    process_builder,
    retail_ceil,
    write_retail_pdf,
)

REPO = Path(__file__).resolve().parents[1]

FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|suggested|unfinished|quick\s*ships?|quickships?)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|\bcontact\b",
    re.I,
)
DASH_RE = re.compile(r"[\u2010-\u2015\u2212]|--")
CENTS_RE = re.compile(r"\.00\b")

PAGE_COUNTS = {
    "sheets/Y_T_Woodcraft.pdf": 97,
    "sheets/Five_Star_Tables.pdf": 105,
    "sheets/Meadow_Lane_Furniture.pdf": 66,
    "sheets/Meadow_Lane_Wood.pdf": 13,
    "sheets/Millwood_Quality_Furniture.pdf": 40,
    "sheets/Old_Town_Oak.pdf": 13,
}

SPOTS = {
    "Y&T Woodcraft": ("1-20, 1-40, 1-60, 1-80", "$719", "Prime:"),
    "Five Star Tables": ("Double Pedestal with Four Feet", "$1,538", "Tables are priced in Oak"),
    "Meadow Lane Furniture": ("B-00", "$599", "Depth"),
    "Meadow Lane Wood": ("MLW20HTW", "$1,150", "Clear Hard"),
    "Millwood Quality Furniture": ("70-1", "$1,558", "Br. Maple"),
    "Old Town Oak": ("101", "Mission Crib", "$2,849", "QSWO"),
}

CONTINUATION = {
    "Y&T Woodcraft": ("Prime:", "Item"),
    "Five Star Tables": ("Oak", "Size"),
    "Meadow Lane Furniture": ("Red", "Maple", "Depth"),
    "Meadow Lane Wood": ("Oak", "Sap Cherry", "Clear Hard"),
    "Millwood Quality Furniture": ("Oak", "Item"),
    "Old Town Oak": ("Sap Cherry", "Brown", "QSWO"),
}


def _pdf_pages(pdf: Path) -> list[str]:
    with pdfplumber.open(pdf) as doc:
        return [page.extract_text() or "" for page in doc.pages]


def _norm_space(text: str) -> str:
    return re.sub(r"\s+", " ", text)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources()[key].values())


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(266.053788, MULTIPLIER) == 719
    assert retail_ceil(2358.49614, MULTIPLIER) == 6368
    assert retail_ceil(2281.3791, MULTIPLIER) == 6160
    assert retail_ceil(221.55, MULTIPLIER) == 599


def test_outlier_check_blanks_only_the_bad_middle_price():
    kept, blanked = _blank_outlier_prices([1122.66, 112.266, 1369.872])
    assert blanked == [1]
    assert kept[1] is None
    assert kept[0] == 1122.66 and kept[2] == 1369.872

    high, high_blanked = _blank_outlier_prices([199, 2331, 231, 215])
    assert high_blanked == [1]
    assert high[1] is None
    assert high[0] == 199 and high[2] == 231


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        assert entry["updated"] == UPDATED == "2026-12-19"
        assert multipliers[spec["name"]] == 2.7
        pdf_name = Path(spec["pdf"]).name
        assert pdf_name not in CALL_FOR_CONTACT_EXEMPT_PDFS
        assert pdf_name not in ADD_UPCHARGE_EXEMPT_PDFS


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_committed_pdf_headers_wording_and_spots(spec):
    pdf = REPO / spec["pdf"]
    pages = _pdf_pages(pdf)
    blob = "\n".join(pages)
    flat = _norm_space(blob)
    assert len(pages) == PAGE_COUNTS[spec["pdf"]]
    assert spec["title"] in blob
    assert "Updated Dec 19, 2026" in blob
    assert spec["subtitle"] in blob
    assert not FORBIDDEN_RE.search(blob)
    assert not DASH_RE.search(blob)
    assert not CENTS_RE.search(blob)
    assert all(page.strip() for page in pages)
    for token in SPOTS[spec["name"]]:
        assert token in flat, token

    markers = CONTINUATION[spec["name"]]
    headed = [
        text
        for text in pages
        if "$" in text and all(marker in _norm_space(text) for marker in markers)
    ]
    assert len(headed) >= 2


def test_yt_prime_header_repeats_and_quick_ship_is_gone():
    pages = _pdf_pages(REPO / "sheets" / "Y_T_Woodcraft.pdf")
    catalog = [text for text in pages if "1-20, 1-40" in text or "TV STANDS" in text]
    assert catalog
    assert all(
        "Prime:" in _norm_space(text) and "Rustic QSWO" in _norm_space(text)
        for text in catalog
    )
    blob = "\n".join(pages)
    assert "quick ship" not in blob.casefold()
    assert "25%" in blob and "20%" in blob
    assert "Finished Backs on Desks" in blob
    assert "8 Yds" in blob and "-$135" in blob


def test_five_star_repeats_oak_and_wormy_maple_notes():
    pages = _pdf_pages(REPO / "sheets" / "Five_Star_Tables.pdf")
    dining = [text for text in pages if "Double Pedestal with Four Feet" in text]
    assert dining
    assert all("Tables are priced in Oak" in text for text in dining)
    leaves = [text for text in pages if "End Extension Leaves" in text and "$" in text]
    assert len(leaves) >= 2
    assert all("Wormy Maple" in text for text in leaves)
    chairs = [text for text in pages if "Style" in text and "Hickory" in text and "Elm" in text]
    assert len(chairs) >= 2
    blob = "\n".join(pages)
    assert "quick ship" not in blob.casefold()
    assert "76C Mission arm (Cherry): price pending vendor confirmation." in blob
    assert "$6,294" not in blob


def test_meadow_lane_books_use_column_headers_not_margin_lists():
    mlf = _pdf_pages(REPO / "sheets" / "Meadow_Lane_Furniture.pdf")
    priced = [text for text in mlf if "B-00" in text or "I-33" in text]
    assert priced
    for text in priced:
        flat = _norm_space(text)
        assert "Red" in flat and "Oak" in flat and "Hard" in flat and "Maple" in flat
        assert not re.search(r"(?m)^[DWH]$", text)
    blob = "\n".join(mlf)
    assert "quick ship" not in blob.casefold()

    mlw = "\n".join(_pdf_pages(REPO / "sheets" / "Meadow_Lane_Wood.pdf"))
    assert "#1103 Belamar Wine Cabinet (Sap Cherry, Rustic Cherry, Rustic QSWO, Brown Maple): price pending vendor confirmation." in mlw
    assert "$14 per door" in mlw
    assert "N/C" in mlw


def test_millwood_headers_and_single_power_codes():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Millwood_Quality_Furniture.pdf"))
    flat = _norm_space(blob)
    assert "85-Power" in flat
    assert "85-Power | 85-Power" not in flat
    assert "40-1" in flat and "$797" in flat and "$1,113" in flat
    assert "Hickory" in flat and "Cherry" in flat


def test_old_town_finished_headers_repeat():
    pages = _pdf_pages(REPO / "sheets" / "Old_Town_Oak.pdf")
    priced = [text for text in pages if "Mission Crib" in text or "McCoy" in text]
    assert len(priced) >= 2
    for text in priced:
        flat = _norm_space(text)
        assert "Sap Cherry" in flat
        assert "Brown" in flat and "Maple" in flat
        assert "White" in flat and "Oak" in flat
        assert "QSWO" in flat
    blob = "\n".join(pages).casefold()
    assert "unfinished" not in blob
    assert "soft close" in blob


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_regen_matches_committed_pdf(spec, tmp_path: Path):
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} workbooks are not on this machine")
    rows = process_builder(spec["key"])
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_retail_pdf(spec["key"], rows, first)
    write_retail_pdf(spec["key"], rows, second)
    committed = (REPO / spec["pdf"]).read_bytes()
    assert first.read_bytes() == second.read_bytes() == committed
