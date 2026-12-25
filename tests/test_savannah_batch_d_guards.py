"""Guards for the Savannah Batch D retail price lists.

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
from scripts.savannah_batch_d_books import (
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
    "sheets/Country_View_Oak.pdf": 141,
    "sheets/Dover_Road_Wood.pdf": 51,
    "sheets/Farmside_Woodworking.pdf": 32,
    "sheets/Meadow_Wood.pdf": 97,
    "sheets/Nisley_Cabinet_LLC.pdf": 79,
}

SPOTS = {
    "Country View Oak": ('36" X 48"', "$964", "QSWO, Hickory", "Hard", "Maple", "Walnut"),
    "Dover Road Wood": ("FaVa12", "$689", "PRICE A", "PRICE B", "PRICE C"),
    "Farmside Woodworking": ("#1000SET", "$12,407", "$10,341", "$11,470", "$405"),
    "Meadow Wood": ("BMNS3D-HP", "$1,510", "Paint"),
    "Nisley Cabinet LLC": ("AL-4039", "$1,110", "PF-401", "Oak, Brown Maple", "532-SR-K", "$2,044", "420-SR-F", "$2,849"),
}

CONTINUATION = {
    "Country View Oak": ("Oak", "Cherry", "Walnut"),
    "Dover Road Wood": ("PRICE A", "PRICE B", "PRICE C"),
    "Farmside Woodworking": ("Oak", "Maple", "Cherry"),
    "Meadow Wood": ("Oak", "Cherry", "Paint"),
    "Nisley Cabinet LLC": ("Oak", "Cherry", "Walnut"),
}


def _pdf_pages(pdf: Path) -> list[str]:
    with pdfplumber.open(pdf) as doc:
        return [page.extract_text() or "" for page in doc.pages]


def _norm_space(text: str) -> str:
    return re.sub(r"\s+", " ", text)


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources()[key].values())


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(357, MULTIPLIER) == 964
    assert retail_ceil(255, MULTIPLIER) == 689
    assert retail_ceil(50, MULTIPLIER) == 135
    assert retail_ceil(150, MULTIPLIER) == 405


def test_outlier_check_blanks_only_the_bad_middle_price():
    kept, blanked = _blank_outlier_prices([1122.66, 112.266, 1369.872])
    assert blanked == [1]
    assert kept[1] is None
    high, high_blanked = _blank_outlier_prices([199, 2331, 231, 215])
    assert high_blanked == [1]
    assert high[1] is None


def test_builders_index_dates_and_multipliers():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    for spec in BUILDERS:
        entry = builders[spec["name"]]
        assert entry["pdf"] == spec["pdf"]
        expected_updated = "2026-12-25" if spec["key"] == "nisley" else UPDATED
        assert entry["updated"] == expected_updated
        if spec["key"] != "nisley":
            assert UPDATED == "2026-12-20"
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
    expected_banner = "Updated Dec 25, 2026" if spec["key"] == "nisley" else "Updated Dec 20, 2026"
    assert expected_banner in blob
    assert spec["subtitle"] in blob
    assert not FORBIDDEN_RE.search(blob)
    assert not DASH_RE.search(blob)
    assert not CENTS_RE.search(blob)
    assert all(page.strip() for page in pages)
    assert "#N/A" not in blob
    assert "FORMULA LINE" not in blob.upper()
    for token in SPOTS[spec["name"]]:
        assert token in flat, token

    markers = CONTINUATION[spec["name"]]
    headed = [
        text
        for text in pages
        if "$" in text and all(marker in _norm_space(text) for marker in markers)
    ]
    assert len(headed) >= 2


def test_farmside_item_tables_stay_retail_and_drop_unfinished():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Farmside_Woodworking.pdf"))
    flat = _norm_space(blob)
    assert "$12,407" in flat and "$10,341" in flat and "$11,470" in flat
    assert "$33,499" not in flat
    assert "unfinished" not in blob.casefold()
    assert "Finished Finished" not in blob
    pages = _pdf_pages(REPO / "sheets" / "Farmside_Woodworking.pdf")
    priced = [text for text in pages if "#1000SET" in text or "#1016K" in text or "#1016KH" in text]
    assert priced
    assert all("Oak" in text and "Maple" in text for text in priced)


def test_nisley_platform_beds_and_repeating_woods():
    pages = _pdf_pages(REPO / "sheets" / "Nisley_Cabinet_LLC.pdf")
    blob = "\n".join(pages)
    expected = {
        "PF-401", "PF-402", "PF-403", "PF-404", "PF-405", "PF-406",
        "PF-411", "PF-412", "PF-413", "PF-414", "PF-415", "PF-416",
        "PF-421", "PF-422", "PF-423", "PF-424", "PF-425", "PF-426",
        "PF-431", "PF-432", "PF-433", "PF-434", "PF-435",
    }
    found = set(re.findall(r"\bPF-\d+", blob))
    assert not (expected - found)
    assert pages[0].strip()
    priced = [text for text in pages if "AL-4039" in text or "AL-4040" in text]
    assert priced
    assert all("Oak" in text and "Walnut" in text for text in priced)
    assert len(pages) < 120
    rail = next(ln for ln in blob.splitlines() if "532-SR-K" in ln)
    assert "$2,044" in rail and "$2,430" in rail
    full = next(ln for ln in blob.splitlines() if "420-SR-F" in ln)
    assert "$2,849" in full and "Not Available" not in full


@pytest.mark.parametrize("spec", BUILDERS, ids=[row["key"] for row in BUILDERS])
def test_regen_matches_committed_pdf(spec, tmp_path: Path):
    if spec["key"] == "nisley":
        pytest.skip("Nisley Cabinet LLC is regenerated by Missing-Price Batch 3")
    if not _sources_ready(spec["key"]):
        pytest.skip(f"{spec['name']} sources are not on this machine")
    rows = process_builder(spec["key"])
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_retail_pdf(spec["key"], rows, first)
    write_retail_pdf(spec["key"], rows, second)
    committed = (REPO / spec["pdf"]).read_bytes()
    assert first.read_bytes() == second.read_bytes() == committed
