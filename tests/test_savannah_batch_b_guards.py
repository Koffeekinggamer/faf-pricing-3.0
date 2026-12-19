"""Guards for the Savannah Batch B retail price lists.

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
from scripts.savannah_batch_b_books import (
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
SHEET_LABEL_RE = re.compile(r"(?i)\bsheet\s*\d+\b")

PAGE_COUNTS = {
    "sheets/Townline_Furniture.pdf": 82,
    "sheets/Hoosier_Crafts.pdf": 32,
    "sheets/Hoosier_Home_Furniture.pdf": 9,
    "sheets/J_R_Woodworking.pdf": 69,
    "sheets/Kohler_Woodcraft.pdf": 21,
    "sheets/L_N_Woodworking.pdf": 43,
}

TABLE_MARKERS = {
    "Townline Furniture": ("TL-25", "Oak", "Walnut"),
    "Hoosier Crafts": ("B36432", "Oak", "Walnut", "Depth"),
    "Hoosier Home Furniture": ("Charleston", "Oak", "Walnut"),
    "J&R Woodworking": ("JRAB-073", "Oak", "Gray Elm"),
    "Kohler Woodcraft": ("Allison Dresser", "Oak", "QSWO"),
    "L&N Woodworking": ("AD3636-0", "Oak", "Cherry", "Walnut"),
}

CONTINUATION = {
    "Townline Furniture": ("Oak", "Walnut", "Item"),
    "Hoosier Crafts": ("Oak", "Walnut", "Depth"),
    "Hoosier Home Furniture": ("Oak", "Walnut", "Description"),
    "J&R Woodworking": ("Item", "Oak"),
    "Kohler Woodcraft": ("Oak", "QSWO", "Item"),
    "L&N Woodworking": ("Oak", "Cherry", "Walnut"),
}

SPOTS = {
    "Townline Furniture": ("TL-25", "Acadia", "$5,895"),
    "Hoosier Crafts": ("B36432", "$4,520", "$6,858"),
    "Hoosier Home Furniture": ("42 x 60 solid top", "$1,572"),
    "J&R Woodworking": ("JRAB-073", "$3,421", "JRAB-059", "$2,733"),
    "Kohler Woodcraft": ("900", "Allison Dresser", "$2,579"),
    "L&N Woodworking": ("AD3636-0", "Open Bookcase", "$1,888"),
}


def _pdf_pages(pdf: Path) -> list[str]:
    with pdfplumber.open(pdf) as doc:
        return [page.extract_text() or "" for page in doc.pages]


def _sources_ready(key: str) -> bool:
    return all(path.is_file() for path in default_sources()[key].values())


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(2183, MULTIPLIER) == 5895
    assert retail_ceil(1267, MULTIPLIER) == 3421
    assert retail_ceil(1012, MULTIPLIER) == 2733
    assert retail_ceil(582, MULTIPLIER) == 1572
    assert retail_ceil(955, MULTIPLIER) == 2579


def test_outlier_check_blanks_high_and_low_row_neighbors():
    low, low_blanked = _blank_outlier_prices(
        [645, 712.725, 666, 179, 1102.4, 1290.45, 743.685, 800.205]
    )
    assert low_blanked == [3]
    assert low[3] is None
    assert low[2] == 666 and low[4] == 1102.4

    high, high_blanked = _blank_outlier_prices([350, 360, 1200, 370, 380])
    assert high_blanked == [2]
    assert high[2] is None

    kept, kept_blanked = _blank_outlier_prices([100, 120, 130])
    assert kept_blanked == []
    assert kept == [100, 120, 130]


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
    assert len(pages) == PAGE_COUNTS[spec["pdf"]]
    assert spec["title"] in blob
    assert "Updated Dec 19, 2026" in blob
    assert not FORBIDDEN_RE.search(blob)
    assert not DASH_RE.search(blob)
    assert not CENTS_RE.search(blob)
    assert not SHEET_LABEL_RE.search(blob)
    assert "------" not in blob
    assert all(page.strip() for page in pages)

    start_markers = TABLE_MARKERS[spec["name"]]
    assert any(all(marker in text for marker in start_markers) for text in pages)

    cont = CONTINUATION[spec["name"]]
    headed = [text for text in pages if all(marker in text for marker in cont)]
    assert len(headed) >= 2

    for token in SPOTS[spec["name"]]:
        assert token in blob, token


def test_townline_keeps_five_wood_groups_and_overlap_price():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Townline_Furniture.pdf"))
    assert "TL-25" in blob and "$5,895" in blob
    assert "$5,390" in blob
    assert "Plain Sawn" in blob
    assert "Rustic Hickory" in blob
    assert "4425 S" not in blob
    assert "Hardware cost" not in blob


def test_townline_option_blocks_stay_one_table_with_nc_data_rows():
    pdf = REPO / "sheets" / "Townline_Furniture.pdf"
    with pdfplumber.open(pdf) as doc:
        page_tables = doc.pages[0].extract_tables() or []
        option_tables = []
        for page in doc.pages:
            for table in page.extract_tables() or []:
                if not table:
                    continue
                header = " ".join((cell or "") for cell in table[0])
                if len(table) > 1:
                    header += " " + " ".join((cell or "") for cell in table[1])
                if "Standard Feature" in header:
                    option_tables.append(table)
                first = " ".join((cell or "") for cell in table[0])
                assert not (
                    "N/C" in first and "Standard Feature" not in first
                ), first
    assert option_tables
    page1 = None
    for table in page_tables:
        joined = " ".join((cell or "") for row in table for cell in row)
        if "Standard Feature" in joined and "Overlay doors" in joined:
            page1 = table
            break
    assert page1 is not None
    rows = [
        [cell or "" for cell in row]
        for row in page1
        if any((cell or "").strip() for cell in row)
    ]
    header_at = next(
        i for i, row in enumerate(rows) if "Standard Feature" in " ".join(row)
    )
    body = rows[header_at + 1 :]
    assert ["Overlay doors", "Bevel glass / no mullions", "N/C"] in body
    assert any(
        row[0].startswith("Mullions w/ plain glass") and row[-1] == "N/C"
        for row in body
    )
    assert sum(1 for row in body if "Standard Feature" in " ".join(row)) == 0


def test_hoosier_home_blanks_charleston_low_outlier():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Hoosier_Home_Furniture.pdf"))
    assert (
        'Charleston 42 x 66 w/2-12" leaves (Cherry, Hickory, Hard Maple): '
        "price pending vendor confirmation."
    ) in blob
    pages = _pdf_pages(REPO / "sheets" / "Hoosier_Home_Furniture.pdf")
    row = next(
        line
        for line in pages[0].splitlines()
        if '42 x 66 w/2-12" leaves' in line
    )
    assert "$1,742" in row and "$1,799" in row and "$2,977" in row
    assert "$484" not in row


def test_hoosier_crafts_labels_woods_and_hutch_note():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "Hoosier_Crafts.pdf"))
    assert "Depth" in blob and "Width" in blob and "Height" in blob
    assert "Base of hutch is 50% of the hutch price." in blob
    assert "Wormy Maple" in blob


def test_jr_finished_columns_and_stripped_prompts():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "J_R_Woodworking.pdf"))
    assert "JRAB-073" in blob and "$3,421" in blob
    assert "$3,705" in blob and "$4,410" in blob
    assert "JRHU-063" in blob and "$3,151" in blob
    assert "EMPIRE" in blob and "Br. Maple" in blob
    for banned in ("enter enter", "markup markup", "below below", "fin. cost", "Quick Ship"):
        assert banned not in blob


def test_ln_combines_books_and_keeps_upgrades_outside_prices():
    blob = "\n".join(_pdf_pages(REPO / "sheets" / "L_N_Woodworking.pdf"))
    assert "AD3636-0" in blob
    assert "Walnut" in blob and "R. Cherry" in blob
    assert "Cherry: 30% over Oak" in blob
    assert "16% 16% 16%" in blob
    assert "unit cost" not in blob.casefold()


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
