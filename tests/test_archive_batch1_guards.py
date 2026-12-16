"""Guards for archive batch 1 (five retail pass-through books).

Fixture amounts and sentences are made up. They are not copied from the
source sheets. Catalog and PDF checks read the committed price book.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

from scripts.archive_batch1_book import (
    BUILDERS,
    CentsPriceError,
    PRICE_LIST_DATE,
    _split_runon_wood,
    forbidden_hits,
    format_dollars,
    money_whole_dollars,
    polish,
    should_drop_text,
)
from scripts.builders_data import load_builders, slugify, sort_key
from scripts.dealer_book import ProcessedRow, RowKind
from scripts.multipliers_data import is_retail_passthrough, load_multipliers, load_passthrough_builders
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality, find_text_past_right_margin

REPO = Path(__file__).resolve().parents[1]

# Distinct from Miller's Furniture, Meadow Lane, Meadow Wood, and Meadowview.
NEIGHBORS = {
    "Barnwood Furniture": ("Barkman Furniture", "Berlin Woodworking"),
    "Levi's Outdoor Furniture": ("Lehman's Lawn Furniture", "LR Furniture"),
    "Meadow Rock Furniture": ("Meadow Lane Wood", "Meadow Wood"),
    "Millers Woodshop": ("Miller's Furniture", "Millwood Quality Furniture"),
    "Ridgeview Woodcraft": ("RH Yoder", "Rock Country Furniture"),
}

PAGE_COUNTS = {
    "Barnwood_Furniture.pdf": 3,
    "Levi_s_Outdoor_Furniture.pdf": 7,
    "Millers_Woodshop.pdf": 10,
    "Ridgeview_Woodcraft.pdf": 17,
    "Meadow_Rock_Furniture.pdf": 18,
}

# Strings that the committed PDFs must contain. Prices are whole dollars.
SPOTS = {
    "Barnwood_Furniture.pdf": ("HAT-3854", "$1,755", "ALP-241", "$4,185", "MAR-201", "$3,078"),
    "Levi_s_Outdoor_Furniture.pdf": ("AHBC2400", "$436", "OT3360", "$964", "UPHC24", "$938"),
    "Millers_Woodshop.pdf": ("481M", "$1,261", "47 Empire", "$2,052"),
    "Ridgeview_Woodcraft.pdf": ("$297", "$351", "ATHENS"),
    "Meadow_Rock_Furniture.pdf": ("AC 3001", "$4,984"),
}

_FORBIDDEN = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*|passwords?)\b"
    r"|net\s*30"
    r"|call\s+for"
    r"|contact\s+us"
    r"|[\u2013\u2014]",
    re.I,
)
_CONTACT = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")
# RusticCherry, WormyMaple, Br.Maple. A spaced name is not a hit.
_RUNON_WOOD = re.compile(
    r"\b(?:Rustic|Wormy|Brown|White|Hard|Sap)"
    r"(?:Cherry|Hickory|Maple|QSWO|Walnut|Oak|Elm|Ash|Pine)\b"
    r"|\bBr\.Maple\b"
)


def test_made_up_prices_stay_whole_dollars_and_cents_abort():
    assert money_whole_dollars("$1,755") == 1755
    assert money_whole_dollars("1,261.00") == 1261
    assert money_whole_dollars("$10.00") == 10
    assert money_whole_dollars("49.00") == 49
    assert money_whole_dollars("24") is None
    assert money_whole_dollars("30.5") is None
    # A bare dimension with cents is not a price token, so it is not rounded.
    assert money_whole_dollars("33.75") is None
    assert format_dollars(1261) == "$1,261"
    with pytest.raises(CentsPriceError):
        money_whole_dollars("$12.50")


def test_made_up_wording_is_cleaned_or_dropped():
    assert polish("10\u201324 in.") == "10 to 24 in."
    assert polish("Approx. 18 wide") == "18 wide"
    assert polish("Add price of bed for total cost") == "Add price of bed for total price"
    assert "\u2014" not in polish("INH \u2014 Individual")
    assert should_drop_text("Wholesale Price List")
    assert should_drop_text("Contact us for availability")
    assert should_drop_text("Less 2% if paid within 30 days net")
    assert not should_drop_text("24 inch barstool with swivel")
    rows = [ProcessedRow(RowKind.PROSE, ["Dealer cost is wholesale"])]
    assert forbidden_hits(rows)


def test_run_together_wood_names_split_on_species_boundaries():
    assert _split_runon_wood("RusticCherry") == "Rustic Cherry"
    assert _split_runon_wood("WormyMaple") == "Wormy Maple"
    assert _split_runon_wood("RusticHickory") == "Rustic Hickory"
    assert _split_runon_wood("RusticQSWO") == "Rustic QSWO"
    assert _split_runon_wood("Br.Maple") == "Br. Maple"
    assert _split_runon_wood("Hickory,Elm") == "Hickory, Elm"
    # A thousands separator is not a species boundary.
    assert _split_runon_wood("1,261.00") == "1,261.00"


def test_stacked_header_labels_stay_on_their_price_column():
    from scripts.archive_batch1_book import Tok, _headers_for_centers

    # Made-up geometry: a wide top label must not slide onto the next price,
    # and the bottom-row name (including Add) stays on its own column.
    lines = [
        [
            Tok("Oak", 90, 120, 10),
            Tok("Maple", 170, 230, 10),
            Tok("Walnut", 280, 330, 10),
            Tok("Deer", 390, 420, 10),
            Tok("Scene", 422, 460, 10),
        ],
        [
            Tok("Cherry", 175, 225, 22),
            Tok("on", 400, 418, 22),
            Tok("Glass", 420, 460, 22),
        ],
        [
            Tok("Oak", 95, 120, 34),
            Tok("QSWO", 180, 220, 34),
            Tok("Walnut", 290, 330, 34),
            Tok("Add", 410, 440, 34),
        ],
    ]
    headers = _headers_for_centers(lines, [105, 200, 305, 430])
    assert headers[0] == "Oak"
    assert "Maple" in headers[1] and "QSWO" in headers[1]
    assert headers[2] == "Walnut"
    assert "Deer Scene on Glass" in headers[3]
    assert "Add" in headers[3]
    assert "Walnut" not in headers[3]
    assert all(not header.startswith("Price") for header in headers)


def test_option_notes_are_not_rows_and_touching_finish_words_stay_split():
    from scripts.archive_batch1_book import Tok, _headers_for_centers, _is_grid_line

    add_line = [
        Tok("Pullout", 10, 40, 0),
        Tok("shelf,", 44, 70, 0),
        Tok("add", 74, 90, 0),
        Tok("$167", 94, 120, 0),
    ]
    assert _is_grid_line(add_line) is False
    price_row = [
        Tok('10"', 40, 55, 0),
        Tok("54.00", 118, 145, 0),
        Tok("108.00", 157, 190, 0),
        Tok("add", 484, 500, 0),
        Tok("$2", 504, 516, 0),
    ]
    assert _is_grid_line(price_row) is True
    # The two words touch, which used to glue them into one header.
    band = [Tok("Unfinished", 280, 330, 0), Tok("Finished", 325, 375, 0)]
    assert _headers_for_centers([band], [282, 328]) == ["Unfinished", "Finished"]


def test_lookalike_names_stay_distinct():
    assert sort_key("Miller's Furniture") < sort_key("Millers Woodshop")
    assert sort_key("Meadow Lane Wood") < sort_key("Meadow Rock Furniture") < sort_key("Meadow Wood")
    assert sort_key("Meadowview Backyard Furniture") != sort_key("Meadow Rock Furniture")
    assert sort_key("Miller Custom Plastics") != sort_key("Millers Woodshop")
    names = {row["name"] for row in BUILDERS}
    assert "Millers Woodshop" in names
    assert "Miller's Furniture" not in names
    assert "Meadow Rock Furniture" in names
    assert "Meadow Lane Furniture" not in names


def test_passthrough_entries_are_one_point_zero():
    passthrough = set(load_passthrough_builders())
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert "Smith Brothers" in passthrough
    for spec in BUILDERS:
        name = spec["name"]
        assert name in passthrough
        assert multipliers[name] == 1.0
        assert is_retail_passthrough(name)
        assert spec["title"].startswith(name)


def test_catalog_entries_sort_order_and_dates():
    builders = load_builders(REPO / "data" / "builders.json")
    names = [row["name"] for row in builders]
    assert len(builders) == 165
    assert names == sorted(names, key=sort_key)
    for spec in BUILDERS:
        name = spec["name"]
        index = names.index(name)
        before, after = NEIGHBORS[name]
        assert names[index - 1] == before
        assert names[index + 1] == after
        entry = builders[index]
        slug = slugify(name)
        assert entry["pdf"] == f"sheets/{slug}.pdf"
        assert entry["price_list_date"] == PRICE_LIST_DATE
        assert entry["updated"] == "2026-12-15"
        assert "note" not in entry
        assert (REPO / entry["pdf"]).is_file()


def test_committed_pdfs_wording_margins_and_spots():
    import pdfplumber

    for filename, spots in SPOTS.items():
        path = REPO / "sheets" / filename
        assert path.is_file()
        assert_pdfs_no_overlap([path])
        assert_pdfs_quality([path])
        assert find_text_past_right_margin(path) == []
        with pdfplumber.open(path) as doc:
            assert len(doc.pages) == PAGE_COUNTS[filename]
            body = "\n".join((page.extract_text() or "") for page in doc.pages)
        assert _CENTS.search(body) is None
        assert "\u2014" not in body and "\u2013" not in body
        assert _FORBIDDEN.search(body) is None
        assert _CONTACT.search(body) is None
        for token in spots:
            assert token in body, f"{filename} missing {token}"


def _pdftotext(path: Path) -> str:
    import subprocess

    return subprocess.check_output(["pdftotext", "-layout", str(path), "-"], text=True)


def test_batch1_pdfs_omit_unfinished_and_pin_finished_athens():
    """Floor sheets show finished prices. Athens 24 inch oak is $297, swivel $351."""
    for filename in PAGE_COUNTS:
        text = _pdftotext(REPO / "sheets" / filename)
        assert "unfinished" not in text.casefold(), filename
    ridge = _pdftotext(REPO / "sheets" / "Ridgeview_Woodcraft.pdf")
    bar = next(
        line
        for line in ridge.splitlines()
        if '24" Barstool' in line and "17 x 12 x 24" in line and "Swivel" not in line
    )
    swivel = next(
        line
        for line in ridge.splitlines()
        if "Barstool with Swivel" in line and "17 x 12 x 24" in line
    )
    assert "$297" in bar
    assert "$221" not in bar
    assert "$351" in swivel


def test_unfinished_price_column_is_dropped():
    from scripts.archive_batch1_book import Tok, _finish_roles_for_centers, _finished_column_indexes

    centers = [100.0, 140.0, 210.0, 250.0]
    # The blank column immediately left of a finished price is the unfinished twin.
    assert _finished_column_indexes(centers, ["unfinished", "finished", "", "finished"]) == [1, 3]
    band = [
        Tok("Unf", 96, 110, 0),
        Tok("Fin", 136, 150, 0),
        Tok("Unf", 206, 220, 0),
        Tok("Fin", 246, 260, 0),
    ]
    assert _finish_roles_for_centers([band], centers) == [
        "unfinished",
        "finished",
        "unfinished",
        "finished",
    ]


def test_batch1_pdfs_have_no_run_together_wood_names():
    for filename in PAGE_COUNTS:
        text = _pdftotext(REPO / "sheets" / filename)
        assert _RUNON_WOOD.search(text) is None, f"{filename} has a run-together wood name"
        assert "Size in Inches" not in text


def test_millers_gun_cabinet_walnut_column():
    import pdfplumber

    path = REPO / "sheets" / "Millers_Woodshop.pdf"
    text = _pdftotext(path)
    assert "Price (2)" not in text
    with pdfplumber.open(path) as doc:
        page = next(p for p in doc.pages if "61M" in (p.extract_text() or ""))
        body = page.extract_text() or ""
        assert "Oak" in body and "QSWO" in body and "Walnut" in body
        words = page.extract_words() or []

    def mid(word: dict) -> float:
        return (float(word["x0"]) + float(word["x1"])) / 2.0

    sku = next(word for word in words if word["text"] == "61M")
    amount = next(
        word
        for word in words
        if word["text"] in {"$2,438", "2,438"} and abs(float(word["top"]) - float(sku["top"])) < 6
    )
    labels = [
        word
        for word in words
        if word["text"] in {"Oak", "QSWO", "Walnut", "Deer", "Add"}
        and float(word["top"]) < float(amount["top"]) - 2
    ]
    nearest = min(labels, key=lambda word: abs(mid(word) - mid(amount)))
    assert nearest["text"] == "Walnut"
