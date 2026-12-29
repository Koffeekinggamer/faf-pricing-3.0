"""West Point Woodworking finished-price guards. Fixtures are made up."""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import ProcessedRow, RowKind
from scripts.multipliers_data import load_multipliers, load_passthrough_builders
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import find_text_past_right_margin
from scripts.pricing_lib import retail_whole_dollar
from scripts.west_point_book import (
    BUILDER,
    MULTIPLIER,
    PRICE_LIST_DATE,
    Word,
    _customizing_rows,
    _fabric_rows,
    _format_base,
    _parse_block,
    _wood_note_rows,
    clean_customer_text,
    format_config,
    west_point_forbidden,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "West_Point_Woodworking.pdf"

_FORBIDDEN = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|discontinued|"
    r"approx|call for|contact us",
    re.I,
)


def _word(text: str, x: float, top: float, size: float = 9.0) -> Word:
    return Word(text=text, x0=x, x1=x + 20, top=top, size=size)


def _sample_block():
    words = [
        _word("UNFINISHED", 140, 40, 11),
        _word("FINISHED", 240, 40, 11),
        _word("OAK", 125, 55),
        _word("CHERRY", 190, 55),
        _word("OAK", 230, 55),
        _word("CHERRY", 270, 55),
        _word("SOLID", 40, 100),
        _word("TOP", 40, 112),
        _word("30x42", 80, 100),
        _word("11111", 125, 100),
        _word("22222", 190, 100),
        _word("33333", 230, 100),
        _word("44444", 270, 100),
        _word("Add", 640, 100),
        _word("$120", 660, 100),
        _word("•", 500, 70),
        _word("When", 512, 70),
        _word("using", 545, 70),
        _word("a", 570, 70),
        _word("computer,", 590, 70),
        _word("enter", 640, 70),
        _word("the", 670, 70),
        _word("price", 690, 70),
        _word('9-12"', 40, 140),
        _word("LEAVES", 40, 152),
        _word('16"-20"', 80, 140),
        _word("12121", 125, 140),
        _word("23232", 190, 140),
        _word("34343", 230, 140),
        _word("45454", 270, 140),
    ]
    return _parse_block("Sample Table", words)


def test_fixture_keeps_finished_prices_and_marks_them_up_once():
    block = _sample_block()
    assert block is not None
    assert block["unfinished"] == 0
    assert block["finished"] == 2
    assert block["headers"][2].startswith("Finished\nOak")
    assert block["headers"][3].startswith("Finished\nCherry")
    assert all("unfinished" not in header.casefold() for header in block["headers"])
    solid = block["items"][0]
    leaves = block["items"][1]
    assert solid[0] == "Solid top"
    assert solid[1] == "30 x 42 in."
    assert retail_whole_dollar(33333, MULTIPLIER) == 90000
    assert retail_whole_dollar(44444, MULTIPLIER) == 119999
    assert solid[2:4] == ["$90,000", "$119,999"]
    assert "Add $324" in solid[-1]
    assert "$120" not in solid[-1]
    assert leaves[0] == "9-12 in. leaves"
    assert leaves[1] == "16 to 20 in."
    assert leaves[2] == "$92,727"
    blob = " ".join(block["headers"]) + " " + " ".join(" ".join(row) for row in block["items"])
    assert "unfinished" not in blob.casefold()
    assert "$11,111" not in blob and "$33,333" not in blob
    assert "computer" not in blob.casefold()
    assert "\u2014" not in blob and "\u2013" not in blob
    assert west_point_forbidden(
        [ProcessedRow(RowKind.WIDE, row) for row in [block["headers"], *block["items"]]]
    ) == []


def test_option_charges_are_marked_up_and_unfinished_leaf_prices_drop():
    custom = "\n".join(cell for row in _customizing_rows() for cell in row.cells)
    assert "There is a $203 minimum charge for a customization." in custom
    assert "an Ogee edge adds $95" in custom
    assert "Add $33 per leaf" in custom
    assert "Leaf fit and color are not guaranteed" in custom
    assert "unfinished" not in custom.casefold()
    assert "$150" not in custom and "$200" not in custom
    fabric = "\n".join(cell for row in _fabric_rows() for cell in row.cells)
    assert "$613" in fabric and "$1,226" in fabric and "$767" in fabric
    assert "$2,444 plus a $767 upcharge, $3,211" in fabric
    assert "unfinished" not in fabric.casefold()
    wood = "\n".join(cell for row in _wood_note_rows() for cell in row.cells)
    assert "Filling knots on the base adds $81." in wood
    assert "$30" not in wood


def test_leaf_code_keeps_hyphen_and_prose_range_uses_to():
    assert format_config(["9-12\"", "LEAVES"]) == "9-12 in. leaves"
    assert clean_customer_text('16"-20"') == "16 to 20 in."
    assert clean_customer_text("For 1-1/4 in. top, add 30%") == "For 1 1/4 in. top, add 30%"
    assert clean_customer_text("5-7 leaves") == "5 to 7 leaves"
    assert "\u2013" not in clean_customer_text("9\u201312")
    assert "\u2014" not in clean_customer_text("oak\u2014cherry")


def test_multiplier_is_two_point_seven_and_not_passthrough():
    names = load_passthrough_builders()
    assert BUILDER not in names
    assert names == frozenset({
        "A&J Woodworking",
        "Barnwood Furniture",
        "Creative Wood Design",
        "Gable Valley",
        "Genuine Oak Designs",
        "Levi's Outdoor Furniture",
        "Meadow Rock Furniture",
        "Millers Woodshop",
        "Ridgeview Woodcraft",
        "Salt Creek Tables",
        "Schwartz Creations",
        "Schwartz Woodworking",
        "Smith Brothers",
    })
    raw = (REPO / "data" / "retail_passthrough.json").read_bytes()
    assert raw == (
        b'[\n'
        b'  "A&J Woodworking",\n'
        b'  "Barnwood Furniture",\n'
        b'  "Creative Wood Design",\n'
        b'  "Gable Valley",\n'
        b'  "Genuine Oak Designs",\n'
        b'  "Levi\'s Outdoor Furniture",\n'
        b'  "Meadow Rock Furniture",\n'
        b'  "Millers Woodshop",\n'
        b'  "Ridgeview Woodcraft",\n'
        b'  "Salt Creek Tables",\n'
        b'  "Schwartz Creations",\n'
        b'  "Schwartz Woodworking",\n'
        b'  "Smith Brothers"\n'
        b']\n'
    )
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == MULTIPLIER == 2.7
    assert retail_whole_dollar(1699, MULTIPLIER) == 4588


def test_catalog_entry_sorted_in_the_w_section():
    builders = load_builders(REPO / "data" / "builders.json")
    assert len(builders) == 180
    names = [row["name"] for row in builders]
    index = names.index(BUILDER)
    assert names[index - 1] == "Wengerd Wood Products"
    assert names[index + 1] == "Wildwood Rustic Creations"
    entry = builders[index]
    assert entry["pdf"] == "sheets/West_Point_Woodworking.pdf"
    assert entry["price_list_date"] == PRICE_LIST_DATE
    assert entry["updated"] == "2026-12-28"
    assert "note" not in entry
    assert slugify(BUILDER) == "West_Point_Woodworking"


def test_committed_pdf_prices_wording_dashes_and_margins():
    assert PDF.is_file()
    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    with pdfplumber.open(PDF) as doc:
        assert len(doc.pages) >= 100
        assert doc.pages[0].width > doc.pages[0].height
        pages = [(page.extract_text() or "") for page in doc.pages]
    body = "\n".join(pages)
    assert _FORBIDDEN.search(body) is None
    assert re.search(r"unfinished", body, re.I) is None
    assert "\u2014" not in body and "\u2013" not in body
    assert re.search(r"\$\d[\d,]*\.\d", body) is None
    assert "@" not in body
    # Addison solid 30 x 42 finished Oak, true wholesale $629.
    assert retail_whole_dollar(629, 2.7) == 1699
    addison = [text for text in pages if "ADDISON SINGLE" in text]
    assert addison
    assert "Solid top 30 x 42 in. $1,699" in addison[0]
    # Bennington 36 x 60 finished Oak, once from the true wholesale cell.
    assert "$2,106" in body
    # Hampton Trestle 42 x 60 finished Oak.
    hampton = [text for text in pages if "HAMPTON TRESTLE" in text]
    assert len(hampton) == 1
    assert "$2,744" in hampton[0]
    assert "$2,974" in hampton[0]
    assert "$3,764" in hampton[0]
    assert "There is a $203 minimum charge for a customization." in body
    assert "An Ogee edge on an extension table adds $270." in body
    assert "$978 plus a $284 upcharge, $1,262" in body
    assert "$227" in body and "$454" in body and "$284" in body
    assert "9-12 in. leaves" in body
    assert "16 to 20 in." in body
    assert "Finished" in body


def test_forty_eight_by_seventy_two_bases_name_both_measures():
    """Every 48 x 72 base that is 59 1/2 in. names both measures.

    The source drops the second inch mark on that size (37½" 59½). The
    same rule fills in "by" and the inch mark for every table, not one row.
    """
    assert _format_base('37½" 59½ chart') == "37 1/2 in. by 59 1/2 in."
    assert "chart" not in _format_base("37 1/2 in. 59 1/2 chart").casefold()
    assert _format_base("3 12 in. 24 in.") == "3 12 in. by 24 in."
    assert _format_base("31 1/2 in. by 59 1/2 in.") == "31 1/2 in. by 59 1/2 in."
    assert _format_base("37 1/2 in. by 54 3/4 in.") == "37 1/2 in. by 54 3/4 in."
    with pdfplumber.open(PDF) as doc:
        pages = [(page.extract_text() or "") for page in doc.pages]
    body = "\n".join(pages)
    assert re.search(r"59 1/2(?! in\.)", body) is None
    assert "37 1/2 in. 59 1/2" not in body
    assert "59 1/2 chart" not in body
    matched = 0
    for line in body.splitlines():
        if "48 x 72" in line and "59 1/2" in line and "37 1/2" in line:
            assert "37 1/2 in. by 59 1/2 in." in line
            matched += 1
        if re.search(r"\bchart\b", line, re.I):
            assert re.search(
                r"price chart|customizing chart|use the chart|this chart",
                line,
                re.I,
            ), line
    assert matched >= 15
    lex = [text for text in pages if "LEXINGTON LEG TABLE" in text]
    assert len(lex) == 1
    start = lex[0].find("Solid top 48 x 72")
    assert start >= 0
    window = lex[0][start : start + 280]
    assert "37 1/2 in. by 59 1/2 in." in window
    assert "$2,187" in window and "$2,353" in window and "$2,911" in window
    neighbor = lex[0].find("Solid top 42 x 72")
    assert "31 1/2 in. by 59 1/2 in." in lex[0][neighbor : neighbor + 220]
    berkley = [text for text in pages if "BERKLEY LEG TABLE" in text]
    assert len(berkley) == 1
    assert "37 1/2 in. by 59 1/2 in." in berkley[0]
