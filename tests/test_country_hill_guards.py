"""Guards for the Country Hill Rocker Shop retail book.

Synthetic layout text only, except the test that reads the vendor PDF when
that file is on disk. Amounts in the fixture are made up. They must not
equal a price printed on the vendor page.
"""

from __future__ import annotations

import re
import subprocess
from decimal import Decimal
from pathlib import Path

import pytest

from scripts.builders_data import load_builders, slugify
from scripts.country_hill_book import (
    BUILDER,
    PRICE_LIST_DATE,
    country_hill_forbidden,
    is_country_hill_layout,
    pdf_build_options,
    process_country_hill_text,
    read_country_hill_layout,
    retail_ceil,
    write_country_hill_retail_pdf,
)
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import find_text_past_right_margin

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Country_Hill_Rocker_Shop.pdf"
_SOURCE = Path("/cursor/stores/bot/country-hill-2026.pdf")

# Made-up fixture amounts. None of these are vendor prices.
_OAK = Decimal("3.31")
_HICK = Decimal("4.41")
_SPLIT = Decimal("5.51")
_ARMS = Decimal("6.61")
_HALL = Decimal("7.71")
_COMBO = Decimal("8.81")
_EACH = Decimal("9.91")
_RIGHT = Decimal("1.51")
_ADD = Decimal("2.21")

_FORBIDDEN_PDF = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|discontinued|"
    r"approx|call\s+for|contact|quick\s*ship",
    re.I,
)
_CENTS = re.compile(r"\$\d[\d,]*\.\d")
_PHONE = re.compile(r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b")


def _money(amount: Decimal) -> str:
    return f"${retail_ceil(amount):,}"


def _flat(rows) -> str:
    return "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE]


def _price_line(label: str, oak: str = "", hickory: str = "") -> str:
    buf = [" "] * 140
    for i, ch in enumerate(label):
        buf[25 + i] = ch
    if oak:
        for i, ch in enumerate(f"${oak}"):
            buf[83 + i] = ch
    if hickory:
        for i, ch in enumerate(f"${hickory}"):
            buf[112 + i] = ch
    return "".join(buf).rstrip()


def _fixture_text() -> str:
    hall = _price_line("Hall Tree", hickory=str(_HALL))
    hall_buf = list(hall.ljust(100))
    for i, ch in enumerate("Hickory -"):
        hall_buf[70 + i] = ch
    lines = [
        "Wholesale Pricelist                                                                 999 Sample Road",
        "effective March, 1999                                                        Sampletown, OH 00000",
        "                                                                                     Ph: 555-010-0199",
        "                                                                                    Fax: 555-010-0198",
        "nobody@example.test",
        "MARKUPTOKEN wholesale dealer net 30 call for cost",
        "                                     Rockers & Gliders                                Wood - Seat and Back",
        "                                    Optional Rubbed through                        Oak                Rustic Hickory",
        "                                                                                (Standard)        Walnut & Wormy Maple",
        _price_line("Glider", oak=str(_OAK), hickory=str(_HICK)),
        "                         Regular Split Hickory Rocker                             Split Hickory -$5.51   Split Hickory w/Arms$6.61",
        "                                                                                                                             -",
        _price_line("Regular Rocker w / Flat Arms", oak=str(_OAK), hickory=str(_HICK)),
        "".join(hall_buf).rstrip(),
        "                                      Rocker Cushions                                                           Fabric",
        "                          Seat and Back Combo for Quick Ship (see the catalog for Quick Ship Fabrics)           $8.81",
        "                        *Back and Seat cushions are also available seperately Regular or Jumbo size.            $9.91 for each",
        "                        ** More fabric options available that are NOT Quick Ship. Call for pricing.",
        "                                          Dining Tables                             Oak                     Rustic Hickory",
        _price_line('42" Round Pub Table', hickory=str(_RIGHT)),
        _price_line('42" x 60" Solid Top Table', oak=str(_OAK), hickory=str(_HICK)),
        "                                          Dining Chairs                             Oak",
        "                                                                                                        Walnut & Wormy Maple",
        _price_line("Fan Top Chair", oak=str(_OAK), hickory=str(_HICK)),
        _price_line("Dayton Chair", hickory=str(_RIGHT)),
        "                                   Bench with Slatted Top                           Oak                    Rustic Hickory",
        _price_line('36" Bench with Slatted Top', oak=str(_OAK), hickory=str(_HICK)),
        "                                                  Outdoor Finish available add $2.21",
        "                                                          All Prices Include Finishing",
    ]
    return "\n".join(lines) + "\n"


def test_retail_ceil_uses_decimal_round_away_from_zero():
    assert retail_ceil(Decimal("10.01")) == 28
    assert Decimal("10.01") * Decimal("2.7") == Decimal("27.027")
    assert retail_ceil(Decimal("100"), "2.7") == 270
    assert retail_ceil(Decimal("0.01")) == 1
    assert retail_ceil(_OAK) == 9
    assert retail_ceil(_HICK) == 12
    assert retail_ceil(_SPLIT) == 15
    assert retail_ceil(_ARMS) == 18
    assert retail_ceil(_HALL) == 21
    assert retail_ceil(_COMBO) == 24
    assert retail_ceil(_EACH) == 27
    assert retail_ceil(_ADD) == 6
    assert retail_ceil(_RIGHT) == 5


def test_dispatch_options_keep_narrow_sections_with_their_rows():
    opts = pdf_build_options(BUILDER)
    assert opts["fresh_narrow_page"] is False
    assert opts["empty_table_cells_as_dash"] is False
    assert "\u2014" not in opts["document_title"]
    assert "\u2013" not in opts["document_title"]
    assert "-" not in opts["document_title"]
    assert PRICE_LIST_DATE == "2026-03-01"


def test_synthetic_book_marks_up_once_and_drops_contact_lines():
    text = _fixture_text()
    assert is_country_hill_layout(text)
    assert not is_country_hill_layout("just a note")
    rows, stats = process_country_hill_text(text, multiplier=2.7)
    assert stats["items"] == 13
    assert stats["blocks"] == 6
    assert stats["rockers"] == 5
    assert stats["cushions"] == 2
    assert country_hill_forbidden(rows) == []
    body = _flat(rows)
    assert "MARKUPTOKEN" not in body
    assert "Sample Road" not in body
    assert "555-010-0199" not in body
    assert "555-010-0198" not in body
    assert "nobody@example.test" not in body
    assert "wholesale" not in body.casefold()
    assert "dealer" not in body.casefold()
    assert "call for" not in body.casefold()
    assert "seperately" not in body.casefold()
    assert "w /" not in body
    assert "Wood - Seat" not in body
    assert "-" not in body
    assert "\u2013" not in body and "\u2014" not in body
    assert "Prices effective March 1999" in body
    assert "All Prices Include Finishing" in body
    assert "Optional rubbed through finish" in body
    sections = [row.cells[0] for row in rows if row.kind == RowKind.SECTION]
    assert sections == [
        "Rockers & Gliders",
        "Rocker Cushions",
        "Dining Tables",
        "Dining Chairs",
        "Bench with Slatted Top",
        "Add ons",
    ]
    items = {row.cells[0]: row.cells for row in _wide(rows) if row.cells and row.cells[0] != "Item"}
    assert items["Glider"][1:] == [_money(_OAK), _money(_HICK)]
    assert items["Regular Split Hickory Rocker"] == [
        "Regular Split Hickory Rocker",
        "",
        _money(_SPLIT),
    ]
    assert items["Regular Split Hickory Rocker with Arms"] == [
        "Regular Split Hickory Rocker with Arms",
        "",
        _money(_ARMS),
    ]
    assert items["Regular Rocker with Flat Arms"][1:] == [_money(_OAK), _money(_HICK)]
    assert items["Hall Tree"] == ["Hall Tree", "", _money(_HALL)]
    assert "Seat and Back Combo" in body
    assert "quick ship" not in body.casefold()
    assert _money(_COMBO) in body
    cushion = next(cells for name, cells in items.items() if "separately" in name)
    assert cushion[1] == _money(_EACH)
    assert cushion[0].endswith(", each")
    assert "separately, Regular" in cushion[0]
    assert items['42" Round Pub Table'] == ['42" Round Pub Table', "", _money(_RIGHT)]
    assert items['42" x 60" Solid Top Table'][1:] == [_money(_OAK), _money(_HICK)]
    assert items["Fan Top Chair"][1:] == [_money(_OAK), _money(_HICK)]
    assert items["Dayton Chair"] == ["Dayton Chair", "", _money(_RIGHT)]
    assert items['36" Bench with Slatted Top'][1:] == [_money(_OAK), _money(_HICK)]
    assert ["Outdoor Finish available, add", _money(_ADD)] in [row.cells for row in _wide(rows)]
    assert "$0" not in body
    # 3.31 x 2.7 = 8.937 -> 9. A second pass would be 25.
    assert items["Glider"][1] == "$9"
    assert "$25" not in body
    assert "3.31" not in body
    assert "5.51" not in body

    pdf = Path("/tmp") / "country_hill_fixture.pdf"
    write_country_hill_retail_pdf(rows, pdf, updated="2026-12-15")
    assert_pdfs_no_overlap([pdf])
    assert find_text_past_right_margin(pdf) == []
    import pdfplumber

    with pdfplumber.open(pdf) as doc:
        pages = [(page.extract_text() or "") for page in doc.pages]
    rendered = "\n".join(pages)
    assert pages
    assert _CENTS.search(rendered) is None
    assert "-" not in rendered and "\u2013" not in rendered and "\u2014" not in rendered
    assert _FORBIDDEN_PDF.search(rendered) is None
    assert _PHONE.search(rendered) is None
    assert _money(_OAK) in rendered
    assert "Any wood" not in rendered
    for page in pages:
        assert len(page.strip()) > 80
        assert "$" in page


def test_catalog_entry_multiplier_and_sort_order():
    builders = load_builders(REPO / "data" / "builders.json")
    assert len(builders) == 180
    names = [row["name"] for row in builders]
    index = names.index(BUILDER)
    assert names[index - 1] == "Country Cupola"
    assert names[index + 1] == "Country Road Furniture"
    entry = builders[index]
    assert entry["pdf"] == "sheets/Country_Hill_Rocker_Shop.pdf"
    assert entry["price_list_date"] == "2026-03-01"
    assert entry["updated"] == "2026-12-18"
    assert "note" not in entry
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == 2.7
    assert set(multipliers) == set(names)
    assert PDF.is_file()
    assert slugify(BUILDER) == "Country_Hill_Rocker_Shop"


def test_committed_pdf_spot_prices_wording_and_margins():
    import pdfplumber

    assert PDF.is_file()
    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    with pdfplumber.open(PDF) as doc:
        assert len(doc.pages) == 2
        pages = [(page.extract_text() or "") for page in doc.pages]
        rocker_rows = []
        for page in doc.pages:
            for table in page.find_tables() or []:
                data = table.extract() or []
                if data and (data[0][0] or "").startswith("Rockers"):
                    rocker_rows.extend(data)
    body = "\n".join(pages)
    assert _CENTS.search(body) is None
    assert "-" not in body and "\u2013" not in body and "\u2014" not in body
    assert _FORBIDDEN_PDF.search(body) is None
    assert _PHONE.search(body) is None
    assert "fredericksburg" not in body.casefold()
    assert "salt creek" not in body.casefold()
    assert "44627" not in body
    assert "@" not in body
    assert "seperately" not in body.casefold()
    assert "w /" not in body
    assert "w/" not in body
    assert "$0" not in body
    for token in (
        "$2,020",
        "$2,174",
        "$1,326",
        "$1,467",
        "$6,016",
        "$948",
        "$694",
        "$351",
        "$106",
    ):
        assert token in body, token
    assert "Regular Split Hickory Rocker" in body
    assert "Regular Split Hickory Rocker with" in body
    assert "Jumbo Split Hickory Rocker with Arms" in body
    assert "with Flat Arms" in body
    assert "separately, Regular or Jumbo size, each" in body.replace("\n", " ")
    assert "Outdoor Finish available, add" in body
    assert "Optional rubbed through finish" in body
    assert "Prices effective March 2026" in body
    assert "All Prices Include Finishing" in body
    assert "quick ship" not in body.casefold()
    assert "Seat and Back Combo" in body
    assert "Call for pricing" not in body
    flat_rockers = {
        re.sub(r"\s+", " ", (row[0] or "")).strip(): row
        for row in rocker_rows
        if row and row[0]
    }
    split = flat_rockers["Regular Split Hickory Rocker"]
    assert split[1] in ("", None)
    assert split[2] == "$1,326"
    arms = flat_rockers["Regular Split Hickory Rocker with Arms"]
    assert arms[1] in ("", None)
    assert "$1,467" in arms[2]
    hall = flat_rockers["Hall Tree"]
    assert hall[1] in ("", None)
    assert hall[2] == "$597"
    for page in pages:
        assert len(page.strip()) > 80
        assert "$" in page
    assert "Rockers & Gliders" in pages[0] and "$2,020" in pages[0]
    assert "Rocker Cushions" in pages[0] and "$694" in pages[0]
    assert "Dining Tables" in pages[0] and "$4,194" in pages[0]
    assert "Dining Chairs" in pages[1] and "$948" in pages[1]
    assert "Bench with Slatted Top" in pages[1] and "$729" in pages[1]
    assert "Add ons" in pages[1] and "$106" in pages[1]


def test_fixture_amounts_are_absent_from_the_vendor_pdf():
    if not _SOURCE.is_file():
        pytest.skip("vendor pdf is not on this machine")
    raw = subprocess.check_output(
        ["pdftotext", "-layout", str(_SOURCE), "-"],
        text=True,
    )
    for amount in (_OAK, _HICK, _SPLIT, _ARMS, _HALL, _COMBO, _EACH, _RIGHT, _ADD, Decimal("10.01")):
        assert str(amount) not in raw


def test_vendor_pdf_spot_checks_when_present():
    if not _SOURCE.is_file():
        pytest.skip("vendor pdf is not on this machine")
    rows, stats = process_country_hill_text(read_country_hill_layout(_SOURCE), multiplier=2.7)
    assert stats == {
        "items": 36,
        "blocks": 6,
        "rockers": 13,
        "cushions": 2,
        "tables": 6,
        "chairs": 11,
        "benches": 3,
        "addons": 1,
        "multiplier": 2.7,
    }
    assert country_hill_forbidden(rows) == []
    items = {row.cells[0]: row.cells for row in _wide(rows) if row.cells and row.cells[0] != "Item"}
    assert items["Glider"] == ["Glider", "$2,020", "$2,174"]
    assert items["Regular Split Hickory Rocker"] == ["Regular Split Hickory Rocker", "", "$1,326"]
    assert items["Regular Split Hickory Rocker with Arms"][2] == "$1,467"
    assert items["Regular Split Hickory Rocker with Arms"][1] == ""
    assert items["Live Edge Walnut Slab Table"] == ["Live Edge Walnut Slab Table", "", "$6,016"]
    assert items["Fan Top Chair"][1] == "$948"
    assert items["Dayton Chair"][1] == ""
    assert items["Dayton Chair"][2] == "$1,356"
    combo = next(cells for name, cells in items.items() if name.startswith("Seat and Back Combo"))
    assert combo[1] == "$694"
    assert "quick ship" not in combo[0].casefold()
    each = next(cells for name, cells in items.items() if "separately" in name)
    assert each[1] == "$351"
    assert each[0].endswith(", each")
    addon = next(row.cells for row in _wide(rows) if row.cells[0] == "Outdoor Finish available, add")
    assert addon[1] == "$106"
    text = _flat(rows)
    assert "call for" not in text.casefold()
    assert "quick ship" not in text.casefold()
    assert "fredericksburg" not in text.casefold()
    assert "330" not in text
    assert "-" not in text
