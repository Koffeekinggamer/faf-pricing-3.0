"""Spectrum Finishing charge guards. Fixtures are made up."""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import openpyxl
import pdfplumber

from scripts.builders_data import load_builders, slugify
from scripts.multipliers_data import load_multipliers, load_passthrough_builders
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import find_text_past_right_margin
from scripts.pricing_lib import retail_whole_dollar
from scripts.spectrum_book import (
    BUILDER,
    DOC_TITLE,
    EFFECTIVE,
    MULTIPLIER,
    PRICE_LIST_DATE,
    Rates,
    category_prices,
    clean_item_name,
    load_rates,
    process_spectrum_workbook,
    spectrum_forbidden,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Spectrum_Finishing.pdf"

_FORBIDDEN = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|net\s*price|"
    r"discontinued|approx|call for|contact us|password|unfinished|\bunf\b|"
    r"\bsamples?\b",
    re.I,
)


def _standard_rates() -> Rates:
    return Rates(
        cat1=Decimal("1"),
        cat2=Decimal("1.8"),
        cat3=Decimal("2.4"),
        tone1=Decimal("1.4"),
        tone2=Decimal("2.2"),
        tone3=Decimal("2.8"),
        sheen=Decimal("0.4"),
    )


def _fixture_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    settings = wb.active
    settings.title = "Setting's"
    settings["B3"] = 0
    settings["B4"] = 0.8
    settings["B5"] = 1.4
    settings["B9"] = 0.4
    settings["B10"] = 1.2
    settings["B11"] = 1.8
    settings["B13"] = 0.4
    cover = wb.create_sheet("Cover Page")
    cover["U16"] = 0
    cover["U15"] = "Markup"
    beds = wb.create_sheet("Beds")
    beds["B3"] = 16
    beds["E3"] = 3
    beds["B5"] = "Doors, Drawers"
    beds["E5"] = 'ENTER AMT OVER 84"'
    beds["A6"] = "Queen Bed"
    beds["F6"] = 181
    beds["A8"] = "Sample display (Net Price)"
    beds["F8"] = 999
    beds["A10"] = "Nightstand"
    beds["F10"] = 52
    samples = wb.create_sheet("Stain samples-Pens")
    samples["A5"] = "Stain Touch-up Pens"
    samples["F5"] = 8
    samples["A9"] = "Satellite Sample display"
    samples["F9"] = 695
    wb.save(path)
    wb.close()


def test_known_printed_dollars_mark_up_once():
    rates = _standard_rates()
    queen = category_prices(181, rates)
    assert queen == {
        "cat1": 181,
        "cat2": 326,
        "cat3": 435,
        "tone1": 254,
        "tone2": 399,
        "tone3": 507,
        "sheen": 73,
    }
    assert retail_whole_dollar(181, MULTIPLIER) == 489
    assert retail_whole_dollar(326, MULTIPLIER) == 881
    assert retail_whole_dollar(435, MULTIPLIER) == 1175
    assert retail_whole_dollar(73, MULTIPLIER) == 198
    assert retail_whole_dollar(52, MULTIPLIER) == 141
    assert retail_whole_dollar(16, MULTIPLIER) == 44
    assert retail_whole_dollar(3, MULTIPLIER) == 9
    # A second pass would be 489 × 2.7, which is not the floor price.
    assert retail_whole_dollar(489, MULTIPLIER) != 489


def test_fixture_drops_samples_displays_and_net_price(tmp_path: Path):
    path = tmp_path / "spectrum-look-alike.xlsx"
    _fixture_workbook(path)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        assert load_rates(wb).cat2 == _standard_rates().cat2
    finally:
        wb.close()

    rows, stats = process_spectrum_workbook(
        path, require_all=False, require_paper=False
    )
    assert stats["dropped_net_price"] == ["Sample display (Net Price)"]
    assert stats["dropped_sample_rows"] == 2
    assert stats["priced_rows"] == 2
    blob = "\n".join(str(cell) for row in rows for cell in row.cells)
    assert "Sample" not in blob and "sample" not in blob
    assert "display" not in blob.casefold()
    assert "Net Price" not in blob and "net price" not in blob.casefold()
    assert "Touch-up" not in blob and "999" not in blob
    assert "Markup" not in blob
    assert DOC_TITLE in blob
    assert EFFECTIVE in blob
    assert "Queen Bed" in blob
    assert "$489" in blob and "$881" in blob and "$1,175" in blob and "$198" in blob
    assert "Nightstand" in blob and "$141" in blob
    assert "Per door or drawer: $44" in blob
    assert "Over 84 in. wide, per inch: $9" in blob
    assert "$181" not in blob and "$326" not in blob and "$16" not in blob
    assert spectrum_forbidden(rows) == []
    assert "\u2014" not in blob and "\u2013" not in blob


def test_item_wording_uses_inches_and_drops_calculator_notes():
    assert clean_item_name(" Queen Bed") == "Queen Bed"
    assert clean_item_name('30"W X 36"H ') == "30 in. wide x 36 in. high"
    assert clean_item_name('30"WX  84"H') == "30 in. wide x 84 in. high"
    assert clean_item_name("Bookcase or Heavy  (5x5post) Queen Bed") == (
        "Bookcase or Heavy (5 x 5 post) Queen Bed"
    )
    assert clean_item_name('36" X  48"') == "36 x 48 in."
    assert (
        clean_item_name("Canopy Rails ( Set only) Add $ to bed")
        == "Canopy rails (set only), added to the bed price"
    )
    assert clean_item_name("Wall Bed ( with out towers)") == "Wall Bed (without towers)"
    assert clean_item_name('Cedar/ Blanket Chest 24"') == "Cedar or blanket Chest 24 in."
    assert "\u2013" not in clean_item_name("oak\u2013cherry")
    assert "\u2014" not in clean_item_name("oak\u2014cherry")


def test_multiplier_is_two_point_seven_and_not_passthrough():
    names = load_passthrough_builders()
    assert BUILDER not in names
    assert MULTIPLIER == 2.7
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER] == 2.7


def test_catalog_entry_sorted_with_future_effective_date():
    # No existing test rejects a future price_list_date (Lamb Woodworking is
    # already 2027-01-01), so this entry does not need a narrowed exception.
    builders = load_builders(REPO / "data" / "builders.json")
    assert len(builders) == 180
    names = [row["name"] for row in builders]
    index = names.index(BUILDER)
    assert names[index - 1] == "Southedge Furniture"
    assert names[index + 1] == "Spotts Road Woodworks LLC"
    entry = builders[index]
    assert entry["pdf"] == "sheets/Spectrum_Finishing.pdf"
    assert entry["price_list_date"] == PRICE_LIST_DATE == "2027-05-01"
    assert entry["updated"] == "2026-12-16"
    assert "note" not in entry
    assert slugify(BUILDER) == "Spectrum_Finishing"
    assert set(load_multipliers(REPO / "data" / "multipliers.json")) == set(names)


def test_committed_pdf_title_spots_wording_and_margins():
    assert PDF.is_file()
    assert_pdfs_no_overlap([PDF])
    assert find_text_past_right_margin(PDF) == []
    with pdfplumber.open(PDF) as doc:
        title = (doc.metadata or {}).get("Title") or ""
        assert title == DOC_TITLE
        assert EFFECTIVE in title
        pages = [(page.extract_text() or "") for page in doc.pages]
    assert len(pages) >= 2
    body = "\n".join(pages)
    assert _FORBIDDEN.search(body) is None
    assert "\u2014" not in body and "\u2013" not in body
    assert re.search(r"\$\d[\d,]*\.\d", body) is None
    assert "@" not in body
    assert "Touch-up" not in body and "Satellite" not in body
    assert "Breakfast Nook" not in body
    assert "Mobile Murphy" not in body
    assert "Jewelry Mirror" not in body
    for page in pages:
        assert EFFECTIVE in page
        assert "$" in page
        assert len(page.strip()) > 80
    assert DOC_TITLE in pages[0]
    beds = [text for text in pages if "Queen Bed" in text]
    assert len(beds) == 1
    queen = beds[0]
    assert "Beds" in queen
    assert "$489" in queen and "$881" in queen and "$1,175" in queen and "$198" in queen
    assert "Nightstand" in body and "$141" in body
    assert "Per door or drawer: $44" in body
    assert "Over 84 in. wide, per inch: $9" in body
    # Six more printed charges, each marked up once.
    assert retail_whole_dollar(240, MULTIPLIER) == 648
    assert "King Bed" in body and "$648" in body
    assert retail_whole_dollar(45, MULTIPLIER) == 122
    assert "Side Chair" in body and "$122" in body
    assert retail_whole_dollar(200, MULTIPLIER) == 540
    assert "Baby Crib" in body and "$540" in body
    assert retail_whole_dollar(60, MULTIPLIER) == 162
    assert "End Table" in body and "$162" in body
    assert retail_whole_dollar(238, MULTIPLIER) == 643
    assert "$643" in body
    assert retail_whole_dollar(263, MULTIPLIER) == 711
    assert "$711" in body
    assert "Display cabinet" in body or "display cabinet" in body
    assert "Category 2:" in body and "Category 3:" in body
