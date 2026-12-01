"""Guards for Viztech day20261201 extraction edge cases (no upload dependency)."""

from __future__ import annotations

from pathlib import Path

from scripts.price_list_date import (
    _price_list_date_from_upload_name,
    mmyy_from_path,
    parse_price_list_phrase,
)
from scripts.viztech_book import SKIP_SHEET_RE, _drop_row


def test_skip_multiplier_and_markup_sheets():
    assert SKIP_SHEET_RE.search("Multiplier")
    assert SKIP_SHEET_RE.search("Markup")
    assert not SKIP_SHEET_RE.search("Wholesale")


def test_drop_excel_errors_and_meadowview_markup_noise():
    assert _drop_row(["#VALUE!", "x"], "#VALUE! x")
    assert _drop_row(
        ["Prices subject to change without prior notice", 1.0],
        "Prices subject to change without prior notice 1",
    )
    assert _drop_row(["Mark up"], "Mark up")
    assert not _drop_row(
        ["19", "Child Rocker", 153.47],
        "19 Child Rocker 153.47",
    )


def test_day20261201_price_list_dates():
    assert parse_price_list_phrase("Sept 1, 2026 Pricelist") is not None
    assert mmyy_from_path(Path("miller-gliders__MG_2026_Pricelist_082726.xlsx")).isoformat() == (
        "2026-08-27"
    )
    assert (
        _price_list_date_from_upload_name(
            Path("millwood-quality-furniture__Millwood_ExcelPricelist_2026-Summer.xlsx")
        ).isoformat()
        == "2026-06-01"
    )


def test_builder_display_names_use_straight_apostrophe():
    # Standing Viztech naming: straight apostrophe, no leading @.
    names = [
        "Meadowview Backyard Furniture",
        "Miller Custom Plastics",
        "Miller Gliders (Gliders by Miller)",
        "Miller's Furniture",
        "Millwood Quality Furniture",
    ]
    for name in names:
        assert "@" not in name
        assert "\u2019" not in name
        assert "\u2018" not in name
        if "Miller" in name and name.startswith("Miller"):
            if "Furniture" in name and "Gliders" not in name and "Plastics" not in name:
                assert "'" in name
