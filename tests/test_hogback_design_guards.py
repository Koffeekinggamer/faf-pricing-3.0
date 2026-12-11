"""Guards for the Hogback Design And Finishing retail book.

Synthetic grids only. Amounts, species, and sentences here are invented and
do not match workbook cells.
"""

from __future__ import annotations

from datetime import date
from decimal import Decimal

from openpyxl import Workbook

from scripts.dealer_book import RowKind
from scripts.hogback_book import (
    BUILDER_NAME,
    PRICE_LIST_DATE,
    ascii_plain,
    assemble_hogback_rows,
    hogback_forbidden_text,
    hogback_price_list_date,
    is_hogback_builder,
    is_hogback_workbook,
    pdf_build_options,
    retail_ceil,
    scrub_dropped_clauses,
    write_hogback_retail_pdf,
)
TIER1 = "Alder, Birch"
TIER2 = "Cedar, Elm"


def _joined(parsed) -> str:
    parts: list[str] = []
    for row in parsed.rows:
        parts.append(" | ".join(str(c) for c in row.cells))
    return "\n".join(parts)


def _wide(parsed):
    return [r for r in parsed.rows if r.kind == RowKind.WIDE]


def _sample_pricing() -> list[list]:
    return [
        ["SAMPLE COLLECTION"],
        ["Item #", "Description", "Dimensions", TIER1, TIER2],
        ["ZZ2", "Hutch", '11"W x 9"D x 22"H', 17, 23],
        ["Standard Features", None, None, "Options", None],
        ['\u215c" inset panel \u2219 oak', None, None, "Canister light, each", 17],
        [None, None, None, "Knob set", 17],
        [None, None, None, "Knob set", 17],
        ["ZZ2 Options: tin panels same price"],
        [
            "Prices listed are finished prices. For unfinished items deduct 15%. "
            "Shipping to finish shop add $12."
        ],
        ["Add 35% for: Alder, Birch"],
        ["Standard Features", None, None, "Options", "Deduct"],
        ["Solid sides", None, None, "Panel sides", Decimal("0.2")],
        ["ZZ9", "Cupboard", '13"W x 8"D x 19"H', None, 19, 101],
    ]


def _sample_title() -> list[list]:
    glass = [None] * 9
    glass[0] = "Available glass choices"
    price = [None] * 9
    price[0] = 13
    price[1] = "per door"
    amber = [None] * 9
    amber[0] = "Amber pane"
    glaze = [None] * 9
    glaze[3] = "Paint and glaze add 12%"
    only = [None] * 9
    only[3] = "Paint only add 8%"
    dropped = [None] * 9
    dropped[3] = "For unfinished items deduct 15%"
    return [
        ["Effective June 3, 2024"],
        ["Finished hutches and buffets"],
        glass,
        amber,
        price,
        glaze,
        only,
        dropped,
        ["Wholesale Pricelist"],
        ["table of contents"],
    ]


def test_retail_ceil_uses_decimal_round_up():
    assert retail_ceil(Decimal("17")) == 46
    assert retail_ceil(Decimal("23"), "2.7") == 63
    assert retail_ceil(Decimal("19"), Decimal("2.7")) == 52
    assert retail_ceil(Decimal("13")) == 36
    assert retail_ceil(Decimal("10.01")) == 28
    assert Decimal("17") * Decimal("2.7") == Decimal("45.9")


def test_glyphs_become_ascii():
    assert ascii_plain('18\u00bd"') == '18 1/2"'
    assert ascii_plain('\u215c" inset') == '3/8" inset'
    assert ascii_plain("68 1\u20442\"") == '68 1/2"'
    assert ascii_plain("oak\u2219birch") == "oak, birch"
    assert ascii_plain("oak\u25a0birch") == "oak, birch"
    assert "\u2014" not in ascii_plain("a\u2014b")
    assert "\u2013" not in ascii_plain("a\u2013b")
    assert ascii_plain("a\u2014b") == "a-b"


def test_dropped_clauses_keep_percent_deduct_wording_out():
    kept = scrub_dropped_clauses(
        "Prices listed are finished prices. For unfinished items deduct 15%. "
        "Shipping to finish shop add $12."
    )
    assert kept == "Prices listed are finished prices"
    assert "unfinished" not in kept.casefold()
    assert "finish shop" not in kept.casefold()


def test_synthetic_book_prices_features_and_single_column():
    parsed = assemble_hogback_rows(_sample_pricing(), _sample_title(), multiplier=2.7)
    assert parsed.warnings == []
    assert parsed.item_count == 2
    text = _joined(parsed)
    assert hogback_forbidden_text(parsed.rows) == []
    assert "unfinished" not in text.casefold()
    assert "finish shop" not in text.casefold()
    assert "wholesale" not in text.casefold()
    assert "dealer" not in text.casefold()
    assert "table of contents" not in text.casefold()
    assert "\u2014" not in text and "\u2013" not in text
    assert "Tier 1" not in text and "Tier 2" not in text
    assert "$101" not in text and "$273" not in text

    headers = [r.cells for r in _wide(parsed) if r.cells and r.cells[0] == "Item #"]
    assert len(headers) == 1
    assert headers[0][1] == "Description"
    assert headers[0][2] == "Dimensions"
    assert "Alder" in headers[0][3] and "Birch" in headers[0][3]
    assert "Cedar" in headers[0][4] and "Elm" in headers[0][4]
    assert all(len(r.cells) <= 5 for r in _wide(parsed))
    assert all(len(r.cells) == 5 for r in _wide(parsed) if r.cells and r.cells[0] in {"Item #", "ZZ2", "ZZ9"})

    items = {r.cells[0]: r.cells for r in _wide(parsed) if r.cells and r.cells[0] in {"ZZ2", "ZZ9"}}
    assert items["ZZ2"] == ["ZZ2", "Hutch", '11"W x 9"D x 22"H', "$46", "$63"]
    assert items["ZZ9"] == ["ZZ9", "Cupboard", '13"W x 8"D x 19"H', "", "$52"]
    assert items["ZZ9"][3] == ""

    feature_rows = [r.cells for r in _wide(parsed) if r.cells and str(r.cells[1]).startswith("- ")]
    assert feature_rows
    assert all(c == "" for row in feature_rows for c in row[3:])
    light = next(r.cells for r in _wide(parsed) if "Canister light" in " ".join(r.cells))
    assert light[1] == "Canister light, each"
    assert light[3] == "$46" and light[4] == "$46"
    assert "inset" not in light[1]
    assert any("3/8\" inset panel, oak" in " ".join(r.cells) for r in _wide(parsed))
    assert text.count("Knob set") == 1
    assert "tin panels same price" in text
    assert "deduct 20%" in text
    panel = next(r.cells for r in _wide(parsed) if r.cells[1] == "Panel sides")
    assert panel[2] == "deduct 20%"
    assert "Solid sides" not in " ".join(panel)

    assert "Effective June 3, 2024" in text
    assert "Amber pane" in text and "$36" in text and "per door" in text
    assert "+12%" in text and "+8%" in text and "+35%" in text
    assert "SAMPLE COLLECTION" in text


def test_dispatch_stays_opt_in():
    assert is_hogback_builder(BUILDER_NAME)
    assert is_hogback_builder(" hogback design and finishing ")
    assert not is_hogback_builder("Rainbow Bedding")
    assert not is_hogback_builder("Hillside Chair")
    opts = pdf_build_options(BUILDER_NAME)
    assert opts["empty_table_cells_as_dash"] is False
    assert opts["fresh_narrow_page"] is False
    assert opts["invariant"] is True
    assert "\u2014" not in opts["document_title"]
    assert PRICE_LIST_DATE == "2026-04-01"


def test_workbook_fingerprint_ignores_master(tmp_path):
    path = tmp_path / "lookalike.xlsx"
    wb = Workbook()
    pricing = wb.active
    pricing.title = "Pricing"
    pricing.append(["Item #", "Description", "Dimensions", "Alder Hickory", "Birch Maple"])
    pricing.append(["ZZ2", "Hutch", '11"W x 9"D x 22"H', 17, 23])
    title = wb.create_sheet("Title Page")
    title.append(["Effective June 3, 2024"])
    master = wb.create_sheet("MASTER")
    master.append(["ZZ2", "Hutch", '11"W x 9"D x 22"H', 101, 101, 101])
    wb.save(path)
    wb.close()

    assert is_hogback_workbook(path)
    assert hogback_price_list_date(path) == date(2024, 6, 3)
    from scripts.hogback_book import process_hogback_workbook

    result = process_hogback_workbook(path, multiplier=2.7)
    text = "\n".join(" | ".join(r.cells) for r in result.rows)
    assert "$46" in text and "$63" in text
    assert "$273" not in text
    assert result.warnings == []

    plain = tmp_path / "other.xlsx"
    other = Workbook()
    other.active.title = "Sheet1"
    other.active.append(["Item", 17])
    other.save(plain)
    other.close()
    assert not is_hogback_workbook(plain)


def test_pdf_is_deterministic_and_dash_free(tmp_path):
    parsed = assemble_hogback_rows(_sample_pricing(), _sample_title(), multiplier=2.7)
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_hogback_retail_pdf(parsed.rows, first, updated="2026-11-23")
    write_hogback_retail_pdf(parsed.rows, second, updated="2026-11-23")
    assert first.read_bytes() == second.read_bytes()
    import pdfplumber

    with pdfplumber.open(first) as pdf:
        text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    assert "\u2014" not in text and "\u2013" not in text
    assert "$46" in text and "$52" in text
    assert "unfinished" not in text.casefold()
    assert "finish shop" not in text.casefold()
