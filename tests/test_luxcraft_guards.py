"""Guards for the LuxCraft retail book.

The staged extract is not in this repo. Spot checks use the published retail
figures. A regen from the local extract is skipped when that file is absent.
"""

from __future__ import annotations

import re
from decimal import Decimal
from pathlib import Path

import pytest

from scripts.luxcraft_book import (
    BUILDER_NAME,
    CLEANER_SKUS,
    CUSHION_SKUS,
    DEFAULT_SOURCE,
    EFFECTIVE_LABEL,
    EXPECTED_TOTAL,
    FRAME_SKUS,
    HEIGHT_NOTE,
    MULTIPLIER,
    PDF_TITLE,
    PRICE_LIST_DATE,
    UPDATED,
    Item,
    ParsedList,
    build_rows,
    forbidden_text,
    format_retail,
    nonstock_note,
    parse_luxcraft_text,
    pdf_build_options,
    retail_ceil,
    write_from_path,
    write_luxcraft_pdf,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "LuxCraft.pdf"

# 27 glider rows (the plain series has no swivel), 147 item rows in the extract.
SKUS = (
    "5APS", "4APS", "5COPS", "4COPS", "5CPS", "4CPS", "5PPS", "4PPS",
    "5APG", "5APBAG", "4APG", "4APBAG", "2APG", "2APBAG", "2SAPG", "5COPG",
    "5COPBAG", "4COPG", "4COPBAG", "2COPG", "2COPBAG", "2SCOPG", "5CPG", "5CPBAG",
    "4CPG", "4CPBAG", "2CPG", "2CPBAG", "2SCPG", "5PPG", "5PPBAG", "4PPG",
    "4PPBAG", "2PPG", "2PPBAG", "4COPB", "2COPB", "4CPB", "2CPB", "4PPB",
    "2PPB", "UCC", "UAC", "PDAC", "RAC", "LAC", "PFAC", "PLC",
    "UCL", "PCR", "PGR", "PPR", "LDSC", "LDSL", "LDSS", "LDSSLCU",
    "LDSO", "LDSSR", "LDSLS", "LDSAES", "LDSSBS", "LDSCSSB", "LDSCOS", "LDSCCS",
    "LDSCS", "PABC", "PASC", "ASC", "AAC", "CSC", "CAC", "ISC",
    "USWC", "USC", "UARC", "CDB41", "CDB72", "P28TB", "P52TB", "PBS",
    "PBAT", "30SBT", "P41ST", "P4RT", "IDT44S", "IDT4472R", "P46OT", "P46RT",
    "UDT36R", "UDT46O", "UDT38R", "UDT48O", "UDT310R", "UDT410O", "POPT", "P6RPT",
    "IBT", "PSB", "LFT60R", "LFT62R", "LFT79R", "LFP46R", "LFP51R", "IET",
    "PET", "PDET", "PDET28", "BTT", "ICT", "PCT", "PDCT", "PGF",
    "PDAF", "PSCH", "PCH", "EP18", "EP22", "EP26", "P24SP", "P15SP",
    "PTC", "POLBRI", "PBCK", "1224SSBC", "1242SSBC", "20RSSBC", "VAFW", "VAFC",
    "CVSSW", "CVSSC", "SHKIT", "SS", "SCSS", "SC", "2SC", "4SC",
    "5SC", "15TP", "19TP", "41CBC", "72CBC", "DCSC", "LC", "LP",
    "NP", "9MU", "UFE",
)

# Source amount -> retail whole dollars. ceil(amount * 2.5), once.
SPOTS = (
    (Decimal("545"), 1363),
    (Decimal("600"), 1500),
    (Decimal("610"), 1525),
    (Decimal("652"), 1630),
    (Decimal("667"), 1668),
    (Decimal("709"), 1773),
    (Decimal("188"), 470),
    (Decimal("245"), 613),
    (Decimal("408"), 1020),
    (Decimal("449"), 1123),
    (Decimal("469"), 1173),
    (Decimal("516"), 1290),
    (Decimal("483"), 1208),
    (Decimal("531"), 1328),
    (Decimal("2191"), 5478),
    (Decimal("2326"), 5815),
    (Decimal("2280"), 5700),
    (Decimal("2424"), 6060),
    (Decimal("2350"), 5875),
    (Decimal("2501"), 6253),
    (Decimal("18"), 45),
    (Decimal("437"), 1093),
    (Decimal("523"), 1308),
    (Decimal("50"), 125),
)

FORBIDDEN = (
    "wholesale",
    "dealer",
    "cost",
    "markup",
    "multiplier",
    "call for",
    "contact us",
    "polyfrnws",
    "sugarcreek",
    "phone",
    "fax",
)


def _pdf_text() -> str:
    import pdfplumber

    with pdfplumber.open(PDF) as doc:
        return "\n".join((page.extract_text() or "") for page in doc.pages)


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", text)


def test_multiplier_and_retail_ceil_spots():
    assert MULTIPLIER == Decimal("2.5")
    assert EXPECTED_TOTAL == 147
    assert len(SKUS) == 147
    assert len(set(SKUS)) == 147
    for amount, retail in SPOTS:
        assert retail_ceil(amount) == retail
        assert format_retail(f"{amount}") == f"${retail:,}"
    assert format_retail("NA") == "NA"
    assert nonstock_note(Decimal("50.00")) == (
        "See 2026 Master Catalog for each item's stock colors. "
        "For non-stock colors, add $125."
    )
    # 10.01 * 2.5 = 25.025 -> 26, not a truncated 25.
    assert retail_ceil(Decimal("10.01")) == 26


def test_pdf_options_do_not_change_shared_defaults():
    opts = pdf_build_options()
    assert opts["empty_table_cells_as_dash"] is False
    assert opts["fresh_narrow_page"] is False
    assert opts["invariant"] is True
    assert opts["document_title"] == PDF_TITLE
    assert "\u2014" not in opts["document_title"]
    assert "\u2013" not in opts["document_title"]


def test_builders_and_multipliers_json():
    import json

    builders = json.loads((REPO / "data" / "builders.json").read_text())
    names = [b["name"] for b in builders]
    assert names.count(BUILDER_NAME) == 1
    lux = builders[names.index(BUILDER_NAME)]
    assert lux["pdf"] == "sheets/LuxCraft.pdf"
    assert lux["updated"] == UPDATED == "2026-12-12"
    assert lux["price_list_date"] == PRICE_LIST_DATE == "2026-10-05"
    assert names[names.index(BUILDER_NAME) - 1] == "LR Furniture"
    assert names[names.index(BUILDER_NAME) + 1] == "M&M Enterprises"

    multipliers = json.loads((REPO / "data" / "multipliers.json").read_text())
    assert multipliers[BUILDER_NAME] == 2.5
    keys = list(multipliers)
    assert keys[keys.index(BUILDER_NAME) - 1] == "LR Furniture"
    assert keys[keys.index(BUILDER_NAME) + 1] == "M&M Enterprises"


def test_committed_pdf_skus_prices_and_wording():
    assert PDF.is_file()
    raw = _pdf_text()
    text = _norm(raw)
    for sku in SKUS:
        assert re.search(rf"\b{re.escape(sku)}\b", raw), sku
    assert "5APS 5' Adirondack Swing $1,363 $1,500" in text
    assert "LDSC Lanai Deep Seating Chair $1,525 $1,630 $1,668 $1,773" in text
    assert "$470" in text and "$613" in text
    assert "PASC Adirondack Swivel Chair $1,020 $1,123 $1,173 $1,290 $1,208 $1,328" in text
    assert (
        "LFT79R Lumin Fire Table 79\" Rectangular $5,478 $5,815 $5,700 $6,060 $5,875 $6,253"
        in text
    )
    assert "POLBRI Poly Brite $45" in text
    assert "VAFW A-Frame Vinyl Swing Stand - White $1,093" in text
    assert "9MU Umbrella $1,308" in text
    assert "Standard" in text
    assert "Premium Woodgrain" in text
    assert "For non-stock colors, add $125" in text
    assert EFFECTIVE_LABEL in text
    assert "Updated Dec 12, 2026" in text
    assert PDF_TITLE in text
    assert HEIGHT_NOTE in text
    assert "Please reference ordering guide." in text
    assert "Deep Seating Frame Components" in text
    assert "Deep Seating Cushion Sets" in text
    assert "Sunbrella" in text and "Fabric" in text
    assert "Leatherette" in text and "Marine" in text
    assert "Accessories: Cleaners & Burner Covers" in text
    assert raw.count("\u2014") == 0
    assert raw.count("\u2013") == 0
    lowered = raw.casefold()
    for word in FORBIDDEN:
        assert word not in lowered
    assert "http" not in lowered
    assert "@" not in raw


def test_synthetic_book_prices_na_and_is_deterministic(tmp_path: Path):
    def item(sku: str, *prices: str) -> Item:
        return Item(sku, "Sample piece", list(prices))

    parsed = ParsedList(nonstock=Decimal("50.00"))
    parsed.sections = {
        "Swings": [item("ZZSW", "10.00", "11.00")],
        "Gliders": [item("ZZGL", "NA", "12.50")],
        "Benches": [item("ZZBN", "8.00", "9.00")],
        "Deck Chairs": [item("ZZDC", "4.00", "5.00")],
        "Deep Seating": [item("ZZDS", "10.00", "11.00", "12.00", "13.00")],
        "Deep Seating Components": [
            item("LDSAES", "10.00", "11.00"),
            item("LDSSBS", "10.00", "11.00"),
            item("LDSCSSB", "10.00", "11.00"),
            item("LDSCOS", "10.00", "11.00"),
            item("LDSCCS", "10.00", "11.00"),
            item("LDSCS", "10.00", "11.00"),
        ],
        "Seating": [item("ZZST", "NA", "10.00", "11.00", "12.00", "13.00", "14.00")],
        "Tables": [item("ZZTB", "10.00", "11.00", "12.00", "13.00", "14.00", "15.00")],
        "Fire Tables": [item("ZZFT", "10.00", "11.00", "12.00", "13.00", "14.00", "15.00")],
        "Fire Pits": [item("ZZFP", "10.00", "11.00")],
        "Accessories": [
            item("ZZAC", "10.00", "11.00"),
            *[item(sku, "10.00") for sku in CLEANER_SKUS],
        ],
        "Swing Accessories": [item("ZZSA", "10.00")],
        "Soft Goods": [item("ZZSG", "10.00")],
    }
    rows = build_rows(parsed)
    assert forbidden_text(rows) == []
    blob = _norm(" ".join(str(c) for row in rows for c in row.cells))
    assert "\u2014" not in blob and "\u2013" not in blob
    assert "$25" in blob and "$28" in blob  # ceil(10 * 2.5), ceil(11 * 2.5)
    assert "NA" in blob
    assert "For non-stock colors, add $125." in blob
    assert FRAME_SKUS[0] in blob and CUSHION_SKUS[0] in blob
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_luxcraft_pdf(rows, first)
    write_luxcraft_pdf(rows, second)
    assert first.read_bytes() == second.read_bytes()


def test_local_source_regen_matches_committed_pdf(tmp_path: Path):
    if not DEFAULT_SOURCE.is_file():
        pytest.skip("LuxCraft source extract is not on this machine")
    parsed = parse_luxcraft_text(DEFAULT_SOURCE.read_text(encoding="utf-8"))
    assert parsed.skus() == list(SKUS)
    assert retail_ceil(parsed.nonstock) == 125
    first = tmp_path / "LuxCraft-1.pdf"
    second = tmp_path / "LuxCraft-2.pdf"
    write_from_path(DEFAULT_SOURCE, first)
    write_from_path(DEFAULT_SOURCE, second)
    assert first.read_bytes() == second.read_bytes()
    assert PDF.is_file()
    assert first.read_bytes() == PDF.read_bytes()
