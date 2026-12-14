"""Guards for Viztech day20261202 extraction edge cases (no upload dependency).

No real wholesale numbers or catalog dimensions appear anywhere in this file;
all sample prices and dims are made-up look-alike data.
"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path

import pytest

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_day20261202 import (
    DAY20261202_PROFILE_BUILDERS,
    _apply_nisley_item_fix,
    _header_specs,
    _nisley_item_groups,
    _nisley_mmddyy_date,
    _NISLEY_SKIP_SHEETS,
    _sanitize_eighths,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

# Pinned content hashes for the shared engine files day20261202 must not touch
# beyond a minimal no-op dispatch hook. Any change to these files (including
# new day-pack logic creeping back in) should be deliberate and re-pin this.
PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned for the day20261203 dispatch hook. price_list_date.py is unchanged.
# Re-pinned again for the day20261206 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "efb087caf1ecc1bcabaccd052a6d41e3a96d75cb71999231fed43b63c023410f"
IMPORT_VIZTECH_BATCH_SHA256 = "8517064d1fe697288cfb470b98390c57e0ca18f78d6bf19f843894322eff7f35"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_shared_engine_files_isolation_guard():
    """scripts/price_list_date.py must stay byte-identical to main, and
    scripts/viztech_book.py / scripts/import_viztech_batch.py must stay
    hook-only, so regenerating every other builder is unaffected by this
    day pack."""
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256, (
        "scripts/price_list_date.py drifted from the pinned main content; "
        "day20261202 date logic belongs in scripts/viztech_day20261202.py"
    )
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256, (
        "scripts/viztech_book.py drifted beyond the pinned no-op dispatch hook; "
        "day20261202 parsing logic belongs in scripts/viztech_day20261202.py"
    )
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256, (
        "scripts/import_viztech_batch.py drifted beyond the pinned no-op "
        "dispatch hook; day20261202 logic belongs in "
        "scripts/viztech_day20261202.py"
    )


def test_day_profile_builder_allowlist_is_exact():
    expected = frozenset({"Nisley Cabinet LLC"})
    assert DAY20261202_PROFILE_BUILDERS == expected
    for name in expected:
        assert is_day_pack_builder(name)
        assert not uses_compact_first_page(name)
    assert not is_day_pack_builder("Jericho Woodworking")
    assert not is_day_pack_builder("Blu Furniture")
    # Name normalization: straight-apostrophe match, no leading '@', and
    # case-insensitive, same as the rest of the day-pack dispatch chain.
    assert is_day_pack_builder("@Nisley Cabinet LLC")
    assert is_day_pack_builder("nisley cabinet llc")
    assert normalize_builder_name("@Nisley Cabinet LLC") == "Nisley Cabinet LLC"
    assert normalize_builder_name("Nisley Cabinet LLC\u2019s") == "Nisley Cabinet LLC's"


def test_nisley_skip_sheets_are_lowercased_for_casefold_matching():
    for name in _NISLEY_SKIP_SHEETS:
        assert name == name.casefold()
    assert "read first!" in _NISLEY_SKIP_SHEETS
    assert "front cover" in _NISLEY_SKIP_SHEETS
    assert "so-old" in _NISLEY_SKIP_SHEETS


def test_header_specs_finds_every_item_header_anchor_look_alike():
    row = ["Item #", None, None, "Item #", None, None]
    specs = _header_specs(row)
    assert [s["anchor"] for s in specs] == [0, 3]
    assert _header_specs(["Nothing", "here"]) == []


def test_nisley_item_groups_single_block_recovers_all_dims_look_alike():
    """Regression guard for the shared engine's 2-column mid-text window:
    a single-grid row with 3 dimension cells (width/height/depth) must keep
    all three, not just the first two."""
    raw_rows = [
        ["Item #", "Width", "Height", "Depth", "Wood A", "Wood B"],
        ["SB-1001", "40''", "30''", "18''", 103.17, 121.29],
    ]
    groups = _nisley_item_groups(raw_rows, 2.7)
    assert len(groups) == 1
    [(code, cells)] = groups[0]
    assert code == "SB-1001"
    assert cells[:4] == ["SB-1001", "40''", "30''", "18''"]
    assert cells[4] == f"${retail_whole_dollar(103.17, 2.7):,}"
    assert cells[5] == f"${retail_whole_dollar(121.29, 2.7):,}"


def test_nisley_item_groups_splits_two_up_grid_look_alike():
    """Regression guard for the dual-block merge bug: a row with two
    'Item #' header anchors must yield two independent items, each with its
    own dims and its own half of the price cells -- never one item's price
    derived from the other's."""
    raw_rows = [
        ["Item #", "Width", None, None, "Item #", "Width", None, None],
        ["SB-2001", "40''", 103.17, 143.51, "SB-9001", "52''", 93.41, 133.43],
    ]
    groups = _nisley_item_groups(raw_rows, 2.7)
    assert len(groups) == 1
    pairs = dict(groups[0])
    assert set(pairs) == {"SB-2001", "SB-9001"}
    first = pairs["SB-2001"]
    second = pairs["SB-9001"]
    assert first[0] == "SB-2001"
    assert first[-2:] == [
        f"${retail_whole_dollar(103.17, 2.7):,}",
        f"${retail_whole_dollar(143.51, 2.7):,}",
    ]
    assert second[0] == "SB-9001"
    assert second[-2:] == [
        f"${retail_whole_dollar(93.41, 2.7):,}",
        f"${retail_whole_dollar(133.43, 2.7):,}",
    ]
    # Never cross-contaminated: neither item's price list equals the other's.
    assert first[-2:] != second[-2:]


def test_nisley_item_groups_peeks_ahead_for_two_up_dims_only_when_inline_is_empty():
    """The vanity/designer-island layout prints each block's dims on the
    raw row(s) right below the item row, in the same column as its own item
    code. That peek-ahead must only fire when nothing was found inline, so a
    single-grid sheet's own standalone description rows (e.g. a bare 'Option:'
    note) are never swallowed as if they were dims."""
    raw_rows = [
        ["Item #", None, "Item #", None],
        ["VA-100", 47.37, "VA-900", 61.19],
        ["24''W x 35''H", None, "48''W x 35''H", None],
    ]
    groups = _nisley_item_groups(raw_rows, 2.7)
    pairs = dict(groups[0])
    assert pairs["VA-100"][1] == "24''W x 35''H"
    assert pairs["VA-900"][1] == "48''W x 35''H"

    # Single-grid sheet: a standalone note below an item row must not be
    # absorbed into that item's dims, since its own inline window already
    # found a real dimension.
    raw_rows_single = [
        ["Item #", "Width"],
        ["SB-3001", "40''", 103.17],
        ["Option: add $54", None],
    ]
    groups_single = _nisley_item_groups(raw_rows_single, 2.7)
    [(code, cells)] = groups_single[0]
    assert code == "SB-3001"
    assert cells == ["SB-3001", "40''", f"${retail_whole_dollar(103.17, 2.7):,}"]


def test_apply_nisley_item_fix_replaces_merged_wide_row_with_split_rows():
    raw_rows = [
        ["Item #", "Width", None, None, "Item #", "Width", None, None],
        ["SB-2001", "40''", 103.17, 143.51, "SB-9001", "52''", 93.41, 133.43],
    ]
    # Simulates the shared engine's buggy output: one WIDE row carrying only
    # the first item's code with all 4 prices merged onto it.
    rows = [
        ProcessedRow(RowKind.SECTION, ["Sample"]),
        ProcessedRow(RowKind.WIDE, ["SB-2001", "40''", "$279", "$388", "$253", "$361"]),
    ]
    fixed = _apply_nisley_item_fix(rows, raw_rows, 2.7)
    wide_rows = [pr for pr in fixed if pr.kind == RowKind.WIDE]
    assert len(wide_rows) == 2
    assert {pr.cells[0] for pr in wide_rows} == {"SB-2001", "SB-9001"}


def test_nisley_mmddyy_date_parses_filename_suffix():
    assert _nisley_mmddyy_date(Path("NC_2026-Pricelist_031626.xlsx")) is not None
    got = _nisley_mmddyy_date(Path("NC_2026-Pricelist_031626.xlsx"))
    assert got.isoformat() == "2026-03-16"
    assert _nisley_mmddyy_date(Path("NC_2026_Round_Table_Pricelist_1026.xls")) is None


def test_infer_for_viztech_files_prefers_mmddyy_and_falls_back_to_mmyy(tmp_path: Path):
    main_path = tmp_path / "nisley-cabinets-llc__NC_2026-Pricelist_031626.xlsx"
    main_path.write_bytes(b"")
    rt_path = tmp_path / "nisley-cabinets-llc__NC_2026_Round_Table_Pricelist_1026.xls"
    rt_path.write_bytes(b"")

    got_main = infer_for_viztech_files([main_path])
    assert got_main is not None and got_main.isoformat() == "2026-03-16"

    got_rt = infer_for_viztech_files([rt_path])
    assert got_rt is not None and got_rt.isoformat() == "2026-10-01"

    got_both = infer_for_viztech_files([main_path, rt_path])
    assert got_both == max(got_main, got_rt)


def test_sanitize_eighths_rewrites_unsupported_glyphs_and_leaves_others_alone():
    """The PDF's base-14 font has no glyph for eighths fractions (⅛⅜⅝⅞),
    which render as a blank box, so they must become plain ASCII text.
    Quarter/half fractions (¼½¾) and other WinAnsi-safe punctuation (en dash,
    curly quotes, bullets) are supported and must be left untouched."""
    assert _sanitize_eighths('35\u215e"') == '35 7/8"'
    assert _sanitize_eighths("23 \u215c''") == "23 3/8''"
    assert _sanitize_eighths("\u215b cup") == "1/8 cup"
    assert _sanitize_eighths('87\u00be"') == '87\u00be"'
    assert _sanitize_eighths("a \u2013 b \u201cq\u201d \u2022") == "a \u2013 b \u201cq\u201d \u2022"


def test_merge_builder_files_unknown_builder_returns_empty():
    res = merge_builder_files([Path("/nonexistent.xlsx")], builder_name="Nobody", multiplier=2.7)
    assert res.rows == []
    assert res.warnings


def test_nisley_cabinet_pdf_has_no_forbidden_terms_when_built():
    pdf_path = REPO_ROOT / "sheets" / "Nisley_Cabinet_LLC.pdf"
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    with pdfplumber.open(pdf_path) as pdf:
        page1_text = pdf.pages[0].extract_text() or ""
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)
    assert "$" in full_text, "Nisley_Cabinet_LLC.pdf has no dollar amounts anywhere"
    assert page1_text.strip(), "Nisley_Cabinet_LLC.pdf page 1 is empty"

    forbidden_terms = ["wholesale", "dealer", "call for", "unfinished"]
    lower_text = full_text.lower()
    for term in forbidden_terms:
        assert term not in lower_text, f"Nisley_Cabinet_LLC.pdf leaks forbidden term {term!r}"

    for word in ("pricelist", "master", "customer"):
        assert not re.search(rf"\b{word}\b", lower_text), (
            f"Nisley_Cabinet_LLC.pdf leaks sheet-name word {word!r}"
        )


def test_nisley_cabinet_pdf_has_all_platform_beds_pf_skus_when_built():
    """The 'Platform Beds' tab is a priced product line like any other --
    all 23 of its PF-### SKUs must be present on the retail sheet, finished
    at the standard Nisley multiplier."""
    pdf_path = REPO_ROOT / "sheets" / "Nisley_Cabinet_LLC.pdf"
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    with pdfplumber.open(pdf_path) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)
    expected_skus = {
        "PF-401", "PF-402", "PF-403", "PF-404", "PF-405", "PF-406",
        "PF-411", "PF-412", "PF-413", "PF-414", "PF-415", "PF-416",
        "PF-421", "PF-422", "PF-423", "PF-424", "PF-425", "PF-426",
        "PF-431", "PF-432", "PF-433", "PF-434", "PF-435",
    }
    assert len(expected_skus) == 23
    found_skus = set(re.findall(r"\bPF-\d+", full_text))
    missing = expected_skus - found_skus
    assert not missing, f"Nisley_Cabinet_LLC.pdf is missing Platform Beds SKUs: {sorted(missing)}"
    assert "Platform Bed" in full_text, (
        "Nisley_Cabinet_LLC.pdf is missing the Platform Beds heading"
    )


def test_nisley_cabinet_pdf_has_no_unsupported_eighths_glyph_when_built():
    """Regression guard for the tofu-box rendering defect: no page may
    contain a raw eighths-fraction glyph (⅛⅜⅝⅞), since the PDF's base font
    cannot render them."""
    pdf_path = REPO_ROOT / "sheets" / "Nisley_Cabinet_LLC.pdf"
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    eighths = set("\u215b\u215c\u215d\u215e")
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            assert not any(ch in text for ch in eighths), (
                f"page {page_num} still contains an unsupported eighths-fraction glyph"
            )
