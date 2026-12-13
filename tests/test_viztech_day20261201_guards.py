"""Guards for Viztech day20261201 extraction edge cases (no upload dependency).

No real wholesale numbers appear anywhere in this file; all sample prices are
made-up look-alike data.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_day20261201 import (
    DAY20261201_PROFILE_BUILDERS,
    _dedupe_single_price,
    _drop_formula_error_rows,
    _fix_meadowview_rows,
    _fix_miller_gliders_bare_oak_headers,
    _fix_miller_gliders_stranded_header,
    _FORMULA_ERROR_RE,
    _meadowview_missing_code_fixups,
    _MARKUP_LABEL_RE,
    _millwood_occasional_tables_overrides,
    _miller_custom_plastics_effective_date,
    _miller_gliders_finished_band_overrides,
    _miller_gliders_title_date,
    _raw_bare_oak_header_labels,
    _season_from_filename,
    _split_early_wide_run,
    _SHORT_SUFFIX_CODE_RE,
    _TRAILING_ZERO_ARTIFACT_RE,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

# Pinned content hashes for the shared engine files day20261201 must not touch
# beyond a minimal no-op dispatch hook. Any change to these files (including
# new day-pack logic creeping back in) should be deliberate and re-pin this.
#
# viztech_book.py was re-pinned when main merged the Viztech day20261202
# builder (Nisley Cabinet LLC), which added one more additive, no-op-for
# -other-builders dispatch hook ahead of day20261201's own hook (same
# pattern as this file's own hook over day20261130's). Re-pinned again
# for the day20261203 dispatch hook (five builders, still a hook only).
# Re-pinned again for the day20261206 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "fc080a374b8ff80192a5cd4d33f056e53ab1f7e5c06c5e997361c9d3efe94e67"
PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_shared_engine_files_isolation_guard():
    """scripts/viztech_book.py and scripts/price_list_date.py must stay
    byte-identical to main (price_list_date.py) or hook-only (viztech_book.py)
    so regenerating the existing 96 builders is unaffected by this day pack."""
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256, (
        "scripts/price_list_date.py drifted from the pinned main content; "
        "day20261201 date logic belongs in scripts/viztech_day20261201.py"
    )
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256, (
        "scripts/viztech_book.py drifted beyond the pinned no-op dispatch hook; "
        "day20261201 parsing logic belongs in scripts/viztech_day20261201.py"
    )


def test_day_profile_builder_allowlist_is_exact():
    expected = frozenset(
        {
            "Meadowview Backyard Furniture",
            "Miller Custom Plastics",
            "Miller Gliders (Gliders by Miller)",
            "Miller's Furniture",
            "Millwood Quality Furniture",
        }
    )
    assert DAY20261201_PROFILE_BUILDERS == expected
    for name in expected:
        assert is_day_pack_builder(name)
        assert uses_compact_first_page(name)
    assert not is_day_pack_builder("Jericho Woodworking")
    assert not is_day_pack_builder("Blu Furniture")


def test_meadowview_short_suffix_code_regex():
    for code in ("43A", "50A", "51A", "67C", "87A"):
        assert _SHORT_SUFFIX_CODE_RE.match(code), code
    for not_code in ("28-A", "101", "GC24-1001"):
        assert not _SHORT_SUFFIX_CODE_RE.match(not_code), not_code


def test_meadowview_missing_code_fixup_look_alike():
    raw_rows = [
        ["43A", "Flat Arm Beach Swivel Glider (Seat width avail in 21\" & 23\" wide).", None],
        ["43B", "Flat Arm Beach Balcony Glider (Seat width avail in 21\" & 23\" wide).", None],
    ]
    fixups = _meadowview_missing_code_fixups(raw_rows, 2.7)
    assert fixups["Flat Arm Beach Swivel Glider (Seat width avail in 21\" & 23\" wide)."] == "43A"
    assert fixups["Flat Arm Beach Balcony Glider (Seat width avail in 21\" & 23\" wide)."] == "43B"


def test_meadowview_dedupe_single_price_look_alike():
    cells = ["47", "4' Sample Glider", "$470", "$470"]
    assert _dedupe_single_price(cells) == ["47", "4' Sample Glider", "$470"]
    # Single-price rows pass through untouched.
    assert _dedupe_single_price(["48", "Sample Item", "$390"]) == ["48", "Sample Item", "$390"]


def test_meadowview_markup_label_regex_and_split_helper():
    assert _MARKUP_LABEL_RE.match("Mark up")
    assert _MARKUP_LABEL_RE.match("Markup")
    assert not _MARKUP_LABEL_RE.match("Mark up to 20%")

    rows = [ProcessedRow(RowKind.WIDE, [f"S{i}", f"Item {i}", "$100"]) for i in range(15)]
    split = _split_early_wide_run(rows, 10)
    assert len(split) == 16  # one silent separator inserted after the 10th WIDE row
    assert split[10].kind == RowKind.PROSE
    assert split[10].cells == []


def test_miller_gliders_finished_band_overrides_look_alike():
    """Never derive one wood's retail price from another wood's wholesale."""
    raw_rows = [
        ["Sample Band", None, "Oak Finished", "BM-CH Finished", None],
        ["205 Sample Rocker", None, 100.0, 120.0, None],
        ["Other Band", None, "Oak Finished", "Oak Unfinished", None],
        ["56 Sample Item", None, 175.0, 123.0, None],
    ]
    overrides = _miller_gliders_finished_band_overrides(raw_rows, 2.7)
    assert overrides["205 Sample Rocker"] == [
        "205 Sample Rocker",
        f"${retail_whole_dollar(100.0, 2.7):,}",
        f"${retail_whole_dollar(120.0, 2.7):,}",
    ]
    # Unfinished column must never appear, even when it is the second column.
    assert overrides["56 Sample Item"] == [
        "56 Sample Item",
        f"${retail_whole_dollar(175.0, 2.7):,}",
    ]
    joined = " ".join(str(c) for row in overrides.values() for c in row)
    assert "unfinished" not in joined.lower()


def test_miller_gliders_bare_oak_header_label_restored_look_alike():
    """A header shaped like ['Item', None, 'Oak', 'BM-CH', 'QSWO'] loses the
    bare 'Oak' label during shared-engine processing, which then mislabels
    every price column after it. Only a bare wood name is at risk — 'Oak
    Finished'/'Oak Unfinished' phrases are unaffected."""
    raw_rows = [
        ["Sample Grid", None, "Oak", "BM-CH-HK-ELM", "QSWO"],
        ["Sample Item A", None, 100, 110, 130],
        ["Other Grid", None, "Oak Finished", "Oak Unfinished", None],
        ["Sample Item B", None, 90, 70, None],
    ]
    assert _raw_bare_oak_header_labels(raw_rows) == ["Sample Grid"]

    processed = [
        ProcessedRow(RowKind.PROSE, ["Sample Grid", "BM-CH-HK-ELM", "QSWO"]),
        ProcessedRow(RowKind.WIDE, ["Sample Item A", "$270", "$297", "$351"]),
    ]
    fixed = _fix_miller_gliders_bare_oak_headers(processed, raw_rows)
    assert fixed[0].cells == ["Sample Grid", "Oak", "BM-CH-HK-ELM", "QSWO"]
    # A header that already has its wood label (or isn't a bare-'Oak' header
    # at all) must not be touched.
    other = [ProcessedRow(RowKind.PROSE, ["Other Grid", "Oak Finished"])]
    assert _fix_miller_gliders_bare_oak_headers(other, raw_rows) == other


def test_miller_gliders_third_header_promoted_to_wide_look_alike():
    """Only the third 'Item/Oak/...' grid header is promoted to RowKind.WIDE
    (folding it into the data table so the shared engine's own repeatRows
    keeps it with its rows and reprints it on a page break) — the first two
    grids are untouched since they never land at a page boundary."""
    rows = [
        ProcessedRow(RowKind.PROSE, ["Item", "Oak", "BM-CH-HK-ELM", "QSWO"]),
        ProcessedRow(RowKind.WIDE, ["Sample A", "$100", "$110", "$130"]),
        ProcessedRow(RowKind.PROSE, ["Item", "Oak", "BM-CH", "QSWO"]),
        ProcessedRow(RowKind.WIDE, ["Sample B", "$90", "$95", "$102"]),
        ProcessedRow(RowKind.PROSE, ["Item", "Oak", "BM-CH-HK-ELM", "QSWO"]),
        ProcessedRow(RowKind.WIDE, ["Sample C", "$80", "$88", "$91"]),
    ]
    fixed = _fix_miller_gliders_stranded_header(rows)
    assert fixed[0].kind == RowKind.PROSE
    assert fixed[2].kind == RowKind.PROSE
    assert fixed[4].kind == RowKind.WIDE
    assert fixed[4].cells == ["Item", "Oak", "BM-CH-HK-ELM", "QSWO"]
    # Fewer than 3 such headers: leave everything untouched.
    only_two = rows[:4]
    assert _fix_miller_gliders_stranded_header(only_two) == only_two


def test_millwood_occasional_tables_both_wood_prices_look_alike():
    """Never derive one row's price from another row's — every SKU's two
    price columns (raw cols 2 and 4) are read directly from its own row."""
    raw_rows = [
        ["93 Modern Shaker Collection Occasional Tables", None, None, "Oak", None, "Other Wood"],
        ["93-SAMPLE1", "Sample End Table", 100.0, None, 140.0, None],
        ["93-SAMPLE1D", "w/Drawer - Add $40", None, None, None, None],
        ["93-SAMPLE2", "Sample Coffee Table", 100.0, None, 140.0, None],
        [],
        ["93-OUTSIDE", "Should not be touched (outside the section)", 500.0, None, 600.0, None],
    ]
    overrides = _millwood_occasional_tables_overrides(raw_rows, 2.7)
    assert overrides["93-SAMPLE1"] == [
        "93-SAMPLE1",
        "Sample End Table",
        f"${retail_whole_dollar(100.0, 2.7):,}",
        f"${retail_whole_dollar(140.0, 2.7):,}",
    ]
    # Identical wholesale inputs on a different SKU must yield the same
    # independently-computed prices, not a copy of another row's cells.
    assert overrides["93-SAMPLE2"][2:] == overrides["93-SAMPLE1"][2:]
    assert "93-SAMPLE1D" not in overrides  # no price cells, left alone
    assert "93-OUTSIDE" not in overrides  # outside the section boundary


def test_meadowview_trailing_zero_artifact_stripped_from_rendered_text_look_alike():
    """A blank Markup mirror cell (column 5) can join a lone '0' onto the
    end of a note's already-rendered text -- however many other words (not
    just the dollar amount) sit before it, e.g. 'add $528 0' or
    'add $845 each 0'. The fix strips that trailing zero from the rendered
    text (never from the raw sheet) so the shared engine's own row-keep
    heuristics, which some of these notes depend on, are never disturbed."""
    assert _TRAILING_ZERO_ARTIFACT_RE.sub("", "add $583 0") == "add $583"
    assert _TRAILING_ZERO_ARTIFACT_RE.sub("", "add $266 each 0") == "add $266 each"
    assert _TRAILING_ZERO_ARTIFACT_RE.sub("", "add $266 each") == "add $266 each"
    # Only strips a trailing "<text> 0", never a legitimate number mid-string.
    assert _TRAILING_ZERO_ARTIFACT_RE.sub("", "add $266 each 759") == "add $266 each 759"


def test_fix_meadowview_rows_keeps_every_note_and_strips_trailing_zero_look_alike():
    """Regression guard for the drop a too-eager fix once caused: every
    note row the shared engine decides to keep must still come out, with
    no note's text ever removed, and no trailing stray zero either."""
    raw_rows = [
        ["", "Sample Series add $356 each", "", "", "", 0.0],
        ["", "Sample Note Standard", "", "", "", 0.0],
        ["", "Plain Note", "", "", "", ""],
    ]
    rows = [
        ProcessedRow(RowKind.PROSE, ["Sample Series add $356 each 0"]),
        ProcessedRow(RowKind.PROSE, ["Sample Note Standard"]),
        ProcessedRow(RowKind.PROSE, ["Plain Note"]),
    ]
    fixed = _fix_meadowview_rows(rows, raw_rows, 2.7)
    cells = [c for pr in fixed for c in pr.cells]
    assert "Sample Series add $356 each" in cells
    assert "Sample Note Standard" in cells
    assert "Plain Note" in cells


def test_millers_furniture_formula_and_bogus_rows_dropped():
    assert _FORMULA_ERROR_RE.match("#VALUE!")
    assert _FORMULA_ERROR_RE.match("#REF!")
    assert not _FORMULA_ERROR_RE.match("Sample text")

    rows = [
        ProcessedRow(RowKind.WIDE, ["1", "Sample Item", "#VALUE!"]),
        ProcessedRow(RowKind.WIDE, ["2", "Good Item", "$100"]),
    ]
    out = _drop_formula_error_rows(rows)
    assert len(out) == 1
    assert out[0].cells == ["2", "Good Item", "$100"]


def test_miller_custom_plastics_effective_date_from_printed_phrase(tmp_path: Path):
    import openpyxl

    p = tmp_path / "miller-custom-plastics__MCP_test_0326.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master"
    ws["A1"] = "Prices effective: 03-15-26"
    wb.save(p)
    wb.close()
    got = _miller_custom_plastics_effective_date(p)
    assert got is not None and got.isoformat() == "2026-03-15"

    got2 = infer_for_viztech_files([p])
    assert got2 is not None and got2.isoformat() == "2026-03-15"


def test_miller_gliders_title_date_from_sept_phrase(tmp_path: Path):
    import openpyxl

    p = tmp_path / "miller-gliders__MG_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Wholesale"
    ws["A1"] = "Sept 1, 2026 Price List"
    wb.save(p)
    wb.close()
    got = _miller_gliders_title_date(p)
    assert got is not None and got.isoformat() == "2026-09-01"


def test_millwood_season_in_filename():
    got = _season_from_filename(
        Path("millwood-quality-furniture__Millwood_ExcelPricelist_2026-Summer.xlsx")
    )
    assert got is not None and got.isoformat() == "2026-06-01"
    assert _season_from_filename(Path("some-other-file.xlsx")) is None


def test_merge_builder_files_unknown_builder_returns_empty():
    res = merge_builder_files([Path("/nonexistent.xlsx")], builder_name="Nobody", multiplier=2.7)
    assert res.rows == []
    assert res.warnings


@pytest.mark.parametrize(
    "pdf_name",
    [
        "Meadowview_Backyard_Furniture.pdf",
        "Miller_Custom_Plastics.pdf",
        "Miller_Gliders_Gliders_by_Miller.pdf",
        "Miller_s_Furniture.pdf",
        "Millwood_Quality_Furniture.pdf",
    ],
)
def test_day20261201_pdfs_have_dollar_content_on_page_one_when_built(pdf_name):
    pdf_path = REPO_ROOT / "sheets" / pdf_name
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    with pdfplumber.open(pdf_path) as pdf:
        page1_text = pdf.pages[0].extract_text() or ""
    assert "$" in page1_text, f"{pdf_name} page 1 has no dollar amounts"

    forbidden_terms = ["wholesale", "dealer", "call for", "unfinished"]
    with pdfplumber.open(pdf_path) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages).lower()
    for term in forbidden_terms:
        assert term not in full_text, f"{pdf_name} leaks forbidden term {term!r}"

    import re

    for word in ("pricelist", "master", "customer"):
        assert not re.search(rf"\b{word}\b", full_text), (
            f"{pdf_name} leaks sheet-name word {word!r}"
        )


def test_meadowview_pdf_restores_v3_notes_and_dollar_count():
    """Regression guard for a v4 defect: a too-eager fix for the trailing
    '0' artifact silently dropped several option notes that v3 (aed82e2)
    printed correctly. Assert on each note's stable text (not the real
    dollar figure, which is derived from real wholesale data) and on the
    PDF's total '$' token count matching v3's baseline."""
    pdf_path = REPO_ROOT / "sheets" / "Meadowview_Backyard_Furniture.pdf"
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    import re

    with pdfplumber.open(pdf_path) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

    v3_note_patterns = [
        r"Sidemount Cupholders avail \$[\d,]+ each",
        r"In Arm Cupholders avail \$[\d,]+ each",
        r"Swingout Cupholders avail \$[\d,]+ each",
        r"#66 Series 1\.75\" Skirt is Standard",
        r"#66A Series 1\.75\" Skirt is Standard",
        r"\bMiscellaneous\b",
    ]
    for pattern in v3_note_patterns:
        assert re.search(pattern, full_text), f"v3 note missing from PDF: {pattern!r}"

    dollar_count = full_text.count("$")
    assert dollar_count >= 151, (
        f"Meadowview PDF $ count regressed below v3's baseline: {dollar_count}"
    )


def test_meadowview_pdf_has_no_trailing_zero_after_dollar_note():
    """Scan every line of the built Meadowview PDF for a stray lone '0'
    trailing a '$'-amount note (e.g. 'add $528 0' or 'add $845 each 0') —
    not just the exact '$<amount> 0' shape caught by an earlier, narrower
    regex fix."""
    pdf_path = REPO_ROOT / "sheets" / "Meadowview_Backyard_Furniture.pdf"
    if not pdf_path.is_file():
        pytest.skip("PDF not built in workspace")
    pdfplumber = pytest.importorskip("pdfplumber")
    import re

    trailing_zero_re = re.compile(r"\$[\d,.]+\b.*\s0$")
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            for line in (page.extract_text() or "").splitlines():
                line = line.rstrip()
                assert not trailing_zero_re.search(line), (
                    f"page {page_num} line has a stray trailing zero after a "
                    f"$ note: {line!r}"
                )
