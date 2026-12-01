"""Guards for Viztech day20261130 extraction edge cases (no upload dependency)."""

from __future__ import annotations

import math
from pathlib import Path

import pytest

from scripts.dealer_book import RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_day20261130 import (
    DAY20261130_PROFILE_BUILDERS,
    _maple_hill_item_code_col,
    _maple_hill_row_has_item_code,
    _maple_lane_is_sku,
    _meadow_lane_wood_unfinished_start,
    _prepare_maple_hill_rows,
    _prepare_maple_lane_wholesale_rows,
    _prepare_meadow_lane_furniture_rows,
    _strip_meadow_lane_wood_band_header_cells,
    _strip_unfinished_column_values,
    infer_for_viztech_files,
    is_day_pack_builder,
    maple_hill_retail_mismatch_count,
    maple_lane_retail_mismatch_count,
    meadow_lane_furniture_retail_mismatch_count,
    meadow_lane_wood_is_same_as_meadow_wood,
    merge_builder_files,
    quantize_maple_hill_wholesale,
    uses_compact_first_page,
)

MH_PDF_SHA256_0E47736 = (
    "8735ed3c006d104b102f6aad5b03f5b71b35b85b08d270d1551b44b7169f25f3"
)
MLF_PDF_SHA256_0E47736 = (
    "9a310a12e678898bfdadb23fec07a6f4a660b1887160fb391808e6d68871a840"
)


def _r(wholesale: float) -> str:
    return f"${retail_whole_dollar(wholesale, 2.7):,}"


def test_day_profile_builder_allowlist_is_exact():
    expected = frozenset(
        {
            "Maple Hill Woodworking",
            "Maple Lane Woodshop",
            "Meadow Lane Furniture",
            "Meadow Lane Wood",
        }
    )
    assert DAY20261130_PROFILE_BUILDERS == expected
    for name in expected:
        assert is_day_pack_builder(name)
    assert not is_day_pack_builder("Jericho Woodworking")


def test_maple_hill_base_times_premium_not_markup_factor():
    rows = [
        [None, None, "Item Number", "Desc", 0, "Oak", 0.05, "Cherry", 0.12, "Hickory", 0.3, "QWO"],
        [None, None, "HS-1000", "Sample", 100.0, 108.18, None, 117.0, None, 124.0, None, 140.0],
    ]
    out = _prepare_maple_hill_rows(rows)
    assert _maple_hill_row_has_item_code(rows[1])
    assert out[1][4] is None
    assert out[1][5] == 100.0
    assert out[1][7] == 105.0
    assert out[1][9] == quantize_maple_hill_wholesale(100.0, 0.12)
    assert out[1][11] == quantize_maple_hill_wholesale(100.0, 0.30)
    assert _r(100.0) == _r(out[1][5])
    assert _r(105.0) == _r(out[1][7])


def test_maple_hill_col_a_layout_look_alike():
    rows = [
        ["Item #", "Description", 0, None, 0.05, None, 0.12],
        ["KT-9999", "Sample bookcase", 430.0, 465.0, None, 488.0, None, 521.0],
    ]
    assert _maple_hill_item_code_col(rows[1]) == 0
    out = _prepare_maple_hill_rows(rows)
    assert out[1][2] is None
    assert out[1][3] == 430.0
    assert out[1][5] == quantize_maple_hill_wholesale(430.0, 0.05)
    assert retail_whole_dollar(out[1][7], 2.7) == retail_whole_dollar(quantize_maple_hill_wholesale(430.0, 0.12), 2.7)


def test_maple_hill_12pct_float_ceil_hs_9241_look_alike():
    w = quantize_maple_hill_wholesale(1125.0, 0.12)
    assert w == 1260.0
    assert retail_whole_dollar(w, 2.7) == 3402
    assert math.ceil(1125.0 * 1.12 * 2.7) == 3403


def test_mlf_numeric_width_not_wholesale_look_alike():
    rows = [
        ["B-01", "Nightstand", 21.5, 24, 28, 282, 311, 333, 347, 282.45, 310.695, 333.291, 347.4135],
    ]
    out = _prepare_meadow_lane_furniture_rows(rows)
    assert out[0][2] is None
    assert out[0][3] is None
    assert out[0][4] is None
    assert out[0][9] == 282.45


def test_mlf_string_dimensions_preserved_look_alike():
    rows = [
        ["B-00", "Nightstand", "21 ½", "23 ½", 28, 222, 244, 261, 273, 100.0, 110.0, 118.0, 123.0],
    ]
    out = _prepare_meadow_lane_furniture_rows(rows)
    assert out[0][2] == "21 ½"
    assert out[0][3] == "23 ½"
    assert out[0][4] is None
    assert out[0][9] == 100.0


def test_compact_first_page_opt_in_three_builders():
    assert uses_compact_first_page("Maple Hill Woodworking")
    assert uses_compact_first_page("Maple Lane Woodshop")
    assert uses_compact_first_page("Meadow Lane Furniture")
    assert not uses_compact_first_page("Meadow Lane Wood")


def test_maple_hill_cover_date_june_2026(tmp_path: Path):
    import openpyxl

    p = tmp_path / "maple-hill__MHW_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cover"
    ws["A17"] = "June 2026 Pricelist"
    wb.save(p)
    wb.close()
    got = infer_for_viztech_files([p])
    assert got is not None and got.isoformat() == "2026-06-01"


def test_meadow_lane_wood_unfinished_band_detection():
    header = [
        ["Title", None, None, "F I N I S H E D", None, None, None, "U N F I N I S H E D", None],
        [None, "SKU", None, 100.0, 110.0, None, 120.0, 80.0, 90.0],
    ]
    assert _meadow_lane_wood_unfinished_start(header) == 7
    stripped = _strip_unfinished_column_values(header)
    assert stripped[1][3:7] == [100.0, 110.0, None, 120.0]
    assert stripped[1][7:] == [None, None]


def test_priced_cells_equal_ceil_wholesale_times_2_7_look_alike():
    for w in (51.0, 721.0, 108.18 / 1.0818):
        assert math.ceil(w * 2.7 - 1e-12) == retail_whole_dollar(w, 2.7)


def test_meadow_lane_wood_not_meadow_wood_layout(tmp_path: Path):
    """MLWP Viztech wholesale is not the Meadow Wood customer workbook."""
    fake = tmp_path / "meadow-lane-wood__MLWP_2026_Pricelist_0326.xlsx"
    fake.write_bytes(b"not a real xlsx")
    assert meadow_lane_wood_is_same_as_meadow_wood(fake) is False


def test_mlf_skip_sheet_names_match_manifest():
    from scripts.viztech_day20261130 import MLF_SKIP_SHEET_RE

    for name in ("notes", "Tax", "formula", "formula 2", "Cr Apl", "FRONT COVER", "page 5"):
        assert MLF_SKIP_SHEET_RE.search(name.strip())
    assert not MLF_SKIP_SHEET_RE.search("bradford")


def test_maple_lane_finished_pair_sku_pr40_look_alike():
    rows = [
        [
            "PR40",
            '40" Pet Ramp',
            None,
            None,
            None,
            None,
            "Unfinished",
            "Finished",
            "Unfinished",
            "Finished",
            "Unfinished",
            "Finished",
        ],
        [None, '17½"W x 40"L', None, None, None, None, "N/A", 310, "N/A", 321, "N/A", 339],
    ]
    out = _prepare_maple_lane_wholesale_rows(rows)
    assert _maple_lane_is_sku("PASPL")
    assert out[0][0] == "PR40"
    assert out[0][7:10] == [310.0, 321.0, 339.0]
    assert _r(310.0) == _r(out[0][7])


def test_maple_lane_diner_pas1_no_pack_ship_look_alike():
    rows = [
        ["PAS1", "Small Single Bowl Diner 1 pint bowl", None, None, None, None, None, "Regular", "Regular", "Premium"],
        [None, '7½"W x 7½"D x 3½"H', None, None, None, None, None, 52, 52, 60, None, None, 32],
    ]
    out = _prepare_maple_lane_wholesale_rows(rows)
    assert out[0][7:10] == [52.0, 52.0, 60.0]
    assert 32 not in out[0]


def test_maple_lane_lormel_inherit_finished_lmcoct_look_alike():
    rows = [
        [
            "LMC24",
            "LorMel Chairside Table",
            None,
            None,
            None,
            None,
            "Unfinished",
            "Finished",
            "Unfinished",
            "Finished",
            "Unfinished",
            "Finished",
        ],
        [None, '24"W', None, None, None, None, 295, 345, 317, 367, 364, 414],
        ["LMCOCT", '36" Octagon x 18" H', None, None, None, None, 446, 507, 480, 541, 582, 643],
    ]
    out = _prepare_maple_lane_wholesale_rows(rows)
    lmc = next(r for r in out if r and r[0] == "LMCOCT")
    assert lmc[7:10] == [507.0, 541.0, 643.0]


def test_maple_lane_mppcds_finished_woods_look_alike():
    rows = [
        ["MPPCDS", "Multi Purpose Pet Cabinet with Door and Shelf"],
        [None, '21¼"W x 14"D x 52½"H', None, None, None, 506, 569, 543, 606, 627, 690, 41, 76],
    ]
    assert _maple_lane_is_sku("MPPCDS")
    out = _prepare_maple_lane_wholesale_rows(rows)
    mpp = next(r for r in out if r and r[0] == "MPPCDS")
    assert mpp[7:10] == [569.0, 606.0, 690.0]


def test_maple_lane_upload_all_catalog_skus_merge_when_present():
    src = Path("/tmp/p3src/day20261130_v2/maple-lane-woodshop__MLW_2026_Pricelist_0226.xlsx")
    if not src.is_file():
        pytest.skip("upload missing")
    res = merge_builder_files([src], builder_name="Maple Lane Woodshop", multiplier=2.7)
    from scripts.dealer_book import RowKind

    for needle, exp_first in (
        ("PR40", "$837"),
        ("PASPL", "$557"),
        ("BENPTB", "$446"),
        ("MPPCDS", "$1,537"),
        ("PAS1", "$141"),
        ("LMCOCT", "$1,369"),
    ):
        row = next(
            (
                r
                for r in res.rows
                if r.kind == RowKind.WIDE
                and r.cells
                and str(r.cells[0]).startswith(needle)
            ),
            None,
        )
        assert row is not None, needle
        assert any(str(c) == exp_first for c in row.cells), (needle, row.cells)


def test_meadow_lane_wood_band_headers_stripped_look_alike():
    rows = [
        ["HDR", None, None, "F I N I S H E D", None, "U N F I N I S H E D"],
        [None, "SKU", None, 100.0, 110.0, 80.0],
    ]
    out = _strip_meadow_lane_wood_band_header_cells(rows)
    assert out[0][3] is None
    assert out[0][5] is None
    mlw = Path("/tmp/p3src/day20261130_v2/meadow-lane-wood__MLWP_2026_Pricelist_0326.xlsx")
    if not mlw.is_file():
        pytest.skip("upload missing")
    res = merge_builder_files([mlw], builder_name="Meadow Lane Wood", multiplier=2.7)
    joined = " ".join(
        c for pr in res.rows for c in pr.cells if isinstance(c, str)
    )
    assert "F I N I S H E D" not in joined
    assert "U N F I N I S H E D" not in joined


def test_maple_lane_selfcheck_zero_mismatches_when_upload_present():
    src = Path("/tmp/p3src/day20261130_v2/maple-lane-woodshop__MLW_2026_Pricelist_0226.xlsx")
    if not src.is_file():
        pytest.skip("workbook missing")
    assert maple_lane_retail_mismatch_count(src) == 0


def test_day_pack_mh_mlf_pdf_sha256_guard_when_pdfs_present():
    root = Path(__file__).resolve().parents[1] / "sheets"
    mh = root / "Maple_Hill_Woodworking.pdf"
    mlf = root / "Meadow_Lane_Furniture.pdf"
    if not mh.is_file() or not mlf.is_file():
        pytest.skip("PDFs not built in workspace")
    import hashlib

    assert hashlib.sha256(mh.read_bytes()).hexdigest() == MH_PDF_SHA256_0E47736
    assert hashlib.sha256(mlf.read_bytes()).hexdigest() == MLF_PDF_SHA256_0E47736


def test_maple_hill_and_mlf_formula_selfcheck_zero_mismatches_when_upload_present():
    src = Path("/tmp/p3src/day20261130_v2")
    if not src.is_dir():
        pytest.skip("upload dir not present")
    mh = src / "maple-hill__MHW_2026_Pricelist_0526-1.xlsx"
    mlf = src / "meadow-lane-furniture__MLF_2026_Pricelist_1126.xlsx"
    if not mh.is_file() or not mlf.is_file():
        pytest.skip("workbooks missing")
    mh_m = maple_hill_retail_mismatch_count(mh)
    mlf_m = meadow_lane_furniture_retail_mismatch_count(mlf)
    assert mh_m == 0, f"Maple Hill formula mismatches: {mh_m}"
    assert mlf_m == 0, f"MLF formula mismatches: {mlf_m}"


def test_day20261130_full_pricing_matches_upload_when_present():
    """Self-check: every spot wholesale rounds to retail via ceil(w × 2.7); mismatch count 0."""
    from pathlib import Path

    from scripts.viztech_day20261130 import merge_builder_files

    src = Path("/tmp/p3src/day20261130_v2")
    if not src.is_dir():
        return
    manifest = src / "manifest.tsv"
    if not manifest.is_file():
        return
    import csv

    rows = list(csv.DictReader(manifest.open(encoding="utf-8-sig"), delimiter="\t"))
    mism = 0
    for row in rows:
        name = row["builder_name"]
        path = src / row["file"]
        if not path.is_file():
            continue
        res = merge_builder_files([path], builder_name=name, multiplier=float(row["multiplier"]))
        for s in res.spots:
            exp = retail_whole_dollar(s.wholesale, 2.7)
            got = int(s.retail.replace("$", "").replace(",", ""))
            if got != exp:
                mism += 1
    assert mism == 0