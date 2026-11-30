"""Guards for Viztech day20261130 extraction edge cases (no upload dependency)."""

from __future__ import annotations

import math
from pathlib import Path

from scripts.dealer_book import RowKind
from scripts.pricing_lib import retail_whole_dollar
from scripts.viztech_day20261130 import (
    DAY20261130_PROFILE_BUILDERS,
    _divide_markup_wholesale,
    _meadow_lane_wood_unfinished_start,
    _strip_unfinished_column_values,
    is_day_pack_builder,
    meadow_lane_wood_is_same_as_meadow_wood,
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


def test_maple_hill_markup_division_look_alike():
    factor = 1.0818
    rows = [
        ["Item", "Desc", "Oak"],
        ["A1", "Chair", 108.18],
    ]
    out = _divide_markup_wholesale(rows, factor)
    assert out[1][2] == 100.0
    assert _r(100.0) == _r(out[1][2])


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

    for name in ("notes", "Tax", "formula", "formula 2", "Cr Apl"):
        assert MLF_SKIP_SHEET_RE.search(name.strip())
    assert not MLF_SKIP_SHEET_RE.search("bradford")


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