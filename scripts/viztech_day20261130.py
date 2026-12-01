"""Day-pack (2026-11-30) Viztech parse rules for four named builders."""

from __future__ import annotations

import re
from datetime import date as _date_cls
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Callable
import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts import price_list_date as _price_list_date
from scripts.viztech_book import (
    MULTIPLIER_DEFAULT,
    ITEM_CODE_RE,
    SKIP_SHEET_RE,
    SpotSample,
    UNFINISHED_SHEET_RE,
    ViztechBuildResult,
    _cell_str,
    _is_wholesale_price,
    _prefer_wholesale_sheet_names,
    _process_sheet,
    _transform_row_prices,
    _unfinished_only_sheet,
    file_mmyy,
    load_workbook_sheets,
    section_dedupe_key,
    section_title_from_path,
)
DAY20261130_PROFILE_BUILDERS = frozenset(
    {
        "Maple Hill Woodworking",
        "Maple Lane Woodshop",
        "Meadow Lane Furniture",
        "Meadow Lane Wood",
    }
)

COMPACT_FIRST_PAGE_BUILDERS = frozenset(
    {
        "maple hill woodworking",
        "maple lane woodshop",
        "meadow lane furniture",
    }
)

MLF_SKIP_SHEET_RE = re.compile(
    r"^(?:notes|tax|formula(?:\s*2)?|cr\s*apl|front\s*cover|page\s+)",
    re.I,
)
MAPLE_HILL_PAGE_SHEET_RE = re.compile(r"^page\s*\d", re.I)
MAPLE_HILL_EXTRA_SKIP_RE = re.compile(
    r"custom\s+price\s+info|cover|markup",
    re.I,
)
MAPLE_LANE_CODE_ROW_RE = re.compile(r"^[A-Z]{2,}[\dX]", re.I)
MAPLE_LANE_SKU_RE = re.compile(
    r"^(?:\dSPS\dR?|[A-Z]{2,}\d[\w-]*|[A-Z]{3,}PL|BENPTB|MPPCDS|LMCOCT)$",
    re.I,
)
MAPLE_LANE_PRICE_START_COL = 7
MAPLE_LANE_DINER_WOOD_COLS: tuple[int, ...] = (7, 8, 9)
MAPLE_LANE_WOOD_PRICE_COL_CAP = 11
_MLW_BAND_HEADER_RE = re.compile(
    r"^(?:F\s*I\s*N\s*I\s*S\s*H\s*E\s*D|U\s*N\s*F\s*I\s*N\s*I\s*S\s*H\s*E\s*D)$",
    re.I,
)
MAPLE_HILL_COVER_MONTH_YEAR_RE = re.compile(
    r"(January|February|March|April|May|June|July|August|September|"
    r"October|November|December)\s+(20\d{2})",
    re.I,
)
# C-layout (item in col C): true oak base in E; wood prices in F/H/J/L.
MAPLE_HILL_WOOD_PREMIUMS: tuple[float, ...] = (0.0, 0.05, 0.12, 0.30)
MAPLE_HILL_C_BASE_COL = 4
MAPLE_HILL_C_WOOD_PRICE_COLS: tuple[int, ...] = (5, 7, 9, 11)
# A-layout (item in col A/B): true oak base in C; wood prices in D/F/H/J.
MAPLE_HILL_A_BASE_COL = 2
MAPLE_HILL_A_WOOD_PRICE_COLS: tuple[int, ...] = (3, 5, 7, 9)

# Legacy site entry uses a different workbook layout (meadow_wood_book), not Viztech MLWP.
MEADOW_WOOD_EXISTING_NAME = "Meadow Wood"


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261130_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return normalize_builder_name(builder_name).casefold() in COMPACT_FIRST_PAGE_BUILDERS


def meadow_lane_wood_is_same_as_meadow_wood(path: Path) -> bool:
    """Meadow Wood on site is a non-Viztech customer workbook; MLWP is a separate Viztech list."""
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return False
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = set(wb.sheetnames)
        wb.close()
    except Exception:
        return False
    if "Instructions" in names and "Inside Cover" in names:
        return True
    return False


def _normalize_spaced_label(text: str) -> str:
    return re.sub(r"\s+", "", (text or "").strip()).casefold()


def _meadow_lane_wood_unfinished_start(header_rows: list[list]) -> int | None:
    for h in header_rows[:8]:
        for j, c in enumerate(h):
            if isinstance(c, str) and _normalize_spaced_label(c) == "unfinished":
                return j
    return None


def _strip_unfinished_column_values(rows: list[list]) -> list[list]:
    unf = _meadow_lane_wood_unfinished_start(rows)
    if unf is None:
        return rows
    out: list[list] = []
    for row in rows:
        new = list(row)
        for j in range(unf, len(new)):
            c = new[j]
            if _is_wholesale_price(c):
                new[j] = None
        out.append(new)
    return out


def _strip_meadow_lane_wood_band_header_cells(rows: list[list]) -> list[list]:
    """Drop FINISHED / UNFINISHED band labels from the customer PDF (prices stay finished-only)."""
    out: list[list] = []
    for row in rows:
        new = list(row)
        for j, c in enumerate(new):
            if isinstance(c, str) and _MLW_BAND_HEADER_RE.match(c.strip()):
                new[j] = None
        out.append(new)
    return out


def _maple_lane_is_sku(code: str) -> bool:
    s = (code or "").strip().split()[0]
    if not s or s.upper() == "CODE":
        return False
    return bool(MAPLE_LANE_SKU_RE.match(s) or MAPLE_LANE_CODE_ROW_RE.match(s))


def _maple_lane_row_is_sku(row: list) -> bool:
    if not row or not isinstance(row[0], str):
        return False
    return _maple_lane_is_sku(row[0])


def _maple_lane_finished_price_columns(code_row: list) -> list[int]:
    return [
        j
        for j, c in enumerate(code_row)
        if isinstance(c, str) and c.strip().casefold() == "finished"
    ]


def _maple_lane_is_diner_code(code: str) -> bool:
    return bool(re.match(r"^(?:PA|SP)(?:S|M|L|XL)\d", code.strip(), re.I))


def _maple_lane_six_band_finished_columns(price_row: list) -> list[int] | None:
    for start in (5, 6):
        vals = [
            start + k
            for k in range(6)
            if start + k < len(price_row) and _is_wholesale_price(price_row[start + k])
        ]
        if len(vals) >= 4:
            return [start + 1, start + 3, start + 5]
    return None


def _maple_lane_wholesale_prices(
    code_row: list,
    price_row: list,
    active_fin_cols: list[int] | None,
) -> list[float]:
    fin_cols = _maple_lane_finished_price_columns(code_row)
    if not fin_cols and active_fin_cols:
        fin_cols = list(active_fin_cols)
    if fin_cols:
        priced = [
            float(price_row[j])
            for j in fin_cols
            if j < len(price_row) and _is_wholesale_price(price_row[j])
        ]
        if priced:
            return priced
    six_band = _maple_lane_six_band_finished_columns(price_row)
    if six_band:
        return [
            float(price_row[j])
            for j in six_band
            if j < len(price_row) and _is_wholesale_price(price_row[j])
        ]
    code = ""
    if code_row and isinstance(code_row[0], str):
        code = code_row[0].strip().split()[0].upper()
    if _maple_lane_is_diner_code(code):
        return [
            float(price_row[j])
            for j in MAPLE_LANE_DINER_WOOD_COLS
            if j < len(price_row) and _is_wholesale_price(price_row[j])
        ]
    return [
        float(price_row[j])
        for j in range(MAPLE_LANE_PRICE_START_COL, min(len(price_row), MAPLE_LANE_WOOD_PRICE_COL_CAP))
        if _is_wholesale_price(price_row[j])
    ]


def _prepare_maple_lane_wholesale_rows(rows: list[list]) -> list[list]:
    """Merge SKU + size rows; emit finished-only wholesales in column H onward."""
    out: list[list] = []
    active_fin_cols: list[int] | None = None
    i = 0
    while i < len(rows):
        row = list(rows[i])
        fin_on_header = _maple_lane_finished_price_columns(row)
        if fin_on_header:
            active_fin_cols = fin_on_header
        if _maple_lane_row_is_sku(row):
            sku = row[0].strip().split()[0].upper()
            desc = row[1] if len(row) > 1 and isinstance(row[1], str) else ""
            price_row = row
            consumed_next = False
            if any(_is_wholesale_price(c) for c in row[4:]):
                price_row = row
            elif i + 1 < len(rows):
                nxt = list(rows[i + 1])
                if not _maple_lane_row_is_sku(nxt):
                    if isinstance(nxt[1], str) and nxt[1].strip():
                        desc = f"{desc} — {nxt[1]}".strip(" —") if desc else nxt[1]
                    if any(_is_wholesale_price(c) for c in nxt):
                        price_row = nxt
                        consumed_next = True
            prices = _maple_lane_wholesale_prices(row, price_row, active_fin_cols)
            if prices:
                merged: list = [sku, desc]
                for k, wholesale in enumerate(prices):
                    col = MAPLE_LANE_PRICE_START_COL + k
                    while len(merged) <= col:
                        merged.append(None)
                    merged[col] = wholesale
                out.append(merged)
                i += 2 if consumed_next else 1
                continue
        out.append(row)
        i += 1
    return out


def _maple_lane_price_cols_for_row(row: list) -> tuple[int, ...] | None:
    cols = tuple(
        j
        for j in range(MAPLE_LANE_PRICE_START_COL, len(row))
        if _is_wholesale_price(row[j])
    )
    return cols if cols else None


def _maple_hill_cell_is_item_code(cell: object) -> bool:
    if not isinstance(cell, str) or not cell.strip():
        return False
    s = cell.strip()
    if ITEM_CODE_RE.match(s):
        return True
    return bool(re.match(r"^HS[\s-]", s, re.I))


def _maple_hill_item_code_col(row: list) -> int | None:
    """Item codes may sit in column A, B, or C depending on the page layout."""
    for j in (0, 1, 2):
        if j < len(row) and _maple_hill_cell_is_item_code(row[j]):
            return j
    return None


def _maple_hill_row_has_item_code(row: list) -> bool:
    return _maple_hill_item_code_col(row) is not None


def _maple_hill_layout_cols(row: list) -> tuple[int, tuple[int, ...]] | None:
    code_col = _maple_hill_item_code_col(row)
    if code_col is None:
        return None
    if code_col <= 1:
        return MAPLE_HILL_A_BASE_COL, MAPLE_HILL_A_WOOD_PRICE_COLS
    return MAPLE_HILL_C_BASE_COL, MAPLE_HILL_C_WOOD_PRICE_COLS


def quantize_maple_hill_wholesale(base: float, premium: float) -> float:
    """Whole-dollar oak base × (1+premium), quantized to cents before ceil(×2.7)."""
    b = Decimal(str(base))
    p = Decimal(str(premium))
    return float((b * (Decimal("1") + p)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _prepare_maple_hill_rows(rows: list[list]) -> list[list]:
    """Page sheets: true oak base × (1 + wood premium); do not treat Markup A1 display cols as wholesale."""
    out: list[list] = []
    for row in rows:
        new = list(row)
        layout = _maple_hill_layout_cols(new)
        if layout is None:
            out.append(new)
            continue
        base_col, price_cols = layout
        base = new[base_col] if len(new) > base_col else None
        if _is_wholesale_price(base) and isinstance(base, (int, float)) and not isinstance(base, bool):
            b = float(base)
            for price_col, prem in zip(price_cols, MAPLE_HILL_WOOD_PREMIUMS, strict=True):
                while len(new) <= price_col:
                    new.append(None)
                new[price_col] = quantize_maple_hill_wholesale(b, prem)
            new[base_col] = None
        out.append(new)
    return out


def _prepare_meadow_lane_furniture_rows(rows: list[list]) -> list[list]:
    """Collection grids: D/W/H and rounded F–I bands are not wholesale; use true J–M values only."""
    out: list[list] = []
    for row in rows:
        new = list(row)
        true_cols = [j for j in range(9, min(13, len(new))) if _is_wholesale_price(new[j])]
        if len(true_cols) >= 3:
            for j in range(2, min(9, len(new))):
                if _is_wholesale_price(new[j]):
                    new[j] = None
        out.append(new)
    return out


def _should_skip_sheet_day(name: str, *, builder_key: str) -> bool:
    if SKIP_SHEET_RE.search(name):
        return True
    if UNFINISHED_SHEET_RE.search(name):
        return True
    if re.search(r"\bretail\b", name, re.I) and not re.search(r"\bwholesale\b", name, re.I):
        return True
    if builder_key == "meadow lane furniture" and MLF_SKIP_SHEET_RE.search(name.strip()):
        return True
    if builder_key == "maple hill woodworking":
        if MAPLE_HILL_EXTRA_SKIP_RE.search(name):
            return True
        if not MAPLE_HILL_PAGE_SHEET_RE.search(name) and name.strip().casefold() not in {
            "options for home office",
        }:
            return True
    if builder_key == "meadow lane wood":
        lc = name.strip().casefold()
        if lc in {"wholesale", "options 2"}:
            return False
        return True
    return False


def _normalize_item_key(text: str) -> str:
    return re.sub(r"\s+", "", (text or "").strip()).upper()


def _fix_forced_price_rows(
    processed: list[ProcessedRow],
    work: list[list],
    multiplier: float,
    spots: list[SpotSample],
    *,
    source_key: Callable[[list], str],
    row_pred: Callable[[list], bool],
    price_cols_for_row: Callable[[list], tuple[int, ...] | None],
) -> list[ProcessedRow]:
    sources: dict[str, list] = {}
    for row in work:
        if not row_pred(row):
            continue
        cols = price_cols_for_row(row)
        if not cols or not any(
            j < len(row) and _is_wholesale_price(row[j]) for j in cols
        ):
            continue
        key = source_key(row)
        if key:
            sources[key] = row
    out: list[ProcessedRow] = []
    for pr in processed:
        if pr.kind != RowKind.WIDE or not pr.cells:
            out.append(pr)
            continue
        src = sources.get(_normalize_item_key(pr.cells[0]))
        if src is None:
            out.append(pr)
            continue
        cols = price_cols_for_row(src)
        if not cols:
            out.append(pr)
            continue
        cells = _transform_row_prices(
            src, multiplier, cols, spots=spots, item_hint=""
        )
        if cells:
            out.append(ProcessedRow(RowKind.WIDE, cells))
        else:
            out.append(pr)
    return out


def _maple_hill_source_key(row: list) -> str:
    j = _maple_hill_item_code_col(row)
    if j is None:
        return ""
    return _normalize_item_key(_cell_str(row[j]))


def _maple_hill_price_cols_for_row(row: list) -> tuple[int, ...] | None:
    layout = _maple_hill_layout_cols(row)
    if layout is None:
        return None
    return layout[1]


def _maple_lane_source_key(row: list) -> str:
    if row and isinstance(row[0], str):
        return _normalize_item_key(row[0])
    return ""


def _prepare_rows_for_builder(rows: list[list], *, builder_key: str, sheet_name: str) -> list[list]:
    if builder_key == "maple hill woodworking":
        return _prepare_maple_hill_rows(rows)
    if builder_key == "maple lane woodshop" and sheet_name.strip().casefold() == "wholesale":
        return _prepare_maple_lane_wholesale_rows(rows)
    if builder_key == "meadow lane furniture":
        return _prepare_meadow_lane_furniture_rows(rows)
    if builder_key == "meadow lane wood":
        work = rows
        if sheet_name.strip().casefold() in {"wholesale", "options 2"}:
            work = _strip_unfinished_column_values(rows)
            work = _strip_meadow_lane_wood_band_header_cells(work)
        return work
    return rows


def _process_workbook_day(
    path: Path,
    *,
    builder_name: str,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    sheets = load_workbook_sheets(path)
    prefer_skip = _prefer_wholesale_sheet_names(sheets)

    spots: list[SpotSample] = []
    skipped: list[str] = []
    out: list[ProcessedRow] = []
    has_grid = False

    for name, rows in sheets.items():
        if name in prefer_skip:
            skipped.append(name)
            continue
        if _should_skip_sheet_day(name, builder_key=key):
            skipped.append(name)
            continue
        if not rows or not any(any(c not in (None, "") for c in r) for r in rows):
            skipped.append(name)
            continue
        if _unfinished_only_sheet(rows):
            skipped.append(name)
            continue
        work_rows = _prepare_rows_for_builder(rows, builder_key=key, sheet_name=name)
        before = len(out)
        chunk = _process_sheet(name, work_rows, multiplier=multiplier, spots=spots)
        if key == "maple hill woodworking":
            chunk = _fix_forced_price_rows(
                chunk,
                work_rows,
                multiplier,
                spots,
                source_key=_maple_hill_source_key,
                row_pred=_maple_hill_row_has_item_code,
                price_cols_for_row=_maple_hill_price_cols_for_row,
            )
        elif key == "maple lane woodshop" and name.strip().casefold() == "wholesale":
            chunk = _fix_forced_price_rows(
                chunk,
                work_rows,
                multiplier,
                spots,
                source_key=_maple_lane_source_key,
                row_pred=_maple_lane_row_is_sku,
                price_cols_for_row=_maple_lane_price_cols_for_row,
            )
        out.extend(chunk)
        if len(out) > before:
            has_grid = True

    if not has_grid:
        return ViztechBuildResult([], spots, skipped, [f"No price grid in {path.name}"])
    return ViztechBuildResult(collapse_blank_rows(out), spots, skipped, [])


def merge_builder_files(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()

    by_section: dict[str, Path] = {}
    for p in sorted(paths, key=file_mmyy):
        sec_key = section_dedupe_key(p)
        prev = by_section.get(sec_key)
        if prev is None or file_mmyy(p) >= file_mmyy(prev):
            by_section[sec_key] = p

    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    spots: list[SpotSample] = []
    skipped: list[str] = []
    warnings: list[str] = []

    if key == "meadow lane wood":
        for p in paths:
            if not meadow_lane_wood_is_same_as_meadow_wood(p):
                warnings.append(
                    f"{builder_name} is not the same workbook layout as existing "
                    f"{MEADOW_WOOD_EXISTING_NAME}; adding as new builder"
                )
                break

    order = sorted(by_section.items(), key=lambda kv: section_title_from_path(kv[1]))
    for _sec_key, path in order:
        sec = section_title_from_path(path)
        all_rows.append(ProcessedRow(RowKind.SECTION, [sec]))
        res = _process_workbook_day(
            path, builder_name=builder_name, multiplier=multiplier
        )
        if res.warnings:
            warnings.extend(res.warnings)
        if not res.rows:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(res.rows)
        skipped.extend(res.skipped_sheets)
        spots.extend(res.spots)

    data_rows = [r for r in all_rows if r.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if len(all_rows) <= 1 or not data_rows:
        return ViztechBuildResult([], spots, skipped, warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), spots[:6], skipped, warnings)


def _maple_hill_cover_date(path: Path) -> _date_cls | None:
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None
    try:
        if "Cover" not in wb.sheetnames:
            return None
        ws = wb["Cover"]
        for row in ws.iter_rows(max_row=40, max_col=8, values_only=True):
            for c in row:
                if not isinstance(c, str) or "pricelist" not in c.casefold():
                    continue
                m = MAPLE_HILL_COVER_MONTH_YEAR_RE.search(c)
                if m:
                    return _price_list_date._month_day_year(m.group(1), 1, int(m.group(2)))
        return None
    finally:
        wb.close()


def maple_hill_retail_mismatch_count(path: Path, *, multiplier: float = MULTIPLIER_DEFAULT) -> int:
    """Compare every Maple Hill item row's four wood retails to base×(1+premium)×multiplier."""
    from scripts.pricing_lib import retail_whole_dollar

    sheets = load_workbook_sheets(path)
    rows_out: list[ProcessedRow] = []
    for name, rows in sheets.items():
        if MAPLE_HILL_EXTRA_SKIP_RE.search(name):
            continue
        if not MAPLE_HILL_PAGE_SHEET_RE.search(name) and name.strip().casefold() not in {
            "options for home office",
        }:
            continue
        work = _prepare_maple_hill_rows(rows)
        chunk = _process_sheet(name, work, multiplier=multiplier, spots=[])
        chunk = _fix_forced_price_rows(
            chunk,
            work,
            multiplier,
            [],
            source_key=_maple_hill_source_key,
            row_pred=_maple_hill_row_has_item_code,
            price_cols_for_row=_maple_hill_price_cols_for_row,
        )
        rows_out.extend(chunk)
    expected: dict[str, list[int]] = {}
    for _name, rows in sheets.items():
        if MAPLE_HILL_EXTRA_SKIP_RE.search(_name):
            continue
        if not MAPLE_HILL_PAGE_SHEET_RE.search(_name) and _name.strip().casefold() not in {
            "options for home office",
        }:
            continue
        for row in rows:
            layout = _maple_hill_layout_cols(row)
            if layout is None:
                continue
            base_col, _price_cols = layout
            base = row[base_col] if len(row) > base_col else None
            if not _is_wholesale_price(base):
                continue
            key = _maple_hill_source_key(row)
            if not key:
                continue
            b = float(base)
            expected[key] = [
                retail_whole_dollar(quantize_maple_hill_wholesale(b, prem), multiplier)
                for prem in MAPLE_HILL_WOOD_PREMIUMS
            ]
    mism = 0
    for pr in rows_out:
        if pr.kind != RowKind.WIDE or not pr.cells:
            continue
        key = _normalize_item_key(pr.cells[0])
        exp = expected.get(key)
        if not exp:
            continue
        got = [int(c.replace("$", "").replace(",", "")) for c in pr.cells if str(c).startswith("$")]
        if got != exp:
            mism += 1
    return mism


def meadow_lane_furniture_retail_mismatch_count(
    path: Path, *, multiplier: float = MULTIPLIER_DEFAULT
) -> int:
    """MLF: prepared J–M rows must retail-match source; no dimension-as-price."""
    from scripts.pricing_lib import retail_whole_dollar

    sheets = load_workbook_sheets(path)
    mism = 0
    for _name, rows in sheets.items():
        if _should_skip_sheet_day(_name, builder_key="meadow lane furniture"):
            continue
        work = _prepare_meadow_lane_furniture_rows(rows)
        for raw, prep in zip(rows, work):
            cols = tuple(
                j for j in range(9, min(13, len(prep))) if _is_wholesale_price(prep[j])
            )
            if len(cols) < 3:
                continue
            exp = [retail_whole_dollar(float(prep[j]), multiplier) for j in cols]
            dim_ret: list[int] = []
            for j in (2, 3, 4):
                if (
                    j < len(raw)
                    and isinstance(raw[j], (int, float))
                    and not isinstance(raw[j], bool)
                ):
                    dim_ret.append(retail_whole_dollar(float(raw[j]), multiplier))
            cells = _transform_row_prices(
                prep, multiplier, cols, spots=[], item_hint=""
            )
            if not cells:
                mism += 1
                continue
            got = [
                int(c.replace("$", "").replace(",", ""))
                for c in cells
                if str(c).startswith("$")
            ]
            if got != exp:
                mism += 1
            elif any(d in got for d in dim_ret):
                mism += 1
    return mism


def maple_lane_retail_mismatch_count(path: Path, *, multiplier: float = MULTIPLIER_DEFAULT) -> int:
    """Wholesale finished-column retails must match merge output for every sellable SKU."""
    from scripts.pricing_lib import retail_whole_dollar

    sheets = load_workbook_sheets(path)
    work: list[list] = []
    for name, rows in sheets.items():
        if name.strip().casefold() != "wholesale":
            continue
        work = _prepare_maple_lane_wholesale_rows(rows)
        break
    res = merge_builder_files([path], builder_name="Maple Lane Woodshop", multiplier=multiplier)
    expected: dict[str, list[int]] = {}
    active_fin_cols: list[int] | None = None
    i = 0
    raw_rows = sheets.get("Wholesale") or []
    while i < len(raw_rows):
        row = list(raw_rows[i])
        fin_on_header = _maple_lane_finished_price_columns(row)
        if fin_on_header:
            active_fin_cols = fin_on_header
        if _maple_lane_row_is_sku(row):
            sku = row[0].strip().split()[0].upper()
            price_row = row
            consumed_next = False
            if any(_is_wholesale_price(c) for c in row[4:]):
                price_row = row
            elif i + 1 < len(raw_rows):
                nxt = list(raw_rows[i + 1])
                if not _maple_lane_row_is_sku(nxt) and any(_is_wholesale_price(c) for c in nxt):
                    price_row = nxt
                    consumed_next = True
            prices = _maple_lane_wholesale_prices(row, price_row, active_fin_cols)
            if prices:
                expected[sku] = [retail_whole_dollar(w, multiplier) for w in prices]
            i += 2 if consumed_next else 1
            continue
        i += 1
    mism = 0
    missing = 0
    for pr in res.rows:
        if pr.kind != RowKind.WIDE or not pr.cells:
            continue
        key = _normalize_item_key(pr.cells[0])
        exp = expected.get(key)
        if exp is None:
            continue
        got = [int(c.replace("$", "").replace(",", "")) for c in pr.cells if str(c).startswith("$")]
        if got != exp:
            mism += 1
    got_keys = {
        _normalize_item_key(pr.cells[0])
        for pr in res.rows
        if pr.kind == RowKind.WIDE and pr.cells
    }
    for key in expected:
        if key not in got_keys:
            missing += 1
    return mism + missing


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Prefer printed effective dates (e.g. Maple Hill Cover month+year), else filename MMYY."""
    effective: list[_date_cls | None] = []
    for p in files:
        if "maple-hill" in p.name.casefold() or re.search(r"\bMHW\b", p.name, re.I):
            d = _maple_hill_cover_date(p)
            if d:
                effective.append(d)
    if any(effective):
        return _price_list_date.max_price_list_date(effective)
    return _price_list_date.infer_for_viztech_files(files)