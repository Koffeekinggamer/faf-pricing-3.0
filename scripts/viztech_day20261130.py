"""Day-pack (2026-11-30) Viztech parse rules for four named builders."""

from __future__ import annotations

import re
from datetime import date as _date_cls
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
MAPLE_LANE_DINER_PRICE_COLS: tuple[int, ...] = (7, 8, 9)
MAPLE_HILL_COVER_MONTH_YEAR_RE = re.compile(
    r"(January|February|March|April|May|June|July|August|September|"
    r"October|November|December)\s+(20\d{2})",
    re.I,
)
# Data rows: true oak base in column E; wood premiums are fixed per header layout.
MAPLE_HILL_WOOD_PREMIUMS: tuple[float, ...] = (0.0, 0.05, 0.12, 0.30)
MAPLE_HILL_WOOD_PRICE_COLS: tuple[int, ...] = (5, 7, 9, 11)
MAPLE_HILL_BASE_COL = 4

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


def _maple_hill_row_has_item_code(row: list) -> bool:
    if len(row) < 3:
        return False
    item = row[2]
    if not isinstance(item, str) or not item.strip():
        return False
    s = item.strip()
    if ITEM_CODE_RE.match(s):
        return True
    return bool(re.match(r"^HS[\s-]", s, re.I))


def _prepare_maple_hill_rows(rows: list[list]) -> list[list]:
    """Page sheets: true oak base × (1 + wood premium); do not treat Markup A1 display cols as wholesale."""
    out: list[list] = []
    for row in rows:
        new = list(row)
        if _maple_hill_row_has_item_code(new):
            base = new[MAPLE_HILL_BASE_COL] if len(new) > MAPLE_HILL_BASE_COL else None
            if _is_wholesale_price(base) and isinstance(base, (int, float)) and not isinstance(base, bool):
                b = float(base)
                for price_col, prem in zip(
                    MAPLE_HILL_WOOD_PRICE_COLS, MAPLE_HILL_WOOD_PREMIUMS, strict=True
                ):
                    while len(new) <= price_col:
                        new.append(None)
                    new[price_col] = b * (1.0 + prem)
                new[MAPLE_HILL_BASE_COL] = None
        out.append(new)
    return out


def _merge_maple_lane_code_price_rows(rows: list[list]) -> list[list]:
    """Diner grids: merge SKU row with the following size row so all three wood prices emit."""
    out: list[list] = []
    i = 0
    while i < len(rows):
        row = list(rows[i])
        if i + 1 < len(rows):
            nxt = list(rows[i + 1])
            code = row[0] if row else None
            if isinstance(code, str) and MAPLE_LANE_CODE_ROW_RE.match(code.strip()):
                nxt_prices = [j for j, c in enumerate(nxt) if _is_wholesale_price(c)]
                diner_cols = [j for j in nxt_prices if 7 <= j <= 10]
                if len(diner_cols) >= 2:
                    nxt_prices = diner_cols
                cur_prices = [j for j, c in enumerate(row) if _is_wholesale_price(c)]
                if len(nxt_prices) >= 2 and not cur_prices:
                    desc = row[1] if len(row) > 1 and row[1] else ""
                    size = nxt[1] if len(nxt) > 1 and isinstance(nxt[1], str) else ""
                    if size.strip():
                        row[1] = f"{desc} — {size}".strip(" —") if desc else size
                    for j in nxt_prices:
                        while len(row) <= j:
                            row.append(None)
                        row[j] = nxt[j]
                    out.append(row)
                    i += 2
                    continue
        out.append(row)
        i += 1
    return out


def _prepare_meadow_lane_furniture_rows(rows: list[list]) -> list[list]:
    """Collection grids: D/W/H and rounded F–I bands are not wholesale; use true J–M values only."""
    out: list[list] = []
    for row in rows:
        new = list(row)
        true_cols = [j for j in range(9, min(13, len(new))) if _is_wholesale_price(new[j])]
        if len(true_cols) >= 3:
            for j in range(4, min(9, len(new))):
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
    price_cols: tuple[int, ...],
) -> list[ProcessedRow]:
    sources: dict[str, list] = {}
    for row in work:
        if not row_pred(row):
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
        cells = _transform_row_prices(
            src, multiplier, price_cols, spots=spots, item_hint=""
        )
        if cells:
            out.append(ProcessedRow(RowKind.WIDE, cells))
        else:
            out.append(pr)
    return out


def _maple_hill_source_key(row: list) -> str:
    if len(row) > 2 and isinstance(row[2], str):
        return _normalize_item_key(row[2])
    return ""


def _maple_lane_source_key(row: list) -> str:
    if row and isinstance(row[0], str):
        return _normalize_item_key(row[0])
    return ""


def _prepare_rows_for_builder(rows: list[list], *, builder_key: str, sheet_name: str) -> list[list]:
    if builder_key == "maple hill woodworking":
        return _prepare_maple_hill_rows(rows)
    if builder_key == "maple lane woodshop" and sheet_name.strip().casefold() == "wholesale":
        return _merge_maple_lane_code_price_rows(rows)
    if builder_key == "meadow lane furniture":
        return _prepare_meadow_lane_furniture_rows(rows)
    if builder_key == "meadow lane wood" and sheet_name.strip().casefold() == "wholesale":
        return _strip_unfinished_column_values(rows)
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
                price_cols=MAPLE_HILL_WOOD_PRICE_COLS,
            )
        elif key == "maple lane woodshop" and name.strip().casefold() == "wholesale":
            chunk = _fix_forced_price_rows(
                chunk,
                work_rows,
                multiplier,
                spots,
                source_key=_maple_lane_source_key,
                row_pred=lambda r: bool(
                    r and isinstance(r[0], str) and MAPLE_LANE_CODE_ROW_RE.match(r[0].strip())
                ),
                price_cols=MAPLE_LANE_DINER_PRICE_COLS,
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