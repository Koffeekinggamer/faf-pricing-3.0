"""Day-pack (2026-11-30) Viztech parse rules for four named builders."""

from __future__ import annotations

import re
from datetime import date as _date_cls
from pathlib import Path
import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts import price_list_date as _price_list_date
from scripts.viztech_book import (
    MULTIPLIER_DEFAULT,
    SKIP_SHEET_RE,
    SpotSample,
    UNFINISHED_SHEET_RE,
    ViztechBuildResult,
    _cell_str,
    _is_wholesale_price,
    _prefer_wholesale_sheet_names,
    _process_sheet,
    _unfinished_only_sheet,
    file_mmyy,
    load_workbook_sheets,
    process_viztech_workbook,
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

MLF_SKIP_SHEET_RE = re.compile(
    r"^(?:notes|tax|formula(?:\s*2)?|cr\s*apl)$",
    re.I,
)
MAPLE_HILL_PAGE_SHEET_RE = re.compile(r"^page\s*\d", re.I)
MAPLE_HILL_EXTRA_SKIP_RE = re.compile(
    r"custom\s+price\s+info|cover|markup",
    re.I,
)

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


def _read_maple_hill_markup_factor(path: Path) -> float:
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if "Markup" in wb.sheetnames:
            val = wb["Markup"]["A1"].value
            if isinstance(val, (int, float)) and not isinstance(val, bool) and 1 < val < 2:
                wb.close()
                return float(val)
        wb.close()
    except Exception:
        pass
    return 1.0818


def _divide_markup_wholesale(rows: list[list], factor: float) -> list[list]:
    """Page-sheet cached values include Markup!A1; retail uses base wholesale × 2.7."""
    if abs(factor - 1.0) < 1e-9:
        return rows
    out: list[list] = []
    for row in rows:
        new: list = []
        for c in row:
            if _is_wholesale_price(c) and isinstance(c, (int, float)) and not isinstance(c, bool):
                new.append(float(c) / factor)
            else:
                new.append(c)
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
        if name.strip().casefold() != "wholesale":
            if name.strip().casefold() in {"markup", "cover", "inside cover", "retail", "sheet1", "collections", "options 2"}:
                return True
            if SKIP_SHEET_RE.search(name):
                return True
            return True
    return False


def _process_workbook_day(
    path: Path,
    *,
    builder_name: str,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    sheets = load_workbook_sheets(path)
    prefer_skip = _prefer_wholesale_sheet_names(sheets)
    markup_factor = _read_maple_hill_markup_factor(path) if key == "maple hill woodworking" else 1.0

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
        work_rows = rows
        if key == "meadow lane wood" and name.strip().casefold() == "wholesale":
            work_rows = _strip_unfinished_column_values(rows)
        if key == "maple hill woodworking":
            work_rows = _divide_markup_wholesale(work_rows, markup_factor)
        before = len(out)
        out.extend(_process_sheet(name, work_rows, multiplier=multiplier, spots=spots))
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
        if key == "maple lane woodshop":
            res = process_viztech_workbook(
                path, multiplier=multiplier, builder_name=builder_name
            )
        else:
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


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Prefer printed effective dates inside workbooks, else filename MMYY."""
    return _price_list_date.infer_for_viztech_files(files)