"""J&R Woodworking — wholesale from '2025 Price List markup' (markup=1), finished columns only."""

from __future__ import annotations

import re
from pathlib import Path

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.viztech_book import MULTIPLIER_DEFAULT, ViztechBuildResult, load_workbook_sheets
from scripts.viztech_wholesale_grid import (
    build_viztech_result,
    process_finished_wholesale_sheet,
    viztech_forbidden,
)

BUILDER = "J&R Woodworking"
DOC_TITLE = "J&R Woodworking Retail Price List · 2026"
PRICE_SHEET = "2025 Price List markup"
# Finished Spectrum columns (0-based indices 10–13); unfinished 7–9 skipped.
FINISHED_COLS = (10, 11, 12, 13)

DROP = (
    re.compile(r"miller\s*&\s*family|jerry\s*&\s*rosetta", re.I),
    re.compile(r"lavon,\s*jason|janey", re.I),
    re.compile(r"net\s*30", re.I),
    re.compile(r"2%\s*per\s*month", re.I),
    re.compile(r"lead time is 6-8", re.I),
    re.compile(r"finish shop", re.I),
    re.compile(r"viztech\s*password", re.I),
    re.compile(r"invoiced from|payment terms", re.I),
    re.compile(r"@[a-z0-9.-]+\.[a-z]{2,}", re.I),
    re.compile(r"custom orders take", re.I),
    re.compile(r"after\s+\d+\s+days orders will not be processed", re.I),
    re.compile(r"store owner must display", re.I),
    re.compile(r"P\.O\.", re.I),
    re.compile(r"estimated finishing costs|spectrum finishing", re.I),
    re.compile(r"how to quote", re.I),
    re.compile(r"see information on pages", re.I),
    re.compile(r"\[fin\.?\s*cost\s*\$", re.I),
    re.compile(r"^(?:enter|markup|below)(?:\s+(?:enter|markup|below))+$", re.I),
)

# Helper boxes and dealer/meta lines live in their own cells. Blank the cell
# so a sibling feature on the same row can still print.
_HELPER_CELL = re.compile(r"^(?:enter|markup|below)$", re.I)
_META_CELL = re.compile(
    r"custom orders take|"
    r"after\s+\d+\s+days orders will not be processed|"
    r"store owner must display|"
    r"P\.O\.|"
    r"estimated finishing costs|"
    r"spectrum finishing|"
    r"how to quote|"
    r"see information on pages",
    re.I,
)
# The bracket shares a cell with the option text. Keep the option.
_FIN_COST_NOTE = re.compile(r"\s*\[fin\.?\s*cost\s*\$\s*[\d,]+\]", re.I)


def _scrub_jr_row(row: list) -> list:
    out: list = []
    for c in row:
        if isinstance(c, str):
            text = _FIN_COST_NOTE.sub("", c).strip()
            flat = re.sub(r"\s+", " ", text).strip()
            if not flat or _HELPER_CELL.fullmatch(flat) or _META_CELL.search(text):
                out.append(None)
                continue
            out.append(text)
            continue
        out.append(c)
    return out


def is_jr_woodworking_workbook(path: Path) -> bool:
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return False
    try:
        sheets = load_workbook_sheets(path)
        return PRICE_SHEET in sheets
    except Exception:
        return False


def process_jr_woodworking_workbook(
    path: Path,
    *,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> ViztechBuildResult:
    sheets = load_workbook_sheets(path)
    rows_raw = sheets.get(PRICE_SHEET)
    if not rows_raw:
        return ViztechBuildResult([], [], list(sheets), [f"Missing {PRICE_SHEET}"])
    rows_raw = [_scrub_jr_row(row) for row in rows_raw]
    spots: list = []
    body = process_finished_wholesale_sheet(
        rows_raw,
        finished_cols=FINISHED_COLS,
        multiplier=multiplier,
        drop_patterns=DROP,
        spots=spots,
    )
    all_rows = [ProcessedRow(RowKind.TITLE, [DOC_TITLE])] + body
    skip = [n for n in sheets if re.search(r"backup|\(bk\)", n, re.I)]
    skip.append("2025 Price List")
    return build_viztech_result(all_rows, spots, skipped=skip)