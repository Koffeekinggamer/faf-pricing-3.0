"""Day-pack (2026-12-02) Viztech parse rules for Nisley Cabinet LLC.

All day-specific parsing lives here so scripts/viztech_book.py and
scripts/price_list_date.py stay byte-identical to main for every existing
builder.

Nisley's dealer workbook is an 80-tab catalog built from a recurring
"Item # / dimension cells / 1-4 wood-family price cells" grid, sometimes with
two of those grids printed side by side in the same rows (e.g. the "A BEDS"..
"S-W BEDS" tabs, and the two-up vanity/designer-island tabs). The shared
engine's row-label window only ever looks at the two columns immediately
after the item code, and always keeps the first item code it finds per row,
so it drops a row's 2nd/3rd dimension cell and -- for every side-by-side
grid -- silently merges a second item's price columns onto the first item's
row while losing that second item's code and dimensions entirely. The fixes
below are purely additive: they read the same raw cells the shared engine
already read, recompute each item's own price cells (never one item's price
from another item's), and replace/insert WIDE rows in the shared engine's
own output so every other row kind (section headers, option/upcharge notes,
blanks) is untouched.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from pathlib import Path

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts import price_list_date as _price_list_date
from scripts.retail_text import retail_price_cell
from scripts.viztech_book import (
    ITEM_CODE_RE,
    SpotSample,
    ViztechBuildResult,
    _is_wholesale_price,
    _process_sheet,
    load_workbook_sheets,
    section_title_from_path,
)

DAY20261202_PROFILE_BUILDERS = frozenset({"Nisley Cabinet LLC"})


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261202_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


# ---------------------------------------------------------------------------
# Nisley Cabinet LLC (main .xlsx 80-tab catalog + Round Table .xls supplement)
# ---------------------------------------------------------------------------

# Pure navigation/instructions/cover tabs: no priced products, nothing to show
# customers (just "Page NN" index text and markup-entry instructions).
_NISLEY_SKIP_SHEETS = frozenset(
    {
        "read first!",
        "front cover",
        "bedroom index",
        "entertainment consol",
        "occasional price list",
        "island & top pricelist",
        "vanities index",
        "designer series island",
        # "-old": superseded by the current "Sonora" tab (same SO-### item
        # codes, same wood families, replaced pricing) -- stale duplicate.
        "so-old",
    }
)

_ITEM_HDR_RE = re.compile(r"^item\s*#?$|^item\s*(?:no\.?|number)\.?$", re.I)


def _header_specs(row: list) -> list[dict]:
    """Columns in a header row that read 'Item #' / 'Item Number' / etc.

    Each one anchors an independent price-grid block printed in that row
    (there are two, side by side, on tabs like "A BEDS" and "CC V").
    """
    specs: list[dict] = []
    for j, c in enumerate(row):
        if isinstance(c, str) and _ITEM_HDR_RE.match(c.strip()):
            specs.append({"anchor": j})
    return specs


_COMBINED_DIMS_RE = re.compile(r"\d[^\d]{0,4}[\"'\u2032\u2033]\s*[WHDL]\b", re.I)


def _nisley_item_groups(raw_rows: list[list], multiplier: float) -> list[list[tuple[str, list]]]:
    """Every priced item row(s) in a sheet, read straight from raw cells.

    Returns an ordered list of "groups": one entry per raw data row, each a
    list of (item_code, cells) pairs -- one pair per side-by-side grid block
    found on that row (almost always one, two on the two-up tabs). Each
    item's dimension and price cells are computed only from that item's own
    row/columns.
    """
    groups: list[list[tuple[str, list]]] = []
    active: list[dict] = []
    n_rows = len(raw_rows)
    i = 0
    while i < n_rows:
        row = raw_rows[i]
        specs = _header_specs(row)
        if specs:
            active = specs
            i += 1
            continue
        if not active:
            i += 1
            continue
        codes: list[str | None] = []
        for spec in active:
            a = spec["anchor"]
            v = row[a] if a < len(row) else None
            if isinstance(v, str) and ITEM_CODE_RE.match(v.strip()):
                codes.append(v.strip())
            else:
                codes.append(None)
        if not any(codes):
            i += 1
            continue
        prices_all = [(j, v) for j, v in enumerate(row) if _is_wholesale_price(v)]
        n = len(active)
        if not prices_all or (n > 1 and len(prices_all) % n != 0):
            i += 1
            continue
        chunk = len(prices_all) // n
        global_first_price = min(j for j, _ in prices_all)
        block_data: list[tuple[str, int, list[str]]] = []
        for k, (spec, code) in enumerate(zip(active, codes)):
            if not code:
                continue
            a = spec["anchor"]
            next_anchor = active[k + 1]["anchor"] if k + 1 < n else len(row)
            mid_upper = min(next_anchor, global_first_price)
            dims: list[str] = []
            for c in range(a + 1, mid_upper):
                if c >= len(row):
                    break
                v = row[c]
                if v in (None, "") or _is_wholesale_price(v):
                    continue
                dims.append(str(v).strip())
            block_data.append((code, a, dims))

        # Two-up vanity / designer-island tabs print each block's dimension
        # text ("24''W x 35''H x 21½''D") and description on the two raw
        # rows right below the item row, in the same column as its own item
        # code -- never inline. Only look there when nothing inline was
        # found, so single-grid tabs (which already have inline dims) are
        # untouched and their own option/description rows stay exactly as
        # the shared engine already renders them.
        if block_data and all(not d for _, _, d in block_data):
            for extra_idx in (i + 1, i + 2):
                if extra_idx >= n_rows:
                    break
                nrow = raw_rows[extra_idx]
                if _header_specs(nrow):
                    break
                stop = False
                for bi, (code, a, dims) in enumerate(block_data):
                    v = nrow[a] if a < len(nrow) else None
                    if not (isinstance(v, str) and v.strip()):
                        continue
                    txt = v.strip()
                    if ITEM_CODE_RE.match(txt):
                        stop = True
                        break
                    dims.append(txt)
                if stop:
                    break

        group: list[tuple[str, list]] = []
        for bi, (code, a, dims) in enumerate(block_data):
            my_prices = prices_all[bi * chunk:(bi + 1) * chunk] if n > 1 else prices_all
            price_cells = [retail_price_cell(v, multiplier) for _, v in my_prices]
            if not price_cells:
                continue
            group.append((code, [code] + dims + price_cells))
        if group:
            groups.append(group)
        i += 1
    return groups


def _apply_nisley_item_fix(
    rows: list[ProcessedRow], raw_rows: list[list], multiplier: float
) -> list[ProcessedRow]:
    groups = _nisley_item_groups(raw_rows, multiplier)
    code_to_group: dict[str, int] = {}
    for gid, group in enumerate(groups):
        for code, _cells in group:
            code_to_group.setdefault(code, gid)

    emitted: set[int] = set()
    out: list[ProcessedRow] = []
    for pr in rows:
        if pr.kind == RowKind.WIDE and pr.cells:
            key = str(pr.cells[0]).strip()
            gid = code_to_group.get(key)
            if gid is not None:
                if gid not in emitted:
                    emitted.add(gid)
                    for _code, cells in groups[gid]:
                        out.append(ProcessedRow(RowKind.WIDE, cells))
                continue
        out.append(pr)

    # Safety net: a raw item row whose shared-engine WIDE row never carried
    # any of this group's codes as cells[0] (should not happen given the
    # above, but keeps a rare miss from silently dropping real prices).
    for gid, group in enumerate(groups):
        if gid in emitted:
            continue
        for _code, cells in group:
            out.append(ProcessedRow(RowKind.WIDE, cells))
    return out


def _process_nisley_sheet(
    name: str, raw_rows: list[list], multiplier: float, spots: list[SpotSample]
) -> list[ProcessedRow]:
    rows = _process_sheet(name, raw_rows, multiplier=multiplier, spots=spots)
    return _apply_nisley_item_fix(rows, raw_rows, multiplier)


# Nisley's dimension/option text frequently uses eighths fractions (e.g. "35⅞"")
# that the PDF's base-14 Helvetica font has no glyph for -- ReportLab/WinAnsi
# only covers ¼/½/¾ -- so they would render as a blank/tofu box. Quarter- and
# half-fraction glyphs, en dashes, curly quotes, and bullets are all in
# WinAnsi and render fine, so only these four characters need rewriting.
_EIGHTHS_RE = re.compile(r"(\d)?([\u215b\u215c\u215d\u215e])")
_EIGHTHS_TEXT = {
    "\u215b": "1/8",
    "\u215c": "3/8",
    "\u215d": "5/8",
    "\u215e": "7/8",
}


def _sanitize_eighths(text: str) -> str:
    def repl(m: re.Match) -> str:
        digit = m.group(1)
        frac = _EIGHTHS_TEXT[m.group(2)]
        return f"{digit} {frac}" if digit else frac

    return _EIGHTHS_RE.sub(repl, text)


def _sanitize_rows(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    out = []
    for pr in rows:
        cells = [_sanitize_eighths(str(c)) if isinstance(c, str) else c for c in pr.cells]
        out.append(ProcessedRow(pr.kind, cells))
    return out


def _merge_nisley(paths: list[Path], builder_name: str, multiplier: float) -> ViztechBuildResult:
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    spots: list[SpotSample] = []
    skipped: list[str] = []

    for path in sorted(paths, key=lambda p: p.name):
        sheets = load_workbook_sheets(path)
        section = section_title_from_path(path)
        all_rows.append(ProcessedRow(RowKind.SECTION, [section]))
        for name, raw_rows in sheets.items():
            if name.strip().casefold() in _NISLEY_SKIP_SHEETS:
                skipped.append(name)
                continue
            if not raw_rows or not any(any(c not in (None, "") for c in r) for r in raw_rows):
                skipped.append(name)
                continue
            all_rows.extend(_process_nisley_sheet(name, raw_rows, multiplier, spots))

    all_rows = _sanitize_rows(all_rows)
    return ViztechBuildResult(collapse_blank_rows(all_rows), spots[:6], skipped, [])


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key == "nisley cabinet llc":
        return _merge_nisley(paths, builder_name, multiplier)
    return ViztechBuildResult([], [], [], [f"No day20261202 handler for {builder_name}"])


# ---------------------------------------------------------------------------
# Price list date: the main catalog's filename stamp is MMDDYY (printed
# cover text says only "April 2026", which is boilerplate -- the sheet's own
# last-printed metadata and the MMDDYY filename stamp agree on March 2026).
# The Round Table supplement's plain MMYY stamp already round-trips through
# the shared mmyy_from_path() fallback, so it needs no override here.
# ---------------------------------------------------------------------------

_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)


def _nisley_mmddyy_date(path: Path) -> _date_cls | None:
    m = _MMDDYY_SUFFIX_RE.search(path.name)
    if not m:
        return None
    mm, dd, yy = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return _date_cls(2000 + yy, mm, dd)
    except ValueError:
        return None


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    dates: list[_date_cls] = []
    for p in files:
        d = _nisley_mmddyy_date(p)
        if d is None:
            d = _price_list_date.infer_for_viztech_files([p])
        if d:
            dates.append(d)
    if dates:
        return max(dates)
    return None
