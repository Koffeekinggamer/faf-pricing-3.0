"""Day-pack (2026-12-01) Viztech parse rules for five named builders.

All day-specific parsing lives here so scripts/viztech_book.py and
scripts/price_list_date.py stay byte-identical to main for every existing
builder. Each builder gets its own merge function; none of them derive one
wood's price from another wood's price.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from pathlib import Path

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts import price_list_date as _price_list_date
from scripts.retail_text import retail_price_cell, sanitize_retail_text
from scripts.viztech_book import (
    SKIP_SHEET_RE,
    UNFINISHED_SHEET_RE,
    SpotSample,
    ViztechBuildResult,
    _is_wholesale_price,
    _process_sheet,
    _unfinished_only_sheet,
    load_workbook_sheets,
    process_viztech_workbook,
    section_title_from_path,
)

DAY20261201_PROFILE_BUILDERS = frozenset(
    {
        "Meadowview Backyard Furniture",
        "Miller Custom Plastics",
        "Miller Gliders (Gliders by Miller)",
        "Miller's Furniture",
        "Millwood Quality Furniture",
    }
)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261201_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    """All five new books need real content (not a title-only cover) on page 1."""
    return is_day_pack_builder(builder_name)


# ---------------------------------------------------------------------------
# Meadowview Backyard Furniture (.xls, single "Sheet1")
# ---------------------------------------------------------------------------

_MARKUP_LABEL_RE = re.compile(r"^mark\s*-?\s*up$", re.I)
_PRICE_CELL_RE = re.compile(r"^\$[\d,]+$")
# Column 5 mirrors column 2 ("Wholesale Price") through the sheet's Markup
# multiplier. For note/heading rows that carry no wholesale price, column 2
# is empty but column 5 still evaluates to a lone 0.0, which the shared
# engine's row-text builder joins onto the end of the note (e.g. "...add
# $68 0", "...add $122 each 0" -- any number of words can sit between the
# dollar amount and the trailing zero). Blanking that raw cell before the
# shared engine ever sees it also removes a 1-character "something was
# stripped" signal its own prose-vs-drop length heuristic relies on for a
# few of these notes, which silently drops the whole note instead of just
# the stray zero. So the fix has to stay at the rendered-text level: strip
# the trailing " 0" from the final joined text instead, after the shared
# engine's unmodified row classification has already decided to keep it.
_TRAILING_ZERO_ARTIFACT_RE = re.compile(r"(?<=\S)\s+0$")
# Suffix SKU codes too short for the shared engine's item-code heuristics
# (e.g. "43A", "50A", "67C") so the price row keeps only the description.
_SHORT_SUFFIX_CODE_RE = re.compile(r"^\d{1,3}[A-Za-z]{1,2}$")


def _meadowview_missing_code_fixups(raw_rows: list[list], multiplier: float) -> dict[str, str]:
    fixups: dict[str, str] = {}
    for row in raw_rows:
        if not row:
            continue
        code = row[0]
        if not isinstance(code, str):
            continue
        code = code.strip()
        if not _SHORT_SUFFIX_CODE_RE.match(code):
            continue
        desc = row[1] if len(row) > 1 else None
        if not isinstance(desc, str):
            continue
        sanitized = sanitize_retail_text(desc, multiplier)
        if sanitized:
            fixups[sanitized] = code
    return fixups


def _dedupe_single_price(cells: list) -> list:
    """Meadowview has exactly one wholesale wood column; drop any extra
    price-looking cell produced from the duplicate display column."""
    out: list = []
    price_added = False
    for c in cells:
        if _PRICE_CELL_RE.match(str(c).strip()):
            if price_added:
                continue
            price_added = True
        out.append(c)
    return out


def _fix_meadowview_rows(
    rows: list[ProcessedRow], raw_rows: list[list], multiplier: float
) -> list[ProcessedRow]:
    code_fixups = _meadowview_missing_code_fixups(raw_rows, multiplier)
    out: list[ProcessedRow] = []
    for pr in rows:
        if (
            pr.kind == RowKind.SUBHEAD
            and pr.cells
            and str(pr.cells[0]).strip().casefold() == "sheet1"
        ):
            continue
        cells = [
            c
            for c in pr.cells
            if not (isinstance(c, str) and _MARKUP_LABEL_RE.match(c.strip()))
        ]
        if not cells:
            continue
        if isinstance(cells[0], str) and cells[0].strip().casefold().startswith(
            "prices subject to change"
        ):
            continue
        cells = [
            _TRAILING_ZERO_ARTIFACT_RE.sub("", c) if isinstance(c, str) and "$" in c else c
            for c in cells
        ]
        if pr.kind == RowKind.WIDE:
            cells = _dedupe_single_price(cells)
            if cells and cells[0] in code_fixups:
                cells = [code_fixups[cells[0]]] + cells
        out.append(ProcessedRow(pr.kind, cells))
    return out


def _merge_meadowview(
    paths: list[Path], builder_name: str, multiplier: float
) -> ViztechBuildResult:
    path = paths[0]
    res = process_viztech_workbook(path, multiplier=multiplier, builder_name=builder_name)
    raw_rows = load_workbook_sheets(path).get("Sheet1") or []
    rows = _fix_meadowview_rows(res.rows, raw_rows, multiplier)
    title = f"{builder_name} Retail Price List"
    all_rows = [ProcessedRow(RowKind.TITLE, [title])] + rows
    return ViztechBuildResult(collapse_blank_rows(all_rows), res.spots, res.skipped_sheets, res.warnings)


# ---------------------------------------------------------------------------
# Miller Custom Plastics (.xlsx; Markup / Pricelist / Master)
# ---------------------------------------------------------------------------


def _strip_leading_subhead(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Drop a sheet-name heading (e.g. "Master"/"Pricelist"/"Customer") that
    _process_sheet prepends from the raw sheet name."""
    if rows and rows[0].kind == RowKind.SUBHEAD:
        return rows[1:]
    return rows


def _merge_miller_custom_plastics(
    paths: list[Path], builder_name: str, multiplier: float
) -> ViztechBuildResult:
    path = paths[0]
    sheets = load_workbook_sheets(path)
    spots: list[SpotSample] = []
    # "Pricelist"'s price column isn't empty: each cell is a formula like
    # '=ROUND(VLOOKUP(A10,Master!A:D,4,FALSE),0)*markup' that looks the
    # price up from "Master" and multiplies it by the "markup" named range
    # (the "Markup" sheet is 100%, i.e. no change). Our raw sheet read only
    # sees cached formula results, not formulas, so this shows up as blank
    # cells here -- but the real number is already sitting in "Master",
    # so we read that sheet directly instead of re-deriving it.
    master_rows = sheets.get("Master") or []
    rows = _process_sheet("Master", master_rows, multiplier=multiplier, spots=spots)
    rows = _strip_leading_subhead(rows)

    title = f"{builder_name} Retail Price List"
    section = section_title_from_path(path)
    all_rows = [
        ProcessedRow(RowKind.TITLE, [title]),
        ProcessedRow(RowKind.SECTION, [section]),
    ] + rows
    skipped = [n for n in sheets if n != "Master"]
    return ViztechBuildResult(collapse_blank_rows(all_rows), spots, skipped, [])


_MCP_EFFECTIVE_RE = re.compile(
    r"prices?\s+effective:?\s*(\d{1,2})-(\d{1,2})-(\d{2})\b", re.I
)


def _miller_custom_plastics_effective_date(path: Path) -> _date_cls | None:
    sheets = load_workbook_sheets(path)
    for rows in sheets.values():
        for row in rows[:10]:
            for c in row:
                if not isinstance(c, str):
                    continue
                m = _MCP_EFFECTIVE_RE.search(c)
                if not m:
                    continue
                mm, dd, yy = int(m.group(1)), int(m.group(2)), int(m.group(3))
                try:
                    return _date_cls(2000 + yy, mm, dd)
                except ValueError:
                    continue
    return None


# ---------------------------------------------------------------------------
# Miller Gliders / Gliders by Miller (.xlsx; Markup / Retail / Wholesale)
# ---------------------------------------------------------------------------

_FINISHED_LABEL_RE = re.compile(r"finished", re.I)
_UNFINISHED_LABEL_RE = re.compile(r"unfinished", re.I)


def _miller_gliders_finished_band_overrides(
    raw_rows: list[list], multiplier: float
) -> dict[str, list]:
    """Highchairs/Youth Chairs/.../Bylers Bent Oak bands: keep every *Finished*
    wood column next to the item (never an *Unfinished* one), one wood at a
    time — never derived from another wood's price."""
    overrides: dict[str, list] = {}
    finished_cols: list[int] | None = None
    for row in raw_rows:
        texty_cols = [
            j
            for j in range(1, len(row))
            if isinstance(row[j], str) and _FINISHED_LABEL_RE.search(row[j])
        ]
        if texty_cols:
            finished_cols = [
                j for j in texty_cols if not _UNFINISHED_LABEL_RE.search(row[j])
            ]
            continue
        if not finished_cols:
            continue
        if not row or not isinstance(row[0], str) or not row[0].strip():
            continue
        label = row[0].strip()
        prices = [
            retail_price_cell(row[j], multiplier)
            for j in finished_cols
            if j < len(row) and _is_wholesale_price(row[j])
        ]
        if prices:
            overrides[label] = [label] + prices
    return overrides


def _raw_bare_oak_header_labels(raw_rows: list[list]) -> list[str]:
    """Header rows shaped like ['Item', None, 'Oak', 'BM-CH-...', 'QSWO'] —
    the stock engine's header-cell filter drops the bare 'Oak' token (it
    only special-cases 'Oak Finished'/'Oak Unfinished'), which then
    mislabels every price column after it. Collect those header row labels
    (in sheet order) so we can re-insert 'Oak' at the right position."""
    out: list[str] = []
    for row in raw_rows:
        if not row or not isinstance(row[0], str) or not row[0].strip():
            continue
        if len(row) > 2 and row[1] is None and isinstance(row[2], str) and row[2].strip() == "Oak":
            out.append(row[0].strip())
    return out


def _fix_miller_gliders_bare_oak_headers(
    rows: list[ProcessedRow], raw_rows: list[list]
) -> list[ProcessedRow]:
    queue = _raw_bare_oak_header_labels(raw_rows)
    qi = 0
    out: list[ProcessedRow] = []
    for pr in rows:
        if (
            qi < len(queue)
            and pr.kind == RowKind.PROSE
            and pr.cells
            and str(pr.cells[0]).strip() == queue[qi]
            and "Oak" not in [str(c).strip() for c in pr.cells]
        ):
            out.append(ProcessedRow(pr.kind, [pr.cells[0], "Oak"] + list(pr.cells[1:])))
            qi += 1
        else:
            out.append(pr)
    return out


def _fix_miller_gliders_stranded_header(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """The third 'Item/Oak/.../QSWO' grid header (Sleighback) can land alone
    at the bottom of a page with every one of its rows pushed to the next
    page, leaving that continuation page's prices unlabeled. The shared
    engine already has repeatRows machinery for a wide-table's own header
    row (scripts/pdf_table_layout.wide_table_flowables), but only applies it
    when the header is the first row of the data table itself (RowKind.WIDE)
    rather than a separate prose line above it. Promote just this one header
    (not the other two grids, which never land at a page boundary) so the
    shared engine keeps it with its rows and reprints it if the table does
    span a page break — no shared file is touched to do this."""
    bare_oak_header_idxs = [
        i
        for i, pr in enumerate(rows)
        if pr.kind == RowKind.PROSE and pr.cells[:1] == ["Item"] and "Oak" in pr.cells
    ]
    if len(bare_oak_header_idxs) < 3:
        return rows
    third = bare_oak_header_idxs[2]
    out = list(rows)
    out[third] = ProcessedRow(RowKind.WIDE, out[third].cells)
    return out


def _merge_miller_gliders(
    paths: list[Path], builder_name: str, multiplier: float
) -> ViztechBuildResult:
    path = paths[0]
    res = process_viztech_workbook(path, multiplier=multiplier, builder_name=builder_name)
    wholesale_rows = load_workbook_sheets(path).get("Wholesale") or []
    overrides = _miller_gliders_finished_band_overrides(wholesale_rows, multiplier)
    rows = [
        ProcessedRow(pr.kind, overrides[pr.cells[0]])
        if pr.kind == RowKind.WIDE and pr.cells and pr.cells[0] in overrides
        else pr
        for pr in res.rows
    ]
    rows = _fix_miller_gliders_bare_oak_headers(rows, wholesale_rows)
    rows = _fix_miller_gliders_stranded_header(rows)
    title = f"{builder_name} Retail Price List"
    all_rows = [ProcessedRow(RowKind.TITLE, [title])] + rows
    return ViztechBuildResult(collapse_blank_rows(all_rows), res.spots, res.skipped_sheets, res.warnings)


_SEPT_TITLE_RE = re.compile(r"\bSept\.?\s+(\d{1,2}),?\s+(\d{4})\b", re.I)


def _miller_gliders_title_date(path: Path) -> _date_cls | None:
    sheets = load_workbook_sheets(path)
    for rows in sheets.values():
        for row in rows[:5]:
            for c in row:
                if not isinstance(c, str):
                    continue
                m = _SEPT_TITLE_RE.search(c)
                if m:
                    try:
                        return _date_cls(int(m.group(2)), 9, int(m.group(1)))
                    except ValueError:
                        continue
    return None


# ---------------------------------------------------------------------------
# Miller's Furniture (.xlsx; Markup / Master / Customer)
# ---------------------------------------------------------------------------


_FIRST_PAGE_WIDE_ROW_BUDGET = 10


def _split_early_wide_run(rows: list[ProcessedRow], budget: int) -> list[ProcessedRow]:
    """Insert a silent (no visible text) flush boundary after the first few
    WIDE rows so a title glued to an oversized single table does not push
    all of page 1's content onto page 2 (ReportLab KeepTogether overflow)."""
    wide_seen = 0
    out: list[ProcessedRow] = []
    for pr in rows:
        out.append(pr)
        if pr.kind == RowKind.WIDE:
            wide_seen += 1
            if wide_seen == budget:
                out.append(ProcessedRow(RowKind.PROSE, []))
    return out


def _merge_millers_furniture(
    paths: list[Path], builder_name: str, multiplier: float
) -> ViztechBuildResult:
    path = paths[0]
    sheets = load_workbook_sheets(path)
    spots: list[SpotSample] = []
    all_rows: list[ProcessedRow] = []

    master_rows = sheets.get("Master") or []
    rows_master = _process_sheet("Master", master_rows, multiplier=multiplier, spots=spots)
    rows_master = _strip_leading_subhead(rows_master)
    rows_master = _split_early_wide_run(rows_master, _FIRST_PAGE_WIDE_ROW_BUDGET)
    all_rows.extend(rows_master)

    customer_rows = sheets.get("Customer") or []
    rows_customer = _process_sheet("Customer", customer_rows, multiplier=multiplier, spots=spots)
    rows_customer = _strip_leading_subhead(rows_customer)
    # Customer only repeats the Master item numbers with every other column
    # blank; the shared engine mistakes bare item numbers (e.g. 101, 906) for
    # wholesale dollars. Its real content is the wood-upcharge notes (Cherry
    # +40%, Drawer +$45, lamp +$75), which stay as prose/subhead rows.
    rows_customer = [pr for pr in rows_customer if pr.kind != RowKind.WIDE]
    all_rows.extend(rows_customer)

    title = f"{builder_name} Retail Price List"
    section = section_title_from_path(path)
    out = [
        ProcessedRow(RowKind.TITLE, [title]),
        ProcessedRow(RowKind.SECTION, [section]),
    ] + all_rows
    skipped = [n for n in sheets if n not in ("Master", "Customer")]
    return ViztechBuildResult(collapse_blank_rows(out), spots, skipped, [])


# ---------------------------------------------------------------------------
# Millwood Quality Furniture (.xlsx; many collection sheets + "Multiplier")
# ---------------------------------------------------------------------------

_FORMULA_ERROR_RE = re.compile(r"^#(?:VALUE!|REF!|NAME\?|DIV/0!|N/A)$", re.I)


def _drop_formula_error_rows(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    return [
        pr
        for pr in rows
        if not any(_FORMULA_ERROR_RE.match(str(c).strip()) for c in pr.cells)
    ]


def _millwood_occasional_tables_overrides(
    raw_rows: list[list], multiplier: float
) -> dict[str, list]:
    """The '93 Modern Shaker Collection Occasional Tables' sub-section has two
    price columns (raw cols 2 and 4 — col 2 is the first/'Oak' wood, col 4 the
    second), but the shared engine's column tracking drops col 2's price for
    some rows in this block (93-8, 93-11, 93-12) while keeping it for others
    (93-13) — never derived from one row's price to fix another's. Recompute
    both price columns straight from the raw sheet for every row in this
    block so each SKU prints every finished wood price it actually has."""
    overrides: dict[str, list] = {}
    in_section = False
    for row in raw_rows:
        if not row or not any(c not in (None, "") for c in row):
            if in_section:
                break
            continue
        if isinstance(row[0], str) and "occasional tables" in row[0].lower():
            in_section = True
            continue
        if not in_section:
            continue
        code = row[0]
        if not isinstance(code, str) or not code.strip():
            continue
        desc = row[1] if len(row) > 1 and isinstance(row[1], str) else ""
        prices = [
            retail_price_cell(row[j], multiplier)
            for j in (2, 4)
            if j < len(row) and isinstance(row[j], (int, float)) and not isinstance(row[j], bool)
        ]
        if prices:
            overrides[code.strip()] = [code.strip(), desc] + prices
    return overrides


def _merge_millwood(
    paths: list[Path], builder_name: str, multiplier: float
) -> ViztechBuildResult:
    path = paths[0]
    sheets = load_workbook_sheets(path)
    # "Multiplier" is the markup-instructions sheet (Markup=1, Options=1 —
    # already-wholesale prices); it carries no products.
    sheets = {k: v for k, v in sheets.items() if k.strip().casefold() != "multiplier"}

    occasional_tables_overrides = _millwood_occasional_tables_overrides(
        sheets.get("Modern Shaker 93") or [], multiplier
    )

    spots: list[SpotSample] = []
    skipped: list[str] = []
    out: list[ProcessedRow] = []
    for name, rows in sheets.items():
        if SKIP_SHEET_RE.search(name):
            skipped.append(name)
            continue
        if UNFINISHED_SHEET_RE.search(name):
            skipped.append(name)
            continue
        if not rows or not any(any(c not in (None, "") for c in r) for r in rows):
            skipped.append(name)
            continue
        if _unfinished_only_sheet(rows):
            skipped.append(name)
            continue
        out.extend(_process_sheet(name, rows, multiplier=multiplier, spots=spots))

    out = [
        ProcessedRow(pr.kind, occasional_tables_overrides[str(pr.cells[0]).strip()])
        if (
            pr.kind == RowKind.WIDE
            and pr.cells
            and str(pr.cells[0]).strip() in occasional_tables_overrides
        )
        else pr
        for pr in out
    ]
    out = _drop_formula_error_rows(out)
    title = f"{builder_name} Retail Price List"
    all_rows = [ProcessedRow(RowKind.TITLE, [title])] + out
    return ViztechBuildResult(collapse_blank_rows(all_rows), spots[:6], skipped, [])


# ---------------------------------------------------------------------------
# Dispatch
# ---------------------------------------------------------------------------


def merge_builder_files(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key == "meadowview backyard furniture":
        return _merge_meadowview(paths, builder_name, multiplier)
    if key == "miller custom plastics":
        return _merge_miller_custom_plastics(paths, builder_name, multiplier)
    if key == "miller gliders (gliders by miller)":
        return _merge_miller_gliders(paths, builder_name, multiplier)
    if key == "miller's furniture":
        return _merge_millers_furniture(paths, builder_name, multiplier)
    if key == "millwood quality furniture":
        return _merge_millwood(paths, builder_name, multiplier)
    return ViztechBuildResult([], [], [], [f"No day20261201 handler for {builder_name}"])


_SEASON_MONTH = {"spring": 3, "summer": 6, "fall": 9, "autumn": 9, "winter": 12}
_SEASON_IN_NAME_RE = re.compile(
    r"(20\d{2})[_-](Spring|Summer|Fall|Autumn|Winter)\b", re.I
)


def _season_from_filename(path: Path) -> _date_cls | None:
    m = _SEASON_IN_NAME_RE.search(path.name)
    if not m:
        return None
    month = _SEASON_MONTH.get(m.group(2).casefold())
    if not month:
        return None
    return _date_cls(int(m.group(1)), month, 1)


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Prefer printed/day-pack-specific effective dates; else fall back to the
    shared filename/workbook inference used for every other builder."""
    dates: list[_date_cls] = []
    for p in files:
        lname = p.name.casefold()
        if "miller-custom-plastics" in lname:
            d = _miller_custom_plastics_effective_date(p)
            if d:
                dates.append(d)
        if "miller-gliders" in lname:
            d = _miller_gliders_title_date(p)
            if d:
                dates.append(d)
        d = _season_from_filename(p)
        if d:
            dates.append(d)
    if dates:
        return max(dates)
    return _price_list_date.infer_for_viztech_files(files)
