"""Rainbow Bedding (2027 wholesale list) → retail PDF.

Fully isolated builder module: parsing here never touches the shared
dealer/Viztech pipelines (``viztech_book.py``, ``pdf_builder.py``, ...). Those
modules are only *imported* (read-only) for ``ProcessedRow``/``RowKind`` and
the shared Decimal-based retail rounding helper.

Workbook layout (values-only, 2027 wholesale list, effective Jan 1 2027):
10 printed sheets, each a size grid (Twin / TwinXL / Full / Queen / King /
California King) with one or more of:

* standard 6-size mattress/foundation sub-tables (own "Item number"/"PRICE"
  header per sub-block);
* a "Split Queen" mini-table (single extra size column, own item/price pair);
* a one-size items table ("Item Number"/"Price" header, no size columns);
* (Elite only) a cool-touch cover upcharge table — upcharges, not SKUs.

An 11th sheet ("mark-up") is a staff markup/margin calculator tool and is
always skipped.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.pricing_lib import retail_whole_dollar

BUILDER_NAME = "Rainbow Bedding"
MULTIPLIER_DEFAULT = 2.82
PRICE_LIST_DATE_DEFAULT = "2027-01-01"
PRICE_LIST_DATE_LABEL = "Jan 1, 2027 price list"
DOC_TITLE = f"{BUILDER_NAME} Retail Price List"

# A sheet-name signature unique to this workbook; used only to *detect* the
# right file in add_sheet.py, never to affect any other builder's dispatch.
_SIGNATURE_SHEET_NAMES = frozenset({"Quiet Night", "Elite", "Chrysalis", "frames & protectors"})

SKIP_SHEET_RE = re.compile(r"^\s*mark-?up\s*$", re.I)

# Item-number column positions of the six standard size slots (price is +1).
SIZE_COLUMNS: tuple[int, ...] = (1, 4, 7, 10, 13, 16)
SIZE_WORD_RE = re.compile(r"\b(twin|full|queen|king)\b", re.I)

_JUNK_PATTERNS: tuple[re.Pattern, ...] = (
    re.compile(r"rainbow bedding co\b", re.I),
    re.compile(r"\d{3}-\d{3}-\d{4}"),
    re.compile(r"sugarcreek", re.I),
    re.compile(r"\btr\s+166\b", re.I),
    re.compile(r"@"),
    re.compile(r"\bwholesale\b", re.I),
    re.compile(r"^\s*page\s+\d+\s*$", re.I),
    re.compile(r"\bprices?\s+effective\b", re.I),
    re.compile(r"\bdealer\b", re.I),
    re.compile(r"\bcontact\b", re.I),
    re.compile(r"\bcall\s+for\b", re.I),
    re.compile(r"\bmark[-\s]?up\b", re.I),
)

_NON_ITEM_TEXT = frozenset({"not available", "n/a", "item number", "price"})


def _cell_str(c: Any) -> str:
    return "" if c is None else str(c).strip()


def _is_junk_text(text: str) -> bool:
    t = text.strip()
    if not t:
        return False
    return any(p.search(t) for p in _JUNK_PATTERNS)


def _clean_row(row: list) -> list:
    """Null out vendor letterhead / footer / forbidden-wording cells."""
    out = []
    for c in row:
        if isinstance(c, str) and _is_junk_text(c):
            out.append(None)
        else:
            out.append(c)
    return out


def _row_is_blank(row: list) -> bool:
    return not any(c not in (None, "") for c in row)


def _looks_like_item(v: Any) -> bool:
    if not isinstance(v, str):
        return False
    s = v.strip()
    if not s or s.lower() in _NON_ITEM_TEXT:
        return False
    return True


def _is_priced(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v > 0


def _is_size_header_row(row: list) -> bool:
    hits = 0
    for pos in SIZE_COLUMNS:
        if pos < len(row) and isinstance(row[pos], str) and SIZE_WORD_RE.search(row[pos]):
            hits += 1
    return hits >= 3


def _is_item_number_subheader_row(row: list) -> bool:
    hits = sum(
        1
        for pos in SIZE_COLUMNS
        if pos < len(row) and isinstance(row[pos], str) and row[pos].strip().lower() == "item number"
    )
    return hits >= 2


def _onesize_header_cols(row: list) -> tuple[int, int] | None:
    item_col = price_col = None
    for j, c in enumerate(row):
        if isinstance(c, str) and c.strip() == "Item Number":
            item_col = j
        if isinstance(c, str) and c.strip() == "Price":
            price_col = j
    if item_col is not None and price_col is not None:
        return item_col, price_col
    return None


def _split_queen_col(row: list) -> int | None:
    for j, c in enumerate(row):
        if isinstance(c, str) and c.strip().lower() == "split queen":
            return j
    return None


def _is_cool_touch_header(row: list) -> bool:
    return isinstance(row[0], str) and "cool touch cover options" in row[0].lower()


# Every data table in this builder renders as the same flat 4-column
# [Item, Size, SKU, Retail] layout (``RowKind.SKU`` rows under a
# ``RowKind.TABLE_HEADER``) rather than one wide row per item with a size
# column per cell. This matters for more than cosmetics: the shared PDF
# layout's wide-table header heuristic treats any row with zero cells in
# *exactly* ``$1,234`` form as a header (see ``pdf_table_layout.PRICE_RE``),
# and a combined "SKU — $price" cell never matches that on its own — so a
# six-size-wide row would misfire as a false header before every real data
# row. Keeping price alone in its own cell sidesteps that entirely, and
# the flat layout also renders in portrait with natural pagination instead
# of forcing a fresh landscape page per sub-table.
TABLE_HEADER_CELLS: tuple[str, str, str, str] = ("Item", "Size", "SKU", "Retail")


@dataclass
class RainbowSheetResult:
    rows: list[ProcessedRow] = field(default_factory=list)
    sku_retail: dict[str, int] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


def _record_sku(result: RainbowSheetResult, sku: str, wholesale: float, multiplier: float) -> None:
    retail = retail_whole_dollar(float(wholesale), multiplier)
    key = sku.strip()
    prior = result.sku_retail.get(key)
    if prior is not None and prior != retail:
        result.warnings.append(
            f"Conflicting retail for {key}: {prior} vs {retail} (keeping first seen)"
        )
        return
    result.sku_retail[key] = retail


def parse_rainbow_bedding_sheet(
    sheet_name: str, rows: list[list], *, multiplier: float = MULTIPLIER_DEFAULT
) -> RainbowSheetResult:
    """Parse one printed sheet's rows into PDF rows + a sku→retail map.

    Pure function over plain Python lists — no file I/O — so this is
    independently unit-testable with made-up look-alike grids.

    Every table (6-size grid, Split Queen, one-size items, cool-touch
    upcharges) is flattened to one ``RowKind.SKU`` row per (item, size)
    under a ``RowKind.TABLE_HEADER`` row — see ``TABLE_HEADER_CELLS``. The
    header is re-emitted lazily, right before the next real data row,
    rather than immediately when detected, so a bare category-label row
    (no priced SKU, rendered as its own SUBHEAD) can never leave an
    orphaned header with no data row glued to it.
    """
    result = RainbowSheetResult()

    mode: str | None = None
    size_labels: dict[int, str] = {}
    sq_col: int | None = None
    onesize_item_col: int | None = None
    onesize_price_col: int | None = None
    onesize_note: str | None = None
    upcharge_cols: dict[int, int] = {}
    upcharge_labels: list[str] = []
    need_header = False

    def emit_subhead(text: str) -> None:
        nonlocal need_header
        result.rows.append(ProcessedRow(RowKind.SUBHEAD, [text]))
        need_header = True

    def emit_header_if_needed() -> None:
        nonlocal need_header
        if need_header:
            result.rows.append(ProcessedRow(RowKind.TABLE_HEADER, list(TABLE_HEADER_CELLS)))
            need_header = False

    def emit_sku_row(item: str, size: str, sku: str, wholesale: float) -> None:
        emit_header_if_needed()
        retail = retail_whole_dollar(float(wholesale), multiplier)
        result.rows.append(ProcessedRow(RowKind.SKU, [item, size, sku.strip(), f"${retail:,}"]))
        _record_sku(result, sku, wholesale, multiplier)

    def emit_upcharge_row(item: str, size: str, wholesale: float) -> None:
        emit_header_if_needed()
        retail = retail_whole_dollar(float(wholesale), multiplier)
        result.rows.append(ProcessedRow(RowKind.SKU, [item, size, "—", f"${retail:,}"]))

    # True while the immediately preceding raw row was blank — i.e. this
    # row sits in its own isolated block, separated by a sheet gap from
    # whatever table/grid was last active. Used below to recognize a
    # one-size accessory (e.g. a headboard bracket) that happens to land
    # in one of the active grid's size columns purely by sheet layout,
    # not because it is actually a size-specific product variant.
    prev_blank = True

    for raw_row in rows:
        row = _clean_row(list(raw_row))
        if _row_is_blank(row):
            prev_blank = True
            continue
        isolated = prev_blank
        prev_blank = False

        if mode == "upcharge":
            label0 = row[0] if isinstance(row[0], str) else ""
            if "suffix" in label0.lower():
                for pos in sorted(upcharge_cols):
                    price_col = upcharge_cols[pos]
                    v = row[price_col] if price_col < len(row) else None
                    if _is_priced(v):
                        emit_upcharge_row(label0.strip(), size_labels[pos], v)
                continue
            # else: fall through — this row ends the upcharge block

        if _is_cool_touch_header(row):
            mode = "upcharge"
            upcharge_cols = {pos: pos + 1 for pos in sorted(size_labels)}
            upcharge_labels = [size_labels[pos] for pos in sorted(size_labels)]
            emit_subhead(row[0].strip())
            continue

        onesize_cols = _onesize_header_cols(row)
        if onesize_cols is not None:
            mode = "onesize"
            onesize_item_col, onesize_price_col = onesize_cols
            onesize_note = None
            need_header = True
            continue

        found_sq = _split_queen_col(row)
        if found_sq is not None:
            mode = "splitqueen"
            sq_col = found_sq
            emit_subhead("Split Queen")
            continue

        if _is_item_number_subheader_row(row):
            if mode == "grid" and size_labels:
                need_header = True
            continue

        if _is_size_header_row(row):
            mode = "grid"
            size_labels = {
                pos: row[pos].strip()
                for pos in SIZE_COLUMNS
                if pos < len(row) and isinstance(row[pos], str) and row[pos].strip()
            }
            continue

        # --- data-row dispatch under the active mode ---
        recorded = False

        if mode == "grid" and size_labels:
            description = _cell_str(row[0])
            populated = []
            for pos in sorted(size_labels):
                item_col, price_col = pos, pos + 1
                sku = row[item_col] if item_col < len(row) else None
                price = row[price_col] if price_col < len(row) else None
                if _looks_like_item(sku) and _is_priced(price):
                    populated.append((pos, sku, price))
            if isolated and len(populated) == 1:
                # A single row, by itself after a sheet gap, with data in
                # only one of the grid's size columns — e.g. a headboard
                # bracket sitting under the "TwinXL" column purely because
                # that is where the sheet author happened to type it, not
                # because it is a TwinXL-specific product. Real per-size
                # grid rows are never isolated like this, so give it the
                # same blank/"—" size treatment as the one-size tables.
                _, sku, price = populated[0]
                emit_sku_row(description, "—", sku, price)
                recorded = True
            else:
                for pos, sku, price in populated:
                    emit_sku_row(description, size_labels[pos], sku, price)
                    recorded = True

        elif mode == "splitqueen" and sq_col is not None:
            label_col = sq_col - 5
            item_col, price_col = sq_col, sq_col + 1
            description = _cell_str(row[label_col]) if 0 <= label_col < len(row) else ""
            sku = row[item_col] if item_col < len(row) else None
            price = row[price_col] if price_col < len(row) else None
            if _looks_like_item(sku) and _is_priced(price):
                emit_sku_row(description, "Split Queen", sku, price)
                recorded = True

        elif mode == "onesize" and onesize_item_col is not None and onesize_price_col is not None:
            texts = [
                _cell_str(row[j])
                for j in range(0, onesize_item_col)
                if _cell_str(row[j])
            ]
            if len(texts) >= 2:
                note, description = texts[0], texts[-1]
                if note != onesize_note:
                    emit_subhead(note)
                    onesize_note = note
            elif len(texts) == 1:
                description = texts[0]
            else:
                description = ""
            sku = row[onesize_item_col] if onesize_item_col < len(row) else None
            price = row[onesize_price_col] if onesize_price_col < len(row) else None
            if _looks_like_item(sku) and _is_priced(price):
                emit_sku_row(description, "—", sku, price)
                recorded = True

        if recorded:
            continue

        # --- fallback: plain label / note text (no priced SKU on this row) ---
        texts = [_cell_str(c) for c in row if _cell_str(c)]
        if texts:
            emit_subhead(" — ".join(texts))

    return result


def load_workbook_sheets(path: Path) -> dict[str, list[list]]:
    """Read every visible, non-markup worksheet as plain row lists, in order."""
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheets: dict[str, list[list]] = {}
        for ws in wb.worksheets:
            if ws.sheet_state != "visible":
                continue
            if SKIP_SHEET_RE.match(ws.title.strip()):
                continue
            sheets[ws.title] = [list(r) for r in ws.iter_rows(values_only=True)]
        return sheets
    finally:
        wb.close()


def is_rainbow_bedding_workbook(path: Path) -> bool:
    if path.suffix.lower() not in {".xlsx", ".xlsm"} or not path.is_file():
        return False
    try:
        import openpyxl

        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            names = set(wb.sheetnames)
        finally:
            wb.close()
    except Exception:
        return False
    return _SIGNATURE_SHEET_NAMES.issubset(names)


@dataclass
class RainbowBedResult:
    rows: list[ProcessedRow]
    sku_retail: dict[str, int]
    warnings: list[str]


def process_rainbow_bedding_workbook(
    path: Path, *, multiplier: float = MULTIPLIER_DEFAULT
) -> RainbowBedResult:
    sheets = load_workbook_sheets(path)

    out: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [DOC_TITLE]),
        ProcessedRow(RowKind.SUBHEAD, [PRICE_LIST_DATE_LABEL]),
    ]
    sku_retail: dict[str, int] = {}
    warnings: list[str] = []

    for name, rows in sheets.items():
        sheet_result = parse_rainbow_bedding_sheet(name, rows, multiplier=multiplier)
        out.extend(sheet_result.rows)
        for sku, retail in sheet_result.sku_retail.items():
            prior = sku_retail.get(sku)
            if prior is not None and prior != retail:
                warnings.append(
                    f"Conflicting retail for {sku} across sheets: {prior} vs {retail}"
                )
                continue
            sku_retail[sku] = retail
        warnings.extend(sheet_result.warnings)

    return RainbowBedResult(collapse_blank_rows(out), sku_retail, warnings)


_FORBIDDEN_RE = re.compile(
    r"\bwholesale\b|\bdealer\b|\bcontact\b|\bcall\s+for\b|\bmark[-\s]?up\b"
    r"|\d{3}-\d{3}-\d{4}|@|\bnot available\b",
    re.I,
)


def rainbow_bedding_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    """Defense-in-depth: nothing wholesale/dealer/contact/letterhead ever reaches the PDF."""
    bad: list[str] = []
    for pr in rows:
        for c in pr.cells:
            s = str(c)
            if _FORBIDDEN_RE.search(s):
                bad.append(s)
    return bad
