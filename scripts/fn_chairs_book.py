"""FN Chairs multi-sheet workbook → retail PDF rows.

Finished wood prices and upholstery adders are Decimal ceil(amount × 2.7)
whole dollars. Unfinished wood prices never print. Fabric and leather
charges live on each item's Unf row and are copied onto the finished Cat
rows as +$ add-ons. Empty cells stay blank.
"""

from __future__ import annotations

import re
import zipfile
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows, row_is_blank
from scripts.retail_text import forbidden_phrases, sanitize_retail_text

BUILDER = "FN Chairs"
MULTIPLIER = 2.7
PRICE_LIST_DATE = "2026-09-01"
DOC_TITLE = "FN Chairs Retail Price List · 2027 · Effective September 1, 2026"
SKIP_SHEETS = frozenset({"PL With Markup", "PCL Color List", "PL To Export"})
SKIP_SHEET_PREFIX = "Extra Blank Page"

# PL Print columns: A item, B finish, C-I woods, K/L/M/N/Q upholstery.
WOOD_COLS = (2, 3, 4, 5, 6, 7, 8)
UPHOLSTERY_COLS = (10, 11, 12, 13, 16)
HEADER_COLS = WOOD_COLS + UPHOLSTERY_COLS
LAST_COL = 16

ADDRESS_RE = re.compile(
    r"lagrange|463\.8938|499\.4946|sales@fnchairs\.net|2175\s*w(?:est)?\s*450",
    re.I,
)
TERMS_RE = re.compile(r"terms\s*:|net\s*30|finance charge", re.I)
INTERNET_POLICY_RE = re.compile(r"internet policy|mininum pricing|minimum pricing", re.I)
FINISHED_CAT_LABELS = frozenset({"Cat. 1", "Cat. 2", "Cat. 3"})
QUICK_SHIP_RE = re.compile(
    r"(?:/\s*)?Quick Ship Available:[^/]*|(?:/\s*)?Quick Ship\b[^/]*",
    re.I,
)
CALL_FOR_RE = re.compile(r"call\s+for|contact\s+us", re.I)
SUGGEST_RE = re.compile(r"\bsuggest(?:ed|s|ing)?\b", re.I)
DASH_RE = re.compile(r"[\u2010-\u2015\u2212]|--+")
FORBIDDEN_PDF_RE = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|net\s*price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s*ship",
    re.I,
)


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    """Opt-in PDF flags. Shared builder defaults stay unchanged."""
    del builder_name
    return {
        "all_landscape": True,
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "trailing_spacer": False,
    }


def retail_ceil(amount: Decimal | int | float | str, multiplier: float = MULTIPLIER) -> int:
    """Whole dollars: ceil(amount × multiplier) with Decimal ROUND_CEILING."""
    if not isinstance(amount, Decimal):
        amount = Decimal(str(amount))
    product = amount * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str, multiplier: float = MULTIPLIER) -> str:
    retail = retail_ceil(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def format_addon(amount: Decimal | int | float | str, multiplier: float = MULTIPLIER) -> str:
    retail = retail_ceil(amount, multiplier)
    if retail <= 0:
        return ""
    return f"+${retail:,}"


def _resolve_workbook(path: Path) -> Path | None:
    if path.suffix.lower() in (".xlsx", ".xlsm") and path.is_file():
        return path
    if path.suffix.lower() == ".zip" and path.is_file():
        base = path.parent / f"{path.stem}_fn_extract"
        base.mkdir(exist_ok=True)
        with zipfile.ZipFile(path, "r") as zf:
            zf.extractall(base)
        for p in base.rglob("*.xlsm"):
            return p
        for p in base.rglob("*.xlsx"):
            return p
    return None


def is_fn_chairs_workbook(path: Path) -> bool:
    xlsx = _resolve_workbook(path)
    if not xlsx:
        return False
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    names = wb.sheetnames
    wb.close()
    return "PL Print" in names and "Cover Page" in names


def _cell_str(c: Any) -> str:
    if c is None:
        return ""
    if c == "":
        return ""
    return str(c).strip()


def _joined(row: list) -> str:
    return " ".join(_cell_str(c) for c in row if _cell_str(c))


def _drop_dealer_row(row: list) -> bool:
    j = _joined(row)
    if ADDRESS_RE.search(j):
        return True
    if TERMS_RE.search(j):
        return True
    if CALL_FOR_RE.search(j):
        return True
    return False


def _pad(row: list, width: int = LAST_COL) -> list:
    out = list(row)
    if len(out) <= width:
        out.extend([None] * (width + 1 - len(out)))
    return out


def _is_special_notes_row(row: list) -> bool:
    return _cell_str(row[0]).casefold() == "special notes"


def _is_style_header_row(row: list) -> bool:
    row = _pad(row)
    if not _cell_str(row[0]) or _cell_str(row[1]) or _is_special_notes_row(row):
        return False
    labels = 0
    for j in HEADER_COLS:
        value = row[j]
        if isinstance(value, str) and value.strip() and not _is_number(value):
            labels += 1
    return labels >= 2


def _is_pl_data_row(row: list) -> bool:
    return _cell_str(row[1] if len(row) > 1 else None) in FINISHED_CAT_LABELS


def _is_number(value: Any) -> bool:
    if isinstance(value, bool) or value is None or value == "":
        return False
    if isinstance(value, (int, float, Decimal)):
        return True
    text = str(value).strip().replace(",", "").replace("$", "")
    try:
        Decimal(text)
        return True
    except Exception:
        return False


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None or value == "":
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip().replace(",", "").replace("$", "")
    try:
        return Decimal(text)
    except Exception:
        return None


def _strip_dashes(text: str) -> str:
    t = DASH_RE.sub(" ", text or "")
    t = t.replace("—", " ").replace("–", " ")
    return re.sub(r"\s{2,}", " ", t).strip()


def _strip_quick_ship(text: str) -> str:
    t = QUICK_SHIP_RE.sub(" ", text or "")
    t = re.sub(r"\s*/\s*/+", " / ", t)
    t = re.sub(r"^\s*/\s*", "", t)
    t = re.sub(r"\s*/\s*$", "", t)
    return re.sub(r"\s{2,}", " ", t).strip(" /")


def _rewrite_suggest(text: str) -> str:
    if not SUGGEST_RE.search(text or ""):
        return text
    t = re.sub(
        r"we suggest a weight limit of",
        "Weight limit of",
        text,
        flags=re.I,
    )
    t = SUGGEST_RE.sub("", t)
    return re.sub(r"\s{2,}", " ", t).strip()


def _clean_text(text: str, multiplier: float) -> str:
    raw = _cell_str(text)
    if not raw:
        return ""
    t = sanitize_retail_text(raw, multiplier)
    if not t:
        return ""
    t = _strip_quick_ship(t)
    t = _rewrite_suggest(t)
    t = _strip_dashes(t)
    if t.endswith(".") and not raw.endswith("."):
        t = t[:-1].rstrip()
    if not t or CALL_FOR_RE.search(t) or FORBIDDEN_PDF_RE.search(t):
        return ""
    if ADDRESS_RE.search(t):
        return ""
    return t


def _price_or_label(value: Any, multiplier: float, *, addon: bool = False) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, str) and value.strip().upper() in {"N/A", "NA"}:
        return "N/A"
    amount = _as_decimal(value)
    if amount is not None:
        if amount == 0:
            return ""
        return format_addon(amount, multiplier) if addon else format_retail(amount, multiplier)
    return _clean_text(str(value), multiplier)


def _header_cells(row: list, style: str, multiplier: float) -> list[str]:
    row = _pad(row)
    cells = [style, ""]
    for j in range(2, LAST_COL + 1):
        if j in HEADER_COLS:
            cells.append(_clean_text(_cell_str(row[j]), multiplier) or _strip_dashes(_cell_str(row[j])))
        else:
            cells.append("")
    while cells and not cells[-1]:
        cells.pop()
    return cells


def _wood_price_cells(row: list, multiplier: float) -> list[str]:
    row = _pad(row)
    return [_price_or_label(row[j], multiplier, addon=False) for j in WOOD_COLS]


def _row_has_finished_price(cells: list[str]) -> bool:
    return any(c.startswith("$") or c == "N/A" for c in cells)


def _upholstery_from_unf(row: list) -> dict[int, Any]:
    row = _pad(row)
    found: dict[int, Any] = {}
    for j in UPHOLSTERY_COLS:
        value = row[j]
        if value in (None, ""):
            continue
        found[j] = value
    return found


def _finished_row(
    row: list,
    *,
    product: str,
    upholstery: dict[int, Any],
    multiplier: float,
) -> list[str] | None:
    row = _pad(row)
    cells = [_clean_text(product, multiplier) or product, _cell_str(row[1])]
    woods = _wood_price_cells(row, multiplier)
    if not _row_has_finished_price(woods):
        return None
    for j in range(2, LAST_COL + 1):
        if j in WOOD_COLS:
            cells.append(_price_or_label(row[j], multiplier, addon=False))
        elif j in UPHOLSTERY_COLS:
            cells.append(_price_or_label(upholstery.get(j), multiplier, addon=True))
        else:
            cells.append("")
    while cells and not cells[-1]:
        cells.pop()
    return cells


def _special_notes_text(row: list, multiplier: float) -> str:
    row = _pad(row)
    parts: list[str] = []
    for j, value in enumerate(row):
        if j == 0:
            continue
        if value in (None, ""):
            continue
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            text = format_retail(value, multiplier)
        else:
            text = _clean_text(_cell_str(value), multiplier)
        if text:
            parts.append(text)
    return " ".join(parts).strip()


def _process_cover(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    del rows, multiplier
    return [ProcessedRow(RowKind.TITLE, [DOC_TITLE])]


def _process_notes_sheet(
    rows: list[list], multiplier: float, *, drop_head: int = 0
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    for i, row in enumerate(rows):
        if i < drop_head and _drop_dealer_row(row):
            continue
        if row_is_blank(row):
            out.append(ProcessedRow(RowKind.BLANK, []))
            continue
        if _drop_dealer_row(row):
            continue
        cells = []
        for c in row:
            if c is None:
                continue
            if isinstance(c, (int, float)) and not isinstance(c, bool):
                if c:
                    cells.append(str(int(c)) if float(c).is_integer() else str(c))
                continue
            t = _clean_text(_cell_str(c), multiplier)
            if t:
                cells.append(t)
        if cells:
            out.append(ProcessedRow(RowKind.PROSE, cells))
    return out


def _process_internet_warranty_only(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    keep = False
    for row in rows:
        joined = _joined(row)
        if re.search(r"warranty\s*&\s*wood specs", joined, re.I):
            keep = True
            out.append(ProcessedRow(RowKind.SUBHEAD, ["Warranty & Wood Specs"]))
            continue
        if not keep:
            continue
        if row_is_blank(row):
            out.append(ProcessedRow(RowKind.BLANK, []))
            continue
        cells = []
        for c in row:
            if c is None:
                continue
            t = _clean_text(_cell_str(c), multiplier)
            if t and not INTERNET_POLICY_RE.search(t):
                cells.append(t)
        if cells:
            out.append(ProcessedRow(RowKind.PROSE, cells))
    return out


def _process_pl_print(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    current_product = ""
    current_style = ""
    header_row: list | None = None
    pending_upholstery: dict[int, Any] = {}
    started_product = False

    def emit_header() -> None:
        if header_row is None or not current_style:
            return
        cells = _header_cells(header_row, current_style, multiplier)
        if any(cells[2:]):
            out.append(ProcessedRow(RowKind.WIDE, cells))

    for raw in rows:
        row = _pad(raw)
        if row_is_blank(row):
            continue
        if _is_style_header_row(row):
            current_style = _clean_text(_cell_str(row[0]), multiplier) or _strip_dashes(
                _cell_str(row[0])
            )
            header_row = row
            current_product = ""
            pending_upholstery = {}
            started_product = False
            continue
        if _is_special_notes_row(row):
            note = _special_notes_text(row, multiplier)
            if note:
                out.append(ProcessedRow(RowKind.PROSE, [f"Special Notes: {note}"]))
            current_product = ""
            pending_upholstery = {}
            started_product = False
            continue
        if _cell_str(row[0]) and not _is_pl_data_row(row) and _cell_str(row[1]) != "Unf":
            current_product = _cell_str(row[0])
        if _cell_str(row[1]) == "Unf":
            if _cell_str(row[0]):
                current_product = _cell_str(row[0])
            pending_upholstery = _upholstery_from_unf(row)
            started_product = False
            continue
        if _is_pl_data_row(row):
            finished = _finished_row(
                row,
                product=current_product,
                upholstery=pending_upholstery,
                multiplier=multiplier,
            )
            if finished is None:
                continue
            if not started_product:
                emit_header()
                started_product = True
            out.append(ProcessedRow(RowKind.WIDE, finished))
    return out


def process_fn_chairs_workbook(
    path: Path,
    *,
    builder_name: str,
    multiplier: float,
) -> list[ProcessedRow]:
    del builder_name
    xlsx = _resolve_workbook(path)
    if not xlsx:
        raise FileNotFoundError(f"FN Chairs workbook not found in {path}")
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    processed: list[ProcessedRow] = []

    for name in wb.sheetnames:
        ws = wb[name]
        if ws.sheet_state != "visible":
            continue
        if name in SKIP_SHEETS or name.startswith(SKIP_SHEET_PREFIX):
            continue

        rows = [list(r) for r in ws.iter_rows(values_only=True)]

        if name == "Cover Page":
            processed.extend(_process_cover(rows, multiplier))
            continue
        if name == "Retired Designs":
            processed.append(ProcessedRow(RowKind.SUBHEAD, ["Retired & New Designs"]))
            processed.extend(_process_notes_sheet(rows, multiplier))
            continue
        if name == "Price List Notes":
            processed.append(ProcessedRow(RowKind.SUBHEAD, ["Price List Notes"]))
            processed.extend(_process_notes_sheet(rows, multiplier, drop_head=3))
            continue
        if name == "Internet Policy - Warranty":
            processed.extend(_process_internet_warranty_only(rows, multiplier))
            continue
        if name == "PL Print":
            processed.append(ProcessedRow(RowKind.SUBHEAD, ["Prices by style"]))
            processed.extend(_process_pl_print(rows, multiplier))

    wb.close()
    return collapse_blank_rows(processed)


def write_fn_chairs_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = BUILDER,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(builder_name),
    )


def fn_chairs_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for c in pr.cells:
            s = str(c)
            bad.extend(forbidden_phrases(s))
            if INTERNET_POLICY_RE.search(s):
                bad.append(s)
            if FORBIDDEN_PDF_RE.search(s) or CALL_FOR_RE.search(s) or ADDRESS_RE.search(s):
                bad.append(s)
            if DASH_RE.search(s) or "—" in s or "–" in s or "--" in s:
                bad.append(s)
            if re.search(r"\$\d[\d,]*\.\d", s):
                bad.append(s)
    return bad
