"""Missing-Price Batch 4 retail books.

Rebuilds Oakland Wood, Curveside Wood Products, and Country Side
Rustic Log Furniture from staged 2026 workbooks.

Retail is Decimal ceil(amount x 2.7) once, in whole dollars.
Percent adders stay percentages. Unfinished columns and notes
are omitted. Source workbooks stay outside git.
"""

from __future__ import annotations

import argparse
import re
from contextlib import contextmanager
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Iterable, Iterator

import openpyxl

from scripts.builders_data import upsert_builder
from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows

try:
    import xlrd
except ImportError:  # pragma: no cover
    xlrd = None

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-25"
PENDING_NOTE = "price pending vendor confirmation."
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/missing-price-batch-4")

OAKLAND_TABLE = SOURCE_ROOT / "OW_2026_Table_Pricelist_1026.xlsx"
OAKLAND_CHAIR = SOURCE_ROOT / "OW_2026_Finished_Chair_Pricelist_1126.xlsx"
CURVESIDE_WORKBOOK = SOURCE_ROOT / "CSWP_2026_Pricelist_1026.xls"
COUNTRY_SIDE_WORKBOOK = SOURCE_ROOT / "2026-Wholesale-Price-List-with-Markup-Calculator.xlsx"

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "oakland",
        "name": "Oakland Wood",
        "pdf": "sheets/Oakland_Wood.pdf",
        "title": "Oakland Wood Retail Price List",
        "subtitle": "Effective January 1, 2027.",
        "price_list_date": "2027-01-01",
    },
    {
        "key": "curveside",
        "name": "Curveside Wood Products",
        "pdf": "sheets/Curveside_Wood_Products.pdf",
        "title": "Curveside Wood Products Retail Price List",
        "subtitle": "Effective October 1, 2026.",
        "price_list_date": "2026-10-01",
    },
    {
        "key": "countryside",
        "name": "Country Side Rustic Log Furniture",
        "pdf": "sheets/Country_Side_Rustic_Log_Furniture.pdf",
        "title": "Country Side Rustic Log Furniture Retail Price List",
        "subtitle": "Effective September 15, 2026.",
        "price_list_date": "2026-09-15",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}

_DASH_CHARS = ("\u2010", "\u2011", "\u2012", "\u2013", "\u2014", "\u2015", "\u2212")
_FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealers?\b|\bcosts?\b|markup|multiplier|\bnet\s*30\b|\bnet\s+price\b|"
    r"discontinued|approx|call\s+for|contact\s+us|\bcontact\b|password|suggested|"
    r"unfinished|quick\s*ship|#n/a|#ref!|#value!|\bfax\b",
    re.I,
)
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|portal|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"shipshewana|millersburg|twp rd|camargo|quarryville|middlebury|"
    r"fredericksburg|ibyfax|"
    r"unfinished|\bunf\b|approx|quick\s*ship|markup|"
    r"call for|contact us|please contact|please call|fax for|"
    r"contact your|return to top|catalog page|contents of price list|"
    r"prices subject to change|download|excel price|"
    r"internet stores|finance charg|visa, mastercard|"
    r"page \d+$|page \d+ &\s*\d+|in catalog|"
    r"supplied scans|source sheet|source price|"
    r"discount is available|paid within|paid at pickup|"
    r"enter your|your name|your address|your website|"
    r"preferred markup|additional markup"
    r")",
    re.I,
)
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)
_ERROR_RE = re.compile(r"^#(?:n/a|ref!|value!|div/0!|name\?|null!|num!)$", re.I)
_NA_RE = re.compile(r"^(?:n/?a|na|none|-|x|-----)$", re.I)
_ITEM_RE = re.compile(
    r"^(?:#)?(?:[A-Z]{1,6}-?)?\d[\w./+\-]*$|^\d+[A-Z]{0,4}$|^[A-Z]{2,}\d",
    re.I,
)
_HEADER_RE = re.compile(r"^(?:item\s*#?|sku|model\s*#)$", re.I)
_SKIP_SHEETS = {
    "markup",
    "cover",
    "index",
    "seating guide",
    "quick ship",
}
_WOOD_SKIP = re.compile(r"unfinished|subtract|finish(?:ed|ing)?\s*charge", re.I)
_CONTACT_RE = re.compile(
    r"(?:"
    r"camargo|quarryville|middlebury|fredericksburg|"
    r"countryside rustic|aspen wood furniture|cedar wood furniture|"
    r"walnut and aspen|old barn wood|wormy maple wood|"
    r"hickory furniture|specialty wood|"
    r"p:\s*\d|f:\s*\d"
    r")",
    re.I,
)


def retail_ceil(amount: Decimal | int | float | str) -> int:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    return int((value * MULTIPLIER).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str) -> str:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    priced = retail_ceil(abs(value))
    if value < 0:
        return f"-${priced:,}"
    return f"${priced:,}"


def format_percent(value: Decimal | int | float | str) -> str:
    number = Decimal(str(value))
    if abs(number) <= 1:
        number *= Decimal("100")
    if number == number.to_integral_value():
        text = str(int(number))
    else:
        text = format(number.normalize(), "f").rstrip("0").rstrip(".")
    return f"{text}%"


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    elif isinstance(value, int):
        text = str(value)
    else:
        text = str(value)
    text = text.replace("\r", " ").replace("\n", " ").replace("\xa0", " ")
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", ", ")
    text = text.replace("”", '"').replace("“", '"').replace("’", "'").replace("‘", "'")
    text = text.replace("½", " 1/2").replace("¼", " 1/4").replace("¾", " 3/4")
    text = text.replace("⅛", " 1/8").replace("⅜", " 3/8").replace("⅝", " 5/8")
    text = text.replace("⅞", " 7/8").replace("⁄", "/").replace("°", " degrees")
    text = text.replace("·", ", ").replace("•", ", ").replace("×", "x")
    text = re.sub(r"[.…·]{2,}", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" .")
    return text


def _is_number(value: Any) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float, Decimal)):
        return True
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text or _ERROR_RE.match(text) or _NA_RE.match(text):
        return False
    try:
        Decimal(text)
        return True
    except Exception:
        return False


def _as_decimal(value: Any) -> Decimal | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip()
    if not text or _ERROR_RE.match(text) or _NA_RE.match(text):
        return None
    text = text.replace(",", "").replace("$", "")
    try:
        return Decimal(text)
    except Exception:
        return None


def _item_text(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return _clean_text(value)


def _skip_note(text: str) -> bool:
    if not text:
        return True
    if _SKIP_NOTE_RE.search(text) or _FORBIDDEN_RE.search(text):
        return True
    if _PHONE_RE.search(text) or _EMAIL_RE.search(text):
        return True
    if _CONTACT_RE.search(text):
        return True
    return False


def _rewrite_note(text: str) -> str:
    text = _clean_text(text)
    text = re.sub(r"\bapprox\.?\b", "", text, flags=re.I)
    text = re.sub(r"\bquick\s*ship\b", "", text, flags=re.I)
    text = re.sub(r"\badd to cost\b", "add", text, flags=re.I)
    text = re.sub(r"\bsame cost\b", "same price", text, flags=re.I)
    text = re.sub(r"\bcost\b", "price", text, flags=re.I)
    text = re.sub(r"\bfinishing cost\b", "finishing", text, flags=re.I)
    text = re.sub(r"call for pricing\.?", "priced separately.", text, flags=re.I)
    text = re.sub(r"please call or email[^.]*\.?", "custom sizes are priced separately.", text, flags=re.I)
    text = re.sub(r"\s*/\s*fax\b", "", text, flags=re.I)
    text = re.sub(r"\bfax\b", "", text, flags=re.I)
    text = re.sub(r"\bwholesale\b", "", text, flags=re.I)
    text = re.sub(r"prices shown are for unfinished;?\s*", "", text, flags=re.I)
    text = re.sub(r"deduct\s+\d+%\s+for unfinished[^.]*", "", text, flags=re.I)
    text = re.sub(r"\bunfinished\b", "", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip(" .,")
    return text


def _convert_money_in_text(text: str) -> str:
    def money(match: re.Match[str]) -> str:
        return format_retail(Decimal(match.group(1).replace(",", "")))

    text = re.sub(r"\$\s*([\d,]+(?:\.\d+)?)", money, text)
    text = re.sub(
        r"\bAdd\s+(\d+(?:\.\d+)?)(?!\s*%)(?!\s+[A-Za-z])\b",
        lambda m: f"Add {format_retail(Decimal(m.group(1)))}",
        text,
        flags=re.I,
    )
    text = re.sub(
        r"\bDeduct\s+(\d+(?:\.\d+)?)(?!\s*%)\b",
        lambda m: f"Deduct {format_retail(Decimal(m.group(1)))}",
        text,
        flags=re.I,
    )
    return text.replace(".00", "")


def _price_cell(value: Any, *, zero_as_blank: bool = True) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        text = _clean_text(value)
        if not text or _ERROR_RE.match(text) or _NA_RE.match(text):
            return ""
        if text.casefold() in {"n/c", "nc", "no charge", "no upcharge", "same price", "free"}:
            return "FREE" if text.casefold() == "free" else "N/C"
        pct = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
        if pct and "%" in text:
            return f"{pct.group(1)}%"
        if "more than" in text.casefold() or text.casefold().startswith("add"):
            return _convert_money_in_text(_rewrite_note(text))
        money = re.search(r"\$?\s*(\d+(?:\.\d+)?)", text)
        if money and ("$" in text or _is_number(text)):
            return format_retail(Decimal(money.group(1)))
        return ""
    number = _as_decimal(value)
    if number is None:
        return ""
    if number == 0:
        return "" if zero_as_blank else "N/C"
    if Decimal("0") < abs(number) < 1:
        return format_percent(number)
    return format_retail(number)


def _blank_row_outliers(prices: list[str], label: str) -> tuple[list[str], list[str]]:
    values: list[Decimal | None] = []
    for cell in prices:
        if isinstance(cell, str) and cell.startswith("$"):
            values.append(Decimal(cell[1:].replace(",", "")))
        else:
            values.append(None)
    pending: list[str] = []
    out = list(prices)
    for idx, value in enumerate(values):
        if value is None:
            continue
        neighbors = [other for j, other in enumerate(values) if j != idx and other is not None]
        if len(neighbors) < 1:
            continue
        if all(value > 3 * n or n > 3 * value for n in neighbors):
            out[idx] = ""
            pending.append(f"{label}: {PENDING_NOTE}")
    return out, pending


def forbidden_text(rows: Iterable[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for row in rows:
        for cell in row.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text) or re.search(r"net\s*30", text, re.I):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if _PHONE_RE.search(text) or _EMAIL_RE.search(text):
                bad.append(text)
            if re.search(r"\$[\d,]+\.\d{2}", text) or ".00" in text:
                bad.append(text)
    return bad


def _title_rows(spec: dict[str, str]) -> list[ProcessedRow]:
    return [
        ProcessedRow(RowKind.TITLE, [spec["title"]]),
        ProcessedRow(RowKind.PROSE, [spec["subtitle"]]),
    ]


def pdf_build_options(title: str) -> dict[str, Any]:
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": title,
        "invariant": True,
        "all_landscape": True,
        "compact_first_page": True,
        "size_by_longest_line": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
        "percent_cells_are_values": True,
    }


_FREE_OR_NC_RE = re.compile(r"^(?:free|n/?[ac])$", re.I)


@contextmanager
def _free_rows_stay_data() -> Iterator[None]:
    """Keep FREE and N/C option rows as data.

    The pinned table layout treats a 3-cell row with no dollar or percent
    token as a column header. OPT-LD | Light Distressed | FREE matches that
    test, so the real Item | Description | Add header is flushed as an
    empty table and OPT-LD is painted as the dark header. Rewriting those
    tokens to a price-like placeholder only during header detection keeps
    the customer-facing cell as FREE.
    """
    from scripts import pdf_table_layout as table_layout

    original = table_layout._row_looks_like_header

    def _looks_like_header(row, **kwargs):
        adjusted = [
            "quote" if _FREE_OR_NC_RE.fullmatch(str(cell or "").strip()) else cell
            for cell in row
        ]
        return original(adjusted, **kwargs)

    table_layout._row_looks_like_header = _looks_like_header
    try:
        yield
    finally:
        table_layout._row_looks_like_header = original


def write_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    builder_name: str,
    title: str,
    updated: str = UPDATED,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    with _free_rows_stay_data():
        return build_retail_pdf_processed(
            rows,
            builder_name=builder_name,
            updated=updated,
            output_path=output_path,
            **pdf_build_options(title),
        )


def _sheet_matrix(ws, *, max_col: int | None = None) -> list[list[Any]]:
    last_row = 0
    last_col = 1
    rows: list[list[Any]] = []
    for values in ws.iter_rows(max_col=max_col, values_only=True):
        row = list(values)
        rows.append(row)
        if any(v not in (None, "") for v in row):
            last_row = len(rows)
            for c, v in enumerate(row, start=1):
                if v not in (None, ""):
                    last_col = max(last_col, c)
    if last_row == 0:
        return []
    return [row[:last_col] for row in rows[:last_row]]


def _xls_matrix(path: Path, sheet: str) -> list[list[Any]]:
    if xlrd is None:
        raise RuntimeError("xlrd is required to read .xls workbooks")
    book = xlrd.open_workbook(str(path), formatting_info=False)
    sh = book.sheet_by_name(sheet)
    rows: list[list[Any]] = []
    for r in range(sh.nrows):
        values = []
        for c in range(sh.ncols):
            value = sh.cell_value(r, c)
            values.append(None if value == "" else value)
        rows.append(values)
    return rows


def _cell(row: list[Any], col_1based: int) -> Any:
    idx = col_1based - 1
    if idx < 0 or idx >= len(row):
        return None
    return row[idx]


def _customer_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    if text.startswith("$") or text.endswith("%") or text in {"N/C", "FREE", ""}:
        return text
    if _NA_RE.match(text):
        return ""
    return _rewrite_note(text)


def _row_join(row: list[Any]) -> str:
    return _clean_text(" ".join(_clean_text(v) for v in row if v not in (None, "")))


def _looks_item(value: Any) -> bool:
    text = _item_text(value)
    if not text or _HEADER_RE.match(text):
        return False
    if text.casefold() in {"notes", "notes:", "options", "option"}:
        return False
    compact = text.replace(" ", "")
    if _ITEM_RE.match(compact) or re.match(r"^#?\d", text):
        return True
    return bool(re.fullmatch(r"[A-Z]{2,}[A-Z0-9\-]*", compact))


def _has_price_token(cells: Iterable[Any]) -> bool:
    return any(
        str(c).startswith("$") or str(c).endswith("%") or str(c) in {"N/C", "FREE"}
        for c in cells
    )


class _Table:
    def __init__(self, rows: list[ProcessedRow]) -> None:
        self.rows = rows
        self.header: list[str] | None = None
        self.open = False
        self.pending: list[str] = []

    def section(self, title: str) -> None:
        self.close()
        self.header = None
        text = _rewrite_note(title)
        text = _convert_money_in_text(text)
        text = _rewrite_note(text)
        if text and not _skip_note(text) and not _FORBIDDEN_RE.search(text):
            self.rows.append(ProcessedRow(RowKind.SECTION, [text]))

    def subhead(self, title: str) -> None:
        self.flush_pending()
        self.open = False
        text = _rewrite_note(title)
        text = _convert_money_in_text(text)
        text = _rewrite_note(text)
        if text and not _skip_note(text) and not _FORBIDDEN_RE.search(text):
            self.rows.append(ProcessedRow(RowKind.SUBHEAD, [text]))

    def set_header(self, header: list[str]) -> None:
        cleaned = [_clean_text(h) or "Price" for h in header]
        if cleaned != self.header:
            self.open = False
        self.header = cleaned

    def add(self, cells: list[str], label: str, *, outlier_cols: list[int] | None = None) -> None:
        if not self.header:
            raise RuntimeError(f"table header missing for {label}")
        cells = [_customer_cell(c) for c in cells]
        while len(cells) < len(self.header):
            cells.append("")
        cells = cells[: len(self.header)]
        cols = outlier_cols if outlier_cols is not None else [
            i
            for i, cell in enumerate(cells)
            if re.fullmatch(r"-?\$[\d,]+", str(cell) or "")
        ]
        checked, pending = _blank_row_outliers([cells[i] for i in cols], label)
        for i, col in enumerate(cols):
            cells[col] = checked[i]
        self.pending.extend(dict.fromkeys(pending))
        if not _has_price_token(cells):
            return
        if not self.open:
            self.rows.append(ProcessedRow(RowKind.WIDE, list(self.header)))
            self.open = True
        self.rows.append(ProcessedRow(RowKind.WIDE, cells))

    def note(self, text: str) -> None:
        text = _rewrite_note(text)
        if not text or _skip_note(text):
            return
        text = _convert_money_in_text(text)
        text = _rewrite_note(text)
        if not text or _skip_note(text) or _FORBIDDEN_RE.search(text):
            return
        self.flush_pending()
        self.open = False
        self.rows.append(ProcessedRow(RowKind.PROSE, [text]))

    def flush_pending(self) -> None:
        notes = list(self.pending)
        self.pending = []
        for note in notes:
            self.open = False
            self.rows.append(ProcessedRow(RowKind.PROSE, [note]))

    def close(self) -> None:
        self.flush_pending()
        self.open = False


def _finish_rows(rows: list[ProcessedRow], label: str) -> list[ProcessedRow]:
    rows = collapse_blank_rows(rows)
    bad = forbidden_text(rows)
    if bad:
        raise ValueError(f"{label} retail rows contain forbidden wording: " + "; ".join(bad[:12]))
    return rows


def _left_width(matrix: list[list[Any]]) -> int:
    for row in matrix[:6]:
        hits = [
            idx
            for idx, value in enumerate(row)
            if _HEADER_RE.match(_clean_text(value))
        ]
        if len(hits) >= 2:
            return hits[1]
        labels = [_clean_text(v).casefold() for v in row]
        if labels.count("item #") >= 2:
            return labels.index("item #", 1)
        if labels.count("sku") >= 2:
            return labels.index("sku", 1)
    width = max((len(row) for row in matrix), default=0)
    return width


def _header_indexes(row: list[Any]) -> list[int]:
    return [idx for idx, value in enumerate(row) if _HEADER_RE.match(_clean_text(value))]


def _is_header_row(row: list[Any]) -> bool:
    texts = [_clean_text(v) for v in row]
    return any(_HEADER_RE.match(text) for text in texts if text)


def _price_columns(header: list[Any], sample_rows: list[list[Any]]) -> list[int]:
    cols: list[int] = []
    for idx, value in enumerate(header):
        label = _clean_text(value)
        if not label:
            # Keep a blank header only when later rows put prices there.
            if any(_is_number(_cell(row, idx + 1)) for row in sample_rows[:12]):
                cols.append(idx)
            continue
        if _HEADER_RE.match(label) or label.casefold() in {
            "description",
            "dimensions",
            "dimension",
            "overall size",
            "seats",
            "features",
        }:
            continue
        if _WOOD_SKIP.search(label):
            continue
        if any(_is_number(_cell(row, idx + 1)) for row in sample_rows[:12]):
            cols.append(idx)
    if cols:
        return cols
    for idx in range(len(header)):
        if any(_is_number(_cell(row, idx + 1)) and (_as_decimal(_cell(row, idx + 1)) or 0) > 0 for row in sample_rows):
            cols.append(idx)
    return cols


def _wood_labels(header: list[Any], cols: list[int]) -> list[str]:
    labels: list[str] = []
    for idx in cols:
        label = _clean_text(_cell(header, idx + 1))
        labels.append(label or "Price")
    return labels


def _oakland_skip_text(text: str) -> bool:
    low = text.casefold()
    if not text:
        return True
    if low in {"options", "finished price list", "see options on page 1", "sheet 31"}:
        return True
    if "see options on page" in low:
        return True
    if "fredericksburg" in low or "township road" in low or "twp" in low:
        return True
    if _skip_note(text):
        return True
    return False


def _emit_oakland_grid(
    matrix: list[list[Any]],
    table: _Table,
    *,
    default_section: str,
    two_up: bool = False,
    table_sheet: bool = False,
) -> None:
    width = _left_width(matrix) if two_up else max((len(row) for row in matrix), default=0)
    clipped = [list(row[:width]) for row in matrix]
    table.section(default_section)
    header_ready = False
    price_cols: list[int] = []
    item_col = 0
    size_col: int | None = None
    desc_col = 1

    for raw in clipped:
        joined = _row_join(raw)
        if not joined:
            continue
        if _is_header_row(raw):
            item_hits = _header_indexes(raw)
            item_col = item_hits[0] if item_hits else 0
            desc_col = item_col + 1
            size_col = None
            if table_sheet:
                size_col = item_col + 1
                desc_col = item_col + 2
            sample_start = clipped.index(raw) + 1
            price_cols = _price_columns(raw, clipped[sample_start : sample_start + 16])
            labels = _wood_labels(raw, price_cols)
            family = _clean_text(_cell(raw, desc_col + 1 if not table_sheet else size_col + 1))
            if table_sheet:
                family = _clean_text(_cell(raw, item_col + 2))
            prefix = ["Item", "Description"]
            table.set_header([*prefix, *labels])
            if family and family.casefold() not in {"description"}:
                table.subhead(family)
            header_ready = True
            continue

        item = _item_text(_cell(raw, item_col + 1))
        prices_raw = [_cell(raw, col + 1) for col in price_cols] if price_cols else []
        has_price = any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in prices_raw)

        if header_ready and _looks_item(item) and has_price:
            if table_sheet:
                size = _clean_text(_cell(raw, (size_col or 1) + 1))
                detail = _clean_text(_cell(raw, desc_col + 1))
                desc = ", ".join(part for part in (size, detail) if part)
            else:
                desc = _clean_text(_cell(raw, desc_col + 1))
            table.add([item, desc, *[_price_cell(v) for v in prices_raw]], f"{item} {desc}")
            continue

        if header_ready and has_price and not _looks_item(item):
            label = _clean_text(_cell(raw, item_col + 1) or _cell(raw, desc_col + 1) or joined)
            prices = [_price_cell(v) for v in prices_raw]
            bits = [p for p in prices if p]
            if bits:
                table.note(f"{label}: {', '.join(bits)}")
            continue

        if _oakland_skip_text(joined):
            continue
        text = joined
        if re.search(r"collection|chairs?|tables?|stools?|upholstered", text, re.I) and len(text) < 80:
            table.subhead(text)
        else:
            table.note(text)


# --- Oakland Wood -----------------------------------------------------------

def _parse_oakland_option_notes(matrix: list[list[Any]], table: _Table, title: str) -> None:
    table.section(title)
    for raw in matrix:
        text = _row_join(raw[:1] if raw else [])
        if not text:
            text = _row_join(raw)
        if not text or text.casefold() in {"options", title.casefold()}:
            continue
        table.note(text)


def _parse_oakland_table_options(path: Path, table: _Table) -> None:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        matrix = _sheet_matrix(wb["Options"])
    finally:
        wb.close()

    table.section("Standard Table Features")
    in_features = True
    current = "Table Options"
    table.set_header(["Item", "Description", "Add"])
    started_options = False
    for raw in matrix:
        code = _item_text(_cell(raw, 1))
        desc = _clean_text(_cell(raw, 2))
        amount = _cell(raw, 8)
        joined = _row_join(raw)
        if not joined:
            continue
        if joined.casefold() == "standard table features":
            in_features = True
            continue
        if joined.casefold() in {"table options", "chair options"}:
            in_features = False
            current = joined.title() if joined.casefold() != "table options" else "Table Options"
            if joined.casefold() == "chair options":
                current = "Chair Options"
            table.section(current)
            table.set_header(["Item", "Description", "Add"])
            started_options = True
            continue
        if in_features:
            table.note(joined)
            continue
        if code and desc and (amount not in (None, "") or code.startswith(("OPT-", "CHO-"))):
            if isinstance(amount, str) and _clean_text(amount).casefold() == "free":
                priced = "FREE"
            elif code == "OPT-LD":
                priced = "FREE"
            else:
                priced = _price_cell(amount, zero_as_blank=False)
            if not started_options:
                table.section("Table Options")
                table.set_header(["Item", "Description", "Add"])
                started_options = True
            table.add([code, desc, priced], f"{code} {desc}", outlier_cols=[])
            continue
        if joined.casefold() in {"wood", "rough sawn", "upholstery", "hardware", "finish", "swivel"}:
            table.subhead(joined)
            table.set_header(["Item", "Description", "Add"])
            continue
        if "supplied scans" in joined.casefold() or "source sheet" in joined.casefold():
            continue
        table.note(joined)


def parse_oakland_workbooks(
    table_path: Path = OAKLAND_TABLE,
    chair_path: Path = OAKLAND_CHAIR,
) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["oakland"]
    rows = _title_rows(spec)
    table = _Table(rows)

    chair_wb = openpyxl.load_workbook(chair_path, data_only=True, read_only=True)
    try:
        chair_sheets = {name: _sheet_matrix(chair_wb[name]) for name in chair_wb.sheetnames}
    finally:
        chair_wb.close()

    if "Options" in chair_sheets:
        _parse_oakland_option_notes(chair_sheets["Options"], table, "Chair Options")

    for name, matrix in chair_sheets.items():
        key = name.strip().casefold()
        if key in _SKIP_SHEETS or key == "options":
            continue
        if not matrix:
            continue
        title = ""
        for raw in matrix[:4]:
            text = _clean_text(_cell(raw, 1))
            if (
                text
                and not _HEADER_RE.match(text)
                and not _looks_item(text)
                and not text.casefold().startswith("notes")
                and "see options" not in text.casefold()
            ):
                title = text
                break
        if (title or name).strip().casefold() == "sheet 31":
            continue
        _emit_oakland_grid(matrix, table, default_section=title or name.strip(), two_up=True)

    _parse_oakland_table_options(table_path, table)

    table_wb = openpyxl.load_workbook(table_path, data_only=True, read_only=True)
    try:
        table_sheets = {name: _sheet_matrix(table_wb[name]) for name in table_wb.sheetnames}
    finally:
        table_wb.close()

    for name, matrix in table_sheets.items():
        key = name.strip().casefold()
        if key in _SKIP_SHEETS or key in {"master", "options"}:
            continue
        if not matrix:
            continue
        _emit_oakland_grid(
            matrix,
            table,
            default_section=f"{name.strip()} Collection",
            two_up=False,
            table_sheet=True,
        )

    table.close()
    return _finish_rows(rows, "Oakland Wood")


# --- Curveside Wood Products ------------------------------------------------

_CS_FINISHED_LABELS = [
    "Red Oak, Brown Maple, Rustic Red Oak, Wormy Maple, Rough Sawn Maple, Rustic and Sap Cherry",
    "Hickory, Rustic Hickory, Hard Maple, Cherry, Rustic Walnut, Rustic QSWO",
    "Grey Elm, QSWO",
]


_CS_HEADER_FRAGMENT_RE = re.compile(
    r"^(?:"
    r"unfinished prices|finished prices|"
    r"red oak,?|brown maple,?|rustic red oak,?|wormy maple,?|"
    r"rough sawn maple,?|rustic & sap cherry|"
    r"hickory,?|rustic hickory,?|hard maple,?|cherry,?|"
    r"rustic walnut,?|rustic qswo|grey elm,?|qswo|"
    r"item #|description|options|model #"
    r")$",
    re.I,
)


def _cs_finished_or_option_prices(raw: list[Any]) -> list[Any]:
    finished = [_cell(raw, c) for c in (7, 8, 9)]
    if any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in finished):
        return finished
    unfinished = [_cell(raw, c) for c in (4, 5, 6)]
    if any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in unfinished):
        return unfinished
    only = _cell(raw, 4)
    if _is_number(only) and (_as_decimal(only) or 0) != 0:
        return [only, only, only]
    return ["", "", ""]


def _cs_option_label(raw: list[Any]) -> str:
    for col in (3, 2, 1):
        text = _clean_text(_cell(raw, col))
        if text and not _CS_HEADER_FRAGMENT_RE.match(text):
            return text.replace("Phone Charger", "Charger")
    return ""


def parse_curveside_workbook(path: Path = CURVESIDE_WORKBOOK) -> list[ProcessedRow]:
    matrix = _xls_matrix(path, "Wholesale")
    spec = _BUILDER_BY_KEY["curveside"]
    rows = _title_rows(spec)
    table = _Table(rows)
    table.note("For Walnut, add 50% to the QSWO price.")
    table.note("Fireplace inserts are included in the furniture price.")

    skip_quick = False
    in_inserts = False
    section = "Catalog"
    for raw in matrix:
        joined = _row_join(raw)
        first = _clean_text(_cell(raw, 1))
        if not joined:
            continue
        low = joined.casefold()
        if "quick ship" in low:
            skip_quick = True
            continue
        if skip_quick:
            if "finished prices" in low or "unfinished prices" in low:
                skip_quick = False
            continue
        if any(
            token in low
            for token in (
                "middlebury",
                "825-3263",
                "ibyfax",
                "wholesale price",
                "digital product",
                "prices subject to change",
                "pricing effective",
                "companyartwork",
                "for walnut",
            )
        ):
            continue
        if _CS_HEADER_FRAGMENT_RE.match(joined) or all(
            _CS_HEADER_FRAGMENT_RE.match(_clean_text(v) or "x")
            for v in raw
            if _clean_text(v)
        ):
            if first.casefold() == "options":
                section = "Fireplace Options"
                table.section(section)
                table.set_header(["Option", *_CS_FINISHED_LABELS])
            elif first.casefold() in {"item #", "item"}:
                table.section(section if section != "Catalog" else "Furniture")
                table.set_header(["Item", "Description", *_CS_FINISHED_LABELS])
            continue
        if "fireplace insert only" in low:
            in_inserts = True
            table.section("Fireplace Inserts")
            table.set_header(["Model", "Dimensions", "Features", "Price"])
            continue
        if in_inserts:
            if first.upper().startswith("XHD"):
                table.set_header(["Model", "Dimensions", "Features", "Price"])
                table.add(
                    [
                        first,
                        _clean_text(_cell(raw, 2)),
                        _clean_text(_cell(raw, 4)),
                        _price_cell(_cell(raw, 9)),
                    ],
                    first,
                )
                continue
            if (
                first.casefold() in {"model #", "model"}
                or "dimplex" in low
                or "buying inserts" in low
            ):
                continue
            in_inserts = False
            in_inserts = False
        if "secretary desk options" in low:
            section = "Secretary Desk Options"
            table.section(section)
            table.set_header(["Option", *_CS_FINISHED_LABELS])
            continue

        finished = [_cell(raw, c) for c in (7, 8, 9)]
        has_finished = any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in finished)
        option_prices = _cs_finished_or_option_prices(raw)
        has_option = any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in option_prices)

        if _looks_item(first) and has_finished:
            next_section = section
            if first.startswith(("BYWC", "MONWC", "JEF-WB")):
                next_section = "Wine Cabinets"
            elif "KI-" in first or first.startswith(("SOKI", "SOD-")):
                next_section = "Kitchen Islands"
            elif "SD-" in first:
                next_section = "Secretary Desks"
            elif "FP" in first:
                next_section = "Fireplaces"
            if next_section != section or not table.header or table.header[0] != "Item":
                section = next_section
                table.section(section)
                table.set_header(["Item", "Description", *_CS_FINISHED_LABELS])
            table.add(
                [first, _clean_text(_cell(raw, 2)), *[_price_cell(v) for v in finished]],
                first,
            )
            continue

        label = _cs_option_label(raw)
        if has_option and label and not _looks_item(first):
            if not table.header or table.header[0] != "Option":
                table.set_header(["Option", *_CS_FINISHED_LABELS])
            table.add([label, *[_price_cell(v) for v in option_prices]], label)
            continue

        note = joined.replace("Phone Charger", "Charger")
        note = re.sub(r"\s+0$", "", note)
        if note and not _skip_note(note) and "dimplex" not in note.casefold() and "model #" not in note.casefold():
            table.note(note)

    table.close()
    return _finish_rows(rows, "Curveside Wood Products")


# --- Country Side Rustic Log Furniture --------------------------------------

def _cs_skip_row(joined: str) -> bool:
    low = joined.casefold()
    if not joined:
        return True
    if _CONTACT_RE.search(joined) or _PHONE_RE.search(joined) or _EMAIL_RE.search(joined):
        return True
    if "wholesale price list" in low or low.endswith("collection"):
        return False
    if re.search(r"page\s+\d+", low) and "catalog" in low:
        return True
    if "effective september" in low:
        return True
    if "discount is available" in low:
        return True
    return False


def _cs_header_labels(row: list[Any]) -> tuple[int, int, list[int], list[str]]:
    item_col = next(
        (idx for idx, value in enumerate(row) if _HEADER_RE.match(_clean_text(value))),
        1,
    )
    desc_col = item_col + 1
    price_cols: list[int] = []
    labels: list[str] = []
    for idx, value in enumerate(row):
        if idx <= desc_col:
            continue
        label = _clean_text(value)
        if not label:
            continue
        if _WOOD_SKIP.search(label):
            continue
        price_cols.append(idx)
        labels.append(label)
    return item_col, desc_col, price_cols, labels


def parse_countryside_workbook(path: Path = COUNTRY_SIDE_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        # Retail Prices already stores vendor-marked amounts (wholesale x 3).
        # Use Wholesale Prices and apply Foothills ceil(x 2.7) once.
        matrix = _sheet_matrix(wb["Wholesale Prices"], max_col=12)
        v2 = _sheet_matrix(wb["v2-RockyMountain-Wholesale"], max_col=8)
        retail = _sheet_matrix(wb["Retail Prices"], max_col=12)
    finally:
        wb.close()

    spec = _BUILDER_BY_KEY["countryside"]
    rows = _title_rows(spec)
    table = _Table(rows)

    # Confirm Retail Prices is wholesale x 3 so we never mark those cells up again.
    shared = 0
    ratio_ok = 0
    retail_by_item: dict[str, Decimal] = {}
    for raw in retail:
        item = _item_text(_cell(raw, 2))
        amount = _as_decimal(_cell(raw, 5))
        if item and amount is not None:
            retail_by_item[item] = amount
    for raw in matrix:
        item = _item_text(_cell(raw, 2))
        amount = _as_decimal(_cell(raw, 5))
        if item and amount and item in retail_by_item and amount != 0:
            shared += 1
            ratio = retail_by_item[item] / amount
            if abs(ratio - Decimal("3")) < Decimal("0.02"):
                ratio_ok += 1
    if shared and ratio_ok < shared * 0.8:
        raise ValueError("Country Side Retail Prices multiplier check failed")

    # v2 is an older Rocky Mountain sheet with unfinished columns. Keep it only
    # as a cross-check that item 314/315 on Wholesale Prices are pole lights,
    # not the v2 sunburst beds that reuse those numbers.
    v2_314 = next((_clean_text(_cell(raw, 2)) for raw in v2 if _item_text(_cell(raw, 1)) == "#314-A"), "")
    if v2_314 and "pole" in v2_314.casefold():
        raise ValueError("v2 item 314-A was expected to be a bed, not a pole light")

    item_col = 1
    desc_col = 2
    price_cols = [4]
    labels = ["Standard Price"]
    outdoor = False
    pending_section = "Rocky Mountain Collection"
    pending_group = ""
    lamp_header = False

    def stained(value: Any) -> str:
        number = _as_decimal(value)
        if number is None:
            return _price_cell(value)
        if outdoor:
            number = number * Decimal("1.25")
        return format_retail(number)

    for raw in matrix:
        joined = _row_join(raw)
        if not joined:
            continue
        item_here = _item_text(_cell(raw, 2))
        has_item = _looks_item(item_here)
        if _cs_skip_row(joined) and "item #" not in joined.casefold() and not has_item:
            continue
        low = joined.casefold()

        if any(_HEADER_RE.match(_clean_text(v)) for v in raw if v not in (None, "")):
            item_col, desc_col, price_cols, labels = _cs_header_labels(raw)
            if not price_cols:
                price_cols = [4]
                labels = ["Standard Price"]
            pending_group = _clean_text(_cell(raw, desc_col + 1))
            lamp_header = "lamp shade" in pending_group.casefold()
            table.set_header(["Item", "Description", *labels])
            if pending_group and pending_group.casefold() not in {"standard price"}:
                table.subhead(pending_group)
            continue

        if not has_item and (
            "collection" in low or re.search(r"price list", low) or low in {
                "living room",
                "black creek items",
                "outdoor furniture",
                "picture frames",
            }
        ):
            title = re.sub(r"wholesale price list", "", joined, flags=re.I)
            title = re.sub(r"\bprice list\b", "", title, flags=re.I)
            title = re.sub(r"^[,\s]+|[,\s]+$", "", _rewrite_note(title) or title)
            if title and "only available" not in title.casefold():
                pending_section = title
                outdoor = "outdoor" in joined.casefold() or "outdoor" in title.casefold()
                table.section(pending_section)
                if outdoor:
                    table.note("Outdoor furniture prices below are stained and already include the 25% stain add.")
            elif "only available" in low:
                table.note("Picture frames are available in the Rocky Mountain Collection.")
            continue

        item = _item_text(_cell(raw, item_col + 1))
        desc = _clean_text(_cell(raw, desc_col + 1))
        prices_raw = [_cell(raw, col + 1) for col in price_cols]
        has_price = any(_is_number(v) and (_as_decimal(v) or 0) != 0 for v in prices_raw)
        note_bits = [
            _clean_text(v)
            for v in raw
            if isinstance(v, str) and len(_clean_text(v)) > 40 and not _is_number(v)
        ]

        if "add 25% for stained" in low or "prices shown are for" in low:
            continue

        if item and has_price:
            if not table.header:
                table.set_header(["Item", "Description", *(labels or ["Price"])])
            table.add([item, desc, *[stained(v) for v in prices_raw]], f"{item} {desc}")
            for note in note_bits:
                rewritten = _rewrite_note(note)
                rewritten = re.sub(
                    r"deduct\s+\d+%\s+for\s*$",
                    "",
                    rewritten,
                    flags=re.I,
                ).strip(" .,")
                if "stained prices add 18%" in rewritten.casefold():
                    rewritten = re.sub(
                        r"For stained prices add 18%.*",
                        "Stained prices add 18%.",
                        rewritten,
                        flags=re.I,
                    )
                if rewritten:
                    table.note(f"{item} {desc}: {rewritten}")
            if item in {"314", "315"}:
                alias = {
                    "314": ("501-A", "Pole Light"),
                    "315": ("500-A", "Pole Light with Drawers and Magazine Rack"),
                }[item]
                table.add([alias[0], alias[1], *[stained(v) for v in prices_raw]], alias[0])
            if item in {"554", "555"}:
                alias = {
                    "555": ("490-A", "Hope Chest with Drawers"),
                    "554": ("491-A", "Hope Chest without Drawers"),
                }[item]
                table.add([alias[0], alias[1], *[stained(v) for v in prices_raw]], alias[0])
            continue

        if not item and has_price:
            label = desc or pending_group or "Price"
            if lamp_header:
                label = "Lamp Shades"
            if not table.header:
                table.set_header(["Item", "Description", *(labels or ["Price"])])
            table.add([label, "", *[stained(v) for v in prices_raw]], label)
            extra = _clean_text(_cell(raw, 7))
            if extra and not _is_number(extra):
                table.note(f"{label}: {extra}")
            continue

        if joined and not _skip_note(_rewrite_note(joined) or joined):
            rewritten = _rewrite_note(joined)
            if rewritten and "only available" not in rewritten.casefold():
                table.note(rewritten)
            elif "only available" in low:
                table.note("Picture frames are available in the Rocky Mountain Collection.")

    table.close()
    return _finish_rows(rows, "Country Side Rustic Log Furniture")


# --- build ------------------------------------------------------------------

def default_sources(key: str) -> list[Path]:
    if key == "oakland":
        return [OAKLAND_TABLE, OAKLAND_CHAIR]
    if key == "curveside":
        return [CURVESIDE_WORKBOOK]
    if key == "countryside":
        return [COUNTRY_SIDE_WORKBOOK]
    raise KeyError(key)


def parse_builder(key: str) -> list[ProcessedRow]:
    if key == "oakland":
        return parse_oakland_workbooks()
    if key == "curveside":
        return parse_curveside_workbook()
    if key == "countryside":
        return parse_countryside_workbook()
    raise KeyError(key)


def build_one(key: str, *, updated: str = UPDATED) -> tuple[int, int]:
    spec = _BUILDER_BY_KEY[key]
    rows = parse_builder(key)
    output = REPO_ROOT / spec["pdf"]
    pages = write_retail_pdf(
        rows,
        output,
        builder_name=spec["name"],
        title=spec["title"],
        updated=updated,
    )
    upsert_builder(
        spec["name"],
        spec["pdf"],
        updated,
        price_list_date=spec["price_list_date"],
    )
    priced = sum(
        1
        for row in rows
        if row.kind == RowKind.WIDE and any(str(c).startswith("$") for c in row.cells)
    )
    return pages, priced


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--builder", choices=[row["key"] for row in BUILDERS])
    parser.add_argument("--updated", default=UPDATED)
    args = parser.parse_args(argv)
    keys = [args.builder] if args.builder else [row["key"] for row in BUILDERS]
    for key in keys:
        pages, priced = build_one(key, updated=args.updated)
        print(f"{key}: pages={pages} priced_rows={priced}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
