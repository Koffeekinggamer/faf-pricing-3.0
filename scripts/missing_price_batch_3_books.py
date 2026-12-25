"""Missing-Price Batch 3 retail books.

Rebuilds Hilltop Hickory Furniture, Fireside Log, Nisley Cabinet LLC,
and J&M Woodworking from staged 2026 workbooks.

Retail is Decimal ceil(amount x 2.7) once, in whole dollars.
Percent adders stay percentages. Unfinished columns and notes
are omitted. Source workbooks stay outside git.
"""

from __future__ import annotations

import argparse
import re
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Iterable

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
SOURCE_ROOT = Path("/cursor/stores/bot/missing-price-batch-3")

HILLTOP_WORKBOOK = (
    SOURCE_ROOT
    / "hilltop-hickory-furniture"
    / "HHF_2026_Pricelist_0326-CompressedImages.xlsx"
)
FIRESIDE_WORKBOOK = SOURCE_ROOT / "fireside-log" / "FSLF_2026_Pricelist_0326.xls"
NISLEY_WORKBOOK = SOURCE_ROOT / "nisley-cabinets-llc" / "NC_2026-Pricelist_031626.xlsx"
NISLEY_TABLES = (
    SOURCE_ROOT / "nisley-cabinets-llc" / "NC_2026_Round_Table_Pricelist_1026.xls"
)
JM_WORKBOOK = SOURCE_ROOT / "jm-woodworking" / "JMW_2026_Pricelist_0426.xlsx"

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "hilltop",
        "name": "Hilltop Hickory Furniture",
        "pdf": "sheets/Hilltop_Hickory_Furniture.pdf",
        "title": "Hilltop Hickory Furniture Retail Price List",
        "subtitle": "Effective March 2026.",
        "price_list_date": "2026-03-01",
    },
    {
        "key": "fireside",
        "name": "Fireside Log",
        "pdf": "sheets/Fireside_Log.pdf",
        "title": "Fireside Log Retail Price List",
        "subtitle": "Effective March 11, 2026.",
        "price_list_date": "2026-03-11",
    },
    {
        "key": "nisley",
        "name": "Nisley Cabinet LLC",
        "pdf": "sheets/Nisley_Cabinet_LLC.pdf",
        "title": "Nisley Cabinet LLC Retail Price List",
        "subtitle": "Effective April 2026",
        "price_list_date": "2026-04-01",
    },
    {
        "key": "jm",
        "name": "J&M Woodworking",
        "pdf": "sheets/J_M_Woodworking.pdf",
        "title": "J&M Woodworking Retail Price List",
        "subtitle": "Effective April 8, 2026.",
        "price_list_date": "2026-04-08",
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
    r"shipshewana|millersburg|twp rd|"
    r"unfinished|\bunf\b|approx|quick\s*ship|markup|"
    r"call for|contact us|please contact|please call|fax for|"
    r"contact your|return to top|catalog page|contents of price list|"
    r"prices subject to change|download|excel price|"
    r"internet stores|finance charg|visa, mastercard|"
    r"page \d+$|"
    r"2026 2% increase|2024 prices"
    r")",
    re.I,
)
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)
_ERROR_RE = re.compile(r"^#(?:n/a|ref!|value!|div/0!|name\?|null!|num!)$", re.I)
_NA_RE = re.compile(r"^(?:n/?a|na|none|-)$", re.I)
_HILLTOP_SKU_RE = re.compile(
    r"^(?:"
    r"\d{3,5}[A-Z]{0,2}"
    r"|\d{3,5}-[A-Z0-9]+"
    r"|\d{3,5}\s*TB"
    r"|\d{4}[TFQ]/[TFQ]"
    r"|W\d{4}-\d{2}"
    r")$",
    re.I,
)
_FIRESIDE_SKU_RE = re.compile(
    r"^(?:[A-Z]{1,4}-?)?[A-Z]{0,3}\d[\w/+\-]*$|^(?:PSI|PSF|PB)-",
    re.I,
)
_JM_SKIP = {"markup", "cover", "percentage"}
_WOOD_LEGEND_RE = re.compile(
    r"hickory twigs|brown maple|walnut|maple only|rustic|stained|2-tone|grade \d",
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
    return False


def _rewrite_note(text: str) -> str:
    text = _clean_text(text)
    text = re.sub(r"\bapprox\.?\b", "", text, flags=re.I)
    text = re.sub(r"\bquick\s*ship\b", "stock", text, flags=re.I)
    text = re.sub(r"\badd to cost\b", "add", text, flags=re.I)
    text = re.sub(r"\bsame cost\b", "same price", text, flags=re.I)
    text = re.sub(r"\bcost\b", "price", text, flags=re.I)
    text = re.sub(r"\bfinishing cost\b", "finishing", text, flags=re.I)
    text = re.sub(r"call for pricing\.?", "priced separately.", text, flags=re.I)
    text = re.sub(r"please call or email[^.]*\.?", "custom sizes are priced separately.", text, flags=re.I)
    text = re.sub(r"any other changes ask for a quote\.?", "Other changes are priced separately.", text, flags=re.I)
    text = re.sub(r"\s*/\s*fax\b", "", text, flags=re.I)
    text = re.sub(r"\bfax\b", "", text, flags=re.I)
    # "Cabinet 30" / "cabinet prices" contain the forbidden net-30 / net-price substrings.
    text = re.sub(r"\b(Cabinet)\s+(?=\d)", r"\1, ", text, flags=re.I)
    text = re.sub(r"\b(Cabinet)\s*$", r"\1,", text, flags=re.I)
    text = re.sub(r"\bcabinet prices\b", "cabinet pricing", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip(" .")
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
    return text.replace(".00", "")


def _price_cell(value: Any, *, zero_as_blank: bool = True) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        text = _clean_text(value)
        if not text or _ERROR_RE.match(text) or _NA_RE.match(text):
            return ""
        if text.casefold() in {"n/c", "nc", "no charge", "no upcharge", "same price"}:
            return "N/C"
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


def write_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    builder_name: str,
    title: str,
    updated: str = UPDATED,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(title),
    )


def _sheet_matrix(ws) -> list[list[Any]]:
    last_row = 0
    last_col = 1
    rows: list[list[Any]] = []
    for values in ws.iter_rows(values_only=True):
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
        if not any(
            "$" in str(cell) or str(cell).endswith("%") or cell == "N/C" or "more than" in str(cell).casefold()
            for cell in cells
        ):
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


def _customer_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    if text.startswith("$") or text.endswith("%") or text in {"N/C", ""}:
        return text
    if _NA_RE.match(text):
        return ""
    return _rewrite_note(text)


def _row_join(row: list[Any]) -> str:
    return _clean_text(" ".join(_clean_text(v) for v in row if v not in (None, "")))


# --- Hilltop Hickory Furniture ---------------------------------------------

def _hilltop_labels(matrix: list[list[Any]], header_idx: int, cols: list[int]) -> list[str]:
    labels: list[str] = []
    for col in cols:
        header = _clean_text(_cell(matrix[header_idx], col))
        legend = ""
        for look in range(header_idx - 1, max(-1, header_idx - 6), -1):
            text = _clean_text(_cell(matrix[look], col))
            if text and not _is_number(text) and text.casefold() not in {"stained", "price", "item #"}:
                legend = text
                break
        if header.casefold() in {"stained", "price"}:
            labels.append(legend or "Stained")
        elif header:
            labels.append(f"{legend} {header}".strip() if legend and legend.casefold() not in header.casefold() else header)
        else:
            labels.append(legend or "Price")
    return labels


def _hilltop_price_cols(header_row: list[Any]) -> list[int]:
    cols: list[int] = []
    for idx, value in enumerate(header_row, start=1):
        text = _clean_text(value).casefold()
        if text in {"stained", "2-tone", "price", "custom stain"} or text.startswith("grade"):
            # 2026 prices sit in columns D-F. Columns J-K are the 2024 block.
            if idx <= 6:
                cols.append(idx)
    return cols


def parse_hilltop_workbook(path: Path = HILLTOP_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        matrix = _sheet_matrix(wb["Wholesale"])
    finally:
        wb.close()

    spec = _BUILDER_BY_KEY["hilltop"]
    rows = _title_rows(spec)
    table = _Table(rows)
    price_cols = [5, 6]
    labels = ["Stained", "Stained"]
    last_sku = ""

    for idx, raw in enumerate(matrix):
        item = _item_text(_cell(raw, 1))
        desc = _clean_text(_cell(raw, 3))
        note = _clean_text(_cell(raw, 4))
        joined = _row_join(raw)

        if joined.casefold() in {"2026 2% increase", "2024 prices"} or item.casefold() in {
            "2026 2% increase",
            "2024 prices",
        }:
            continue
        if item.casefold() in {"item #", "item#"} or (
            desc.casefold() == "description" and any(_clean_text(_cell(raw, c)) for c in (4, 5, 6))
        ):
            cols = _hilltop_price_cols(raw)
            if cols:
                price_cols = cols
                labels = _hilltop_labels(matrix, idx, cols)
                table.set_header(["Item #", "Description", *labels])
            continue

        sku_key = item.replace(" ", "")
        looks_sku = bool(item) and (
            _HILLTOP_SKU_RE.match(item) or _HILLTOP_SKU_RE.match(sku_key) or item.replace(" ", "").isdigit()
        )
        prices_raw = [_cell(raw, c) for c in price_cols]
        has_price = any(_is_number(v) and (_as_decimal(v) or 0) > 0 for v in prices_raw)

        if looks_sku and has_price:
            if not table.header:
                table.set_header(["Item #", "Description", *labels])
            sku = re.sub(r"\s*TB$", "-TB", item, flags=re.I)
            sku = sku.replace(" ", "")
            detail = desc
            if note and not _is_number(note):
                detail = f"{desc}, {note}" if desc else note
            prices = [_price_cell(v) for v in prices_raw]
            table.add([sku, detail, *prices], f"{sku} {desc}")
            last_sku = sku
            continue

        if item.casefold().startswith("option") or (note and "add" in note.casefold() and has_price):
            label = item or note or desc
            priced_bits = []
            for col, value in zip(price_cols, prices_raw):
                priced = _price_cell(value)
                if priced:
                    wood = labels[price_cols.index(col)] if col in price_cols else ""
                    priced_bits.append(f"{wood} {priced}".strip() if wood else priced)
            if priced_bits:
                scope = label
                table.note(f"{scope}: {', '.join(priced_bits)}")
            elif label:
                table.note(label)
            continue

        if item and not has_price and not looks_sku:
            if _WOOD_LEGEND_RE.search(item) or item.strip() in {"",}:
                continue
            if len(item) < 80:
                table.section(item)
            else:
                table.note(item)
            continue

        if desc and not has_price:
            table.note(desc if not note else f"{desc}, {note}")
            continue
        if note and not has_price:
            table.note(note)
            continue
        if joined and not has_price and not item:
            if _WOOD_LEGEND_RE.search(joined):
                continue
            table.note(joined)

    table.close()
    return _finish_rows(rows, "Hilltop Hickory Furniture")


# --- Fireside Log -----------------------------------------------------------

def _fireside_wood_header() -> list[str]:
    return [
        "Order Code",
        "Description",
        "Dimensions",
        "Plain Pine",
        "Rustic Pine",
        "Red Cedar",
        "Aspen",
        "Clear Coat Add",
        "Stain Add",
    ]


def _fireside_fabric_header() -> list[str]:
    return [
        "Order Code",
        "Description",
        "Dimensions",
        "Standard",
        "Premium",
        "Leather",
        "Clear Coat Add",
        "Stain Add",
    ]


def _fireside_has_wood_prices(row: list[Any]) -> bool:
    return any(_is_number(_cell(row, c)) and (_as_decimal(_cell(row, c)) or 0) > 0 for c in (5, 6, 7, 8))


def parse_fireside_workbook(path: Path = FIRESIDE_WORKBOOK) -> list[ProcessedRow]:
    matrix = _xls_matrix(path, "Wholesale")
    spec = _BUILDER_BY_KEY["fireside"]
    rows = _title_rows(spec)
    table = _Table(rows)
    table.note("Slab fronts and raw edges are standard. Drawers come standard with soft-closing undermount.")
    table.note('Slab sides on cabinet prices: up to 30", add $25; for 30" and up, add $40.')
    header_mode = "wood"
    table.set_header(_fireside_wood_header())
    r = 0
    while r < len(matrix):
        raw = matrix[r]
        code = _item_text(_cell(raw, 1))
        desc = _clean_text(_cell(raw, 2) or _cell(raw, 3))
        extra = _clean_text(_cell(raw, 3))
        dims = _clean_text(_cell(raw, 4))
        joined = _row_join(raw)

        if code.casefold() == "order code":
            section = _clean_text(_cell(raw, 2)) or "Items"
            table.section(section)
            header_mode = "wood"
            table.set_header(_fireside_wood_header())
            r += 1
            continue

        if not code and desc.casefold().startswith("cushions"):
            table.subhead(desc)
            header_mode = "fabric"
            table.set_header(_fireside_fabric_header())
            r += 1
            continue

        cushion = _clean_text(_cell(raw, 3))
        if not code and cushion.casefold() in {"sofa", "loveseat", "chair"} and any(
            _is_number(_cell(raw, c)) for c in (5, 6, 7)
        ):
            header_mode = "fabric"
            table.set_header(["Item", "Standard", "Premium", "Leather"])
            table.add(
                [
                    cushion,
                    _price_cell(_cell(raw, 5)),
                    _price_cell(_cell(raw, 6)),
                    _price_cell(_cell(raw, 7)),
                ],
                cushion,
            )
            r += 1
            continue

        # Fabric / leather labels sit on the SKU row; prices sit on the next row.
        labels = [_clean_text(_cell(raw, c)).casefold() for c in (5, 6, 7)]
        next_row = matrix[r + 1] if r + 1 < len(matrix) else []
        if code and labels[:3] == ["standard", "premium", "leather"] and next_row:
            header_mode = "fabric"
            table.set_header(_fireside_fabric_header())
            prices = [_price_cell(_cell(next_row, c)) for c in (5, 6, 7)]
            finish = [_price_cell(_cell(next_row, c)) for c in (9, 10)]
            detail = desc
            note = _clean_text(_cell(next_row, 3))
            if note:
                detail = f"{desc}, {note}" if desc else note
            table.add([code, detail, dims, *prices, *finish], f"{code} {desc}")
            r += 2
            continue

        next_code = _item_text(_cell(next_row, 1)) if next_row else ""
        if (
            code
            and not next_code
            and not _fireside_has_wood_prices(raw)
            and next_row
            and _fireside_has_wood_prices(next_row)
        ):
            # Upholstered variants: SKU on this row, fabric prices on following rows.
            table.subhead(f"{code} {desc}".strip())
            look = r + 1
            while look < len(matrix) and not _item_text(_cell(matrix[look], 1)):
                variant = matrix[look]
                vdesc = _clean_text(_cell(variant, 3) or _cell(variant, 2))
                vdims = _clean_text(_cell(variant, 4)) or dims
                if _fireside_has_wood_prices(variant):
                    prices = [_price_cell(_cell(variant, c)) for c in (5, 6, 7, 8)]
                    finish = [_price_cell(_cell(variant, c)) for c in (9, 10)]
                    table.set_header(_fireside_wood_header())
                    table.add([code, vdesc or desc, vdims, *prices, *finish], f"{code} {vdesc}")
                elif vdesc:
                    table.note(vdesc)
                look += 1
            r = look
            continue

        sku_like = bool(code) and (
            bool(re.match(r"^[A-Z0-9]", code, re.I))
            and code.casefold() not in {"order code", "pb"}
        )
        fabric_text = " ".join(_clean_text(_cell(raw, c)) for c in (5, 6, 7, 8))
        if sku_like and re.search(r"fabric|leather", fabric_text, re.I) and "$" in fabric_text:
            header_mode = "fabric"
            table.set_header(["Order Code", "Description", "Dimensions", "Standard Fabric", "Leather"])
            amounts = re.findall(r"\$\s*([\d,]+(?:\.\d+)?)", fabric_text)
            std = format_retail(Decimal(amounts[0].replace(",", ""))) if amounts else ""
            leather = format_retail(Decimal(amounts[1].replace(",", ""))) if len(amounts) > 1 else ""
            table.add([code, desc, dims, std, leather], f"{code} {desc}", outlier_cols=[])
            r += 1
            continue
        if sku_like and (
            _fireside_has_wood_prices(raw)
            or any(_clean_text(_cell(raw, c)) for c in (5, 6, 7, 8))
        ):
            header_mode = "wood"
            table.set_header(_fireside_wood_header())
            wood_cells = []
            for c in (5, 6, 7, 8):
                value = _cell(raw, c)
                if isinstance(value, str) and not _is_number(value):
                    rewritten = _convert_money_in_text(_rewrite_note(value))
                    wood_cells.append(rewritten or _price_cell(value))
                else:
                    wood_cells.append(_price_cell(value))
            finish = [_price_cell(_cell(raw, c)) for c in (9, 10)]
            detail = desc
            if extra and extra != desc and extra != dims:
                detail = f"{desc}, {extra}" if desc else extra
            # Continuation notes on the next row, scoped to this SKU only.
            if next_row and not _item_text(_cell(next_row, 1)):
                follow = _clean_text(_cell(next_row, 3) or _cell(next_row, 2))
                if follow and not _fireside_has_wood_prices(next_row):
                    detail = f"{detail}, {follow}" if detail else follow
                    r += 1
            table.add([code, detail, dims, *wood_cells, *finish], f"{code} {desc}")
            r += 1
            continue

        if joined:
            if code.casefold() in {"pb"} or (desc and not code):
                table.note(joined if not desc else (f"{code} {desc}".strip() if code else desc))
            elif not code:
                table.note(joined)
        r += 1

    table.close()
    return _finish_rows(rows, "Fireside Log")


# --- Nisley Cabinet LLC -----------------------------------------------------

def parse_nisley_workbooks(
    book: Path = NISLEY_WORKBOOK,
    tables: Path = NISLEY_TABLES,
) -> list[ProcessedRow]:
    from scripts.savannah_batch_d_books import process_nisley, savannah_forbidden

    rows = process_nisley({"book": book, "tables": tables})
    # Keep the Batch D title rows; Batch 3 uses the same customer title.
    bad = savannah_forbidden(rows)
    if bad:
        raise ValueError("Nisley retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return rows


# --- J&M Woodworking --------------------------------------------------------

def _jm_price(row: list[Any]) -> Any:
    for col in (7, 4, 5, 6, 3):
        value = _cell(row, col)
        if _is_number(value) and (_as_decimal(value) or 0) > 0:
            return value
    return None


def parse_jm_workbook(path: Path = JM_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheets = {name: _sheet_matrix(wb[name]) for name in wb.sheetnames}
    finally:
        wb.close()

    spec = _BUILDER_BY_KEY["jm"]
    rows = _title_rows(spec)
    table = _Table(rows)

    percent_rows: list[list[str]] = []
    for raw in sheets.get(" Percentage", sheets.get("Percentage", [])):
        wood = _clean_text(_cell(raw, 2))
        pct = _cell(raw, 3)
        if wood and _is_number(pct):
            percent_rows.append([wood, format_percent(pct)])
    if percent_rows:
        table.section("Wood Species Upcharge")
        table.set_header(["Wood Species", "Add"])
        for wood, pct in percent_rows:
            table.add([wood, pct], wood, outlier_cols=[])
        table.note("Add the wood species percentage to the Brown Maple price.")

    for name, matrix in sheets.items():
        if name.strip().casefold() in _JM_SKIP or name == " Percentage":
            continue
        if name.casefold().startswith("specialty"):
            table.section("Specialty Finish Options")
            header_row = matrix[1] if len(matrix) > 1 else []
            finishes = []
            seen = set()
            for col in range(2, 10):
                label = _clean_text(_cell(header_row, col))
                if label and label.casefold() not in seen:
                    finishes.append((col, label))
                    seen.add(label.casefold())
            table.set_header(["Item", *[label for _, label in finishes]])
            for raw in matrix[2:]:
                item = _clean_text(_cell(raw, 1))
                if not item:
                    if _row_join(raw):
                        table.note(_row_join(raw))
                    continue
                prices = [_price_cell(_cell(raw, col)) for col, _ in finishes]
                if any(prices):
                    table.add([item, *prices], item)
                else:
                    table.note(item)
            continue
        if name.casefold() == "custom":
            table.section("Custom Options")
            for raw in matrix:
                text = _row_join(raw)
                if text:
                    table.note(text)
            continue

        title = _clean_text(_cell(matrix[0], 1) if matrix else name) or name.strip()
        table.section(title)
        table.set_header(["Item #", "Description", "Dimensions", "Brown Maple"])
        for raw in matrix[1:]:
            item = _item_text(_cell(raw, 1))
            desc = _clean_text(_cell(raw, 2))
            dims = _clean_text(_cell(raw, 3))
            price = _jm_price(raw)
            joined = _row_join(raw)
            if item.casefold() in {"item #", "item#"}:
                group = desc or title
                table.subhead(group)
                table.set_header(["Item #", "Description", "Dimensions", "Brown Maple"])
                continue
            if item and price is not None:
                detail = desc
                # Some sheets put dimensions in column C and price in D; others
                # put the description in B and dimensions in C.
                if dims and _is_number(_cell(raw, 3)):
                    dims = ""
                table.add([item, detail, dims, _price_cell(price)], f"{item} {desc}")
                continue
            wood = _clean_text(_cell(raw, 9) or _cell(raw, 8))
            pct = _cell(raw, 10) if _cell(raw, 10) not in (None, "") else _cell(raw, 9)
            if not item and wood and _is_number(pct) and not desc:
                continue
            if item and not price:
                table.subhead(item if not desc else f"{item} {desc}".strip())
                continue
            if desc and not item and price is not None:
                table.add(["", desc, dims if not _is_number(_cell(raw, 3)) else "", _price_cell(price)], desc)
                continue
            if desc and not item:
                table.note(desc)
                continue
            if joined and not re.fullmatch(r"[\d.\s%]+", joined):
                table.note(joined)

    table.close()
    return _finish_rows(rows, "J&M Woodworking")


# --- build ------------------------------------------------------------------

def default_sources(key: str) -> list[Path]:
    if key == "hilltop":
        return [HILLTOP_WORKBOOK]
    if key == "fireside":
        return [FIRESIDE_WORKBOOK]
    if key == "nisley":
        return [NISLEY_WORKBOOK, NISLEY_TABLES]
    if key == "jm":
        return [JM_WORKBOOK]
    raise KeyError(key)


def parse_builder(key: str) -> list[ProcessedRow]:
    if key == "hilltop":
        return parse_hilltop_workbook()
    if key == "fireside":
        return parse_fireside_workbook()
    if key == "nisley":
        return parse_nisley_workbooks()
    if key == "jm":
        return parse_jm_workbook()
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
