"""Missing-Price Batch 2 retail books.

Rebuilds Country Cupola, Dry Creek Furniture, D&N Wood Design, and
Arista Wood from staged 2026 workbooks.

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
UPDATED = "2026-12-24"
PENDING_NOTE = "price pending vendor confirmation."
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/missing-price-batch-2")

CUPOLA_WORKBOOK = SOURCE_ROOT / "cupola-furniture" / "CF_2026_Pricelist_0326.xlsx"
CUPOLA_LUX_WORKBOOK = SOURCE_ROOT / "cupola-furniture" / "CF_2026_LuxWood_Pricelist_0326.xlsx"
DRY_CREEK_HALL = SOURCE_ROOT / "dry-creek-furniture" / "DCF_2026_Hall_Seats_Pricelist_0326.xls"
DRY_CREEK_TABLES = SOURCE_ROOT / "dry-creek-furniture" / "DCF_2026_Tables_Pricelist_0326.xls"
DN_WORKBOOK = SOURCE_ROOT / "dn-wood-design" / "DNWD_2026_Pricelist_0326.xlsx"
ARISTA_WORKBOOK = SOURCE_ROOT / "arista-wood" / "AWF_2026_Pricelist_0426.xlsx"

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "cupola",
        "name": "Country Cupola",
        "pdf": "sheets/Country_Cupola.pdf",
        "title": "Country Cupola Retail Price List",
        "subtitle": "Effective April 1, 2026. LuxWood effective January 1, 2026.",
        "price_list_date": "2026-04-01",
    },
    {
        "key": "dry-creek",
        "name": "Dry Creek Furniture",
        "pdf": "sheets/Dry_Creek_Furniture.pdf",
        "title": "Dry Creek Furniture Retail Price List",
        "subtitle": "Effective March 17, 2026.",
        "price_list_date": "2026-03-17",
    },
    {
        "key": "dn",
        "name": "D&N Wood Design",
        "pdf": "sheets/D_N_Wood_Design.pdf",
        "title": "D&N Wood Design Retail Price List",
        "subtitle": "Effective March 1, 2026.",
        "price_list_date": "2026-03-01",
    },
    {
        "key": "arista",
        "name": "Arista Wood",
        "pdf": "sheets/Arista_Wood.pdf",
        "title": "Arista Wood Retail Price List",
        "subtitle": "Effective April 1, 2026.",
        "price_list_date": "2026-04-01",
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
    r"myerstown|holmesville|lagrange|township road|"
    r"unfinished|\bunf\b|approx|quick\s*ship|markup|"
    r"call for|contact us|please contact|please call|fax for|"
    r"contact your|return to top|catalog page|contents of price list|"
    r"prices subject to change|download|excel price|price photos|"
    r"access catalogs|latest arista|high resolution|"
    r"page \d+$"
    r")",
    re.I,
)
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)
_ERROR_RE = re.compile(r"^#(?:n/a|ref!|value!|div/0!|name\?|null!|num!)$", re.I)
_NA_RE = re.compile(r"^(?:n/?a|na|none|-)$", re.I)
_DISC_RE = re.compile(r"discontinu|discontiu", re.I)
_SIZE_WORDS = {"twin", "full", "queen", "king", "cal king", "california king"}
_CODE_RE = re.compile(r"\b(?:FC|FP)\s*-?\s*\d+\b", re.I)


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
    text = str(value).replace("\r", " ").replace("\n", " ").replace("\xa0", " ")
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", ", ")
    text = text.replace("”", '"').replace("“", '"').replace("’", "'").replace("‘", "'")
    text = text.replace("½", " 1/2").replace("¼", " 1/4").replace("¾", " 3/4")
    text = text.replace("⅛", " 1/8").replace("⁄", "/").replace("°", " degrees")
    text = text.replace("·", ", ").replace("•", ", ")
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
    text = _CODE_RE.sub("", text)
    text = re.sub(r"\bquick\s*ship\b", "stock", text, flags=re.I)
    text = re.sub(r"\badd to cost\b", "add", text, flags=re.I)
    text = re.sub(r"\bsame cost\b", "same price", text, flags=re.I)
    text = re.sub(r"\bcost as pictured\b", "price as pictured", text, flags=re.I)
    text = re.sub(r"\bestimated finishing cost\b", "estimated finishing", text, flags=re.I)
    text = re.sub(r"\bcost\b", "price", text, flags=re.I)
    text = re.sub(
        r"call for quote on all other wood species\.?",
        "Other wood species are priced separately.",
        text,
        flags=re.I,
    )
    text = re.sub(
        r"call for custom desk pricing\.?",
        "Custom desk sizes are priced separately.",
        text,
        flags=re.I,
    )
    text = re.sub(r"please contact your finisher for exact (?:cost|price)\.?", "", text, flags=re.I)
    text = re.sub(
        r"wood species\s*[-,:]*\s*call for elm\s*&\s*walnut prices",
        "Wood species",
        text,
        flags=re.I,
    )
    text = re.sub(r"\$1753\b", "", text)
    text = re.sub(r"\s*/\s*fax\b", "", text, flags=re.I)
    text = re.sub(r"\bfax\b", "", text, flags=re.I)
    # "Cabinet 30" contains the dealer phrase "net 30" as a substring.
    text = re.sub(r"\b(Cabinet)\s+(?=\d)", r"\1, ", text, flags=re.I)
    text = re.sub(r"\s+", " ", text).strip(" .,")
    return text


def _convert_money_in_text(text: str) -> str:
    def money(match: re.Match[str]) -> str:
        return format_retail(Decimal(match.group(1).replace(",", "")))

    text = re.sub(r"\$\s*([\d,]+(?:\.\d+)?)", money, text)
    # Bare "Add 4 pullouts" is a count, not a dollar charge. Dollar adders
    # in these workbooks already carry a $ sign and are converted above.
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
        if not text or _ERROR_RE.match(text) or _NA_RE.match(text) or _DISC_RE.search(text):
            return ""
        if text.casefold() in {"n/c", "nc", "no charge", "no upcharge"}:
            return "N/C"
        pct = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
        if pct and "%" in text:
            return f"{pct.group(1)}%"
        number = _as_decimal(text)
        if number is None:
            money = re.search(r"\$?\s*(\d+(?:\.\d+)?)", text)
            if money and "$" in text:
                return format_retail(Decimal(money.group(1)))
            return ""
        value = number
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
    last_row = 1
    last_col = 1
    rows: list[list[Any]] = []
    for r in range(1, ws.max_row + 1):
        values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        rows.append(values)
        if any(v not in (None, "") for v in values):
            last_row = r
            for c, v in enumerate(values, start=1):
                if v not in (None, ""):
                    last_col = max(last_col, c)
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
        self.rows.append(ProcessedRow(RowKind.SECTION, [_clean_text(title)]))

    def subhead(self, title: str) -> None:
        self.flush_pending()
        self.open = False
        text = _rewrite_note(title)
        if text and not _skip_note(text):
            self.rows.append(ProcessedRow(RowKind.SUBHEAD, [text]))

    def set_header(self, header: list[str]) -> None:
        cleaned = [_clean_text(h) for h in header]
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
            i for i, cell in enumerate(cells) if cell.startswith("$")
        ]
        checked, pending = _blank_row_outliers([cells[i] for i in cols], label)
        for i, col in enumerate(cols):
            cells[col] = checked[i]
        self.pending.extend(dict.fromkeys(pending))
        if not any(cell.startswith("$") or cell.endswith("%") or cell == "N/C" for cell in cells):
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
    text = _rewrite_note(text)
    return text


def _wood_pair(top: Any, bot: Any) -> str:
    a = _clean_text(top)
    b = _clean_text(bot)
    if a and b and b.casefold() not in a.casefold():
        return f"{a} / {b}"
    return a or b


# --- Country Cupola ---------------------------------------------------------

def _cupola_woods(matrix: list[list[Any]], row_idx: int) -> list[str]:
    row = matrix[row_idx]
    nxt = matrix[row_idx + 1] if row_idx + 1 < len(matrix) else []
    labels = []
    for col in (17, 18, 19):
        label = _wood_pair(_cell(row, col), _cell(nxt, col))
        if label:
            labels.append(label)
    return labels or ["Oak", "Cherry / Maple"]


def _cupola_row_dims(row: list[Any]) -> str:
    values = [_clean_text(_cell(row, c)) for c in (3, 4, 5)]
    if not values[0] or not values[0].replace(".", "", 1).replace(" ", "").isdigit():
        return ""
    parts = []
    for lab, val in zip(("w", "h", "d"), values):
        if val:
            parts.append(f"{val}{lab}")
    return " x ".join(parts)


def _cupola_dims(matrix: list[list[Any]], start: int) -> str:
    if start + 2 >= len(matrix):
        return ""
    labels = [_clean_text(_cell(matrix[start + 1], c)).upper() for c in (3, 4, 5)]
    values = [_clean_text(_cell(matrix[start + 2], c)) for c in (3, 4, 5)]
    if labels != ["W", "H", "D"]:
        # Antiquity rows insert a finish line between the item and W/H/D.
        if start + 3 < len(matrix):
            labels = [_clean_text(_cell(matrix[start + 2], c)).upper() for c in (3, 4, 5)]
            values = [_clean_text(_cell(matrix[start + 3], c)) for c in (3, 4, 5)]
        if labels != ["W", "H", "D"]:
            return ""
    parts = [f"{val}{lab.lower()}" for lab, val in zip(("W", "H", "D"), values) if val]
    return " x ".join(parts)


def _emit_cupola_casegoods(matrix: list[list[Any]], start: int, end: int, table: _Table) -> None:
    woods = _cupola_woods(matrix, start)
    table.set_header(["Item #", "Description", *woods])
    last_item = ""
    last_desc = ""
    pending_item = ""
    pending_desc = ""
    r = start + 1
    while r < end:
        row = matrix[r]
        item = _item_text(_cell(row, 2))
        desc_raw = _cell(row, 3)
        desc = _clean_text(desc_raw)
        finish = _clean_text(_cell(row, 15))
        prices_raw = [_cell(row, c) for c in (17, 18, 19)][: len(woods)]
        numeric_desc = bool(desc) and desc.replace(".", "", 1).isdigit()
        if item and desc and not numeric_desc and desc.casefold() not in {"w", "h", "d"} and not any(_is_number(p) for p in prices_raw):
            pending_item, pending_desc = item, desc
            last_item, last_desc = item, desc
            r += 1
            continue
        if pending_item and any(_is_number(p) for p in prices_raw) and not item:
            item, desc = pending_item, pending_desc
            pending_item = pending_desc = ""
            numeric_desc = False
        if numeric_desc or (not desc and item):
            desc = last_desc or desc
        if not item and any(_is_number(p) for p in prices_raw) and finish and "add" not in finish.casefold():
            # Continuation price, such as a 64 inch variant or a mirror antiquity line.
            if r + 1 < end and _item_text(_cell(matrix[r + 1], 2)):
                item = _item_text(_cell(matrix[r + 1], 2))
                desc = last_desc or desc
            else:
                item = last_item
                desc = last_desc or desc
        if desc and any(_is_number(p) for p in prices_raw) and desc.casefold() not in {"w", "h", "d"} and "add" not in finish.casefold():
            dims = _cupola_row_dims(row) or _cupola_dims(matrix, r)
            label = desc
            if finish:
                label = f"{desc}, {finish}"
            if dims:
                label = f"{label}, {dims}"
            prices = [_price_cell(p) for p in prices_raw]
            while len(prices) < len(woods):
                prices.append("")
            sku = item or last_item or desc
            table.add([sku, label, *prices], f"{sku} {desc}")
            if item:
                last_item = sku
            if desc and not desc.replace(".", "", 1).isdigit():
                last_desc = desc
            if r + 1 < end and "antiquity" in _clean_text(_cell(matrix[r + 1], 15)).casefold() and not _item_text(_cell(matrix[r + 1], 2)):
                anti = [_cell(matrix[r + 1], c) for c in (17, 18, 19)][: len(woods)]
                anti_desc = _clean_text(_cell(matrix[r + 1], 3))
                if any(_is_number(p) for p in anti) and anti_desc.casefold() in {"", "w"}:
                    anti_prices = [_price_cell(p) for p in anti]
                    while len(anti_prices) < len(woods):
                        anti_prices.append("")
                    anti_label = f"{desc}, Antiquity Finish"
                    if dims:
                        anti_label = f"{anti_label}, {dims}"
                    table.add([sku, anti_label, *anti_prices], f"{sku} {desc} Antiquity")
        elif finish and "add" in finish.casefold() and any(_is_number(p) for p in prices_raw):
            prices = [_price_cell(p) for p in prices_raw]
            while len(prices) < len(woods):
                prices.append("")
            table.add([last_item, f"{last_desc}, {finish}".strip(", "), *prices], finish)
        r += 1


def _bed_sku(item: Any, suffix: Any) -> str:
    base = _item_text(item)
    if suffix not in (None, "", "-") and _is_number(suffix):
        return f"{base}-{int(Decimal(str(suffix)))}"
    return base


def _emit_cupola_beds(matrix: list[list[Any]], start: int, end: int, table: _Table) -> None:
    woods = ["Oak", "Cherry / Maple"]
    bed = ""
    config_l = ""
    config_r = ""
    r = start
    while r < end:
        row = matrix[r]
        for col in (27, 29, 34, 37, 47):
            text = _clean_text(_cell(row, col))
            if text and re.search(r"\bbed\b", text, re.I) and "storage" not in text.casefold():
                bed = text
                table.subhead(bed)
        left_oak = _clean_text(_cell(row, 34))
        if left_oak.casefold().startswith("oak") or _clean_text(_cell(row, 36)).casefold().startswith(("cherry", "rustic")):
            woods = [
                _wood_pair(_cell(row, 34), _cell(matrix[r + 1], 34) if r + 1 < end else None) or "Oak",
                _wood_pair(_cell(row, 36), _cell(matrix[r + 1], 36) if r + 1 < end else None) or "Cherry / Maple",
            ]
            third = _wood_pair(_cell(row, 38), _cell(matrix[r + 1], 38) if r + 1 < end else None)
            if third:
                woods.append(third)
        cfg = _clean_text(_cell(row, 28))
        cfg_r = _clean_text(_cell(row, 40))
        if cfg and cfg.casefold() not in _SIZE_WORDS and cfg.casefold() not in {"size", "item #"} and not cfg.casefold().startswith("note"):
            if "headboard" in cfg.casefold() or "storage" in cfg.casefold() or "foot" in cfg.casefold():
                config_l = cfg
                table.subhead(f"{bed}: {cfg}" if bed else cfg)
        if cfg_r and cfg_r.casefold() not in _SIZE_WORDS and cfg_r.casefold() not in {"size", "item #"}:
            if "headboard" in cfg_r.casefold() or "storage" in cfg_r.casefold() or "foot" in cfg_r.casefold():
                config_r = cfg_r
                table.subhead(f"{bed}: {cfg_r}" if bed else cfg_r)
        size = _clean_text(_cell(row, 28))
        item = _cell(row, 30)
        if size.casefold() in _SIZE_WORDS and _item_text(item) and not _NA_RE.match(_item_text(item)):
            price_cols = (34, 36, 38)[: len(woods)]
            raw = [_cell(row, c) for c in price_cols]
            if any(_is_number(p) for p in raw):
                table.set_header(["Size", "Item #", *woods])
                sku = _bed_sku(item, _cell(row, 32))
                prices = [_price_cell(p) for p in raw]
                table.add([size, sku, *prices], f"{bed} {config_l} {size} {sku}")
        size_r = _clean_text(_cell(row, 40))
        item_r = _cell(row, 42)
        if size_r.casefold() in _SIZE_WORDS and _item_text(item_r) and not _NA_RE.match(_item_text(item_r)):
            right_woods = woods
            # Right block third wood sits in column 50 on Mission beds.
            if len(woods) > 2:
                right_woods = woods
            price_cols = (46, 48, 50)[: len(right_woods)]
            raw = [_cell(row, c) for c in price_cols]
            if any(_is_number(p) for p in raw):
                table.set_header(["Size", "Item #", *right_woods])
                sku = _bed_sku(item_r, _cell(row, 44))
                prices = [_price_cell(p) for p in raw]
                table.add([size_r, sku, *prices], f"{bed} {config_r} {size_r} {sku}")
        note = _clean_text(_cell(row, 28))
        if note.casefold().startswith("note:"):
            table.note(note)
        discount = _clean_text(_cell(row, 34))
        if "discount" in discount.casefold() or "removing iron" in discount.casefold():
            amount = _as_decimal(_cell(row, 40))
            unit = _clean_text(_cell(row, 41)).replace("*", "")
            if amount is not None:
                table.note(f"Removing iron from beds: deduct {format_retail(amount)} {unit}".strip())
        r += 1
    table.close()


def parse_cupola_workbook(
    path: Path = CUPOLA_WORKBOOK,
    lux_path: Path = CUPOLA_LUX_WORKBOOK,
) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["cupola"]
    rows = _title_rows(spec)
    table = _Table(rows)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        matrix = _sheet_matrix(wb["2026 Wholesale"])
    finally:
        wb.close()

    starts = [
        i
        for i, row in enumerate(matrix)
        if "collection" in _clean_text(_cell(row, 2)).casefold()
    ]
    for idx, start in enumerate(starts):
        end = starts[idx + 1] if idx + 1 < len(starts) else len(matrix)
        name = _clean_text(_cell(matrix[start], 2))
        table.section(name)
        _emit_cupola_casegoods(matrix, start, end, table)
        table.close()
        table.section(f"{name} Beds")
        _emit_cupola_beds(matrix, start, end, table)
    rows.extend(_parse_luxwood(lux_path))
    return _finish_rows(rows, "Country Cupola")


def _lux_wood_labels(matrix: list[list[Any]], header_row: int) -> tuple[list[str], list[int]]:
    labels: list[str] = []
    cols: list[int] = []
    for look in range(header_row, min(header_row + 4, len(matrix))):
        found_labels = []
        found_cols = []
        for col in (3, 4, 5, 6):
            text = _clean_text(_cell(matrix[look], col))
            if text and not _is_number(_cell(matrix[look], col)) and "finished" not in text.casefold():
                found_labels.append(text)
                found_cols.append(col)
        if len(found_labels) >= 1 and (len(found_labels) >= 2 or look > header_row):
            labels, cols = found_labels, found_cols
            if len(found_labels) >= 2:
                break
    return labels or ["Price"], cols or [3]


def _parse_luxwood(path: Path) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    table = _Table(rows)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        matrix = _sheet_matrix(wb[wb.sheetnames[0]])
    finally:
        wb.close()
    table.section("LuxWood")
    woods: list[str] = []
    wood_cols: list[int] = [3, 4, 5, 6]
    r = 10
    while r < len(matrix):
        row = matrix[r]
        a = _item_text(_cell(row, 1))
        b = _clean_text(_cell(row, 2))
        if a and _clean_text(_cell(row, 3)).casefold() == "finished prices":
            table.section(f"LuxWood {a}")
            woods = []
            r += 1
            continue
        if a.casefold() in {"item #", "item#"} or b.casefold() == "description":
            woods, wood_cols = _lux_wood_labels(matrix, r)
            table.set_header(["Item #", "Description", *woods])
            r += 1
            continue
        prices_raw = [_cell(row, col) for col in wood_cols]
        # Loft prices sit in column 5 or 6 even when those are the labeled woods.
        if a and b and not any(_is_number(p) for p in prices_raw):
            loose = [_cell(row, col) for col in (3, 4, 5, 6)]
            if any(_is_number(p) for p in loose):
                prices_raw = loose
                if woods and len(woods) != 4:
                    # Keep the section woods; place each price in its source column.
                    mapped = []
                    for col in wood_cols:
                        mapped.append(_cell(row, col))
                    if any(_is_number(p) for p in mapped):
                        prices_raw = mapped
        if a and ("add" in b.casefold() or "%" in b) and not any(_is_number(p) for p in prices_raw):
            table.note(f"{a}: {b}")
            r += 1
            continue
        if a and b and any(_is_number(p) or _price_cell(p) for p in [_cell(row, c) for c in (3, 4, 5, 6)]):
            raw = [_cell(row, c) for c in (wood_cols or [3, 4, 5, 6])]
            if not any(_is_number(p) for p in raw):
                raw = [_cell(row, c) for c in (3, 4, 5, 6)]
                use_woods = woods or ["Price"]
                # Align loft single prices to the labeled columns when possible.
                if len(use_woods) == 2:
                    raw = [_cell(row, 5), _cell(row, 6)]
            else:
                use_woods = woods or ["Price"] * len(raw)
            if not table.header or table.header[2:] != use_woods:
                table.set_header(["Item #", "Description", *use_woods])
            prices = [_price_cell(p) for p in raw[: len(use_woods)]]
            while len(prices) < len(use_woods):
                prices.append("")
            # Drop a trailing note that landed in a price column.
            desc = b
            extra = _clean_text(_cell(row, 3))
            if extra and not _is_number(_cell(row, 3)) and "price" in extra.casefold():
                desc = f"{b}, {extra}"
            table.add([a, desc, *prices], f"{a} {b}")
            r += 1
            continue
        if b and not a:
            if "unfinished" in b.casefold() or b.casefold().startswith("deduct"):
                r += 1
                continue
            option = _cell(row, 3)
            if isinstance(option, str) and "%" in option:
                table.note(f"{b}: {option}")
            elif _is_number(option):
                table.note(f"{b}: {format_retail(option)}")
            else:
                table.note(b)
        r += 1
    table.close()
    return rows


# --- Dry Creek Furniture ----------------------------------------------------

_HALL_WOODS = [
    "Red Oak, Brown Maple, Hickory, Cherry",
    "Rustic Cherry, Rustic Hickory, Rustic QSWO",
    "Rough Sawn Maple, Wormy Maple",
    "QSWO",
    "Rustic Walnut",
]


def parse_dry_creek_workbooks(
    hall_path: Path = DRY_CREEK_HALL,
    tables_path: Path = DRY_CREEK_TABLES,
) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["dry-creek"]
    rows = _title_rows(spec)
    table = _Table(rows)
    hall = _xls_matrix(hall_path, "prices")
    table.section("Hall Seats")
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            ["Hall seat prices include the listed finish charge."],
        )
    )
    section = ""
    for raw in hall:
        first = _clean_text(_cell(raw, 1))
        if not first or first.casefold() == "size":
            continue
        if not first.endswith('"') and not _is_number(_cell(raw, 2)):
            if first.casefold().startswith("with "):
                table.subhead(f"{section}, {first}")
            else:
                section = first
                table.subhead(section)
            table.set_header(["Size", "Item", *_HALL_WOODS])
            continue
        finish = _as_decimal(_cell(raw, 7)) or Decimal("0")
        prices = []
        for col in range(2, 7):
            base = _as_decimal(_cell(raw, col))
            prices.append("" if base is None else format_retail(base + finish))
        table.add([first, section, *prices], f"{section} {first}")
    table.close()

    tables = _xls_matrix(tables_path, "prices")
    table.section("Table Options")
    for raw in tables[:32]:
        text = _clean_text(_cell(raw, 1))
        if not text or text.casefold() in {"options"}:
            continue
        if text.isupper() and len(text) < 42:
            table.subhead(text.title())
            continue
        table.note(text)
    table.close()

    _parse_dry_creek_top_only(tables, table)
    _parse_dry_creek_collections(tables, table)
    table.close()
    return _finish_rows(rows, "Dry Creek Furniture")


def _emit_leaf_block(
    matrix: list[list[Any]],
    start_row: int,
    end_row: int,
    start_col: int,
    table: _Table,
    label: str,
) -> None:
    table.set_header(["Size", "Leaves", "Solid Top", "With Leaves"])
    size = ""
    solid = ""
    emitted_solid = False
    for raw in matrix[start_row:end_row]:
        size_cell = _clean_text(_cell(raw, start_col))
        if size_cell and ('"' in size_cell or "x" in size_cell.casefold()):
            if size and solid and not emitted_solid:
                table.add([size, "Solid", solid, ""], f"{label} {size} solid")
            size = size_cell
            solid_val = _cell(raw, start_col + 1)
            solid = _price_cell(solid_val) if _is_number(solid_val) else ""
            emitted_solid = False
        leaves = _cell(raw, start_col + 2)
        leaf_price = _cell(raw, start_col + 3)
        if size and _is_number(leaves) and _is_number(leaf_price):
            if solid and not emitted_solid:
                table.add([size, "Solid", solid, ""], f"{label} {size} solid")
                emitted_solid = True
            table.add(
                [size, str(int(Decimal(str(leaves)))), solid, _price_cell(leaf_price)],
                f"{label} {size} {leaves} leaves",
            )
    if size and solid and not emitted_solid:
        table.add([size, "Solid", solid, ""], f"{label} {size} solid")


def _parse_dry_creek_top_only(matrix: list[list[Any]], table: _Table) -> None:
    table.section("Top Only Prices")
    table.note("Top only prices include the standard laminate edge. Finishing is listed separately.")
    table.subhead("Rectangular Tops")
    _emit_leaf_block(matrix, 34, 52, 1, table, "Top")
    table.subhead("Rectangular Tops, continued")
    _emit_leaf_block(matrix, 34, 58, 9, table, "Top")
    table.subhead("Round Tops")
    _emit_leaf_block(matrix, 54, 61, 1, table, "Round top")
    for raw in matrix[61:70]:
        text = _clean_text(_cell(raw, 3) or _cell(raw, 1))
        if text:
            table.note(text.lstrip(" -"))
    table.subhead("Table Slides")
    table.set_header(["Slide", "Leaves", "Price"])
    group = ""
    for raw in matrix[71:78]:
        label = _clean_text(_cell(raw, 1))
        price = _cell(raw, 2)
        if label and not _is_number(price):
            group = label
            continue
        if label and _is_number(price):
            table.add([group or "Slide", label, _price_cell(price)], label)
    table.subhead("Estimated Finishing")
    table.set_header(["Size", "Leaves", "Finish"])
    for raw in matrix[73:80]:
        label = _clean_text(_cell(raw, 10))
        price = _cell(raw, 12)
        if label and _is_number(price):
            table.add([label, "Each" if "leaf" in label.casefold() else "Table", _price_cell(price)], label)
    table.close()


def _is_collection_title(value: Any) -> bool:
    text = _clean_text(value)
    if not text or text.startswith("-") or text.casefold() == "size":
        return False
    if any(ch.isdigit() for ch in text):
        return False
    return text.upper() == text and len(text) >= 3


def _wood_group_label(matrix: list[list[Any]], header_row: int, col: int) -> str:
    parts = []
    for look in range(max(0, header_row - 3), header_row):
        text = _clean_text(_cell(matrix[look], col)).rstrip(",")
        if text and text.casefold() not in {"size", "solid top"}:
            parts.append(text)
    return ", ".join(parts) if parts else "Price"


def _parse_dry_creek_collections(matrix: list[list[Any]], table: _Table) -> None:
    table.section("Dining Tables")
    table.note(
        "Listed table prices do not include finishing. Add the estimated finishing amount for the matching size."
    )
    r = 80
    while r < len(matrix):
        left = _cell(matrix[r], 1)
        right = _cell(matrix[r], 9)
        if _is_collection_title(left) or _is_collection_title(right):
            if _is_collection_title(left):
                _emit_dry_creek_collection(matrix, r, 1, _clean_text(left), table)
            if _is_collection_title(right):
                _emit_dry_creek_collection(matrix, r, 9, _clean_text(right), table)
        r += 1


def _emit_dry_creek_collection(
    matrix: list[list[Any]],
    title_row: int,
    start: int,
    name: str,
    table: _Table,
) -> None:
    header_row = None
    for look in range(title_row + 1, min(title_row + 8, len(matrix))):
        if _clean_text(_cell(matrix[look], start)).casefold() == "size":
            header_row = look
            break
    if header_row is None:
        return
    wood_a = _wood_group_label(matrix, header_row, start + 2)
    wood_b = _wood_group_label(matrix, header_row, start + 5)
    table.section(name)
    table.set_header(["Size", "Leaves", wood_a, wood_b])
    size = ""
    solid_a = ""
    solid_b = ""
    notes: list[str] = []
    look = header_row + 1
    while look < len(matrix):
        first = _clean_text(_cell(matrix[look], start))
        if _is_collection_title(_cell(matrix[look], start)):
            break
        if first and ('"' in first or first.endswith("''")):
            size = first
            solid_a = _price_cell(_cell(matrix[look], start + 1)) if _is_number(_cell(matrix[look], start + 1)) else ""
            solid_b = _price_cell(_cell(matrix[look], start + 4)) if _is_number(_cell(matrix[look], start + 4)) else ""
            if solid_a or solid_b:
                table.add([size, "Solid", solid_a, solid_b], f"{name} {size} solid")
        leaves = _cell(matrix[look], start + 2)
        price_a = _cell(matrix[look], start + 3)
        price_b = _cell(matrix[look], start + 6)
        if size and _is_number(leaves) and (_is_number(price_a) or _is_number(price_b)):
            table.add(
                [size, str(int(Decimal(str(leaves)))), _price_cell(price_a), _price_cell(price_b)],
                f"{name} {size} {leaves}",
            )
        note = ""
        if first.startswith("-") or first.startswith("$"):
            note = first
        else:
            maybe = _clean_text(_cell(matrix[look], start + 2))
            if maybe.startswith("-"):
                note = maybe
            elif first.startswith(" ") or (first and not size and first[:1].isdigit() is False and "leaf" in first.casefold()):
                note = first
        if note:
            notes.append(note.lstrip(" -"))
        look += 1
        if look - header_row > 70:
            break
    # Scope notes to this collection only.
    for note in notes:
        if "1753" in note:
            table.note(f"{name}: drop-leg price pending vendor confirmation.")
        else:
            table.note(f"{name}: {note}" if not note.casefold().startswith(name.casefold()) else note)
    table.close()


# --- D&N Wood Design --------------------------------------------------------

_DN_FINISHED = (6, 10, 14, 18, 22, 26, 30)
_DN_WOOD_COLS = (4, 8, 12, 16, 20, 24, 28)


def _dn_woods(row: list[Any]) -> list[str]:
    labels = []
    for col in _DN_WOOD_COLS:
        text = _clean_text(_cell(row, col))
        if text and "unfinished" not in text.casefold() and text.casefold() not in {"finished", "item#"}:
            labels.append(text)
    return labels


def _dn_finished_prices(row: list[Any], count: int) -> list[Any]:
    return [_cell(row, col) for col in _DN_FINISHED[:count]]


def parse_dn_workbook(path: Path = DN_WORKBOOK) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["dn"]
    rows = _title_rows(spec)
    table = _Table(rows)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        matrix = _sheet_matrix(wb["Prices"])
    finally:
        wb.close()

    woods: list[str] = []
    mirror_name = ""
    last_item = ""
    last_desc = ""
    r = 5
    while r < len(matrix):
        row = matrix[r]
        a = _item_text(_cell(row, 1))
        b = _clean_text(_cell(row, 2))
        section_woods = _dn_woods(row)
        finished = _dn_finished_prices(row, 7)
        has_finished = any(_is_number(v) for v in finished)

        if a.casefold().startswith("note"):
            table.note(b or a)
            r += 1
            continue

        if a.casefold() in {"style a", "style b", "modern style"}:
            table.subhead(a)
            paint = _clean_text(_cell(row, 28))
            header = ["Item #", "Description", *(woods or ["Finished"])]
            if paint and "paint" in paint.casefold():
                header.append("Paint on Maple")
            table.set_header(header)
            r += 1
            continue

        if a.casefold() in {"item#", "item #"}:
            # Shelves rough sawn uses a different finished layout.
            if "unmmixed" in " ".join(_clean_text(v) for v in row).casefold() or any(
                "lake ice" in _clean_text(_cell(row, c)).casefold() for c in range(1, 16)
            ):
                woods = [
                    "Finished",
                    "Unmixed L-O",
                    "Lake Ice Paint and Glaze",
                    "Reclaimed Oak Finished",
                ]
                table.set_header(["Item #", "Description", *woods])
            else:
                paint = _clean_text(_cell(row, 28))
                woods = section_woods or woods or ["Finished"]
                header = ["Item #", "Description", *woods]
                if paint and "paint" in paint.casefold():
                    header.append("Paint on Maple")
                table.set_header(header)
            r += 1
            continue

        if (
            a
            and not has_finished
            and section_woods
            and not any(ch.isdigit() for ch in a)
            and a.casefold() not in {"style a", "style b", "modern style"}
        ):
            table.section(a)
            woods = [w for w in section_woods if "paint" not in w.casefold()]
            r += 1
            continue

        if a and not has_finished and not b and "series" in a.casefold() or (
            a and "collection" in a.casefold() and not has_finished
        ):
            mirror_name = a
            table.subhead(a)
            if not table.header:
                table.set_header(["Item #", "Description", *(woods or ["Finished"])])
            r += 1
            continue

        if a and not has_finished and a.casefold() in {"style a", "style b", "modern style"}:
            table.subhead(a)
            paint = "Paint on Maple"
            table.set_header(["Item #", "Description", *(woods or ["Finished"]), paint])
            r += 1
            continue

        # Mirror size rows have no item number; size is the description.
        if not a and b and has_finished and mirror_name:
            prices = [_price_cell(v) for v in finished[: len(woods or finished)]]
            use_woods = woods or [f"Price {i}" for i in range(1, len(prices) + 1)]
            table.set_header(["Item #", "Description", *(woods or ["Finished"])])
            while len(prices) < len(table.header) - 2:
                prices.append("")
            sku = mirror_name.split()[0]
            table.add([sku, f"{mirror_name}, {b}", *prices[: len(table.header) - 2]], f"{sku} {b}")
            r += 1
            continue

        if a and has_finished:
            desc = b
            if r + 1 < len(matrix):
                nxt_a = _item_text(_cell(matrix[r + 1], 1))
                nxt_b = _clean_text(_cell(matrix[r + 1], 2))
                nxt_finished = any(_is_number(v) for v in _dn_finished_prices(matrix[r + 1], 7))
                if not nxt_a and nxt_b and not nxt_finished and not nxt_b.casefold().startswith("finished price"):
                    desc = f"{desc} {nxt_b}".strip()
            use_woods = woods or ["Finished"]
            adder_notes = []
            # Rough-sawn shelf finished columns: 6, 8, 10, 14
            if table.header and table.header[2:3] == ["Finished"] and "Unmixed" in " ".join(table.header):
                raw = [_cell(row, c) for c in (6, 8, 10, 14)]
                prices = [_price_cell(v) for v in raw]
            else:
                raw_prices = []
                adder_notes = []
                for col in _DN_FINISHED[: len(use_woods)]:
                    label_left = _clean_text(_cell(row, col - 2))
                    if label_left.casefold().startswith("with "):
                        raw_prices.append(None)
                        adder = _as_decimal(_cell(row, col))
                        if adder is not None:
                            adder_notes.append(f"{a}: {label_left} ${adder}")
                    else:
                        raw_prices.append(_cell(row, col))
                prices = [_price_cell(v) for v in raw_prices]
                paint_price = _price_cell(_cell(row, 28))
                if table.header and table.header[-1] == "Paint on Maple":
                    prices.append(paint_price)
            while len(prices) < len(table.header or []) - 2:
                prices.append("")
            if not table.header:
                table.set_header(["Item #", "Description", *use_woods])
            outlier_cols = list(range(2, 2 + len(use_woods)))
            table.add([a, desc, *prices[: len(table.header) - 2]], f"{a} {desc}", outlier_cols=outlier_cols)
            for adder_note in adder_notes:
                table.note(adder_note)
            last_item, last_desc = a, desc
            r += 1
            continue

        # Price printed on the following finish line, such as 4036 and 7850.
        if a and not has_finished and any(ch.isdigit() for ch in a) and r + 1 < len(matrix):
            nxt = matrix[r + 1]
            nxt_finished = _dn_finished_prices(nxt, 7)
            if any(_is_number(v) for v in nxt_finished) and not _item_text(_cell(nxt, 1)):
                finish_note = _clean_text(_cell(nxt, 2))
                desc = f"{b}, {finish_note}" if finish_note else b
                use_woods = woods or ["Finished"]
                prices = [_price_cell(v) for v in nxt_finished[: len(use_woods)]]
                if not table.header:
                    table.set_header(["Item #", "Description", *use_woods])
                table.add([a, desc, *prices], f"{a} {desc}")
                last_item, last_desc = a, desc
                r += 2
                continue
            # Same item repeated with a finish price on this row in a subset of columns.
            if b:
                partial = [_price_cell(v) for v in finished[: len(woods or [1])]]
                if any(partial):
                    table.add([a, b, *partial], f"{a} {b}")
                    r += 1
                    continue

        if a and b and not has_finished and any(ch.isdigit() for ch in a):
            # Partial finished prices, such as painted coffee bars.
            partial_raw = _dn_finished_prices(row, len(woods or _DN_FINISHED))
            if any(_is_number(v) for v in partial_raw) or any(
                _is_number(_cell(row, c)) for c in (6, 10, 14, 18, 22, 26, 30)
            ):
                prices = [_price_cell(v) for v in partial_raw]
                if not table.header:
                    table.set_header(["Item #", "Description", *(woods or ["Finished"])])
                table.add([a, b, *prices], f"{a} {b}")
                r += 1
                continue

        note_bits = []
        if a.casefold().startswith("note"):
            note_bits.append(b or a)
        elif b and not a:
            note_bits.append(b)
        elif a and not has_finished and not section_woods:
            note_bits.append(f"{a} {b}".strip())
        for note in note_bits:
            if last_item and note:
                table.note(note)
            elif note:
                table.note(note)
        r += 1
    table.close()
    return _finish_rows(rows, "D&N Wood Design")


# --- Arista Wood ------------------------------------------------------------

def _arista_chair_tier(desc: str) -> str:
    text = desc.casefold()
    swivel = "swivel" in text
    if "counter" in text and swivel:
        return "counter_swivel"
    if "bar" in text and swivel:
        return "bar_swivel"
    if "counter" in text:
        return "counter"
    if re.search(r"\bbar\b", text):
        return "bar"
    if "arm" in text:
        return "arm"
    return "side"


_CHAIR_TIER_LABELS = (
    ("counter_swivel", "counter side chair w/ swivel"),
    ("bar_swivel", "bar side chair w/ swivel"),
    ("counter", "counter side chair"),
    ("bar", "bar side chair"),
    ("arm", "arm chair"),
    ("side", "side chair"),
)


def _chair_tier_from_label(desc: str) -> str | None:
    text = desc.casefold()
    for tier, label in _CHAIR_TIER_LABELS:
        if text.startswith(label) or text == label:
            return tier
    return None


def parse_arista_workbook(path: Path = ARISTA_WORKBOOK) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["arista"]
    rows = _title_rows(spec)
    table = _Table(rows)
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        _parse_arista_grid(wb["Main Price List"], table, "Main Price List")
        _parse_arista_chairs(wb["Chairs"], table)
        _parse_arista_uph(wb["Uph Chairs"], table)
        _parse_arista_grid(
            wb["Servers (Ala Carte)"],
            table,
            "Servers",
            wood_fallback=["Barnwood and Brown Maple", "Red Oak and Wormy Maple"],
        )
        _parse_arista_grid(
            wb["Field & Stream"],
            table,
            "Field and Stream",
            wood_fallback=["Barnwood", "Rustic Hickory"],
        )
        _parse_arista_kingston(wb["Kingston Living Room"], table)
        _parse_arista_details(wb["Detail Prices"], table)
    finally:
        wb.close()
    table.close()
    return _finish_rows(rows, "Arista Wood")


def _arista_fallback_desc(item: str) -> str:
    glass = re.fullmatch(r"110-1869(\d{2})(\d{2,3})G", item)
    if glass:
        return (
            f"{int(glass.group(1))}'' x {int(glass.group(2))}'' x 30'' "
            'Glass Top 1/2" Tempered Glass'
        )
    counter = re.fullmatch(r"284-(\d{2})(\d{2})(\d{2})", item)
    if counter:
        return (
            f'{int(counter.group(1))}" x {int(counter.group(2))}" x '
            f'{int(counter.group(3))}" Counter Table'
        )
    return item


def _arista_desc(row: list[Any], item: str = "") -> str:
    parts = []
    for col in (4, 3, 6):
        text = _clean_text(_cell(row, col))
        if (
            text
            and text not in parts
            and text != item
            and not _is_number(_cell(row, col))
        ):
            parts.append(text)
    return ", ".join(parts) or _arista_fallback_desc(item)


def _parse_arista_grid(ws, table: _Table, section: str, wood_fallback: list[str] | None = None) -> None:
    matrix = _sheet_matrix(ws)
    table.section(section)
    woods = wood_fallback or ["Barnwood, Rustic White Oak, Rustic Hickory", "Brown Maple, Wormy Maple, Red Oak"]
    header_ready = False

    def header() -> list[str]:
        out = ["Item #", "Description"]
        for wood in woods:
            out.extend([wood, f"{wood} Premium"])
        return out

    for raw in matrix:
        item = _item_text(_cell(raw, 2))
        desc = _arista_desc(raw, item)
        labels = []
        for col in (8, 10, 13, 15):
            text = _clean_text(_cell(raw, col))
            if text and not _is_number(_cell(raw, col)) and any(
                token in text.casefold()
                for token in ("maple", "oak", "barnwood", "walnut", "hickory", "cherry")
            ):
                labels.append(text)
        if len(labels) >= 2 and not (item and re.match(r"^[A-Z0-9]", item) and any(_is_number(_cell(raw, c)) for c in (13, 8))):
            woods = labels[:2]
            header_ready = False
            continue
        wholesale = [_cell(raw, c) for c in (13, 14, 15, 16)]
        display = [_cell(raw, c) for c in (8, 9, 10, 11)]
        prices_raw = wholesale if any(_is_number(v) for v in wholesale) else display
        if item.casefold() in {"item #", "item#", "item"}:
            table.set_header(header())
            header_ready = True
            continue
        if item and re.match(r"^[A-Z0-9]", item) and any(_is_number(v) for v in prices_raw):
            if not header_ready:
                table.set_header(header())
                header_ready = True
            prices = [_price_cell(v) for v in prices_raw]
            while len(prices) < 4:
                prices.append("")
            table.add([item, desc or item, *prices[:4]], f"{item} {desc}")
            continue
        label = item or desc
        if not label:
            continue
        if item and not any(ch.isdigit() for ch in item) and not desc:
            table.subhead(item)
            header_ready = False
        elif desc and not item:
            table.note(desc)
        elif item and re.fullmatch(r"\d{2,}-[A-Z]{2,}[A-Z0-9]*", item) and not any(
            _is_number(v) for v in prices_raw
        ):
            # Dining pages list chair SKUs that are priced on the Chairs sheet.
            continue
        elif item and desc and not any(_is_number(v) for v in prices_raw):
            table.note(f"{item}: {desc}" if desc != item else item)
        elif item:
            table.note(item)


def _chair_price_map(matrix: list[list[Any]], start: int, end: int) -> dict[str, list[Any]]:
    found: dict[str, list[Any]] = {}
    for raw in matrix[start:end]:
        desc = _clean_text(_cell(raw, 3))
        tier = _chair_tier_from_label(desc)
        if not tier:
            continue
        prices = [_cell(raw, c) for c in (13, 14, 15, 16, 17, 18)]
        if not any(_is_number(v) for v in prices):
            prices = [_cell(raw, c) for c in (4, 5, 6, 7, 8, 9)]
        if any(_is_number(v) for v in prices):
            found[tier] = prices
    return found


def _parse_arista_chairs(ws, table: _Table) -> None:
    matrix = _sheet_matrix(ws)
    table.section("Chairs")
    split = next(
        (i for i, raw in enumerate(matrix) if "dayton" in _clean_text(_cell(raw, 2)).casefold()),
        len(matrix),
    )
    priced_start = next(
        (i for i, raw in enumerate(matrix) if _clean_text(_cell(raw, 2)).casefold().startswith("ashford")),
        len(matrix),
    )
    groups = [
        (0, split, "Standard Chairs", ["Barnwood, Rustic White Oak, Rustic Hickory", "Brown Maple, Wormy Maple, Red Oak"], True),
        (split, priced_start, "Dayton, Dover, Hamilton", ["Rustic Walnut", "Rustic White Oak, Rustic Hickory, Brown Maple, Wormy Maple, Red Oak"], True),
        (priced_start, len(matrix), "Additional Chair Styles", ["Barnwood, Rustic White Oak, Rustic Hickory", "Brown Maple, Wormy Maple, Red Oak"], False),
    ]
    for start, end, title, woods, mapped in groups:
        table.subhead(title)
        price_map = _chair_price_map(matrix, start, end) if mapped else {}
        header = ["Item #", "Description"]
        for wood in woods:
            header.extend([wood, f"{wood} Premium"])
        header.extend(["Fabric Add", "Leather Add"])
        table.set_header(header)
        current_woods = woods
        for raw in matrix[start:end]:
            item = _item_text(_cell(raw, 2))
            desc = _clean_text(_cell(raw, 3))
            labels = []
            for col in (4, 6, 13, 15):
                text = _clean_text(_cell(raw, col))
                if text and not _is_number(_cell(raw, col)) and any(
                    token in text.casefold() for token in ("maple", "oak", "barnwood", "walnut", "hickory")
                ):
                    labels.append(text)
            if len(labels) >= 2 and not (item and item[:1].isdigit()):
                current_woods = labels[:2]
                header = ["Item #", "Description"]
                for wood in current_woods:
                    header.extend([wood, f"{wood} Premium"])
                header.extend(["Fabric Add", "Leather Add"])
                table.set_header(header)
            own = [_cell(raw, c) for c in (13, 14, 15, 16, 17, 18)]
            if not any(_is_number(v) for v in own):
                own = [_cell(raw, c) for c in (4, 5, 6, 7, 8, 9)]
            if item and item[:1].isdigit() and desc:
                prices_raw = own if any(_is_number(v) for v in own) else price_map.get(_arista_chair_tier(desc), [])
                if not any(_is_number(v) for v in prices_raw):
                    continue
                prices = [_price_cell(v) for v in prices_raw]
                while len(prices) < 6:
                    prices.append("")
                table.add([item, desc, *prices[:6]], f"{item} {desc}")
            elif desc and not item and "available" in desc.casefold():
                table.note(desc)
            elif item and not item[:1].isdigit():
                table.subhead(item)


def _parse_arista_uph(ws, table: _Table) -> None:
    matrix = _sheet_matrix(ws)
    table.section("Upholstered Chairs")
    six = [
        "Item #",
        "Description",
        "Standard Fabric, Standard Finish",
        "Standard Fabric, Premium Finish",
        "Premium Fabric, Standard Finish",
        "Premium Fabric, Premium Finish",
        "Leather, Standard Finish",
        "Leather, Premium Finish",
    ]
    four = six[:6]
    table.set_header(six)
    use_six = True
    for raw in matrix:
        item = _item_text(_cell(raw, 2))
        desc = _clean_text(_cell(raw, 3))
        prices_raw = [_cell(raw, c) for c in (13, 14, 15, 16, 17, 18)]
        if not any(_is_number(v) for v in prices_raw):
            prices_raw = [_cell(raw, c) for c in (5, 6, 7, 8, 9, 10)]
        if item and item[:1].isdigit() and any(_is_number(v) for v in prices_raw):
            leather = any(_is_number(v) for v in prices_raw[4:6])
            if leather != use_six:
                use_six = leather
                table.set_header(six if use_six else four)
            width = 6 if use_six else 4
            prices = [_price_cell(v) for v in prices_raw[:width]]
            while len(prices) < width:
                prices.append("")
            table.add([item, desc, *prices], f"{item} {desc}")
            continue
        note = _clean_text(_cell(raw, 2) or _cell(raw, 5) or _cell(raw, 3))
        if note and ("add" in note.casefold() or "not available" in note.casefold()):
            table.note(note)
        elif item and not item[:1].isdigit():
            table.subhead(item)


def _parse_arista_kingston(ws, table: _Table) -> None:
    matrix = _sheet_matrix(ws)
    table.section("Kingston Living Room")
    table.set_header(
        [
            "Item #",
            "Description",
            "Standard Fabric, Standard Finish",
            "Standard Fabric, Premium Finish",
            "Premium Fabric, Standard Finish",
            "Premium Fabric, Premium Finish",
        ]
    )
    for raw in matrix:
        item = _item_text(_cell(raw, 2))
        desc = _clean_text(_cell(raw, 4) or _cell(raw, 3))
        prices_raw = [_cell(raw, c) for c in (13, 14, 15, 16)]
        if not any(_is_number(v) for v in prices_raw):
            prices_raw = [_cell(raw, c) for c in (8, 9, 10, 11)]
        if item and item[:1].isdigit() and any(_is_number(v) for v in prices_raw):
            table.add([item, desc, *[_price_cell(v) for v in prices_raw]], f"{item} {desc}")
        elif item and not any(ch.isdigit() for ch in item):
            table.subhead(item)


def _parse_arista_details(ws, table: _Table) -> None:
    matrix = _sheet_matrix(ws)
    table.section("Detail Options")
    table.set_header(["Option", "Detail", "Price"])
    for raw in matrix:
        label = _clean_text(_cell(raw, 1) or _cell(raw, 3))
        price = _cell(raw, 4)
        if not label or _skip_note(label):
            continue
        if _is_number(price):
            table.add([label, "Option", _price_cell(price)], label)
        elif isinstance(price, str) and "no upcharge" in price.casefold():
            table.add([label, "Option", "N/C"], label)
        else:
            table.note(label)


# --- build ------------------------------------------------------------------

def default_sources(key: str) -> list[Path]:
    if key == "cupola":
        return [CUPOLA_WORKBOOK, CUPOLA_LUX_WORKBOOK]
    if key == "dry-creek":
        return [DRY_CREEK_HALL, DRY_CREEK_TABLES]
    if key == "dn":
        return [DN_WORKBOOK]
    if key == "arista":
        return [ARISTA_WORKBOOK]
    raise KeyError(key)


def parse_builder(key: str) -> list[ProcessedRow]:
    if key == "cupola":
        return parse_cupola_workbook()
    if key == "dry-creek":
        return parse_dry_creek_workbooks()
    if key == "dn":
        return parse_dn_workbook()
    if key == "arista":
        return parse_arista_workbook()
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
