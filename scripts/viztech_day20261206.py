"""Day-pack (2026-12-06) Viztech parse rules.

Prestige Furniture, Quad M Rustics, Quality Fabrications, Rainbow Bedding,
and Rock Country Furniture. Day-specific parsing lives here so the shared
engine stays a dispatch hook.

Finished wholesale only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another. A markup box that is not the vendor's
wholesale setting is not a price source. When that setting cannot be
confirmed, no prices are published and the multiplier is not applied.

Rainbow Bedding is recognized so its date is explicit. The live catalog is
newer, so this pack does not publish a Rainbow book.

Rock Country collections that are unfinished with no finish upcharge are not
priced. Mobile Murphy's finished wholesale is that wood's own unfinished
price plus the category-1 finish for that size.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from decimal import Decimal, ROUND_UP
from pathlib import Path

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import (
    EMAIL_RE,
    PHONE_NUMBER_RE,
    STREET_LINE_RE,
    ZIP_STATE_RE,
    is_builder_contact_text,
    is_dealer_terms_text,
)
from scripts import price_list_date as _price_list_date
from scripts.finished_only import drop_unfinished_note_text
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import ViztechBuildResult

DAY20261206_PROFILE_BUILDERS = frozenset(
    {
        "Prestige Furniture",
        "Quad M Rustics",
        "Quality Fabrications",
        "Rainbow Bedding",
        "Rock Country Furniture",
    }
)

PRESTIGE_NOTE = (
    "Nov 25, 2026 update had no price changes; Rustic Walnut added."
)

_ROCK_ORDER = (
    ("murphy", "Mobile Murphy's"),
    ("yukon", "Yukon"),
    ("legacy", "Legacy"),
    ("beaumont", "Beaumont"),
    ("youth", "Youth"),
    ("edgewood", "Edgewood"),
)

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_MONTH_YEAR_RE = re.compile(
    r"(January|February|March|April|May|June|July|August|September|"
    r"October|November|December)\s*(20\d{2})",
    re.I,
)
_ROUND_SRC_RE = re.compile(
    r"^=ROUND\(\$?([A-Z]{1,3})\$?(\d+)\*\((?:1\+)?(?:'[^']+'!|MARKUP!)\$?[A-Z]+\$?\d+\),0\)$",
    re.I,
)
_TIMES_MARKUP_RE = re.compile(
    r"^=\$?([A-Z]{1,3})\$?(\d+)\*(?:MARKUP!\$B\$\d+|MARKUP)$",
    re.I,
)
_COST_PERCENT_RE = re.compile(
    r"\badd\s+(\d+(?:\.\d+)?)\s*%\s+to\s+(?:the\s+)?(?:standard\s+)?costs?\b",
    re.I,
)
_FORBIDDEN_LINE_RE = re.compile(r"\b(?:password|https?://|www\.)|\bviztech\b", re.I)
_PRICE_LIST_LINE_RE = re.compile(
    r"price\s*list|prices?\s+effective|table\s+of\s+contents",
    re.I,
)
_CODE_RE = re.compile(r"^(?:[A-Z]{1,5}-?\d|\d{3,4}-\d)", re.I)
_ITEM_HDR_RE = re.compile(r"^item\s*#?$|^item\s*number$", re.I)
_ROCK_CODE_RE = re.compile(r"^[A-Z]{1,5}(?:-[A-Z0-9\"']+)+$", re.I)
_MONEY_TEXT_RE = re.compile(r"\$(\d+(?:\.\d+)?)")
_DIM_RE = re.compile(r"\d")
_ONE = Decimal("1")
_ZERO = Decimal("0")
_FACTOR_DUST = Decimal("0.0000001")
_UNFINISHED_SECTION = "No finished prices are listed for this collection."
_FINISH_INCLUDED = "Category 1 finish included."


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261206_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def index_note(builder_name: str) -> str | None:
    if normalize_builder_name(builder_name).casefold() == "prestige furniture":
        return PRESTIGE_NOTE
    return None


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars."""
    product = Decimal(str(amount)) * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def _money(amount: Decimal | int | float | str, multiplier: float) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)


def _positive(value: object) -> bool:
    return _is_number(value) and Decimal(str(value)) > 0


def _as_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    text = str(value).replace("\u00a0", " ").replace("\u202f", " ")
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    return re.sub(r"[ \t]+", " ", text).strip()


def _factor_is(value: object, target: Decimal) -> bool:
    return _is_number(value) and abs(Decimal(str(value)) - target) <= _FACTOR_DUST


def _header_label(value: object) -> str:
    raw = "" if value is None else str(value).replace("\u00a0", " ")
    lines = [re.sub(r"\s+", " ", part).strip(" ,/") for part in raw.splitlines()]
    lines = [part for part in lines if part]
    merged: list[str] = []
    for line in lines:
        if merged and line.casefold() in {"upcharge", "up charge"}:
            merged[-1] = f"{merged[-1]} {line}"
        else:
            merged.append(line)
    return ", ".join(merged)


def _plain(text: str) -> str:
    cleaned = clean_pdf_plain_text(text or "")
    cleaned = cleaned.replace("\u2019", "'").replace("\u2018", "'")
    cleaned = cleaned.replace("\n", " ")
    return re.sub(r"\s+", " ", cleaned).strip()


def _is_street_text(text: str) -> bool:
    return bool(STREET_LINE_RE.search(text or ""))


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and unfinished-only language."""
    if not text or not str(text).strip():
        return ""
    raw = _plain(str(text))
    if not raw or _PRICE_LIST_LINE_RE.search(raw):
        return ""
    if re.search(r"wholesale|\bdealers?\b|call\s+for|\bcontact\b|\bfax\b", raw, re.I):
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = _COST_PERCENT_RE.sub(lambda m: f"+{m.group(1)}%", cleaned)
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    if (
        is_dealer_terms_text(cleaned)
        or is_builder_contact_text(cleaned)
        or _FORBIDDEN_LINE_RE.search(cleaned)
        or ZIP_STATE_RE.search(cleaned)
        or EMAIL_RE.search(cleaned)
        or PHONE_NUMBER_RE.search(cleaned)
        or _is_street_text(cleaned)
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|\bfax\b|\bcontact\b", cleaned, re.I):
        return ""

    def _repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(whole) if not cents else Decimal(f"{whole}.{cents}")
        if amount <= 0:
            return match.group(0)
        return f"${retail_from_amount(amount, multiplier):,}"

    cleaned = DOLLAR_RE.sub(_repl, cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _subhead_or_prose(text: str) -> ProcessedRow:
    if (
        len(text) <= 48
        and "$" not in text
        and "%" not in text
        and not re.search(
            r"\b(?:if|specify|please|price|with|option|available|included|add|use)\b",
            text,
            re.I,
        )
    ):
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


def _load(path: Path):
    return openpyxl.load_workbook(path, data_only=False)


def _sheet_map(path: Path) -> dict[str, object]:
    wb = _load(path)
    return {name.casefold(): name for name in wb.sheetnames}, wb


def _resolve_amount(ws, value: object) -> Decimal | None:
    """Wholesale from a display cell.

    A formula is used only when it points at one numeric cell. Sums and
    other formulas are derived and are not prices.
    """
    if isinstance(value, str) and value.startswith("="):
        compact = re.sub(r"\s+", "", value)
        match = _ROUND_SRC_RE.match(compact) or _TIMES_MARKUP_RE.match(compact)
        if not match:
            return None
        source = ws[f"{match.group(1).upper()}{match.group(2)}"].value
        if isinstance(source, str) or not _positive(source):
            return None
        return Decimal(str(source))
    if _positive(value):
        return Decimal(str(value))
    return None


def _mmddyyyy_suffix(path: Path) -> _date_cls | None:
    match = _MMDDYYYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return _date_cls(year, month, day)
    except ValueError:
        return None


def _mmddyy_suffix(path: Path) -> _date_cls | None:
    if _mmddyyyy_suffix(path) is not None:
        return None
    match = _MMDDYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return _date_cls(2000 + year, month, day)
    except ValueError:
        return None


def _iter_sheet_text(path: Path):
    suffix = path.suffix.lower()
    if suffix == ".xls":
        import xlrd

        book = xlrd.open_workbook(str(path))
        for name in book.sheet_names():
            sheet = book.sheet_by_name(name)
            for r in range(min(sheet.nrows, 80)):
                for c in range(min(sheet.ncols, 16)):
                    cell = sheet.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_TEXT and str(cell.value).strip():
                        yield str(cell.value)
        return
    wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows(max_row=80, max_col=16):
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.strip() and not cell.value.startswith("="):
                        yield cell.value
    finally:
        wb.close()


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Newest of a printed date, MMDDYYYY, MMDDYY, MMYY, or MonthYYYY.

    A bare catalog year does not replace a more specific stamp. An 8-digit
    stamp is not also read as a month stamp.
    """
    found: list[_date_cls] = []
    for path in files:
        for stamped in (_mmddyyyy_suffix(path), _mmddyy_suffix(path)):
            if stamped is not None:
                found.append(stamped)
        if _mmddyyyy_suffix(path) is None and _mmddyy_suffix(path) is None:
            month_stamp = _price_list_date.mmyy_from_path(path)
            if month_stamp is not None:
                found.append(month_stamp)
        month_year = _MONTH_YEAR_RE.search(path.name)
        if month_year is not None:
            parsed_name = _price_list_date._month_day_year(
                month_year.group(1), 1, int(month_year.group(2))
            )
            if parsed_name is not None:
                found.append(parsed_name)
        named = _price_list_date._price_list_date_from_upload_name(path)
        if named is not None:
            found.append(named)
        try:
            texts = list(_iter_sheet_text(path))
        except Exception:
            texts = []
        for text in texts:
            parsed = _price_list_date.parse_price_list_phrase(text)
            if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", text):
                found.append(parsed)
    return max(found) if found else None


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    if key == "prestige furniture":
        return _detect_prestige(path)
    if key == "quad m rustics":
        return _detect_quad(path)
    if key == "quality fabrications":
        return _detect_quality(path)
    if key == "rock country furniture":
        return _detect_rock(path)
    if key == "rainbow bedding":
        return "wholesale"
    return "unknown"


def _detect_prestige(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "markup" not in names:
            return "unknown"
        if _factor_is(wb[names["markup"]]["A1"].value, _ONE):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_quad(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "markup" not in names:
            return "unknown"
        if _factor_is(wb[names["markup"]]["B12"].value, _ONE):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_quality(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        sheet = names.get("mark up!")
        if sheet is None:
            return "unknown"
        ws = wb[sheet]
        if _factor_is(ws["D25"].value, _ZERO) and _factor_is(ws["D28"].value, _ZERO):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _rock_title(path: Path) -> str:
    folded = path.name.casefold()
    for token, title in _ROCK_ORDER:
        if token in folded:
            return title
    return "Price list"


def _rock_sort_key(path: Path) -> tuple[int, str]:
    wanted = ("yukon", "legacy", "beaumont", "murphy", "youth", "edgewood")
    folded = path.name.casefold()
    for index, token in enumerate(wanted):
        if token in folded:
            return (index, path.name)
    return (len(wanted), path.name)


def _workbook_matrices(path: Path) -> dict[str, list[list]]:
    if path.suffix.lower() == ".xlsx":
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            sheets: dict[str, list[list]] = {}
            for name in wb.sheetnames:
                sheets[name] = [
                    [cell.value for cell in row] for row in wb[name].iter_rows()
                ]
            return sheets
        finally:
            wb.close()
    import xlrd

    book = xlrd.open_workbook(str(path))
    try:
        sheets = {}
        for name in book.sheet_names():
            sheet = book.sheet_by_name(name)
            rows: list[list] = []
            for r in range(sheet.nrows):
                row = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
            sheets[name] = rows
        return sheets
    finally:
        book.release_resources()


def _markup_factor(rows: list[list]) -> object | None:
    for index, row in enumerate(rows[:-1]):
        for col, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip().casefold() == "markup":
                below = rows[index + 1][col] if col < len(rows[index + 1]) else None
                if _is_number(below):
                    return below
    return None


def _detect_rock(path: Path) -> str:
    sheets = _workbook_matrices(path)
    markup_name = next((name for name in sheets if "markup" in name.casefold()), None)
    product_name = next((name for name in sheets if "markup" not in name.casefold()), None)
    if markup_name is None or product_name is None:
        return "unknown"
    rows = sheets[product_name]
    titled = any(
        isinstance(cell, str) and re.search(r"unfinished\s+price\s+list", cell, re.I)
        for row in rows[:15]
        for cell in row
    )
    factor = _markup_factor(sheets[markup_name])
    if titled and factor is not None and (
        _factor_is(factor, _ZERO) or _factor_is(factor, _ONE)
    ):
        return "wholesale"
    return "unknown"


def _emit_note(out: list[ProcessedRow], text: str, multiplier: float, seen: set[str]) -> None:
    bit = customer_text(text, multiplier)
    if not bit:
        return
    key = bit.casefold()
    if key in seen:
        return
    seen.add(key)
    out.append(_subhead_or_prose(bit))


def _parse_prestige(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Prestige Furniture") != "wholesale":
        return []
    wb = _load(path)
    try:
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        for name in wb.sheetnames:
            if name.casefold() == "markup":
                continue
            parsed = _parse_prestige_sheet(wb[name], name, multiplier, seen)
            out.extend(parsed)
        return out
    finally:
        wb.close()


def _parse_prestige_sheet(ws, sheet_name: str, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    header_row = None
    header_index = None
    for index, row in enumerate(ws.iter_rows(max_row=min(ws.max_row or 1, 8)), start=1):
        values = [cell.value for cell in row]
        if any(_ITEM_HDR_RE.match(_as_text(value)) for value in values[:2]):
            header_row = values
            header_index = index
            break
        if index == 1 and not any(_resolve_amount(ws, cell.value) for cell in row):
            header_row = values
            header_index = index
            break
    if header_row is None or header_index is None:
        return []
    item_col = 0
    if _ITEM_HDR_RE.match(_as_text(header_row[0]) if header_row else ""):
        desc_col = 1
        code_col: int | None = 0
    else:
        desc_col = 0
        code_col = None
    size_col = next(
        (
            index
            for index, value in enumerate(header_row)
            if _as_text(value).casefold() in {"size", "dimensions"}
        ),
        None,
    )
    skip_cols = {item_col, desc_col}
    if code_col is not None:
        skip_cols.add(code_col)
    if size_col is not None:
        skip_cols.add(size_col)
    labeled = [
        index
        for index, value in enumerate(header_row)
        if index not in skip_cols and _header_label(value)
    ]
    price_cols = []
    for col in labeled:
        for excel_row in range(header_index + 1, (ws.max_row or 1) + 1):
            if _resolve_amount(ws, ws.cell(excel_row, col + 1).value) is not None:
                price_cols.append(col)
                break
    if not price_cols:
        return []
    labels = [_header_label(header_row[col]) for col in price_cols]
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SUBHEAD, [_plain(sheet_name) or sheet_name])]
    header_open = False
    has_size = size_col is not None and any(
        _plain(_as_text(ws.cell(r, size_col + 1).value))
        for r in range(header_index + 1, (ws.max_row or 1) + 1)
    )

    def _open_header() -> None:
        nonlocal header_open
        if header_open:
            return
        header = []
        if code_col is not None:
            header.append("Item")
        header.append("Description")
        if has_size:
            header.append("Size")
        header.extend(labels)
        out.append(ProcessedRow(RowKind.WIDE, header))
        header_open = True

    for excel_row in range(header_index + 1, (ws.max_row or 1) + 1):
        amounts = [
            _resolve_amount(ws, ws.cell(excel_row, col + 1).value) for col in price_cols
        ]
        if any(amount is not None for amount in amounts):
            _open_header()
            code = _plain(_as_text(ws.cell(excel_row, code_col + 1).value)) if code_col is not None else ""
            desc = customer_text(_as_text(ws.cell(excel_row, desc_col + 1).value), multiplier)
            cells: list[str] = []
            if code_col is not None:
                cells.append(code)
            cells.append(desc)
            if has_size and size_col is not None:
                cells.append(_plain(_as_text(ws.cell(excel_row, size_col + 1).value)))
            cells.extend(_money(amount, multiplier) if amount is not None else "" for amount in amounts)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        texts = [
            _as_text(ws.cell(excel_row, col).value)
            for col in range(1, min(ws.max_column or 1, 8) + 1)
            if _as_text(ws.cell(excel_row, col).value)
            and not str(ws.cell(excel_row, col).value).startswith("=")
        ]
        if not texts:
            continue
        if any(_ITEM_HDR_RE.match(text) for text in texts):
            continue
        before = len(out)
        _emit_note(out, texts[0], multiplier, seen)
        if len(out) > before:
            header_open = False
    if not any(row.kind == RowKind.WIDE for row in out):
        return []
    return out


def _second_item_column(ws) -> int | None:
    found: list[int] = []
    for row in ws.iter_rows(max_row=min(ws.max_row or 1, 30), max_col=ws.max_column or 1):
        for cell in row:
            if isinstance(cell.value, str) and _ITEM_HDR_RE.match(cell.value.strip()):
                if cell.column not in found:
                    found.append(cell.column)
    if len(found) >= 2:
        return found[1]
    return None


def _parse_quad(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Quad M Rustics") != "wholesale":
        return []
    wb = _load(path)
    try:
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        for name in wb.sheetnames:
            if name.casefold() == "markup":
                continue
            out.extend(_parse_quad_sheet(wb[name], multiplier, seen))
        return out
    finally:
        wb.close()


def _parse_quad_sheet(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    split = _second_item_column(ws)
    max_col = (split - 1) if split else (ws.max_column or 1)
    out: list[ProcessedRow] = []
    pending: list[list] = []
    header: dict | None = None
    block: list[dict] = []

    def _row_values(excel_row: int) -> list:
        return [ws.cell(excel_row, col).value for col in range(1, max_col + 1)]

    def _flush() -> None:
        nonlocal block
        if not block or header is None:
            block = []
            return
        price_cols = [
            col
            for col in header["price_cols"]
            if any(item["amounts"].get(col) is not None for item in block)
        ]
        if not price_cols:
            block = []
            return
        labels = [header["labels"].get(col) or "Price" for col in price_cols]
        out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Size", *labels]))
        for item in block:
            cells = [item["code"], item["desc"], item["size"]]
            cells.extend(
                _money(item["amounts"][col], multiplier) if item["amounts"].get(col) is not None else ""
                for col in price_cols
            )
            out.append(ProcessedRow(RowKind.WIDE, cells))
        block = []

    def _labels_from(rows: list[list], header_values: list) -> dict[int, str]:
        labels: dict[int, str] = {}
        for values in rows + [header_values]:
            for index, value in enumerate(values):
                label = _header_label(value)
                folded = label.casefold()
                if not label or folded in {"item", "item #", "item#", "description", "w", "l", "d", "h"}:
                    if folded == "price" and index not in labels:
                        labels[index] = "Price"
                    continue
                if index >= 2:
                    labels[index] = label
        return labels

    for excel_row in range(1, (ws.max_row or 0) + 1):
        values = _row_values(excel_row)
        code = _as_text(values[0]) if values else ""
        if _ITEM_HDR_RE.match(code):
            _flush()
            dim_cols = [
                index
                for index, value in enumerate(values)
                if _as_text(value).casefold() in {"w", "l", "d", "h"}
            ]
            labels = _labels_from(pending, values)
            price_cols = sorted(
                index for index in labels if index not in dim_cols and index >= 2
            )
            header = {"dim_cols": dim_cols, "labels": labels, "price_cols": price_cols}
            pending = []
            continue
        if header is not None and _CODE_RE.match(code):
            amounts = {
                col: _resolve_amount(ws, ws.cell(excel_row, col + 1).value)
                for col in header["price_cols"]
            }
            if not any(amount is not None for amount in amounts.values()):
                continue
            size_bits = [
                _plain(_as_text(values[col]))
                for col in header["dim_cols"]
                if col < len(values) and _plain(_as_text(values[col]))
            ]
            block.append(
                {
                    "code": _plain(code),
                    "desc": customer_text(_as_text(values[1]) if len(values) > 1 else "", multiplier),
                    "size": " x ".join(size_bits),
                    "amounts": amounts,
                }
            )
            continue
        _flush()
        note_bits = []
        for index in range(min(2, len(values))):
            text = _as_text(values[index])
            if text and not str(values[index]).startswith("=") and not _ITEM_HDR_RE.match(text):
                note_bits.append(text)
        if note_bits:
            _emit_note(out, " ".join(note_bits), multiplier, seen)
        pending.append(values)
    _flush()
    return out


def _quality_header_row(values: list) -> bool:
    labels = [_header_label(value).casefold() for value in values[:12]]
    if any(label in {"d", "w", "h"} for label in labels):
        return True
    blob = " ".join(labels)
    return any(token in blob for token in ("red oak", "yardage", "any wood", "upcharge"))


def _parse_quality(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Quality Fabrications") != "wholesale":
        return []
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        if "customization" in names:
            out.extend(_parse_quality_options(wb[names["customization"]], multiplier, seen))
        if "wholesale" in names:
            out.extend(_parse_quality_wholesale(wb[names["wholesale"]], multiplier, seen))
        return out
    finally:
        wb.close()


def _parse_quality_options(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SUBHEAD, ["Customization"])]
    for excel_row in range(1, (ws.max_row or 0) + 1):
        for start, end in ((1, 3), (4, 7)):
            price_at = None
            amount = None
            for col in range(start, end + 1):
                resolved = _resolve_amount(ws, ws.cell(excel_row, col).value)
                if resolved is not None:
                    price_at = col
                    amount = resolved
                    break
            texts = []
            for col in range(start, end + 1):
                if col == price_at:
                    continue
                text = _as_text(ws.cell(excel_row, col).value)
                if text and not str(ws.cell(excel_row, col).value).startswith("="):
                    texts.append(text)
            if amount is not None and price_at is not None:
                label = customer_text(" ".join(texts), multiplier) or "Add"
                unit = ""
                nxt = _as_text(ws.cell(excel_row + 1, start).value) if excel_row < (ws.max_row or 0) else ""
                if re.search(r"add\s+per", nxt, re.I) and not re.search(r"\bper\b", label, re.I):
                    extra = customer_text(nxt, multiplier)
                    if extra:
                        label = f"{label}, {extra}"
                line = f"{label}: {_money(amount, multiplier)}"
                key = line.casefold()
                if key not in seen:
                    seen.add(key)
                    out.append(ProcessedRow(RowKind.PROSE, [line]))
                continue
            if texts:
                _emit_note(out, " ".join(texts), multiplier, seen)
    if not any(row.kind == RowKind.PROSE for row in out):
        return []
    return out


def _parse_quality_wholesale(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    header_open = False
    price_cols: list[int] = []
    dim_cols: list[int] = []
    yard_cols: list[int] = []
    labels: list[str] = []

    def _open_header() -> None:
        nonlocal header_open
        if header_open:
            return
        header = ["Description"]
        if dim_cols:
            header.extend(_header_label(ws.cell(header_excel, col + 1).value) or "Size" for col in dim_cols)
        header.extend(labels)
        if yard_cols:
            header.append("Yardage")
        out.append(ProcessedRow(RowKind.WIDE, header))
        header_open = True

    header_excel = 1
    for excel_row in range(1, (ws.max_row or 0) + 1):
        values = [ws.cell(excel_row, col).value for col in range(1, 13)]
        if _quality_header_row(values):
            header_excel = excel_row
            dim_cols = [
                index
                for index, value in enumerate(values)
                if _header_label(value).casefold() in {"d", "w", "h"}
            ]
            yard_cols = [
                index
                for index, value in enumerate(values)
                if "yardage" in _header_label(value).casefold()
            ]
            price_cols = []
            labels = []
            for index, value in enumerate(values):
                label = _header_label(value)
                if index in dim_cols or index in yard_cols or index == 0 or not label:
                    continue
                if label.casefold() in {"d", "w", "h"}:
                    continue
                price_cols.append(index)
                labels.append(label)
            header_open = False
            name = _as_text(values[0])
            if name and "series" in name.casefold():
                _emit_note(out, name, multiplier, seen)
            continue
        amounts = [
            _resolve_amount(ws, ws.cell(excel_row, col + 1).value) for col in price_cols
        ]
        second = _as_text(values[1]) if len(values) > 1 else ""
        is_product = any(amount is not None for amount in amounts) and second.casefold() not in {
            "add",
            "n/a",
            "na",
        }
        if is_product:
            _open_header()
            cells = [customer_text(_as_text(values[0]), multiplier)]
            for col in dim_cols:
                cells.append(_plain(_as_text(values[col]) if col < len(values) else ""))
            cells.extend(_money(amount, multiplier) if amount is not None else "" for amount in amounts)
            if yard_cols:
                yard = _plain(_as_text(values[yard_cols[0]]) if yard_cols[0] < len(values) else "")
                cells.append(yard)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        if any(_resolve_amount(ws, ws.cell(excel_row, col).value) for col in range(1, 13)):
            _emit_quality_options(out, ws, excel_row, multiplier, seen)
            header_open = False
            continue
        texts = [
            _as_text(value)
            for value in values
            if _as_text(value) and not str(value).startswith("=")
        ]
        if not texts:
            continue
        before = len(out)
        _emit_note(out, texts[0] if len(texts) == 1 else " ".join(texts[:2]), multiplier, seen)
        if len(out) > before:
            header_open = False
    return out


def _emit_quality_options(out, ws, excel_row: int, multiplier: float, seen: set[str]) -> None:
    pending: list[str] = []
    for col in range(1, 13):
        value = ws.cell(excel_row, col).value
        amount = _resolve_amount(ws, value)
        if amount is not None:
            label = customer_text(" ".join(pending), multiplier) or "Add"
            unit = _as_text(ws.cell(excel_row, col + 1).value)
            if unit.startswith("=") or _resolve_amount(ws, ws.cell(excel_row, col + 1).value) is not None:
                unit = ""
            unit = customer_text(unit, multiplier)
            line = f"{label}: {_money(amount, multiplier)}"
            if unit and len(unit) < 32:
                line = f"{line} {unit}"
            key = line.casefold()
            if key not in seen:
                seen.add(key)
                out.append(ProcessedRow(RowKind.PROSE, [line]))
            pending = []
            continue
        text = _as_text(value)
        if text and not str(value).startswith("="):
            pending.append(text)


def _finish_map(rows: list[list]) -> dict[str, Decimal]:
    found: dict[str, Decimal] = {}
    started = False
    for row in rows:
        blob = " ".join(_as_text(cell) for cell in row)
        if re.search(r"finishing\s+cost", blob, re.I):
            started = True
            continue
        if not started:
            continue
        label = _as_text(row[0]).casefold() if row else ""
        amount = None
        for cell in row[1:4]:
            match = _MONEY_TEXT_RE.search(_as_text(cell))
            if match:
                amount = Decimal(match.group(1))
                break
        if amount is None or amount <= 0 or not label:
            continue
        if "twin" in label:
            found["twin xl"] = amount
        elif label.startswith("king"):
            found["king"] = amount
        elif label.startswith("queen"):
            found["queen"] = amount
        elif label.startswith("full"):
            found["full"] = amount
    return found


def _size_key(text: str) -> str | None:
    folded = text.casefold().strip()
    if "twin" in folded:
        return "twin xl"
    if folded.startswith("king"):
        return "king"
    if folded.startswith("queen"):
        return "queen"
    if folded.startswith("full"):
        return "full"
    return None


def _rock_product_rows(path: Path) -> list[list]:
    sheets = _workbook_matrices(path)
    name = next(sheet for sheet in sheets if "markup" not in sheet.casefold())
    return sheets[name]


def _parse_rock(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Rock Country Furniture") != "wholesale":
        return []
    rows = _rock_product_rows(path)
    finish = _finish_map(rows)
    if not finish:
        return [ProcessedRow(RowKind.PROSE, [_UNFINISHED_SECTION])]
    return _parse_rock_matrix(rows, multiplier, finish)


def _parse_rock_matrix(rows: list[list], multiplier: float, finish: dict[str, Decimal]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = [ProcessedRow(RowKind.PROSE, [_FINISH_INCLUDED])]
    seen: set[str] = set()
    band: list[list] = []
    labels: dict[int, str] = {}
    header_open = False

    def _labels_from(band_rows: list[list]) -> dict[int, str]:
        found: dict[int, str] = {}
        width = max((len(row) for row in band_rows), default=0)
        for col in range(3, width):
            parts: list[str] = []
            for row in band_rows:
                if col >= len(row):
                    continue
                text = _plain(_as_text(row[col]))
                if not text or text.casefold() in {"only", "item", "description", "dimensions"}:
                    continue
                if text not in parts:
                    parts.append(text)
            if parts:
                found[col] = ", ".join(parts)
        return found

    for row in rows:
        blob = " ".join(_as_text(cell) for cell in row)
        if re.search(r"finishing\s+cost", blob, re.I):
            break
        code = _plain(_as_text(row[0])) if row else ""
        numbers = {
            index: Decimal(str(cell))
            for index, cell in enumerate(row)
            if index >= 3 and _positive(cell) and not isinstance(cell, str)
        }
        if _ROCK_CODE_RE.match(code) and numbers:
            if band:
                labels = _labels_from(band)
                band = []
                header_open = False
            size = _size_key(_as_text(row[1]) if len(row) > 1 else "")
            adder = finish.get(size or "")
            if adder is None:
                continue
            cols = [col for col in sorted(labels) if col in numbers or col in labels]
            priced = [col for col in cols if col in numbers]
            if not priced:
                continue
            if not header_open:
                out.append(
                    ProcessedRow(
                        RowKind.WIDE,
                        ["Item", "Description", "Dimensions", *[labels[col] for col in cols]],
                    )
                )
                header_open = True
            desc = customer_text(_as_text(row[1]) if len(row) > 1 else "", multiplier)
            dims = _plain(_as_text(row[2]) if len(row) > 2 else "")
            cells = [code, desc, dims]
            for col in cols:
                if col not in numbers:
                    cells.append("")
                    continue
                cells.append(_money(numbers[col] + adder, multiplier))
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        woodish = any(
            _plain(_as_text(cell))
            and _plain(_as_text(cell)).casefold() not in {"only"}
            for index, cell in enumerate(row)
            if index >= 3
        )
        if code.casefold() == "item" or (woodish and not code):
            band.append(row)
            continue
        if woodish and code and not _ROCK_CODE_RE.match(code):
            band.append(row)
        if code and code.casefold() != "item":
            if band and not _ROCK_CODE_RE.match(code):
                labels = _labels_from(band)
                band = []
                header_open = False
            before = len(out)
            _emit_note(out, code, multiplier, seen)
            if len(out) > before:
                header_open = False
    if not any(row.kind == RowKind.WIDE for row in out):
        return []
    return out


def _parse_rainbow(path: Path, multiplier: float) -> list[ProcessedRow]:
    del path, multiplier
    return []


def _section_title(path: Path, builder_name: str) -> str:
    if normalize_builder_name(builder_name).casefold() == "rock country furniture":
        return _rock_title(path)
    return "Price list"


def merge_builder_files(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    parsers = {
        "prestige furniture": _parse_prestige,
        "quad m rustics": _parse_quad,
        "quality fabrications": _parse_quality,
        "rock country furniture": _parse_rock,
        "rainbow bedding": _parse_rainbow,
    }
    parser = parsers.get(key)
    if parser is None:
        return ViztechBuildResult([], [], [], [f"No day20261206 handler for {builder_name}"])
    if key == "rainbow bedding":
        return ViztechBuildResult(
            [],
            [],
            [],
            ["Rainbow Bedding is not published from this pack"],
        )
    ordered = sorted(paths, key=_rock_sort_key if key == "rock country furniture" else lambda item: item.name)
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in ordered:
        basis = detect_basis(path, builder_name)
        if basis != "wholesale":
            reason = (
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
            warnings.append(f"{path.name}: {reason}")
            continue
        parsed = parser(path, multiplier)
        if key == "rock country furniture" and parsed == [ProcessedRow(RowKind.PROSE, [_UNFINISHED_SECTION])]:
            warnings.append(
                f"{_rock_title(path)}: unfinished only, no finish upcharge, not published"
            )
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.append(ProcessedRow(RowKind.SECTION, [_section_title(path, builder_name)]))
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)
