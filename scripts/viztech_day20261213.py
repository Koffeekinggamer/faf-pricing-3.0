"""Day-pack (2026-12-13) Viztech parse rules.

Wildwood Rustic Creations, Windy Acres, Wood Grains and Resin,
Woodland Woodworking, and Y&M Chair.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another column. A formula is not evaluated:
the stored amount is the price, and a missing cache is left blank. When a
list is already retail, the multiplier is not applied.

Basis for this pack:
- Wildwood Rustic Creations: the sheet is titled wholesale and the markup
  cell is 1. The visible Finished column is the list. The hidden master is
  not a second price. Its unfinished column is what the printed "10 or more"
  header points at, so that column is not published.
- Windy Acres: the markup cell is 1, and the instructions say 100% is the
  wholesale list. Finished columns keep their own cached amounts. Unfinished
  columns and the hidden lookup key are not published.
- Wood Grains and Resin: the markup cell is 1. Epoxy tops and metal bases
  are already finished. Leaf, solid, and live-edge tables are unfinished
  plus a finish amount on that same row; finished wholesale is unfinished
  plus that finish amount, once, then the multiplier. The word approx is
  not published. The hidden base sheet and the cover are not published.
- Woodland Woodworking: each file's markup cell is 1. A block marked
  unfinished is dropped. The finished block keeps each wood's own cached
  amount. Hidden base columns are not published.
- Y&M Chair: the markup cell is 1. Printed Fin. columns are the list.
  Unfinished columns, hidden bases, and columns outside the print area are
  not published. Dollar options are priced once. Percent options stay
  percents.
"""

from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import openpyxl
from openpyxl.utils import range_boundaries

try:
    import xlrd
except ImportError:
    xlrd = None

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.viztech_book import ViztechBuildResult
from scripts.viztech_day20261212 import (
    _header_width,
    customer_text as _pack_customer_text,
    infer_for_viztech_files as _infer_dates,
)

DAY20261213_PROFILE_BUILDERS = frozenset(
    {
        "Wildwood Rustic Creations",
        "Windy Acres",
        "Wood Grains and Resin",
        "Woodland Woodworking",
        "Y&M Chair",
    }
)

BASIS_NOTES = {
    "Wildwood Rustic Creations": (
        "Wholesale. The sheet is titled wholesale and the markup cell is 1. "
        "The visible Finished column is the list. The hidden master is not "
        "published. The printed 10-or-more column reads the master's "
        "unfinished column, so it is not a retail price."
    ),
    "Windy Acres": (
        "Wholesale. The markup cell is 1, and the sheet says 100% is the "
        "wholesale list. Each finished column keeps its own cached amount. "
        "Unfinished columns are not published."
    ),
    "Wood Grains and Resin": (
        "Wholesale. The markup cell is 1. Epoxy tops and metal bases are "
        "finished. Leaf, solid, and live-edge rows are unfinished plus the "
        "finish amount on that row, added once before the multiplier. "
        "Approx is not published."
    ),
    "Woodland Woodworking": (
        "Wholesale. Each file's markup cell is 1, and Vernella is titled "
        "a finished wholesale list. Unfinished blocks and hidden base "
        "columns are not published. Each finished wood keeps its own cache."
    ),
    "Y&M Chair": (
        "Wholesale. The markup cell is 1. Printed Fin. columns are the list. "
        "Unfinished columns and hidden bases are not published. A percent "
        "option stays a percent."
    ),
}

_ONE = Decimal("1")
_ZERO = Decimal("0")
_GROUP_START = {"solid", "one", "two", "three", "four"}
_GROUP_END = {"top", "leaf"}
_SKIP_SHEET = re.compile(
    r"^(?:markup|mark\s*up|instructions|read\s*first|cover|coversheet)$",
    re.I,
)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261213_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    if not is_day_pack_builder(builder_name):
        return {}
    return {"empty_table_cells_as_dash": False}


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float | Decimal) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars."""
    factor = multiplier if isinstance(multiplier, Decimal) else Decimal(str(multiplier))
    product = Decimal(str(amount)) * factor
    return int(product.to_integral_value(rounding=ROUND_UP))


_STAMP_RE = re.compile(r"_(\d{4,8})(?!\d)")


def _stamp_digits(digits: str) -> date | None:
    """``011326`` is January 13, 2026. ``1126`` is November 1, 2026."""
    try:
        if len(digits) == 8:
            return date(int(digits[4:]), int(digits[:2]), int(digits[2:4]))
        if len(digits) == 6:
            return date(2000 + int(digits[4:]), int(digits[:2]), int(digits[2:4]))
        if len(digits) == 4 and 1 <= int(digits[:2]) <= 12:
            return date(2000 + int(digits[2:]), int(digits[:2]), 1)
    except ValueError:
        return None
    return None


def _filename_stamp(path: Path) -> date | None:
    """A stamp may sit before a trailing word, as in ``_1126_Corrected``."""
    found = [
        parsed
        for match in _STAMP_RE.finditer(path.name)
        if (parsed := _stamp_digits(match.group(1))) is not None
    ]
    return max(found) if found else None


def infer_for_viztech_files(files: list[Path]) -> date | None:
    """Newest filename stamp or printed date.

    ``_011326`` is January 13, 2026. ``_1126`` is November 1, even when a
    word such as ``_Corrected`` follows it. A printed date newer than the
    stamp wins. A bare catalog year is not a day.
    """
    found: list[date] = []
    for path in files:
        stamped = _filename_stamp(path)
        if stamped is not None:
            found.append(stamped)
    printed = _infer_dates(files)
    if printed is not None:
        found.append(printed)
    return max(found) if found else None


def _decimal(value: object) -> Decimal:
    if isinstance(value, Decimal):
        return value
    if isinstance(value, bool) or value is None:
        return Decimal("0")
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    return Decimal(str(value).replace(",", "").replace("$", "").strip())


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)


def _positive(value: object) -> bool:
    return _is_number(value) and _decimal(value) > 0


def _as_text(value: object) -> str:
    if value is None or isinstance(value, bool) or _is_number(value):
        return ""
    if isinstance(value, (datetime, date)):
        return ""
    text = str(value).replace("\u00a0", " ").replace("\u202f", " ")
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\u2013", ", ").replace("\u2014", ", ")
    return re.sub(r"[ \t]+", " ", text.replace("\r\n", "\n").replace("\r", "\n")).strip()


def _flat(value: object) -> str:
    return re.sub(r"\s+", " ", _as_text(value).replace("\n", " ")).strip(" ,")


def _line(value: object) -> str:
    """One line. A stacked cell becomes a comma list, not a second sentence."""
    return re.sub(r"\s+", " ", _as_text(value).replace("\n", ", ")).strip(" ,")


def _letters(value: object) -> str:
    return re.sub(r"[^a-z]", "", _flat(value).casefold())


def _format_quantum(fmt: str | None) -> Decimal | None:
    """Whole-dollar display formats show the rounded list price, not the raw float.

    A fraction format such as ``# ?/?`` is a dimension, not a whole-dollar price.
    """
    positive = (fmt or "General").split(";")[0].strip()
    if not positive or positive.lower() == "general":
        return None
    if "?/" in positive:
        return None
    if "." not in positive:
        return Decimal("1")
    tail = positive.split(".", 1)[1]
    places = 0
    for ch in tail:
        if ch in "0#":
            places += 1
        elif ch in "_ ":
            continue
        else:
            break
    if places <= 0:
        return Decimal("1")
    return Decimal("1").scaleb(-places)


def _shown_amount(value: object, fmt: str | None = None) -> Decimal | None:
    if not _positive(value):
        return None
    amount = _decimal(value)
    quantum = _format_quantum(fmt)
    if quantum is not None:
        amount = amount.quantize(quantum, rounding=ROUND_HALF_UP)
    elif isinstance(value, float):
        amount = amount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if amount <= 0:
        return None
    return amount


def _money(amount: Decimal | int | float | str, multiplier: float | Decimal) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _price_text(amount: Decimal | None, multiplier: float | Decimal) -> str:
    if amount is None:
        return ""
    if amount < 0:
        shown = _money(abs(amount), multiplier)
        return f"-{shown}" if shown else ""
    return _money(amount, multiplier)


def _without_unfinished(raw: str) -> str:
    """Drop unfinished deducts. Keep a finished add that shares the cell."""
    if re.search(r"\bfor unfinished\b", raw, re.I):
        before = re.split(r"\bfor unfinished\b", raw, maxsplit=1, flags=re.I)[0]
        before = re.sub(
            r"(?:\|\s*)?\bdeduct\s+\$[\d.,]+\s*$",
            "",
            before,
            flags=re.I,
        ).strip(" |,;-")
        if re.search(r"\$\s*\d", before) and re.search(r"\badd\b", before, re.I):
            return before
        return ""
    if re.search(r"\bunfinished\b", raw, re.I):
        parts = re.split(r"\s*(?:\||//)\s*", raw)
        kept = [
            part.strip(" |,;-")
            for part in parts
            if part.strip() and not re.search(r"\bunfinished\b", part, re.I)
        ]
        return " | ".join(kept)
    return raw


def customer_text(text: str, multiplier: float | Decimal) -> str:
    """Retail wording. A tilde between options is a slash, not an estimate."""
    raw = _without_unfinished(_flat(text).replace("~", "/"))
    if not raw:
        return ""
    if re.fullmatch(r"[-–\s]*[A-Za-z]+\s+20\d{2}[-–\s]*", raw):
        return ""
    if re.search(
        r"\b(?:password|portal|viztech|logged\s+in|login|register|download\s+tab|desired\s+files)\b",
        raw,
        re.I,
    ):
        return ""
    # Dealer transport. The customer does not see who hauls the piece to a finisher.
    if re.search(r"\blocal\s+finisher\b|\bely\s+finishing\b", raw, re.I):
        return ""
    cleaned = _pack_customer_text(raw, multiplier)
    if not cleaned:
        return ""
    # "$15." is fifteen dollars. The period is not a cent amount.
    cleaned = re.sub(r"(\$\d[\d,]*)\.(?!\d)", r"\1", cleaned)
    return cleaned


def _clean_label(text: str) -> str:
    raw = _as_text(text)
    lines = []
    for line in raw.split("\n"):
        line = re.sub(r"[ \t]+", " ", line).strip(" ,")
        line = re.sub(r"\b(?:wholesale|unfinished|dealer|approx\.?)\b", "", line, flags=re.I)
        line = re.sub(r"\s+", " ", line).strip(" ,./-")
        if line:
            lines.append(line)
    if not lines:
        return ""
    # "R. Hickory" is Rustic Hickory. A bare "R." is too short to size a column.
    joined = re.sub(r"\bR\.\s+", "Rustic ", " ".join(lines))
    return _stack_label(joined)


def _stack_label(text: str) -> str:
    """Stack a header so the first line is at least as wide as every later line.

    The shared table sizes a column from the first line only.
    """
    words = [word for word in text.replace("/", " / ").split() if word]
    if len(words) <= 1:
        return text.strip()
    glued: list[str] = []
    index = 0
    while index < len(words):
        if words[index] in {"&", "+"} and index + 1 < len(words):
            glued.append(f"{words[index]} {words[index + 1]}")
            index += 2
            continue
        glued.append(words[index])
        index += 1
    lines = list(glued)
    while len(lines) > 1 and _header_width(lines[0]) + 0.5 < max(
        _header_width(line) for line in lines[1:]
    ):
        lines[0] = f"{lines[0]} {lines.pop(1)}"
    width = _header_width(lines[0])
    rest: list[str] = []
    for line in lines[1:]:
        rest.extend(line.split())
    packed: list[str] = []
    current = ""
    for word in rest:
        trial = f"{current} {word}".strip()
        if current and _header_width(trial) > width + 0.5:
            packed.append(current)
            current = word
        else:
            current = trial
    if current:
        packed.append(current)
    return "\n".join([lines[0], *packed])


def _code_text(value: object) -> str:
    if _is_number(value):
        number = _decimal(value)
        if number == number.to_integral_value():
            return str(int(number))
        return format(number.normalize(), "f")
    return _flat(value)


class _Table:
    def __init__(self, multiplier: float | Decimal) -> None:
        self.multiplier = multiplier
        self.out: list[ProcessedRow] = []
        self.header: list[str] | None = None
        self.open = False
        self.seen: set[str] = set()

    def set_header(self, labels: list[str]) -> None:
        if labels != self.header:
            self.header = labels
            self.open = False

    def add(self, cells: list[str]) -> None:
        if not self.header or not any(cell.strip() for cell in cells):
            return
        if not any("$" in cell or cell.startswith("-$") for cell in cells):
            return
        if not self.open:
            self.out.append(ProcessedRow(RowKind.WIDE, list(self.header)))
            self.open = True
        width = len(self.header)
        padded = list(cells) + [""] * (width - len(cells))
        self.out.append(ProcessedRow(RowKind.WIDE, padded[:width]))

    def heading(self, title: str) -> None:
        cleaned = customer_text(title, 1)
        if not cleaned:
            return
        if len(cleaned) > 90:
            cleaned = cleaned[:87].rstrip(" ,") + "..."
        if self.out and self.out[-1].kind == RowKind.SUBHEAD and self.out[-1].cells == [cleaned]:
            return
        self.open = False
        self.out.append(ProcessedRow(RowKind.SUBHEAD, [cleaned]))

    def note(self, text: str) -> None:
        cleaned = customer_text(text, self.multiplier)
        if not cleaned:
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        self.seen.add(key)
        self.open = False
        self.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _hidden_columns(ws) -> set[int]:
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        token = str(letter)
        if re.fullmatch(r"[A-Z]+", token):
            n = 0
            for ch in token:
                n = n * 26 + (ord(ch) - 64)
            hidden.add(n)
    return hidden


def _bounds(ws) -> tuple[int, int, int, int]:
    area = str(ws.print_area or "")
    ranges = []
    for part in area.split(","):
        ref = part.strip().split("!")[-1].replace("$", "")
        if not ref:
            continue
        try:
            ranges.append(range_boundaries(ref))
        except ValueError:
            continue
    if not ranges:
        return 1, 1, ws.max_column or 1, ws.max_row or 1
    return (
        min(item[0] for item in ranges),
        min(item[1] for item in ranges),
        max(item[2] for item in ranges),
        max(item[3] for item in ranges),
    )


def _cell_amount(ws, row: int, col: int) -> Decimal | None:
    cell = ws.cell(row, col)
    return _shown_amount(cell.value, cell.number_format)


def _role(text: str) -> str:
    raw = _flat(text)
    token = _letters(raw)
    if token in {"unfinished", "unf"}:
        return "unfinished"
    if token in {"finished", "fin"}:
        return "finished"
    if token in {"item", "itemno", "sku", "skuno", "itemnumber"}:
        return "item"
    if token in {"description", "desc", "itemname", "name"}:
        return "desc"
    if token in {"dimensions", "dimension", "size"} or re.search(
        r'(?:^|\s)[DWHLFBhdw]{1,3}\s*"?\s*$', raw
    ):
        if len(raw) <= 12:
            return "dim"
    return ""


def _markup_factor(path: Path) -> Decimal | None:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=True, read_only=True)
        try:
            for name in book.sheetnames:
                if "mark" not in name.casefold():
                    continue
                for row in book[name].iter_rows(values_only=True):
                    for cell in row:
                        if _is_number(cell) and _ZERO <= _decimal(cell) <= Decimal("10"):
                            return _decimal(cell)
        finally:
            book.close()
        return None
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            if "markup" not in sheet.name.casefold() and "price list with" not in sheet.name.casefold():
                continue
            for row in range(min(sheet.nrows, 6)):
                for col in range(sheet.ncols):
                    if sheet.cell_type(row, col) != xlrd.XL_CELL_NUMBER:
                        continue
                    value = sheet.cell_value(row, col)
                    if 0 <= value <= 10:
                        return _decimal(value)
    return None


def _visible_text(path: Path) -> str:
    chunks: list[str] = []
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                ws = book[name]
                if ws.sheet_state != "visible":
                    continue
                if _SKIP_SHEET.match(name.strip()):
                    continue
                for row in ws.iter_rows(max_row=min(ws.max_row or 1, 40), max_col=8, values_only=True):
                    for cell in row:
                        text = _flat(cell)
                        if text:
                            chunks.append(text)
        finally:
            book.close()
        return "\n".join(chunks)
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path), formatting_info=True)
        for index in range(book.nsheets):
            if book._sheet_visibility[index] != 0:
                continue
            sheet = book.sheet_by_index(index)
            if _SKIP_SHEET.match(sheet.name.strip()):
                continue
            for row in range(min(sheet.nrows, 40)):
                for col in range(min(sheet.ncols, 8)):
                    if sheet.cell_type(row, col) == xlrd.XL_CELL_TEXT:
                        text = _flat(sheet.cell_value(row, col))
                        if text:
                            chunks.append(text)
    return "\n".join(chunks)


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    if not is_day_pack_builder(builder_name):
        return "unknown"
    try:
        blob = _visible_text(path)
    except Exception:
        return "unknown"
    has_wholesale = bool(re.search(r"\bwholesale\b", blob, re.I))
    has_retail = bool(re.search(r"\bretail\b", blob, re.I))
    if has_retail and not has_wholesale:
        return "retail"
    if has_wholesale:
        return "wholesale"
    factor = _markup_factor(path)
    if factor is not None and factor in {_ZERO, _ONE}:
        return "wholesale"
    return "unknown"


def _section_mode(text: str) -> str | None:
    raw = _flat(text)
    if not raw or len(raw) > 48:
        return None
    if re.search(r"\$|%|\b(?:deduct|add|for|please|wholesale|price|list)\b", raw, re.I):
        return None
    if re.search(r"unfinished", raw, re.I):
        return "unfinished"
    if re.search(r"\bfinished\b", raw, re.I):
        return "finished"
    return None


def _split_item_desc(text: str) -> tuple[str, str]:
    raw = _flat(text)
    # A size such as "12 x 12" is not an item code. A code has a letter or a hash.
    match = re.match(r"^((?:#\d[\w./-]*|[A-Za-z]{1,6}\d[\w./-]*))\s+(.+)$", raw)
    if match and len(match.group(1)) <= 24:
        return match.group(1), match.group(2)
    if len(raw) <= 36:
        return raw, ""
    return "", raw


def _dim_phrase(pairs: list[tuple[str, object]]) -> str:
    parts: list[str] = []
    for label, value in pairs:
        if value is None or value == "":
            continue
        if _is_number(value):
            number = _decimal(value)
            shown = (
                str(int(number))
                if number == number.to_integral_value()
                else format(number.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP), "f")
            )
        else:
            shown = _flat(value)
        if not shown:
            continue
        mark = re.sub(r"[^A-Za-z]", "", label)[:3]
        parts.append(f'{shown}"{mark}' if mark else shown)
    return " x ".join(parts)


# --- Wildwood --------------------------------------------------------------


def _parse_wildwood(path: Path, multiplier: float | Decimal) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        ws = book["Prices"] if "Prices" in book.sheetnames else book[book.sheetnames[-1]]
        header_at = None
        finished_col = None
        item_col = 1
        name_col = 2
        for row in range(1, (ws.max_row or 1) + 1):
            labels = {col: _letters(ws.cell(row, col).value) for col in range(1, 6)}
            if "finished" in labels.values() and any(token in {"item", "itemno"} for token in labels.values()):
                header_at = row
                for col, token in labels.items():
                    if token == "finished":
                        finished_col = col
                    elif token in {"item", "itemno"}:
                        item_col = col
                    elif token in {"itemname", "name", "description"}:
                        name_col = col
                break
        if header_at is None or finished_col is None:
            return []
        table.set_header(["Item", "Description", "Price"])
        for row in range(header_at + 1, (ws.max_row or 1) + 1):
            amount = _cell_amount(ws, row, finished_col)
            item = _code_text(ws.cell(row, item_col).value)
            name = customer_text(_flat(ws.cell(row, name_col).value), multiplier)
            if amount is None:
                extra = " ".join(
                    _flat(ws.cell(row, col).value)
                    for col in range(1, 5)
                    if _flat(ws.cell(row, col).value)
                )
                if extra and not item:
                    table.note(extra)
                continue
            if _letters(item) in {"item", "itemno"}:
                continue
            table.add([item, name, _price_text(amount, multiplier)])
    finally:
        book.close()
    return table.out


# --- Flag grids (Windy Acres, Y&M Chair) -----------------------------------


def _parse_flag_grid(path: Path, multiplier: float | Decimal) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible" or _SKIP_SHEET.match(name.strip()):
                continue
            _parse_flag_sheet(ws, table, _flat(name).strip())
    finally:
        book.close()
    return table.out


def _parse_flag_sheet(ws, table: _Table, sheet_name: str) -> None:
    min_col, min_row, max_col, max_row = _bounds(ws)
    hidden = _hidden_columns(ws)
    table.heading(sheet_name)
    pending: dict[int, str] = {}
    price_cols: list[int] = []
    woods: dict[int, str] = {}
    item_col: int | None = None
    desc_cols: list[int] = []
    dim_cols: list[tuple[int, str]] = []
    priced = False

    def _values(row: int) -> dict[int, object]:
        cells: dict[int, object] = {}
        for col in range(min_col, max_col + 1):
            if col in hidden:
                continue
            value = ws.cell(row, col).value
            if value is None or (isinstance(value, str) and not str(value).strip()):
                continue
            cells[col] = value
        return cells

    for row in range(min_row, max_row + 1):
        cells = _values(row)
        if not cells:
            continue
        texts = {col: _line(value) for col, value in cells.items() if _line(value)}
        roles = {col: _role(text) for col, text in texts.items()}
        roles = {col: role for col, role in roles.items() if role}
        if any(role in {"finished", "unfinished"} for role in roles.values()):
            price_cols = [col for col, role in roles.items() if role == "finished"]
            woods = {}
            for col in price_cols:
                label = _clean_label(pending.get(col, "")) or "Price"
                woods[col] = label
            item_col = next((col for col, role in roles.items() if role == "item"), None)
            desc_cols = [col for col, role in roles.items() if role == "desc"]
            dim_cols = [(col, texts[col]) for col, role in roles.items() if role == "dim"]
            for col, text in texts.items():
                if col in roles:
                    continue
                table.heading(text)
            pending = {}
            if price_cols:
                labels = [woods[col] for col in price_cols]
                table.set_header(["Item", "Description", *labels])
            continue
        numbers = {
            col: _cell_amount(ws, row, col)
            for col in cells
            if _cell_amount(ws, row, col) is not None
        }
        formats = {col: ws.cell(row, col).number_format or "" for col in cells}
        if price_cols and any(col in numbers for col in price_cols):
            _emit_flag_row(
                table,
                texts,
                numbers,
                price_cols,
                woods,
                item_col,
                desc_cols,
                dim_cols,
            )
            priced = True
            pending = {}
            continue
        if numbers and not price_cols and _option_row(texts):
            table.note(_option_phrase(cells, formats))
            continue
        if numbers and not price_cols and pending:
            price_cols = sorted(col for col in numbers if col in pending or not texts or col not in texts)
            if not price_cols:
                price_cols = sorted(numbers)
            woods = {col: _clean_label(pending.get(col, "")) or "Price" for col in price_cols}
            item_col = min(texts) if texts else None
            desc_cols = []
            dim_cols = []
            table.set_header(["Item", "Description", *[woods[col] for col in price_cols]])
            _emit_flag_row(
                table, texts, numbers, price_cols, woods, item_col, desc_cols, dim_cols
            )
            priced = True
            pending = {}
            continue
        if numbers and _option_row(texts):
            table.note(_option_phrase(cells, formats))
            continue
        # 0.3 formatted as 0% is thirty percent. It is not a dollar, and the
        # whole-dollar display rounds it away, so it never lands in numbers.
        if texts and _percent_option(cells, formats) and _option_row(texts):
            table.note(_option_phrase(cells, formats))
            pending = {}
            continue
        if texts and not numbers:
            blob = " ".join(texts[col] for col in sorted(texts))
            priced_note = (
                "$" in blob
                or "%" in blob
                or re.search(r"\b(?:add|deduct)\b|\d+\.\d{2}", blob, re.I)
            )
            # One long sentence is a note. Several columns are a wood header,
            # even when the wood names together run past 70 characters.
            if len(texts) == 1 and (priced_note or len(blob) > 70):
                table.note(blob)
                pending = {}
                continue
            if len(texts) == 1:
                only = next(iter(texts.values()))
                table.heading(only)
                pending = {}
                continue
            first = min(texts)
            first_text = texts[first]
            if first <= min_col + 1 and len(first_text) <= 40 and "\n" not in str(cells[first]):
                table.heading(first_text)
                pending = {col: text for col, text in texts.items() if col != first}
            else:
                pending = dict(texts)
            if price_cols:
                for col in price_cols:
                    if col in pending:
                        woods[col] = _clean_label(pending[col]) or woods.get(col, "Price")
            continue
        if texts and _lone_currency(numbers, formats, price_cols):
            # "For a Stain Sample | 20" has no Add/per word. The currency cell is the price.
            table.note(_option_phrase(cells, formats))
            pending = {}
            continue
        if texts:
            table.note(" ".join(texts[col] for col in sorted(texts)))


def _option_row(texts: dict[int, str]) -> bool:
    blob = " ".join(texts.values())
    return bool(re.search(r"\b(?:add|deduct|each|per|more for|subtract)\b", blob, re.I))


def _priced_callout(text: str) -> bool:
    """A short cell can still be a wholesale price. ``Add 5.00`` is one."""
    if "$" in text or "%" in text or len(text) > 40:
        return True
    return bool(re.search(r"(?<![\d.])\d+\.\d{2}(?!\d)", text))


def _percent_token(value: object, fmt: str) -> str:
    """Excel stores 30% as 0.3. A percent option stays a percent."""
    amount = _decimal(value) * Decimal("100")
    positive = (fmt or "").split(";")[0]
    places = 0
    if "." in positive:
        tail = positive.split(".", 1)[1]
        for ch in tail:
            if ch in "0#":
                places += 1
            else:
                break
    if places:
        shown = amount.quantize(Decimal("1").scaleb(-places), rounding=ROUND_HALF_UP)
        text = format(shown, "f")
    else:
        text = str(int(amount.to_integral_value(rounding=ROUND_HALF_UP)))
    return f"{text}%"


def _option_phrase(cells: dict[int, object], formats: dict[int, str] | None = None) -> str:
    formats = formats or {}
    parts: list[str] = []
    for col in sorted(cells):
        value = cells[col]
        fmt = formats.get(col, "")
        if _positive(value) and "%" in fmt.split(";")[0]:
            parts.append(_percent_token(value, fmt))
            continue
        if _positive(value):
            amount = _decimal(value)
            if amount == amount.to_integral_value():
                parts.append(f"${int(amount)}")
            else:
                parts.append(f"${format(amount.quantize(Decimal('0.01')), 'f')}")
            continue
        text = _flat(value)
        if text:
            parts.append(text)
    return " ".join(parts)


def _percent_option(cells: dict[int, object], formats: dict[int, str]) -> bool:
    return any(
        _positive(value) and "%" in formats.get(col, "").split(";")[0]
        for col, value in cells.items()
    )


def _lone_currency(numbers: dict[int, Decimal], formats: dict[int, str], price_cols: list[int]) -> bool:
    """One currency cell beside a label. A 3-column grid is a product, not an option."""
    if len(numbers) != 1:
        return False
    col = next(iter(numbers))
    if col in price_cols:
        return False
    return "$" in formats.get(col, "").split(";")[0]


def _emit_flag_row(
    table: _Table,
    texts: dict[int, str],
    numbers: dict[int, Decimal],
    price_cols: list[int],
    woods: dict[int, str],
    item_col: int | None,
    desc_cols: list[int],
    dim_cols: list[tuple[int, str]],
) -> None:
    item = ""
    if item_col is not None and item_col in texts:
        item = _code_text(texts[item_col])
    elif item_col is not None and item_col in numbers:
        item = _code_text(numbers[item_col])
    desc_bits: list[str] = []
    for col in desc_cols:
        if col in texts and texts[col] not in desc_bits:
            desc_bits.append(texts[col])
    if not desc_bits:
        for col in sorted(texts):
            if col == item_col or col in price_cols or col in {pair[0] for pair in dim_cols}:
                continue
            if _role(texts[col]):
                continue
            desc_bits.append(texts[col])
    desc = customer_text(", ".join(desc_bits), table.multiplier)
    dims = _dim_phrase([(label, texts.get(col) if col in texts else numbers.get(col)) for col, label in dim_cols])
    # Dimension numbers are stored as numbers, so they are not in texts.
    if not dims:
        dim_values = []
        for col, label in dim_cols:
            if col in numbers:
                dim_values.append((label, numbers[col]))
            elif col in texts:
                dim_values.append((label, texts[col]))
        dims = _dim_phrase(dim_values)
    if dims:
        desc = ", ".join(part for part in (desc, dims) if part)
    if not item and desc:
        item, extra = _split_item_desc(desc)
        desc = extra
    prices = [_price_text(numbers.get(col), table.multiplier) for col in price_cols]
    if not any(prices):
        return
    labels = [woods.get(col) or "Price" for col in price_cols]
    table.set_header(["Item", "Description", *labels])
    table.add([item, desc, *prices])


# --- Woodland --------------------------------------------------------------


def _parse_woodland(path: Path, multiplier: float | Decimal) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible" or _SKIP_SHEET.match(name.strip()):
                continue
            _parse_woodland_sheet(ws, table, _flat(name))
    finally:
        book.close()
    return table.out


def _parse_woodland_sheet(ws, table: _Table, sheet_name: str) -> None:
    min_col, min_row, max_col, max_row = _bounds(ws)
    hidden = _hidden_columns(ws)
    rows: list[dict[int, object]] = []
    for row in range(min_row, max_row + 1):
        cells: dict[int, object] = {}
        for col in range(min_col, max_col + 1):
            if col in hidden:
                continue
            value = ws.cell(row, col).value
            if value is None or (isinstance(value, str) and not str(value).strip()):
                continue
            cells[col] = value
        rows.append(cells)
    flags = False
    for cells in rows:
        for value in cells.values():
            if _section_mode(_flat(value)):
                flags = True
                break
        if flags:
            break
    mode = "skip" if flags else "finished"
    woods: dict[int, str] = {}
    table.heading(sheet_name)
    for index, cells in enumerate(rows):
        texts = {col: _flat(value) for col, value in cells.items() if _flat(value)}
        amounts: dict[int, Decimal] = {}
        for col in cells:
            amount = _cell_amount(ws, min_row + index, col)
            if amount is not None and amount > 1:
                amounts[col] = amount
        mode_text = ""
        for col in sorted(texts):
            found = _section_mode(texts[col])
            if found:
                mode = found
                mode_text = texts[col]
                break
        if mode_text:
            for col, text in texts.items():
                if text == mode_text:
                    continue
                label = _clean_label(text)
                if label and not _section_mode(text):
                    woods[col] = label
            continue
        if not amounts and len(texts) >= 2:
            if min_col in texts:
                title = texts[min_col]
                if title and not _section_mode(title):
                    table.heading(title)
                wood_map = {col: text for col, text in texts.items() if col != min_col}
            else:
                wood_map = texts
            for col, text in wood_map.items():
                label = _clean_label(text)
                if label and not _section_mode(text):
                    woods[col] = label
            continue
        if not amounts and len(texts) == 1:
            only = next(iter(texts.values()))
            # A short "Add 5.00 ..." is a wholesale callout. A heading would
            # scale it by 1 and print the bare dollars.
            if _priced_callout(only):
                table.note(only)
            else:
                table.heading(only)
            continue
        if mode != "finished" or not amounts:
            if texts and not amounts:
                table.note(" ".join(texts[col] for col in sorted(texts)))
            continue
        if not woods:
            continue
        cols = [col for col in sorted(woods) if col in amounts or col in woods]
        # Keep columns that are woods even when this row's cache is blank.
        cols = [col for col in sorted(set(woods) | set(amounts)) if col in woods]
        if not cols:
            continue
        labels = [woods[col] for col in cols]
        desc_source = " ".join(
            texts[col] for col in sorted(texts) if col not in cols and not _section_mode(texts[col])
        )
        item, desc = _split_item_desc(desc_source)
        desc = customer_text(desc, multiplier_safe(table))
        prices = [_price_text(amounts.get(col), table.multiplier) for col in cols]
        if not any(prices):
            continue
        table.set_header(["Item", "Description", *labels])
        table.add([item, desc, *prices])


def multiplier_safe(table: _Table) -> float | Decimal:
    return table.multiplier


# --- Wood Grains -----------------------------------------------------------


def _parse_wood_grains(path: Path, multiplier: float | Decimal) -> list[ProcessedRow]:
    if xlrd is None:
        return []
    book = xlrd.open_workbook(str(path), formatting_info=True)
    sheet = None
    for index in range(book.nsheets):
        if book._sheet_visibility[index] != 0:
            continue
        candidate = book.sheet_by_index(index)
        if "with markup" in candidate.name.casefold():
            sheet = candidate
            break
    if sheet is None:
        return []
    return _parse_wood_grains_sheet(book, sheet, multiplier)


def _xls_amount(book, sheet, row: int, col: int) -> Decimal | None:
    if sheet.cell_type(row, col) != xlrd.XL_CELL_NUMBER:
        return None
    value = sheet.cell_value(row, col)
    fmt = "General"
    try:
        xf = book.xf_list[sheet.cell_xf_index(row, col)]
        fmt = book.format_map[xf.format_key].format_str
    except Exception:
        fmt = "General"
    return _shown_amount(value, fmt)


def _parse_wood_grains_sheet(book, sheet, multiplier: float | Decimal) -> list[ProcessedRow]:
    covered: set[tuple[int, int]] = set()
    spans: dict[tuple[int, int], tuple[int, int]] = {}
    for rlo, rhi, clo, chi in sheet.merged_cells:
        spans[(rlo, clo)] = (rhi, chi)
        for row in range(rlo, rhi):
            for col in range(clo, chi):
                if (row, col) != (rlo, clo):
                    covered.add((row, col))
    table = _Table(multiplier)
    mode = "direct"
    fragments: dict[int, list[str]] = defaultdict(list)
    origins: set[int] = set()
    header_open = False
    pending: list[tuple[str, dict[int, Decimal], Decimal | None]] = []
    group = ""
    group_hold: set[int] = set()

    def _fragments_for(col: int) -> str:
        parts: list[str] = []
        for piece in fragments.get(col, []):
            if piece and piece not in parts:
                parts.append(piece)
        return " ".join(parts)

    def _classify() -> tuple[list[int], dict[int, str], int | None]:
        price_cols: list[int] = []
        labels: dict[int, str] = {}
        finish_col = None
        for col in sorted(origins):
            raw = _fragments_for(col)
            low = raw.casefold()
            if not raw:
                continue
            if "markup" in low:
                continue
            if "finish cost" in low or "approx" in low:
                finish_col = col
                continue
            label = _clean_label(raw.replace(" ,", ","))
            if not label:
                continue
            price_cols.append(col)
            labels[col] = label
        return price_cols, labels, finish_col

    def _flush() -> None:
        nonlocal pending
        if not pending:
            return
        price_cols, labels, finish_col = _classify()
        used = [
            col
            for col in price_cols
            if any(col in amounts for _desc, amounts, _finish in pending)
        ]
        if not used:
            pending = []
            return
        table.set_header(["Item", "Description", *[labels[col] for col in used]])
        for desc, amounts, finish in pending:
            prices: list[str] = []
            for col in used:
                amount = amounts.get(col)
                if amount is not None and mode == "add" and finish is not None and not re.search(
                    r"\badd\b", desc, re.I
                ):
                    amount = amount + finish
                prices.append(_price_text(amount, multiplier))
            if not any(prices):
                continue
            item, detail = _split_item_desc(desc)
            detail = customer_text(detail, multiplier)
            table.add([item, detail, *prices])
        pending = []

    def _banner(text: str) -> str | None:
        low = text.casefold()
        if "epoxy" in low and "finished" in low:
            return "Epoxy tops"
        if "metal base" in low:
            return "Metal bases"
        if "live edge" in low:
            return "Live edge tables"
        if "leaf" in low or "solid top" in low:
            return "Leaf or solid top tables"
        if "finisher" in low:
            return ""
        if "standard color" in low or "add " in low or "%" in text:
            return None
        return None

    for row in range(sheet.nrows):
        pieces: list[tuple[int, str, int]] = []
        amounts: dict[int, Decimal] = {}
        for col in range(sheet.ncols):
            if (row, col) in covered:
                continue
            kind = sheet.cell_type(row, col)
            if kind == xlrd.XL_CELL_TEXT:
                text = _flat(sheet.cell_value(row, col))
                if text and text.casefold() not in {"n/a", "#n/a"}:
                    end = spans.get((row, col), (row + 1, col + 1))[1]
                    pieces.append((col, text, end))
            elif kind == xlrd.XL_CELL_NUMBER:
                amount = _xls_amount(book, sheet, row, col)
                if amount is not None and amount > 1:
                    amounts[col] = amount
        texts = [(col, text) for col, text, _end in pieces]
        if not texts and not amounts:
            continue
        blob = " ".join(text for _col, text in texts)
        if not amounts and len(texts) <= 2 and len(blob) > 24:
            title = _banner(blob)
            if title is not None:
                _flush()
                header_open = False
                fragments = defaultdict(list)
                origins = set()
                if "epoxy" in blob.casefold() or "metal base" in blob.casefold():
                    mode = "direct"
                elif "unfinished" in blob.casefold() or "finisher" in blob.casefold() or "live edge" in blob.casefold():
                    mode = "add"
                if title:
                    table.heading(title)
                elif "add " in blob.casefold() or "%" in blob:
                    table.note(blob)
                continue
            if len(texts) == 1 and not amounts:
                _flush()
                table.note(blob)
                continue
        if not amounts and len(texts) >= 2:
            if not header_open:
                _flush()
                fragments = defaultdict(list)
                origins = set()
                header_open = True
            for col, text, end in pieces:
                origins.add(col)
                for slot in range(col, end):
                    if text not in fragments[slot]:
                        fragments[slot].append(text)
            if any(token in _letters(blob) for token in ("unfinished", "finishcost", "approx")):
                mode = "add"
            continue
        if amounts:
            header_open = False
            desc, group = _grain_description(texts, group, row, sheet, group_hold)
            finish = None
            _price_cols, _labels, finish_col = _classify()
            if finish_col is not None and finish_col in amounts:
                finish = amounts.pop(finish_col)
            elif mode == "add":
                for col, text in texts:
                    if re.search(r"finish|approx", text, re.I):
                        pass
            pending.append((desc, amounts, finish))
            continue
        if len(texts) == 1:
            token = _letters(texts[0][1])
            if token in _GROUP_START or token in _GROUP_END:
                continue
            _flush()
            table.heading(texts[0][1])
            group = ""
            group_hold.clear()
    _flush()
    return table.out


def _grain_description(
    texts: list[tuple[int, str]],
    group: str,
    row: int,
    sheet,
    group_hold: set[int],
) -> tuple[str, str]:
    words = [(col, text) for col, text in texts if not re.fullmatch(r"n/?a", text, re.I)]
    c0 = ""
    rest: list[str] = []
    for col, text in words:
        if col == 0 and not c0:
            c0 = text
        else:
            rest.append(text)
    token = _letters(c0)
    if row in group_hold:
        group_hold.discard(row)
    elif token in _GROUP_START:
        nxt = ""
        if row + 1 < sheet.nrows:
            nxt = _letters(sheet.cell_value(row + 1, 0))
        if nxt in _GROUP_END:
            group = f"{c0.title()} {sheet.cell_value(row + 1, 0).title()}"
            group_hold.add(row + 1)
        else:
            group = c0.title()
    elif token in _GROUP_END and not group:
        group = c0.title()
    elif c0 and token not in _GROUP_START and token not in _GROUP_END:
        if re.search(r"\d", c0):
            rest.insert(0, c0)
        elif re.search(r"\badd\b", c0, re.I):
            rest.insert(0, c0)
            group = ""
    size = ""
    other: list[str] = []
    for text in rest:
        if re.search(r"\badd\b", text, re.I):
            other.append(text)
            group = ""
        elif re.search(r"\d", text) and not size:
            size = text
        else:
            other.append(text)
    if token in _GROUP_START or token in _GROUP_END:
        c0 = ""
    lead = "" if other and re.search(r"\badd\b", " ".join(other), re.I) else group
    bits = [part for part in (lead, size, *other) if part]
    # c0 is already in size or other when it is the row label. Do not add it twice.
    if c0 and c0 not in bits and token not in _GROUP_START and token not in _GROUP_END:
        bits.insert(0, c0)
    desc = ", ".join(dict.fromkeys(bits)) if bits else group
    return desc, group


# --- Dispatch --------------------------------------------------------------


def _file_section(path: Path) -> str:
    name = path.name
    if re.search(r"bookcase", name, re.I):
        return "Bookcase"
    if re.search(r"vernella", name, re.I):
        return "Vernella"
    if re.search(r"_Main_", name, re.I):
        return "Main"
    return "Price list"


def _applied_multiplier(multiplier: float, basis: str) -> float:
    if basis != "wholesale":
        return 1.0
    return multiplier


def _parse_file(path: Path, builder_name: str, multiplier: float | Decimal) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "wildwood rustic creations":
        return _parse_wildwood(path, multiplier)
    if key == "windy acres":
        return _parse_flag_grid(path, multiplier)
    if key == "wood grains and resin":
        return _parse_wood_grains(path, multiplier)
    if key == "woodland woodworking":
        return _parse_woodland(path, multiplier)
    if key == "y&m chair":
        return _parse_flag_grid(path, multiplier)
    return []


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261213_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261213 handler for {builder_name}"])
    title = f"{normalize_builder_name(builder_name)} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []

    def _section_rank(path: Path) -> tuple[int, str]:
        order = {"Main": 0, "Bookcase": 1, "Vernella": 2}
        return (order.get(_file_section(path), 9), path.name)

    for path in sorted(paths, key=_section_rank):
        basis = detect_basis(path, builder_name)
        applied = _applied_multiplier(multiplier, basis)
        if basis != "wholesale":
            warnings.append(
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
        all_rows.append(ProcessedRow(RowKind.SECTION, [_file_section(path)]))
        parsed = _parse_file(path, builder_name, applied)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)
