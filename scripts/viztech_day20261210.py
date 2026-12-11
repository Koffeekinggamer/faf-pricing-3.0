"""Day-pack (2026-12-10) Viztech parse rules.

SunRise Wood, Superior Woodcrafts, TH Woodcraft, Timberside Woodworking,
and Troy Acres. Day-specific parsing lives here so the shared engine stays
a dispatch hook.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another column. A formula is not evaluated:
the stored amount is the price, and a missing cache is left blank. A vendor
cache on a cross-wood formula is that cell's price. When a list is already
retail, the multiplier is not applied.

Basis for this pack:
- SunRise Wood main list: the sheet is titled wholesale. The markup cell is
  0, so the stored wood columns are the price. The columns beside them are
  markup formulas and are not a second price. A row marked unfinished is
  not published, including an item that has no finished price.
- SunRise Wood bedroom file: the markup cell is 1, so the visible columns
  are the base list. Hidden columns repeat a lower base or a zero placeholder
  and are not published. No retail title.
- Superior Woodcrafts: the sheet is a wholesale price list. Finished is a
  stored column. Unfinished is dropped. The retail columns multiply by a
  retail-markup cell and are not published.
- TH Woodcraft: the sheet is a wholesale pricelist. Markup is 1. Finished
  columns round a stored cost. Unfinished columns are dropped. A finished
  column that points at a cross-wood formula uses that formula's cache, and
  stays blank when the cache is missing.
- Timberside Woodworking: the column header says wholesale, and the notes
  say the figures are finished prices. Markup is 1. The stored wood cells
  are the price. Wood names come from the visible columns. The hidden copy
  is not a header and is not a second price. Percent notes for other woods
  stay percents. Dealer process notes (lead times, rush orders,
  cancellations) are omitted.
- Troy Acres: each sheet shows the price twice. The stored column is the
  price. The other column adds the markup cell, which is 0. The visible
  item and description are the ones published. No retail title.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import openpyxl

try:
    import xlrd
except ImportError:
    xlrd = None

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
from scripts.pricing_lib import DECIMAL_PRICE_RE, DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import ViztechBuildResult, section_title_from_path

DAY20261210_PROFILE_BUILDERS = frozenset(
    {
        "SunRise Wood",
        "Superior Woodcrafts",
        "TH Woodcraft",
        "Timberside Woodworking",
        "Troy Acres",
    }
)

BASIS_NOTES = {
    "SunRise Wood": (
        "Wholesale. The main sheet is titled wholesale and the markup cell "
        "is 0, so the stored wood columns are the price. Unfinished rows "
        "are omitted. The bedroom file's markup cell is 1, so its visible "
        "columns are the base list. Hidden columns are not a second price."
    ),
    "Superior Woodcrafts": (
        "Wholesale. The sheet is a wholesale price list. Finished amounts "
        "are stored. Unfinished is dropped. Retail columns are a markup "
        "formula and are not published."
    ),
    "TH Woodcraft": (
        "Wholesale. The sheet is a wholesale pricelist and the markup cell "
        "is 1. Finished columns read a stored cost. Unfinished columns are "
        "dropped. A cross-wood cost uses its cache or stays blank."
    ),
    "Timberside Woodworking": (
        "Wholesale. Column headers say wholesale and the notes call the "
        "figures finished prices. Markup is 1. Stored wood cells are the "
        "price. Wood names are the visible columns. Other woods stay a "
        "percent note."
    ),
    "Troy Acres": (
        "Wholesale. The markup cell is 0. The stored price column is the "
        "list. The visible item and description are published. The facing "
        "column adds that markup and is the same list."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_DISCLAIMER_RE = re.compile(r"subject\s+to\s+change|without\s+notice", re.I)
_MEASURE_BEFORE_RE = re.compile(r"[xX×]\s*$")
_MEASURE_AFTER_RE = re.compile(
    r"""^\s*(?:["″”']|[WDHLTwdhlt]\b|in(?:ch(?:es)?)?\b|ft\b|mm\b|cm\b)"""
)
_ROUNDUP_SRC_RE = re.compile(
    r"^=ROUNDUP\(\(([A-Z]{1,3})(\d+)\*MARKUP!\$[A-Z]+\$\d+\),\d+\)$",
    re.I,
)
_ITEM_LEAD_RE = re.compile(r"^item\s*#?\s*(.*)$", re.I)
_SKU_TOKEN_RE = re.compile(r"[A-Za-z]{1,8}(?:-[A-Za-z0-9]+)+")
_TIMBER_PROCESS_RE = re.compile(
    r"\b(?:cancellations?|lead\s+times?|rush\s+orders?)\b|"
    r"confirm\s+back\s+to\s+you|"
    r"\blet\s+us\s+know\b|"
    r"defects\s+must\s+be\s+reported",
    re.I,
)
_DIM_RE = re.compile(r"\d.*[xX×].*\d")
_ONE = Decimal("1")
_CATALOG_NOTE_RE = re.compile(r"\(\s*not\s+in\s+catalog\s*\)", re.I)
_DISCONTINUED_RE = re.compile(r"\bdiscontinued\b|\bdisc\.", re.I)
_SUNRISE_QSWO_TYPOS = {("udesign", "2208"), ("udesign", "2228")}


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261210_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """Empty price cells stay blank. The shared table would paint an em dash."""
    if not is_day_pack_builder(builder_name):
        return {}
    return {"empty_table_cells_as_dash": False}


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


def _decimal(value: object) -> Decimal:
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int) and not isinstance(value, bool):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return Decimal(str(value))


def _as_text(value: object) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (datetime, date)):
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    text = str(value).replace("\u00a0", " ").replace("\u202f", " ")
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    text = text.replace("\u201c", '"').replace("\u201d", '"')
    text = text.replace("\n", " ")
    return re.sub(r"[ \t]+", " ", text).strip()


def _flat(value: object) -> str:
    return re.sub(r"\s+", " ", _as_text(value)).strip(" ,")


def _letters(value: object) -> str:
    return re.sub(r"[^a-z]", "", _as_text(value).casefold())


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def _positive(value: object) -> bool:
    return _is_number(value) and Decimal(str(value)) > 0


def _code_text(value: object) -> str:
    if _is_number(value):
        number = _decimal(value)
        if number == number.to_integral_value():
            return str(int(number))
        return format(number.normalize(), "f")
    return _as_text(value)


def _is_item_header(value: object) -> bool:
    token = _letters(value)
    return token in {"item", "itemno", "itemnumber", "model", "sku", "code"}


def _is_desc_header(value: object) -> bool:
    return _letters(value) in {"description", "desc", "name"}


def _is_dim_header(value: object) -> bool:
    token = _letters(value)
    return token in {"w", "wdh", "wxdxh", "dimensions", "dimension", "size"} or (
        "wdh" in token and len(token) <= 12
    )


def _banner(text: str) -> bool:
    raw = _as_text(text)
    if not raw or _DISCLAIMER_RE.search(raw):
        return True
    token = re.sub(r"[^a-z]+", " ", raw.casefold()).strip()
    if token in {
        "finished",
        "unfinished",
        "finished prices",
        "unfinished prices",
        "prices",
        "wholesale",
        "retail",
        "cost",
        "price",
        "effective",
    }:
        return True
    return False


def _real_street(text: str) -> bool:
    """A street line. A bare ``1 way`` product phrase is not an address."""
    match = STREET_LINE_RE.search(text or "")
    if not match:
        return False
    if re.fullmatch(r"\d{1,5}\s+way", match.group(0), re.I):
        rest = text[: match.start()] + text[match.end() :]
        return _real_street(rest)
    return True


def _blank_cell(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def _hidden_column_indexes(ws) -> set[int]:
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        token = str(letter)
        if re.fullmatch(r"[A-Z]+", token):
            hidden.add(_col_index(token))
    return hidden


def _sunrise_qswo_typo(sheet: str, item: str) -> bool:
    """U-Design bedroom typos: 2208 and 2228 in the QSWO column."""
    key = (re.sub(r"[^a-z]", "", (sheet or "").casefold()), item)
    return key in _SUNRISE_QSWO_TYPOS


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    raw = re.sub(r"(?<=[A-Za-z0-9])\s*[\u2013\u2014]\s*(?=[A-Za-z0-9])", ", ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = raw.replace("**", "")
    if re.fullmatch(r"#(?:VALUE|REF|N/A|NAME|DIV/0|NULL|GETTING_DATA)!?", raw, re.I):
        return ""
    if not raw or _banner(raw) or _DISCLAIMER_RE.search(raw):
        return ""
    if re.search(r"\bprice list\b", raw, re.I):
        return ""
    if re.fullmatch(r"(?:effective\s+)?[A-Za-z]+\s+\d{1,2},?\s+20\d{2}", raw.strip()):
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    if (
        is_dealer_terms_text(cleaned)
        or is_builder_contact_text(cleaned)
        or ZIP_STATE_RE.search(cleaned)
        or EMAIL_RE.search(cleaned)
        or PHONE_NUMBER_RE.search(cleaned)
        or _real_street(cleaned)
        or re.search(
            r"\b(?:viztech|password|https?://|www\.|markup|mark-up|portal|website)\b",
            cleaned,
            re.I,
        )
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"\bwholesale\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bdealers?\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bunfinished\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"\bfinish\s+shops?\b", cleaned, re.I):
        return ""
    if re.search(r"\b(?:net\s+\d+\b|terms\s+of\s+payment|payment\s+terms)\b", cleaned, re.I):
        return ""
    # "Cabinet 30" contains the dealer phrase "net 30" as a substring.
    cleaned = re.sub(r"(?<=net)\s+(?=\d)", ", ", cleaned, flags=re.I)
    if re.search(r"\b(?:view\s+colors|see\s+their\s+website)\b", cleaned, re.I):
        return ""
    if re.fullmatch(
        r"(?:item\s*#?|description|model|wood(?:\s+species)?|retail(?:\s+price)?|"
        r"wholesale(?:\s+price)?|unfin\.?\s*retail|fin\.?\s*retail|finished|unfinished)",
        cleaned,
        re.I,
    ):
        return ""
    if (
        "$" not in cleaned
        and len(cleaned) <= 40
        and re.fullmatch(r"\d{2,6}\s+[NSEW]\.?\s+(?:US\s+)?\d{1,4}[A-Za-z]?", cleaned, re.I)
    ):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|invoice|\bfax\b|\bcontact\b", cleaned, re.I):
        return ""

    def _repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(whole) if not cents else Decimal(f"{whole}.{cents}")
        if amount <= 0:
            return match.group(0)
        shown = _money(amount, multiplier)
        return shown or match.group(0)

    def _keep_measurement(match: re.Match[str]) -> str:
        before = cleaned[max(0, match.start() - 6) : match.start()]
        after = cleaned[match.end() : match.end() + 12]
        if _MEASURE_BEFORE_RE.search(before) or _MEASURE_AFTER_RE.match(after):
            return match.group(0)
        return _repl(match)

    cleaned = DOLLAR_RE.sub(_repl, cleaned)
    cleaned = DECIMAL_PRICE_RE.sub(_keep_measurement, cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _plain_item(text: str) -> str:
    """Item codes keep their wording. Dashes become commas so the PDF has neither."""
    raw = _as_text(text)
    raw = re.sub(r"(?<=[A-Za-z0-9])\s*[\u2013\u2014]\s*(?=[A-Za-z0-9])", ", ", raw)
    raw = raw.replace("\u2013", ", ").replace("\u2014", ", ")
    return re.sub(r"\s+", " ", raw).strip(" ,")


def _priced_cell(cell: str) -> bool:
    text = (cell or "").strip()
    if text.startswith("$") or text.startswith("-$") or text.startswith("Add ") or text.startswith("Less "):
        return True
    if text.endswith("%") and any(ch.isdigit() for ch in text):
        return True
    return bool(re.search(r"\$\s*\d", text))


def _price_text(amount: Decimal | None, multiplier: float) -> str:
    if amount is None:
        return ""
    if amount < 0:
        shown = _money(abs(amount), multiplier)
        return f"-{shown}" if shown else ""
    if amount == 0:
        return ""
    return _money(amount, multiplier)


class _Table:
    def __init__(self, multiplier: float) -> None:
        self.multiplier = multiplier
        self.out: list[ProcessedRow] = []
        self.header: list[str] | None = None
        self.open = False
        self.seen: set[str] = set()
        self.section = ""

    def set_section(self, title: str) -> None:
        title = customer_text(title, 1.0) or _clean_heading(title)
        title = re.sub(r"\s+", " ", title).strip(" ·")
        if not title:
            return
        if title != self.section:
            self.section = title
            self.open = False
            self.out.append(ProcessedRow(RowKind.SECTION, [title]))

    def set_header(self, labels: list[str]) -> None:
        if labels != self.header:
            self.header = labels
            self.open = False

    def add(self, cells: list[str]) -> None:
        if not self.header or not any(cell.strip() for cell in cells):
            return
        if not any(_priced_cell(cell) for cell in cells):
            return
        if not self.open:
            self.out.append(ProcessedRow(RowKind.WIDE, list(self.header)))
            self.open = True
        width = len(self.header)
        padded = list(cells) + [""] * (width - len(cells))
        self.out.append(ProcessedRow(RowKind.WIDE, padded[:width]))

    def note(self, text: str) -> None:
        cleaned = customer_text(text, self.multiplier)
        if not cleaned:
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        if normalize_builder_name(cleaned).casefold() in {
            name.casefold() for name in DAY20261210_PROFILE_BUILDERS
        }:
            return
        self.seen.add(key)
        self.open = False
        if len(cleaned) <= 80 and "$" not in cleaned:
            self.out.append(ProcessedRow(RowKind.SUBHEAD, [cleaned]))
        else:
            self.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _clean_heading(text: str) -> str:
    raw = _flat(text)
    raw = re.sub(r"\b(?:wholesale|unfinished|retail)\b", "", raw, flags=re.I)
    raw = re.sub(r"\s+", " ", raw).strip(" ,.-")
    return raw


def _anchor_notes(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """A note sitting on a new grid still has a section behind it."""
    out: list[ProcessedRow] = []
    index = 0
    while index < len(rows):
        row = rows[index]
        if row.kind in (RowKind.SUBHEAD, RowKind.PROSE):
            end = index
            while end < len(rows) and rows[end].kind in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK):
                end += 1
            if (
                end < len(rows)
                and rows[end].kind == RowKind.WIDE
                and rows[end].cells[:1] == ["Item"]
            ):
                previous = next(
                    (
                        earlier
                        for earlier in reversed(out)
                        if earlier.kind not in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK)
                    ),
                    None,
                )
                if previous is None or previous.kind != RowKind.SECTION:
                    title = next(
                        (
                            earlier.cells[0]
                            for earlier in reversed(out)
                            if earlier.kind == RowKind.SECTION and earlier.cells
                        ),
                        "Price list",
                    )
                    out.append(ProcessedRow(RowKind.SECTION, [title]))
            out.extend(rows[index:end])
            index = end
            continue
        out.append(row)
        index += 1
    return out


def _mmddyyyy_suffix(path: Path) -> date | None:
    match = _MMDDYYYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _mmddyy_suffix(path: Path) -> date | None:
    if _mmddyyyy_suffix(path) is not None:
        return None
    match = _MMDDYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return date(2000 + year, month, day)
    except ValueError:
        return None


def _printed_dates(text: str) -> list[date]:
    found: list[date] = []
    if re.fullmatch(r"\s*20\d{2}\s*", text or ""):
        return found
    parsed = _price_list_date.parse_price_list_phrase(text)
    if parsed is not None and not (
        parsed.month == 1
        and parsed.day == 1
        and re.search(rf"\b{parsed.year}\b", text or "")
        and not re.search(r"\b(?:january|jan)\b", text or "", re.I)
    ):
        found.append(parsed)
    return found


def _iter_book_text(path: Path):
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                for row in book[name].iter_rows(values_only=True):
                    for cell in row:
                        text = _as_text(cell)
                        if text:
                            yield text
        finally:
            book.close()
        return
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    if sheet.cell_type(r, c) == xlrd.XL_CELL_TEXT:
                        text = _as_text(sheet.cell_value(r, c))
                        if text:
                            yield text


def infer_for_viztech_files(files: list[Path]) -> date | None:
    """Newest filename stamp or printed effective date.

    ``_0426`` is April 1, 2026. ``_082726`` is August 27, 2026.
    ``Prices Effective July 1, 2026`` is that day. A bare ``2026`` is not a day.
    """
    found: list[date] = []
    for path in files:
        stamped = _mmddyyyy_suffix(path) or _mmddyy_suffix(path)
        if stamped is not None:
            found.append(stamped)
        else:
            month_stamp = _price_list_date.mmyy_from_path(path)
            if month_stamp is not None:
                found.append(month_stamp)
        if not path.is_file():
            continue
        try:
            texts = list(_iter_book_text(path))
        except Exception:
            continue
        for text in texts:
            found.extend(_printed_dates(text))
    return max(found) if found else None


def _sheet_blob(path: Path) -> str:
    return "\n".join(_iter_book_text(path))


def _markup_value(path: Path) -> Decimal | None:
    """Small control number on a markup sheet. Not a price."""
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                if _letters(name) not in {"markup", "mark-up"}:
                    continue
                for row in book[name].iter_rows(values_only=True):
                    for cell in row:
                        if _is_number(cell) and Decimal("0") <= _decimal(cell) <= Decimal("10"):
                            return _decimal(cell)
        finally:
            book.close()
        return None
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            if _letters(sheet.name) not in {"markup", "mark-up"}:
                continue
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    if sheet.cell_type(r, c) == xlrd.XL_CELL_NUMBER:
                        value = sheet.cell_value(r, c)
                        if 0 <= value <= 10:
                            return _decimal(value)
    return None


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261210_PROFILE_BUILDERS}:
        return "unknown"
    try:
        blob = _sheet_blob(path)
    except Exception:
        return "unknown"
    has_wholesale = bool(re.search(r"\bwholesale\b", blob, re.I))
    has_retail = bool(re.search(r"\bretail\b", blob, re.I))
    if has_retail and not has_wholesale:
        return "retail"
    if has_wholesale:
        return "wholesale"
    factor = _markup_value(path)
    # A markup of 0 or 1 with no retail title is the base list on these sheets.
    if factor is not None and factor in {Decimal("0"), _ONE}:
        return "wholesale"
    return "unknown"


def _load_xlsx_values(path: Path) -> dict[str, list[list]]:
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    out: dict[str, list[list]] = {}
    try:
        for name in book.sheetnames:
            out[name] = [list(row) for row in book[name].iter_rows(values_only=True)]
    finally:
        book.close()
    return out


def _hidden_xlsx(path: Path, sheet: str) -> set[int]:
    book = openpyxl.load_workbook(path, data_only=False)
    try:
        ws = book[sheet]
        hidden: set[int] = set()
        for letter, dim in ws.column_dimensions.items():
            if dim.hidden and re.fullmatch(r"[A-Z]+", str(letter)):
                hidden.add(_col_index(str(letter)))
        return hidden
    finally:
        book.close()


def _at(row: list, index: int):
    if row is None or index < 0 or index >= len(row):
        return None
    return row[index]


def _wood_label(value: object) -> str:
    text = _as_text(value).replace("\\", "/")
    if not text or text.startswith("=") or text.startswith("#"):
        return ""
    if re.search(r"\b(?:item|add an|two-tone|two tone)\b", text, re.I):
        return ""
    if "%" in text:
        return ""
    text = re.sub(r"\b(?:unfinished|wholesale|retail|finished)\b", "", text, flags=re.I)
    text = re.sub(r"\s*,\s*", ", ", text)
    text = re.sub(r"\s+", " ", text).strip(" ,./-")
    if not text or _banner(text):
        return ""
    return text


def _parse_item_cell(value: object) -> tuple[str, str]:
    text = _flat(value)
    match = _ITEM_LEAD_RE.match(text)
    if not match:
        return "", ""
    rest = match.group(1).strip()
    extra = ""
    paren = re.search(r"\(([^)]*)\)", rest)
    if paren:
        extra = paren.group(1).strip()
        rest = (rest[: paren.start()] + rest[paren.end() :]).strip()
    rest = re.sub(r"\s*/\s*$", "", rest).strip(" -/")
    return rest, extra


def _join_desc(*parts: str) -> str:
    found: list[str] = []
    for part in parts:
        text = _flat(part)
        if not text:
            continue
        if found and found[-1].casefold() == text.casefold():
            continue
        found.append(text)
    return ", ".join(found)


def _join_wrapped_desc(existing: str, extra: str) -> str:
    """A period then a lowercase word is one wrapped phrase, not two sentences."""
    left = (existing or "").rstrip()
    right = (extra or "").lstrip()
    if left.endswith(".") and right[:1].islower():
        return f"{left[:-1].rstrip()} {right}".strip()
    return _join_desc(existing, extra)


def _item_line(value: object) -> tuple[str, str] | None:
    """An ITEM # cell. A blank code is blank on purpose."""
    if not _ITEM_LEAD_RE.match(_flat(value)):
        return None
    return _parse_item_cell(value)


def _sku_token(value: object) -> str:
    """A side-cell code when the ITEM # line above it was blank."""
    text = _flat(value)
    if not text or " " in text or _ITEM_LEAD_RE.match(text):
        return ""
    if _SKU_TOKEN_RE.fullmatch(text):
        return _plain_item(text)
    return ""


# --- SunRise Wood main list -------------------------------------------------


_SUNRISE_PRICE_COLS = (12, 13, 14)


def _parse_sunrise_main(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = _load_xlsx_values(path)
    wholesale = None
    for name, rows in sheets.items():
        if name.casefold() == "wholesale price":
            wholesale = rows
            break
    if wholesale is None:
        return []
    table = _Table(multiplier)
    woods: dict[int, str] = {}
    name = ""
    item = ""
    item_note = ""
    for row in wholesale:
        labels: dict[int, str] = {}
        numbers: dict[int, Decimal] = {}
        for col in _SUNRISE_PRICE_COLS:
            value = _at(row, col)
            if isinstance(value, str) and value.startswith("="):
                continue
            if _positive(value):
                numbers[col] = _decimal(value)
                continue
            label = _wood_label(value)
            if label:
                labels[col] = label
        title = _as_text(_at(row, 0))
        side = _as_text(_at(row, 4))
        if labels and not numbers:
            woods = labels
            if title and not _banner(title) and title == title.upper() and len(title) > 8:
                table.set_section(title)
            elif title:
                name = title
            taken = _item_line(side)
            if taken is not None:
                item, item_note = taken
            _note_row(table, row, skip_cols=set(_SUNRISE_PRICE_COLS) | {0, 4})
            continue
        if title and not numbers and not labels and title == title.upper() and len(title) > 8:
            if not re.search(r"wholesale|phone|fax|effective|subject", title, re.I):
                table.set_section(title)
            _note_row(table, row, skip_cols={0})
            continue
        if not numbers:
            taken = _item_line(side)
            if taken is not None:
                item, item_note = taken
                if title:
                    name = title
                continue
            if side or title:
                _note_row(table, row, skip_cols=set())
            continue
        if _letters(side) == "unfinished":
            continue
        if labels:
            woods.update(labels)
        row_name = title or name
        taken = _item_line(side)
        sku = _sku_token(side)
        if taken is not None:
            row_item, note = taken
        elif sku and not item:
            row_item = sku
            note = ""
        else:
            row_item = item
            note = _join_desc(item_note, side)
        _emit_priced(table, woods, _SUNRISE_PRICE_COLS, numbers, row_item, _join_desc(row_name, note))
    return table.out


def _note_row(table: _Table, row: list, skip_cols: set[int]) -> None:
    for index, cell in enumerate(row):
        if index in skip_cols:
            continue
        if isinstance(cell, str) and not cell.startswith("="):
            table.note(cell)


def _emit_priced(
    table: _Table,
    woods: dict[int, str],
    columns: tuple[int, ...] | list[int],
    numbers: dict[int, Decimal],
    item: str,
    desc: str,
    dim: str = "",
) -> None:
    used = [col for col in columns if col in woods or col in numbers]
    if not any(col in numbers for col in used):
        return
    labels = ["Item", "Description"]
    include_dim = bool(dim)
    if include_dim:
        labels.append("Dimensions")
    for col in used:
        labels.append(woods.get(col) or "Price")
    table.set_header(labels)
    cells = [item, customer_text(desc, table.multiplier)]
    if include_dim:
        cells.append(customer_text(dim, table.multiplier))
    for col in used:
        amount = numbers.get(col)
        cells.append(_price_text(amount, table.multiplier) if amount is not None else "")
    table.add(cells)


# --- SunRise Wood bedroom / occasionals ------------------------------------


def _parse_sunrise_bedroom(path: Path, multiplier: float) -> list[ProcessedRow]:
    grids = _bedroom_grids(path)
    table = _Table(multiplier)
    for name, grid in grids.items():
        if _letters(name) in {"markup", "markupsheet"}:
            continue
        _parse_bedroom_sheet(name, grid["rows"], grid["hidden"], table)
    return table.out


def _bedroom_grids(path: Path) -> dict[str, dict]:
    if path.suffix.lower() == ".xls":
        return _bedroom_xls(path)
    return _bedroom_xlsx(path)


def _bedroom_xls(path: Path) -> dict[str, dict]:
    if xlrd is None:
        raise RuntimeError("xlrd required for .xls")
    book = xlrd.open_workbook(str(path), formatting_info=True)
    out: dict[str, dict] = {}
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        hidden = {
            col
            for col in range(sheet.ncols)
            if col in sheet.colinfo_map and sheet.colinfo_map[col].hidden
        }
        rows: list[list] = []
        for r in range(sheet.nrows):
            row: list = []
            for c in range(sheet.ncols):
                kind = sheet.cell_type(r, c)
                if kind in {xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK}:
                    row.append(None)
                else:
                    row.append(sheet.cell_value(r, c))
            rows.append(row)
        out[sheet.name] = {"rows": rows, "hidden": hidden}
    return out


def _bedroom_xlsx(path: Path) -> dict[str, dict]:
    book = openpyxl.load_workbook(path, data_only=False)
    out: dict[str, dict] = {}
    try:
        for name in book.sheetnames:
            ws = book[name]
            hidden: set[int] = set()
            for letter, dim in ws.column_dimensions.items():
                if dim.hidden and re.fullmatch(r"[A-Z]+", str(letter)):
                    hidden.add(_col_index(str(letter)))
            rows: list[list] = []
            for row in ws.iter_rows(values_only=True):
                rows.append(list(row))
            out[name] = {"rows": rows, "hidden": hidden}
    finally:
        book.close()
    return out


def _parse_bedroom_sheet(name: str, rows: list[list], hidden: set[int], table: _Table) -> None:
    """Visible labeled columns only. Hidden bases and zero placeholders stay out."""
    base = _clean_heading(name) or name
    table.set_section(base)
    stacks: dict[int, list[str]] = {}
    in_header = False
    seen_data = False
    dim_col: int | None = None
    buffer: list[dict] = []
    label_key: tuple | None = None

    def labels_now() -> dict[int, str]:
        labels: dict[int, str] = {}
        for col, parts in stacks.items():
            if col == dim_col:
                continue
            joined = ", ".join(part for part in parts if part)
            label = _wood_label(joined) or _clean_heading(joined)
            if label and not _is_dim_header(label) and not _is_item_header(label):
                labels[col] = label
        return labels

    def flush() -> None:
        nonlocal buffer, label_key
        if not buffer:
            return
        labels = buffer[0]["labels"]
        cols = [
            col
            for col in sorted(labels)
            if any(row["prices"].get(col) is not None for row in buffer)
        ]
        use_dim = any(row["dim"] for row in buffer)
        header = ["Item", "Description"]
        if use_dim:
            header.append("Dimensions")
        header.extend(labels[col] for col in cols)
        table.set_header(header)
        for row in buffer:
            cells = [row["item"], customer_text(row["desc"], table.multiplier)]
            if use_dim:
                cells.append(customer_text(row["dim"], table.multiplier))
            for col in cols:
                amount = row["prices"].get(col)
                cells.append(
                    _price_text(amount, table.multiplier) if amount is not None else ""
                )
            table.add(cells)
        buffer = []
        label_key = None

    def _later_has_price(start: int) -> bool:
        for later in rows[start + 1 :]:
            for col, value in enumerate(later):
                if col in hidden or col < 2:
                    continue
                if _positive(value) and not (isinstance(value, str) and value.startswith("=")):
                    return True
        return False

    for index, row in enumerate(rows):
        texts: dict[int, str] = {}
        prices: dict[int, Decimal] = {}
        item_number = None
        for col, value in enumerate(row):
            if col in hidden:
                continue
            if isinstance(value, str) and value.startswith("="):
                continue
            if col == 0 and _positive(value):
                item_number = value
                continue
            if _positive(value) and col >= 2:
                prices[col] = _decimal(value)
                continue
            text = _as_text(value)
            if text:
                texts[col] = text
        if prices and (item_number is not None or texts.get(0) or texts.get(1)):
            in_header = False
            seen_data = True
            labels = labels_now()
            priced = {col: amount for col, amount in prices.items() if col in labels}
            if not priced:
                continue
            key = tuple((col, labels[col]) for col in sorted(labels))
            if label_key is not None and key != label_key:
                flush()
            label_key = key
            item = _plain_item(
                _code_text(item_number)
                if item_number is not None
                else _code_text(texts.get(0, ""))
            )
            if _is_item_header(item):
                continue
            if _sunrise_qswo_typo(name, item):
                priced = {
                    col: amount
                    for col, amount in priced.items()
                    if _letters(labels.get(col, "")) != "qswo"
                }
                if not priced:
                    continue
            buffer.append(
                {
                    "labels": labels,
                    "item": item,
                    "desc": texts.get(1, ""),
                    "dim": texts.get(dim_col, "") if dim_col is not None else "",
                    "prices": priced,
                }
            )
            continue
        if (
            texts.get(1)
            and not texts.get(0)
            and not prices
            and buffer
            and not any(col >= 2 for col in texts)
        ):
            buffer[-1]["desc"] = _join_desc(buffer[-1]["desc"], texts[1])
            continue
        if any(col >= 2 for col in texts) and not prices:
            if not in_header:
                if seen_data:
                    flush()
                    stacks = {}
                    dim_col = None
                in_header = True
            prefix = ""
            prefix_col: int | None = None
            accepted: dict[int, str] = {}
            for col in sorted(texts):
                text = texts[col]
                if _is_item_header(text):
                    continue
                if _is_dim_header(text):
                    dim_col = col
                    continue
                if col <= 1:
                    if col == 0 and len(text) <= 60:
                        flush()
                        _bedroom_section(table, base, text)
                    continue
                label = _flat(text)
                if not label:
                    continue
                if label.endswith("-") and len(label) <= 24:
                    prefix = label.rstrip(" -")
                    prefix_col = col
                    continue
                if prefix and prefix_col is not None and col == prefix_col + 1:
                    label = f"{prefix} - {label}"
                    prefix = ""
                    prefix_col = None
                accepted[col] = label
            if prefix and prefix_col is not None:
                accepted[prefix_col] = prefix
            for col, label in accepted.items():
                stacks.setdefault(col, [])
                if label not in stacks[col]:
                    stacks[col].append(label)
            continue
        lone = texts.get(0, "")
        if lone and not prices:
            section_like = (
                len(lone) <= 48
                and ":" not in lone
                and not re.search(
                    r"pictured|standard\s*:|glass insert|hardware|stain|specie|\$",
                    lone,
                    re.I,
                )
                and _later_has_price(index)
            )
            flush()
            if section_like:
                _bedroom_section(table, base, lone)
            else:
                table.note(lone)
            continue
        for text in texts.values():
            table.note(text)
    flush()


def _bedroom_section(table: _Table, base: str, title: str) -> None:
    cleaned = _clean_heading(title)
    if not cleaned or _is_item_header(cleaned):
        return
    if cleaned.casefold() == base.casefold():
        table.set_section(base)
        return
    table.set_section(f"{base} · {cleaned}")


# --- Superior Woodcrafts ---------------------------------------------------


def _parse_superior(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = _load_xlsx_values(path)
    rows = next(iter(sheets.values()), [])
    table = _Table(multiplier)
    header_at = None
    for index, row in enumerate(rows):
        if _is_item_header(_at(row, 0)) and "finished" in _letters(_at(row, 4)):
            header_at = index
            break
    if header_at is None:
        return []
    for row in rows[:header_at]:
        for cell in row:
            if isinstance(cell, str):
                table.note(cell.replace("~", "/"))
    table.set_header(["Item", "Description", "Wood", "Price"])
    for row in rows[header_at + 1 :]:
        finished = _at(row, 4)
        if isinstance(finished, str) and finished.startswith("="):
            continue
        if not _positive(finished):
            continue
        item = _code_text(_at(row, 0))
        desc = _superior_description(_at(row, 1), multiplier)
        wood = _wood_label(_at(row, 2)) or _clean_heading(_as_text(_at(row, 2)))
        table.add([item, desc, wood, _price_text(_decimal(finished), multiplier)])
    return table.out


def _superior_description(value: object, multiplier: float) -> str:
    """A tilde between options reads as an estimate. Render it as a slash.

    ``-$95~Leather+$135`` stays a less/more pair. The leading minus is a
    discount, and each dollar amount is still priced once.
    """
    raw = _as_text(value).replace("~", "/")
    leading_less = bool(re.match(r"\s*-\s*\$", raw))
    shown = customer_text(raw, multiplier)
    if leading_less and shown.startswith("$"):
        shown = f"-{shown}"
    return shown


# --- TH Woodcraft ----------------------------------------------------------


def _parse_th(path: Path, multiplier: float) -> list[ProcessedRow]:
    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_f = formulas["Pricelist"] if "Pricelist" in formulas.sheetnames else formulas[formulas.sheetnames[-1]]
        sheet_v = values[sheet_f.title]
        return _parse_th_sheet(sheet_f, sheet_v, multiplier)
    finally:
        formulas.close()
        values.close()


def _th_source(sheet_f, sheet_v, row: int, col: int, depth: int = 0) -> Decimal | None:
    """Stored amount. A cross-wood formula keeps its cache or stays blank."""
    if depth > 2:
        return None
    raw = sheet_f.cell(row, col).value
    if _positive(raw) and not (isinstance(raw, str) and raw.startswith("=")):
        return _decimal(raw)
    if isinstance(raw, str) and raw.startswith("="):
        cached = sheet_v.cell(row, col).value
        if _positive(cached):
            return _decimal(cached)
        return None
    return None


def _th_finished_cols(sheet_f, row: int) -> list[int]:
    found: list[int] = []
    for col in range(1, (sheet_f.max_column or 1) + 1):
        if _letters(sheet_f.cell(row, col).value) == "finished":
            found.append(col)
    return found


def _th_wood_labels(sheet_f, wood_row: int, finished_cols: list[int]) -> list[str]:
    labels: list[str] = []
    for col in finished_cols:
        label = ""
        for look in range(col, 0, -1):
            label = _wood_label(sheet_f.cell(wood_row, look).value)
            if label:
                break
        labels.append(label or "Price")
    return labels


def _parse_th_sheet(sheet_f, sheet_v, multiplier: float) -> list[ProcessedRow]:
    """Each finished/unfinished band carries its own wood header.

    Later bands (Nola, then the reclaimed-barnwood block) replace the columns
    from the first header. Prices stay in the columns that band marks finished.
    """
    table = _Table(multiplier)
    finished_cols: list[int] = []
    labels: list[str] = []
    collection = ""
    for row in range(1, (sheet_f.max_row or 1) + 1):
        flag_cols = _th_finished_cols(sheet_f, row)
        if flag_cols:
            finished_cols = flag_cols
            labels = _th_wood_labels(sheet_f, row - 1, finished_cols)
            title = _as_text(sheet_f.cell(row, 1).value)
            if title and not _is_item_header(title) and _letters(title) not in {"finished", "unfinished"}:
                collection = title
                table.set_section(collection)
            continue
        amounts: list[Decimal | None] = []
        any_price = False
        for col in finished_cols:
            formula = sheet_f.cell(row, col).value
            amount = None
            if isinstance(formula, str) and formula.startswith("="):
                match = _ROUNDUP_SRC_RE.match(formula.replace(" ", ""))
                if match and int(match.group(2)) == row:
                    amount = _th_source(sheet_f, sheet_v, row, _col_index(match.group(1)) + 1)
            elif _positive(formula):
                amount = _decimal(formula)
            amounts.append(amount)
            any_price = any_price or amount is not None
        item = _code_text(sheet_f.cell(row, 1).value)
        desc = _as_text(sheet_f.cell(row, 2).value)
        if _is_item_header(item) and not any_price:
            continue
        if any_price and item and not _is_item_header(item):
            if collection:
                table.set_section(collection)
            table.set_header(["Item", "Description", *labels])
            cells = [item, customer_text(desc, multiplier)]
            cells.extend(_price_text(amount, multiplier) if amount is not None else "" for amount in amounts)
            table.add(cells)
            continue
        if item and not desc and not any_price and not _is_item_header(item):
            if re.search(r"wholesale|phone|fax|email|vm\b", item, re.I):
                continue
            if len(item) > 48 or "." in item:
                table.note(item)
                continue
            collection = item
            table.set_section(collection)
            continue
        if desc and not any_price:
            table.note(desc)
        elif item and not any_price:
            table.note(item)
    return table.out


# --- Timberside Woodworking ------------------------------------------------


def _parse_timberside(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    table = _Table(multiplier)
    try:
        for name in book.sheetnames:
            folded = name.casefold()
            if folded in {"markup", "cover", "index"}:
                continue
            rows = [list(row) for row in book[name].iter_rows(values_only=True)]
            if folded == "pricing notes":
                _parse_timber_notes(rows, table)
                continue
            if folded.startswith("page"):
                _parse_timber_page(rows, table, multiplier)
    finally:
        book.close()
    return table.out


def _parse_timber_notes(rows: list[list], table: _Table) -> None:
    table.set_section("Pricing notes")
    for row in rows:
        for cell in row:
            if not isinstance(cell, str) or not cell.strip():
                continue
            if _TIMBER_PROCESS_RE.search(cell):
                continue
            table.note(cell)


def _timber_labels(row: list) -> list[str]:
    """Wood names from the visible columns C:F. The hidden copy is not a header."""
    woods: list[str] = []
    for col in range(2, 6):
        woods.append(_wood_label(_at(row, col)) or "")
    while woods and not woods[-1]:
        woods.pop()
    return [label or "Price" for label in woods]


def _timber_section_row(row: list) -> bool:
    """A mid-sheet banner: a title plus wood names, and no stored prices."""
    title = _as_text(_at(row, 0))
    if not title or any(ch.isdigit() for ch in title):
        return False
    if _letters(title) in {"model", "description", "item", "note", "price"}:
        return False
    labels = [label for label in _timber_labels(row) if label and label != "Price"]
    if len(labels) < 2:
        return False
    for col in range(8, 12):
        value = _at(row, col)
        if isinstance(value, str) and value.startswith("="):
            return False
        if _positive(value) and not isinstance(value, str):
            return False
    return True


def _timber_quantity(row: list, wood_count: int) -> list[str]:
    notes: list[str] = []
    for col in range(8 + wood_count, 12):
        for source in (col, col - 6):
            value = _at(row, source)
            if not isinstance(value, str) or not value.strip() or value.startswith("="):
                continue
            text = _flat(value)
            if text and text not in notes:
                notes.append(text)
    return notes


def _parse_timber_page(rows: list[list], table: _Table, multiplier: float) -> None:
    if not rows:
        return
    title = _clean_heading(_as_text(_at(rows[0], 0)))
    woods = _timber_labels(rows[0])
    if title:
        table.set_section(title)
    current: dict | None = None

    def flush() -> None:
        nonlocal current
        if not current:
            return
        if not any(amount is not None for amount in current["prices"]):
            current = None
            return
        table.set_section(title or table.section or "Price list")
        table.set_header(["Item", "Description", *woods])
        cells = [
            current["item"],
            customer_text(current["desc"], multiplier),
        ]
        cells.extend(
            _price_text(amount, multiplier) if amount is not None else ""
            for amount in current["prices"]
        )
        table.add(cells)
        current = None

    for row in rows[1:]:
        if _timber_section_row(row):
            flush()
            title = _clean_heading(_as_text(_at(row, 0)))
            woods = _timber_labels(row)
            if title:
                table.set_section(title)
            continue
        prices: list[Decimal | None] = []
        for offset, col in enumerate(range(8, 12)):
            if offset >= len(woods):
                break
            visible = _at(row, col - 6)
            value = _at(row, col)
            # A number that exists only in the hidden twin, with the visible
            # cell blank, is not a price.
            if _blank_cell(visible):
                prices.append(None)
                continue
            if isinstance(value, str) and value.startswith("="):
                prices.append(None)
                continue
            prices.append(_decimal(value) if _positive(value) else None)
        if any(amount is not None for amount in prices):
            flush()
            item = _code_text(_at(row, 0)) or _code_text(_at(row, 6))
            desc = _as_text(_at(row, 1)) or _as_text(_at(row, 7))
            notes = _timber_quantity(row, len(woods))
            if notes:
                desc = _join_desc(desc, *notes)
            if _is_item_header(item) or re.search(r"wholesale", desc, re.I):
                continue
            current = {"item": item, "desc": desc, "prices": prices}
            continue
        extra = _as_text(_at(row, 1)) or _as_text(_at(row, 7))
        if current and extra and not _banner(extra):
            current["desc"] = _join_wrapped_desc(current["desc"], extra)
            continue
        loose = extra or _as_text(_at(row, 0))
        if loose:
            if _letters(loose) in {
                "description",
                "model",
                "item",
                "wholesaleprice",
                "price",
            }:
                continue
            flush()
            table.note(loose)
    flush()


# --- Troy Acres ------------------------------------------------------------


def _parse_troy(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    table = _Table(multiplier)
    table.set_header(["Item", "Description", "Price"])
    try:
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible":
                continue
            if name.casefold() in {"markup", "cover", "master"}:
                continue
            _parse_troy_sheet(ws, table, multiplier)
    finally:
        book.close()
    return table.out


def _troy_identity(price_group: dict, groups: list[dict], hidden: set[int]) -> dict:
    """Visible item and description. The stored column is only the price."""
    chosen = price_group
    for group in groups:
        if group["item"] >= price_group["item"]:
            break
        if group["item"] not in hidden:
            chosen = group
    if chosen is price_group and price_group["item"] in hidden:
        for group in groups:
            if group["item"] not in hidden:
                return group
    return chosen


def _parse_troy_sheet(ws, table: _Table, multiplier: float) -> None:
    rows = list(ws.iter_rows(values_only=True))
    header_at = None
    for index, row in enumerate(rows[:8]):
        labels = [_letters(cell) for cell in row]
        if labels.count("item") >= 1 and "price" in labels:
            header_at = index
            break
    if header_at is None:
        return
    groups: list[dict] = []
    current: dict = {}
    for col, cell in enumerate(rows[header_at]):
        token = _letters(cell)
        if token.startswith("item"):
            current = {"item": col}
        elif _is_desc_header(cell) and "item" in current:
            current["desc"] = col
        elif token == "price" and "item" in current:
            current["price"] = col
            groups.append(current)
            current = {}
    if not groups:
        return
    stored = []
    for group in groups:
        numbers = 0
        formulas = 0
        for row in rows[header_at + 1 : header_at + 12]:
            value = _at(row, group["price"])
            if isinstance(value, str) and value.startswith("="):
                formulas += 1
            elif _positive(value):
                numbers += 1
        if numbers >= formulas:
            stored.append(group)
    if not stored:
        stored = groups[:1]
    hidden = _hidden_column_indexes(ws)
    table.set_header(["Item", "Description", "Price"])
    for row in rows[header_at + 1 :]:
        for group in stored:
            identity = _troy_identity(group, groups, hidden)
            amount = _at(row, group["price"])
            price = ""
            if _positive(amount) and not isinstance(amount, str):
                price = _price_text(_decimal(amount), multiplier)
            elif isinstance(amount, str) and not amount.startswith("="):
                price = customer_text(amount, multiplier)
                if not _priced_cell(price):
                    price = ""
            item = _code_text(_at(row, identity["item"])) or _code_text(_at(row, group["item"]))
            desc = _as_text(_at(row, identity.get("desc", identity["item"])))
            if not desc:
                desc = _as_text(_at(row, group.get("desc", group["item"])))
            other_desc = _as_text(_at(row, group.get("desc", group["item"])))
            if _DISCONTINUED_RE.search(" ".join((item, desc, other_desc))):
                continue
            desc = _CATALOG_NOTE_RE.sub(" ", desc)
            desc = re.sub(r"\s{2,}", " ", desc).strip(" ,;")
            if _is_item_header(item):
                continue
            shown = customer_text(desc, multiplier)
            if not price:
                if not item or not _priced_cell(shown):
                    continue
            table.add([item, shown, price])


def _parse_file(path: Path, builder_name: str, multiplier: float) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "sunrise wood":
        if path.suffix.lower() == ".xls":
            return _parse_sunrise_bedroom(path, multiplier)
        sheets = _load_xlsx_values(path)
        if any(name.casefold() == "wholesale price" for name in sheets):
            return _parse_sunrise_main(path, multiplier)
        return _parse_sunrise_bedroom(path, multiplier)
    if key == "superior woodcrafts":
        return _parse_superior(path, multiplier)
    if key == "th woodcraft":
        return _parse_th(path, multiplier)
    if key == "timberside woodworking":
        return _parse_timberside(path, multiplier)
    if key == "troy acres":
        return _parse_troy(path, multiplier)
    return []


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261210_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261210 handler for {builder_name}"])
    title = f"{normalize_builder_name(builder_name)} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda item: item.name):
        basis = detect_basis(path, builder_name)
        applied = multiplier if basis == "wholesale" else 1.0
        if basis != "wholesale":
            warnings.append(
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
        all_rows.append(ProcessedRow(RowKind.SECTION, [section_title_from_path(path)]))
        parsed = _parse_file(path, builder_name, applied)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    all_rows = _anchor_notes(all_rows)
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)
