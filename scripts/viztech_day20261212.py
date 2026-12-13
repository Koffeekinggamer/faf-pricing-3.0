"""Day-pack (2026-12-12) Viztech parse rules.

Unique Creations, Veraluxe, Walnut Lane Poly, and Wengerd Wood Products.
Day-specific parsing lives here so the shared engine stays a dispatch hook.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another column. A formula is not evaluated:
the stored amount is the price, and a missing cache is left blank. A vendor
cache on a same-row formula is that cell's price. When a list is already
retail, the multiplier is not applied.

Walnut Lane Poly is the exception on the factor: retail is
ceil(wholesale * Decimal("3.0")), applied once. A caller that still passes
2.7 does not scale that sheet, and a 2.7 retail is not scaled again.

Basis for this pack:
- Unique Creations: the visible sheet is the price list. Its markup cell is
  1, so the stored Price column is the list. The hidden copy and the cover
  are not a second price. No retail title.
- Veraluxe: the markup cell is 1. Collection sheets show each wood from its
  own cached formula. A missing cache stays blank. Hidden columns, the
  hidden master, and the index are not published. No retail title.
- Walnut Lane Poly: the sheet is titled wholesale. The markup cell is 1.
  Columns C through E are the cached finished prices. Retail is
  ceil(wholesale * Decimal("3.0")), once, for those cells and for inline
  dollar add-ons. The base columns beside them, and the notes that say
  those columns calculate C through E, are not published.
- Wengerd Wood Products: the markup percent and the added amount are both
  0, and the sheets say the figures are finished prices. A column marked
  unfinished is dropped. The hidden base behind a finished formula is not
  a second price. Percent notes for other woods stay percents.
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
from scripts.pdf_quality_check import TRAILING_ADD_RE
from scripts.pricing_lib import DECIMAL_PRICE_RE, DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import ViztechBuildResult, section_title_from_path

DAY20261212_PROFILE_BUILDERS = frozenset(
    {
        "Unique Creations",
        "Veraluxe",
        "Walnut Lane Poly",
        "Wengerd Wood Products",
    }
)

BASIS_NOTES = {
    "Unique Creations": (
        "Wholesale. The visible price sheet's markup cell is 1, so the "
        "stored Price column is the list. The hidden copy is not a second "
        "price. No retail title."
    ),
    "Veraluxe": (
        "Wholesale. The markup cell is 1. Each visible wood column keeps "
        "its own cached formula, and a missing cache stays blank. Hidden "
        "columns and the hidden master are not published. No retail title."
    ),
    "Walnut Lane Poly": (
        "Wholesale. The sheet is titled wholesale and the markup cell is "
        "1. Retail is ceil(wholesale * Decimal('3.0')), once. The cached "
        "prices in the finished columns are the list. The base columns "
        "and the notes that describe them are not published."
    ),
    "Wengerd Wood Products": (
        "Wholesale. The markup percent and the added amount are 0, and "
        "the sheets call the figures finished prices. Unfinished columns "
        "are dropped. A percent note for another wood stays a percent."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_MMYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_DISCLAIMER_RE = re.compile(r"subject\s+to\s+change|without\s+notice", re.I)
_MEASURE_BEFORE_RE = re.compile(r"[xX×]\s*$")
_MEASURE_AFTER_RE = re.compile(
    r"""^\s*(?:["″”']|[WDHLTwdhlt]\b|in(?:ch(?:es)?)?\b|ft\b|mm\b|cm\b|yds?\b|yards?\b)"""
)
_YARDAGE_RE = re.compile(r"\b(?:yardage|yards?|yds?)\b", re.I)
_MARKUP_LINE_RE = re.compile(r"\bmark[\s-]*up\b", re.I)
_OPTION_RE = re.compile(r"\b(?:add|deduct)\b", re.I)
_BARE_OPTION_RE = re.compile(
    r"^(?:add|deduct)"
    r"(?:\s+to\s+finished\s+prices?|\s+per\s+(?:leaf|table))?$",
    re.I,
)
_PLAIN_NUM_RE = re.compile(r"^\$?\d+(?:\.\d+)?$")
_SKU_RE = re.compile(r"^[A-Z]{1,8}(?:-[A-Z0-9]+)*\d[\w./-]*$", re.I)
_PROCESS_RE = re.compile(
    r"\b(?:cancellations?|lead\s+times?|rush\s+orders?|past\s+due|accounts\s+past)\b",
    re.I,
)
_NOTE_START_RE = re.compile(
    r"^(?:please|comes\s+standard|if\s+you|this\s+set|this\s+is|subject|"
    r"one\s+week|place\s+your|to\s+download|our\s+website|all\s+other)\b",
    re.I,
)
_PAGE_INDEX_MAX = Decimal("40")
_ONE = Decimal("1")
_ZERO = Decimal("0")
# Judson: Walnut Lane Poly retail is this factor, not the 2.7 catalog default.
WALNUT_LANE_POLY_MULTIPLIER = Decimal("3.0")
# Spreadsheet instructions for the hidden base columns. Not customer copy.
_BASE_INSTRUCTION_RE = re.compile(
    r"columns?\s+[A-Z](?:\s*,\s*[A-Z])+"
    r"|calculate\s+columns"
    r"|base\s+price\s+to"
    r"|base\s+to\s+calculate"
    r"|\bare\s+the\s+base\b",
    re.I,
)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261212_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """Empty price cells stay blank. The shared table would paint an em dash."""
    if not is_day_pack_builder(builder_name):
        return {}
    return {"empty_table_cells_as_dash": False}


def _price_factor(multiplier: float | Decimal) -> Decimal:
    """Decimal factor. ``Decimal('3.0')`` stays ``Decimal('3.0')``."""
    if isinstance(multiplier, Decimal):
        return multiplier
    return Decimal(str(multiplier))


def _base_instruction(text: str) -> bool:
    return bool(_BASE_INSTRUCTION_RE.search(text or ""))


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float | Decimal) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars.

    Walnut Lane Poly passes ``Decimal('3.0')``, so the product is
    ``ceil(wholesale * Decimal('3.0'))`` and that factor is applied once.
    """
    product = Decimal(str(amount)) * _price_factor(multiplier)
    return int(product.to_integral_value(rounding=ROUND_UP))


def _money(amount: Decimal | int | float | str, multiplier: float | Decimal) -> str:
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


def _as_text(value: object, *, keep_breaks: bool = False) -> str:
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
    text = text.replace("\u2013", ", ").replace("\u2014", ", ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if not keep_breaks:
        text = text.replace("\n", " ")
    else:
        text = re.sub(r"[ \t]*\n[ \t]*", "\n", text)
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
        "notes",
        "index",
    }:
        return True
    if re.fullmatch(r"(?:20\d{2}\s+)?wholesale\s+price\s+sheet", token):
        return True
    if token in {"prices shown are finished prices", "price list", "price sheet"}:
        return True
    return False


def _real_street(text: str) -> bool:
    match = STREET_LINE_RE.search(text or "")
    if not match:
        return False
    if re.fullmatch(r"\d{1,5}\s+way", match.group(0), re.I):
        rest = text[: match.start()] + text[match.end() :]
        return _real_street(rest)
    return True


def customer_text(text: str, multiplier: float | Decimal) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    if _base_instruction(str(text)):
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    raw = raw.replace("\u2013", ", ").replace("\u2014", ", ")
    raw = re.sub(r"(?<=[A-Za-z0-9])\s*[\u2013\u2014]\s*(?=[A-Za-z0-9])", ", ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = raw.replace("**", "")
    if re.fullmatch(r"#(?:VALUE|REF|N/A|NAME|DIV/0|NULL|GETTING_DATA)!?", raw, re.I):
        return ""
    if not raw or _banner(raw) or _DISCLAIMER_RE.search(raw) or _base_instruction(raw):
        return ""
    if re.search(r"\b(?:price\s*list|price\s*sheet|wholesale\s+price)\b", raw, re.I):
        return ""
    if re.fullmatch(
        r"(?:effective\s*:?\s*)?[A-Za-z]+\s+\d{1,2}(?:st|nd|rd|th)?,?\s+20\d{2}"
        r"(?:\s*\([^)]*\))?",
        raw.strip(),
        re.I,
    ):
        return ""
    if _PROCESS_RE.search(raw):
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
    if re.search(r"\bplease\s+contact\b", raw, re.I):
        return ""
    if (
        is_dealer_terms_text(cleaned)
        or is_builder_contact_text(cleaned)
        or ZIP_STATE_RE.search(cleaned)
        or EMAIL_RE.search(cleaned)
        or PHONE_NUMBER_RE.search(cleaned)
        or _real_street(cleaned)
        or re.search(
            r"\b(?:viztech|password|https?://|www\.|mark[\s-]*up|portal|website)\b",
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
    if not cleaned or is_dealer_terms_text(cleaned) or _base_instruction(cleaned):
        return ""
    if re.search(r"\bfinish\s+shops?\b", cleaned, re.I):
        return ""
    if re.search(r"\b(?:net\s+\d+\b|terms\s+of\s+payment|payment\s+terms)\b", cleaned, re.I):
        return ""
    cleaned = re.sub(r"(?<=net)\s+(?=\d)", ", ", cleaned, flags=re.I)
    cleaned = re.sub(
        r"(?:\s*[-,]\s*)?\bask\s+for\s+availability\b(?:\s*\([^)]*\))?",
        "",
        cleaned,
        flags=re.I,
    )
    cleaned = re.sub(r"^[•·]\s*", "", cleaned)
    cleaned = re.sub(r"\.\s*,", ",", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-.")
    if not cleaned:
        return ""
    if re.search(r"\b(?:view\s+colors|see\s+their\s+website)\b", cleaned, re.I):
        return ""
    if re.fullmatch(
        r"(?:item\s*#?|description|model|wood(?:\s+species)?|retail(?:\s+price)?|"
        r"wholesale(?:\s+price)?|unfin\.?\s*retail|fin\.?\s*retail|finished|unfinished|"
        r"id\s*#?)",
        cleaned,
        re.I,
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
    # Fabric yardage is a quantity. 1.75 yds stays 1.75, never ceil(x * 2.7).
    if not _YARDAGE_RE.search(cleaned):
        cleaned = DECIMAL_PRICE_RE.sub(_keep_measurement, cleaned)
    cleaned = re.sub(r"\s+,", ",", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if re.fullmatch(r"please", cleaned, re.I):
        return ""
    if TRAILING_ADD_RE.search(cleaned) or re.search(r",\s*add\s*$", cleaned, re.I):
        cleaned = re.sub(r",?\s*\badd\s*$", "", cleaned, flags=re.I).strip(" ,;/-")
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _priced_cell(cell: str) -> bool:
    text = (cell or "").strip()
    if text.startswith("$") or text.startswith("-$") or text.startswith("Add ") or text.startswith("Less "):
        return True
    if text.endswith("%") and any(ch.isdigit() for ch in text):
        return True
    return bool(re.search(r"\$\s*\d", text))


def _wholesale_token(amount: Decimal) -> str:
    if amount == amount.to_integral_value():
        return str(int(amount))
    return format(amount.quantize(Decimal("0.01")), "f")


def _plain_amount(text: str) -> Decimal | None:
    raw = (text or "").replace(",", "").strip()
    if not _PLAIN_NUM_RE.match(raw):
        return None
    if raw.startswith("$"):
        raw = raw[1:]
    value = Decimal(raw)
    if value <= 0:
        return None
    return value


def _paired_use_price(texts: dict[int, str]) -> str:
    """Keep a species label on the same line as its 'Use ... Prices' note."""
    use = ""
    label = ""
    for col in sorted(texts):
        text = texts[col]
        if re.search(r"\buse\b.+\bprices?\b", text, re.I):
            use = text
        elif not label and col <= 2 and text:
            label = text
    if use and label:
        return f"{label}, {use}"
    return ""


def _price_text(amount: Decimal | None, multiplier: float | Decimal) -> str:
    if amount is None:
        return ""
    if amount < 0:
        shown = _money(abs(amount), multiplier)
        return f"-{shown}" if shown else ""
    if amount == 0:
        return ""
    return _money(amount, multiplier)


def _clean_heading(text: str) -> str:
    raw = _flat(text)
    raw = re.sub(r"\b(?:wholesale|unfinished|retail|dealer)\b", "", raw, flags=re.I)
    raw = re.sub(r"\s+", " ", raw).strip(" ,.-")
    return raw


class _Table:
    def __init__(self, multiplier: float | Decimal) -> None:
        self.multiplier = multiplier
        self.out: list[ProcessedRow] = []
        self.header: list[str] | None = None
        self.open = False
        self.seen: set[str] = set()
        self.subhead = ""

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

    def heading(self, title: str) -> None:
        title = _clean_heading(title)
        if not title or re.search(r"price\s*list|price\s*sheet|markup|wholesale", title, re.I):
            return
        if len(title) > 90:
            title = title[:87].rstrip(" ,") + "..."
        if title.casefold() == self.subhead.casefold():
            return
        self.subhead = title
        self.open = False
        self.out.append(ProcessedRow(RowKind.SUBHEAD, [title]))

    def note(self, text: str) -> None:
        cleaned = customer_text(text, self.multiplier)
        if not cleaned:
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        if normalize_builder_name(cleaned).casefold() in {
            name.casefold() for name in DAY20261212_PROFILE_BUILDERS
        }:
            return
        self.seen.add(key)
        self.open = False
        if len(cleaned) <= 80 and "$" not in cleaned and not cleaned.startswith("-"):
            self.out.append(ProcessedRow(RowKind.SUBHEAD, [cleaned]))
        else:
            self.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _suffix_date(path: Path) -> date | None:
    """Trailing file stamp only. ``_2027_..._1126`` is November 2026, not month 20."""
    name = path.name
    match = _MMDDYYYY_SUFFIX_RE.search(name)
    if match:
        month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        try:
            return date(year, month, day)
        except ValueError:
            return None
    match = _MMDDYY_SUFFIX_RE.search(name)
    if match:
        month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        try:
            return date(2000 + year, month, day)
        except ValueError:
            return None
    match = _MMYY_SUFFIX_RE.search(name)
    if not match:
        return None
    month, year = int(match.group(1)), int(match.group(2))
    if not 1 <= month <= 12:
        return None
    return date(2000 + year, month, 1)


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
    """Newest trailing filename stamp or printed effective date.

    ``_0426`` is April 1, 2026. ``_051126`` is May 11, 2026.
    ``_1126`` after a ``_2027`` catalog year is November 1, 2026.
    ``Effective: January 15, 2026`` and ``April 1st 2026`` are those days.
    A bare ``2027`` is not a day.
    """
    found: list[date] = []
    for path in files:
        stamped = _suffix_date(path)
        if stamped is not None:
            found.append(stamped)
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


def _markup_factor(path: Path) -> Decimal | None:
    """Small control number on a markup cell. Not a price."""
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                folded = _letters(name)
                if folded not in {"markup", "markupsheet"} and "markup" not in folded:
                    # A one-cell markup sheet, or a cell whose formula is the name.
                    if folded not in {"sheet1"}:
                        continue
                for row in book[name].iter_rows(values_only=True):
                    for cell in row:
                        if _is_number(cell) and _ZERO <= _decimal(cell) <= Decimal("10"):
                            return _decimal(cell)
            # Named amount sitting on the first rows of a price sheet.
            for name in book.sheetnames:
                ws = book[name]
                for row in ws.iter_rows(max_row=4, max_col=8, values_only=True):
                    labels = [_letters(cell) for cell in row]
                    if any(token in {"markup", "entermarkuppercentage"} for token in labels):
                        for cell in row:
                            if _is_number(cell) and _ZERO <= _decimal(cell) <= Decimal("10"):
                                return _decimal(cell)
        finally:
            book.close()
        return None
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path), formatting_info=False)
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            if "markup" not in sheet.name.casefold() and _letters(sheet.name) != "sheet1":
                # The visible Unique Creations sheet keeps the factor in a markup column.
                pass
            header = [sheet.cell_value(0, c) if sheet.nrows else "" for c in range(sheet.ncols)]
            if any(_letters(cell) == "markup" for cell in header):
                for c, cell in enumerate(header):
                    if _letters(cell) != "markup":
                        continue
                    for r in range(1, sheet.nrows):
                        if sheet.cell_type(r, c) == xlrd.XL_CELL_NUMBER:
                            value = sheet.cell_value(r, c)
                            if 0 <= value <= 10:
                                return _decimal(value)
            if _letters(sheet.name) in {"markup"}:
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
    if key not in {name.casefold() for name in DAY20261212_PROFILE_BUILDERS}:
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
    factor = _markup_factor(path)
    if factor is not None and factor in {_ZERO, _ONE}:
        return "wholesale"
    return "unknown"


def _hidden_columns(ws) -> set[int]:
    """1-based hidden column indexes."""
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        token = str(letter)
        if re.fullmatch(r"[A-Z]+", token):
            hidden.add(_col_index(token) + 1)
    return hidden


def _stored_amount(raw: object, cached: object, *, formula_only: bool) -> Decimal | None:
    if isinstance(raw, str) and raw.startswith("="):
        compact = re.sub(r"\s+", "", raw)
        if re.fullmatch(r"=?markup", compact, re.I) or compact.lower() in {"=markup", "=L"}:
            return None
        if _positive(cached):
            return _decimal(cached)
        return None
    if formula_only:
        return None
    if _positive(raw):
        return _decimal(raw)
    return None


def _stored_text(raw: object, cached: object) -> str:
    if isinstance(raw, str) and raw.startswith("="):
        if isinstance(cached, str):
            return _as_text(cached, keep_breaks=True)
        return ""
    if _is_number(raw):
        return ""
    # Wood headers already wrap in the sheet. Keep those breaks so a short
    # first word is not what sizes the column.
    return _as_text(raw, keep_breaks=True)


def _header_width(text: str) -> float:
    from reportlab.pdfbase.pdfmetrics import stringWidth

    return stringWidth(text, "Helvetica", 8)


_HEADER_BREAK_WORDS = frozenset({"&", "+", "R."})


def _reflow_header_words(words: list[str], cap: float) -> list[str]:
    lines: list[str] = []
    buf: list[str] = []
    for word in words:
        if buf and word in _HEADER_BREAK_WORDS:
            lines.append(" ".join(buf))
            buf = [word]
            continue
        trial = " ".join(buf + [word])
        if buf and _header_width(trial) > cap:
            lines.append(" ".join(buf))
            buf = [word]
        else:
            buf.append(word)
    if buf:
        lines.append(" ".join(buf))
    return lines


def _wrap_header(text: str) -> str:
    """Break a wood header so the first line is the widest line.

    The shared table sizes a column from its first line only, then stacks
    every word when the cell has no newline. A short first word (``R.`` or
    ``2``) lets ``WALNUT`` and ``STANDARD`` paint into the next column or
    the page margin. Source cells that already wrap stay wrapped.
    """
    raw_lines = [line.strip() for line in re.split(r"[\r\n]+", text) if line.strip()]
    if not raw_lines:
        return ""
    lines = [
        " ".join(word.strip(" ,") for word in line.split() if word.strip(" ,"))
        for line in raw_lines
    ]
    lines = [line for line in lines if line]
    if not lines:
        return ""
    if len(lines) == 1:
        words = lines[0].split()
        if len(words) <= 1:
            return words[0]
        packed = _reflow_header_words(words, 82)
        # Pull words onto line 1 until it is at least as wide as every later word.
        rest = [word for line in packed[1:] for word in line.split()]
        first = packed[0]
        while rest and _header_width(first) + 0.5 < max(_header_width(word) for word in rest):
            if rest[0] in _HEADER_BREAK_WORDS:
                break
            first = f"{first} {rest.pop(0)}"
        lines = [first, *_reflow_header_words(rest, _header_width(first))]
        if len(lines) == 1 and _header_width(words[0]) + 0.5 < max(
            _header_width(word) for word in words
        ):
            # A non-breaking space keeps the stacker from isolating "R.".
            # Paragraph escape turns it back into a space after the column is measured.
            return "\u00a0".join(words)
        return "\n".join(line for line in lines if line)
    while len(lines) > 1 and _header_width(lines[0]) + 0.5 < max(
        _header_width(line) for line in lines[1:]
    ):
        nxt = lines[1].split()
        if not nxt or nxt[0] in _HEADER_BREAK_WORDS:
            break
        lines[0] = f"{lines[0]} {nxt[0]}"
        rest = " ".join(nxt[1:])
        if rest:
            lines[1] = rest
        else:
            del lines[1]
    cap = _header_width(lines[0])
    out = [lines[0]]
    for line in lines[1:]:
        if _header_width(line) <= cap + 0.5:
            out.append(line)
        else:
            out.extend(_reflow_header_words(line.split(), cap))
    return "\n".join(line for line in out if line)


def _column_label(text: str) -> str:
    raw = _as_text(text, keep_breaks=True)
    flat = re.sub(r"\s+", " ", raw).strip(" ,")
    if not flat or flat.startswith("=") or _base_instruction(raw) or _base_instruction(flat):
        return ""
    token = _letters(raw)
    if token in {
        "finished",
        "unfinished",
        "hide",
        "price",
        "item",
        "itemno",
        "itemnumber",
        "add",
        "markup",
        "wholesale",
        "retail",
        "sku",
        "id",
        "description",
        "name",
        "dimensions",
        "tofinishedprices",
        "addtofinishedprice",
    }:
        return ""
    if "$" in raw or "%" in raw:
        return ""
    if len(raw) > 160:
        return ""
    if token in {"na", "n"}:
        return ""
    if re.search(r"\bno\s+extra\s+charge\b", raw, re.I):
        return ""
    if re.search(r"\b(?:use|add)\b.+\b(?:price|prices)\b", raw, re.I):
        return ""
    if re.search(
        r"\b(?:please|comes\s+standard|subject\s+to|phone|email|wholesale|dealer|markup)\b",
        raw,
        re.I,
    ):
        return ""
    # A note in a price column is not a wood header. It was replacing the
    # CONESTOGA columns with one sentence, so 3101-3112 lost their prices.
    if re.search(r"\b(?:shown\s+with|be\s+sure|specify\s+design)\b", raw, re.I):
        return ""
    # "C.O.M - Deduct" is an option, not a wood species.
    if _OPTION_RE.search(flat):
        return ""
    kept: list[str] = []
    for line in raw.split("\n"):
        line = re.sub(r"\b(?:wholesale|unfinished|retail|dealers?)\b", "", line, flags=re.I)
        line = re.sub(r"\s+", " ", line).strip(" ,./-")
        if line:
            kept.append(line)
    if not kept:
        return ""
    return _wrap_header("\n".join(kept))


def _looks_like_code(text: str) -> bool:
    raw = _flat(text)
    if not raw or len(raw) > 24:
        return False
    if _SKU_RE.match(raw):
        return True
    if re.fullmatch(r"\d{2,6}(?:-\d+)?", raw):
        return True
    if re.fullmatch(r"[A-Z]{2,10}", raw) and raw not in {"ITEM", "PRICE", "NOTES"}:
        return True
    return False


def _is_page_index(amount: Decimal) -> bool:
    return (
        amount == amount.to_integral_value()
        and _ONE <= amount <= _PAGE_INDEX_MAX
    )


def _product_label(texts: dict[int, str]) -> str:
    for col in sorted(texts):
        text = texts[col]
        if not text:
            continue
        if _NOTE_START_RE.search(text):
            return ""
        if "$" in text or "%" in text:
            return ""
        if len(text) > 60:
            return ""
        return text
    return ""


def _flag_roles(texts: dict[int, str]) -> dict[int, str]:
    roles: dict[int, str] = {}
    for col, text in texts.items():
        token = _letters(text)
        if token in {"finished", "unfinished"}:
            roles[col] = token
    return roles


def _woods_from_labels(labels: dict[int, str], roles: dict[int, str]) -> dict[int, str]:
    woods: dict[int, str] = {}
    if not roles:
        for col, label in labels.items():
            if label:
                woods[col] = label
        return woods
    for col, role in roles.items():
        if role != "finished":
            continue
        label = labels.get(col) or labels.get(col - 1) or ""
        if label:
            woods[col] = label
    return woods


def _collection_title(text: str) -> str:
    raw = _flat(text)
    if not raw or raw.startswith(("•", "-", "–")):
        return ""
    if len(raw) > 70 or "$" in raw or "%" in raw:
        return ""
    if re.search(
        r"\b(?:please|enter|item|note|standard|comes|subject|markup|price\s*list|price\s*sheet)\b",
        raw,
        re.I,
    ):
        return ""
    if _letters(raw) in {"item", "itemno", "finished", "unfinished", "price", "description"}:
        return ""
    return raw


class _Grid:
    """One sheet of finished prices. Formulas contribute their cache only."""

    def __init__(
        self,
        table: _Table,
        *,
        formula_only: bool,
        honor_flags: bool,
        keep_plain_options: bool = True,
    ) -> None:
        self.table = table
        self.formula_only = formula_only
        self.honor_flags = honor_flags
        # Walnut Lane Poly's base columns are plain numbers beside a formula.
        # Publishing them repeats the wood headers and the base-price notes.
        self.keep_plain_options = keep_plain_options
        self.roles: dict[int, str] = {}
        self.woods: dict[int, str] = {}
        self.pending: dict[int, str] = {}
        self.amount_cols: set[int] = set()

    def parse(self, ws_f, ws_v) -> None:
        hidden = _hidden_columns(ws_f)
        max_row = ws_f.max_row or 1
        max_col = ws_f.max_column or 1
        parsed: list[tuple[dict[int, str], dict[int, Decimal]]] = []
        seen: dict[int, list[Decimal]] = {}
        for row in range(1, max_row + 1):
            texts: dict[int, str] = {}
            amounts: dict[int, Decimal] = {}
            plain: dict[int, Decimal] = {}
            for col in range(1, max_col + 1):
                if col in hidden:
                    continue
                raw = ws_f.cell(row, col).value
                cached = ws_v.cell(row, col).value
                # Column A stored numbers are item codes, not a price column.
                if (
                    self.formula_only
                    and col == 1
                    and _is_number(raw)
                    and not (isinstance(raw, str) and str(raw).startswith("="))
                ):
                    texts[1] = _code_text(raw)
                    continue
                amount = _stored_amount(raw, cached, formula_only=self.formula_only)
                if amount is not None:
                    amounts[col] = amount
                    seen.setdefault(col, []).append(amount)
                    continue
                # A typed option amount (C.O.M deduct 20) is not a formula.
                # Keep it only on an add/deduct row so base costs stay hidden.
                if (
                    self.formula_only
                    and _positive(raw)
                    and not (isinstance(raw, str) and str(raw).startswith("="))
                ):
                    plain[col] = _decimal(raw)
                    continue
                text = _stored_text(raw, cached)
                if text:
                    texts[col] = text
            if (
                self.keep_plain_options
                and plain
                and any(_OPTION_RE.search(text) for text in texts.values())
            ):
                if not any(_MARKUP_LINE_RE.search(text) for text in texts.values()):
                    for col, value in plain.items():
                        amounts.setdefault(col, value)
                        seen.setdefault(col, []).append(value)
            parsed.append((texts, amounts))
        # A column whose only numbers are page-index integers is not a price.
        self.amount_cols = {
            col
            for col, vals in seen.items()
            if any(not _is_page_index(val) for val in vals)
        }
        for texts, amounts in parsed:
            self._row(texts, amounts)

    def _row(self, texts: dict[int, str], amounts: dict[int, Decimal]) -> None:
        if not texts and not amounts:
            return
        roles = _flag_roles(texts) if self.honor_flags else {}
        if roles:
            self.roles = roles
            self.woods = _woods_from_labels(self.pending, roles)
            self.pending = {}
            return
        labels: dict[int, str] = {}
        for col, text in texts.items():
            if col < 3 or col not in self.amount_cols:
                continue
            label = _column_label(text)
            if label:
                labels[col] = label
        if labels and not amounts:
            proposed = (
                _woods_from_labels(labels, self.roles) if self.roles else dict(labels)
            )
            # A lone repeat of one existing wood must not drop the other columns.
            if (
                proposed
                and self.woods
                and len(proposed) == 1
                and set(proposed) <= set(self.woods)
            ):
                for col in (1, 2):
                    title = _collection_title(texts.get(col, ""))
                    if title:
                        self.table.heading(title)
                        break
                return
            self.pending = labels
            if proposed:
                self.woods = proposed
            for col in (1, 2):
                title = _collection_title(texts.get(col, ""))
                if title:
                    self.table.heading(title)
                    break
            return
        item, amounts = self._split_item(texts, amounts)
        # An add/deduct amount in the next cell is often outside the finished
        # wood columns. Price every adjacent figure, not only the one column
        # the wood header would keep.
        if self._option_amount_off_price_cols(texts, amounts) and self._emit_option(
            texts, amounts
        ):
            return
        if self._emit(item, texts, amounts):
            return
        if self._emit_option(texts, amounts):
            return
        # A category banner can sit in a long description cell (Walnut Lane pages).
        banner = texts.get(2, "") if _letters(texts.get(1, "")) in {"item", "itemno"} else ""
        if banner:
            self.table.heading(banner)
            return
        paired = _paired_use_price(texts)
        if paired:
            self.table.note(paired)
            return
        for text in texts.values():
            self.table.note(text)

    def _option_amount_off_price_cols(
        self, texts: dict[int, str], amounts: dict[int, Decimal]
    ) -> bool:
        if any(_MARKUP_LINE_RE.search(text) for text in texts.values()):
            return False
        if not any(_OPTION_RE.search(text) for text in texts.values()):
            return False
        if _looks_like_code(texts.get(1, "")):
            return False
        show = set(self._price_cols(amounts))
        # Two or more finished prices is a catalog row. Acorn's $4 sits in
        # the unfinished column beside one finished price, so that still
        # comes through here.
        if sum(1 for col in amounts if col in show) >= 2:
            return False
        if any(col not in show for col in amounts):
            return True
        return any(
            _plain_amount(text) is not None and col not in show for col, text in texts.items()
        )

    def _emit_option(self, texts: dict[int, str], amounts: dict[int, Decimal]) -> bool:
        """Price an add/deduct line from the amount in the next source cell.

        The figure is often in the unfinished column beside the phrase, or it
        is a small integer the product path treats as a page number.
        """
        if any(_MARKUP_LINE_RE.search(text) for text in texts.values()):
            return False
        if not any(_OPTION_RE.search(text) for text in texts.values()):
            return False
        item = texts.get(1, "")
        if _looks_like_code(item) and sum(1 for col in amounts if col >= 3) >= 2:
            return False
        nums = dict(amounts)
        numeric_cols: set[int] = set()
        for col, text in texts.items():
            value = _plain_amount(text)
            if value is None or col in nums:
                continue
            nums[col] = value
            numeric_cols.add(col)
        option_cols = [
            col
            for col in sorted(texts)
            if col not in numeric_cols and _OPTION_RE.search(texts[col])
        ]
        if not option_cols:
            return False

        def _next_amount(start: int, stop: int) -> Decimal | None:
            for col in sorted(nums):
                if start < col < stop:
                    return nums[col]
            return None

        parts: list[str] = []
        consumed = set(numeric_cols)
        attached = False
        for index, col in enumerate(option_cols):
            stop = option_cols[index + 1] if index + 1 < len(option_cols) else 10**6
            phrase = texts[col].strip(" .:-")
            amount = _next_amount(col, stop)
            bare = bool(_BARE_OPTION_RE.match(phrase)) or _letters(phrase) in {
                "add",
                "deduct",
            }
            if bare:
                desc = ""
                desc_col = None
                for left in sorted(texts):
                    if left >= col or left in numeric_cols:
                        continue
                    left_text = texts[left]
                    if _OPTION_RE.search(left_text) or _plain_amount(left_text) is not None:
                        continue
                    desc = left_text
                    desc_col = left
                if desc:
                    phrase = f"{desc}, {phrase}"
                    if desc_col is not None:
                        consumed.add(desc_col)
            consumed.add(col)
            if amount is not None:
                attached = True
                if not re.search(r"\$\s*\d", phrase):
                    phrase = f"{phrase} ${_wholesale_token(amount)}"
            elif not re.search(r"\$\s*\d|\d+\s*%", phrase):
                continue
            parts.append(phrase)
        if not attached or not parts:
            return False
        self.table.note(", ".join(parts))
        for col in sorted(texts):
            if col in consumed:
                continue
            text = texts[col]
            if _plain_amount(text) is not None:
                continue
            if _letters(text) in {"add", "deduct", "na", "n"}:
                continue
            self.table.note(text)
        return True

    def _split_item(
        self, texts: dict[int, str], amounts: dict[int, Decimal]
    ) -> tuple[str, dict[int, Decimal]]:
        item = ""
        first = texts.get(1, "")
        if first and _looks_like_code(first):
            item = first
        elif 1 in amounts and (2 in texts or any(col > 2 for col in amounts)):
            item = _code_text(amounts[1])
            amounts = {col: amount for col, amount in amounts.items() if col != 1}
        return item, amounts

    def _price_cols(self, amounts: dict[int, Decimal]) -> list[int]:
        if self.roles:
            cols = [col for col, role in sorted(self.roles.items()) if role == "finished"]
            if self.woods:
                labeled = [col for col in cols if col in self.woods]
                if labeled:
                    cols = labeled
            return cols
        if self.woods:
            return sorted(self.woods)
        return sorted(col for col in amounts if col >= 3)

    def _is_product(self, item: str, texts: dict[int, str], amounts: dict[int, Decimal]) -> bool:
        if item:
            return True
        label = _product_label(texts)
        if not label:
            return False
        return any(col >= 2 for col in amounts)

    def _emit(self, item: str, texts: dict[int, str], amounts: dict[int, Decimal]) -> bool:
        if not amounts:
            return False
        product = self._is_product(item, texts, amounts)
        if not product:
            # Footer page numbers are stored integers with no product label.
            kept = {
                col: amount
                for col, amount in amounts.items()
                if not _is_page_index(amount)
            }
            if not kept:
                return False
            amounts = kept
            if not self._is_product(item, texts, amounts):
                return False
        cols = self._price_cols(amounts)
        if self.roles:
            cols = [col for col in cols if self.roles.get(col) == "finished"]
        usable = [col for col in cols if col in amounts]
        if not usable:
            # Option rows before a finished/unfinished flag.
            if not self.roles:
                usable = sorted(col for col in amounts if col >= 3)
                cols = usable
            else:
                return False
        if not usable:
            return False
        deduct = any(re.search(r"\bdeduct\b", text, re.I) for text in texts.values())
        labels = [self.woods.get(col) or self.pending.get(col) or "Price" for col in cols]
        # Keep the row aligned to the active columns, including a blank wood.
        show_cols = cols if any(col in self.woods for col in cols) else usable
        labels = [self.woods.get(col) or self.pending.get(col) or "Price" for col in show_cols]
        desc_parts: list[str] = []
        for col in sorted(texts):
            if col == 1 and item:
                continue
            if col in show_cols:
                continue
            text = texts[col]
            if _letters(text) in {"deduct", "add", "na", "n"}:
                continue
            if text not in desc_parts:
                desc_parts.append(text)
        desc = customer_text(", ".join(desc_parts), self.table.multiplier)
        if item and not desc:
            desc = customer_text(item, 1.0)
        prices: list[str] = []
        any_price = False
        for col in show_cols:
            amount = amounts.get(col)
            if amount is not None and deduct:
                amount = -abs(amount)
            shown = _price_text(amount, self.table.multiplier)
            prices.append(shown)
            any_price = any_price or bool(shown)
        if not any_price:
            return False
        self.table.set_header(["Item", "Description", *labels])
        self.table.add([item, desc, *prices])
        return True


def _parse_xlsx_catalog(
    path: Path,
    multiplier: float | Decimal,
    *,
    formula_only: bool,
    honor_flags: bool,
    keep_plain_options: bool = True,
) -> list[ProcessedRow]:
    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    skip = {"markup", "master", "cover", "coversheet", "index", "notes"}
    try:
        for name in formulas.sheetnames:
            ws_f = formulas[name]
            if ws_f.sheet_state != "visible":
                continue
            if _letters(name) in skip:
                continue
            _Grid(
                table,
                formula_only=formula_only,
                honor_flags=honor_flags,
                keep_plain_options=keep_plain_options,
            ).parse(ws_f, values[name])
    finally:
        formulas.close()
        values.close()
    return table.out


def _parse_unique_rows(rows: list[list], multiplier: float | Decimal) -> list[ProcessedRow]:
    table = _Table(multiplier)
    if not rows:
        return []
    header = rows[0]
    price_at = None
    for index, cell in enumerate(header):
        token = _letters(cell)
        if token == "price":
            price_at = index
        if token == "markup":
            continue
    if price_at is None:
        return []
    name_at = 1 if len(header) > 1 else None
    dim_at = 2 if len(header) > 2 else None
    table.set_header(["Item", "Description", "Price"])
    for row in rows[1:]:
        item = _code_text(row[0]) if row else ""
        if _letters(item) in {"id", "sku", "item"}:
            continue
        name = _flat(row[name_at]) if name_at is not None and name_at < len(row) else ""
        dims = _flat(row[dim_at]) if dim_at is not None and dim_at < len(row) else ""
        raw = row[price_at] if price_at < len(row) else None
        desc = ", ".join(part for part in (name, dims) if part)
        if _positive(raw):
            # The welcome line has a price and a blank item code. A priced
            # row with an item (UC-1) stays in the table.
            if not str(item).strip():
                phrase = desc
                if not re.search(r"\$\s*\d", phrase):
                    phrase = f"{phrase} ${_wholesale_token(_decimal(raw))}"
                table.note(phrase)
                continue
            table.add([item, customer_text(desc, multiplier), _price_text(_decimal(raw), multiplier)])
            continue
        extra = _flat(raw)
        bits = [part for part in (item, desc, extra) if part and _letters(part) not in {"id", "price"}]
        if bits:
            table.note(" ".join(bits))
    return table.out


def _xls_visible_rows(path: Path) -> list[tuple[str, list[list]]]:
    if xlrd is None:
        return []
    book = xlrd.open_workbook(str(path), formatting_info=True)
    found: list[tuple[str, list[list]]] = []
    for index in range(book.nsheets):
        if book._sheet_visibility[index] != 0:
            continue
        sheet = book.sheet_by_index(index)
        if _letters(sheet.name) in {"cover", "master"}:
            continue
        rows: list[list] = []
        for r in range(sheet.nrows):
            row: list = []
            for c in range(sheet.ncols):
                kind = sheet.cell_type(r, c)
                if kind == xlrd.XL_CELL_NUMBER:
                    row.append(sheet.cell_value(r, c))
                elif kind == xlrd.XL_CELL_TEXT:
                    row.append(sheet.cell_value(r, c))
                else:
                    row.append(None)
            rows.append(row)
        found.append((sheet.name, rows))
    return found


def _parse_unique(path: Path, multiplier: float | Decimal) -> list[ProcessedRow]:
    if path.suffix.lower() == ".xls":
        out: list[ProcessedRow] = []
        for _name, rows in _xls_visible_rows(path):
            out.extend(_parse_unique_rows(rows, multiplier))
        return out
    book = openpyxl.load_workbook(path, data_only=False)
    try:
        rows: list[list] = []
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible" or _letters(name) in {"cover", "master"}:
                continue
            rows = [list(row) for row in ws.iter_rows(values_only=True)]
            break
    finally:
        book.close()
    return _parse_unique_rows(rows, multiplier)


def _parse_file(path: Path, builder_name: str, multiplier: float | Decimal) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "unique creations":
        return _parse_unique(path, multiplier)
    if key == "veraluxe":
        return _parse_xlsx_catalog(path, multiplier, formula_only=False, honor_flags=False)
    if key == "walnut lane poly":
        # Base columns stay hidden. The finished formula cache is the wholesale.
        return _parse_xlsx_catalog(
            path,
            multiplier,
            formula_only=True,
            honor_flags=False,
            keep_plain_options=False,
        )
    if key == "wengerd wood products":
        return _parse_xlsx_catalog(path, multiplier, formula_only=True, honor_flags=True)
    return []


def _file_section(path: Path) -> str:
    if re.search(r"quick\s*ship", path.name, re.I):
        return "Quick Ship"
    return section_title_from_path(path)


def _applied_multiplier(builder_name: str, multiplier: float, basis: str) -> float | Decimal:
    """Wholesale factor, once. Walnut Lane Poly is always ``Decimal('3.0')``."""
    if basis != "wholesale":
        return 1.0
    if normalize_builder_name(builder_name).casefold() == "walnut lane poly":
        return WALNUT_LANE_POLY_MULTIPLIER
    return multiplier


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261212_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261212 handler for {builder_name}"])
    title = f"{normalize_builder_name(builder_name)} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda item: item.name):
        basis = detect_basis(path, builder_name)
        applied = _applied_multiplier(builder_name, multiplier, basis)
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
