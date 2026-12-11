"""Day-pack (2026-12-11) Viztech parse rules.

Troyer Design Company, Troyer Ridge Furniture, True Wood Furniture,
TrueHaven Outdoors LLC, and Trusty Wood. Day-specific parsing lives here
so the shared engine stays a dispatch hook.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another column. A formula is not evaluated:
the stored amount is the price, and a missing cache is left blank. A vendor
cache on a cross-wood formula is that cell's price.

Basis for this pack:
- Troyer Design Company: the finished workbook has a wholesale sheet and a
  retail-markup sheet. Only the wholesale sheets are the list. Stored wood
  amounts are the price. The retail-markup sheets are not a second price.
  Unfinished was a separate workbook and is not in this file.
- Troyer Ridge Furniture: the price-multiplier cell is 1. A visible finished
  column that rounds a stored cell uses that stored amount. Unfinished
  columns are dropped. A finished column with no species label is the
  backing store for a labeled column and is not a second price. Hidden
  sheets are not a second list. A cross-wood formula uses its cache or
  stays blank.
- True Wood Furniture: each ceiling price uses the vendor's visible amount.
  That amount is the constant rounded up to the round-to step (the markup
  cell is 1). A per-inch rate keeps cents. Worked examples are omitted.
  The markup sheet is not a price list.
- TrueHaven Outdoors LLC: visible columns look up the hidden master and
  multiply by the markup cell. The markup cell is 1. The master amount is
  the price. This workbook does not mention a surcharge, so none is added.
- Trusty Wood: the front-cover factor cell is 1. A visible column that
  rounds a hidden stored cell uses that stored amount. A column that rounds
  another wood uses the vendor cache or stays blank. The unfinished
  discount line is omitted. Hidden sheets are not a second list.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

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

DAY20261211_PROFILE_BUILDERS = frozenset(
    {
        "Troyer Design Company",
        "Troyer Ridge Furniture",
        "True Wood Furniture",
        "TrueHaven Outdoors LLC",
        "Trusty Wood",
    }
)

BASIS_NOTES = {
    "Troyer Design Company": (
        "Wholesale. The finished workbook stores the price on the wholesale "
        "sheets. Retail-markup sheets are not published. Unfinished is not "
        "in this file."
    ),
    "Troyer Ridge Furniture": (
        "Wholesale. The price-multiplier cell is 1, so a finished column "
        "uses the stored amount it rounds. Unfinished columns are dropped. "
        "A cross-wood formula uses its cache or stays blank."
    ),
    "True Wood Furniture": (
        "Wholesale. The markup cell is 1. Each ceiling price uses the "
        "visible amount, already rounded up to the round-to step. A "
        "per-inch rate keeps cents."
    ),
    "TrueHaven Outdoors LLC": (
        "Wholesale. The markup cell is 1. Master amounts are the price. "
        "The workbook does not mention a surcharge, so none is added."
    ),
    "Trusty Wood": (
        "Wholesale. The front-cover factor is 1. A column that rounds a "
        "stored cell uses that amount. A cross-wood column uses its cache "
        "or stays blank. The unfinished discount is omitted."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_DISCLAIMER_RE = re.compile(r"subject\s+to\s+change|without\s+notice", re.I)
_MEASURE_BEFORE_RE = re.compile(r"[xX×]\s*$")
_MEASURE_AFTER_RE = re.compile(
    r"""^\s*(?:["″”']|[WDHLTwdhlt]\b|in(?:ch(?:es)?)?\b|ft\b|mm\b|cm\b)"""
)
_DISCONTINUED_RE = re.compile(r"\bdiscontinued\b|\bdisc\.", re.I)
_PROCESS_RE = re.compile(
    r"\b(?:cancellations?|lead\s+times?|rush\s+orders?)\b|"
    r"cannot\s+be\s+cancelled",
    re.I,
)
_SPECIES_RE = re.compile(
    r"\b(?:oak|maple|cherry|hickory|walnut|qswo|pswo|"
    r"q\.?\s*s\.?\s*w\.?\s*o|wormy|rustic|rough|sawn)\b",
    re.I,
)
_SIZE_RE = re.compile(r"\d")
_DIM_RE = re.compile(
    r"""(?:\d+\s*(?:["″]|''|in\b)|\d+\s*[xX×]\s*\d+|\d+\s*[WHDLwhdl]\b)"""
)
_CODE_RE = re.compile(r"^[A-Z]{0,6}-?\d[\w./-]*$", re.I)
_ITEM_CODE_RE = re.compile(r"^(#?\s*[A-Z]{0,4}\d[\w-]*)\s+(.*)$", re.I)
_SIZE_WORD_RE = re.compile(
    r"^(?:king|queen|full|twin|cal(?:ifornia)?\s+king|c\.?\s*king)$",
    re.I,
)
_GENERIC_HEAD_RE = re.compile(
    r"^(?:table|sizes?|bench|shelf|top|solid|specs?|self-store|storage|base specs)$",
    re.I,
)
_SUBTYPE_RE = re.compile(
    r"^(?:single pedestal|double pedestal|trestle|leg table|live edge.*|"
    r"bench|shelf|top)$",
    re.I,
)
_CEILING_RE = re.compile(
    r"^=(?:_xlfn\.)?CEILING(?:\.MATH)?\(\s*([0-9]+(?:\.[0-9]+)?)\s*\*\s*MarkupPercent\s*,\s*RoundTo\s*\)$",
    re.I,
)
_MARKUP_CONST_RE = re.compile(
    r"""^=\s*([0-9]+(?:\.[0-9]+)?)\s*\*\s*'Mark Up'!\$A\$2\s*$""",
    re.I,
)
_CELL_REF_RE = re.compile(r"^=\s*([A-Z]{1,3})(\d+)\s*$", re.I)
_RIDGE_ROUND_RE = re.compile(
    r"^=ROUNDUP\(\s*([A-Z]{1,3})(\d+)\s*\*\s*'Price Multiplier'!\$A\$1\s*,\s*0\s*\)$",
    re.I,
)
_TRUSTY_BASE_RE = re.compile(
    r"""^=ROUND\(\s*([A-Z]{1,3})(\d+)\s*\*\s*'(?:\[[^\]]+\])?Front Cover'!\$([A-Z]{1,3})\$(\d+)\s*,\s*0\s*\)$""",
    re.I,
)
_TRUSTY_X_RE = re.compile(
    r"""^=ROUND\(\s*([A-Z]{1,3})(\d+)\s*\*\s*(\d+(?:\.\d+)?)\s*,\s*0\s*\)$""",
    re.I,
)
_ONE = Decimal("1")


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261211_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """Empty price cells stay blank. The shared table would paint an em dash.

    Cent prices and grouped stone headings stay off unless this builder's
    sheet needs them. Every other builder keeps the shared layout.
    """
    if not is_day_pack_builder(builder_name):
        return {}
    options: dict = {"empty_table_cells_as_dash": False}
    key = normalize_builder_name(builder_name).casefold()
    if key == "true wood furniture":
        # Per-inch rates are cents. Without this they read as a new header.
        options["match_cent_prices"] = True
    elif key == "trusty wood":
        # "Caledonia (leathered and polished)" stays one heading, and a
        # stacked name such as "WHITE GALAXY POLISHED" is wide enough to draw.
        options["keep_grouped_headers"] = True
        options["fit_stacked_header_words"] = True
    return options


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars."""
    product = Decimal(str(amount)) * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def _money(amount: Decimal | int | float | str, multiplier: float) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _money_cents(amount: Decimal | int | float | str, multiplier: float) -> str:
    """ceil(amount x multiplier) to the next cent. Used for per-inch rates."""
    product = _decimal(amount) * Decimal(str(multiplier))
    cents = product.quantize(Decimal("0.01"), rounding=ROUND_UP)
    if cents <= 0:
        return ""
    return f"${cents:,.2f}"


def _ceiling_step(amount: Decimal, step: Decimal) -> Decimal:
    """Excel CEILING to a step. CEILING(13, 5) is 15."""
    if step <= 0:
        return amount
    units = (amount / step).to_integral_value(rounding=ROUND_UP)
    return units * step


def _spec_text(value: object) -> str:
    """A fractional inch stays an inch. It is not a dollar amount."""
    if _is_number(value):
        number = _decimal(value)
        if number != number.to_integral_value():
            shown = format(number.normalize(), "f")
            return f'{shown}"'
    return _as_text(value)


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
    text = text.replace("\u201c", '"').replace("\u201d", '"').replace("\u2033", '"')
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
        "markup",
        "specs",
    }:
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


_HEIGHT_ADD_RE = re.compile(
    r'^(?:for\s+)?(\d+)"\s+height\s+add\s+(\$[\d,]+)$',
    re.I,
)


def _canonical_height_add(text: str) -> str:
    """Match the Farmhouse line to the other ``For 36" Height Add`` notes."""
    match = _HEIGHT_ADD_RE.match((text or "").strip())
    if not match:
        return text
    return f'For {match.group(1)}" Height Add {match.group(2)}'


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    raw = raw.replace("\u201c", '"').replace("\u201d", '"').replace("\u2033", '"')
    raw = raw.replace("~", "/")
    raw = raw.replace("Cslifornia", "California")
    if raw.startswith("=") or re.search(r"\b(?:MarkupPercent|RoundTo)\b", raw):
        return ""
    raw = re.sub(r"(?<=[A-Za-z0-9])\s*[\u2013\u2014]\s*(?=[A-Za-z0-9])", ", ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = raw.replace("**", "")
    if re.fullmatch(r"#(?:VALUE|REF|N/A|NAME|DIV/0|NULL|GETTING_DATA)!?", raw, re.I):
        return ""
    if not raw or _banner(raw) or _DISCLAIMER_RE.search(raw) or _DISCONTINUED_RE.search(raw):
        return ""
    if _PROCESS_RE.search(raw):
        return ""
    if re.search(r"\bprice list\b", raw, re.I) and "$" not in raw and not re.search(r"\d", raw):
        return ""
    if re.search(r"\b(?:prices?\s+)?effective\b", raw, re.I) and re.search(r"20\d{2}", raw):
        return ""
    if re.fullmatch(r"(?:effective\s+)?[A-Za-z]+\s+\d{1,2},?\s+20\d{2}", raw.strip()):
        return ""
    leading_less = bool(re.match(r"\s*-\s*\$", raw))
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/")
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
        or re.search(r"\b(?:e-?mails?|emailed|fax(?:ed|es)?|phones?)\b", cleaned, re.I)
        or re.search(
            r"\b(?:front cover|back cover|see catalog|see inside|priced as shown in catalog)\b",
            cleaned,
            re.I,
        )
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    if re.search(r"call\s+for|wholesale|dealer|invoice|\bfax\b|\bcontact\b", cleaned, re.I):
        return ""
    if re.search(r"\b(?:net\s+\d+\b|terms\s+of\s+payment|payment\s+terms)\b", cleaned, re.I):
        return ""
    cleaned = re.sub(r"\bwholesale\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bdealers?\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bunfinished\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    cleaned = re.sub(r"(?<=net)\s+(?=\d)", ", ", cleaned, flags=re.I)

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
    # A trailing period after a whole-dollar amount is sentence punctuation
    # added because the note says "only". The amount itself has no cents.
    cleaned = re.sub(r"(\$\d[\d,]*)\.(?!\d)", r"\1", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/")
    cleaned = _canonical_height_add(cleaned)
    if leading_less and cleaned.startswith("$"):
        cleaned = f"-{cleaned}"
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
        if not title or _banner(title):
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
        if _DISCONTINUED_RE.search(" ".join(cells)):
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
        # A priced note belongs to the section it sits in. The same add-on
        # line is repeated once per collection and each copy stays.
        if "$" in cleaned and self.section:
            key = f"{self.section.casefold()}|{key}"
        if key in self.seen:
            return
        if normalize_builder_name(cleaned).casefold() in {
            name.casefold() for name in DAY20261211_PROFILE_BUILDERS
        }:
            return
        self.seen.add(key)
        self.open = False
        if len(cleaned) <= 80 and "$" not in cleaned:
            self.out.append(ProcessedRow(RowKind.SUBHEAD, [cleaned]))
        else:
            self.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))

    def append_desc(self, extra: str) -> None:
        extra = customer_text(extra, self.multiplier)
        if not extra or not self.out:
            return
        row = self.out[-1]
        if row.kind != RowKind.WIDE or not row.cells or row.cells[0] in {"Item", "Length"}:
            return
        current = row.cells[1]
        if extra.casefold() in current.casefold():
            return
        row.cells[1] = f"{current}, {extra}".strip(", ")


def _clean_heading(text: str) -> str:
    raw = _flat(text)
    raw = re.sub(r"\b(?:wholesale|unfinished|retail|markup)\b", "", raw, flags=re.I)
    raw = re.sub(r"\s+", " ", raw).strip(" ,.-")
    return raw


def _anchor_notes(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    index = 0
    while index < len(rows):
        row = rows[index]
        if row.kind in (RowKind.SUBHEAD, RowKind.PROSE):
            end = index
            while end < len(rows) and rows[end].kind in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK):
                end += 1
            if end < len(rows) and rows[end].kind == RowKind.WIDE and rows[end].cells[:1] == ["Item"]:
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
    """A printed effective date. A holiday, a formula, or a bare year is not one."""
    found: list[date] = []
    if not text or str(text).lstrip().startswith("="):
        return found
    if not re.search(r"\b(?:effective|revised)\b", text, re.I):
        return found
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
    A printed ``January 1, 2027`` is that day when it is newer than the stamp.
    A bare ``2026`` is not a day.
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


def _sheet_names(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, read_only=True, data_only=False)
        try:
            return list(book.sheetnames)
        finally:
            book.close()
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        return list(book.sheet_names())
    return []


def _markup_value(path: Path) -> Decimal | None:
    """Small control number on a markup or price-multiplier sheet. Not a price."""
    suffix = path.suffix.lower()
    names = {"markup", "pricemultiplier", "mark-up"}
    if suffix in {".xlsx", ".xlsm"}:
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                if _letters(name) not in names:
                    continue
                for row in book[name].iter_rows(values_only=True):
                    for cell in row:
                        if _is_number(cell) and Decimal("0") <= _decimal(cell) <= Decimal("10"):
                            return _decimal(cell)
        finally:
            book.close()
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        for index in range(book.nsheets):
            sheet = book.sheet_by_index(index)
            if _letters(sheet.name) not in names:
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
    if key not in {name.casefold() for name in DAY20261211_PROFILE_BUILDERS}:
        return "unknown"
    try:
        blob = "\n".join(_iter_book_text(path))
    except Exception:
        return "unknown"
    has_wholesale = bool(re.search(r"\bwholesale\b", blob, re.I))
    has_retail = bool(re.search(r"\bretail\b", blob, re.I))
    names = [name.casefold() for name in _sheet_names(path)]
    if any("wholesale" in name for name in names):
        return "wholesale"
    if has_retail and not has_wholesale and not any("wholesale" in name for name in names):
        factor = _markup_value(path)
        if factor is None or factor not in {Decimal("0"), _ONE}:
            return "retail"
    if has_wholesale:
        return "wholesale"
    factor = _markup_value(path)
    if factor is not None and factor in {Decimal("0"), _ONE}:
        return "wholesale"
    if key == "trusty wood" and re.search(r"finished prices", blob, re.I):
        return "wholesale"
    return "unknown"


def _join_woods(parts: list[str]) -> str:
    found: list[str] = []
    for part in parts:
        text = _flat(part).strip(" ,/")
        if not text or text.startswith("=") or _banner(text):
            continue
        if found and found[-1].casefold() == "rough" and text.casefold() == "sawn":
            found[-1] = f"{found[-1]} {text}"
            continue
        if found and found[-1].casefold() == text.casefold():
            continue
        found.append(text)
    return " / ".join(found)


def _split_code(text: str) -> tuple[str, str]:
    raw = _flat(text).lstrip("* ").strip()
    match = _ITEM_CODE_RE.match(raw)
    if not match:
        return "", raw
    return re.sub(r"\s+", "", match.group(1)), match.group(2).strip()


def _hidden_indexes(ws) -> set[int]:
    """0-based indexes. A hidden dimension can span several columns."""
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        start = getattr(dim, "min", None)
        end = getattr(dim, "max", None)
        if isinstance(start, int) and isinstance(end, int) and 1 <= start <= end:
            for index in range(start - 1, end):
                hidden.add(index)
            continue
        token = str(letter)
        if ":" in token:
            start, end = token.split(":", 1)
            if re.fullmatch(r"[A-Z]+", start) and re.fullmatch(r"[A-Z]+", end):
                for index in range(_col_index(start), _col_index(end) + 1):
                    hidden.add(index)
            continue
        if re.fullmatch(r"[A-Z]+", token):
            hidden.add(_col_index(token))
    return hidden


def _file_section(path: Path) -> str:
    title = section_title_from_path(path)
    if title.casefold() == "finished":
        return "Price list"
    return title


# --- Troyer Design Company -------------------------------------------------


def _grid_rows(path: Path, sheet_name: str) -> list[list]:
    suffix = path.suffix.lower()
    if suffix == ".xls" and xlrd is not None:
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_name(sheet_name)
        rows: list[list] = []
        for r in range(sheet.nrows):
            row: list = []
            for c in range(sheet.ncols):
                kind = sheet.cell_type(r, c)
                if kind in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    row.append(None)
                elif kind == xlrd.XL_CELL_TEXT:
                    row.append(sheet.cell_value(r, c))
                elif kind == xlrd.XL_CELL_NUMBER:
                    row.append(sheet.cell_value(r, c))
                else:
                    row.append(None)
            rows.append(row)
        return rows
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        return [list(row) for row in book[sheet_name].iter_rows(values_only=True)]
    finally:
        book.close()


def _at(row: list, index: int):
    if row is None or index < 0 or index >= len(row):
        return None
    return row[index]


def _is_species(value: object) -> bool:
    text = _as_text(value)
    return bool(text) and not text.startswith("=") and bool(_SPECIES_RE.search(text))


def _looks_like_size(value: object) -> bool:
    text = _as_text(value)
    return bool(text) and bool(_SIZE_RE.search(text)) and bool(
        re.search(r'["″]|[xX×]|round|leaf|thick', text, re.I)
    )


def _header_labels(block: list[list]) -> list[str]:
    labels: list[str] = []
    for col in range(2, 8):
        parts: list[str] = []
        for row in block:
            text = _as_text(_at(row, col))
            if _is_species(text):
                parts.append(text)
        labels.append(_join_woods(parts))
    return labels


def _style_from_header(block: list[list], style: str, kind: str) -> tuple[str, str]:
    for row in block:
        name = _flat(_at(row, 1))
        if not name or _looks_like_size(name) or _is_species(name):
            continue
        if _GENERIC_HEAD_RE.match(name):
            if name.casefold() in {"bench", "shelf"}:
                kind = name
            continue
        if _SUBTYPE_RE.match(name):
            kind = name
            continue
        style = name.strip()
        kind = ""
    for row in block:
        side = _flat(_at(row, 0))
        if side.casefold() in {"bench", "table"} and not kind:
            kind = side
    return style, kind


def _grid_note(text: str) -> bool:
    """A spec note that carries a price. A height add may omit the dollar sign."""
    raw = _as_text(text)
    if not raw:
        return False
    if raw.startswith("*") or "%" in raw or "$" in raw:
        return True
    return bool(
        re.search(r"\bheight\b", raw, re.I)
        and re.search(r"\badd\b", raw, re.I)
        and re.search(r"\d+\.\d{2}\b", raw)
    )


def _continues_header(row: list) -> bool:
    """A species or subtype row still belongs to the header above it."""
    if any(_positive(_at(row, col)) for col in range(2, 8)):
        return False
    if sum(1 for col in range(2, 8) if _is_species(_at(row, col))) >= 1:
        return True
    name = _flat(_at(row, 1))
    if _GENERIC_HEAD_RE.match(name) or _SUBTYPE_RE.match(name):
        return True
    side = _flat(_at(row, 0))
    return side.casefold() in {"table", "sizes", "size", "bench"}


def _parse_troyer_design_grid(rows: list[list], table: _Table) -> None:
    labels = ["", "", "", "", "", ""]
    style = ""
    kind = ""
    group = ""
    header_block: list[list] = []
    section = ""

    def _flush_header() -> None:
        nonlocal labels, style, kind, section, header_block
        if not header_block:
            return
        built = _header_labels(header_block)
        if any(built):
            labels = built
        style, kind = _style_from_header(header_block, style, kind)
        title = style
        if kind and kind.casefold() not in {"table", "sizes", "size"}:
            title = f"{style} · {kind}" if style else kind
        if title and title != section:
            section = title
            table.set_section(title)
            shown = [label for label in labels if label]
            if shown:
                table.set_header(["Item", "Description", *shown])
        header_block = []

    for row in rows:
        species = sum(1 for col in range(2, 8) if _is_species(_at(row, col)))
        numbers = [_at(row, col) for col in range(2, 8)]
        priced = any(_positive(value) for value in numbers)
        # A one-species row between the style line and the prices is still
        # the same header. Flushing there dropped Brown Maple and Cherry.
        if header_block and (priced or not _continues_header(row)):
            _flush_header()
        if not priced and (species >= 2 or (header_block and _continues_header(row))):
            header_block.append(row)
            continue
        size = _as_text(_at(row, 1))
        if not priced:
            if size and not _looks_like_size(size) and not _is_species(size):
                if _SUBTYPE_RE.match(size) or (
                    len(size) <= 28 and not _GENERIC_HEAD_RE.match(size) and style
                ):
                    if not _GENERIC_HEAD_RE.match(size):
                        kind = size
                        title = f"{style} · {kind}" if style else kind
                        if title != section:
                            section = title
                            table.set_section(title)
            note = _as_text(_at(row, 11))
            if _grid_note(note):
                table.note(note)
            continue
        side = _flat(_at(row, 0))
        if side:
            if group.casefold() == "solid" and side.casefold() == "top":
                group = "Solid Top"
            else:
                group = side
        bits = [kind, group, size]
        for col in (8, 9, 10):
            extra = _spec_text(_at(row, col))
            if not extra or extra.casefold() in {"n/a", "na"}:
                continue
            if extra.startswith("*") or len(extra) > 42:
                table.note(extra)
                continue
            if _GENERIC_HEAD_RE.match(extra):
                continue
            bits.append(extra)
        spec = _as_text(_at(row, 11))
        if _grid_note(spec):
            table.note(spec)
        desc = customer_text(", ".join(bit for bit in bits if bit), 1.0)
        shown = [label for label in labels if label]
        if not shown:
            continue
        table.set_header(["Item", "Description", *shown])
        cells = [size, desc]
        label_index = 0
        for col in range(2, 8):
            if not labels[col - 2]:
                continue
            amount = numbers[col - 2]
            cells.append(_price_text(_decimal(amount), table.multiplier) if _positive(amount) else "")
            label_index += 1
        table.add(cells)


def _parse_troyer_design_steel(rows: list[list], table: _Table) -> None:
    table.set_section("Steel Bases")
    table.set_header(["Item", "Description", "Price"])
    price_col = 6
    series = ""
    for row in rows:
        texts = [(index, _flat(_at(row, index))) for index in range(len(row))]
        texts = [(index, text) for index, text in texts if text]
        blob = " ".join(text for _index, text in texts)
        if re.search(r"\bprice\b", blob, re.I):
            for index, text in texts:
                if re.search(r"\bprice\b", text, re.I):
                    price_col = index
            for _index, text in texts:
                if text.casefold().endswith("series"):
                    series = text
                    table.set_section(f"Steel Bases · {series}")
            continue
        code = ""
        code_at = -1
        for index, text in texts:
            if _CODE_RE.match(text) and _SIZE_RE.search(text):
                code = text
                code_at = index
                break
        amount = _at(row, price_col)
        if not code or not _positive(amount):
            for _index, text in texts:
                if text.casefold().endswith("series"):
                    series = text
                    table.set_section(f"Steel Bases · {series}")
                elif re.search(r"powdercoat|flat black|black wrinkle", text, re.I):
                    table.note(text)
            continue
        desc_bits = []
        for index, text in texts:
            if index in {code_at, price_col}:
                continue
            if text.casefold().endswith("series"):
                series = text
                continue
            if text.casefold() in {"quick ship", "color:", "specs"}:
                if text.casefold() == "quick ship":
                    desc_bits.append(text)
                continue
            raw = _at(row, index)
            desc_bits.append(_spec_text(raw) if _is_number(raw) else text)
        if series and series.casefold() not in table.section.casefold():
            table.set_section(f"Steel Bases · {series}")
        table.add([code, customer_text(", ".join(desc_bits), 1.0), _price_text(_decimal(amount), table.multiplier)])


def _parse_troyer_design(path: Path, multiplier: float) -> list[ProcessedRow]:
    table = _Table(multiplier)
    names = _sheet_names(path)
    for name in names:
        folded = name.casefold()
        if "wholesale" not in folded:
            continue
        rows = _grid_rows(path, name)
        if "steel" in folded:
            _parse_troyer_design_steel(rows, table)
        else:
            _parse_troyer_design_grid(rows, table)
    return table.out


# --- Troyer Ridge ----------------------------------------------------------


def _ridge_amount(ws_f, ws_v, row: int, col: int) -> Decimal | None:
    raw = ws_f.cell(row, col).value
    if _positive(raw) and not isinstance(raw, str):
        return _decimal(raw)
    if not isinstance(raw, str) or not raw.startswith("="):
        return None
    match = _RIDGE_ROUND_RE.match(raw.strip())
    if match:
        source = ws_f.cell(int(match.group(2)), _col_index(match.group(1)) + 1).value
        if _positive(source) and not isinstance(source, str):
            return _decimal(source)
        cached = ws_v.cell(int(match.group(2)), _col_index(match.group(1)) + 1).value
        if _positive(cached):
            return _decimal(cached)
        return None
    cached = ws_v.cell(row, col).value
    if _positive(cached):
        return _decimal(cached)
    return None


def _wood_label(text: str) -> bool:
    """A species heading. A zero, a size, or a formula is not one."""
    if not text or text.startswith("="):
        return False
    if _letters(text) in {"finished", "unfinished"}:
        return False
    if re.fullmatch(r"[\d.\s]+", text):
        return False
    if _DIM_RE.search(text) and not _SPECIES_RE.search(text):
        return False
    return bool(_SPECIES_RE.search(text))


def _ridge_publish(ws, flag_row: int, hidden: set[int]) -> list[tuple[int, str]]:
    found: list[tuple[int, str]] = []
    max_c = min(ws.max_column or 1, 30)
    for col in range(1, max_c + 1):
        if (col - 1) in hidden:
            continue
        if _letters(ws.cell(flag_row, col).value) != "finished":
            continue
        parts: list[str] = []
        for look in range(max(1, flag_row - 6), flag_row):
            text = _as_text(ws.cell(look, col).value)
            if _wood_label(text):
                parts.append(text)
        label = _join_woods(parts)
        if label:
            found.append((col, label))
    return found


def _carry_publish(
    ws, flag_row: int, hidden: set[int], previous: list[tuple[int, str]]
) -> list[tuple[int, str]]:
    """Reuse the last species labels when this Finished row has none.

    A later block sometimes shifts the price columns by one. The labels
    stay in the same left-to-right order.
    """
    max_c = min(ws.max_column or 1, 30)
    finished_cols = [
        col
        for col in range(1, max_c + 1)
        if (col - 1) not in hidden and _letters(ws.cell(flag_row, col).value) == "finished"
    ]
    by_col = dict(previous)
    if finished_cols and all(col in by_col for col in finished_cols):
        return [(col, by_col[col]) for col in finished_cols]
    if finished_cols and len(finished_cols) == len(previous):
        return list(zip(finished_cols, [label for _col, label in previous]))
    kept = [(col, by_col[col]) for col in finished_cols if col in by_col]
    used = {col for col, _label in kept}
    leftover = [label for col, label in previous if col not in used]
    unlabeled = [col for col in finished_cols if col not in used]
    kept.extend(zip(unlabeled, leftover))
    kept.sort()
    return kept


def _parse_ridge_sheet(ws_f, ws_v, table: _Table) -> None:
    title = re.sub(r"\s+", " ", ws_f.title).strip()
    title = re.sub(r"CollectionS\s*-?\s*", "Collections ", title)
    table.set_section(title)
    hidden = _hidden_indexes(ws_f)
    publish: list[tuple[int, str]] = []
    carry_code = ""
    carry_name = ""
    max_r = ws_f.max_row or 1
    for row in range(1, max_r + 1):
        flags = False
        max_c = min(ws_f.max_column or 1, 24)
        for col in range(1, max_c + 1):
            if _letters(ws_f.cell(row, col).value) in {"finished", "unfinished"}:
                flags = True
                break
        if flags:
            found = _ridge_publish(ws_f, row, hidden)
            if found:
                publish = found
            elif publish:
                # A later bed block repeats Finished with no species labels
                # above it. Keep the labels from the block that had them.
                # A flag row that only marks hidden columns leaves the
                # visible labels in place.
                carried = _carry_publish(ws_f, row, hidden, publish)
                if carried:
                    publish = carried
            if publish:
                table.set_header(["Item", "Description", *[label for _col, label in publish]])
            continue
        amounts = [_ridge_amount(ws_f, ws_v, row, col) for col, _label in publish]
        priced = any(amount is not None for amount in amounts)
        left = _as_text(ws_f.cell(row, 1).value).replace("Cslifornia", "California")
        side = _as_text(ws_f.cell(row, 2).value)
        if priced and publish:
            code, name = _split_code(left)
            if _SIZE_WORD_RE.match(left.strip()) and carry_code:
                code = carry_code
                name = ", ".join(bit for bit in (carry_name, left.strip(), side) if bit)
            else:
                name = ", ".join(bit for bit in (name, side) if bit)
                if code:
                    carry_code, carry_name = code, name
            cells = [code or left, customer_text(name, table.multiplier)]
            cells.extend(_price_text(amount, table.multiplier) if amount is not None else "" for amount in amounts)
            table.add(cells)
            continue
        # An option price can sit beside the size, including a hidden backing column.
        for col in range(1, max_c + 1):
            extra = _as_text(ws_f.cell(row, col).value)
            if not extra or extra.startswith("=") or "$" not in extra:
                continue
            if re.search(r"\bunfinished\b|\bdeduct\b", extra, re.I):
                continue
            table.note(extra)
        if left and _DIM_RE.search(left) and not side:
            table.append_desc(left)
            continue
        if side and _DIM_RE.search(side) and not left:
            table.append_desc(side)
            continue
        if left and not priced:
            code, name = _split_code(left)
            if code:
                carry_code, carry_name = code, name
                continue
            if len(left) > 24 or "$" in left or "%" in left:
                table.note(left)
            elif not _banner(left) and _letters(left) not in {"finished", "unfinished", "item"}:
                table.note(left)


def _parse_ridge_custom(ws, table: _Table) -> None:
    table.set_section("Furniture Customization")
    table.set_header(["Item", "Description", "Price"])
    unfinished_cols: set[int] = set()
    for row in range(1, (ws.max_row or 1) + 1):
        for col in range(1, (ws.max_column or 1) + 1):
            raw = _as_text(ws.cell(row, col).value)
            if raw and re.search(r"\bunfinished\b", raw, re.I):
                unfinished_cols.add(col)
        label = _as_text(ws.cell(row, 2).value)
        amount = ws.cell(row, 3).value
        if label and _positive(amount) and not isinstance(amount, str):
            table.add(["", customer_text(label, table.multiplier), _price_text(_decimal(amount), table.multiplier)])
        elif label and _letters(label) not in {"furniturecustomization"}:
            table.note(label)
        for col in range(4, (ws.max_column or 1) + 1):
            raw = _as_text(ws.cell(row, col).value)
            if not raw:
                continue
            if col in unfinished_cols:
                if re.search(r"\bunfinished\b|\bdeduct\b", raw, re.I):
                    continue
                unfinished_cols.discard(col)
            table.note(raw)


def _parse_ridge(path: Path, multiplier: float) -> list[ProcessedRow]:
    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        for name in formulas.sheetnames:
            ws = formulas[name]
            if ws.sheet_state != "visible":
                continue
            token = _letters(name)
            if token in {"pricemultiplier", "frontcover", "insidefrontcover", "insidebackcover", "backcover"}:
                if token == "frontcover":
                    for row in ws.iter_rows(values_only=True):
                        for cell in row:
                            if isinstance(cell, str):
                                table.note(cell)
                continue
            if token == "furniturecustomization":
                _parse_ridge_custom(ws, table)
                continue
            _parse_ridge_sheet(ws, values[name], table)
    finally:
        formulas.close()
        values.close()
    return table.out


# --- True Wood -------------------------------------------------------------


_UNIT_INCH_RE = re.compile(r"per\s+(?:square|linear)\s+inch", re.I)
_EXAMPLE_SPLIT_RE = re.compile(r"\bexample\s*:", re.I)
_EXAMPLE_HEAD_RE = re.compile(r"^(?:order\s+example|example\s+block)$", re.I)


def _truewood_controls(book) -> tuple[Decimal, Decimal]:
    """Markup factor and round-to step. This pack's file stores 1 and 5."""
    markup = _ONE
    step = Decimal("5")
    if "Mark Up" not in book.sheetnames:
        return markup, step
    sheet = book["Mark Up"]
    factor = sheet["A2"].value
    round_to = sheet["A3"].value
    if _is_number(factor) and _decimal(factor) > 0:
        markup = _decimal(factor)
    if _positive(round_to):
        step = _decimal(round_to)
    return markup, step


def _truewood_amount(
    ws_f,
    ws_v,
    row: int,
    col: int,
    markup: Decimal,
    step: Decimal,
    depth: int = 0,
) -> Decimal | None:
    """Visible wholesale. A ceiling price is already rounded up to the step."""
    raw = ws_f.cell(row, col).value
    if _positive(raw) and not isinstance(raw, str):
        return _decimal(raw)
    if not isinstance(raw, str) or not raw.startswith("=") or depth > 2:
        return None
    if ws_v is not None:
        cached = ws_v.cell(row, col).value
        if _positive(cached) and not isinstance(cached, str):
            return _decimal(cached)
    text = raw.strip()
    match = _CEILING_RE.match(text)
    if match:
        return _ceiling_step(Decimal(match.group(1)) * markup, step)
    match = _MARKUP_CONST_RE.match(text)
    if match:
        return Decimal(match.group(1)) * markup
    match = _CELL_REF_RE.match(text)
    if match:
        return _truewood_amount(
            ws_f,
            ws_v,
            int(match.group(2)),
            _col_index(match.group(1)) + 1,
            markup,
            step,
            depth + 1,
        )
    return None


def _without_worked_example(text: str) -> str:
    """Drop a worked example. Keep a real instruction that sits above it."""
    raw = text or ""
    if re.search(r"calculating\s+custom\s+sizes", raw, re.I):
        return ""
    if re.fullmatch(r"order\s+example", raw.strip(), re.I):
        return ""
    if _EXAMPLE_SPLIT_RE.search(raw):
        head = _EXAMPLE_SPLIT_RE.split(raw, maxsplit=1)[0].strip()
        if re.search(r"custom\s+size", head, re.I):
            return ""
        return head
    return raw


def _wood_header(value: object) -> str:
    if value is None:
        return ""
    parts = [_flat(part) for part in str(value).replace("\u201d", '"').splitlines()]
    return _join_woods([part for part in parts if part])


def _scrub_call_for(value: object) -> str:
    raw = _as_text(value)
    return re.sub(r"(?i)\s*=?\s*\bcall\s+for\b.*", "", raw).strip()


def _is_item_code(text: str) -> bool:
    raw = _flat(text)
    if not raw or len(raw) > 22 or raw.startswith("="):
        return False
    if len(raw.split()) > 3:
        return False
    if re.search(r"call\s+for", raw, re.I):
        return False
    return bool(re.search(r"\d", raw) or re.match(r"^[A-Za-z][A-Za-z0-9-]{1,16}$", raw))


def _truewood_woods(ws, header_row: int, max_c: int) -> list[tuple[int, str]]:
    """Species labels sit on the item row or on the row just above it."""
    found: list[tuple[int, str]] = []
    for col in range(3, max_c + 1):
        parts: list[str] = []
        for look in range(max(1, header_row - 2), header_row + 1):
            text = _wood_header(ws.cell(look, col).value)
            if not text or text.startswith("="):
                continue
            if not _SPECIES_RE.search(text):
                continue
            parts.append(text)
        label = _join_woods(parts)
        if label:
            found.append((col, label))
    return found


def _example_heading(text: str) -> bool:
    """A worked-example title. Real lists use the order form. Tests use the other."""
    return bool(_EXAMPLE_HEAD_RE.match(_flat(text)))


def _band_labels(ws, header_row: int, max_c: int) -> list[tuple[int, str]]:
    """Grade labels on one header row. Species headers are woods, not a grade band."""
    if header_row < 1:
        return []
    found: list[tuple[int, str]] = []
    for col in range(3, max_c + 1):
        raw = ws.cell(header_row, col).value
        if not isinstance(raw, str) or raw.startswith("="):
            continue
        text = _flat(raw)
        if not text or text.casefold() in {"n/a", "na"}:
            continue
        if _letters(text) in {"item", "description"}:
            continue
        if re.search(r"unfinished|\bdeduct\b|%", text, re.I):
            continue
        found.append((col, text))
    if len(found) < 2:
        return []
    if all(_SPECIES_RE.search(text) for _col, text in found):
        return []
    return found


def _upcharge_band(ws, row: int, max_c: int, lookback: int = 1) -> list[tuple[int, str]]:
    """Grade labels above a price-only upcharge. The usual label is the row above."""
    if row < 2:
        return []
    for look in range(1, max(1, lookback) + 1):
        found = _band_labels(ws, row - look, max_c)
        if found:
            return found
    return []


def _truewood_single_option(ws, row: int, price_col: int, max_c: int, label: str, multiplier: float) -> str:
    """Option name for a one-price row. An unfinished note on the same row is not the name."""

    def usable(raw: object) -> str:
        if not isinstance(raw, str) or raw.startswith("="):
            return ""
        if re.search(r"unfinished", raw, re.I):
            return ""
        if raw.strip().casefold() in {"n/a", "na"}:
            return ""
        text = customer_text(raw, multiplier)
        if not text or _letters(text) in {"add", "options", "na"}:
            return ""
        if re.match(r"^(?:per\b|/)", text, re.I):
            return ""
        return text

    for col in (3, 1):
        if col == price_col or col > max_c:
            continue
        text = usable(label if col == 1 else ws.cell(row, col).value)
        if text:
            return text
    # A wrapped option list parks the next name one column to the right.
    for col in (4, 5):
        if col == price_col or col > max_c:
            continue
        text = usable(ws.cell(row, col).value)
        if text:
            return text
    return ""


def _emit_truewood_band(ws, row: int, band, priced, table: _Table, show) -> bool:
    own = ws.cell(row, 3).value
    style = ""
    if isinstance(own, str) and not own.startswith("="):
        style = customer_text(own, table.multiplier)
    if not style:
        style = customer_text(
            ws.cell(row - 1, 2).value or ws.cell(row - 1, 1).value,
            table.multiplier,
        )
    if not style:
        return False
    headers = [customer_text(text, 1.0) or _flat(text) for _col, text in band]
    table.set_header(["Item", "Description", *headers])
    cells = ["", style]
    by_col = dict(priced)
    for col, _text in band:
        raw = ws.cell(row, col).value
        if isinstance(raw, str) and re.search(r"no\s+charge", raw, re.I):
            cells.append("No charge")
        else:
            cells.append(show(by_col.get(col)))
    table.add(cells)
    return True


def _parse_truewood_sheet(ws, ws_v, table: _Table, markup: Decimal, step: Decimal) -> None:
    base = re.sub(r"\s+", " ", ws.title).strip()
    table.set_section(base)
    max_c = min(ws.max_column or 1, 8)
    max_r = ws.max_row or 1
    header_rows = [
        row
        for row in range(1, max_r + 1)
        if _letters(ws.cell(row, 1).value) in {"item", "itemnumber"}
    ]
    header_woods = [(row, _truewood_woods(ws, row, max_c)) for row in header_rows]

    def woods_for(row: int) -> list[tuple[int, str]]:
        seen = False
        nearest: list[tuple[int, str]] = []
        for header_row, woods in header_woods:
            if header_row <= row:
                nearest = woods
                seen = True
            elif not seen:
                return woods
            else:
                break
        return nearest if seen else []

    skipping_example = False
    for row in range(1, max_r + 1):
        raw_label = _as_text(ws.cell(row, 1).value)
        if _example_heading(raw_label):
            skipping_example = True
            continue
        if skipping_example:
            # The worked total sits in column B on this list, not column A.
            if any(_letters(ws.cell(row, col).value) == "total" for col in range(1, 4)):
                skipping_example = False
            continue
        label = _without_worked_example(raw_label)
        if _letters(label) in {"item", "itemnumber"}:
            woods = _truewood_woods(ws, row, max_c)
            side = _as_text(ws.cell(row, 2).value)
            if side and not _SPECIES_RE.search(side) and _letters(side) not in {"description"}:
                table.set_section(side)
            if woods:
                table.set_header(["Item", "Description", *[name for _col, name in woods]])
            continue
        priced = []
        for col in range(3, max_c + 1):
            amount = _truewood_amount(ws, ws_v, row, col, markup, step)
            if amount is not None:
                priced.append((col, amount))
        cents = bool(_UNIT_INCH_RE.search(f"{label} { _as_text(ws.cell(row, 2).value)}"))

        def _show(amount: Decimal | None) -> str:
            if amount is None:
                return ""
            if cents:
                return _money_cents(amount, table.multiplier)
            return _price_text(amount, table.multiplier)
        if len(priced) >= 2 or (priced and _is_item_code(label)):
            band = _upcharge_band(ws, row, max_c)
            if band and not label and not _as_text(ws.cell(row, 2).value):
                _emit_truewood_band(ws, row, band, priced, table, _show)
                continue
            woods = woods_for(row)
            item = label if _is_item_code(label) else ""
            desc_raw = _without_worked_example(_scrub_call_for(ws.cell(row, 2).value))
            desc = customer_text(desc_raw, table.multiplier)
            if not item:
                desc = customer_text(_without_worked_example(_scrub_call_for(label)), table.multiplier) or desc
            if not item and not desc:
                # The grade header can sit above the previous option, not this row.
                wider = _upcharge_band(ws, row, max_c, lookback=3)
                if wider and any(col in dict(priced) for col, _name in wider):
                    _emit_truewood_band(ws, row, wider, priced, table, _show)
                continue
            if not woods:
                table.set_header(["Item", "Description", "Price"])
                table.add([item, desc, _show(priced[0][1])])
                continue
            by_col = dict(priced)
            cells = [item, desc]
            cells.extend(_show(by_col[col]) if col in by_col else "" for col, _name in woods)
            table.set_header(["Item", "Description", *[name for _col, name in woods]])
            table.add(cells)
            continue
        if len(priced) == 1:
            price_col = priced[0][0]
            option = _truewood_single_option(ws, row, price_col, max_c, label, table.multiplier)
            if not option:
                continue
            extra = _as_text(ws.cell(row, 7).value) if price_col != 7 else ""
            if extra and not extra.startswith("=") and "%" not in extra and extra.casefold() not in option.casefold():
                bit = customer_text(extra, 1.0)
                if bit:
                    option = f"{option}, {bit}"
            table.set_header(["Item", "Description", "Price"])
            table.add(["", option, _show(priced[0][1])])
            continue
        percent = ""
        option = ""
        row_text = " ".join(
            _as_text(ws.cell(row, col).value)
            for col in range(1, max_c + 1)
        )
        if re.search(r"unfinished", row_text, re.I):
            continue
        for col in range(1, max_c + 1):
            raw = ws.cell(row, col).value
            if not isinstance(raw, str) or raw.startswith("="):
                continue
            if re.search(r"unfinished", raw, re.I):
                option = ""
                percent = ""
                break
            if "%" in raw and not percent:
                percent = raw
            elif not option and _letters(raw) not in {"item", "description"}:
                option = raw
        if percent and option:
            table.note(f"{option} {percent}")
            continue
        if not label:
            for col in range(2, max_c + 1):
                raw = ws.cell(row, col).value
                if isinstance(raw, str) and not raw.startswith("=") and not _upcharge_band(ws, row + 1, max_c):
                    if re.search(r"unfinished", raw, re.I):
                        continue
                    kept = _without_worked_example(raw)
                    if kept:
                        table.note(kept)
            continue
        if label and not re.search(r"unfinished", label, re.I):
            if "%" in label or "$" in label or len(label) > 48 or "\n" in label:
                table.note(label)
            elif _letters(label) not in {"description", "item", "total"}:
                table.set_section(label)


def _parse_truewood(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    cached = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        markup, step = _truewood_controls(book)
        for name in book.sheetnames:
            if _letters(name) in {"markup", "dealerinfopages", "bestsellers"}:
                continue
            values = cached[name] if name in cached.sheetnames else None
            _parse_truewood_sheet(book[name], values, table, markup, step)
    finally:
        book.close()
        cached.close()
    return table.out


# --- TrueHaven -------------------------------------------------------------


def _item_key(value: object) -> str:
    if _is_number(value):
        number = _decimal(value)
        if number == number.to_integral_value():
            return str(int(number))
    text = _flat(value)
    return text


def _parse_truehaven(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    table = _Table(multiplier)
    try:
        master: dict[str, list[Decimal | None]] = {}
        if "Master" in book.sheetnames:
            sheet = book["Master"]
            for row in range(1, (sheet.max_row or 1) + 1):
                key = _item_key(sheet.cell(row, 1).value)
                if not key or _letters(key) in {"item", "item#"}:
                    continue
                prices: list[Decimal | None] = []
                for col in (3, 4, 5):
                    raw = sheet.cell(row, col).value
                    prices.append(_decimal(raw) if _positive(raw) and not isinstance(raw, str) else None)
                if any(price is not None for price in prices):
                    master[key] = prices
        woods = ["Standard", "Standard + Premium or Bright", "Premium or Bright"]
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible" or _letters(name) in {"markup", "master"}:
                continue
            table.set_section(re.sub(r"\s+", " ", name).strip())
            table.set_header(["Item", "Description", *woods])
            kind = ""
            for row in range(1, (ws.max_row or 1) + 1):
                item = _item_key(ws.cell(row, 1).value)
                desc = _as_text(ws.cell(row, 2).value)
                if not item and desc and not re.search(r"\$", desc):
                    if len(desc) <= 48:
                        kind = desc
                        table.set_section(f"{name} · {desc}" if name.casefold() not in desc.casefold() else desc)
                    continue
                if not item:
                    if desc:
                        table.note(desc)
                    continue
                if _letters(item) in {"item", "item#"}:
                    # Column B on the item row is the height label for this block.
                    if desc and "$" not in desc and len(desc) <= 48:
                        kind = desc
                        title = f"{name} · {desc}" if name.casefold() not in desc.casefold() else desc
                        table.set_section(title)
                    continue
                if "$" in item or re.search(r"border", item, re.I):
                    table.note(item)
                    continue
                stored = master.get(item)
                if not stored:
                    continue
                shown = customer_text(", ".join(bit for bit in (kind, desc) if bit), multiplier)
                # Kind is already the section. Keep the row description to the item line.
                shown = customer_text(desc, multiplier)
                cells = [item, shown]
                cells.extend(_price_text(amount, multiplier) if amount is not None else "" for amount in stored)
                table.add(cells)
    finally:
        book.close()
    return table.out


# --- Trusty Wood -----------------------------------------------------------


def _trusty_amount(ws_f, ws_v, row: int, col: int) -> Decimal | None:
    raw = ws_f.cell(row, col).value
    if _positive(raw) and not isinstance(raw, str):
        return _decimal(raw)
    if not isinstance(raw, str) or not raw.startswith("="):
        return None
    compact = raw.strip()
    match = _TRUSTY_BASE_RE.match(compact)
    if match:
        cover = ws_f.parent["Front Cover"] if "Front Cover" in ws_f.parent.sheetnames else None
        factor = cover.cell(int(match.group(4)), _col_index(match.group(3)) + 1).value if cover is not None else None
        src_row = int(match.group(2))
        src_col = _col_index(match.group(1)) + 1
        # The front-cover factor is 1, so the hidden stored amount is the price.
        if _positive(factor) and _decimal(factor) == _ONE:
            source = ws_f.cell(src_row, src_col).value
            if _positive(source) and not isinstance(source, str):
                return _decimal(source)
            cached = ws_v.cell(src_row, src_col).value
            if _positive(cached):
                return _decimal(cached)
            return None
        cached = ws_v.cell(row, col).value
        if _positive(cached):
            return _decimal(cached)
        return None
    if _TRUSTY_X_RE.match(compact):
        cached = ws_v.cell(row, col).value
        if _positive(cached):
            return _decimal(cached)
        return None
    return None


def _trusty_price_cols(ws, hidden: set[int]) -> list[int]:
    found: list[int] = []
    max_c = min(ws.max_column or 1, 16)
    for col in range(1, max_c + 1):
        if (col - 1) in hidden:
            continue
        formulas = 0
        for row in range(1, (ws.max_row or 1) + 1):
            value = ws.cell(row, col).value
            if isinstance(value, str) and value.startswith("=") and "ROUND" in value.upper():
                formulas += 1
        if formulas >= 3:
            found.append(col)
    return found


def _parse_trusty_sheet(ws_f, ws_v, table: _Table) -> None:
    hidden = _hidden_indexes(ws_f)
    price_cols = _trusty_price_cols(ws_f, hidden)
    if not price_cols:
        return
    first = None
    for row in range(1, (ws_f.max_row or 1) + 1):
        if any(
            isinstance(ws_f.cell(row, col).value, str) and str(ws_f.cell(row, col).value).startswith("=")
            for col in price_cols
        ):
            first = row
            break
    if first is None:
        return
    labels: list[str] = []
    for col in price_cols:
        parts = []
        for look in range(1, first):
            text = _as_text(ws_f.cell(look, col).value)
            if not text or text.startswith("="):
                continue
            if _letters(text) in {"item", "item#", "size", "descriptions", "description", "doorsdrawers"}:
                continue
            parts.append(text)
        labels.append(_join_woods(list(reversed(parts))) or "Price")
    title = re.sub(r"\s+", " ", ws_f.title).strip()
    table.set_section(title)
    table.set_header(["Item", "Description", *labels])
    item_col = 2
    desc_cols = [3, 4]
    for row in range(1, first):
        for col in range(1, 5):
            if (col - 1) in hidden or col in price_cols:
                continue
            text = _as_text(ws_f.cell(row, col).value)
            if _letters(text) in {"item", "item#"}:
                item_col = col
            elif _letters(text) in {"size", "descriptions", "description", "doorsdrawers"}:
                if col not in desc_cols:
                    desc_cols.append(col)
    for row in range(first, (ws_f.max_row or 1) + 1):
        amounts = [_trusty_amount(ws_f, ws_v, row, col) for col in price_cols]
        item = _code_text(ws_f.cell(row, item_col).value)
        desc_bits = []
        for col in desc_cols:
            if col == item_col or col in price_cols:
                continue
            text = _as_text(ws_f.cell(row, col).value)
            if text:
                desc_bits.append(text)
        if any(amount is not None for amount in amounts):
            if _letters(item) in {"item", "item#"}:
                continue
            cells = [item, customer_text(", ".join(desc_bits), table.multiplier)]
            cells.extend(_price_text(amount, table.multiplier) if amount is not None else "" for amount in amounts)
            table.add(cells)
            continue
        plain = [bit for bit in ([item] if item and not item.startswith("=") else []) if not bit.startswith("=")]
        plain.extend(bit for bit in desc_bits if not bit.startswith("="))
        joined = " ".join(plain)
        if "$" in joined:
            # Door-style adds live in the description, not a wood column.
            table.note(joined)
            continue
        noted_formula = False
        for col in desc_cols:
            if col in price_cols or col == item_col:
                continue
            amount = _trusty_amount(ws_f, ws_v, row, col)
            if amount is None or not item:
                continue
            # The description column stores the wholesale amount. Note it once.
            table.note(f"{item} ${format(amount.normalize(), 'f')}")
            noted_formula = True
            break
        if noted_formula:
            continue
        if item and not desc_bits and not _DIM_RE.search(item):
            if _letters(item) in {"item", "size", "descriptions"}:
                continue
            if re.search(r"standard pricing|unfinished", item, re.I):
                continue
            if len(item) <= 80:
                table.note(item)


def _parse_trusty_countertops(ws_f, ws_v, table: _Table) -> None:
    """Each stone family is its own table. One shared header mislabels the prices."""
    hidden = _hidden_indexes(ws_f)
    price_cols = _trusty_price_cols(ws_f, hidden)
    if not price_cols:
        return
    max_r = ws_f.max_row or 1
    max_c = min(ws_f.max_column or 1, 16)
    runs: list[list[tuple[int, list]]] = []
    run: list[tuple[int, list]] = []
    for row in range(1, max_r + 1):
        amounts = [_trusty_amount(ws_f, ws_v, row, col) for col in price_cols]
        if any(amount is not None for amount in amounts):
            run.append((row, amounts))
        elif run:
            runs.append(run)
            run = []
    if run:
        runs.append(run)
    table.set_section(re.sub(r"\s+", " ", ws_f.title).strip())
    priced_rows = {row for group in runs for row, _amounts in group}
    for group in runs:
        first = group[0][0]
        header_row = first - 1
        for look in range(first - 1, max(0, first - 4), -1):
            if any(_as_text(ws_f.cell(look, col).value) for col in price_cols):
                header_row = look
                break
        active = [
            index
            for index in range(len(price_cols))
            if any(amounts[index] is not None for _row, amounts in group)
        ]
        labels = []
        for index in active:
            text = _as_text(ws_f.cell(header_row, price_cols[index]).value)
            labels.append(text or "Price")
        title = ""
        for look in range(header_row - 1, 0, -1):
            text = _as_text(ws_f.cell(look, 2).value)
            if text and re.search(r"countertop", text, re.I):
                title = text
                break
        if title:
            table.set_section(title)
        table.set_header(["Item", "Description", *labels])
        for row, amounts in group:
            item = _code_text(ws_f.cell(row, 2).value)
            cells = [item, ""]
            cells.extend(
                _price_text(amounts[index], table.multiplier) if amounts[index] is not None else ""
                for index in active
            )
            table.add(cells)
    for row in range(1, max_r + 1):
        for col in range(1, max_c + 1):
            if (col - 1) in hidden or col in price_cols:
                continue
            text = _as_text(ws_f.cell(row, col).value)
            if not text or text.startswith("=") or "$" not in text:
                continue
            previous = _as_text(ws_f.cell(row - 1, col).value) if row > 1 else ""
            if (
                previous
                and "$" not in previous
                and not previous.startswith("=")
                and len(previous) <= 48
                and not re.search(r"countertop", previous, re.I)
                and not re.fullmatch(r"\d+\s*\"?", previous.strip())
            ):
                text = f"{previous} {text}"
            table.note(text)
        if row in priced_rows:
            continue
        for col in range(1, max_c + 1):
            if (col - 1) in hidden or col in price_cols:
                continue
            text = _as_text(ws_f.cell(row, col).value)
            if not text or text.startswith("=") or "$" in text:
                continue
            if len(text) > 24 and not re.search(r"countertop", text, re.I):
                table.note(text)


def _parse_trusty(path: Path, multiplier: float) -> list[ProcessedRow]:
    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    table = _Table(multiplier)
    try:
        for name in formulas.sheetnames:
            ws = formulas[name]
            if ws.sheet_state != "visible":
                continue
            token = _letters(name)
            if token in {"readfirst", "frontcover", "vanityindex"}:
                # The front cover is an index of catalog page numbers.
                continue
            if token == "countertops":
                _parse_trusty_countertops(ws, values[name], table)
                continue
            _parse_trusty_sheet(ws, values[name], table)
    finally:
        formulas.close()
        values.close()
    return table.out


def _parse_file(path: Path, builder_name: str, multiplier: float) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "troyer design company":
        return _parse_troyer_design(path, multiplier)
    if key == "troyer ridge furniture":
        return _parse_ridge(path, multiplier)
    if key == "true wood furniture":
        return _parse_truewood(path, multiplier)
    if key == "truehaven outdoors llc":
        return _parse_truehaven(path, multiplier)
    if key == "trusty wood":
        return _parse_trusty(path, multiplier)
    return []


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261211_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261211 handler for {builder_name}"])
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
        all_rows.append(ProcessedRow(RowKind.SECTION, [_file_section(path)]))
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
