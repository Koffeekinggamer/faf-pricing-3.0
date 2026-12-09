"""Day-pack (2026-12-09) Viztech parse rules.

Spring Valley Woodshop, Star Tech Poly, Stone River Furniture, Stoney Acres
Furniture, and Sunrise Cabinets. Day-specific parsing lives here so the shared
engine stays a dispatch hook.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood or finish is never priced from another column. A formula is not
evaluated: the stored amount is the price, and a missing cache is left blank.
A vendor cache on a cross-wood round is that cell's price. An uncached round
that multiplies another wood stays blank. A round that only scales that same
row's own wood amount is kept. A same-row finish cost or a same-row component
sum is added once, before the multiplier. When a list is already retail, the
multiplier is not applied.

Basis for this pack:
- Spring Valley Woodshop: the instructions say a 100% markup is the wholesale
  price and the red columns on Master are that wholesale. The markup cell is
  1. Even columns round the red column by that markup and have no cache.
  Customer sheets look up the even columns. The published amount is the red
  column those formulas reference. A bare number in an even column publishes
  that same previous red column. A customer cell that says no charge publishes
  the master amount for that column when the master cell is a number.
- Star Tech Poly: the named markup is 1, so the visible sheets are the base
  list. Master stores standard colors. Premium woodgrain is a 10% formula
  with no cache, so that column stays a percent and is not turned into dollars.
- Stone River Furniture: the multiplier cell is 1, which the sheet's own code
  legend encodes as BMM. The cover formula labels BMM a wholesale list. Price
  columns multiply a cost cell by that multiplier and have no cache. The
  published amount is the cost cell. A set whose cost cell sums that row's
  own top and base uses the sum. An upholstered chair whose cost cell is that
  wood's own builder amount times that row's own factor uses the product.
- Stoney Acres Furniture: the markup cell is 1 (percent format 100%). Stored
  columns are the base and the next column rounds them by the markup with no
  cache. Finished stored columns are published. Unfinished columns are dropped.
  The filename is the April 2022 list.
- Sunrise Cabinets: the hidden sheet is titled wholesale and the visible sheet
  is titled retail. Retail cells round the wholesale sheet up by an extra
  markup. Finished wholesale is that row's own wood amount plus that row's
  own finishing cost, and that finishing amount is also its own column,
  ceil of column I once. The retail sheet is not published.
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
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
from scripts.pricing_lib import DECIMAL_PRICE_RE, DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import (
    ViztechBuildResult,
    section_title_from_path,
)

DAY20261209_PROFILE_BUILDERS = frozenset(
    {
        "Spring Valley Woodshop",
        "Star Tech Poly",
        "Stone River Furniture",
        "Stoney Acres Furniture",
        "Sunrise Cabinets",
    }
)

BASIS_NOTES = {
    "Spring Valley Woodshop": (
        "Wholesale. Markup cell is 1, and the instructions call that the "
        "wholesale price. Red Master columns are stored. Even columns and "
        "the customer sheets are markup formulas with no cache."
    ),
    "Star Tech Poly": (
        "Wholesale. Named markup is 1, so the base list is the price. "
        "Premium woodgrain is a 10% formula with no cache and is not given "
        "a dollar amount."
    ),
    "Stone River Furniture": (
        "Wholesale. Multiplier cell is 1, the wholesale price-code. Cost "
        "columns are stored. Printed price columns multiply by that "
        "multiplier and have no cache."
    ),
    "Stoney Acres Furniture": (
        "Wholesale. Markup cell is 1. Finished columns are stored. The "
        "paired markup columns have no cache. Unfinished columns are dropped. "
        "Filename dates the list April 2022."
    ),
    "Sunrise Cabinets": (
        "Wholesale. Hidden sheet is the wholesale list. The visible sheet is "
        "a retail list with extra markup. Finished is that row's wood amount "
        "plus that row's finishing cost."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_YEAR_MONTH_RE = re.compile(r"(20\d{2})[_-](\d{2})(?:\b|_)")
_REV_MMDDYY_RE = re.compile(r"\brev(?:ision)?\s*(\d{2})(\d{2})(\d{2})\b", re.I)
_VLOOKUP_RE = re.compile(
    r"^=VLOOKUP\(\s*\$?([A-Z]+)\$?(\d+)\s*,\s*"
    r"(?:'[^']+'|[A-Za-z0-9_ ]+)!"
    r"\$?([A-Z]+)\$?(\d*)\s*:\s*\$?([A-Z]+)\$?(\d*)\s*,\s*(\d+)\s*,\s*"
    r"FALSE\(?\)?\s*\)\s*(?:\*\s*markup)?\s*$",
    re.I,
)
_MARKUP_ROUND_RE = re.compile(
    r"^=\(?ROUND\(([A-Z]+)(\d+)\s*([*/])\s*Instructions!\$D\$\d+\s*,\s*0\)\)?$",
    re.I,
)
_LITERAL_ROUND_RE = re.compile(
    r"^=ROUND\(([A-Z]+)(\d+)\*([0-9]*\.?[0-9]+)\s*,\s*0\)$",
    re.I,
)
_MULT_REF_RE = re.compile(
    r"""^=IF\(ISBLANK\(([A-Z]+)(\d+)\),"",Multiplier\*\1\2\)$""",
    re.I,
)
_PRODUCT_RE = re.compile(
    r"^=([A-Z]+)(\d+)\*\$?([A-Z]+)\$?(\d+)$",
    re.I,
)
_SUM_FACTOR_RE = re.compile(
    r"^=SUM\(([A-Z]+)(\d+):([A-Z]+)\d+\)\*([0-9]*\.?[0-9]+)$",
    re.I,
)
_SUM_IF_RE = re.compile(
    r"""^=IF\(SUM\(([A-Z]+)(\d+):([A-Z]+)\d+\)=0,"",SUM\(\1\d+:\3\d+\)\)$""",
    re.I,
)
_SUM_RE = re.compile(r"^=SUM\(([A-Z]+)(\d+):([A-Z]+)\d+\)$", re.I)
_PLUS_RE = re.compile(r"^=([A-Z]+)(\d+)\+(\d+(?:\.\d+)?)$", re.I)
_VLOOKUP_KEY_RE = re.compile(r"VLOOKUP\(\s*\$?([A-Z]+)\$?(\d+)", re.I)
_ONE = Decimal("1")
_FACTOR_DUST = Decimal("0.0000001")
_DISCLAIMER_RE = re.compile(r"subject\s+to\s+change|without\s+notice", re.I)
_NO_CHARGE_RE = re.compile(r"^(?:n\s*/?\s*c|no\s+charge|no\s+upcharge)$", re.I)
_MEASURE_BEFORE_RE = re.compile(r"[xX×]\s*$")
_MEASURE_AFTER_RE = re.compile(
    r"""^\s*(?:["″”']|[WDHLTwdhlt]\b|in(?:ch(?:es)?)?\b|ft\b|mm\b|cm\b)"""
)
_CODE_RE = re.compile(r"[A-Za-z0-9][A-Za-z0-9._|/-]{0,22}\Z")
# The one lead-in that points at a digital photo catalog. Dropped with or
# without a trailing URL, so a stripped link and a full link publish the
# same text. A product note that only says "in catalog", or any other
# sentence that mentions photos or a visit, is not this line.
_SITE_LEADIN_RE = re.compile(
    r"(?i)^\s*to access digital product photos and catalog,\s*visit\s*:?\s*(?:\S+)?\s*$"
)


class _PercentAdd:
    def __init__(self, pct: int) -> None:
        self.pct = pct


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261209_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """Empty price cells stay blank for this day pack.

    The shared table paints an empty cell as an em dash. These five lists
    leave a missing price blank, so the glyph is not drawn.
    """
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


def _positive(value: object) -> bool:
    return _is_number(value) and Decimal(str(value)) > 0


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
    text = text.replace("\n", " ")
    return re.sub(r"[ \t]+", " ", text).strip()


def _flat(value: object) -> str:
    return re.sub(r"\s+", " ", _as_text(value)).strip(" ,")


def _key(value: object) -> str:
    return re.sub(r"\s+", " ", _as_text(value)).strip().casefold()


def _letters(value: object) -> str:
    return re.sub(r"[^a-z]", "", _as_text(value).casefold())


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def _col_letters(index: int) -> str:
    n = index + 1
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _is_item_header(value: object) -> bool:
    token = _letters(value)
    return token in {
        "item",
        "itemno",
        "itemnumber",
        "model",
        "modelno",
        "modelnumber",
        "code",
        "sku",
    } or token.startswith("item")


def _is_desc_header(value: object) -> bool:
    token = _letters(value)
    return token in {"description", "descrpition", "name", "desc"}


def _is_unfinished_label(value: object) -> bool:
    return "unfinished" in _letters(value)


def _blankish(value: object) -> bool:
    token = _as_text(value).casefold().strip(" .")
    return token in {"", "n/a", "na", "-", "—", "–", "#value!", "#n/a", "#ref!"}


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
    }:
        return True
    return False


def _header_label(value: object) -> str:
    raw = "" if value is None else str(value).replace("\r\n", "\n").replace("\r", "\n")
    if "\n" in raw:
        parts = [re.sub(r"\s+", " ", part).strip(" ,") for part in raw.split("\n")]
        text = ", ".join(part for part in parts if part)
    else:
        text = _flat(value)
    if not text:
        return ""
    words: list[str] = []
    for word in text.split():
        if "-" in word and len(word) >= 12:
            head, tail = word.split("-", 1)
            if head and tail:
                words.append(f"{head}-")
                words.append(tail)
                continue
        words.append(word)
    return " ".join(words)


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    # A dash sitting between words is a pause, not a glyph the table paints
    # for an empty cell. "worm holes—features" reads "worm holes, features".
    raw = re.sub(r"(?<=[A-Za-z])\s*[\u2013\u2014]\s*(?=[A-Za-z])", ", ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = raw.replace("**", "")
    raw = re.sub(r"\s{2,}", " ", raw).strip()
    if not raw or _banner(raw) or _DISCLAIMER_RE.search(raw):
        return ""
    if re.search(r"\bprice list\b", raw, re.I):
        return ""
    if re.search(r"\b\d{3,5}\s+[NSEW]\s+\d+\s+[NSEW]\b", raw, re.I):
        return ""
    if re.search(
        r",\s*(?:al|ak|az|ar|ca|co|ct|de|fl|ga|hi|ia|id|il|in|ks|ky|la|ma|md|me|mi|mn|mo|ms|mt|nc|nd|ne|nh|nj|nm|nv|ny|oh|ok|or|pa|ri|sc|sd|tn|tx|ut|va|vt|wa|wi|wv|wy)\b",
        raw,
        re.I,
    ):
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
        or STREET_LINE_RE.search(cleaned)
        or _SITE_LEADIN_RE.search(cleaned)
        or re.search(
            r"\b(?:viztech|password|https?://|www\.|markup|mark-up|portal|pricelists?)\b",
            cleaned,
            re.I,
        )
        or re.search(
            r"logged\s+in|log\s*-?\s*in|application\s+is\s+approved|user\s*name|click\s+on",
            cleaned,
            re.I,
        )
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(
        r"\bother sizes available\.?\s*ask for price\.?",
        "",
        cleaned,
        flags=re.I,
    )
    cleaned = re.sub(r"\bask for price\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"\bfinish shop\b", cleaned, re.I):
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


def _priced_cell(cell: str) -> bool:
    text = (cell or "").strip()
    if (
        text.startswith("$")
        or text.startswith("-$")
        or text.startswith("Add ")
        or text.startswith("Deduct ")
        or text == "No charge"
        or (text.startswith("Less ") and "%" in text and any(ch.isdigit() for ch in text))
    ):
        return True
    return text.endswith("%") and any(ch.isdigit() for ch in text)


def _is_no_charge(text: str) -> bool:
    raw = (text or "").strip()
    if not raw:
        return False
    if _NO_CHARGE_RE.match(raw):
        return True
    return _letters(raw) in {"nc", "nocharge", "noupcharge"}


def _subhead_or_prose(text: str) -> ProcessedRow:
    if len(text) <= 80 and "$" not in text:
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


def _price_text(amount: Decimal | _PercentAdd | None, multiplier: float) -> str:
    if amount is None:
        return ""
    if isinstance(amount, _PercentAdd):
        if amount.pct <= 0:
            return ""
        return f"Add {amount.pct}%"
    if amount < 0:
        # A leading minus is a price token. "Deduct $X" has none, so an
        # all-deduct option row is painted as a column header.
        shown = _money(abs(amount), multiplier)
        return f"-{shown}" if shown else ""
    if amount == 0:
        return "$0"
    return _money(amount, multiplier)


class _Table:
    def __init__(self) -> None:
        self.out: list[ProcessedRow] = []
        self.header: list[str] | None = None
        self.open = False
        self.seen: set[str] = set()
        self.section: str = ""

    def set_section(self, title: str) -> None:
        title = title.replace("_", " ")
        title = re.sub(r"\s*:\s*$", "", title.strip())
        title = re.sub(r"\s+", " ", title).strip(" ·")
        if title and title != self.section:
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

    def note(self, text: str, multiplier: float) -> None:
        cleaned = customer_text(text, multiplier)
        if not cleaned:
            return
        if normalize_builder_name(cleaned).casefold() in {
            name.casefold() for name in DAY20261209_PROFILE_BUILDERS
        }:
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        self.seen.add(key)
        if self.open and self.section and len(cleaned) <= 80:
            joined = f"{self.section} · {cleaned}"
            if len(joined) <= 180 and cleaned.casefold() not in self.section.casefold():
                for index in range(len(self.out) - 1, -1, -1):
                    if self.out[index].kind == RowKind.SECTION and self.out[index].cells[:1] == [self.section]:
                        self.section = joined
                        self.out[index] = ProcessedRow(RowKind.SECTION, [joined])
                        return
        self.open = False
        self.out.append(_subhead_or_prose(cleaned))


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


def _year_month_stamp(path: Path) -> date | None:
    """``2022_04`` in the filename is April 1, 2022. A ``_0926`` stamp is not this."""
    if _mmddyyyy_suffix(path) or _mmddyy_suffix(path):
        return None
    match = _YEAR_MONTH_RE.search(path.name)
    if not match:
        return None
    year, month = int(match.group(1)), int(match.group(2))
    if not 1 <= month <= 12:
        return None
    # ``CODE_2026_Pricelist`` is a catalog year, not April.
    tail = path.name[match.end() :]
    if tail[:1].isalpha():
        return None
    try:
        return date(year, month, 1)
    except ValueError:
        return None


def _printed_dates(text: str) -> list[date]:
    found: list[date] = []
    if re.fullmatch(r"\s*20\d{2}\s*", text or ""):
        return found
    parsed = _price_list_date.parse_price_list_phrase(text)
    if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", (text or "").strip()):
        # A bare year becomes January 1. That is not a list day.
        if not (
            parsed.month == 1
            and parsed.day == 1
            and re.search(rf"\b{parsed.year}\b", text or "")
            and not re.search(r"\b(?:january|jan)\b", text or "", re.I)
            and not re.search(rf"\b0?1[/-]0?1[/-]{parsed.year}\b", text or "")
        ):
            found.append(parsed)
    rev = _REV_MMDDYY_RE.search(text or "")
    if rev:
        month, day, year = int(rev.group(1)), int(rev.group(2)), int(rev.group(3))
        try:
            found.append(date(2000 + year, month, day))
        except ValueError:
            pass
    return found


def infer_for_viztech_files(files: list[Path]) -> date | None:
    """Newest filename stamp or printed effective date.

    ``_0426`` is April 1, 2026. ``2022_04`` in the name is April 1, 2022.
    ``rev 081126`` is August 11, 2026. A bare ``2026`` is not a day.
    """
    found: list[date] = []
    for path in files:
        stamped = _mmddyyyy_suffix(path) or _mmddyy_suffix(path)
        if stamped is not None:
            found.append(stamped)
        else:
            year_month = _year_month_stamp(path)
            if year_month is not None:
                found.append(year_month)
            else:
                month_stamp = _price_list_date.mmyy_from_path(path)
                if month_stamp is not None:
                    found.append(month_stamp)
        if not path.is_file():
            continue
        try:
            book = _load(path)
        except Exception:
            continue
        for sheet in book.values():
            for row in sheet["values"]:
                for cell in row:
                    if not isinstance(cell, str) or not cell.strip():
                        continue
                    found.extend(_printed_dates(cell))
            for row in sheet["formulas"]:
                for cell in row:
                    if isinstance(cell, str) and cell.strip():
                        found.extend(_printed_dates(cell))
    return max(found) if found else None


def _load_xlsx(path: Path) -> dict[str, dict]:
    formulas_wb = openpyxl.load_workbook(path, data_only=False)
    values_wb = openpyxl.load_workbook(path, data_only=True)
    out: dict[str, dict] = {}
    try:
        for name in formulas_wb.sheetnames:
            wf = formulas_wb[name]
            wv = values_wb[name]
            max_r = max(wf.max_row or 1, wv.max_row or 1)
            max_c = max(wf.max_column or 1, wv.max_column or 1)
            formulas: list[list] = []
            values: list[list] = []
            formats: list[list] = []
            for r in range(1, max_r + 1):
                frow: list = []
                vrow: list = []
                fmt: list = []
                for c in range(1, max_c + 1):
                    raw = wf.cell(r, c).value
                    cached = wv.cell(r, c).value
                    fmt.append(wf.cell(r, c).number_format or "")
                    if isinstance(raw, str) and raw.startswith("="):
                        frow.append(raw)
                        vrow.append(cached)
                    else:
                        frow.append(None)
                        vrow.append(raw if raw is not None else cached)
                formulas.append(frow)
                values.append(vrow)
                formats.append(fmt)
            out[name] = {
                "values": values,
                "formulas": formulas,
                "formats": formats,
                "state": wf.sheet_state,
            }
    finally:
        formulas_wb.close()
        values_wb.close()
    return out


def _load(path: Path) -> dict[str, dict]:
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return _load_xlsx(path)
    raise ValueError(f"Unsupported workbook: {path}")


def _iter_text(book: dict[str, dict]):
    for sheet in book.values():
        for row in sheet["values"]:
            for cell in row:
                text = _as_text(cell)
                if text:
                    yield text
        for row in sheet["formulas"]:
            for cell in row:
                if isinstance(cell, str) and not cell.startswith("="):
                    text = _as_text(cell)
                    if text:
                        yield text


def _sheet_named(book: dict[str, dict], *needles: str) -> tuple[str, dict] | None:
    folded = {name.casefold(): name for name in book}
    for needle in needles:
        if needle.casefold() in folded:
            name = folded[needle.casefold()]
            return name, book[name]
    return None


def _cell(rows: list[list], r: int, c: int):
    if r < 0 or c < 0 or r >= len(rows) or c >= len(rows[r]):
        return None
    return rows[r][c]


def _at(row: list, index: int):
    if row is None or index < 0 or index >= len(row):
        return None
    return row[index]


def _number_at(values: list[list], r: int, c: int) -> Decimal | None:
    value = _cell(values, r, c)
    if _is_number(value):
        return _decimal(value)
    return None


def _small_factor(value: object) -> Decimal | None:
    if not _is_number(value):
        return None
    amount = _decimal(value)
    if amount < 0 or amount > 10:
        return None
    return amount


def _factor_is_one(factor: Decimal | None) -> bool:
    return factor is not None and abs(factor - _ONE) <= _FACTOR_DUST


def _markup_cell(book: dict[str, dict]) -> Decimal | None:
    """Stored markup or multiplier sitting on the control sheet. Not a price."""
    instructions = _sheet_named(book, "Instructions")
    if instructions is not None:
        factor = _small_factor(_cell(instructions[1]["values"], 3, 3))
        if factor is not None and "markup" in _letters(_cell(instructions[1]["values"], 3, 1)):
            return factor
    markup = _sheet_named(book, "Markup")
    if markup is not None:
        values = markup[1]["values"]
        # A single control number, or the number beside a markup label.
        for r, row in enumerate(values):
            for c, cell in enumerate(row):
                if "markup" in _letters(cell):
                    for dr, dc in ((0, 1), (1, 0), (0, 2)):
                        factor = _small_factor(_cell(values, r + dr, c + dc))
                        if factor is not None:
                            return factor
        lone = [
            _decimal(cell)
            for row in values
            for cell in row
            if _small_factor(cell) is not None
        ]
        if len(lone) == 1:
            return lone[0]
    multiplier = _sheet_named(book, "Multiplier")
    if multiplier is not None:
        values = multiplier[1]["values"]
        for r, row in enumerate(values):
            for c, cell in enumerate(row):
                if _letters(cell) in {"multiplier", "multiplier:"}:
                    factor = _small_factor(_cell(values, r, c + 1))
                    if factor is not None:
                        return factor
    return None


def _blob(book: dict[str, dict], *, formulas: bool = False) -> str:
    parts = list(_iter_text(book))
    if formulas:
        for sheet in book.values():
            for row in sheet["formulas"]:
                for cell in row:
                    if isinstance(cell, str):
                        parts.append(cell)
    return "\n".join(parts)


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    book = _load(path)
    values_blob = _blob(book, formulas=False)
    has_wholesale = bool(re.search(r"wholesale", values_blob, re.I))
    has_retail = bool(re.search(r"\bretail\b", values_blob, re.I))
    factor = _markup_cell(book)
    if key == "sunrise cabinets":
        wholesale = _sheet_named(book, "Wholesale")
        retail = _sheet_named(book, "Retail")
        wholesale_title = False
        if wholesale is not None:
            wholesale_title = any(
                re.search(r"wholesale", _as_text(cell), re.I)
                for row in wholesale[1]["values"]
                for cell in row
            )
        retail_title = False
        if retail is not None:
            retail_title = any(
                re.search(r"\bretail\b", _as_text(cell), re.I)
                for row in retail[1]["values"]
                for cell in row
            )
        if wholesale_title:
            return "wholesale"
        if retail_title and not wholesale_title:
            return "retail"
        return "unknown"
    if key == "stone river furniture":
        # The cover title is a formula. The stored multiplier of 1 is the
        # wholesale code on this sheet's own legend (1 → B, 0 → M, BMM).
        if factor is not None and _factor_is_one(factor):
            return "wholesale"
        if has_wholesale and not has_retail:
            return "wholesale"
        if has_retail and not has_wholesale:
            return "retail"
        return "unknown"
    if key in {"spring valley woodshop", "stoney acres furniture", "star tech poly"}:
        if has_retail and not has_wholesale:
            return "retail"
        if has_wholesale:
            return "wholesale"
        # Markup of 1 means the stored columns are the base list. A larger
        # markup would be a dealer retail toggle on top of those columns.
        if factor is not None and _factor_is_one(factor):
            return "wholesale"
        if factor is not None and not has_retail:
            return "wholesale"
        return "unknown"
    return "unknown"


def _same_wood_cell(src_r: int, src_c: int, r: int, c: int) -> bool:
    """True when the reference is this row's own wood, or that wood's markup twin.

    The twin is the next column. A column farther away is another wood.
    """
    return src_r == r and abs(src_c - c) <= 1


def _follow_stored(values: list[list], formulas: list[list], r: int, c: int, depth: int = 0):
    """Stored amount at a cell.

    A markup round follows its paired column. A cross-wood round keeps a
    vendor cache and is blank only when that cache is missing. A round that
    only scales this row's own wood amount is kept. A larger positive factor
    stays a percent.
    """
    if depth > 3:
        return None
    number = _number_at(values, r, c)
    formula = _cell(formulas, r, c)
    if isinstance(formula, str) and formula.startswith("="):
        markup = _MARKUP_ROUND_RE.match(formula.replace(" ", ""))
        if markup:
            src_c = _col_index(markup.group(1))
            src_r = int(markup.group(2)) - 1
            src_num = _number_at(values, src_r, src_c)
            if src_num is not None:
                return src_num
            return _follow_stored(values, formulas, src_r, src_c, depth + 1)
        literal = _LITERAL_ROUND_RE.match(formula.replace(" ", ""))
        if literal:
            factor = _decimal(literal.group(3))
            src_r = int(literal.group(2)) - 1
            src_c = _col_index(literal.group(1))
            src = _number_at(values, src_r, src_c)
            if src is None:
                followed = _follow_stored(values, formulas, src_r, src_c, depth + 1)
                if isinstance(followed, Decimal):
                    src = followed
            same_wood = _same_wood_cell(src_r, src_c, r, c)
            # A vendor cache is this cell's published amount. It is not one
            # wood derived from another, so it is priced like any stored cell.
            if not same_wood and number is not None:
                return number
            # Another wood with no cache is not this column's price.
            if not same_wood and isinstance(src, Decimal) and src < 0:
                return None
            # A negative base times a factor is a larger deduction, not an upcharge.
            if same_wood and src is not None and src < 0 and factor > 0:
                return (src * factor).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
            if factor > 1:
                pct = int(((factor - _ONE) * Decimal("100")).to_integral_value(rounding=ROUND_HALF_UP))
                return _PercentAdd(pct)
            return None
        return None
    if number is not None:
        # Even Master columns are the markup twin of the red column before
        # them. A bare number there still publishes that red column.
        if c >= 3 and c % 2 == 1:
            prev = _number_at(values, r, c - 1)
            prev_formula = _cell(formulas, r, c - 1)
            if prev is not None and not (
                isinstance(prev_formula, str) and prev_formula.startswith("=")
            ):
                return prev
        return number
    text = _as_text(_cell(values, r, c))
    if text and not _blankish(text):
        return text
    return None


def _vlookup_target(
    formula: str,
    sheet_values: list[list],
    master: dict,
    sheet_formulas: list[list] | None = None,
    depth: int = 0,
):
    if depth > 2:
        return None
    match = _VLOOKUP_RE.match((formula or "").replace(" ", ""))
    if not match:
        return None
    key_c = _col_index(match.group(1))
    key_r = int(match.group(2)) - 1
    start_c = _col_index(match.group(3))
    start_r = int(match.group(4) or "1") - 1
    end_r = int(match.group(6) or "0") - 1
    index = int(match.group(7))
    key = _key(_cell(sheet_values, key_r, key_c))
    if not key and sheet_formulas is not None:
        key_formula = _cell(sheet_formulas, key_r, key_c)
        if isinstance(key_formula, str) and key_formula.startswith("="):
            resolved_key = _vlookup_target(
                key_formula, sheet_values, master, sheet_formulas, depth + 1
            )
            if isinstance(resolved_key, str):
                key = _key(resolved_key)
    if not key:
        return None
    values = master["values"]
    formulas = master["formulas"]
    if end_r < 0 or end_r >= len(values):
        end_r = len(values) - 1
    target_c = start_c + index - 1
    for r in range(max(start_r, 0), end_r + 1):
        if _key(_cell(values, r, start_c)) == key:
            return _follow_stored(values, formulas, r, target_c)
    return None


def _vlookup_master_code(
    formula: str,
    sheet_values: list[list],
    master: dict,
    sheet_formulas: list[list] | None = None,
    depth: int = 0,
) -> str:
    """Item code on the master row a price lookup actually hits.

    The sheet cell can repeat another row's code. The price comes from the
    master row, so that row's code is the one to print.
    """
    if depth > 2:
        return ""
    match = _VLOOKUP_RE.match((formula or "").replace(" ", ""))
    if not match:
        return ""
    key_c = _col_index(match.group(1))
    key_r = int(match.group(2)) - 1
    start_c = _col_index(match.group(3))
    start_r = int(match.group(4) or "1") - 1
    end_r = int(match.group(6) or "0") - 1
    key = _key(_cell(sheet_values, key_r, key_c))
    if not key and sheet_formulas is not None:
        key_formula = _cell(sheet_formulas, key_r, key_c)
        if isinstance(key_formula, str) and key_formula.startswith("="):
            resolved_key = _vlookup_target(
                key_formula, sheet_values, master, sheet_formulas, depth + 1
            )
            if isinstance(resolved_key, str):
                key = _key(resolved_key)
    if not key:
        return ""
    values = master["values"]
    if end_r < 0 or end_r >= len(values):
        end_r = len(values) - 1
    for r in range(max(start_r, 0), end_r + 1):
        if _key(_cell(values, r, start_c)) == key:
            return _code_token(_cell(values, r, 0))
    return ""


def _vlookup_spec_on_column(formulas, col: int) -> tuple[int, int, int] | None:
    """Key column, range start, and index from any VLOOKUP in this column."""
    for r in range(len(formulas)):
        formula = _cell(formulas, r, col)
        if not isinstance(formula, str) or not formula.startswith("="):
            continue
        match = _VLOOKUP_RE.match(formula.replace(" ", ""))
        if not match:
            continue
        return (
            _col_index(match.group(1)),
            _col_index(match.group(3)),
            int(match.group(7)),
        )
    return None


def _master_amount_for_key(master: dict, key: str, start_c: int, index: int):
    if not key:
        return None
    values = master["values"]
    formulas = master["formulas"]
    target_c = start_c + index - 1
    for r in range(len(values)):
        if _key(_cell(values, r, start_c)) != key:
            continue
        resolved = _follow_stored(values, formulas, r, target_c)
        if isinstance(resolved, (Decimal, _PercentAdd)):
            return resolved
        return None
    return None


def _show_resolved(resolved, multiplier: float) -> str:
    if isinstance(resolved, str):
        if _is_no_charge(resolved):
            return "$0"
        if _blankish(resolved):
            return ""
        return ""
    return _price_text(resolved if isinstance(resolved, (Decimal, _PercentAdd)) else None, multiplier)


def _parse_spring(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    master = _sheet_named(book, "Master")
    if master is None:
        return []
    table = _Table()
    skip = {"master", "instructions", "index"}
    for name, sheet in book.items():
        if name.casefold() in skip:
            continue
        if name.casefold() == "rough sawn tops":
            _parse_rough_sawn(sheet, table, multiplier)
            continue
        _parse_spring_sheet(name, sheet, master[1], table, multiplier)
    return table.out


def _parse_rough_sawn(sheet: dict, table: _Table, multiplier: float) -> None:
    values = sheet["values"]
    formulas = sheet["formulas"]
    table.set_section("Rough Sawn Tops")
    header: list[tuple[int, str]] | None = None
    for r, row in enumerate(values):
        if any(isinstance(_cell(formulas, r, c), str) and "CELL(" in _cell(formulas, r, c) for c in range(len(row))):
            continue
        labels = [_flat(cell) for cell in row]
        if any(_letters(cell) == "length" for cell in labels) and sum(1 for cell in labels if cell) >= 3:
            header = []
            for c, label in enumerate(labels):
                if not label:
                    continue
                header.append((c, "Length" if _letters(label) == "length" else _header_label(label)))
            table.set_header([label for _c, label in header])
            continue
        if not header:
            text = " ".join(_as_text(cell) for cell in row if _as_text(cell))
            if text:
                table.note(text, multiplier)
            continue
        priced = False
        cells: list[str] = []
        for c, _label in header:
            amount = _number_at(values, r, c)
            formula = _cell(formulas, r, c)
            if isinstance(formula, str):
                cells.append("")
                continue
            if amount is not None and _letters(_cell(values, r, header[0][0])) != "length":
                # Length column is the row label, even when it is not numeric.
                if c == header[0][0]:
                    cells.append(_as_text(_cell(values, r, c)))
                    continue
                cells.append(_price_text(amount, multiplier))
                priced = True
                continue
            if c == header[0][0]:
                cells.append(_as_text(_cell(values, r, c)))
                continue
            cells.append("")
        if priced:
            table.add(cells)
            continue
        text = " ".join(_as_text(cell) for cell in row if _as_text(cell) and not _is_number(cell))
        if text:
            table.note(text, multiplier)


class _SpringHead:
    def __init__(self, mapped: list[tuple[int, str]], item_i: int, desc_i: int, section: str) -> None:
        self.mapped = mapped
        self.item_i = item_i
        self.desc_i = desc_i
        self.section = section
        self.price_cols = {c for c, kind in mapped if kind not in {"Item", "Description"}}
        self.labels = [label for _c, label in mapped]


def _spring_priced_cols(formulas, values, r: int, item_i: int, desc_i: int) -> set[int]:
    """Columns this row actually prices, ignoring the item and description."""
    width = 0
    if r < len(values):
        width = max(width, len(values[r]))
    if r < len(formulas):
        width = max(width, len(formulas[r]))
    found: set[int] = set()
    for c in range(width):
        if c in {item_i, desc_i}:
            continue
        formula = _cell(formulas, r, c)
        if isinstance(formula, str) and formula.startswith("=VLOOKUP("):
            found.add(c)
            continue
        if _is_no_charge(_as_text(_cell(values, r, c))):
            found.add(c)
            continue
        if _number_at(values, r, c) is not None:
            found.add(c)
    return found


def _pick_spring_head(heads: list[_SpringHead], formulas, values, r: int) -> _SpringHead | None:
    """The row's own header: the latest one whose price columns cover this row."""
    chosen = None
    for head in heads:
        priced = _spring_priced_cols(formulas, values, r, head.item_i, head.desc_i)
        if priced and priced <= head.price_cols:
            chosen = head
    return chosen


def _parse_spring_sheet(name: str, sheet: dict, master: dict, table: _Table, multiplier: float) -> None:
    values = sheet["values"]
    formulas = sheet["formulas"]
    section = name
    group = ""
    heads: list[_SpringHead] = []
    active: _SpringHead | None = None
    for r, row in enumerate(values):
        if any(
            isinstance(_cell(formulas, r, c), str) and str(_cell(formulas, r, c)).startswith("=CELL(")
            for c in range(len(row))
        ):
            continue
        if any(_is_item_header(cell) for cell in row) and not any(
            _positive(_cell(values, r, c)) for c in range(len(row))
        ):
            mapped: list[tuple[int, str]] = []
            item_i = next(i for i, cell in enumerate(row) if _is_item_header(cell))
            desc_i = next((i for i, cell in enumerate(row) if _is_desc_header(cell)), item_i + 1)
            for c, cell in enumerate(row):
                label = _flat(cell)
                if not label or _is_unfinished_label(label):
                    continue
                if c == item_i:
                    mapped.append((c, "Item"))
                elif c == desc_i:
                    mapped.append((c, "Description"))
                else:
                    mapped.append((c, _header_label(label)))
            if sum(1 for _c, kind in mapped if kind not in {"Item", "Description"}) >= 1:
                active = _SpringHead(mapped, item_i, desc_i, section)
                heads.append(active)
            continue
        # A later header can shift columns. Price the row under the header
        # whose columns actually hold this row's amounts.
        head = _pick_spring_head(heads, formulas, values, r)
        if head is None and active is not None:
            priced = _spring_priced_cols(formulas, values, r, active.item_i, active.desc_i)
            if priced & active.price_cols:
                head = active
        if head is not None:
            table.set_section(head.section)
            table.set_header(head.labels)
            cells = _spring_cells(
                values, formulas, r, head.mapped, head.item_i, head.desc_i, master, multiplier
            )
            table.add(cells)
            continue
        label = _as_text(_at(row, 0)) or _as_text(_at(row, 1))
        if label and not _banner(label) and not _is_item_header(label):
            has_lookup = any(
                isinstance(_cell(formulas, r, c), str) and "VLOOKUP" in str(_cell(formulas, r, c))
                for c in range(len(row))
            )
            lone = (
                not has_lookup
                and _at(row, 0)
                and not any(_as_text(_at(row, c)) for c in range(1, min(4, len(row))))
            )
            if lone:
                # Keep the sheet name on the section. Do not drop the price columns.
                if label.casefold() == name.casefold() or name.casefold() in label.casefold():
                    group = ""
                    section = name if label.casefold() == name.casefold() else label
                else:
                    group = label
                    section = f"{name} · {label}"
                continue
            heading = (
                active is not None
                and len(label) <= 40
                and not re.search(r"\d", label)
                and not any(_is_number(_at(row, c)) for c in range(len(row)))
            )
            if heading and active is not None:
                base = f"{name} · {group}" if group else name
                section = f"{base} · {label}"
                active.section = section
                table.set_section(section)
                table.set_header(active.labels)
                continue
            table.note(label, multiplier)


def _spring_master_code(values, formulas, r, header, desc_i: int, master) -> str:
    """Master code when every price on the row looks up the description.

    A blank column is not a price. A stored amount, or a lookup keyed on
    another column, keeps the sheet code. When every price cell is a
    description-keyed lookup into the same master row, that row's code is
    the one to print, even if the sheet code appears only once.
    """
    codes: list[str] = []
    for c, kind in header:
        if kind in {"Item", "Description"}:
            continue
        formula = _cell(formulas, r, c)
        if not (isinstance(formula, str) and formula.startswith("=VLOOKUP(")):
            if _as_text(_cell(values, r, c)):
                return ""
            continue
        match = _VLOOKUP_RE.match(formula.replace(" ", ""))
        if not match or _col_index(match.group(1)) != desc_i:
            return ""
        code = _vlookup_master_code(formula, values, master, formulas)
        if not code:
            return ""
        codes.append(code)
    if not codes or len(set(codes)) != 1:
        return ""
    return codes[0]


def _spring_cells(values, formulas, r, header, item_i, desc_i, master, multiplier: float) -> list[str]:
    item = _as_text(_cell(values, r, item_i))
    master_code = _spring_master_code(values, formulas, r, header, desc_i, master)
    if item and master_code and master_code != item:
        item = master_code
    desc_raw = _cell(values, r, desc_i)
    desc_formula = _cell(formulas, r, desc_i)
    if isinstance(desc_formula, str) and desc_formula.startswith("="):
        resolved = _vlookup_target(desc_formula, values, master, formulas)
        desc = resolved if isinstance(resolved, str) else ""
    elif _is_number(desc_raw):
        desc = ""
    else:
        desc = _as_text(desc_raw)
    cells: list[str] = []
    for c, kind in header:
        if kind == "Item":
            cells.append(item)
            continue
        if kind == "Description":
            shown = customer_text(desc, multiplier)
            if re.fullmatch(r"\$[\d,]+", shown or ""):
                shown = ""
            cells.append(shown)
            continue
        formula = _cell(formulas, r, c)
        if isinstance(formula, str) and formula.startswith("="):
            resolved = _vlookup_target(formula, values, master, formulas)
            shown = _show_resolved(resolved, multiplier)
            cells.append(shown)
            continue
        text = _as_text(_cell(values, r, c))
        if _is_no_charge(text):
            spec = _vlookup_spec_on_column(formulas, c)
            amount = None
            if spec is not None:
                key_c, start_c, index = spec
                amount = _master_amount_for_key(
                    master, _key(_cell(values, r, key_c)), start_c, index
                )
            if isinstance(amount, (Decimal, _PercentAdd)):
                cells.append(_price_text(amount, multiplier))
            else:
                cells.append("$0")
            continue
        number = _number_at(values, r, c)
        cells.append(_price_text(number, multiplier) if number is not None else "")
    return cells


def _code_token(value: object) -> str:
    text = _as_text(value)
    if not text or " " in text or not _CODE_RE.fullmatch(text):
        return ""
    if _is_item_header(text):
        return ""
    return text


def _star_catalog(master: dict) -> dict[str, tuple[str, str, Decimal]]:
    """Master col A → (heading, description, standard amount)."""
    values = master["values"]
    found: dict[str, tuple[str, str, Decimal]] = {}
    section = ""
    for r, row in enumerate(values):
        code = _code_token(_at(row, 0))
        desc = _as_text(_at(row, 1))
        standard = _number_at(values, r, 2)
        if not code and desc and standard is None:
            heading = _master_heading(desc)
            if heading:
                section = heading
            continue
        if code and standard is not None:
            found[code.casefold()] = (section, desc, standard)
    return found


def _remember_star(code: str, seen: set[str], standards: set[Decimal], catalog: dict) -> None:
    token = _code_token(code)
    if not token:
        return
    seen.add(token.casefold())
    rec = catalog.get(token.casefold())
    if rec is not None:
        standards.add(rec[2])


def _star_lookup_keys(formulas, values, r: int) -> set[str]:
    keys: set[str] = set()
    if r >= len(formulas):
        return keys
    for formula in formulas[r]:
        if not isinstance(formula, str):
            continue
        match = _VLOOKUP_KEY_RE.search(formula)
        if not match:
            continue
        key = _code_token(_cell(values, int(match.group(2)) - 1, _col_index(match.group(1))))
        if key:
            keys.add(key)
    return keys


def _parse_star(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    master = _sheet_named(book, "Master")
    if master is None:
        return []
    table = _Table()
    seen: set[str] = set()
    standards: set[Decimal] = set()
    catalog = _star_catalog(master[1])
    for name in book:
        if name.casefold() in {"markup", "letter", "master", "new 2026"}:
            continue
        _parse_star_sheet(name, book[name], master[1], table, multiplier, seen, standards, catalog)
    _parse_star_master_rest(master[1], table, multiplier, seen, standards, catalog)
    return table.out


def _parse_star_sheet(
    name,
    sheet,
    master,
    table: _Table,
    multiplier: float,
    seen: set[str],
    standards: set[Decimal],
    catalog: dict,
) -> None:
    values = sheet["values"]
    formulas = sheet["formulas"]
    section = name
    header: list[tuple[int, str]] | None = None
    price_cols: list[tuple[int, str]] = []
    for r, row in enumerate(values):
        if any(_is_item_header(cell) for cell in row):
            item_i = next(i for i, cell in enumerate(row) if _is_item_header(cell))
            desc_i = item_i + 1
            new_prices: list[tuple[int, str]] = []
            category = ""
            for c, cell in enumerate(row):
                label = _flat(cell)
                if c == item_i or not label:
                    continue
                if c == desc_i:
                    if not _is_desc_header(label):
                        category = label
                    continue
                if _is_desc_header(label):
                    desc_i = c
                    continue
                new_prices.append((c, _header_label(label)))
            if new_prices:
                price_cols = new_prices
            if category:
                section = f"{name} · {category}"
            if price_cols:
                header = [(item_i, "Item"), (desc_i, "Description"), *price_cols]
                table.set_section(section)
                table.set_header([lab for _c, lab in header])
            continue
        if not header:
            text = _as_text(_at(row, 1)) or _as_text(_at(row, 0))
            if text and not _banner(text):
                section = f"{name} · {text}" if name.casefold() not in text.casefold() else text
            continue
        cells, code = _star_row(values, formulas, r, header, master, multiplier)
        # Visible sheets show col B. The lookup key is Master col A, often a
        # different code in col A of the same row.
        keys = _star_lookup_keys(formulas, values, r)
        keys.update(token for token in (_code_token(_at(row, 0)), _code_token(code)) if token)
        desc = cells[1] if len(cells) > 1 else ""
        # A classic accessory pasted into a comfort block is shown with the
        # classic heading, not repeated here.
        if desc and "comfort" in section.casefold() and re.match(r"classic\b", desc, re.I):
            continue
        for key in keys:
            _remember_star(key, seen, standards, catalog)
        if any(cells):
            table.add(cells)
            continue
        parts: list[str] = []
        for cell in row:
            bit = _as_text(cell)
            if not bit or str(cell).startswith("="):
                continue
            if parts and parts[-1].casefold() == bit.casefold():
                continue
            parts.append(bit)
        text = " ".join(parts)
        if text and not _is_item_header(text):
            table.note(text, multiplier)


def _star_row(values, formulas, r, header, master, multiplier: float) -> tuple[list[str], str]:
    item = ""
    desc = ""
    prices: list[str] = []
    any_price = False
    for c, kind in header:
        formula = _cell(formulas, r, c)
        if kind == "Item":
            item = _as_text(_cell(values, r, c))
            if not item:
                item = _as_text(_cell(values, r, c - 1)) if c else ""
            continue
        if kind == "Description":
            desc = _as_text(_cell(values, r, c))
            continue
        if isinstance(formula, str) and formula.startswith("="):
            resolved = _vlookup_target(formula, values, master, formulas)
            shown = _show_resolved(resolved, multiplier)
            prices.append(shown)
            any_price = any_price or bool(shown)
            continue
        number = _number_at(values, r, c)
        if number is not None:
            prices.append(_price_text(number, multiplier))
            any_price = True
            continue
        prices.append("")
    if not any_price:
        return [], item
    return [item, customer_text(desc, multiplier), *prices], item


def _heading_ok(text: str) -> bool:
    if not text or len(text) > 48:
        return False
    if re.search(r"\b(?:only|available|later|please|note|will)\b", text, re.I):
        return False
    return True


def _master_heading(text: str) -> str:
    raw = _flat(text)
    if _heading_ok(raw):
        return raw
    short = re.split(
        r"\b(?:only|available|later|please|note|will)\b",
        raw,
        maxsplit=1,
        flags=re.I,
    )[0].strip(" .,-")
    if short and short != raw and _heading_ok(short):
        return short
    return ""


def _parse_star_master_rest(
    master: dict,
    table: _Table,
    multiplier: float,
    seen: set[str],
    standards: set[Decimal],
    catalog: dict,
) -> None:
    values = master["values"]
    formulas = master["formulas"]
    section = ""
    opened = False
    for r, row in enumerate(values):
        code = _as_text(_at(row, 0))
        desc = _as_text(_at(row, 1))
        standard = _number_at(values, r, 2)
        if not code and desc and standard is None:
            heading = _master_heading(desc)
            if heading:
                section = heading
                opened = False
            continue
        if not code or code.casefold() in seen or standard is None:
            continue
        if _is_item_header(code):
            continue
        # Feature blurbs repeat a table that the visible sheet already priced.
        if re.match(r"includes\b", desc, re.I) and standard in standards:
            seen.add(code.casefold())
            continue
        # Same accessory filed under the other series.
        if "comfort" in section.casefold() and re.match(r"classic\b", desc, re.I):
            seen.add(code.casefold())
            continue
        premium = _follow_stored(values, formulas, r, 3)
        premium_text = premium if isinstance(premium, _PercentAdd) else None
        if not opened:
            table.set_section(section or "More items")
            labels = ["Item", "Description", "Standard colors"]
            if premium_text is not None:
                labels.append("Premium woodgrain colors")
            table.set_header(labels)
            opened = True
        cells = [code, customer_text(desc, multiplier), _price_text(standard, multiplier)]
        if premium_text is not None:
            cells.append(_price_text(premium_text, multiplier))
        elif isinstance(premium, Decimal):
            # A stored premium amount is its own price. A formula is not.
            cells.append(_price_text(premium, multiplier))
        table.add(cells)
        _remember_star(code, seen, standards, catalog)


def _component_amount(values, formulas, r: int, c: int, depth: int = 0) -> Decimal | None:
    """Same-row stored amount. Does not price one wood from another."""
    if depth > 4:
        return None
    formula = _cell(formulas, r, c)
    if not (isinstance(formula, str) and formula.startswith("=")):
        return _number_at(values, r, c)
    compact = formula.replace(" ", "")
    mult = _MULT_REF_RE.match(compact)
    if mult:
        return _component_amount(values, formulas, int(mult.group(2)) - 1, _col_index(mult.group(1)), depth + 1)
    product = _PRODUCT_RE.match(compact)
    if product:
        left = _number_at(values, int(product.group(2)) - 1, _col_index(product.group(1)))
        right = _number_at(values, int(product.group(4)) - 1, _col_index(product.group(3)))
        if left is None or right is None:
            return None
        # The factor is the small one. Both belong to this row, not another wood.
        if abs(left) <= 10 and abs(right) > 10:
            return right * left
        if abs(right) <= 10 and abs(left) > 10:
            return left * right
        return None
    factored = _SUM_FACTOR_RE.match(compact)
    if factored:
        total = _sum_stored(values, formulas, r, _col_index(factored.group(1)), _col_index(factored.group(3)))
        if total is None:
            return None
        return total * _decimal(factored.group(4))
    summed = _SUM_IF_RE.match(compact) or _SUM_RE.match(compact)
    if summed:
        return _sum_components(
            values,
            formulas,
            r,
            _col_index(summed.group(1)),
            _col_index(summed.group(3)),
            depth + 1,
        )
    added = _PLUS_RE.match(compact)
    if added:
        src_c = _col_index(added.group(1))
        # Same column plus a constant. Another column would be another wood.
        if src_c != c:
            return None
        base = _number_at(values, int(added.group(2)) - 1, src_c)
        if base is None:
            return None
        return base + _decimal(added.group(3))
    return None


def _sum_stored(values, formulas, r: int, c1: int, c2: int) -> Decimal | None:
    total = Decimal("0")
    any_amount = False
    for c in range(c1, c2 + 1):
        if isinstance(_cell(formulas, r, c), str):
            continue
        number = _number_at(values, r, c)
        if number is None:
            continue
        total += number
        any_amount = True
    return total if any_amount else None


def _sum_components(values, formulas, r: int, c1: int, c2: int, depth: int) -> Decimal | None:
    total = Decimal("0")
    any_amount = False
    for c in range(c1, c2 + 1):
        part = _component_amount(values, formulas, r, c, depth)
        if part is None:
            continue
        total += part
        any_amount = True
    return total if any_amount else None


def _parse_stone(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    table = _Table()
    skip = {
        "multiplier",
        "cover",
        "table of contents",
        "revision list",
        "notes",
        "base series",
        "comparison",
        "macro1",
    }
    for name, sheet in book.items():
        if name.casefold() in skip:
            continue
        _parse_stone_sheet(name, sheet, table, multiplier)
    return table.out


def _parse_stone_sheet(name: str, sheet: dict, table: _Table, multiplier: float) -> None:
    values = sheet["values"]
    formulas = sheet["formulas"]
    header_at = None
    for r, row in enumerate(values):
        if any(_is_item_header(cell) for cell in row):
            header_at = r
            break
    if header_at is None:
        return
    for r in range(header_at):
        _stone_addon_row(values, formulas, r, table, multiplier, name)
    header_row = values[header_at]
    price_cols = _stone_price_columns(values, formulas, header_at)
    if not price_cols:
        return
    item_i = next(i for i, cell in enumerate(header_row) if _is_item_header(cell))
    desc_i = next((i for i, cell in enumerate(header_row) if _is_desc_header(cell)), None)
    dim_i = next((i for i, cell in enumerate(header_row) if _letters(cell) in {"dimensions", "dimension", "size"}), None)
    labels = ["Item", "Description"]
    if dim_i is not None:
        labels.append("Dimensions")
    price_labels = [label for _c, label in price_cols]
    labels.extend(price_labels)
    section = name
    table.set_section(section)
    table.set_header(labels)
    renamed_headers = _stone_preface_notes(
        values, formulas, header_at, price_cols, price_labels, table, multiplier
    )
    lead = 2 + (1 if dim_i is not None else 0)
    priced = False
    for r in range(header_at + 1, len(values)):
        row = values[r]
        if any(_is_item_header(cell) for cell in row):
            continue
        amounts = [_component_amount(values, formulas, r, c) for c, _label in price_cols]
        if not priced and not any(amount is not None for amount in amounts):
            renamed = _stone_finish_labels(row, price_cols)
            if renamed:
                price_labels = renamed
                labels = labels[:lead] + price_labels
                table.set_header(labels)
                continue
        if any(amount is not None for amount in amounts):
            item = _as_text(_at(row, item_i))
            desc = _as_text(_at(row, desc_i)) if desc_i is not None else ""
            if not item and not desc:
                continue
            cells = [item, customer_text(desc, multiplier)]
            if dim_i is not None:
                cells.append(customer_text(_as_text(_at(row, dim_i)), multiplier))
            cells.extend(_price_text(amount, multiplier) if amount is not None else "" for amount in amounts)
            table.add(cells)
            priced = True
            continue
        text = _as_text(_at(row, 0)) or _as_text(_at(row, 1))
        if text and not _banner(text) and not _is_item_header(text):
            # An unpriced code is not a collection title for the rows under it.
            if _CODE_RE.fullmatch(text) and " " not in text:
                continue
            # A finish row that renames the columns leaves the lines under the
            # grid with no prices. Those are notes. Every other short line
            # still names the next grid.
            if len(text) <= 60 and not (
                renamed_headers
                and not _stone_price_follows(values, formulas, r + 1, price_cols)
            ):
                shown = customer_text(text, multiplier)
                if shown:
                    section = f"{name} · {shown}"
                    table.set_section(section)
                    table.set_header(labels)
            elif len(text) <= 60:
                table.open = False
                cleaned = customer_text(text, multiplier)
                if cleaned and cleaned.casefold() not in table.seen:
                    table.seen.add(cleaned.casefold())
                    table.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
            else:
                table.note(text, multiplier)


def _stone_price_follows(values, formulas, start: int, price_cols: list[tuple[int, str]]) -> bool:
    for r in range(start, len(values)):
        if any(
            _component_amount(values, formulas, r, c) is not None for c, _label in price_cols
        ):
            return True
    return False


def _stone_preface_notes(
    values,
    formulas,
    header_at: int,
    price_cols: list[tuple[int, str]],
    price_labels: list[str],
    table: _Table,
    multiplier: float,
) -> bool:
    """Notes and a wood header that a finish row would otherwise leave blank.

    Only when a later row renames the price columns. Other sheets keep their
    column titles and do not gain a preface.
    """
    relabel: list[str] | None = None
    for r in range(header_at + 1, len(values)):
        if any(
            _component_amount(values, formulas, r, c) is not None for c, _label in price_cols
        ):
            break
        renamed = _stone_finish_labels(values[r], price_cols)
        if renamed:
            relabel = renamed
            break
    if relabel is None:
        return False
    table.open = False
    for r in range(header_at):
        text = _as_text(_at(values[r], 0))
        if not text or text == text.upper():
            continue
        table.note(text, multiplier)
    seen: set[str] = set()
    for old, new in zip(price_labels, relabel):
        if not old or old == new or _letters(old) == "price":
            continue
        key = old.casefold()
        if key in seen:
            continue
        seen.add(key)
        table.note(old, multiplier)
    return True


def _stone_price_columns(values, formulas, header_at: int) -> list[tuple[int, str]]:
    found: list[tuple[int, str]] = []
    width = max(len(row) for row in values)
    for c in range(width):
        used = False
        for r in range(header_at + 1, len(values)):
            formula = _cell(formulas, r, c)
            if isinstance(formula, str) and _MULT_REF_RE.match(formula.replace(" ", "")):
                used = True
                break
        if not used:
            continue
        if not any(_component_amount(values, formulas, r, c) is not None for r in range(header_at + 1, len(values))):
            continue
        label = _header_label(_cell(values, header_at, c)) or "Price"
        if _letters(label) in {"cost", "quotedcost", "top", "base"}:
            continue
        found.append((c, label))
    return found


def _stone_finish_labels(row: list, price_cols: list[tuple[int, str]]) -> list[str] | None:
    """A subheader row can name finishes the item-header row left blank."""
    if _as_text(_at(row, 0)):
        return None
    labels: list[str] = []
    named = 0
    for c, current in price_cols:
        text = _header_label(_at(row, c))
        if (
            text
            and len(text) <= 32
            and not re.search(r"\b(?:height|price|seat|same)\b", text, re.I)
            and _letters(text) not in {"price", "cost", "item", "description"}
        ):
            labels.append(text)
            named += 1
        else:
            labels.append(current)
    if named == 0:
        return None
    return labels


def _stone_addon_row(values, formulas, r: int, table: _Table, multiplier: float, sheet: str) -> None:
    """A label beside a stored add amount above the grid. Not a wood column."""
    row = values[r]
    for c, cell in enumerate(row):
        label = _as_text(cell)
        if not label or _is_number(cell):
            continue
        if not re.search(r"seat|add|upcharge|leather|fabric", label, re.I):
            continue
        for dc in (1, 2):
            number = _number_at(values, r, c + dc)
            formula = _cell(formulas, r, c + dc)
            if number is None or isinstance(formula, str):
                continue
            if abs(number) > 5000 or (2015 <= number <= 2035 and number == int(number)):
                continue
            table.set_section(sheet)
            table.set_header(["Item", "Description", "Price"])
            table.add(["", customer_text(label, multiplier), _price_text(number, multiplier)])
            return


def _parse_stoney(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    table = _Table()
    options = _sheet_named(book, "Options")
    if options is not None:
        table.set_section("Options")
        for row in options[1]["values"]:
            text = " ".join(_as_text(cell) for cell in row if _as_text(cell))
            if text:
                table.note(text, multiplier)
    for name, sheet in book.items():
        if name.casefold() in {"markup", "options"}:
            continue
        _parse_stoney_sheet(name, sheet, table, multiplier)
    return table.out


def _parse_stoney_sheet(name: str, sheet: dict, table: _Table, multiplier: float) -> None:
    values = sheet["values"]
    formulas = sheet["formulas"]
    if not values:
        return
    group = _stoney_finished_start(values)
    header_at = None
    for r, row in enumerate(values[:8]):
        if any(_is_item_header(cell) for cell in row):
            header_at = r
            break
    if header_at is None or group is None:
        return
    header = values[header_at]
    price_cols: list[tuple[int, str]] = []
    for c in range(group, len(header)):
        label = _flat(_at(header, c))
        formula = _cell(formulas, header_at + 1, c) if header_at + 1 < len(formulas) else None
        # Stored finished columns sit beside a markup round. The round is not a price.
        if isinstance(formula, str) and "Markup!" in formula:
            continue
        if not label or _is_unfinished_label(label):
            continue
        # A stored column's header is duplicated onto the formula column. Keep
        # the column whose data cells are numbers.
        if _stoney_column_is_formula(formulas, header_at, c):
            continue
        price_cols.append((c, _header_label(label)))
    if not price_cols:
        return
    item_i = next(i for i, cell in enumerate(header) if _is_item_header(cell))
    desc_i = next((i for i, cell in enumerate(header) if _is_desc_header(cell)), 1)
    dim_i = next((i for i, cell in enumerate(header) if _letters(cell).startswith("dimension")), None)
    labels = ["Item", "Description"]
    if dim_i is not None:
        labels.append("Dimensions")
    labels.extend(label for _c, label in price_cols)
    title = _as_text(_cell(values, 0, 0)) or name
    section = title
    table.set_section(section)
    table.set_header(labels)
    for r in range(header_at + 1, len(values)):
        amounts = []
        any_price = False
        for c, _label in price_cols:
            if isinstance(_cell(formulas, r, c), str):
                amounts.append(None)
                continue
            number = _number_at(values, r, c)
            amounts.append(number)
            any_price = any_price or number is not None
        if any_price:
            item = _as_text(_cell(values, r, item_i))
            desc = customer_text(_as_text(_cell(values, r, desc_i)), multiplier)
            cells = [item, desc]
            if dim_i is not None:
                cells.append(customer_text(_as_text(_cell(values, r, dim_i)), multiplier))
            cells.extend(_price_text(amount, multiplier) if amount is not None else "" for amount in amounts)
            table.add(cells)
            continue
        text = _as_text(_cell(values, r, 0)) or _as_text(_cell(values, r, 1))
        if text and not _banner(text) and not _is_item_header(text):
            if len(text) <= 48:
                section = f"{title} · {text}"
                table.set_section(section)
                table.set_header(labels)
            else:
                table.note(text, multiplier)


def _stoney_finished_start(values: list[list]) -> int | None:
    for row in values[:3]:
        for c, cell in enumerate(row):
            if _letters(cell) == "finished":
                return c
    return None


def _stoney_column_is_formula(formulas, header_at: int, c: int) -> bool:
    for r in range(header_at + 1, min(header_at + 8, len(formulas))):
        formula = _cell(formulas, r, c)
        if isinstance(formula, str) and "Markup!" in formula:
            return True
    return False


def _percent_text(amount: Decimal, label: str) -> str:
    pct = int((amount * Decimal("100")).to_integral_value(rounding=ROUND_HALF_UP))
    if pct == 0:
        return ""
    # The vendor writes Subtract beside the percent. That is a reduction.
    if re.search(r"\bsubtract\b", label, re.I):
        return f"Less {abs(pct)}%"
    if pct < 0:
        return f"Deduct {abs(pct)}%"
    if re.search(r"\badd\b", label, re.I):
        return f"Add {pct}%"
    return f"{pct}%"


def _row_says_subtract(row: list) -> bool:
    return any(re.search(r"\bsubtract\b", _as_text(cell), re.I) for cell in row)


def _parse_sunrise(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    wholesale = _sheet_named(book, "Wholesale")
    if wholesale is None:
        retail = _sheet_named(book, "Retail")
        if retail is None:
            return []
        return _parse_sunrise_sheet(retail[1], multiplier, retail_sheet=True)
    return _parse_sunrise_sheet(wholesale[1], multiplier, retail_sheet=False)


# Four columns so this block is not treated as a narrow table and pushed
# onto the next page, which left the first page almost empty.
_SUNRISE_OPTIONS = ["Item", "Description", "Price", ""]
# Owner wording. The day guard allow-lists these two strings and no other "cost".
SUNRISE_FINISH_HEADER = "Finishing cost"
SUNRISE_OF_FINISHING_COST = "of finishing cost"


def _sunrise_open_options(table: _Table) -> None:
    if table.section != "Options":
        table.set_section("Options")
    if table.header != _SUNRISE_OPTIONS:
        table.set_header(_SUNRISE_OPTIONS)


def _sunrise_option_label(table: _Table, title: str) -> None:
    """Keep option groups in one table so a short first page is not left blank."""
    _sunrise_open_options(table)
    title = re.sub(r"\s+", " ", title).strip(" :")
    if not title or title.casefold() == "options":
        return
    if not table.open and table.header:
        table.out.append(ProcessedRow(RowKind.WIDE, list(table.header)))
        table.open = True
    if table.open:
        table.out.append(ProcessedRow(RowKind.WIDE, [title, "", "", ""]))


def _parse_sunrise_sheet(sheet: dict, multiplier: float, *, retail_sheet: bool) -> list[ProcessedRow]:
    values = sheet["values"]
    formulas = sheet["formulas"]
    formats = sheet["formats"]
    table = _Table()
    in_options = False
    option_header = False
    skip_example = False
    woods = "Finished"
    section = ""
    product_header = False
    for r, row in enumerate(values):
        label = _as_text(_at(row, 0)) or _as_text(_at(row, 2))
        if skip_example:
            if re.match(r"options$", _as_text(_at(row, 0)), re.I) or re.search(
                r"collection$|storage units$", label, re.I
            ):
                skip_example = False
            else:
                continue
        if re.search(r"finish options", label, re.I):
            in_options = True
            option_header = True
            _sunrise_option_label(table, "Finish options")
            continue
        if re.match(r"options$", _as_text(_at(row, 0)), re.I):
            in_options = False
            option_header = True
            _sunrise_option_label(table, "Options")
            continue
        if re.search(
            r"estimated finish|example:|pricing structure|printed copy|excel spreadsheet",
            label,
            re.I,
        ):
            in_options = False
            skip_example = True
            continue
        if _is_item_header(_at(row, 0)) or re.search(r"collection$|storage units$", label, re.I):
            in_options = False
        if in_options:
            opt = _as_text(_at(row, 2))
            number = _number_at(values, r, 7)
            fmt = _cell(formats, r, 7) or ""
            if opt and number is not None and "%" in str(fmt):
                _sunrise_open_options(table)
                option_header = True
                pct_label = f"Subtract {opt}" if _row_says_subtract(row) else opt
                shown = _percent_text(number, pct_label)
                if shown and shown[0].isdigit():
                    shown = f"Add {shown}"
                if shown:
                    shown = f"{shown} {SUNRISE_OF_FINISHING_COST}"
                    table.add(["", customer_text(opt, multiplier), shown, ""])
            continue
        if re.search(r"collection$|storage units$", label, re.I):
            section = label
            product_header = False
            woods = _sunrise_woods(values, r) or woods
            table.set_section(section)
            continue
        wood_here = _sunrise_woods(values, r)
        if wood_here:
            woods = wood_here
            continue
        if _is_item_header(_at(row, 0)):
            product_header = True
            table.set_section(section or "Price list")
            table.set_header(_sunrise_product_header(woods))
            continue
        if _sunrise_product_row(values, formulas, r):
            if not product_header:
                table.set_section(section or "Price list")
                table.set_header(_sunrise_product_header(woods))
                product_header = True
            finished = _sunrise_finished(values, formulas, r)
            if finished is None:
                continue
            item = _as_text(_at(row, 0))
            desc = customer_text(_as_text(_at(row, 1)), multiplier)
            dims = customer_text(_as_text(_at(row, 6)), multiplier)
            finish = _number_at(values, r, 8)
            table.add(
                [
                    item,
                    desc,
                    dims,
                    _price_text(finished, multiplier),
                    _price_text(finish, multiplier) if finish is not None else "",
                ]
            )
            continue
        # Standalone option amount in column F, outside the worked examples.
        if section == "" or re.search(r"option", _as_text(_at(row, 0)) + _as_text(_at(row, 2)), re.I):
            pass
        option_label = _as_text(_at(row, 0)) or _as_text(_at(row, 2))
        number = _number_at(values, r, 5)
        fmt = str(_cell(formats, r, 5) or "")
        if (
            option_label
            and number is not None
            and not isinstance(_cell(formulas, r, 5), str)
            and not re.search(r"example|estimated finish|markup", option_label, re.I)
            and r < _first_collection_row(values)
        ):
            if not option_header or table.header != _SUNRISE_OPTIONS:
                _sunrise_open_options(table)
                option_header = True
            if "%" in fmt:
                pct_label = (
                    f"Subtract {option_label}" if _row_says_subtract(row) else option_label
                )
                shown = _percent_text(number, pct_label)
            else:
                shown = _price_text(number, multiplier)
            if shown:
                table.add(["", customer_text(option_label, multiplier), shown, ""])
            continue
        raw_price = _as_text(_cell(values, r, 5))
        if option_label and _is_no_charge(raw_price) and r < _first_collection_row(values):
            if not option_header or table.header != _SUNRISE_OPTIONS:
                _sunrise_open_options(table)
                option_header = True
            table.add(["", customer_text(option_label, multiplier), "$0", ""])
            continue
        if (
            option_label
            and r < _first_collection_row(values)
            and len(option_label) <= 48
            and not re.search(r"\d", option_label)
            and re.search(r"\boptions?\b", option_label, re.I)
        ):
            shown = customer_text(option_label, multiplier)
            if shown:
                _sunrise_option_label(table, shown)
            continue
        if label and not _banner(label) and not label.startswith("#"):
            if re.search(r"storage (?:footboard|bed) option", label, re.I):
                table.note(label, multiplier)
                continue
            if re.search(r"same price as", label, re.I):
                table.note(label, multiplier)
                for c in range(1, len(row)):
                    extra = _as_text(_at(row, c))
                    if extra and re.search(r"\d+\s*%", extra):
                        table.note(extra, multiplier)
                continue
            if not re.search(r"days available|delivering the best", label, re.I):
                table.note(label, multiplier)
    if retail_sheet:
        return table.out
    return table.out


def _first_collection_row(values: list[list]) -> int:
    for r, row in enumerate(values):
        if re.search(r"collection$|storage units$", _as_text(_at(row, 0)), re.I):
            return r
    return len(values)


def _sunrise_product_header(woods: str) -> list[str]:
    return ["Item", "Description", "Dimensions", _header_label(woods), SUNRISE_FINISH_HEADER]


def _sunrise_woods(values, r: int) -> str:
    text = _flat(_cell(values, r, 7))
    finish = _letters(_cell(values, r, 8))
    if text and "finishingcost" in finish:
        return text
    return ""


def _sunrise_product_row(values, formulas, r: int) -> bool:
    if _number_at(values, r, 7) is None:
        return False
    formula = _cell(formulas, r, 9)
    if not (isinstance(formula, str) and re.match(r"^=H\d+\+I\d+$", formula.replace(" ", ""), re.I)):
        return False
    item = _as_text(_cell(values, r, 0))
    return bool(item) and not _is_item_header(item)


def _sunrise_finished(values, formulas, r: int) -> Decimal | None:
    """That row's wood amount plus that row's finishing cost. Not another wood."""
    wood = _number_at(values, r, 7)
    finish = _number_at(values, r, 8)
    if isinstance(_cell(formulas, r, 7), str) or isinstance(_cell(formulas, r, 8), str):
        return None
    if wood is None:
        return None
    if finish is None:
        return None
    return wood + finish


def _parse_file(path: Path, builder_name: str, multiplier: float) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "spring valley woodshop":
        return _parse_spring(path, multiplier)
    if key == "star tech poly":
        return _parse_star(path, multiplier)
    if key == "stone river furniture":
        return _parse_stone(path, multiplier)
    if key == "stoney acres furniture":
        return _parse_stoney(path, multiplier)
    if key == "sunrise cabinets":
        return _parse_sunrise(path, multiplier)
    return []


def _keep_headings_with_tables(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Keep collection titles with their grids.

    A section is emitted immediately before its table, and the shared PDF
    builder holds that title through the page break. A note after a grid is
    prose, so it is not a heading left alone at the bottom of a page.
    Notes that sit in front of the next grid stay as the table intro.
    """
    out: list[ProcessedRow] = []
    for row in rows:
        if row.kind in (RowKind.SUBHEAD, RowKind.PROSE) and row.cells:
            prev = next((item for item in reversed(out) if item.kind != RowKind.BLANK), None)
            if prev is not None and prev.kind == RowKind.WIDE:
                out.append(ProcessedRow(RowKind.PROSE, list(row.cells)))
                continue
        out.append(row)
    return out


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261209_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261209 handler for {builder_name}"])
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
    all_rows = _keep_headings_with_tables(all_rows)
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)
