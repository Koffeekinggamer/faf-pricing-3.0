"""Day-pack (2026-12-08) Viztech parse rules.

Siesta Outdoors, Signature Designs, Signature Woodworks, Southedge Furniture,
and Spotts Road Woodworks LLC. Day-specific parsing lives here so the shared
engine stays a dispatch hook.

Finished prices only. Retail is ceil(finished x multiplier) with Decimal.
One wood or finish is never priced from another column. A formula is not
evaluated: the stored amount is the price, and a missing cache is left blank.
When a list is already retail, the multiplier is not applied.

Basis for this pack:
- Siesta Outdoors: the sheet is a Wholesale Pricelist. Markup D10 is 0.
  The right-hand columns are the stored amounts. The left-hand columns add
  that markup and are not a second copy.
- Signature Designs: the hidden sheet is an unfinished wholesale list and
  both markup boxes are 0. Finished wholesale is that wood's own unfinished
  amount plus that row's finishing cost, then one ceil. The visible sheet
  only rounds those wholesale amounts by the markup box.
- Signature Woodworks: the markup cell is 1, so the finished amounts on the
  price-list sheet are the price. The markup sheet is not published.
- Southedge Furniture: the price list is titled Wholesale, and the unfinished
  and finished markup boxes are both 1. Finished columns are the price.
  Unfinished columns are dropped. Each wood is its own stored amount.
- Spotts Road Woodworks LLC: the sheet is titled Wholesale Price List.
  Unfinished columns are dropped. Stained, poly, painted, and powder-coated
  amounts are each their own price.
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
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import (
    ViztechBuildResult,
    section_title_from_path,
)

try:
    import xlrd
except ImportError:  # pragma: no cover
    xlrd = None

DAY20261208_PROFILE_BUILDERS = frozenset(
    {
        "Siesta Outdoors",
        "Signature Designs",
        "Signature Woodworks",
        "Southedge Furniture",
        "Spotts Road Woodworks LLC",
    }
)

BASIS_NOTES = {
    "Siesta Outdoors": (
        "Wholesale Pricelist. Markup is 0. The right-hand columns are the "
        "stored amounts for each poly group. The left-hand columns add that "
        "markup and are not published."
    ),
    "Signature Designs": (
        "Hidden sheet is an unfinished wholesale list. Furniture and finishing "
        "markup boxes are both 0, so the visible sheet is not a retail price. "
        "Finished wholesale is that wood plus that row's finishing cost."
    ),
    "Signature Woodworks": (
        "Markup cell is 1, so the finished amounts on the price-list sheet "
        "are the price. The sheet that applies markup is not published. Each "
        "wood group is its own stored amount."
    ),
    "Southedge Furniture": (
        "Titled Wholesale Price List. Unfinished and finished markup boxes "
        "are both 1. Finished columns are published. Unfinished columns are "
        "dropped. Woods are not factored from each other."
    ),
    "Spotts Road Woodworks LLC": (
        "Titled Wholesale Price List. Unfinished columns are dropped. Stained "
        "pine, poly, painted, and powder-coated amounts are separate prices."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_ONE = Decimal("1")
_FACTOR_DUST = Decimal("0.0000001")
_PRICE_LIST_LINE_RE = re.compile(
    r"price\s*list|prices?\s+effective|table\s+of\s+contents",
    re.I,
)
_PRODUCT_SLOT_RE = re.compile(
    r"\b(?:beds?|dressers?|mirrors?|chests?|nightstands?|sets?)\b",
    re.I,
)
_OPTION_RE = re.compile(r"\b(?:add|option)\b", re.I)
_WOOD_RE = re.compile(
    r"\b(?:oak|maple|cherry|hickory|walnut|elm|qswo|q\.?\s*s\.?\s*w\.?\s*o)\b",
    re.I,
)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261208_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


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


def _factor_is_one(factor: Decimal) -> bool:
    return abs(factor - _ONE) <= _FACTOR_DUST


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
    return re.sub(r"\s+", " ", _as_text(value).replace(",", ", ")).strip(" ,")


def _wrap_price_header(label: str) -> str:
    """Break a hyphenated header token the price column cannot hold.

    Shared layout stacks a header on spaces and sizes the column from the
    first line, then draws the header in bold. ``Rough-sawn`` stays one word
    and paints over the next header. A break after the hyphen wraps it.
    """
    words: list[str] = []
    changed = False
    for word in label.split():
        if "-" in word and len(word) >= 9:
            head, tail = word.split("-", 1)
            if head and tail:
                words.append(f"{head}-")
                words.append(tail)
                changed = True
                continue
        words.append(word)
    if not changed:
        return label
    return " ".join(words)


def _letters(value: object) -> str:
    return re.sub(r"[^a-z]", "", _as_text(value).casefold())


def _is_unfinished_label(value: object) -> bool:
    return "unfinished" in _letters(value)


def _is_item_header(value: object) -> bool:
    token = _letters(value)
    return token in {"item", "itemno", "itemnumber", "model", "code", "sku"} or token.startswith(
        "item"
    )


def _is_desc_header(value: object) -> bool:
    token = _letters(value)
    return token in {"description", "descrpition", "name", "desc"}


def _is_attr_header(value: object) -> bool:
    token = _letters(value)
    return token in {"dimensions", "dimension", "folds", "foldsto", "size"} or token.startswith(
        "fold"
    )


def _is_finish_cost_header(value: object) -> bool:
    if _is_unfinished_label(value):
        return False
    return bool(re.search(r"finish", _as_text(value), re.I))


def _blankish(value: object) -> bool:
    token = _as_text(value).casefold().strip(" .")
    return token in {"", "n/a", "na", "-", "—", "–"}


_DISCLAIMER_RE = re.compile(
    r"subject\s+to\s+change|without\s+notice",
    re.I,
)


def _banner(text: str) -> bool:
    raw = _as_text(text)
    if not raw or _PRICE_LIST_LINE_RE.search(raw) or _DISCLAIMER_RE.search(raw):
        return True
    token = re.sub(r"[^a-z]+", " ", raw.casefold()).strip()
    if token in {
        "finished",
        "unfinished",
        "finished prices",
        "unfinished prices",
        "finished unfinished",
        "finished and unfinished",
        "prices",
        "wholesale",
        "retail",
    }:
        return True
    if re.fullmatch(r"finished\s*(?:&|and)?\s*unfinished", token):
        return True
    return False


def _stored_amount(value: object, formula: object) -> Decimal | None:
    """Published amount. A formula is never evaluated."""
    if isinstance(formula, str) and formula.startswith("="):
        if _positive(value):
            return _decimal(value)
        return None
    if _positive(value):
        return _decimal(value)
    return None


def _percent_addon(amount: Decimal) -> str | None:
    if amount <= 0 or amount >= _ONE:
        return None
    pct = (amount * Decimal("100")).to_integral_value(rounding=ROUND_HALF_UP)
    return f"Add {int(pct)}%"


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    raw = re.sub(r"\s+", " ", raw).strip()
    # Spreadsheet emphasis marks, not wording. A single asterisk on a deduct stays.
    raw = raw.replace("**", "")
    raw = re.sub(r"\s{2,}", " ", raw).strip()
    if not raw or _banner(raw) or _DISCLAIMER_RE.search(raw):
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
        or re.search(r"\b(?:viztech|password|https?://|www\.|markup|mark-up)\b", cleaned, re.I)
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|invoice|\bfax\b|\bcontact\b", cleaned, re.I):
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
    if len(text) <= 80 and "$" not in text:
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


class _Table:
    def __init__(self) -> None:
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
        if not any(cell.startswith("$") or cell.startswith("Add ") for cell in cells):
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
            name.casefold() for name in DAY20261208_PROFILE_BUILDERS
        }:
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        self.seen.add(key)
        self.open = False
        self.out.append(_subhead_or_prose(cleaned))

    def heading(self, text: str, multiplier: float) -> None:
        """A table title. Repeated titles stay, so each grid keeps its own."""
        cleaned = customer_text(text, multiplier)
        if not cleaned:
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


def _printed_dates(text: str) -> list[date]:
    """Effective phrases only. A bare catalog year is not a day."""
    found: list[date] = []
    if re.fullmatch(r"\s*20\d{2}\s*", text or ""):
        return found
    parsed = _price_list_date.parse_price_list_phrase(text)
    if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", text or ""):
        # parse_price_list_phrase returns Jan 1 for a cell that is only a year.
        if not re.fullmatch(r"\s*20\d{2}\s*", (text or "").strip()):
            found.append(parsed)
    return found


def infer_for_viztech_files(files: list[Path]) -> date | None:
    """Newest filename stamp or printed effective date.

    ``_1126`` is November 1, 2026. ``_101926`` is October 19, 2026, and that
    eight-digit stamp is not also read as a month stamp. A bare ``2026`` in
    the filename or title is not a day. A datetime sitting on a contact row
    is not a list date.
    """
    found: list[date] = []
    for path in files:
        stamped = _mmddyyyy_suffix(path) or _mmddyy_suffix(path)
        if stamped is not None:
            found.append(stamped)
        elif _mmddyyyy_suffix(path) is None and _mmddyy_suffix(path) is None:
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
            for r in range(1, max_r + 1):
                frow: list = []
                vrow: list = []
                for c in range(1, max_c + 1):
                    raw = wf.cell(r, c).value
                    cached = wv.cell(r, c).value
                    if isinstance(raw, str) and raw.startswith("="):
                        frow.append(raw)
                        vrow.append(cached)
                    else:
                        frow.append(None)
                        vrow.append(raw if raw is not None else cached)
                formulas.append(frow)
                values.append(vrow)
            out[name] = {"values": values, "formulas": formulas}
    finally:
        formulas_wb.close()
        values_wb.close()
    return out


def _load_xls(path: Path) -> dict[str, dict]:
    if xlrd is None:
        raise RuntimeError("xlrd required for .xls")
    book = xlrd.open_workbook(str(path))
    out: dict[str, dict] = {}
    for index, name in enumerate(book.sheet_names()):
        sheet = book.sheet_by_index(index)
        values: list[list] = []
        formulas: list[list] = []
        for r in range(sheet.nrows):
            vrow: list = []
            for c in range(sheet.ncols):
                kind = sheet.cell_type(r, c)
                if kind in (0, 6):
                    vrow.append(None)
                    continue
                if kind == 3:
                    vrow.append(xlrd.xldate_as_datetime(sheet.cell_value(r, c), book.datemode))
                    continue
                value = sheet.cell_value(r, c)
                if kind == 2 and isinstance(value, float) and value == int(value):
                    value = int(value)
                vrow.append(value)
            values.append(vrow)
            formulas.append([None] * len(vrow))
        out[name] = {"values": values, "formulas": formulas}
    return out


def _load(path: Path) -> dict[str, dict]:
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return _load_xlsx(path)
    if path.suffix.lower() == ".xls":
        return _load_xls(path)
    raise ValueError(f"Unsupported workbook: {path}")


def _iter_text(book: dict[str, dict]):
    for sheet in book.values():
        for row in sheet["values"]:
            for cell in row:
                text = _as_text(cell)
                if text:
                    yield text


def _markup_factor(rows: list[list]) -> Decimal | None:
    """Number sitting on the markup label, or the first small markup-column number."""
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            if _letters(cell) != "markup":
                continue
            for dr, dc in ((1, 0), (0, 1), (2, 0)):
                nr, nc = r + dr, c + dc
                if nr < 0 or nr >= len(rows) or nc < 0 or nc >= len(rows[nr]):
                    continue
                value = rows[nr][nc]
                if _is_number(value) and Decimal(str(value)) <= 10:
                    return _decimal(value)
    for c in range(max((len(row) for row in rows), default=0)):
        labels: list[str] = []
        number = None
        for row in rows:
            cell = row[c] if c < len(row) else None
            if isinstance(cell, str) and cell.strip():
                labels.append(cell.strip().casefold())
            elif number is None and _is_number(cell) and Decimal(str(cell)) <= 5:
                number = _decimal(cell)
        if number is not None and any(label == "markup" for label in labels):
            return number
    return None


def _sheet_named(book: dict[str, dict], *needles: str) -> tuple[str, dict] | None:
    folded = {name.casefold(): name for name in book}
    for needle in needles:
        if needle.casefold() in folded:
            name = folded[needle.casefold()]
            return name, book[name]
    return None


def _price_sheet(book: dict[str, dict]) -> tuple[str, dict] | None:
    chosen = None
    for name, sheet in book.items():
        if "markup" in name.casefold():
            continue
        chosen = (name, sheet)
        if re.search(r"price\s*list", name, re.I):
            return name, sheet
    return chosen


def _cell(rows: list[list], r: int, c: int):
    if r < 0 or c < 0 or r >= len(rows) or c >= len(rows[r]):
        return None
    return rows[r][c]


def _at(row: list, index: int):
    if index < 0 or index >= len(row):
        return None
    return row[index]


def _formula(formulas: list[list] | None, r: int, c: int):
    if not formulas or r >= len(formulas) or c >= len(formulas[r]):
        return None
    return formulas[r][c]


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    book = _load(path)
    blob = "\n".join(_iter_text(book))
    has_wholesale = bool(re.search(r"wholesale", blob, re.I))
    has_retail = bool(re.search(r"\bretail\b", blob, re.I))
    if key == "siesta outdoors":
        if has_wholesale:
            return "wholesale"
        if has_retail:
            return "retail"
        return "unknown"
    if key == "signature designs":
        wholesale = _sheet_named(book, "wholesale")
        if wholesale is not None and any(
            re.search(r"wholesale", _as_text(cell), re.I)
            for row in wholesale[1]["values"]
            for cell in row
        ):
            return "wholesale"
        if has_retail and not has_wholesale:
            return "retail"
        return "unknown"
    if key == "signature woodworks":
        price = _price_sheet(book)
        price_blob = ""
        if price is not None:
            price_blob = "\n".join(_as_text(cell) for row in price[1]["values"] for cell in row)
        if re.search(r"\bretail\b", price_blob, re.I) and not re.search(
            r"wholesale", price_blob, re.I
        ):
            return "retail"
        markup = _sheet_named(book, "2026 price list with markup")
        if markup is None:
            for name, sheet in book.items():
                if "markup" in name.casefold():
                    markup = (name, sheet)
                    break
        factor = _markup_factor(markup[1]["values"]) if markup is not None else None
        if factor is not None and _factor_is_one(factor):
            return "wholesale"
        if factor is not None and price is not None:
            return "wholesale"
        return "unknown"
    if key == "southedge furniture":
        price = _price_sheet(book)
        price_blob = ""
        if price is not None:
            price_blob = "\n".join(_as_text(cell) for row in price[1]["values"] for cell in row)
        if re.search(r"wholesale", price_blob, re.I):
            return "wholesale"
        if re.search(r"\bretail\b", price_blob, re.I):
            return "retail"
        return "unknown"
    if key == "spotts road woodworks llc":
        if has_wholesale:
            return "wholesale"
        if has_retail:
            return "retail"
        return "unknown"
    return "unknown"


def _price_text(amount: Decimal | None, multiplier: float) -> str:
    if amount is None:
        return ""
    percent = _percent_addon(amount)
    if percent is not None:
        return percent
    return _money(amount, multiplier)


def _siesta_header(columns: list[tuple[int, str]], row: list) -> list[str]:
    labels: list[str] = []
    for index, kind in columns:
        if kind == "item":
            labels.append("Item")
        elif kind == "desc":
            labels.append("Description")
        elif kind == "attr":
            header = _flat(_at(row, index))
            labels.append("Folds" if _letters(header).startswith("fold") else "Dimensions")
        else:
            labels.append(kind or "Price")
    return labels


def _parse_siesta(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    chosen = _sheet_named(book, "price list")
    if chosen is None:
        chosen = _price_sheet(book)
    if chosen is None:
        return []
    values = chosen[1]["values"]
    formulas = chosen[1]["formulas"]
    table = _Table()
    source = 0
    columns: list[tuple[int, str]] = []

    def _map(row: list, start: int) -> list[tuple[int, str]]:
        mapped: list[tuple[int, str]] = []
        for index in range(start, len(row)):
            label = _flat(row[index])
            if not label:
                continue
            if _is_item_header(label):
                kind = "item"
            elif _is_desc_header(label):
                kind = "desc"
            elif _is_attr_header(label):
                kind = "attr"
            elif _is_unfinished_label(label):
                continue
            else:
                kind = "price"
            mapped.append((index, kind if kind != "price" else label))
        return mapped

    for r, row in enumerate(values):
        starts = [c for c, cell in enumerate(row) if _is_item_header(cell)]
        if starts and not any(_positive(_cell(values, r, c)) for c in range(len(row))):
            source = starts[-1]
            columns = _map(row, source)
            table.set_header(_siesta_header(columns, row))
            continue

        if not columns:
            note = " ".join(_as_text(cell) for cell in row if _as_text(cell))
            table.note(note, multiplier)
            continue

        extras: list[str] = []
        desc = ""
        desc_at: int | None = None
        cells: list[str] = []
        any_price = False
        for index, kind in columns:
            value = _at(row, index)
            formula = _formula(formulas, r, index)
            if kind == "item":
                cells.append(_as_text(value))
                continue
            if kind == "desc":
                desc = _as_text(value)
                desc_at = len(cells)
                cells.append("")
                continue
            if kind == "attr":
                text = customer_text(_as_text(value), multiplier)
                cells.append("" if _blankish(text) else text)
                continue
            amount = _stored_amount(value, formula)
            if amount is not None:
                cells.append(_price_text(amount, multiplier))
                any_price = True
                continue
            cells.append("")
            note = _as_text(value)
            if note and not _blankish(note):
                extras.append(note)
        if any_price:
            description = customer_text(" ".join([desc, *extras]), multiplier)
            if desc_at is None:
                cells.insert(1, description)
            else:
                cells[desc_at] = description
            table.add(cells)
            continue

        source_text = " ".join(
            _as_text(_at(row, index))
            for index, _kind in columns
            if _as_text(_at(row, index))
        )
        if source_text and not _banner(source_text):
            table.note(source_text, multiplier)
            continue
        left_bits = []
        for c in range(source):
            if _formula(formulas, r, c):
                continue
            if _is_number(_at(row, c)):
                continue
            text = _as_text(_at(row, c))
            if text:
                left_bits.append(text)
        if left_bits:
            table.note(" — ".join(left_bits), multiplier)
    return table.out


def _parse_signature_designs(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    chosen = _sheet_named(book, "wholesale")
    if chosen is None:
        return []
    values = chosen[1]["values"]
    formulas = chosen[1]["formulas"]
    table = _Table()
    item_col = 0
    desc_cols: list[int] = [1]
    price_cols: list[tuple[int, str]] = []
    finish_col: int | None = None
    header_ready = False

    for r, row in enumerate(values):
        if any(_is_item_header(cell) for cell in row) and any(
            _is_finish_cost_header(cell) or (_flat(cell) and not _is_item_header(cell) and not _is_desc_header(cell))
            for cell in row
        ):
            item_col = next(i for i, cell in enumerate(row) if _is_item_header(cell))
            desc_cols = [i for i, cell in enumerate(row) if _is_desc_header(cell)]
            finish_col = next((i for i, cell in enumerate(row) if _is_finish_cost_header(cell)), None)
            price_cols = []
            for i, cell in enumerate(row):
                if i == item_col or i in desc_cols or i == finish_col:
                    continue
                label = _flat(cell)
                if not label or _is_unfinished_label(label):
                    continue
                price_cols.append((i, label))
            # Unlabeled text column before the prices can hold an option line.
            first_price = min((i for i, _ in price_cols), default=len(row))
            for i in range(item_col + 1, first_price):
                if i not in desc_cols:
                    desc_cols.append(i)
            table.set_header(["Item", "Description", *[label for _, label in price_cols]])
            header_ready = True
            continue
        if not header_ready:
            continue

        item = _as_text(_at(row, item_col))
        desc = " ".join(_as_text(_at(row, c)) for c in desc_cols if _as_text(_at(row, c)))
        desc = re.sub(r",?\s*\bADD\b\s*$", "", desc, flags=re.I).strip()
        finish = None
        if finish_col is not None:
            finish = _stored_amount(_at(row, finish_col), _formula(formulas, r, finish_col))
        option = finish is None and bool(_OPTION_RE.search(f"{item} {desc}"))
        prices: list[str] = []
        any_price = False
        for index, _label in price_cols:
            amount = _stored_amount(_at(row, index), _formula(formulas, r, index))
            if amount is None:
                prices.append("")
                continue
            if option:
                shown = _price_text(amount, multiplier)
            elif finish is None:
                shown = ""
            else:
                shown = _price_text(amount + finish, multiplier)
            prices.append(shown)
            any_price = any_price or bool(shown)
        if any_price:
            table.add([item, customer_text(desc, multiplier), *prices])
            continue
        if desc or item:
            table.note(" ".join(bit for bit in (item, desc) if bit), multiplier)
    return table.out


def _parse_signature_woodworks(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    chosen = _price_sheet(book)
    if chosen is None:
        return []
    values = chosen[1]["values"]
    formulas = chosen[1]["formulas"]
    table = _Table()
    price_indexes = (3, 4, 5)
    labels = ["Price", "Price", "Price"]

    def _is_wood_header(row: list) -> bool:
        texts = [_as_text(_at(row, c)) for c in price_indexes]
        if not any(texts):
            return False
        if any(_positive(_at(row, c)) for c in price_indexes):
            return False
        return any(_WOOD_RE.search(text) for text in texts)

    for r, row in enumerate(values):
        if _is_wood_header(row):
            labels = [
                _wrap_price_header(_flat(_at(row, c)) or "Price") for c in price_indexes
            ]
            name = _as_text(_at(row, 0))
            if name and not _is_item_header(name):
                table.note(name, multiplier)
            table.set_header(["Item", "Description", *labels])
            continue
        if _is_item_header(_at(row, 0)) and _is_desc_header(_at(row, 1)):
            table.set_header(["Item", "Description", *labels])
            continue
        amounts = [
            _stored_amount(_at(row, c), _formula(formulas, r, c)) for c in price_indexes
        ]
        if any(amount is not None for amount in amounts):
            item = _as_text(_at(row, 0))
            desc = customer_text(_as_text(_at(row, 1)), multiplier)
            table.add([item, desc, *[_price_text(amount, multiplier) for amount in amounts]])
            continue
        bits = []
        for c, cell in enumerate(row):
            if _formula(formulas, r, c):
                continue
            if _is_number(cell):
                continue
            text = _as_text(cell)
            if text and not _is_item_header(text) and not _is_desc_header(text):
                bits.append(text)
        if bits:
            table.note(" ".join(dict.fromkeys(bits)), multiplier)
    return table.out


def _parse_southedge(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    chosen = _price_sheet(book)
    if chosen is None:
        return []
    values = chosen[1]["values"]
    formulas = chosen[1]["formulas"]
    table = _Table()
    finished: list[tuple[int, str]] = []
    desc_i, part_i, dim_i = 0, 1, 2

    def _group(row: list) -> tuple[int | None, int | None]:
        unfinished_at = finished_at = None
        for i, cell in enumerate(row):
            text = _as_text(cell)
            kind = _southedge_price_group_label(text)
            if kind == "unfinished":
                unfinished_at = i
            elif kind == "finished":
                finished_at = i
        return unfinished_at, finished_at

    r = 0
    while r < len(values):
        row = values[r]
        _unfinished_at, finished_at = _group(row)
        if finished_at is not None and r + 1 < len(values):
            woods = values[r + 1]
            labels = []
            indexes = []
            for c in range(finished_at, min(finished_at + 6, len(woods))):
                label = _flat(woods[c])
                if not label:
                    break
                labels.append(label)
                indexes.append(c)
            if labels:
                finished = list(zip(indexes, labels))
                table.set_header(["Item", "Description", "Dimensions", *labels])
                collection = _as_text(woods[0])
                if collection and not _banner(collection) and not _is_desc_header(collection):
                    table.note(collection, multiplier)
                r += 2
                continue
        if any(_is_desc_header(cell) for cell in row):
            for i, cell in enumerate(row):
                token = _letters(cell)
                if token == "description":
                    desc_i = i
                elif token.startswith("part"):
                    part_i = i
                elif token.startswith("dimension"):
                    dim_i = i
            r += 1
            continue
        if finished and any(
            _stored_amount(_at(row, index), _formula(formulas, r, index)) is not None
            for index, _label in finished
        ):
            prices = [
                _price_text(
                    _stored_amount(_at(row, index), _formula(formulas, r, index)),
                    multiplier,
                )
                for index, _label in finished
            ]
            item = _as_text(_at(row, part_i))
            desc = customer_text(_as_text(_at(row, desc_i)), multiplier)
            dims = customer_text(_as_text(_at(row, dim_i)), multiplier)
            table.add([item, desc, dims, *prices])
            r += 1
            continue
        text = _as_text(_at(row, 0))
        if (
            text
            and not _banner(text)
            and not _is_desc_header(text)
            and not _PRODUCT_SLOT_RE.search(text)
            and not re.search(r"\d", text)
        ):
            table.note(text, multiplier)
        r += 1
    return table.out


def _parse_spotts(path: Path, multiplier: float) -> list[ProcessedRow]:
    book = _load(path)
    sheet = next(iter(book.values()))
    values = sheet["values"]
    formulas = sheet["formulas"]
    table = _Table()
    panes = [(0, 6), (6, 12)]
    headers: list[list[tuple[int, str]] | None] = [None, None]
    buffers: list[list[list[str]]] = [[], []]
    closed: list[list[tuple[list[tuple[int, str]], list[list[str]]]]] = [[], []]

    def _pane_header(row: list, start: int, end: int) -> list[tuple[int, str]] | None:
        if not any(_is_item_header(_at(row, c)) for c in range(start, min(end, len(row)))):
            return None
        mapped: list[tuple[int, str]] = []
        for c in range(start, min(end, len(row))):
            label = _flat(_at(row, c))
            if not label:
                continue
            if _is_item_header(label):
                mapped.append((c, "item"))
            elif _is_desc_header(label):
                mapped.append((c, "desc"))
            elif _is_unfinished_label(label):
                continue
            else:
                mapped.append((c, label))
        return mapped

    def _pretty(mapped: list[tuple[int, str]]) -> list[str]:
        labels = ["Item", "Description"]
        labels.extend(kind for _index, kind in mapped if kind not in {"item", "desc"})
        return labels

    def _close(index: int) -> None:
        mapped = headers[index]
        rows = buffers[index]
        buffers[index] = []
        if mapped and rows:
            closed[index].append((mapped, rows))

    def _flush_all() -> None:
        for index in (0, 1):
            _close(index)
            for mapped, rows in closed[index]:
                finish = [kind for _col, kind in mapped if kind not in {"item", "desc"}]
                if finish:
                    # Title is the finish labels on this grid, not a generic name.
                    table.heading(", ".join(finish), multiplier)
                table.set_header(_pretty(mapped))
                # A later block can reuse the same finish labels. Force its
                # own heading so that category row is not swallowed.
                table.open = False
                for cells in rows:
                    table.add(cells)
            closed[index] = []

    def _read(mapped: list[tuple[int, str]], row: list, r: int):
        item = ""
        desc = ""
        prices: list[str] = []
        any_price = False
        relabel: list[tuple[int, str]] = []
        for index, kind in mapped:
            value = _at(row, index)
            formula = _formula(formulas, r, index)
            if kind == "item":
                item = _as_text(value)
                continue
            if kind == "desc":
                desc = _as_text(value)
                continue
            amount = _stored_amount(value, formula)
            if amount is not None:
                prices.append(_price_text(amount, multiplier))
                any_price = True
                continue
            prices.append("")
            text = _as_text(value)
            if text and not _blankish(text):
                relabel.append((index, _flat(text)))
        if relabel and not item and not desc and not any_price:
            updated = []
            for index, kind in mapped:
                replacement = next((label for col, label in relabel if col == index), None)
                updated.append((index, replacement or kind))
            return updated, None
        if not any_price:
            return None, None
        return None, [item, customer_text(desc, multiplier), *prices]

    for r, row in enumerate(values):
        fresh = [_pane_header(row, start, end) for start, end in panes]
        if any(fresh):
            _flush_all()
            for i, mapped in enumerate(fresh):
                if mapped:
                    headers[i] = mapped
            continue
        kept = False
        relabeled = False
        for i, mapped in enumerate(headers):
            if not mapped:
                continue
            updated, cells = _read(mapped, row, r)
            if updated is not None:
                # The cell is the new column label, not a separate note.
                _close(i)
                headers[i] = updated
                relabeled = True
                continue
            if cells:
                buffers[i].append(cells)
                kept = True
        if kept or relabeled:
            continue
        if any(headers) and any(
            _stored_amount(_at(row, c), _formula(formulas, r, c)) is not None
            for c in range(len(row))
        ):
            continue
        _flush_all()
        note = " ".join(_as_text(cell) for cell in row if _as_text(cell))
        if note:
            table.note(note, multiplier)
    _flush_all()
    return table.out


def _parse_file(path: Path, builder_name: str, multiplier: float) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "siesta outdoors":
        return _parse_siesta(path, multiplier)
    if key == "signature designs":
        return _parse_signature_designs(path, multiplier)
    if key == "signature woodworks":
        return _parse_signature_woodworks(path, multiplier)
    if key == "southedge furniture":
        return _parse_southedge(path, multiplier)
    if key == "spotts road woodworks llc":
        return _parse_spotts(path, multiplier)
    return []


def _next_content(rows: list[ProcessedRow], index: int) -> int:
    j = index + 1
    while j < len(rows) and rows[j].kind == RowKind.BLANK:
        j += 1
    return j


def _is_table_heading(rows: list[ProcessedRow], index: int) -> bool:
    """A short heading whose next grid starts immediately."""
    row = rows[index]
    if row.kind not in (RowKind.SUBHEAD, RowKind.PROSE):
        return False
    if not row.cells or not str(row.cells[0]).strip():
        return False
    j = _next_content(rows, index)
    if j >= len(rows):
        return False
    nxt = rows[j]
    return bool(nxt.kind == RowKind.WIDE and nxt.cells and nxt.cells[0] == "Item")


def _is_preface_note(rows: list[ProcessedRow], index: int) -> bool:
    """A note after a grid and before the next grid's heading."""
    row = rows[index]
    if row.kind not in (RowKind.SUBHEAD, RowKind.PROSE) or _is_table_heading(rows, index):
        return False
    if not row.cells or not str(row.cells[0]).strip():
        return False
    j = _next_content(rows, index)
    while j < len(rows):
        if _is_table_heading(rows, j):
            return True
        if rows[j].kind in (RowKind.SUBHEAD, RowKind.PROSE):
            j = _next_content(rows, j)
            continue
        return False
    return False


_SECTION_TITLE_SEP = " · "

_COLLECTION_INLINE_UPCHARGE_RE = re.compile(
    r"^(.+?\bCollection\*?)\s+(\d+%\s+upcharge\b.+)$",
    re.I,
)


def _split_collection_heading(title: str) -> str:
    """Keep collection names separate from an inline upcharge on the same line."""
    match = _COLLECTION_INLINE_UPCHARGE_RE.match(title.strip())
    if not match:
        return title.strip()
    return _SECTION_TITLE_SEP.join(part.strip() for part in match.groups())


def _join_section_title(title: str, part: str) -> str:
    part = part.strip()
    if not part or part.casefold() in title.casefold():
        return title
    return f"{title}{_SECTION_TITLE_SEP}{part}"


def _southedge_price_group_label(text: str) -> str | None:
    if re.search(r"unfinished\s+prices", text, re.I):
        return "unfinished"
    if re.search(r"finished\s+prices", text, re.I):
        return "finished"
    return None


def _section_before_open_grid(rows: list[ProcessedRow]) -> int | None:
    """Section that titles the grid still being filled."""
    saw_header = False
    for index in range(len(rows) - 1, -1, -1):
        row = rows[index]
        if not saw_header:
            if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Item":
                saw_header = True
                continue
            if row.kind != RowKind.WIDE:
                return None
            continue
        if row.kind == RowKind.SECTION and row.cells:
            return index
        if row.kind == RowKind.WIDE:
            continue
        if row.kind in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK):
            continue
        return None
    return None


def _keep_headings_with_tables(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Bind a collection heading to the grid it introduces.

    The shared PDF builder keeps a pending section inside the next table,
    after any page break that table needs. A loose subhead is emitted
    before that break and strands at the bottom of the previous page.
    A note that follows the grid is folded into that spanning title so it
    cannot land alone on the following page. An upcharge line above the
    first heading is attached to that title as well.
    """
    out: list[ProcessedRow] = []
    for index, row in enumerate(rows):
        if _is_table_heading(rows, index):
            title = _split_collection_heading(str(row.cells[0]))
            # An upcharge sitting above the first collection belongs on that title.
            # Other lead-ins (a name, a finish word) stay on their own line.
            leads: list[str] = []
            while (
                out
                and out[-1].kind in (RowKind.SUBHEAD, RowKind.PROSE)
                and out[-1].cells
                and re.search(r"\bupcharge\b|%", str(out[-1].cells[0]), re.I)
            ):
                leads.append(str(out[-1].cells[0]).strip())
                out.pop()
            for lead in reversed(leads):
                title = _join_section_title(title, lead)
            out.append(ProcessedRow(RowKind.SECTION, [title]))
            continue
        if _is_preface_note(rows, index):
            section_at = _section_before_open_grid(out)
            if section_at is not None:
                note = str(row.cells[0]).strip()
                title = out[section_at].cells[0]
                joined = _join_section_title(title, note)
                if joined != title:
                    out[section_at] = ProcessedRow(RowKind.SECTION, [joined])
                continue
        out.append(row)
    return out


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261208_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261208 handler for {builder_name}"])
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
