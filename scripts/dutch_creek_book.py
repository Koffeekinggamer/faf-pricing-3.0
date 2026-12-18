"""Dutch Creek Design retail book.

Reads the 2026 bookcase and furniture .xls price lists. Hidden rows and
hidden columns are skipped, including the 50 hidden fragment rows on each
bookcase series and the duplicate furniture price columns. MarkUp Sheet
tabs are ignored. Retail is ceil(wholesale x 2.7) in whole dollars.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Iterable

import xlrd

from scripts.dealer_book import ProcessedRow, RowKind

BUILDER_NAME = "Dutch Creek Design"
MULTIPLIER = Decimal("2.7")
PRICE_LIST_DATE = "2026-01-01"
UPDATED = "2026-12-18"
PDF_NAME = "sheets/Dutch_Creek_Design.pdf"
DOC_TITLE = "Dutch Creek Design Retail Price List"
PAGE_TITLE = "Dutch Creek Design Retail Price List"
PAGE_SUBTITLE = "Effective Jan 1, 2026"
EXPECTED_BOOKCASE_ITEMS = 150
EXPECTED_FURNITURE_ITEMS = 315
EXPECTED_ITEMS = EXPECTED_BOOKCASE_ITEMS + EXPECTED_FURNITURE_ITEMS

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_BOOKCASE = Path(
    "/cursor/stores/bot/dutch-creek/DCD_2026_Bookcase_Pricelist.xls"
)
DEFAULT_FURNITURE = Path(
    "/cursor/stores/bot/dutch-creek/DCD_2026_Furniture_Pricelist.xls"
)
DEFAULT_PDF = REPO_ROOT / "sheets" / "Dutch_Creek_Design.pdf"

WOOD_HEADERS = (
    "Br Maple",
    "Oak",
    "1/4 Sawn Oak",
    "Cherry",
    "Hickory",
    "Walnut",
)
BAYPORT_WOOD_HEADERS = (
    "Br Maple",
    "Oak",
    "White Oak & QSWO",
    "Cherry",
    "Hickory",
    "Walnut",
)
OPTION_HEADER = ("Item #", "Description", "Price")
PRODUCT_PREFIX = ("Item #", "Description")

BROWN_MAPLE_NOTE = (
    "Because of the nature of Brown Maple expect color variations in the stain."
)
BOOKCASE_HUTCH_NOTE = (
    "All bookcases and 3 Piece Hutches are priced without doors. "
    "Corner desks are priced without paneled backs. "
    "See Custom Options to add these options."
)
PARIS_BOOKCASE_NOTE = (
    "All bookcases are priced without doors. "
    "Corner desks are priced without paneled backs. "
    "See Custom Options to add these options."
)
ENTERTAINMENT_NOTE = (
    "Entertainment bookcases are priced without doors. "
    "See Custom Options to add these options."
)
BOOKCASE_DOOR_NOTE = "See Standard Options for door options."
STANDARD_OPTIONS_NOTE = "See Standard Options."
POWER_GROMMET_NOTE = "See Standard Options for power and grommet options."
PREMIER_NOTE = (
    "To make other Jefferson pieces 15% larger like the Premier Series, "
    "add 15% to the price."
)

_DASH_CHARS = (
    "\u2010",
    "\u2011",
    "\u2012",
    "\u2013",
    "\u2014",
    "\u2015",
    "\u2212",
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued|approx|"
    r"password|suggested|unfinished)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|quick\s+ship",
    re.I,
)
_FOOTER_RE = re.compile(
    r"dutch\s*creek|timbercraft|330\.698|@|fax\b|^\s*page\s+\d+\s*$",
    re.I,
)
_DASH_LINE_RE = re.compile(r"^[\s\-–—]+$")
_PAGE_REF_RE = re.compile(
    r"(?:see\s+(?:pg|page)\s+\d+\s+for\s+(?:all\s+)?(?:door|entertainment)?\s*options\.?"
    r"|for all standard options see page\s+\d+"
    r"|see page\s+\d+\s+for all(?:\s+entertainment)?\s+options"
    r"|see page\s+\d+\s+for all power\s*&\s*grommet options\.?)",
    re.I,
)
_PERCENT_RE = re.compile(r"^(?:add\s+)?(\d+(?:\.\d+)?)\s*%$", re.I)
_ITEM_CODE_RE = re.compile(r"""^[A-Z0-9][A-Z0-9 ./#'+\-"&]*$""", re.I)
_SKIP_SHEETS = frozenset({"markup sheet", "options (no markups)"})


def retail_ceil(
    amount: Decimal | int | float | str,
    multiplier: Decimal | float | str | None = None,
) -> int:
    """Whole dollars: ceil(amount x multiplier) with Decimal ROUND_CEILING."""
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    mult = MULTIPLIER if multiplier is None else Decimal(str(multiplier))
    return int((value * mult).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str, multiplier=None) -> str:
    return f"${retail_ceil(amount, multiplier):,}"


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "percent_cells_are_values": True,
        "all_landscape": True,
        "compact_first_page": True,
    }


def dutch_creek_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if re.search(r"\.\d{2}\b", text) and "$" in text:
                bad.append(text)
    return bad


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    text = text.replace("¼", "1/4").replace("½", "1/2").replace("¾", "3/4")
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("‘", "'").replace("’", "'")
    text = text.replace("×", "x")
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", " ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s+,", ",", text)
    text = re.sub(r",\s*,+", ",", text)
    return text.strip(" ,")


def _norm_header(value: Any) -> str:
    text = _clean_text(value).casefold()
    text = text.replace("&", " and ")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    return False


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    text = _clean_text(value).replace(",", "").replace("$", "")
    if not text:
        return None
    try:
        return Decimal(text)
    except Exception:
        return None


@dataclass
class SheetView:
    sheet: xlrd.sheet.Sheet
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    origin: dict[tuple[int, int], tuple[int, int]] = field(default_factory=dict)

    @classmethod
    def from_sheet(cls, sheet: xlrd.sheet.Sheet) -> "SheetView":
        hidden_rows = {
            r
            for r in range(sheet.nrows)
            if (info := sheet.rowinfo_map.get(r)) is not None
            and (info.hidden or getattr(info, "height", 1) == 0)
        }
        hidden_cols = {
            c
            for c in range(sheet.ncols)
            if (info := sheet.colinfo_map.get(c)) is not None
            and (info.hidden or getattr(info, "width", 1) == 0)
        }
        origin: dict[tuple[int, int], tuple[int, int]] = {}
        for rlo, rhi, clo, chi in sheet.merged_cells:
            for r in range(rlo, rhi):
                for c in range(clo, chi):
                    origin[(r, c)] = (rlo, clo)
        return cls(sheet, hidden_rows, hidden_cols, origin)

    def visible_row(self, row: int) -> bool:
        return 0 <= row < self.sheet.nrows and row not in self.hidden_rows

    def origin_of(self, row: int, col: int) -> tuple[int, int]:
        return self.origin.get((row, col), (row, col))

    def is_origin(self, row: int, col: int) -> bool:
        return self.origin_of(row, col) == (row, col)

    def raw(self, row: int, col: int) -> Any:
        if not self.visible_row(row) or col in self.hidden_cols:
            return ""
        if col < 0 or col >= self.sheet.ncols:
            return ""
        rr, cc = self.origin_of(row, col)
        if rr in self.hidden_rows or cc in self.hidden_cols:
            return ""
        return self.sheet.cell_value(rr, cc)

    def text(self, row: int, col: int) -> str:
        return _clean_text(self.raw(row, col))

    def row_texts(self, row: int) -> list[str]:
        return [
            self.text(row, col)
            for col in range(self.sheet.ncols)
            if col not in self.hidden_cols and self.is_origin(row, col)
        ]

    def find_label(self, row: int, label: str) -> int | None:
        want = _norm_header(label)
        for col in range(self.sheet.ncols):
            if col in self.hidden_cols or not self.is_origin(row, col):
                continue
            if _norm_header(self.raw(row, col)) == want:
                return col
        return None


def _open_book(path: Path) -> xlrd.book.Book:
    return xlrd.open_workbook(str(path), formatting_info=True)


def _price_cell(value: Any, multiplier: Decimal) -> str:
    if _is_blank(value):
        return ""
    text = _clean_text(value)
    if not text or _DASH_LINE_RE.match(text):
        return ""
    folded = text.casefold()
    if folded in {"n/a", "na"}:
        return "N/A"
    if folded in {"n/c", "nc", "n/c."}:
        return "N/C"
    pct = _PERCENT_RE.match(text)
    if pct:
        number = pct.group(1)
        if number.endswith(".0"):
            number = number[:-2]
        # Source percent adders stay percentages.
        if text.casefold().startswith("add"):
            return f"Add {number}%"
        return f"{number}%"
    amount = _as_decimal(value if not isinstance(value, str) else text)
    if amount is None:
        return text
    if Decimal("0") < amount < Decimal("1"):
        pct_n = int((amount * Decimal(100)).to_integral_value(rounding=ROUND_CEILING))
        return f"Add {pct_n}%"
    return format_retail(amount, multiplier)


def _looks_like_item_code(text: str) -> bool:
    if not text or len(text) > 24:
        return False
    folded = text.casefold()
    if folded in {"item #", "description", "price", "custom options"}:
        return False
    if any(token in folded for token in ("see ", "page ", "for all", "please ")):
        return False
    if " " in text and not re.search(r"\d", text) and text not in {"LIN 575"}:
        # Allow codes such as "LIN 575" and "SIG-1701 DLX".
        if not re.search(r"[A-Z]{2,}", text):
            return False
    return bool(_ITEM_CODE_RE.match(text))


def _rewrite_note(text: str) -> str:
    cleaned = _clean_text(text)
    if not cleaned:
        return ""
    if _FOOTER_RE.search(cleaned) or _DASH_LINE_RE.match(cleaned):
        return ""
    if cleaned.casefold() in {"custom options", "standard options"}:
        return ""
    lowered = cleaned.casefold()
    if "because of the nature of brown maple" in lowered:
        return BROWN_MAPLE_NOTE
    if "entertainment bookcases are priced without doors" in lowered:
        return ENTERTAINMENT_NOTE
    if "all bookcases are priced without doors" in lowered:
        return PARIS_BOOKCASE_NOTE
    if "all bookcases" in lowered and "priced without doors" in lowered:
        return BOOKCASE_HUTCH_NOTE
    if "see pg" in lowered and "door options" in lowered:
        return BOOKCASE_DOOR_NOTE
    if _PAGE_REF_RE.search(cleaned) or "standard options see page" in lowered:
        if "power" in lowered or "grommet" in lowered:
            return POWER_GROMMET_NOTE
        return STANDARD_OPTIONS_NOTE
    if "premier series" in lowered and "15%" in lowered:
        return PREMIER_NOTE
    if "please call for pricing" in lowered or "call for pricing" in lowered:
        cleaned = re.sub(
            r"(?i)[,.]?\s*(?:it is also available on some executive desks, )?"
            r"please call for pricing\.?",
            ".",
            cleaned,
        )
        cleaned = re.sub(r"(?i)\bplease call for pricing\.?", "", cleaned)
        cleaned = _clean_text(cleaned)
    if "uplift desk" in lowered or "$" in cleaned:
        cleaned = _reprice_note_dollars(cleaned)
    cleaned = cleaned.replace("pricesheet", "price list")
    cleaned = cleaned.replace("Price Sheet", "price list")
    cleaned = re.sub(r"(?i)\s*\(?see notes for glaze on page\s+\d+\)?", "", cleaned)
    cleaned = re.sub(r"(?i)\bon page\s+\d+\b", "", cleaned)
    cleaned = _clean_text(cleaned)
    if _FORBIDDEN_RE.search(cleaned) or _FOOTER_RE.search(cleaned):
        return ""
    return cleaned


def _reprice_note_dollars(text: str) -> str:
    def repl(match: re.Match[str]) -> str:
        raw = match.group(1).replace(",", "")
        return format_retail(Decimal(raw))

    return re.sub(r"\$(\d{1,3}(?:,\d{3})*|\d+)(?:\.\d+)?", repl, text)


def _wood_headers_from_row(view: SheetView, row: int) -> list[tuple[int, str]]:
    found: list[tuple[int, str]] = []
    aliases = {
        "br maple": "Br Maple",
        "brown maple": "Br Maple",
        "oak": "Oak",
        "1 4 sawn oak": "1/4 Sawn Oak",
        "sawn oak": "1/4 Sawn Oak",
        "white oak and qswo": "White Oak & QSWO",
        "white oak qswo": "White Oak & QSWO",
        "cherry": "Cherry",
        "hickory": "Hickory",
        "walnut": "Walnut",
    }
    for col in range(view.sheet.ncols):
        if col in view.hidden_cols or not view.is_origin(row, col):
            continue
        key = _norm_header(view.raw(row, col))
        if key in aliases:
            found.append((col, aliases[key]))
    return found


def _product_header_row(view: SheetView) -> tuple[int, int, int, list[tuple[int, str]]] | None:
    for row in range(view.sheet.nrows):
        if not view.visible_row(row):
            continue
        item_col = view.find_label(row, "Item #")
        desc_col = view.find_label(row, "Description")
        woods = _wood_headers_from_row(view, row)
        if item_col is not None and desc_col is not None and len(woods) >= 6:
            return row, item_col, desc_col, woods[:6]
    return None


def _option_header_groups(view: SheetView, row: int) -> list[tuple[int, int, int]]:
    groups: list[tuple[int, int, int]] = []
    cols = [
        col
        for col in range(view.sheet.ncols)
        if col not in view.hidden_cols and view.is_origin(row, col)
    ]
    i = 0
    while i < len(cols):
        col = cols[i]
        if _norm_header(view.raw(row, col)) != "item":
            i += 1
            continue
        desc_col = None
        price_col = None
        for later in cols[i + 1 :]:
            label = _norm_header(view.raw(row, later))
            if desc_col is None and label == "description":
                desc_col = later
            elif desc_col is not None and label == "price":
                price_col = later
                break
        if desc_col is not None and price_col is not None:
            groups.append((col, desc_col, price_col))
            i = cols.index(price_col) + 1
            continue
        i += 1
    return groups


@dataclass
class CatalogItem:
    section: str
    sku: str
    description: str
    prices: list[str]


def _emit_product_table(
    out: list[ProcessedRow],
    items_out: list[CatalogItem],
    *,
    section: str,
    woods: list[str],
    items: list[tuple[str, str, list[str]]],
    notes: Iterable[str],
) -> None:
    if not items:
        return
    out.append(ProcessedRow(RowKind.SECTION, [section]))
    header = list(PRODUCT_PREFIX) + woods
    out.append(ProcessedRow(RowKind.WIDE, header))
    for sku, desc, prices in items:
        row = [sku, desc, *prices]
        out.append(ProcessedRow(RowKind.WIDE, row))
        items_out.append(CatalogItem(section, sku, desc, prices))
    for note in _join_notes(notes):
        cleaned = _rewrite_note(note)
        if cleaned:
            out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _join_notes(notes: Iterable[str]) -> list[str]:
    joined: list[str] = []
    buf = ""
    starters = (
        "because of the nature",
        "all bookcases",
        "entertainment bookcases",
        "see standard options",
        "see pg",
        "to make other jefferson",
        "sit-stand",
        "ask about",
        "the following options",
        "please see individual",
        "any hardware",
        "for qi",
        "2 electric",
    )
    for note in notes:
        text = _clean_text(note)
        if not text or _FOOTER_RE.search(text) or _norm_header(text).startswith("page "):
            continue
        low = text.casefold()
        starts = any(low.startswith(s) for s in starters) or low.startswith("*")
        if buf and not starts:
            buf = f"{buf} {text}"
        else:
            if buf:
                joined.append(buf)
            buf = text
    if buf:
        joined.append(buf)
    return joined


def _emit_option_table(
    out: list[ProcessedRow],
    *,
    section: str,
    rows: list[tuple[str, str, str]],
    notes: Iterable[str] = (),
    intro: Iterable[str] = (),
) -> None:
    if not rows and not notes and not intro:
        return
    out.append(ProcessedRow(RowKind.SECTION, [section]))
    for line in intro:
        cleaned = _rewrite_note(line)
        if cleaned:
            out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
    if rows:
        out.append(ProcessedRow(RowKind.TABLE_HEADER, list(OPTION_HEADER)))
        for sku, desc, price in rows:
            out.append(ProcessedRow(RowKind.SKU, [sku, desc, price]))
    for note in _join_notes(notes):
        cleaned = _rewrite_note(note)
        if cleaned:
            out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _collect_notes_until(
    view: SheetView,
    start: int,
    stop_labels: set[str],
) -> tuple[list[str], int]:
    notes: list[str] = []
    row = start
    while row < view.sheet.nrows:
        if not view.visible_row(row):
            row += 1
            continue
        texts = [t for t in view.row_texts(row) if t]
        joined = " ".join(texts)
        key = _norm_header(joined)
        if key in stop_labels or any(_norm_header(t) in stop_labels for t in texts):
            break
        if view.find_label(row, "Item #") is not None:
            break
        if joined:
            notes.append(joined)
        row += 1
    return notes, row


def _parse_product_block(
    view: SheetView,
    header_row: int,
    item_col: int,
    desc_col: int,
    wood_cols: list[tuple[int, str]],
    multiplier: Decimal,
) -> tuple[list[tuple[str, str, list[str]]], list[str], int]:
    items: list[tuple[str, str, list[str]]] = []
    row = header_row + 1
    while row < view.sheet.nrows:
        if not view.visible_row(row):
            row += 1
            continue
        if not view.is_origin(row, item_col) and view.text(row, item_col):
            row += 1
            continue
        sku = view.text(row, item_col)
        desc = view.text(row, desc_col)
        woods = _wood_headers_from_row(view, row)
        if sku and _norm_header(sku) == "item" and woods:
            break
        prices = [_price_cell(view.raw(row, col), multiplier) for col, _name in wood_cols]
        has_price = any(p not in {"", "N/A"} for p in prices) or any(
            p == "N/A" for p in prices
        )
        if sku and desc and has_price and _looks_like_item_code(sku):
            items.append((sku, desc, prices))
            row += 1
            continue
        break
    notes, next_row = _collect_notes_until(
        view,
        row,
        {"custom options", "jefferson premier series", "all entertainment options",
         "jefferson specific options"},
    )
    return items, notes, next_row


def _parse_option_rows(
    view: SheetView,
    start: int,
    multiplier: Decimal,
) -> tuple[list[tuple[str, str, str]], list[str], int]:
    rows: list[tuple[str, str, str]] = []
    notes: list[str] = []
    row = start
    groups: list[tuple[int, int, int]] = []
    while row < view.sheet.nrows:
        if not view.visible_row(row):
            row += 1
            continue
        found = _option_header_groups(view, row)
        if found:
            groups = found
            row += 1
            break
        texts = [t for t in view.row_texts(row) if t]
        if texts:
            notes.append(" ".join(texts))
        row += 1
    if not groups:
        return rows, notes, row
    while row < view.sheet.nrows:
        if not view.visible_row(row):
            row += 1
            continue
        if _option_header_groups(view, row):
            break
        texts = [t for t in view.row_texts(row) if t]
        joined = " ".join(texts)
        if _FOOTER_RE.search(joined) or _norm_header(joined).startswith("page "):
            break
        emitted = False
        for item_col, desc_col, price_col in groups:
            if not view.is_origin(row, item_col) and view.text(row, item_col):
                continue
            sku = view.text(row, item_col)
            desc = view.text(row, desc_col)
            price_raw = view.raw(row, price_col)
            if not sku and not desc:
                continue
            if sku and not desc and not _looks_like_item_code(sku):
                notes.append(sku)
                emitted = True
                continue
            if not sku:
                if desc:
                    notes.append(desc)
                    emitted = True
                continue
            if not _looks_like_item_code(sku) and not sku.casefold().startswith("ledli"):
                notes.append(" ".join(part for part in (sku, desc) if part))
                emitted = True
                continue
            price = _price_cell(price_raw, multiplier)
            desc = _rewrite_note(desc) or desc
            rows.append((sku, desc, price))
            emitted = True
        if not emitted and joined:
            notes.append(joined)
            if _norm_header(joined) in {
                "custom options",
                "all entertainment options",
                "jefferson specific options",
            }:
                break
        row += 1
    return rows, notes, row


def _parse_standard_options(
    view: SheetView, multiplier: Decimal
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SECTION, ["Standard Options"])]
    current_rows: list[tuple[str, str, str]] = []
    pending_head: str | None = None
    intro_notes: list[str] = []
    trailing_notes: list[str] = []
    seen_category = False

    def flush_table() -> None:
        nonlocal current_rows, trailing_notes, pending_head
        if pending_head:
            out.append(ProcessedRow(RowKind.SUBHEAD, [pending_head]))
        if current_rows:
            out.append(ProcessedRow(RowKind.TABLE_HEADER, list(OPTION_HEADER)))
            for sku, desc, price in current_rows:
                out.append(ProcessedRow(RowKind.SKU, [sku, desc, price]))
        for note in _join_notes(trailing_notes):
            cleaned = _rewrite_note(note)
            if cleaned:
                out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
        current_rows = []
        trailing_notes = []
        pending_head = None

    category_names = {
        "miscellaneous options",
        "lighting options",
        "grommet options",
        "power options",
    }
    for row in range(view.sheet.nrows):
        if not view.visible_row(row):
            continue
        texts = [t for t in view.row_texts(row) if t]
        if not texts:
            continue
        joined = " ".join(texts)
        if _FOOTER_RE.search(joined):
            continue
        key = _norm_header(texts[0] if texts else joined)
        if key == "standard options":
            continue
        if key in category_names:
            if seen_category:
                flush_table()
            else:
                for note in _join_notes(intro_notes):
                    cleaned = _rewrite_note(note)
                    if cleaned:
                        out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
                intro_notes = []
            pending_head = _clean_text(texts[0])
            seen_category = True
            continue
        sku = ""
        desc = ""
        price_raw: Any = ""
        origins = [
            (col, view.raw(row, col))
            for col in range(view.sheet.ncols)
            if col not in view.hidden_cols
            and view.is_origin(row, col)
            and not _is_blank(view.raw(row, col))
        ]
        if origins:
            sku = _clean_text(origins[0][1])
            if len(origins) >= 2:
                desc = _clean_text(origins[1][1])
            if len(origins) >= 3:
                price_raw = origins[2][1]
        if sku and desc and (
            _looks_like_item_code(sku) or sku.casefold().startswith("ledli")
        ):
            current_rows.append((sku, desc, _price_cell(price_raw, multiplier)))
            continue
        if not _rewrite_note(joined):
            continue
        if not seen_category:
            intro_notes.append(joined)
        else:
            trailing_notes.append(joined)
    flush_table()
    return out


def _section_title_from_sheet(view: SheetView, fallback: str) -> str:
    for row in range(min(4, view.sheet.nrows)):
        if not view.visible_row(row):
            continue
        texts = [t for t in view.row_texts(row) if t]
        if texts:
            title = _clean_text(texts[0])
            if title:
                return title
    return fallback


def _parse_series_sheet(
    view: SheetView,
    multiplier: Decimal,
    items_out: list[CatalogItem],
    *,
    default_title: str,
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    header = _product_header_row(view)
    title = _section_title_from_sheet(view, default_title)
    if header is None:
        return out
    header_row, item_col, desc_col, wood_cols = header
    woods = [name for _col, name in wood_cols]
    items, notes, next_row = _parse_product_block(
        view, header_row, item_col, desc_col, wood_cols, multiplier
    )
    _emit_product_table(
        out, items_out, section=title, woods=woods, items=items, notes=notes
    )

    # Additional product tables on the same sheet (entertainment / premier).
    row = next_row
    while row < view.sheet.nrows:
        if not view.visible_row(row):
            row += 1
            continue
        texts = [t for t in view.row_texts(row) if t]
        joined = " ".join(texts)
        key = _norm_header(joined)
        header_here = None
        item_col2 = view.find_label(row, "Item #")
        desc_col2 = view.find_label(row, "Description")
        woods2 = _wood_headers_from_row(view, row)
        if item_col2 is not None and desc_col2 is not None and len(woods2) >= 6:
            header_here = (row, item_col2, desc_col2, woods2[:6])
        if header_here:
            items, notes, next_row = _parse_product_block(
                view,
                header_here[0],
                header_here[1],
                header_here[2],
                header_here[3],
                multiplier,
            )
            block_title = title
            # Look backward for a nearby section title.
            for prev in range(row - 1, max(-1, row - 6), -1):
                if not view.visible_row(prev):
                    continue
                prev_texts = [t for t in view.row_texts(prev) if t]
                if prev_texts and view.find_label(prev, "Item #") is None:
                    candidate = _clean_text(prev_texts[0])
                    if candidate and "option" not in candidate.casefold():
                        block_title = candidate
                        break
            _emit_product_table(
                out,
                items_out,
                section=block_title,
                woods=[name for _c, name in header_here[3]],
                items=items,
                notes=notes,
            )
            row = next_row
            continue
        if key in {
            "custom options",
            "all entertainment options",
            "jefferson specific options",
        } or (texts and _norm_header(texts[0]) in {
            "custom options",
            "all entertainment options",
            "jefferson specific options",
        }):
            opt_title = _clean_text(texts[0]) if texts else "Custom Options"
            if opt_title.casefold() == "custom options":
                opt_title = f"{title} Custom Options"
            option_rows, opt_notes, next_row = _parse_option_rows(
                view, row + 1, multiplier
            )
            _emit_option_table(
                out, section=opt_title, rows=option_rows, notes=opt_notes
            )
            row = next_row
            continue
        if key == "jefferson premier series" or (
            texts and _norm_header(texts[0]) == "jefferson premier series"
        ):
            premier_items: list[tuple[str, str, list[str]]] = []
            scan = row + 1
            while scan < view.sheet.nrows and view.visible_row(scan):
                sku = view.text(scan, item_col)
                desc = view.text(scan, desc_col)
                prices = [
                    _price_cell(view.raw(scan, col), multiplier)
                    for col, _name in wood_cols
                ]
                has_price = any(p for p in prices)
                if sku and desc and has_price and _looks_like_item_code(sku):
                    premier_items.append((sku, desc, prices))
                    scan += 1
                    continue
                break
            premier_notes, next_row = _collect_notes_until(
                view,
                scan,
                {"custom options"},
            )
            _emit_product_table(
                out,
                items_out,
                section="Jefferson Premier Series",
                woods=woods,
                items=premier_items,
                notes=premier_notes,
            )
            row = next_row
            continue
        if joined and not _FOOTER_RE.search(joined):
            # Series titles that introduce the next product table are reused later.
            if "entertainment series" in key or key.endswith(" series"):
                row += 1
                continue
            if "custom options" not in key:
                cleaned = _rewrite_note(joined)
                if cleaned:
                    out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
        row += 1
    return out


def process_dutch_creek_workbooks(
    bookcase_path: Path = DEFAULT_BOOKCASE,
    furniture_path: Path = DEFAULT_FURNITURE,
    *,
    multiplier: Decimal | float | str = MULTIPLIER,
) -> tuple[list[ProcessedRow], list[CatalogItem]]:
    mult = Decimal(str(multiplier))
    items: list[CatalogItem] = []
    out: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [PAGE_TITLE]),
        ProcessedRow(RowKind.TITLE, [PAGE_SUBTITLE]),
    ]

    bookcase = _open_book(bookcase_path)
    try:
        for name in bookcase.sheet_names():
            if name.strip().casefold() in _SKIP_SHEETS:
                continue
            view = SheetView.from_sheet(bookcase.sheet_by_name(name))
            out.extend(
                _parse_series_sheet(
                    view, mult, items, default_title=name
                )
            )
    finally:
        bookcase.release_resources()

    furniture = _open_book(furniture_path)
    try:
        options_sheet = None
        for name in furniture.sheet_names():
            if name.strip().casefold() == "options (no markups)":
                options_sheet = furniture.sheet_by_name(name)
                break
        if options_sheet is not None:
            out.extend(
                _parse_standard_options(SheetView.from_sheet(options_sheet), mult)
            )
        for name in furniture.sheet_names():
            folded = name.strip().casefold()
            if folded in _SKIP_SHEETS:
                continue
            view = SheetView.from_sheet(furniture.sheet_by_name(name))
            out.extend(
                _parse_series_sheet(view, mult, items, default_title=name)
            )
    finally:
        furniture.release_resources()
    return out, items


def write_dutch_creek_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    bad = dutch_creek_forbidden(rows)
    if bad:
        raise ValueError("Retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(builder_name),
    )


def build_dutch_creek_pdf(
    bookcase_path: Path = DEFAULT_BOOKCASE,
    furniture_path: Path = DEFAULT_FURNITURE,
    output_path: Path = DEFAULT_PDF,
    *,
    updated: str = UPDATED,
    multiplier: Decimal | float | str = MULTIPLIER,
) -> tuple[int, int]:
    rows, items = process_dutch_creek_workbooks(
        bookcase_path, furniture_path, multiplier=multiplier
    )
    if len(items) != EXPECTED_ITEMS:
        raise ValueError(f"expected {EXPECTED_ITEMS} items, parsed {len(items)}")
    pages = write_dutch_creek_retail_pdf(rows, output_path, updated=updated)
    return pages, len(items)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build the Dutch Creek Design retail PDF")
    parser.add_argument("--bookcase", type=Path, default=DEFAULT_BOOKCASE)
    parser.add_argument("--furniture", type=Path, default=DEFAULT_FURNITURE)
    parser.add_argument("--output", type=Path, default=DEFAULT_PDF)
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    args = parser.parse_args(argv)
    pages, count = build_dutch_creek_pdf(
        args.bookcase,
        args.furniture,
        args.output,
        updated=args.updated,
        multiplier=args.multiplier,
    )
    print(f"Wrote {pages} pages, {count} items -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
