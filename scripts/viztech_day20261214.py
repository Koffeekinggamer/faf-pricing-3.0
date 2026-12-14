"""Day-pack (2026-12-14) Viztech parse rules.

Y&T Woodcraft, Yoder's Rocker Shop, and Yoder's Woodworking.

Finished prices only. Retail is ceil(finished wholesale x multiplier) with
Decimal. One wood is never priced from another column. Dollar options are
marked up once. Percent options stay percents.

Basis for this pack:
- Y&T Woodcraft: the hidden Wholesale sheet holds the prices. The visible
  Retail sheet multiplies those cells by its markup cell, and its legend
  says 100% is the Y&T wholesale price. Compatibility Report is ignored.
  The price column is the prime finished price. Percent wood and finish
  options stay percents. An unfinished percent-off line is not published.
- Yoder's Rocker Shop: the only sheet is titled Wholesale Pricelist 2025.
  Each wood column keeps its own amount. The unfinished percent-off note
  is not published. Dollar glass options are marked up once.
- Yoder's Woodworking: the hidden Wholesale sheet holds the prices. The
  visible Retail sheet adds its markup on top of those cells. Unfinished
  rows are not published. A dollar add in a note is marked up once.
"""

from __future__ import annotations

import re
from datetime import date
from decimal import Decimal

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.viztech_book import ViztechBuildResult
from scripts.viztech_day20261213 import (
    _clean_label,
    _decimal,
    _flat,
    _is_number,
    _letters,
    _shown_amount,
    customer_text,
    infer_for_viztech_files as _pack_infer,
    retail_from_amount,
)

DAY20261214_PROFILE_BUILDERS = frozenset(
    {
        "Y&T Woodcraft",
        "Yoder's Rocker Shop",
        "Yoder's Woodworking",
    }
)

BASIS_NOTES = {
    "Y&T Woodcraft": (
        "Wholesale. The hidden Wholesale sheet is the price list. The "
        "visible Retail sheet multiplies those cells by a markup, and the "
        "legend says 100% equals the wholesale price. Compatibility Report "
        "is ignored. Percent options stay percents. The unfinished "
        "percent-off line is not published."
    ),
    "Yoder's Rocker Shop": (
        "Wholesale. The sheet is titled Wholesale Pricelist 2025. Each wood "
        "column keeps its own amount. The unfinished percent-off note is "
        "not published. Dollar glass options are marked up once."
    ),
    "Yoder's Woodworking": (
        "Wholesale. The hidden Wholesale sheet is the price list. The "
        "visible Retail sheet adds a markup on top of those cells. "
        "Unfinished rows are not published. Dollar adds are marked up once."
    ),
}

_WOOD_WORD = re.compile(
    r"\b(?:oak|maple|hickory|cherry|qswo|walnut|elm|aspen)\b",
    re.I,
)
_CODE_CELL = re.compile(
    r"^(?:"
    r"[A-Za-z]{1,6}[-\s]?\d[\w-]*"
    r"|\d{1,2}-\d[\w-]*(?:\s+(?:Rd|Lt|En|Mag))?"
    r"|\d{2}\s+[A-Z]{2}"
    r")(?:\s+(?:"
    r"[A-Za-z]{1,6}[-\s]?\d[\w-]*"
    r"|\d{1,2}-\d[\w-]*(?:\s+(?:Rd|Lt|En|Mag))?"
    r"|\d{2}\s+[A-Z]{2}"
    r"))*$",
    re.I,
)
_FRAC = re.compile(r"(\d)(1/8|1/4|1/2|3/8|3/4|5/8|7/8)")
_PRICELIST_YEAR = re.compile(r"\bpricelist\s+(20\d{2})\b", re.I)
_MONTH = re.compile(
    r"\b(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|"
    r"jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|"
    r"dec(?:ember)?)\b",
    re.I,
)
_WOOD_LEGEND = {
    "oakbrmaple",
    "ambrosia",
    "rusticcherry",
    "rusticqsw",
    "rusticqsw o",
}
# A rocker price column ends a wood name on one of these words. Modifiers
# such as Red, QS, Rustic, and Wormy stay with the species that follows.
_WOOD_SPECIES = frozenset(
    {"oak", "maple", "hickory", "cherry", "elm", "walnut", "aspen", "qswo"}
)
_HEADER_WORDS = {"description", "item", "itemno", "itemnumber"}
_UPCHARGE_ROWS = 19


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261214_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """PDF knobs for this day pack only.

    A table of three or fewer columns otherwise starts on a fresh page, so
    the style heading is left at the bottom of the previous page. These
    lists keep that table on the current page, with the heading.
    """
    if not is_day_pack_builder(builder_name):
        return {}
    return {
        "empty_table_cells_as_dash": False,
        "percent_cells_are_values": True,
        "fit_stacked_header_words": True,
        "fresh_narrow_page": False,
    }


def infer_for_viztech_files(files: list) -> date | None:
    """Newest filename stamp, or a year printed as ``Pricelist 2025``.

    ``_0926`` is September 1, 2026. ``_0126`` is January 1, 2026. A title
    ``Wholesale Pricelist 2025`` with no month is January 1, 2025. A bare
    catalog year that is not on a pricelist title is not a day.
    """
    found: list[date] = []
    stamped = _pack_infer(files)
    if stamped is not None:
        found.append(stamped)
    for path in files:
        if not path.is_file():
            continue
        try:
            book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        except Exception:
            continue
        try:
            for name in book.sheetnames:
                if _letters(name) == "compatibilityreport":
                    continue
                ws = book[name]
                limit = min(ws.max_row or 1, 40)
                for row in ws.iter_rows(max_row=limit, max_col=8, values_only=True):
                    for cell in row:
                        if not isinstance(cell, str):
                            continue
                        match = _PRICELIST_YEAR.search(cell)
                        if match and not _MONTH.search(cell):
                            found.append(date(int(match.group(1)), 1, 1))
        finally:
            book.close()
    return max(found) if found else None


def _fix_fraction(text: str) -> str:
    return _FRAC.sub(r"\1 \2", text)


def _drop_source(text: str) -> bool:
    raw = _flat(text)
    if not raw:
        return True
    if re.search(r"\bunfinished\b|\bunf\b", raw, re.I):
        return True
    if re.search(r"\b(?:call\s+for|contact\s+us|wholesale|dealer)\b", raw, re.I):
        return True
    if re.search(
        r"\b(?:ph\b|fx\b|fax|phone|voice\s*mail|township\s+road|per\s+month|"
        r"bills\s+over|password|portal|viztech)\b",
        raw,
        re.I,
    ):
        return True
    if re.search(r"\b(?:OH|IN)\s+\d{5}\b", raw):
        return True
    if re.search(r"\b\d{3,5}\s+[A-Za-z].*(?:road|rd|street|st)\b", raw, re.I):
        return True
    return False


def _plain(text: str) -> str:
    raw = _fix_fraction(_flat(text))
    raw = raw.replace("\u2019", "'").replace("\u2018", "'")
    raw = re.sub(r"\s+", " ", raw).strip(" ,;/-")
    if not raw or _drop_source(raw):
        return ""
    if re.search(r"\bprice\s*list\b|\bpricelist\b", raw, re.I):
        return ""
    return raw


def _is_code(text: str) -> bool:
    raw = " ".join(_flat(text).split())
    if not raw or len(raw) > 48:
        return False
    if re.search(
        r"\b(?:sofa|loveseat|chair|table|recliner|ottoman|available|leather|door|desk)\b",
        raw,
        re.I,
    ):
        return False
    return _CODE_CELL.fullmatch(raw) is not None


def _item_text(text: str) -> str:
    raw = " ".join(_flat(text).split())
    parts = [part.strip() for part in re.split(r"\s{2,}|\s+(?=\d{1,2}-\d)", raw) if part.strip()]
    if len(parts) > 1 and all(_is_code(part) or _CODE_CELL.fullmatch(part) for part in parts):
        return ", ".join(parts)
    return raw


def _money(amount: Decimal, multiplier: float | Decimal) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _cell_amount(cell) -> Decimal | None:
    return _shown_amount(cell.value, getattr(cell, "number_format", None))


def _signed_amount(cell) -> Decimal | None:
    """A negative cell is a credit. Zero and text are not prices."""
    value = cell.value
    if not _is_number(value):
        return None
    shown = _shown_amount(abs(value), getattr(cell, "number_format", None))
    if shown is None:
        return None
    if _decimal(value) < 0:
        return -shown
    return shown


def _signed_money(amount: Decimal, multiplier: float | Decimal) -> str:
    if amount < 0:
        shown = _money(-amount, multiplier)
        return f"-{shown}" if shown else ""
    return _money(amount, multiplier)


class _Grid:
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
        if not any("$" in cell or cell.endswith("%") or cell == "No upcharge" for cell in cells):
            return
        if not self.open:
            self.out.append(ProcessedRow(RowKind.WIDE, list(self.header)))
            self.open = True
        width = len(self.header)
        padded = list(cells) + [""] * (width - len(cells))
        self.out.append(ProcessedRow(RowKind.WIDE, padded[:width]))

    def heading(self, title: str) -> None:
        cleaned = _plain(title)
        if not cleaned:
            return
        if len(cleaned) > 90:
            cleaned = cleaned[:87].rstrip(" ,") + "..."
        if self.out and self.out[-1].kind == RowKind.SUBHEAD and self.out[-1].cells == [cleaned]:
            return
        # The shared builder leaves a heading behind when the next table
        # opens on a new page. A fresh section keeps that heading with the table.
        if any(row.kind == RowKind.WIDE for row in self.out) and self.out[-1].kind not in (
            RowKind.SECTION,
            RowKind.SUBHEAD,
        ):
            self.out.append(ProcessedRow(RowKind.SECTION, ["Price list"]))
        self.open = False
        self.out.append(ProcessedRow(RowKind.SUBHEAD, [cleaned]))

    def note(self, text: str) -> None:
        cleaned = _flat(text)
        if not cleaned or _drop_source(cleaned):
            return
        key = cleaned.casefold()
        if key in self.seen:
            return
        self.seen.add(key)
        self.open = False
        self.out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _values(ws: Worksheet, row: int, cols: range) -> dict[int, object]:
    found: dict[int, object] = {}
    for col in cols:
        value = ws.cell(row, col).value
        if value is None or (isinstance(value, str) and not value.strip()):
            continue
        found[col] = value
    return found


def _text_at(values: dict[int, object], col: int) -> str:
    value = values.get(col)
    if isinstance(value, str):
        return value
    return ""


# --- Basis -----------------------------------------------------------------


def _workbook_flags(path) -> dict[str, bool]:
    flags = {
        "wholesale_sheet": False,
        "retail_refs_wholesale": False,
        "visible_wholesale": False,
        "visible_retail_title": False,
    }
    book = openpyxl.load_workbook(path, data_only=False)
    try:
        for name in book.sheetnames:
            if _letters(name) == "wholesale":
                flags["wholesale_sheet"] = True
            if _letters(name) == "compatibilityreport":
                continue
            ws = book[name]
            chunks: list[str] = []
            refs = False
            for row in ws.iter_rows(max_row=min(ws.max_row or 1, 80), max_col=12):
                for cell in row:
                    value = cell.value
                    if isinstance(value, str) and value.strip():
                        if value.startswith("=") and "wholesale!" in value.casefold().replace(" ", ""):
                            refs = True
                        elif not value.startswith("="):
                            chunks.append(value)
            blob = "\n".join(chunks)
            if _letters(name) == "retail" and refs:
                flags["retail_refs_wholesale"] = True
            if getattr(ws, "sheet_state", "visible") != "visible":
                continue
            if re.search(r"\bwholesale\b", blob, re.I):
                flags["visible_wholesale"] = True
            if re.search(r"\bretail\s+price\s+list\b", blob, re.I):
                flags["visible_retail_title"] = True
    finally:
        book.close()
    return flags


def detect_basis(path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    if not is_day_pack_builder(builder_name):
        return "unknown"
    try:
        flags = _workbook_flags(path)
    except Exception:
        return "unknown"
    if flags["wholesale_sheet"] and flags["retail_refs_wholesale"]:
        return "wholesale"
    if flags["visible_wholesale"] and not flags["visible_retail_title"]:
        return "wholesale"
    if flags["visible_retail_title"] and not flags["wholesale_sheet"]:
        return "retail"
    if flags["visible_wholesale"]:
        return "wholesale"
    return "unknown"


def _applied_multiplier(multiplier: float, basis: str) -> float:
    if basis != "wholesale":
        return 1.0
    return multiplier


# --- Y&T Woodcraft ---------------------------------------------------------


def _rocker_price_header(text: object) -> str:
    """Name each wood in one Rocker Shop price column.

    The sheet packs several species into a cell, split by a line break or
    by a wide gap, and glues ``Rust.Cherry``. A slash keeps the shared
    header from stacking every word on its own line. Each column is still
    one price.
    """
    source = str(text or "").replace("\u2019", "'").replace("\u2018", "'")
    source = re.sub(r"\bRust\.(?=\s*[A-Za-z])", "Rustic ", source, flags=re.I)
    words = [word.strip(" ,") for word in re.split(r"\s+", source) if word.strip(" ,")]
    woods: list[str] = []
    buf: list[str] = []
    for word in words:
        buf.append(word)
        if word.casefold() in _WOOD_SPECIES:
            woods.append(" ".join(buf))
            buf = []
    if buf:
        woods.append(" ".join(buf))
    if not woods:
        return "Price"
    # One wood per line. A slash string is wider than the column and wraps
    # a name into the next wood.
    return "\n".join(woods)


def _wood_header(text: object) -> str:
    """Keep woods that were separated by a line break or a wide space together."""
    raw = _flat(str(text or "")).replace("\u2019", "'")
    # _flat collapses newlines. Split the original on breaks and wide gaps.
    source = str(text or "").replace("\u2019", "'").replace("\u2018", "'")
    groups = [
        re.sub(r"\s+", " ", part).strip(" ,")
        for part in re.split(r"[\r\n]+| {2,}", source)
        if part and part.strip()
    ]
    cleaned: list[str] = []
    for group in groups:
        group = re.sub(r"\b(?:wholesale|unfinished|dealer|approx\.?)\b", "", group, flags=re.I)
        group = re.sub(r"\s+", " ", group).strip(" ,")
        if group:
            cleaned.append(group)
    if not cleaned:
        return _clean_label(raw) or "Price"
    if len(cleaned) == 1:
        return cleaned[0]
    from scripts.viztech_day20261212 import _header_width

    lines = list(cleaned)
    while len(lines) > 1 and _header_width(lines[0]) + 1 < max(
        _header_width(line) for line in lines[1:]
    ):
        merged = f"{lines[0]} {lines[1]}"
        if _header_width(merged) > 150 and _header_width(lines[0]) >= _header_width(lines[1]):
            break
        lines = [merged, *lines[2:]]
    return "\n".join(lines)


def _option_label(text: str) -> str:
    raw = _plain(text)
    if not raw:
        return ""
    raw = raw.replace("*", ",")
    raw = re.sub(r"\bR-\s*", "Rustic ", raw)
    raw = re.sub(r"\s+,", ",", raw)
    raw = re.sub(r",\s*,", ", ", raw)
    raw = re.sub(r"\s+", " ", raw).strip(" ,")
    return raw


def _read_option_block(ws: Worksheet, start: int, multiplier: float) -> tuple[int, list[tuple[str, str]]]:
    """Return the last row consumed and rendered option lines."""
    lines: list[tuple[str, str]] = []
    blank = 0
    end = start
    for row in range(start, (ws.max_row or start) + 1):
        values = _values(ws, row, range(6, 10))
        if not values:
            blank += 1
            if blank >= 2 and row > start:
                break
            continue
        blank = 0
        end = row
        label = _option_label(_text_at(values, 6))
        if _letters(label) in {
            "customersuppliedfabric",
            "heartlandqualityfabricationupcharge",
            "leatherseatingupcharge",
            "sofa",
            "loveseat",
            "chair",
            "ottoman",
            "recliner",
        }:
            break
        side = _text_at(values, 9)
        amount_cell = ws.cell(row, 8)
        amount = _cell_amount(amount_cell) if 8 in values and _is_number(values.get(8)) else None
        if not label and not side and amount is None:
            continue
        if label and _drop_source(label):
            continue
        if re.search(r"\bunfinished\b", f"{label} {side}", re.I):
            continue
        if _letters(label) == "options":
            continue
        if amount is not None:
            unit = ""
            if side and "%" not in side and _letters(side) not in {"upcharge", "noupgharge"}:
                unit = _plain(side)
            price = _money(amount, multiplier)
            if not price:
                continue
            suffix = f", {unit}" if unit else ""
            lines.append(("row", f"{label}{suffix}".strip(), price))
            continue
        percent = re.search(r"(\d+(?:\.\d+)?)\s*%", side or "")
        if side and re.search(r"no\s+upcharge", side, re.I):
            lines.append(("row", label, "No upcharge"))
            continue
        if percent and label:
            lines.append(("row", label, f"{percent.group(1)}%"))
            continue
        if label and not side and amount is None and label.isupper():
            lines.append(("head", label.title(), ""))
            continue
        if label:
            lines.append(("note", label, ""))
    return end, lines


def _emit_options(grid: _Grid, lines: list[tuple[str, str, str]], seen: list[dict[str, str]]) -> None:
    """Publish a schedule once. A shorter repeat is skipped.

    A later schedule that only adds lines publishes the new lines. A later
    schedule that changes a percent or a dollar publishes in full, because
    those amounts are not the earlier schedule.
    """
    body = [(kind, label, value) for kind, label, value in lines if kind != "head" and label]
    if not body:
        return
    current = {label: value for _, label, value in body}
    if any(current.items() <= prev.items() for prev in seen):
        return
    known: dict[str, str] = {}
    for prev in seen:
        known.update(prev)
    changed = any(label in known and known[label] != value for label, value in current.items())
    if changed or not seen:
        chosen = lines
    else:
        novel = {(label, value) for label, value in current.items() if known.get(label) != value}
        chosen = []
        pending: tuple[str, str, str] | None = None
        pending_used = False
        for kind, label, value in lines:
            if kind == "head":
                pending = (kind, label, value)
                pending_used = False
                continue
            if (label, value) not in novel:
                continue
            if pending is not None and not pending_used:
                chosen.append(pending)
                pending_used = True
            chosen.append((kind, label, value))
        if not chosen:
            return
    seen.append(current)
    grid.heading("Options")
    for kind, label, value in chosen:
        if kind == "head":
            grid.heading(label)
            continue
        if kind == "note":
            grid.note(label)
            continue
        grid.set_header(["Option", "Amount"])
        grid.add([label, value])


def _upcharge_signature(ws: Worksheet, start: int) -> frozenset[tuple[int, int, str]]:
    pairs: list[tuple[int, int, str]] = []
    for rel in range(_UPCHARGE_ROWS):
        row = start + rel
        if row > (ws.max_row or row):
            break
        for col in range(1, 10):
            amount = _signed_amount(ws.cell(row, col))
            if amount is not None:
                pairs.append((rel, col, format(amount, "f")))
    return frozenset(pairs)


def _pretty_header(text: str) -> str:
    raw = _flat(text)
    key = _letters(raw)
    special = {
        "leatherupchg": "Leather upcharge",
        "leatherwupchg": "Leather",
        "fabric": "Fabric",
        "leather": "Leather",
        "libertymission": "Liberty Mission",
        "standard": "Standard",
        "premcrytonrevolution": "Prem Cryton Revolution",
        "armcoversperset": "Arm covers per set",
        "replacementcushions": "Replacement cushions",
        "seatcoversonly": "Seat covers",
    }
    if key in special:
        return special[key]
    if raw.isupper():
        return raw.title()
    return _plain(raw) or raw


def _emit_upcharge(ws: Worksheet, start: int, multiplier: float, grid: _Grid) -> None:
    def amount(rel: int, col: int) -> Decimal | None:
        return _cell_amount(ws.cell(start + rel, col))

    def text(rel: int, col: int) -> str:
        value = ws.cell(start + rel, col).value
        return value if isinstance(value, str) else ""

    left_b = _pretty_header(text(1, 2) or "Leather")
    left_c = _pretty_header(text(1, 3) or "Liberty Mission")
    right_g = _pretty_header(text(1, 7) or "Standard")
    right_h = _pretty_header(text(1, 8) or "Prem Cryton Revolution")
    grid.heading("Leather seating upcharge")
    grid.set_header(["Piece", left_b, left_c])
    for rel in range(2, 6):
        piece = _plain(text(rel, 1))
        prices = [amount(rel, 2), amount(rel, 3)]
        if not piece or not any(prices):
            continue
        grid.add([piece, *[_money(price, multiplier) if price is not None else "" for price in prices]])
    grid.heading("Heartland and Quality Fabrication upcharge")
    grid.set_header(["Piece", right_g, right_h])
    for rel in range(2, 6):
        piece = _plain(text(rel, 6))
        prices = [amount(rel, 7), amount(rel, 8)]
        if not piece or not any(prices):
            continue
        grid.add([piece, *[_money(price, multiplier) if price is not None else "" for price in prices]])

    classic_b = _pretty_header(text(8, 2) or "Fabric")
    classic_c = _pretty_header(text(8, 3) or "Leather")
    grid.heading("Classic seating upcharges")
    grid.set_header(["Piece", classic_b, classic_c])
    for rel in range(9, 13):
        piece = _plain(text(rel, 1))
        prices = [amount(rel, 2), amount(rel, 3)]
        if not piece or not any(prices):
            continue
        grid.add([piece, *[_money(price, multiplier) if price is not None else "" for price in prices]])
    grid.heading("Customer supplied fabric")
    grid.set_header(["Piece", "Yards", "Price"])
    for rel in range(8, 12):
        piece = _plain(text(rel, 6))
        yards = _plain(text(rel, 7))
        price = _signed_amount(ws.cell(start + rel, 8))
        if not piece or price is None:
            continue
        grid.add([piece, yards, _signed_money(price, multiplier)])

    arm = amount(15, 4)
    arm_label = _pretty_header(text(14, 3) or "Arm covers per set")
    if arm is not None and arm_label:
        grid.note(f"{arm_label}, {_money(arm, multiplier)}")

    grid.heading("Reclining sofa and loveseat")
    grid.set_header(["Piece", "Leather upcharge", "Leather"])
    for rel in range(16, 19):
        piece = _plain(text(rel, 1))
        leather_up = amount(rel, 2)
        leather = amount(rel, 4) if _letters(text(rel, 3)) == "leather" else None
        if not piece or (leather_up is None and leather is None):
            continue
        grid.add(
            [
                piece,
                _money(leather_up, multiplier) if leather_up is not None else "",
                _money(leather, multiplier) if leather is not None else "",
            ]
        )
    grid.heading("Replacement cushions and seat covers")
    grid.set_header(["Piece", "Replacement cushion", "Seat cover"])
    for rel in range(15, 19):
        piece = _plain(text(rel, 6))
        cushion = amount(rel, 7)
        cover = amount(rel, 9)
        if not piece or (cushion is None and cover is None):
            continue
        grid.add(
            [
                piece,
                _money(cushion, multiplier) if cushion is not None else "",
                _money(cover, multiplier) if cover is not None else "",
            ]
        )


def _yt_item_desc(a: object, b: object, c: object) -> tuple[str, str]:
    items: list[str] = []
    desc: list[str] = []
    if isinstance(a, int) and not isinstance(a, bool):
        items.append(str(a))
    elif isinstance(a, str) and _is_code(a):
        items.append(_item_text(a))
    elif isinstance(a, str) and _plain(a):
        desc.append(_plain(a))
    if isinstance(b, str) and _is_code(b):
        items.append(_item_text(b))
    elif isinstance(b, str):
        cleaned = _plain(b)
        if cleaned:
            desc.append(cleaned)
    if isinstance(c, str):
        cleaned = _plain(c)
        if cleaned and not re.search(r"not available|no seating", cleaned, re.I):
            desc.append(cleaned)
    return ", ".join(items), ", ".join(desc)


def _parse_yt(path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    grid = _Grid()
    try:
        ws = book["Wholesale"] if "Wholesale" in book.sheetnames else None
        if ws is None:
            return []
        spans = {
            row
            for start in range(1, (ws.max_row or 1) + 1)
            if isinstance(ws.cell(start, 1).value, str)
            and "LEATHER SEATING" in ws.cell(start, 1).value.upper()
            for row in range(start, start + _UPCHARGE_ROWS)
        }
        option_seen: list[dict[str, str]] = []
        upcharge_seen: list[frozenset] = []
        price_label = "Price"
        prime_noted = False
        option_until = 0
        for row in range(1, (ws.max_row or 1) + 1):
            if row in spans and not (
                isinstance(ws.cell(row, 1).value, str)
                and "LEATHER SEATING" in str(ws.cell(row, 1).value).upper()
            ):
                continue
            values = _values(ws, row, range(1, 10))
            label_f = _text_at(values, 6)
            if row > option_until and _letters(label_f) == "options":
                option_until, lines = _read_option_block(ws, row, multiplier)
                _emit_options(grid, lines, option_seen)
            if (
                isinstance(ws.cell(row, 1).value, str)
                and "LEATHER SEATING" in str(ws.cell(row, 1).value).upper()
            ):
                signature = _upcharge_signature(ws, row)
                if signature and not any(signature <= prev for prev in upcharge_seen):
                    upcharge_seen.append(signature)
                    _emit_upcharge(ws, row, multiplier, grid)
                continue
            d_value = values.get(4)
            if isinstance(d_value, str) and _letters(d_value) in _WOOD_LEGEND:
                if not prime_noted:
                    grid.note(
                        "Prime price covers Oak / Brown Maple, Ambrosia, "
                        "Rustic Cherry, and Rustic QSWO."
                    )
                    prime_noted = True
                price_label = "Price"
                continue
            if isinstance(d_value, str) and _letters(d_value) == "fabric":
                price_label = "Fabric"
            amount = _cell_amount(ws.cell(row, 4))
            a_text = _text_at(values, 1)
            b_text = _text_at(values, 2)
            if amount is not None and not a_text and re.search(r"\badd\b", b_text, re.I):
                shown = customer_text(f"{_flat(b_text)} {_money(amount, 1)}", multiplier)
                if shown:
                    grid.note(shown)
                continue
            if amount is not None and isinstance(values.get(2), (int, float)):
                continue
            if amount is not None:
                item, desc = _yt_item_desc(values.get(1), values.get(2), values.get(3))
                raw_bits = " ".join(
                    _flat(value)
                    for value in (values.get(1), values.get(2), values.get(3))
                    if isinstance(value, str)
                )
                if not item or re.search(r"\bunfinished\b", raw_bits, re.I):
                    continue
                grid.set_header(["Item", "Description", price_label])
                grid.add([item, desc, _money(amount, multiplier)])
                continue
            if not a_text or _is_code(a_text) or _letters(a_text) in _HEADER_WORDS:
                continue
            if isinstance(d_value, str) and _letters(d_value) == "fabric":
                heading = _plain(a_text)
                if heading:
                    grid.heading(heading)
                continue
            heading = _plain(a_text)
            if heading:
                grid.heading(heading)
            side = _text_at(values, 3)
            if side and re.search(r"no seating|wallhugger|no upcharge", side, re.I):
                note = customer_text(side, multiplier)
                if note:
                    grid.note(note)
    finally:
        book.close()
    return grid.out


# --- Yoder's Rocker Shop ---------------------------------------------------


def _parse_rocker(path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    grid = _Grid()
    try:
        ws = book[book.sheetnames[0]]
        header_at = None
        for row in range(1, (ws.max_row or 1) + 1):
            if _letters(ws.cell(row, 1).value) in {"item", "itemno"} and _letters(
                ws.cell(row, 2).value
            ) in {"description", "desc"}:
                header_at = row
                break
        if header_at is None:
            return []
        labels = []
        for col in range(3, 6):
            labels.append(_rocker_price_header(ws.cell(header_at, col).value))
        grid.set_header(["Item", "Description", *labels])
        for row in range(header_at + 1, (ws.max_row or 1) + 1):
            values = _values(ws, row, range(1, 6))
            amounts = [_cell_amount(ws.cell(row, col)) for col in range(3, 6)]
            a_text = _text_at(values, 1)
            b_text = _text_at(values, 2)
            blob = " ".join(_flat(values.get(col, "")) for col in range(1, 6) if col in values)
            if any(amounts):
                if _drop_source(blob):
                    continue
                item = _flat(a_text)
                desc = _plain(b_text)
                if not item:
                    continue
                grid.add(
                    [
                        item,
                        desc,
                        *[_money(amount, multiplier) if amount is not None else "" for amount in amounts],
                    ]
                )
                continue
            note_src = b_text or a_text
            if not note_src or _drop_source(note_src):
                continue
            if _letters(note_src) in {"bookcases", "winecabinets"} or (
                a_text and not b_text and len(_flat(a_text)) < 40
            ):
                grid.heading(a_text or note_src)
                continue
            shown = customer_text(note_src, multiplier)
            if shown:
                grid.note(shown)
    finally:
        book.close()
    return grid.out


# --- Yoder's Woodworking ---------------------------------------------------


def _yww_code(text: str) -> bool:
    return bool(re.fullmatch(r"S-?\d+[A-Z]?", _flat(text), re.I))


def _is_wood_label(text: str) -> bool:
    raw = _flat(text)
    if not raw or len(raw) > 48:
        return False
    if re.search(r"\b(?:add|option|only|table|desk|cabinet|center)\b", raw, re.I):
        return False
    return _WOOD_WORD.search(raw) is not None


def _parse_yww(path, multiplier: float) -> list[ProcessedRow]:
    book = openpyxl.load_workbook(path, data_only=False)
    grid = _Grid()
    try:
        ws = book["Wholesale"] if "Wholesale" in book.sheetnames else None
        if ws is None:
            return []
        woods: list[tuple[int, str]] = []
        only_col: int | None = None
        single_price = False
        for row in range(1, (ws.max_row or 1) + 1):
            values = _values(ws, row, range(1, 9))
            if not values:
                continue
            texts = [(col, value) for col, value in values.items() if isinstance(value, str)]
            blob = " ".join(_flat(value) for _, value in texts)
            if _drop_source(blob) and not any(_cell_amount(ws.cell(row, col)) for col in range(3, 9)):
                continue
            numbers = {
                col: amount
                for col in range(3, 9)
                if (amount := _cell_amount(ws.cell(row, col))) is not None
            }
            wood_labels = [(col, value) for col, value in texts if _is_wood_label(value)]
            only = [(col, value) for col, value in texts if re.search(r"\bONLY\b", value)]
            adds = [
                value
                for _, value in texts
                if re.search(r"\badd\b", value, re.I) and re.search(r"\$\s*\d", value)
            ]
            a_text = _text_at(values, 1)
            if not numbers and only and len(wood_labels) <= 1:
                label = _plain(only[0][1])
                if label:
                    grid.heading(label)
                only_col = only[0][0]
                woods = []
                single_price = False
                continue
            if not numbers and len(wood_labels) >= 2:
                woods = [(col, _wood_header(value)) for col, value in wood_labels]
                only_col = None
                single_price = False
                if a_text and not _is_wood_label(a_text) and _letters(a_text) not in _HEADER_WORDS:
                    heading = _plain(a_text)
                    if heading:
                        grid.heading(heading)
                continue
            if not numbers and a_text and re.search(r"any wood", a_text, re.I):
                heading = _plain(a_text)
                if heading:
                    grid.heading(heading)
                single_price = True
                woods = []
                only_col = None
                for extra in adds:
                    shown = customer_text(extra, multiplier)
                    if shown:
                        grid.note(shown)
                continue
            if not numbers and adds:
                for extra in adds:
                    shown = customer_text(extra, multiplier)
                    if shown:
                        grid.note(shown)
                continue
            if numbers:
                if re.search(r"\bunfinished\b", blob, re.I):
                    continue
                item = ""
                desc = ""
                b_text = _text_at(values, 2)
                if _yww_code(a_text):
                    item = _flat(a_text)
                    desc = _plain(b_text)
                elif b_text:
                    desc = _plain(b_text)
                elif a_text:
                    desc = _plain(a_text)
                if only_col is not None:
                    columns = [(only_col, "Price")]
                elif single_price or not woods:
                    columns = [(col, "Price") for col in sorted(numbers)]
                else:
                    columns = woods
                cells_prices: list[str] = []
                labels: list[str] = []
                any_price = False
                for col, label in columns:
                    labels.append(label)
                    amount = numbers.get(col)
                    if amount is None:
                        cells_prices.append("")
                        continue
                    any_price = True
                    cells_prices.append(_money(amount, multiplier))
                if not any_price or not (item or desc):
                    continue
                if item:
                    grid.set_header(["Item", "Description", *labels])
                    grid.add([item, desc, *cells_prices])
                else:
                    grid.set_header(["Description", *labels])
                    grid.add([desc, *cells_prices])
                continue
            if a_text and _letters(a_text) not in _HEADER_WORDS and not _yww_code(a_text):
                if _letters(a_text) in {"yoderswoodworking", "yodersrockershop", "ytwoodcraft"}:
                    continue
                heading = _plain(a_text)
                if heading:
                    grid.heading(heading)
    finally:
        book.close()
    return grid.out


# --- Dispatch --------------------------------------------------------------


def _parse_file(path, builder_name: str, multiplier: float) -> list[ProcessedRow]:
    key = normalize_builder_name(builder_name).casefold()
    if key == "y&t woodcraft":
        return _parse_yt(path, multiplier)
    if key == "yoder's rocker shop":
        return _parse_rocker(path, multiplier)
    if key == "yoder's woodworking":
        return _parse_yww(path, multiplier)
    return []


def _file_section(path) -> str:
    return "Price list"


def merge_builder_files(paths, *, builder_name: str, multiplier: float) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key not in {name.casefold() for name in DAY20261214_PROFILE_BUILDERS}:
        return ViztechBuildResult([], [], [], [f"No day20261214 handler for {builder_name}"])
    title = f"{normalize_builder_name(builder_name)} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in paths:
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
