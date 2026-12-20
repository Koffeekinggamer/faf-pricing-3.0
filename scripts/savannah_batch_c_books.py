"""Savannah Batch C retail books.

Rebuilds six finished-price PDFs from staged dealer workbooks:
Y&T Woodcraft, Five Star Tables, Meadow Lane Furniture,
Meadow Lane Wood, Millwood Quality Furniture, and Old Town Oak.
Retail is ceil(wholesale x 2.7) once, in whole dollars. Percent
adders stay percentages. Sources stay outside git.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Iterable

import openpyxl

from scripts.builders_data import load_builders, save_builders
from scripts.dealer_book import ProcessedRow, RowKind
from scripts.five_star_book import process_five_star_workbooks

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-19"
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/savannah-batch-c")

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
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|suggested|unfinished|quick\s*ships?|quickships?)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|\bcontact\b",
    re.I,
)
_PLACEHOLDER_RE = re.compile(r"^[\s\-–—−.]+$")
_NA_RE = re.compile(r"^(?:n/?a|n/?c|nc|none)$", re.I)
_MONEY_TEXT_RE = re.compile(r"\$\s*([\d,]+(?:\.\d+)?)")
_PERCENT_TEXT_RE = re.compile(r"(-?\d+(?:\.\d+)?)\s*%")
_NUMERIC_TEXT_RE = re.compile(r"^-?\$?[\d,]+(?:\.\d+)?$")
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|ftp access|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"apple creek|lautenschlager|harrison road|baltic|"
    r"topeka|purchase order|payment terms|finance charg|net\s*\d+|"
    r"enter markup|markup percentage|add markup|"
    r"unfinished deduct|all unfinished|unfinished product|"
    r"call for|contact us|please contact|please call|"
    r"quick\s*ship|quickship|"
    r"credit application|tax exemption"
    r")",
    re.I,
)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "yt",
        "name": "Y&T Woodcraft",
        "pdf": "sheets/Y_T_Woodcraft.pdf",
        "title": "Y&T Woodcraft Retail Price List",
        "subtitle": "Effective Sep 1, 2026",
    },
    {
        "key": "five_star",
        "name": "Five Star Tables",
        "pdf": "sheets/Five_Star_Tables.pdf",
        "title": "Five Star Tables Retail Price List",
        "subtitle": "Effective May 1, 2026",
    },
    {
        "key": "mlf",
        "name": "Meadow Lane Furniture",
        "pdf": "sheets/Meadow_Lane_Furniture.pdf",
        "title": "Meadow Lane Furniture Retail Price List",
        "subtitle": "Effective Nov 1, 2026",
    },
    {
        "key": "mlw",
        "name": "Meadow Lane Wood",
        "pdf": "sheets/Meadow_Lane_Wood.pdf",
        "title": "Meadow Lane Wood Retail Price List",
        "subtitle": "Effective Mar 1, 2026",
    },
    {
        "key": "millwood",
        "name": "Millwood Quality Furniture",
        "pdf": "sheets/Millwood_Quality_Furniture.pdf",
        "title": "Millwood Quality Furniture Retail Price List",
        "subtitle": "Effective Jun 1, 2026",
    },
    {
        "key": "oto",
        "name": "Old Town Oak",
        "pdf": "sheets/Old_Town_Oak.pdf",
        "title": "Old Town Oak Retail Price List",
        "subtitle": "Effective Mar 16, 2026",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}

YT_PRIME_HEADER = "Prime: Oak / Brown Maple, Ambrosia, Rustic Cherry, Rustic QSWO"
FIVE_STAR_OAK_NOTE = (
    "Tables are priced in Oak. Other wood species add to the Oak price."
)
FIVE_STAR_SAW_NOTE = "Prices reflect Wormy Maple wood species."
MLF_WOODS = (
    "Red Oak, Br. Maple",
    "Rustic Cherry, Sap Cherry, Rustic QSWO, Elm",
    "Cherry, Rustic Hickory, Hickory, R. Walnut",
    "QSWO, White Oak, Hard Maple",
)
MLW_WOODS = (
    "Oak",
    "Sap Cherry, Rustic Cherry, Rustic QSWO, Brown Maple",
    "Rustic Hickory, Elm, Clear Hard Maple, Cherry, QSWO",
)
OTO_WOODS = (
    "Sap Cherry, Red Oak, Wormy Maple",
    "Brown Maple",
    "Grey Elm, Cherry, Hickory, H. Maple",
    "White Oak, QSWO",
)
_MLF_SKIP_SHEETS = {
    "front cover",
    "page 2 (2)",
    "notes",
    "cr apl",
    "tax",
    "display center",
}
_YT_OPTION_HEADS = {
    "options",
    "wood species",
    "finishing",
    "shelves",
    "doors",
    "drawers",
    "lites plugs",
    "cabinets tables",
    "bookcases",
    "customization",
}


def retail_ceil(
    amount: Decimal | int | float | str,
    multiplier: Decimal | float | str | None = None,
) -> int:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    mult = MULTIPLIER if multiplier is None else Decimal(str(multiplier))
    return int((value * mult).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str, multiplier=None) -> str:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    priced = retail_ceil(abs(value), multiplier)
    if value < 0:
        return f"-${priced:,}"
    return f"${priced:,}"


def builder_by_key(key: str) -> dict[str, str]:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown Savannah Batch C builder {key!r} ({known})") from exc


def default_sources() -> dict[str, dict[str, Path]]:
    return {
        "yt": {
            "book": SOURCE_ROOT / "yt-woodcraft" / "YTWC_2026_Pricelist_0926.xlsx",
        },
        "five_star": {
            "dining": SOURCE_ROOT
            / "five-star-tables"
            / "FST_2026_Dining_Pricelist_0326-1.xlsx",
            "saw": SOURCE_ROOT
            / "five-star-tables"
            / "FST_2026_Saw_Marked_Pricelist_0326.xlsx",
        },
        "mlf": {
            "book": SOURCE_ROOT
            / "meadow-lane-furniture"
            / "MLF_2026_Pricelist_1126.xlsx",
        },
        "mlw": {
            "book": SOURCE_ROOT
            / "meadow-lane-wood"
            / "MLWP_2026_Pricelist_0326.xlsx",
        },
        "millwood": {
            "book": SOURCE_ROOT
            / "millwood-quality-furniture"
            / "Millwood_ExcelPricelist_2026-Summer.xlsx",
        },
        "oto": {
            "book": SOURCE_ROOT / "old-town-oak" / "OTO_2026_Pricelist_0226.xlsx",
        },
    }


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%b %-d, %Y")
    if isinstance(value, date):
        return value.strftime("%b %-d, %Y")
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    text = text.replace("\u00a0", " ").replace("\u200b", "").replace("\uf074", " ")
    text = text.replace("\u2022", " ").replace("•", " ")
    text = text.replace("¼", " 1/4").replace("½", " 1/2").replace("¾", " 3/4")
    text = text.replace("⅛", " 1/8").replace("⅜", " 3/8").replace("⅝", " 5/8")
    text = text.replace("⅞", " 7/8")
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("‘", "'").replace("’", "'")
    text = text.replace("×", "x")
    text = re.sub(r"(?<=\d)\.[oO]{2}\b", ".00", text)
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", " ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"\s+,", ",", text)
    text = re.sub(r",\s*,+", ",", text)
    return text.strip(" ,")


def _stacked_cell(value: Any) -> str:
    if value is None:
        return ""
    raw = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [_clean_text(line) for line in raw.split("\n")]
    return "\n".join(line for line in lines if line)


def _norm(value: Any) -> str:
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
    if not text or not _NUMERIC_TEXT_RE.match(_clean_text(value).replace(" ", "")):
        return None
    try:
        return Decimal(text)
    except Exception:
        return None


def _is_number(value: Any) -> bool:
    return _as_decimal(value) is not None


def _percent_text(value: Decimal, *, stored_as_fraction: bool = False) -> str:
    raw = abs(value)
    pct = raw * Decimal(100) if stored_as_fraction or raw <= 1 else raw
    if pct == pct.to_integral_value():
        return f"{int(pct)}%"
    text = f"{pct:.4f}".rstrip("0").rstrip(".")
    return f"{text}%"


def _looks_percent(value: Any, number_format: str = "") -> bool:
    fmt = (number_format or "").lower()
    if "%" in fmt:
        return True
    number = _as_decimal(value)
    if number is None or number == 0:
        return False
    return abs(number) < 1


def _rewrite_note(text: str) -> str:
    t = _clean_text(text)
    if not t:
        return ""
    t = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", t)
    t = re.sub(r"(?i)\bquickships?\b", "", t)
    t = re.sub(r"(?i)\bnew\s*,?\s*", "", t)
    t = re.sub(r"(?i)\bcosts?\b", "price", t)
    t = re.sub(r"(?i)\bapprox(?:imate|imately)?\b\.?", "", t)
    t = re.sub(r"(?i)\bunfinished\b", "", t)
    t = re.sub(r"(?i)\bwholesale\b", "", t)
    t = re.sub(r"(?i)\bdealers?\b", "", t)
    t = re.sub(r"(?i)\bcall for\b.*$", "", t)
    t = re.sub(r"(?i)\bcontact us\b.*$", "", t)
    t = re.sub(r"(?i)\bplease call\b.*$", "", t)
    t = re.sub(r"(?i)to column d\b", "to the QSWO, White Oak, Hard Maple price", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;:-")
    t = re.sub(r"\(\s*\)", "", t).strip(" ,;:-")
    return t


def _keep_note(text: str) -> str:
    cleaned = _rewrite_note(text)
    if not cleaned:
        return ""
    if _FORBIDDEN_RE.search(cleaned):
        return ""
    if _SKIP_NOTE_RE.search(text) and not re.search(r"\$|\d+\s*%", cleaned):
        return ""
    if re.search(r"(?i)\b(?:phone|fax|password|passcode)\b", cleaned):
        return ""
    if re.search(r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b", cleaned):
        return ""
    return cleaned


def _price_cell(
    value: Any,
    multiplier: Decimal,
    *,
    number_format: str = "",
    percent: bool | None = None,
) -> str:
    if _is_blank(value):
        return ""
    text = _clean_text(value)
    if _PLACEHOLDER_RE.match(text) or set(text) <= {"-"}:
        return ""
    if _NA_RE.match(text):
        return "N/C" if "c" in text.casefold() else "N/A"
    if re.search(r"(?i)call for|contact", text):
        return ""
    if percent is True or (percent is None and _looks_percent(value, number_format)):
        number = _as_decimal(value)
        if number is None:
            match = _PERCENT_TEXT_RE.search(text)
            return f"{match.group(1).lstrip('-')}%" if match else ""
        return _percent_text(number, stored_as_fraction="%" in (number_format or ""))
    number = _as_decimal(value)
    if number is not None:
        if number == 0:
            return ""
        return format_retail(number, multiplier)
    money = _MONEY_TEXT_RE.search(text)
    if money:
        rewritten = _MONEY_TEXT_RE.sub(
            lambda m: format_retail(Decimal(m.group(1).replace(",", "")), multiplier),
            text,
        )
        return _keep_note(rewritten) or _rewrite_note(rewritten)
    return _keep_note(text)


def _transform_embedded_prices(text: str, multiplier: Decimal) -> str:
    raw = _clean_text(text)

    def _money(match: re.Match[str]) -> str:
        return format_retail(Decimal(match.group(1).replace(",", "")), multiplier)

    out = _MONEY_TEXT_RE.sub(_money, raw)

    def _bare(match: re.Match[str]) -> str:
        amount = Decimal(match.group(2))
        if amount >= 1:
            return f"{match.group(1)}{format_retail(amount, multiplier)}"
        return match.group(0)

    out = re.sub(
        r"(?i)((?:add|deduct)\s+)(\d+(?:\.\d+)?)\b(?!\s*%)",
        _bare,
        out,
    )
    return _keep_note(out) or _rewrite_note(out)


def _blank_outlier_prices(
    values: list[Any],
) -> tuple[list[Any], list[int]]:
    """Blank a source price that is more than 3x off its row neighbors.

    A neighbor only counts when it agrees with another priced cell in the
    row, so one bad middle price does not also blank the cells beside it.
    """
    numbers = [_as_decimal(v) for v in values]
    priced = [n for n in numbers if n is not None and n > 0]
    out = list(values)
    blanked: list[int] = []

    def reliable(index: int) -> bool:
        number = numbers[index]
        if number is None or number <= 0:
            return False
        if len(priced) <= 2:
            return True
        return any(
            other is not None
            and other > 0
            and other != number
            and number <= other * 3
            and other <= number * 3
            for other in priced
        )

    for i, number in enumerate(numbers):
        if number is None or number <= 0:
            continue
        neighbors: list[Decimal] = []
        if i > 0 and reliable(i - 1):
            neighbors.append(numbers[i - 1])
        if i + 1 < len(numbers) and reliable(i + 1):
            neighbors.append(numbers[i + 1])
        if not neighbors:
            continue
        high = all(number > (n * 3) for n in neighbors)
        low = all(n > (number * 3) for n in neighbors)
        if high or low:
            out[i] = None
            blanked.append(i)
    return out, blanked


@dataclass
class Cell:
    value: Any
    number_format: str = ""


@dataclass
class Grid:
    rows: list[list[Cell]]
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)
    name: str = ""

    @property
    def nrows(self) -> int:
        return len(self.rows)

    @property
    def ncols(self) -> int:
        return max((len(r) for r in self.rows), default=0)

    def cell(self, row: int, col: int) -> Cell:
        if row < 0 or col < 0 or row >= self.nrows:
            return Cell(None)
        line = self.rows[row]
        if col >= len(line):
            return Cell(None)
        return line[col]

    def raw(self, row: int, col: int) -> Any:
        return self.cell(row, col).value

    def text(self, row: int, col: int) -> str:
        return _clean_text(self.raw(row, col))

    def fmt(self, row: int, col: int) -> str:
        return self.cell(row, col).number_format


def load_xlsx(path: Path, *, include_hidden: bool = True) -> dict[str, Grid]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        grids: dict[str, Grid] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            if not include_hidden and ws.sheet_state != "visible":
                continue
            hidden_rows = {
                idx - 1 for idx, dim in ws.row_dimensions.items() if dim.hidden
            }
            hidden_cols = set()
            for letter, dim in ws.column_dimensions.items():
                if dim.hidden:
                    hidden_cols.add(
                        openpyxl.utils.column_index_from_string(letter) - 1
                    )
            rows: list[list[Cell]] = []
            max_col = min(ws.max_column or 1, 40)
            for r in range(1, (ws.max_row or 1) + 1):
                line: list[Cell] = []
                for c in range(1, max_col + 1):
                    cell = ws.cell(r, c)
                    line.append(Cell(cell.value, cell.number_format or ""))
                rows.append(line)
            grids[name] = Grid(rows, hidden_rows, hidden_cols, name)
        return grids
    finally:
        wb.close()


def _emit_title(out: list[ProcessedRow], spec: dict[str, str]) -> None:
    out.append(ProcessedRow(RowKind.TITLE, [spec["title"]]))
    out.append(ProcessedRow(RowKind.TITLE, [spec["subtitle"]]))


def _emit_section(out: list[ProcessedRow], title: str) -> None:
    cleaned = _keep_note(title)
    cleaned = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", cleaned).strip(" ,:-")
    if cleaned and not _FORBIDDEN_RE.search(cleaned):
        if out and out[-1].kind == RowKind.SECTION and out[-1].cells == [cleaned]:
            return
        out.append(ProcessedRow(RowKind.SECTION, [cleaned]))


def _emit_note(out: list[ProcessedRow], text: str) -> None:
    cleaned = _keep_note(text)
    cleaned = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", cleaned).strip(" ,:-")
    if cleaned and not _FORBIDDEN_RE.search(cleaned):
        out.append(ProcessedRow(RowKind.PROSE, [cleaned]))


def _emit_table(
    out: list[ProcessedRow],
    header: list[str],
    rows: list[list[str]],
) -> None:
    if not rows:
        return
    out.append(ProcessedRow(RowKind.WIDE, header))
    width = len(header)
    for row in rows:
        padded = list(row) + [""] * (width - len(row))
        out.append(ProcessedRow(RowKind.WIDE, padded[:width]))


def savannah_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if re.search(r"\$[\d,]+\.\d", text):
                bad.append(text)
    return bad


def _wood_label(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\n", " ")).strip()


def _pending_notes(item: str, woods: list[str], blanked: list[int]) -> list[str]:
    label = _clean_text(item) or "Item"
    notes: list[str] = []
    for index in blanked:
        wood = _wood_label(woods[index]) if index < len(woods) else ""
        if wood:
            notes.append(f"{label} ({wood}): price pending vendor confirmation.")
        else:
            notes.append(f"{label}: price pending vendor confirmation.")
    return notes


def _item_code(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return _clean_text(value)


# ---------------------------------------------------------------------------
# Y&T Woodcraft
# ---------------------------------------------------------------------------

_YT_CODE_RE = re.compile(
    r"^(?:\d[\w\- ]*|[A-Z]?\d[\w\-]*)$",
    re.I,
)


def _yt_split_codes(text: str) -> list[str]:
    parts = re.split(r"[\s,]+", text.strip())
    return [part for part in parts if part]


def _yt_item_identity(grid: Grid, row: int) -> tuple[str, str]:
    left = _item_code(grid.raw(row, 0))
    right = grid.text(row, 1)
    if right and re.search(r"\d", right) and not re.search(r"[A-Za-z]{3,}", right):
        codes = _yt_split_codes(left) + _yt_split_codes(right)
        return ", ".join(codes), ""
    return left, right


def _yt_is_item_row(grid: Grid, row: int) -> bool:
    price = grid.raw(row, 3)
    if not _is_number(price):
        return False
    code = _item_code(grid.raw(row, 0))
    desc = grid.text(row, 1)
    size = grid.text(row, 2)
    return bool(code or desc or size)


def _yt_option_amount(grid: Grid, row: int, multiplier: Decimal) -> str:
    raw = grid.raw(row, 7)
    side = grid.text(row, 8)
    if _is_number(raw):
        amount = format_retail(_as_decimal(raw), multiplier)
        unit = ""
        if side and "%" not in side and _norm(side) not in {"upcharge", "less"}:
            unit = _clean_text(side)
        return f"{amount}, {unit}" if unit else amount
    if side:
        if re.search(r"(?i)no upcharge", side):
            return "No upcharge"
        match = _PERCENT_TEXT_RE.search(side)
        if match:
            return f"{match.group(1)}%"
        if re.search(r"(?i)upcharge", side) and grid.text(row, 5):
            return _clean_text(side)
    return ""


def _yt_collect_options(grid: Grid, start: int, end: int, multiplier: Decimal) -> list[tuple[str, str, str]]:
    lines: list[tuple[str, str, str]] = []
    heading = "Options"
    for r in range(start, end):
        label = grid.text(r, 5)
        folded = _norm(label)
        left = _norm(grid.text(r, 0))
        if left in {
            "leather seating upcharge",
            "classic seating upcharges",
            "reclining sofa and loveseat",
        } or folded in {
            "heartland and quality fabrication upcharge",
            "customer supplied fabric",
            "replacement cushions",
            "seat covers only",
            "standard",
            "fabric",
        }:
            continue
        if folded in _YT_OPTION_HEADS or folded in {"lites plugs", "cabinets and tables"}:
            heading = _clean_text(label).title() if label else heading
            if folded == "wood species":
                heading = "Wood Species"
            continue
        if re.search(r"(?i)unfinished", label):
            continue
        amount = _yt_option_amount(grid, r, multiplier)
        if label and amount:
            name = _clean_text(label).replace("R-", "Rustic ").replace("*", ",")
            name = re.sub(r"\s+,", ",", name)
            name = re.sub(r",\s*", ", ", name)
            name = re.sub(r"\s+", " ", name).strip()
            lines.append((heading, name, amount))
            continue
        extra = grid.text(r, 8)
        if label and extra and not amount:
            note = _keep_note(f"{label} {extra}")
            if note:
                lines.append((heading, note, ""))
        elif label and not amount and folded not in {"prime"}:
            note = _keep_note(label)
            if note and len(note) > 8:
                lines.append((heading, note, ""))
    return lines


def _yt_emit_options(
    out: list[ProcessedRow],
    lines: list[tuple[str, str, str]],
    seen: set[tuple[tuple[str, str, str], ...]],
) -> None:
    key = tuple(lines)
    if not lines or key in seen:
        return
    seen.add(key)
    current = ""
    buf: list[list[str]] = []

    def flush() -> None:
        nonlocal buf
        if buf:
            _emit_table(out, ["Option", "Amount"], buf)
            buf = []

    for heading, name, amount in lines:
        if heading != current:
            flush()
            _emit_section(out, heading)
            current = heading
        if amount:
            buf.append([name, amount])
        else:
            flush()
            _emit_note(out, name)
    flush()


def _yt_cell_amount(grid: Grid, row: int, col: int, multiplier: Decimal) -> str:
    raw = grid.raw(row, col)
    if _is_number(raw):
        return _price_cell(raw, multiplier, number_format=grid.fmt(row, col))
    return _clean_text(raw)


def _yt_emit_side_table(
    out: list[ProcessedRow],
    grid: Grid,
    title: str,
    header_row: int,
    body_rows: list[int],
    name_col: int,
    value_cols: list[int],
    multiplier: Decimal,
) -> None:
    headers = ["Item"]
    cols: list[int] = []
    for col in value_cols:
        label = grid.text(header_row, col)
        if label:
            headers.append(label)
            cols.append(col)
    if not cols:
        return
    body: list[list[str]] = []
    for row in body_rows:
        name = grid.text(row, name_col)
        if not name:
            continue
        cells = [_yt_cell_amount(grid, row, col, multiplier) for col in cols]
        if any(cells):
            body.append([name, *cells])
    if body:
        _emit_section(out, title or "Seating Upcharge")
        _emit_table(out, headers, body)


def _yt_seating_tables(grid: Grid, row: int, multiplier: Decimal) -> tuple[int, list[ProcessedRow]]:
    """Parse leather, fabric, and customer-supplied seating blocks."""
    out: list[ProcessedRow] = []
    r = row
    while r < grid.nrows:
        title = grid.text(r, 0)
        folded = _norm(title)
        if folded in {
            "leather seating upcharge",
            "classic seating upcharges",
            "reclining sofa and loveseat",
        }:
            if folded == "reclining sofa and loveseat":
                body = []
                cushions = []
                covers = []
                look = r + 1
                while look < grid.nrows:
                    name = grid.text(look, 0)
                    if _norm(grid.text(look, 3)) in {"oak br maple", "ambrosia"}:
                        break
                    if name and _yt_is_item_row(grid, look) and grid.text(look, 2) and "W x" in grid.text(look, 2):
                        break
                    leather = _yt_cell_amount(grid, look, 1, multiplier)
                    fabric = _yt_cell_amount(grid, look, 3, multiplier)
                    if name and (leather or fabric):
                        body.append([name, leather, fabric or grid.text(look, 2)])
                    cushion_name = grid.text(look, 5)
                    cushion_price = _yt_cell_amount(grid, look, 6, multiplier)
                    if cushion_name and cushion_price:
                        cushions.append([cushion_name, cushion_price])
                    cover_name = grid.text(look, 7)
                    cover_price = _yt_cell_amount(grid, look, 8, multiplier)
                    if cover_name and cover_price:
                        covers.append([cover_name, cover_price])
                    if not any(
                        grid.text(look, c) or _is_number(grid.raw(look, c))
                        for c in range(0, 9)
                    ):
                        look += 1
                        break
                    look += 1
                if body:
                    _emit_section(out, title)
                    _emit_table(out, ["Item", "Leather", "Fabric"], body)
                arm = _yt_cell_amount(grid, r + 1, 3, multiplier)
                if arm:
                    _emit_note(out, f"Arm covers per set {arm}")
                if cushions:
                    _emit_section(out, "Replacement Cushions")
                    _emit_table(out, ["Item", "Price"], cushions)
                if covers:
                    _emit_section(out, "Seat Covers Only")
                    _emit_table(out, ["Item", "Price"], covers)
                r = look
                continue
            header_row = r + 1
            body_rows: list[int] = []
            look = header_row + 1
            while look < grid.nrows:
                name = grid.text(look, 0)
                if not name:
                    break
                if _norm(name) in {
                    "leather seating upcharge",
                    "classic seating upcharges",
                    "reclining sofa and loveseat",
                }:
                    break
                if _yt_is_item_row(grid, look):
                    break
                body_rows.append(look)
                look += 1
            left_cols = [c for c in range(1, 4) if grid.text(header_row, c) or any(
                _is_number(grid.raw(body, c)) or grid.text(body, c) for body in body_rows
            )]
            _yt_emit_side_table(
                out, grid, title, header_row, body_rows, 0, left_cols or [1, 2], multiplier
            )
            right_title = grid.text(r, 5)
            if right_title:
                right_header = header_row
                # Customer-supplied fabric puts the item name on the header row.
                if _norm(right_title) == "customer supplied fabric":
                    body = []
                    for fabric_row in [header_row, *body_rows]:
                        name = grid.text(fabric_row, 5)
                        yards = grid.text(fabric_row, 6)
                        credit = _yt_cell_amount(grid, fabric_row, 7, multiplier)
                        if name and (yards or credit):
                            body.append([name, yards, credit])
                    if body:
                        _emit_section(out, right_title)
                        _emit_table(out, ["Item", "Yards", "Credit"], body)
                else:
                    _yt_emit_side_table(
                        out,
                        grid,
                        right_title,
                        right_header,
                        body_rows,
                        5,
                        [6, 7, 8],
                        multiplier,
                    )
            r = look
            continue
        if _yt_is_item_row(grid, r) or _norm(grid.text(r, 3)) in {
            "oak br maple",
            "ambrosia",
        }:
            break
        if not any(grid.text(r, c) or _is_number(grid.raw(r, c)) for c in range(0, 9)):
            r += 1
            if r < grid.nrows and (
                _yt_is_item_row(grid, r)
                or _norm(grid.text(r, 3)) in {"oak br maple", "ambrosia"}
            ):
                break
            continue
        break
    return max(r, row + 1), out


def process_yt(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("yt")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    grid = book.get("Wholesale") or next(iter(book.values()))
    _emit_note(
        out,
        "Prime price covers Oak / Brown Maple, Ambrosia, Rustic Cherry, and Rustic QSWO.",
    )
    seen_options: set[tuple[tuple[str, str, str], ...]] = set()
    table_rows: list[list[str]] = []
    section = "Occasional Tables"
    pending_notes: list[str] = []

    def flush() -> None:
        nonlocal table_rows
        if table_rows:
            _emit_section(out, section)
            _emit_table(
                out,
                ["Item", "Description", "Size", YT_PRIME_HEADER],
                table_rows,
            )
            table_rows = []
        while pending_notes:
            _emit_note(out, pending_notes.pop(0))

    r = 0
    option_start = 0
    while r < grid.nrows:
        title = grid.text(r, 0)
        folded = _norm(title)
        if folded in {
            "leather seating upcharge",
            "classic seating upcharges",
            "reclining sofa and loveseat",
        }:
            flush()
            nxt, extra = _yt_seating_tables(grid, r, multiplier)
            out.extend(extra)
            r = max(nxt, r + 1)
            option_start = r
            continue
        if _yt_is_item_row(grid, r):
            if not table_rows:
                look = r
                while look < grid.nrows and (
                    _yt_is_item_row(grid, look)
                    or not grid.text(look, 0)
                    or grid.text(look, 2).casefold() == "not available"
                ):
                    look += 1
                options = _yt_collect_options(grid, option_start, look + 1, multiplier)
                _yt_emit_options(out, options, seen_options)
            code, desc = _yt_item_identity(grid, r)
            size = grid.text(r, 2)
            price = grid.raw(r, 3)
            table_rows.append(
                [
                    code,
                    desc,
                    size,
                    _price_cell(price, multiplier, number_format=grid.fmt(r, 3)),
                ]
            )
            r += 1
            continue
        if (
            not title
            and grid.text(r, 1)
            and _is_number(grid.raw(r, 3))
            and not grid.text(r, 2)
        ):
            note = _clean_text(grid.text(r, 1))
            amount = _price_cell(grid.raw(r, 3), multiplier)
            if note and amount:
                if table_rows:
                    flush()
                    option_start = r + 1
                _emit_note(out, f"{note} {amount}".strip())
            r += 1
            continue
        if title and _norm(title) not in {"tradition mission shaker urban"}:
            if re.search(r"(?i)quick\s*ship", title):
                r += 1
                continue
            if folded in {"not available"} or grid.text(r, 2).casefold() == "not available":
                pending_notes.append(f"{title or grid.text(r, 1)}: Not Available")
                r += 1
                continue
            if table_rows:
                flush()
                option_start = r
            if not _is_number(grid.raw(r, 3)):
                if title.isupper() or folded.endswith("collection") or folded.endswith(
                    "series"
                ) or folded in {
                    "occasional tables",
                    "tv stands",
                    "tv stand",
                    "writing desks",
                    "bookcases",
                    "living room collections",
                    "seating",
                    "sofa beds",
                    "recliners",
                    "firebox tv stand",
                    "firebox tv",
                }:
                    section = _clean_text(title)
                elif len(title) < 70:
                    section = _clean_text(title)
                else:
                    _emit_note(out, title)
        elif grid.text(r, 2).casefold() == "not available":
            code = _item_code(grid.raw(r, 0))
            pending_notes.append(f"{code}: Not Available" if code else "Not Available")
        r += 1
    flush()
    options = _yt_collect_options(grid, option_start, grid.nrows, multiplier)
    _yt_emit_options(out, options, seen_options)
    return out


# ---------------------------------------------------------------------------
# Five Star Tables
# ---------------------------------------------------------------------------

_LEAFISH_RE = re.compile(
    r"leaf|leaves|solid|drops|price|oak|wormy",
    re.I,
)


def _five_star_clean_cell(text: str) -> str:
    t = _clean_text(text)
    t = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", t).strip(" ,:-")
    return t


def _five_star_money(cell: str) -> Decimal | None:
    text = str(cell or "").strip()
    if not text.startswith("$") and not text.startswith("-$"):
        return None
    return _as_decimal(text.replace("$", "").replace(",", ""))


def _annotate_five_star(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    book = "tables"
    item = ""
    pending_header: list[str] | None = None
    last_header: list[str] = []
    i = 0
    while i < len(rows):
        pr = rows[i]
        cells = [_five_star_clean_cell(str(c)) for c in pr.cells]
        if pr.kind == RowKind.TITLE:
            # Keep the Batch C title pair; drop the older Five Star titles.
            i += 1
            continue
        blob = " ".join(cells)
        if re.search(r"(?i)quick\s*ship", blob) or _norm(blob) == "quick ship":
            i += 1
            continue
        if pr.kind == RowKind.SUBHEAD:
            title = cells[0] if cells else ""
            folded = title.casefold()
            if folded in {"tables", "chairs", "saw marked", "child / youth chairs"}:
                book = "chairs" if "chair" in folded else folded
            pending_header = None
            if title:
                out.append(ProcessedRow(RowKind.SUBHEAD, [title]))
            i += 1
            continue
        if pr.kind == RowKind.SECTION:
            title = cells[0] if cells else ""
            item = title
            pending_header = None
            if title:
                out.append(ProcessedRow(RowKind.SECTION, [title]))
            i += 1
            continue
        if pr.kind == RowKind.WIDE and cells:
            headerish = not any(
                str(c).startswith("$") or str(c).startswith("-$") for c in cells[1:]
            )
            if headerish and pending_header is None:
                headers = list(cells)
                if book == "tables" and any(_LEAFISH_RE.search(h or "") for h in headers[1:]):
                    headers = [
                        headers[0],
                        *[
                            (h if "oak" in h.casefold() else f"{h} Oak").strip()
                            if h
                            else "Oak Price"
                            for h in headers[1:]
                        ],
                    ]
                    out.append(ProcessedRow(RowKind.PROSE, [FIVE_STAR_OAK_NOTE]))
                elif book == "saw marked" and any(
                    re.search(r"solid|leaf|leaves|drops", h or "", re.I) for h in headers[1:]
                ):
                    headers = [
                        headers[0],
                        *[
                            (
                                h
                                if "wormy" in h.casefold()
                                else f"{h} Wormy Maple"
                            ).strip()
                            if h
                            else "Wormy Maple"
                            for h in headers[1:]
                        ],
                    ]
                    out.append(ProcessedRow(RowKind.PROSE, [FIVE_STAR_SAW_NOTE]))
                elif book in {"chairs", "child / youth chairs"}:
                    headers = [
                        ("Hickory" if _norm(h) in {"hick ory", "hickory"} else h)
                        for h in headers
                    ]
                elif book == "saw marked":
                    out.append(ProcessedRow(RowKind.PROSE, [FIVE_STAR_SAW_NOTE]))
                pending_header = headers
                last_header = headers
                out.append(ProcessedRow(RowKind.WIDE, headers))
                i += 1
                continue
            header_for_row = pending_header or last_header
            pending_header = None
            if any(cells):
                data = list(cells)
                if not data[0] and item:
                    data[0] = item
                amounts = [_five_star_money(cell) for cell in data[1:]]
                notes: list[str] = []
                if sum(1 for amount in amounts if amount is not None) >= 2:
                    cleaned, blanked = _blank_outlier_prices(amounts)
                    if blanked:
                        data = [data[0]] + [
                            "" if raw is None and _five_star_money(cell) else cell
                            for cell, raw in zip(data[1:], cleaned)
                        ]
                        woods = [str(c) for c in (header_for_row or [])[1:]]
                        style = data[0] or item
                        for index in blanked:
                            label = woods[index] if index < len(woods) else "price"
                            notes.append(
                                f"{item} {style} ({label}): price pending vendor confirmation."
                            )
                out.append(ProcessedRow(RowKind.WIDE, data))
                for note in notes:
                    out.append(ProcessedRow(RowKind.PROSE, [note]))
            i += 1
            continue
        if pr.kind == RowKind.PROSE:
            if re.search(r"(?i)all tables can be customized", blob):
                out.append(ProcessedRow(RowKind.PROSE, ["All tables can be customized."]))
                i += 1
                continue
            note = _keep_note(blob) or _rewrite_note(blob)
            if note and not _FORBIDDEN_RE.search(note):
                out.append(ProcessedRow(RowKind.PROSE, [note]))
            i += 1
            continue
        if cells and any(cells):
            out.append(ProcessedRow(pr.kind, cells))
        i += 1
    return out


def process_five_star(
    dining: Path,
    saw: Path,
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("five_star")
    raw = process_five_star_workbooks(
        dining, saw, multiplier=float(multiplier)
    )
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    out.extend(_annotate_five_star(raw))
    out.append(ProcessedRow(RowKind.PROSE, ["All tables can be customized."]))
    return out


# ---------------------------------------------------------------------------
# Meadow Lane Furniture
# ---------------------------------------------------------------------------

_MLF_WOODISH = re.compile(
    r"oak|maple|cherry|hickory|walnut|qswo|elm|specie",
    re.I,
)


def _mlf_wood_headers(grid: Grid, row: int) -> tuple[list[str], int] | None:
    labels = [grid.text(row, c) for c in range(5, 9)]
    if sum(1 for label in labels if _MLF_WOODISH.search(label or "")) < 2:
        return None
    groups = [[] for _ in range(4)]
    r = row
    while r < grid.nrows and r < row + 5:
        texts = [grid.text(r, c) for c in range(5, 9)]
        if not any(_MLF_WOODISH.search(t or "") or _norm(t) in {"n a see specie below"} for t in texts):
            if r > row:
                break
        for i, text in enumerate(texts):
            cleaned = _clean_text(text)
            if not cleaned or cleaned in groups[i]:
                continue
            if _norm(cleaned).startswith("n a"):
                groups[i].append("N/A")
            elif _MLF_WOODISH.search(cleaned):
                groups[i].append(cleaned.replace("Wh. Oak", "White Oak"))
        r += 1
    headers = []
    for i, parts in enumerate(groups):
        headers.append(", ".join(parts) if parts else MLF_WOODS[i])
    return headers, r


def _mlf_price_source(grid: Grid, row: int, visible_col: int) -> Any:
    hidden = grid.raw(row, visible_col + 4)
    visible = grid.raw(row, visible_col)
    if _is_number(hidden):
        return hidden
    return visible


def process_mlf(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("mlf")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    for name, grid in book.items():
        folded = name.strip().casefold()
        if folded in _MLF_SKIP_SHEETS:
            continue
        priced = any(
            _is_number(grid.raw(r, c))
            for r in range(grid.nrows)
            for c in range(min(grid.ncols, 13))
        )
        if not priced and folded not in {"page 3", "page 4"}:
            continue
        title = grid.text(0, 0) or name.strip()
        title = _clean_text(title) or name.strip()
        if folded == "page 3":
            _emit_section(out, "Features")
            for r in range(grid.nrows):
                note = _keep_note(grid.text(r, 0).lstrip("* "))
                if note and _norm(note) not in {"features", "page 3"}:
                    _emit_note(out, note)
            continue
        if folded == "page 4":
            _emit_section(out, "Specialty Finishes")
            rows = []
            for r in range(grid.nrows):
                label = grid.text(r, 0)
                amount = grid.text(r, 3) or grid.text(r, 1)
                if label and amount and not re.search(r"(?i)unfinished", label):
                    rows.append([_clean_text(label), _clean_text(amount)])
                elif label and re.search(r"(?i)distress", label):
                    _emit_note(out, label)
            if rows:
                _emit_table(out, ["Finish", "Upcharge"], rows)
            continue
        if folded == "page 5":
            _emit_section(out, "Mixed Wood and Two Tone")
            _emit_note(out, grid.text(1, 0))
            rows = []
            for r in range(grid.nrows):
                label = grid.text(r, 1)
                left = grid.raw(r, 9) if _is_number(grid.raw(r, 9)) else grid.raw(r, 5)
                right = grid.raw(r, 10) if _is_number(grid.raw(r, 10)) else grid.raw(r, 6)
                if label and (_is_number(left) or _is_number(right)):
                    rows.append(
                        [
                            label,
                            _price_cell(left, multiplier),
                            _price_cell(right, multiplier),
                        ]
                    )
            if rows:
                _emit_table(
                    out,
                    ["Item", "Two-tone 1 Specie", "Two-Tone Mixed Species"],
                    rows,
                )
            for r in range(grid.nrows):
                note = grid.text(r, 0)
                if note and "column" in note.casefold():
                    _emit_note(out, note)
            continue
        if folded.startswith("formula"):
            _emit_section(out, "Custom Sizing")
            rows = []
            for r in range(grid.nrows):
                desc = grid.text(r, 0)
                custom = grid.text(r, 4)
                width = grid.text(r, 5)
                height = grid.text(r, 6)
                if desc and (custom or width or height) and _norm(desc) not in {
                    "description",
                    "examples",
                }:
                    rows.append(
                        [
                            desc,
                            _transform_embedded_prices(custom, multiplier),
                            _transform_embedded_prices(width, multiplier),
                            _transform_embedded_prices(height, multiplier),
                        ]
                    )
            if rows:
                _emit_table(
                    out,
                    [
                        "Description",
                        "Customization",
                        "Price Per Inch in Width",
                        "Price Per Inch in Height",
                    ],
                    rows,
                )
            continue

        _emit_section(out, title)
        woods = list(MLF_WOODS)
        dim_headers = ["Item", "Description", "Depth", "Width", "Height"]
        table_rows: list[list[str]] = []
        pending: list[str] = []
        r = 0
        while r < grid.nrows:
            found = _mlf_wood_headers(grid, r)
            if found:
                if table_rows:
                    _emit_table(out, dim_headers + woods, table_rows)
                    table_rows = []
                woods, r = found
                continue
            code = _item_code(grid.raw(r, 0))
            desc = grid.text(r, 1)
            prices_raw = [_mlf_price_source(grid, r, c) for c in range(5, 9)]
            if code and any(_is_number(p) or _NA_RE.match(_clean_text(p) or "") for p in prices_raw):
                cleaned, blanked = _blank_outlier_prices(prices_raw)
                prices = [
                    (
                        "N/A"
                        if _NA_RE.match(_clean_text(src) or "")
                        else _price_cell(src, multiplier)
                    )
                    for src in cleaned
                ]
                depth = grid.text(r, 2)
                width = grid.text(r, 3)
                height = grid.text(r, 4)
                extra = grid.text(r, 2)
                if extra.startswith("(") or extra.casefold() in {
                    "(standard)",
                    "(low fb)",
                    "(hb only)",
                    "(low / fb)",
                }:
                    desc = f"{desc} {extra}".strip()
                    depth = ""
                table_rows.append([code, desc, depth, width, height, *prices])
                pending.extend(_pending_notes(code, woods, blanked))
                r += 1
                continue
            note_bits = [
                grid.text(r, c)
                for c in range(0, 5)
                if grid.text(r, c) and _norm(grid.text(r, c)) not in {"d", "w", "h", "o"}
            ]
            joined = " ".join(note_bits)
            if table_rows and joined:
                _emit_table(out, dim_headers + woods, table_rows)
                table_rows = []
            if joined and not re.search(r"(?i)^page\s*\d+", joined):
                note = _transform_embedded_prices(joined, multiplier)
                if note:
                    pending.append(note)
            r += 1
        if table_rows:
            # Drop unused dimension columns when every row is blank there.
            keep_dims = []
            for idx, label in enumerate(["Depth", "Width", "Height"], start=2):
                if any(row[idx] for row in table_rows):
                    keep_dims.append((idx, label))
            header = ["Item", "Description"] + [label for _, label in keep_dims] + woods
            slim = []
            for row in table_rows:
                slim.append(
                    [row[0], row[1]] + [row[idx] for idx, _ in keep_dims] + row[5:]
                )
            _emit_table(out, header, slim)
        for note in pending:
            _emit_note(out, note)
    return out


# ---------------------------------------------------------------------------
# Meadow Lane Wood
# ---------------------------------------------------------------------------

_MLW_BAND_RE = re.compile(r"^[FU]\s*I?\s*N?\s*I?\s*S?\s*H?\s*E?\s*D$", re.I)


def _mlw_species_header(value: Any) -> str:
    lines = [line for line in _stacked_cell(value).split("\n") if line]
    merged: list[str] = []
    for line in lines:
        if merged and _norm(merged[-1]) in {"clear hard"}:
            merged[-1] = f"{merged[-1]} {line}"
        else:
            merged.append(line)
    return ", ".join(merged)


def _mlw_wood_headers(grid: Grid, row: int) -> list[str] | None:
    labels = [_mlw_species_header(grid.raw(row, c)) for c in (4, 5, 7)]
    if sum(1 for label in labels if re.search(r"oak|cherry|maple|hickory|elm", label, re.I)) >= 2:
        return [label or MLW_WOODS[i] for i, label in enumerate(labels)]
    return None


def process_mlw(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("mlw")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    grid = book.get("Wholesale") or book.get("Retail")
    if grid is None:
        raise ValueError("Meadow Lane Wood wholesale sheet is missing")
    woods = list(MLW_WOODS)
    table_rows: list[list[str]] = []
    pending: list[str] = []
    section = "Traditional Hutches"
    option_rows: list[list[str]] = []

    def flush() -> None:
        nonlocal table_rows
        if table_rows:
            _emit_section(out, section)
            _emit_table(out, ["Item", "Description", *woods], table_rows)
            table_rows = []
        while pending:
            _emit_note(out, pending.pop(0))

    r = 0
    while r < grid.nrows:
        if r in grid.hidden_rows:
            r += 1
            continue
        headers = _mlw_wood_headers(grid, r)
        if headers:
            woods = headers
            note = grid.text(r, 0)
            if note:
                flush()
                _emit_note(out, note)
            r += 1
            continue
        a = grid.text(r, 0)
        b = _item_code(grid.raw(r, 1))
        desc = grid.text(r, 2) or grid.text(r, 1)
        prices_raw = [grid.raw(r, 4), grid.raw(r, 5), grid.raw(r, 7)]
        code = a if a.startswith("#") or a.upper().startswith("MLW") else b
        if code and any(_is_number(p) for p in prices_raw):
            cleaned, blanked = _blank_outlier_prices(prices_raw)
            prices = [_price_cell(src, multiplier) for src in cleaned]
            if option_rows:
                _emit_section(out, "Options")
                _emit_table(out, ["Option", "Amount"], option_rows)
                option_rows = []
            shown_desc = grid.text(r, 2)
            table_rows.append([code, shown_desc, *prices])
            pending.extend(_pending_notes(f"{code} {desc}".strip(), woods, blanked))
            r += 1
            continue
        # Door and drawer options sit in column B with the amount in column F.
        side_label = grid.text(r, 1)
        side_amount = grid.raw(r, 5)
        side_text = _clean_text(side_amount)
        if side_label and not any(_is_number(p) for p in prices_raw) and (
            _is_number(side_amount)
            or side_text.upper() in {"NC", "N/C"}
            or _MONEY_TEXT_RE.search(side_text or "")
            or _PERCENT_TEXT_RE.search(side_text or "")
        ):
            flush()
            if side_text.upper() in {"NC", "N/C"}:
                amount = "N/C"
            elif _is_number(side_amount):
                amount = _price_cell(side_amount, multiplier)
            else:
                amount = _transform_embedded_prices(side_text, multiplier)
            option_rows.append([side_label, amount])
            r += 1
            continue
        # Backsplash amounts sit in column D beside a column B label.
        if side_label and _is_number(grid.raw(r, 3)) and not grid.text(r, 0):
            flush()
            option_rows.append([side_label, _price_cell(grid.raw(r, 3), multiplier)])
            r += 1
            continue
        # Option lines with a dollar or NC amount in D/E or B/C.
        option_label = grid.text(r, 0) or grid.text(r, 3)
        option_amount = grid.raw(r, 1) if grid.text(r, 0) and not grid.text(r, 2) else grid.raw(r, 4)
        option_unit = grid.text(r, 4) if not _is_number(grid.raw(r, 4)) else grid.text(r, 1)
        if option_label and (
            _is_number(option_amount)
            or _NA_RE.match(_clean_text(option_amount) or "")
            or _MONEY_TEXT_RE.search(_clean_text(option_amount) or "")
            or _clean_text(option_amount).upper() == "NC"
        ):
            flush()
            amount = (
                "N/C"
                if _clean_text(option_amount).upper() in {"NC", "N/C"}
                else _price_cell(option_amount, multiplier)
                or _transform_embedded_prices(_clean_text(option_amount), multiplier)
            )
            unit = option_unit if option_unit and not _is_number(option_unit) else ""
            if unit and unit not in amount:
                amount = f"{amount} {unit}".strip()
            option_rows.append([option_label, amount])
            # Right-hand option pair on the same row.
            right_label = grid.text(r, 2) or grid.text(r, 5)
            right_amount = grid.raw(r, 3) if grid.text(r, 2) else grid.raw(r, 7)
            if right_label and (
                _is_number(right_amount)
                or _clean_text(right_amount).upper() in {"NC", "N/C"}
                or _MONEY_TEXT_RE.search(_clean_text(right_amount) or "")
            ):
                right = (
                    "N/C"
                    if _clean_text(right_amount).upper() in {"NC", "N/C"}
                    else _price_cell(right_amount, multiplier)
                    or _transform_embedded_prices(_clean_text(right_amount), multiplier)
                )
                option_rows.append([right_label, right])
            r += 1
            continue
        title = a or desc
        folded = _norm(title)
        if title and not _MLW_BAND_RE.match(title.replace(" ", "")):
            if folded in {
                "finished",
                "unfinished",
                "f i n i s h e d",
                "u n f i n i s h e d",
            }:
                r += 1
                continue
            if "unfinished" in folded:
                r += 1
                continue
            flush()
            if option_rows:
                _emit_section(out, "Options")
                _emit_table(out, ["Option", "Amount"], option_rows)
                option_rows = []
            if title.isupper() or "collection" in folded or folded.endswith("hutches"):
                section = _clean_text(title)
            else:
                note = _transform_embedded_prices(title, multiplier)
                if note:
                    _emit_note(out, note)
        r += 1
    flush()
    if option_rows:
        _emit_section(out, "Options")
        _emit_table(out, ["Option", "Amount"], option_rows)
    options = book.get("Options 2")
    if options is not None:
        rows = []
        for rr in range(options.nrows):
            label = options.text(rr, 0)
            amount = options.raw(rr, 1)
            if not label or _norm(label) == "options":
                continue
            shown = _price_cell(amount, multiplier) or _transform_embedded_prices(
                _clean_text(amount), multiplier
            )
            if shown:
                rows.append([label, shown])
        if rows:
            _emit_section(out, "Additional Options")
            _emit_table(out, ["Option", "Amount"], rows)
    return out


# ---------------------------------------------------------------------------
# Millwood Quality Furniture
# ---------------------------------------------------------------------------

_MILLWOOD_SKIP = {"multiplier"}
_WOOD_HEADER_RE = re.compile(
    r"oak|maple|cherry|hickory|walnut|qswo|sawn|finished|elm|poplar",
    re.I,
)


def _millwood_code(value: Any) -> str:
    text = _item_code(value)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _millwood_dedupe_code(code: str, desc: str) -> tuple[str, str]:
    code = _millwood_code(code)
    desc = _clean_text(desc)
    if code and desc.casefold().startswith(code.casefold()):
        desc = desc[len(code) :].strip(" |-")
    if "|" in code:
        parts = [p.strip() for p in code.split("|") if p.strip()]
        if parts and all(p.casefold() == parts[0].casefold() for p in parts):
            code = parts[0]
    if desc.casefold() == code.casefold():
        desc = ""
    return code, desc


def _millwood_wood_label(text: str) -> str:
    text = re.sub(r"(?i)\b(?:finished|finish|unf\.?|fin\.?)\b", "", text)
    text = text.replace("\n", ", ")
    text = re.sub(r"\s+", " ", text).strip(" ,")
    text = re.sub(r",\s*,+", ", ", text)
    return text


def _millwood_headers_at(grid: Grid, row: int) -> tuple[list[int], list[str]] | None:
    marker_row = None
    if row + 1 < grid.nrows:
        marks = [
            _norm(grid.text(row + 1, c))
            for c in range(2, min(grid.ncols, 12))
        ]
        if any(mark in {"unf", "unfinished", "fin", "finished"} for mark in marks):
            marker_row = row + 1
    cols: list[int] = []
    labels: list[str] = []
    last = ""
    last_above = ""
    for c in range(2, min(grid.ncols, 12)):
        if c in grid.hidden_cols:
            continue
        here = _stacked_cell(grid.raw(row, c)).replace("\n", " ")
        above = (
            _stacked_cell(grid.raw(row - 1, c)).replace("\n", " ") if row else ""
        )
        if (
            here
            and _WOOD_HEADER_RE.search(here)
            and "add" not in here.casefold()
            and _norm(here) not in {"unf", "fin", "finished", "unfinished"}
        ):
            last = _millwood_wood_label(here)
        if above and _WOOD_HEADER_RE.search(above) and "add" not in above.casefold():
            last_above = _millwood_wood_label(above)
        mark = _norm(grid.text(marker_row, c)) if marker_row is not None else ""
        if marker_row is not None and mark not in {"fin", "finished"}:
            continue
        if marker_row is None and not (
            here and _WOOD_HEADER_RE.search(here) and "add" not in here.casefold()
        ):
            continue
        label = last
        if last_above and last_above.casefold() not in label.casefold():
            label = f"{last_above}, {label}".strip(" ,")
        if not label:
            continue
        if cols and labels[-1] == label and cols[-1] == c - 1:
            cols[-1] = c
            continue
        cols.append(c)
        labels.append(label)
    if cols and labels:
        return cols, labels
    return None


def process_millwood(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("millwood")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    for name, grid in book.items():
        if name.strip().casefold() in _MILLWOOD_SKIP:
            continue
        _emit_section(out, name.strip())
        cols: list[int] = []
        woods: list[str] = []
        table_rows: list[list[str]] = []
        pending: list[str] = []

        def flush() -> None:
            nonlocal table_rows
            if table_rows and woods:
                _emit_table(out, ["Item", "Description", *woods], table_rows)
                table_rows = []
            while pending:
                _emit_note(out, pending.pop(0))

        r = 0
        while r < grid.nrows:
            found = _millwood_headers_at(grid, r)
            if found:
                flush()
                cols, woods = found
                if r + 1 < grid.nrows and any(
                    _norm(grid.text(r + 1, c)) in {"unf", "unfinished", "fin", "finished"}
                    for c in range(2, min(grid.ncols, 12))
                ):
                    r += 2
                else:
                    r += 1
                continue
            code = _millwood_code(grid.raw(r, 0))
            desc = grid.text(r, 1)
            code, desc = _millwood_dedupe_code(code, desc)
            if cols and code and any(_is_number(grid.raw(r, c)) for c in cols):
                prices_raw = [grid.raw(r, c) for c in cols]
                cleaned, blanked = _blank_outlier_prices(prices_raw)
                prices = [_price_cell(src, multiplier) for src in cleaned]
                table_rows.append([code, desc, *prices])
                pending.extend(_pending_notes(code, woods, blanked))
                r += 1
                continue
            # Single-price option rows often sit in a later finished column.
            if code and not cols:
                prices = [
                    grid.raw(r, c)
                    for c in range(2, min(grid.ncols, 10))
                    if _is_number(grid.raw(r, c))
                ]
                if prices:
                    flush()
                    _emit_table(
                        out,
                        ["Item", "Description", "Price"],
                        [[code, desc, _price_cell(prices[-1], multiplier)]],
                    )
                    r += 1
                    continue
            text = grid.text(r, 0) or grid.text(r, 1)
            if text and not re.search(r"#VALUE!", text):
                if table_rows:
                    flush()
                note = _transform_embedded_prices(text, multiplier)
                if note and _norm(note) not in {_norm(name)}:
                    if text.isupper() or "collection" in text.casefold():
                        _emit_section(out, note)
                    else:
                        _emit_note(out, note)
            r += 1
        flush()
    return out


# ---------------------------------------------------------------------------
# Old Town Oak
# ---------------------------------------------------------------------------

def _oto_wood_headers(grid: Grid, row: int) -> list[str] | None:
    labels = []
    for c in range(4, 8):
        text = _stacked_cell(grid.raw(row, c)).replace("\n", ", ")
        text = re.sub(r"(?i)\(?\s*unfinished\s*\)?", "", text)
        text = re.sub(r"\s+", " ", text).strip(" ,")
        labels.append(text)
    if sum(1 for label in labels if re.search(r"oak|cherry|maple|elm|hickory", label, re.I)) >= 3:
        return [label or OTO_WOODS[i] for i, label in enumerate(labels)]
    return None


def process_oto(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("oto")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    grid = book.get("Wholesale") or next(iter(book.values()))
    woods = list(OTO_WOODS)
    table_rows: list[list[str]] = []
    pending: list[str] = []
    section = "Price List"

    def flush() -> None:
        nonlocal table_rows
        if table_rows:
            _emit_section(out, section)
            _emit_table(out, ["Item", "Description", *woods], table_rows)
            table_rows = []
        while pending:
            _emit_note(out, pending.pop(0))

    r = 0
    while r < grid.nrows:
        headers = _oto_wood_headers(grid, r)
        if headers:
            flush()
            woods = headers
            r += 1
            continue
        item = _item_code(grid.raw(r, 2))
        desc = grid.text(r, 3)
        finish = _as_decimal(grid.raw(r, 8)) or Decimal(0)
        wood_raw = [grid.raw(r, c) for c in range(4, 8)]
        if item and any(_is_number(v) for v in wood_raw):
            finished = []
            for raw in wood_raw:
                number = _as_decimal(raw)
                if number is None:
                    finished.append(None)
                else:
                    finished.append(number + finish)
            cleaned, blanked = _blank_outlier_prices(finished)
            prices = [_price_cell(src, multiplier) for src in cleaned]
            table_rows.append([item, desc, *prices])
            pending.extend(_pending_notes(f"{item} {desc}".strip(), woods, blanked))
            r += 1
            continue
        title = grid.text(r, 2) or grid.text(r, 0) or grid.text(r, 3)
        if title:
            note = _transform_embedded_prices(title, multiplier)
            if note and not re.search(
                r"(?i)marlin|marilyn|niwa|my account|appreciate your business|"
                r"register|catalogs, prices|old town oak, llc",
                note,
            ):
                if (
                    "collection" in note.casefold()
                    or note.casefold().endswith("bunkbed")
                    or note.casefold() in {"designer series", "bunk bed price list", "cradles", "accessories"}
                    or note.casefold().startswith("options for")
                    or note.casefold().startswith("loft only")
                ):
                    flush()
                    section = note
                elif (
                    _norm(note) not in {"walnut"}
                    and not re.search(r"(?i)wholesale|password|viztech|net 30|topeka", title)
                ):
                    flush()
                    _emit_note(out, note)
        r += 1
    flush()
    return out


PROCESSORS = {
    "yt": lambda sources, multiplier: process_yt(
        sources["book"], multiplier=multiplier
    ),
    "five_star": lambda sources, multiplier: process_five_star(
        sources["dining"], sources["saw"], multiplier=multiplier
    ),
    "mlf": lambda sources, multiplier: process_mlf(
        sources["book"], multiplier=multiplier
    ),
    "mlw": lambda sources, multiplier: process_mlw(
        sources["book"], multiplier=multiplier
    ),
    "millwood": lambda sources, multiplier: process_millwood(
        sources["book"], multiplier=multiplier
    ),
    "oto": lambda sources, multiplier: process_oto(
        sources["book"], multiplier=multiplier
    ),
}


def process_builder(
    key: str,
    sources: dict[str, Path] | None = None,
    *,
    multiplier: Decimal | float | str = MULTIPLIER,
) -> list[ProcessedRow]:
    src = sources or default_sources()[key]
    rows = PROCESSORS[key](src, Decimal(str(multiplier)))
    bad = savannah_forbidden(rows)
    if bad:
        raise ValueError(
            f"{key} retail rows contain forbidden wording: " + "; ".join(bad[:8])
        )
    return rows


def pdf_build_options(builder_name: str) -> dict[str, Any]:
    spec = next(row for row in BUILDERS if row["name"] == builder_name)
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": spec["title"],
        "invariant": True,
        "percent_cells_are_values": True,
        "all_landscape": True,
        "compact_first_page": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
    }


def write_retail_pdf(
    key: str,
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
) -> int:
    from contextlib import contextmanager

    from scripts.pdf_builder import build_retail_pdf_processed
    import scripts.pdf_table_layout as table_layout

    @contextmanager
    def _nc_rows_stay_data():
        original = table_layout._row_looks_like_header

        def _looks_like_header(row, **kwargs):
            adjusted = [
                "quote"
                if re.fullmatch(r"n/?[ac]", str(cell or "").strip(), re.I)
                else cell
                for cell in row
            ]
            return original(adjusted, **kwargs)

        table_layout._row_looks_like_header = _looks_like_header
        try:
            yield
        finally:
            table_layout._row_looks_like_header = original

    spec = builder_by_key(key)
    with _nc_rows_stay_data():
        return build_retail_pdf_processed(
            rows,
            builder_name=spec["name"],
            updated=updated,
            output_path=output_path,
            **pdf_build_options(spec["name"]),
        )


def update_builders_index(updated: str = UPDATED) -> None:
    builders = load_builders(REPO_ROOT / "data" / "builders.json")
    wanted = {row["name"] for row in BUILDERS}
    for entry in builders:
        if entry.get("name") in wanted:
            entry["updated"] = updated
    save_builders(builders, REPO_ROOT / "data" / "builders.json")


def build_all(
    *,
    updated: str = UPDATED,
    multiplier: Decimal | float | str = MULTIPLIER,
    keys: Iterable[str] | None = None,
) -> dict[str, int]:
    pages: dict[str, int] = {}
    sources = default_sources()
    for spec in BUILDERS:
        if keys and spec["key"] not in set(keys):
            continue
        rows = process_builder(spec["key"], sources[spec["key"]], multiplier=multiplier)
        output = REPO_ROOT / spec["pdf"]
        pages[spec["pdf"]] = write_retail_pdf(
            spec["key"], rows, output, updated=updated
        )
        print(f"{spec['name']}: {pages[spec['pdf']]} pages -> {output}")
    update_builders_index(updated)
    return pages


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build Savannah Batch C retail PDFs")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    parser.add_argument("--only", nargs="*", choices=[b["key"] for b in BUILDERS])
    args = parser.parse_args(argv)
    build_all(updated=args.updated, multiplier=args.multiplier, keys=args.only)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
