"""Savannah Batch A retail books.

Rebuilds seven finished-price PDFs from staged dealer workbooks:
Buckeye Rockers, Criswell Furniture, Crystal Valley Hardwoods,
Ebony Woodworking, Hillside Chair, Indian Trail Furniture, and
INTEG Wood Products. Retail is ceil(wholesale x 2.7) once, in whole
dollars. Percent adders stay percentages. Sources stay outside git.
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
import xlrd

from scripts.builders_data import load_builders, save_builders
from scripts.dealer_book import ProcessedRow, RowKind

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-18"
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/savannah-batch-a")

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
_NA_RE = re.compile(r"^(?:n/?a|nc|none)$", re.I)
_MONEY_TEXT_RE = re.compile(r"\$\s*([\d,]+(?:\.\d+)?)")
_PERCENT_TEXT_RE = re.compile(r"(-?\d+(?:\.\d+)?)\s*%")
_NUMERIC_TEXT_RE = re.compile(r"^-?\$?[\d,]+(?:\.\d+)?$")
_SHEET_LABEL_RE = re.compile(r"^sheet\s*\d+$", re.I)
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|ftp access|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"township|fredericksburg|holmesville|millersburg|baltic oh|"
    r"purchase order|payment terms|finance charg|net\s*\d+|"
    r"suggested markup|enter markup|markup percentage|"
    r"unfinished deduct|all unfinished|"
    r"call nathan|call for|contact us|please contact|"
    r"quick\s*ship|quickship|"
    r"cost of stain|finishing cost|additional cost|"
    r"valued dealers|troyer|330-\d{3}-\d{4}"
    r")",
    re.I,
)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "buckeye",
        "name": "Buckeye Rockers",
        "pdf": "sheets/Buckeye_Rockers.pdf",
        "title": "Buckeye Rockers Retail Price List",
        "subtitle": "Effective Sep 1, 2026",
    },
    {
        "key": "criswell",
        "name": "Criswell Furniture",
        "pdf": "sheets/Criswell_Furniture.pdf",
        "title": "Criswell Furniture Retail Price List",
        "subtitle": "Effective Oct 1, 2026",
    },
    {
        "key": "crystal",
        "name": "Crystal Valley Hardwoods",
        "pdf": "sheets/Crystal_Valley_Hardwoods.pdf",
        "title": "Crystal Valley Hardwoods Retail Price List",
        "subtitle": "Effective Mar 1, 2026",
    },
    {
        "key": "ebony",
        "name": "Ebony Woodworking",
        "pdf": "sheets/Ebony_Woodworking.pdf",
        "title": "Ebony Woodworking Retail Price List",
        "subtitle": "2026-2027",
    },
    {
        "key": "hillside",
        "name": "Hillside Chair",
        "pdf": "sheets/Hillside_Chair.pdf",
        "title": "Hillside Chair Retail Price List",
        "subtitle": "Effective May 2026",
    },
    {
        "key": "indian",
        "name": "Indian Trail Furniture",
        "pdf": "sheets/Indian_Trail_Furniture.pdf",
        "title": "Indian Trail Furniture Retail Price List",
        "subtitle": "Pricing in Groups 2026",
    },
    {
        "key": "integ",
        "name": "INTEG Wood Products",
        "pdf": "sheets/INTEG_Wood_Products.pdf",
        "title": "INTEG Wood Products Retail Price List",
        "subtitle": "Effective Mar 1, 2026",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}


def retail_ceil(
    amount: Decimal | int | float | str,
    multiplier: Decimal | float | str | None = None,
) -> int:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    mult = MULTIPLIER if multiplier is None else Decimal(str(multiplier))
    return int((value * mult).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str, multiplier=None) -> str:
    return f"${retail_ceil(amount, multiplier):,}"


def builder_by_key(key: str) -> dict[str, str]:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown Savannah Batch A builder {key!r} ({known})") from exc


def default_sources() -> dict[str, dict[str, Path]]:
    return {
        "buckeye": {
            "chairs": SOURCE_ROOT / "buckeye-rockers" / "BR_2026_Pricleist_1026.xlsx",
            "leather": SOURCE_ROOT / "buckeye-rockers" / "AL_2026_Pricelist_0426.xlsx",
        },
        "criswell": {
            "bedroom": SOURCE_ROOT
            / "criswell-furniture"
            / "CWF_2026_Bedroom_Pricelist_1026.xlsx",
            "beds": SOURCE_ROOT
            / "criswell-furniture"
            / "CWF_2026_Beds_for_evry_taste_Pricelist_1026.xlsx",
            "living": SOURCE_ROOT
            / "criswell-furniture"
            / "CWF_2026_LivingRoom_Pricelist_1026.xlsx",
        },
        "crystal": {
            "book": SOURCE_ROOT
            / "crystal-valley-hardwoods"
            / "CVH 2026 March Finished Only Price List.xls",
        },
        "ebony": {
            "book": SOURCE_ROOT / "ebony-woodworking" / "EWW_2025_Pricelist_0825.xlsx",
        },
        "hillside": {
            "book": SOURCE_ROOT / "hillside-chair" / "HC_2026_Pricelist_0426-1.xlsx",
        },
        "indian": {
            "book": SOURCE_ROOT
            / "indian-trail-furniture"
            / "Indian_Trail_2026_648127.xlsx",
        },
        "integ": {
            "book": SOURCE_ROOT / "integ-wood-products" / "IWP_2026_Pricelist_0326.xls",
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
    text = text.replace("×", "x").replace("”", '"')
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
    t = re.sub(r"(?i),?\s*plus cost of stain\.?", "", t)
    t = re.sub(r"(?i)\bno additional cost\b", "no additional charge", t)
    t = re.sub(r"(?i)\badditional cost\b", "additional charge", t)
    t = re.sub(r"(?i)\bcost of custom hardware\b", "custom hardware", t)
    t = re.sub(r"(?i)\bfinished cost\b", "finished price", t)
    t = re.sub(r"(?i)\bapprox(?:imate)?\b", "", t)
    t = re.sub(r"(?i)\bunfinished\b", "", t)
    t = re.sub(r"(?i)\bwholesale\b", "", t)
    t = re.sub(r"(?i)\bdealers?\b", "", t)
    t = re.sub(r"(?i)\bcall for quote\b", "", t)
    t = re.sub(r"(?i)\bcall nathan for pricing(?: and photos)?\b", "", t)
    t = re.sub(r"(?i)\bplease contact us for a quote\b", "", t)
    t = re.sub(r"(?i)\bcontact us\b", "", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;:-")
    t = re.sub(r"\(\s*\)", "", t).strip(" ,;:-")
    return t


def _keep_note(text: str) -> str:
    cleaned = _rewrite_note(text)
    if not cleaned:
        return ""
    if _SHEET_LABEL_RE.match(cleaned):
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
        return "N/A"
    if _NA_RE.match(text):
        return "N/A"
    if re.search(r"(?i)call for|contact|call nathan", text):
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
        return format_retail(abs(number), multiplier)
    money = _MONEY_TEXT_RE.search(text)
    if money:
        rewritten = _MONEY_TEXT_RE.sub(
            lambda m: format_retail(Decimal(m.group(1).replace(",", "")), multiplier),
            text,
        )
        return _keep_note(rewritten) or _rewrite_note(rewritten)
    return _keep_note(text)


def _transform_embedded_prices(text: str, multiplier: Decimal) -> str:
    def _money(match: re.Match[str]) -> str:
        return format_retail(Decimal(match.group(1).replace(",", "")), multiplier)

    out = _MONEY_TEXT_RE.sub(_money, _clean_text(text))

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
    out = re.sub(r"\b0\.27\b", "27%", out)
    out = re.sub(r"\b0\.1\b", "10%", out)
    return _keep_note(out) or _rewrite_note(out)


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

    def visible_row(self, row: int) -> bool:
        return row not in self.hidden_rows

    def cell(self, row: int, col: int) -> Cell:
        if row < 0 or col < 0 or row >= self.nrows:
            return Cell(None)
        line = self.rows[row]
        if col >= len(line):
            return Cell(None)
        return line[col]

    def raw(self, row: int, col: int, *, allow_hidden: bool = False) -> Any:
        if col in self.hidden_cols and not allow_hidden:
            return None
        return self.cell(row, col).value

    def text(self, row: int, col: int, *, allow_hidden: bool = False) -> str:
        return _clean_text(self.raw(row, col, allow_hidden=allow_hidden))

    def fmt(self, row: int, col: int) -> str:
        return self.cell(row, col).number_format

    def visible_cols(self, limit: int | None = None) -> list[int]:
        last = self.ncols if limit is None else min(self.ncols, limit)
        return [c for c in range(last) if c not in self.hidden_cols]


def load_xlsx(path: Path) -> dict[str, Grid]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        grids: dict[str, Grid] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            if ws.sheet_state != "visible":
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
            for r in range(1, ws.max_row + 1):
                line: list[Cell] = []
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    line.append(Cell(cell.value, cell.number_format or ""))
                rows.append(line)
            grids[name] = Grid(rows, hidden_rows, hidden_cols, name)
        return grids
    finally:
        wb.close()


def load_xls(path: Path) -> dict[str, Grid]:
    book = xlrd.open_workbook(str(path), formatting_info=True)
    grids: dict[str, Grid] = {}
    try:
        for sheet in book.sheets():
            if sheet.visibility != 0:
                continue
            hidden_rows = {
                r
                for r in range(sheet.nrows)
                if (info := sheet.rowinfo_map.get(r)) is not None and info.hidden
            }
            hidden_cols = {
                c
                for c in range(sheet.ncols)
                if (info := sheet.colinfo_map.get(c)) is not None and info.hidden
            }
            rows: list[list[Cell]] = []
            for r in range(sheet.nrows):
                line: list[Cell] = []
                for c in range(sheet.ncols):
                    value = sheet.cell_value(r, c)
                    fmt = ""
                    try:
                        xf = book.xf_list[sheet.cell_xf_index(r, c)]
                        fmt = book.format_map[xf.format_key].format_str
                    except Exception:
                        fmt = ""
                    line.append(Cell(value, fmt or ""))
                rows.append(line)
            grids[sheet.name] = Grid(rows, hidden_rows, hidden_cols, sheet.name)
        return grids
    finally:
        book.release_resources()


def _emit_title(out: list[ProcessedRow], spec: dict[str, str]) -> None:
    out.append(ProcessedRow(RowKind.TITLE, [spec["title"]]))
    out.append(ProcessedRow(RowKind.TITLE, [spec["subtitle"]]))


def _emit_section(out: list[ProcessedRow], title: str) -> None:
    cleaned = _keep_note(title) or _rewrite_note(title)
    if cleaned and not _FORBIDDEN_RE.search(cleaned):
        out.append(ProcessedRow(RowKind.SECTION, [cleaned]))


def _emit_note(out: list[ProcessedRow], text: str) -> None:
    cleaned = _keep_note(text)
    if cleaned:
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


def _stack_header(*parts: str) -> str:
    lines = [_clean_text(p) for p in parts if _clean_text(p)]
    return "\n".join(lines)


def _stacked_cell(value: Any) -> str:
    """Keep source line breaks so option headers wrap inside the column."""
    if value is None:
        return ""
    raw = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [_clean_text(line) for line in raw.split("\n")]
    return "\n".join(line for line in lines if line)


_BUCKEYE_WOOD_WORDS = {
    "oak",
    "brown maple",
    "cherry",
    "sap cherry",
    "rustic cherry",
    "hard maple",
    "qswo",
    "rustic qswo",
    "hickory",
    "rustic hick",
    "rustic hickory",
    "elm",
    "wormy maple",
    "curly maple",
    "walnut",
    "fabric",
    "leather",
}


def _buckeye_header_noise(joined: str) -> bool:
    folded = _norm(joined)
    if not folded:
        return True
    if folded in {"wholesale finished price list", "effective date", "name"}:
        return True
    if "effective date" in folded or "wholesale finished price list" in folded:
        return True
    if re.fullmatch(r"\d+", folded):
        return True
    words = folded.split()
    return bool(words) and all(
        word in _BUCKEYE_WOOD_WORDS or word in {"rustic", "hick", "maple", "brown", "sap", "hard", "wormy", "curly"}
        for word in words
    )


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


# ---------------------------------------------------------------------------
# Buckeye Rockers
# ---------------------------------------------------------------------------

_BUCKEYE_WOODS = (
    ("Oak", "Brown Maple"),
    ("Cherry", "Sap Cherry", "Rustic Cherry", "Hard Maple"),
    (
        "Qswo",
        "Rustic Qswo",
        "Hickory",
        "Rustic Hick.",
        "Elm",
        "Wormy Maple",
        "Curly Maple",
    ),
    ("Walnut",),
)
_BUCKEYE_SECTIONS = {
    "desk chairs",
    "bar chairs",
    "gliders",
    "ottomans",
    "rockers",
    "client and lounge chairs",
    "footstools",
}


def _buckeye_header() -> list[str]:
    header = ["Item", "Description"]
    for woods in _BUCKEYE_WOODS:
        label = "\n".join(woods)
        header.append(f"{label}\nFabric")
        header.append(f"{label}\nLeather")
    return header


def _buckeye_qty_discount(text: str) -> bool:
    return bool(
        re.search(
            r"(?i)quantity\s+pricing|\bhides\b|qty\s*disc|quantity\s*disc|"
            r"qty\s+discount|order quantity for a discount",
            text or "",
        )
    )


def _parse_buckeye_product_sheet(
    grid: Grid, multiplier: Decimal, out: list[ProcessedRow]
) -> None:
    header = _buckeye_header()
    rows: list[list[str]] = []
    section = grid.name.replace("_", " ").replace(" and ", " & ")
    option_rows: list[list[str]] = []
    option_header: list[str] = []
    option_cols: list[int] = []
    in_options = False
    notes: list[str] = []

    def flush_products() -> None:
        nonlocal rows
        if rows:
            _emit_section(out, section)
            _emit_table(out, header, rows)
            rows = []

    def flush_options() -> None:
        nonlocal option_rows
        if option_rows and option_header:
            _emit_section(out, "Options")
            _emit_table(out, option_header, option_rows)
            option_rows = []

    for r in range(grid.nrows):
        if not grid.visible_row(r):
            continue
        item = grid.text(r, 1)
        desc = grid.text(r, 2)
        joined = " ".join(
            grid.text(r, c) for c in range(1, 12) if grid.text(r, c)
        )
        if not joined:
            continue
        if _norm(item) in _BUCKEYE_SECTIONS and not desc:
            flush_products()
            flush_options()
            section = item
            in_options = False
            continue
        if item.lower().startswith("options") or item.lower().startswith(
            "special pricing"
        ):
            flush_products()
            flush_options()
            in_options = True
            option_cols = []
            labels = ["Item", "Description"]
            for c in (3, 5, 7, 8, 9, 10):
                label = _stacked_cell(grid.raw(r, c))
                if not label:
                    continue
                folded = label.casefold()
                if "quick" in folded or "qty" in folded or "quantity" in folded:
                    continue
                option_cols.append(c)
                labels.append(label)
            option_header = labels
            continue
        if _norm(item) == "item" and _norm(desc) == "description":
            continue
        if _buckeye_header_noise(joined) and not item:
            continue
        prices = [grid.raw(r, c) for c in range(3, 11)]
        if item and desc and any(_is_number(p) or _clean_text(p) for p in prices):
            if in_options:
                extras = [
                    _price_cell(
                        grid.raw(r, c),
                        multiplier,
                        number_format=grid.fmt(r, c),
                    )
                    for c in option_cols
                ]
                if any(extras):
                    option_rows.append([item, desc] + extras)
            else:
                price_cells = [
                    _price_cell(
                        grid.raw(r, c),
                        multiplier,
                        number_format=grid.fmt(r, c),
                    )
                    for c in range(3, 11)
                ]
                rows.append([item, desc] + price_cells)
            continue
        if in_options:
            flush_options()
            in_options = False
        if _buckeye_header_noise(joined):
            continue
        note = _keep_note(joined)
        if (
            note
            and "not available" not in note.casefold()
            and not _buckeye_qty_discount(note)
        ):
            notes.append(note)
    flush_products()
    flush_options()
    for note in notes:
        _emit_note(out, note)


def process_buckeye(
    chairs_path: Path,
    leather_path: Path,
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("buckeye")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)

    leather = load_xlsx(leather_path)
    grid = next(iter(leather.values()))
    leather_rows: list[list[str]] = []
    extras: list[list[str]] = []
    notes: list[str] = []
    for r in range(grid.nrows):
        left_name = grid.text(r, 1)
        left_price = grid.raw(r, 2)
        right_name = grid.text(r, 4)
        right_price = grid.raw(r, 5)
        if left_name and _is_number(left_price) and _norm(left_name) != "name":
            leather_rows.append(
                [left_name, format_retail(_as_decimal(left_price), multiplier)]
            )
        if right_name and _buckeye_qty_discount(right_name):
            continue
        if (
            right_name
            and _is_number(right_price)
            and "name" not in right_name.casefold()
            and "discount" not in right_name.casefold()
        ):
            if _looks_percent(right_price, grid.fmt(r, 5)):
                extras.append([right_name, _percent_text(_as_decimal(right_price))])
            else:
                leather_rows.append(
                    [
                        right_name,
                        format_retail(_as_decimal(right_price), multiplier),
                    ]
                )
        elif right_name and _norm(right_name) not in {"name", "price sq ft", "price/sq ft"}:
            note = _keep_note(right_name)
            if "half hide" in right_name.casefold() and "12" in right_name:
                extras.append(
                    ["Half Hide add", format_retail(Decimal("12"), multiplier)]
                )
            elif (
                note
                and _norm(note) not in {"name", "whole hide"}
                and not _buckeye_qty_discount(note)
            ):
                notes.append(note)
    _emit_section(out, "Authentex Leather")
    _emit_table(out, ["Name", "Price / sq ft"], leather_rows)
    if extras:
        _emit_table(out, ["Option", "Price"], extras)
    for note in notes:
        _emit_note(out, note)

    book = load_xlsx(chairs_path)
    for name in (
        "Desk_&_Bar_Chairs",
        "Gliders_&_Ottomans",
        "Rockers_&_Lounge_&_Footstools",
    ):
        _parse_buckeye_product_sheet(book[name], multiplier, out)

    misc = book["Misc"]
    _emit_section(out, "Upholstery and Finish Options")
    for r in range(misc.nrows):
        left = " ".join(misc.text(r, c) for c in (1, 2) if misc.text(r, c))
        if not left:
            continue
        if re.search(
            r"(?i)password|viztech|internet|digital file|download|go to |fill in|"
            r"access to images|catalog, and price list",
            left,
        ):
            continue
        if misc.text(r, 1) and misc.text(r, 3) and _is_number(misc.raw(r, 8)):
            continue
        if _norm(left) in {"item", "leather and sales tools"}:
            continue
        note = _keep_note(left)
        if note:
            _emit_note(out, note)
    sample_start = misc.nrows
    for r in range(misc.nrows):
        if _norm(misc.text(r, 1)) == "leather and sales tools":
            sample_start = r
            break
    com_rows: list[list[str]] = []
    for r in range(sample_start):
        for item_c, yds_c, ded_c in ((8, 9, 10), (12, 13, 14)):
            item = misc.text(r, item_c)
            yds = misc.raw(r, yds_c)
            deduct = misc.raw(r, ded_c)
            if (
                item
                and _norm(item) not in {"item", "c o m"}
                and re.search(r"[A-Za-z]", item)
            ):
                com_rows.append(
                    [
                        item,
                        _clean_text(yds) if not _is_blank(yds) else "",
                        _price_cell(
                            deduct, multiplier, number_format=misc.fmt(r, ded_c)
                        ),
                    ]
                )
    if com_rows:
        _emit_section(out, "C.O.M. Yardage")
        _emit_table(out, ["Item", "Yards", "Fabric Deduct"], com_rows)
    return out


# ---------------------------------------------------------------------------
# Criswell Furniture
# ---------------------------------------------------------------------------

_CRISWELL_SKIP = {
    "markup",
    "cover",
    "terms",
    "quick ship",
    "backcover",
    "back",
    "index",
}


def _criswell_wood_headers(grid: Grid, start: int, end: int, cols: list[int]) -> list[str]:
    stacks = {c: [] for c in cols}
    for r in range(start, end):
        for c in cols:
            text = grid.text(r, c)
            if text and _norm(text) not in {"finished", "unfinished"}:
                stacks[c].append(text)
    return ["\n".join(stacks[c]) if stacks[c] else "Price" for c in cols]


def _parse_criswell_grid(
    grid: Grid,
    multiplier: Decimal,
    out: list[ProcessedRow],
    *,
    section_prefix: str = "",
) -> None:
    limit = 6 if grid.ncols >= 10 else min(grid.ncols, 8)
    price_cols = [2, 4] if limit >= 5 else [1, 3]
    woods: list[str] = []
    table_rows: list[list[str]] = []
    section = _rewrite_note(section_prefix or grid.name.strip())
    header_start: int | None = None
    last_title = ""
    last_emitted = ""

    def flush() -> None:
        nonlocal table_rows, last_emitted
        if table_rows and woods:
            title = last_title or section
            if title != last_emitted:
                _emit_section(out, title)
                last_emitted = title
            _emit_table(out, ["Item", "Description"] + woods, table_rows)
            table_rows = []

    r = 0
    while r < grid.nrows:
        if not grid.visible_row(r):
            r += 1
            continue
        texts = [grid.text(r, c) for c in range(limit)]
        joined = " ".join(t for t in texts if t)
        if not joined:
            r += 1
            continue
        price_hits = [
            c for c in price_cols if c < limit and _is_number(grid.raw(r, c))
        ]
        wood_in_price_cols = any(
            token in _norm(texts[c])
            for c in price_cols
            if c < len(texts)
            for token in ("oak", "maple", "cherry", "hickory", "qswo", "elm")
        )
        headerish = (not price_hits) and (
            any(_norm(t) == "finished" for t in texts) or wood_in_price_cols
        )
        if headerish and not price_hits:
            if header_start is None:
                header_start = r
            r += 1
            while r < grid.nrows:
                nxt = [grid.text(r, c) for c in range(limit)]
                nxt_prices = [
                    c for c in price_cols if c < limit and _is_number(grid.raw(r, c))
                ]
                if nxt_prices:
                    break
                if any(_norm(t) in {"finished", "unfinished"} for t in nxt) or (
                    any(nxt[c] for c in range(min(2, limit), limit))
                    and not nxt[0]
                ):
                    r += 1
                    continue
                break
            woods = _criswell_wood_headers(
                grid, header_start, r, [c for c in price_cols if c < limit]
            )
            header_start = None
            continue
        if price_hits and woods:
            item = texts[0]
            desc = texts[1] if len(texts) > 1 else ""
            if not desc:
                desc = item
                item = ""
            prices = [
                _price_cell(
                    grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                )
                for c in price_cols
                if c < limit
            ]
            table_rows.append([item, desc] + prices)
            r += 1
            continue
        flush()
        title = texts[0] or joined
        cleaned = _transform_embedded_prices(title, multiplier)
        if cleaned and re.search(r"(?i)per pull for all non-standard hardware", cleaned):
            r += 1
            continue
        if cleaned:
            if len(cleaned) < 90 and not cleaned.endswith("."):
                if cleaned != last_title:
                    last_title = cleaned
                    section = cleaned
            else:
                _emit_note(out, cleaned)
        r += 1
    flush()


def _parse_criswell_options(
    grid: Grid, multiplier: Decimal, out: list[ProcessedRow]
) -> None:
    woods = _criswell_wood_headers(grid, 0, 6, [1, 3])
    rows: list[list[str]] = []
    notes: list[str] = []
    hand_rows: list[list[str]] = []
    in_hand = False
    for r in range(6, grid.nrows):
        label = grid.text(r, 0)
        p1 = grid.raw(r, 1)
        p2 = grid.raw(r, 3)
        if label and "handplaned" in label.casefold():
            in_hand = True
            continue
        if label and (_is_number(p1) or _is_number(p2)):
            target = hand_rows if in_hand else rows
            target.append(
                [
                    label,
                    _price_cell(p1, multiplier, number_format=grid.fmt(r, 1)),
                    _price_cell(p2, multiplier, number_format=grid.fmt(r, 3)),
                ]
            )
        elif label:
            note = _transform_embedded_prices(label, multiplier)
            if note:
                notes.append(note)
    _emit_section(out, "Bedroom Options")
    _emit_table(out, ["Option"] + woods, rows)
    if hand_rows:
        _emit_section(out, "Handplaned Options")
        _emit_table(
            out,
            ["Item", "Handplaned Top", "Distressed"],
            hand_rows,
        )
    for note in notes:
        _emit_note(out, note)


def _parse_criswell_finish(
    grid: Grid, multiplier: Decimal, out: list[ProcessedRow]
) -> None:
    header = [
        "Item",
        "Finish",
        "Glaze",
        "Distress",
        "Glaze and Distress",
        "Paint",
    ]
    rows = []
    for r in range(grid.nrows):
        item = grid.text(r, 0)
        prices = [grid.raw(r, c) for c in (3, 4, 5, 6, 7)]
        if item and any(_is_number(p) for p in prices):
            rows.append(
                [item]
                + [
                    _price_cell(
                        grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                    )
                    for c in (3, 4, 5, 6, 7)
                ]
            )
    _emit_section(out, "Custom Finish Prices")
    _emit_table(out, header, rows)


def _parse_criswell_hardware(grid: Grid, out: list[ProcessedRow]) -> None:
    rows = []
    for r in range(grid.nrows):
        name = grid.text(r, 0)
        pull = grid.text(r, 3)
        knob = grid.text(r, 4)
        if name and (pull or knob) and "pull" not in name.casefold():
            rows.append([name, pull, knob])
    _emit_section(out, "Standard Hardware")
    _emit_table(out, ["Collection", "Pull", "Knob"], rows)


def process_criswell(
    bedroom_path: Path,
    beds_path: Path,
    living_path: Path,
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("criswell")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    _emit_note(
        out,
        "These prices include standard full extension side mount drawer slides.",
    )
    _emit_note(out, "Please add $3 per pull for all non-standard hardware.")
    _emit_note(out, "Walnut, add 75% to the oak price.")
    _emit_note(out, "Dust covers, add $33 per drawer.")
    _emit_note(out, "White wash 5% on oak price.")
    _emit_note(
        out,
        "All stains not in stock will need to be brought in, or add $27.",
    )

    bedroom = load_xlsx(bedroom_path)
    options = bedroom.get("Options ") or bedroom.get("Options")
    if options is not None:
        _parse_criswell_options(options, multiplier, out)
    if "Standard HDW" in bedroom:
        _parse_criswell_hardware(bedroom["Standard HDW"], out)
    for name, grid in bedroom.items():
        folded = name.strip().casefold()
        if folded in _CRISWELL_SKIP or folded in {
            "options",
            "standard hdw",
            "finish prices",
        }:
            continue
        _parse_criswell_grid(grid, multiplier, out, section_prefix=name.strip())
    if "Finish Prices" in bedroom:
        _parse_criswell_finish(bedroom["Finish Prices"], multiplier, out)

    beds = load_xlsx(beds_path)
    for name, grid in beds.items():
        if name.strip().casefold() == "markup":
            continue
        _parse_criswell_grid(
            grid, multiplier, out, section_prefix="Beds for Every Taste"
        )

    living = load_xlsx(living_path)
    _emit_section(out, "Living Room")
    _emit_note(out, 'Any custom changes from 1" to 5" add 10%. From 6" to 12" add 20%.')
    for name, grid in living.items():
        if name.strip().casefold() in _CRISWELL_SKIP | {"markup", "cover"}:
            continue
        _parse_criswell_grid(grid, multiplier, out, section_prefix=name.strip())
    return out


# ---------------------------------------------------------------------------
# Crystal Valley Hardwoods
# ---------------------------------------------------------------------------

def _crystal_header_label(text: str) -> str:
    cleaned = _rewrite_note(text.replace("\n", " "))
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" ,")
    cleaned = re.sub(r"(?i)^quick\s*ships?\s*", "", cleaned).strip()
    return cleaned


def process_crystal(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("crystal")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    _emit_note(
        out,
        "For Rustic Cherry, Rustic Hickory, add 5% to Oak Prices. "
        "For Red Cherry or Hard Maple, add 10% to Br. Maple prices.",
    )
    book = load_xls(path)
    grid = None
    for name, candidate in book.items():
        if "wholesale" in name.casefold():
            grid = candidate
            break
    if grid is None:
        raise ValueError("Crystal Valley wholesale sheet missing")

    header: list[str] = []
    price_cols: list[int] = []
    prefix_cols: list[int] = []
    table_rows: list[list[str]] = []
    section = "Occasional Tables"
    pending_hardware = ""
    visible = [c for c in grid.visible_cols() if c <= 11]

    def flush() -> None:
        nonlocal table_rows, pending_hardware
        if table_rows and header:
            _emit_section(out, section)
            if pending_hardware:
                _emit_note(out, pending_hardware)
                pending_hardware = ""
            _emit_table(out, header, table_rows)
            table_rows = []

    for r in range(grid.nrows):
        if not grid.visible_row(r):
            continue
        texts = {c: grid.text(r, c) for c in visible if grid.text(r, c)}
        if not texts:
            continue
        joined = " ".join(texts.values())
        first = texts.get(0, "")
        if _norm(first).startswith("id") or (
            any(_norm(t).startswith("id") for t in texts.values())
        ):
            flush()
            prefix_cols = []
            price_cols = []
            labels: list[str] = []
            woods: list[str] = []
            for c in visible:
                t = grid.text(r, c)
                n = _norm(t)
                if not t:
                    continue
                if "finishing" in n or n == "cost" or "estimated" in n:
                    continue
                if n in {"unfinished", "finished"}:
                    continue
                if n.startswith("id"):
                    prefix_cols.append(c)
                    labels.append("Item #")
                    continue
                if n == "description":
                    prefix_cols.append(c)
                    labels.append("Description")
                    continue
                if n == "dimensions":
                    prefix_cols.append(c)
                    labels.append("Dimensions")
                    continue
                label = _crystal_header_label(t)
                if label:
                    price_cols.append(c)
                    woods.append(label)
            if not prefix_cols:
                prefix_cols = [0]
                labels = ["Item #"]
            header = labels + woods
            continue
        if _norm(joined) in {"unfinished", "finished"}:
            continue
        if price_cols:
            prices = [
                _price_cell(
                    grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                )
                for c in price_cols
            ]
            prefix = [_rewrite_note(grid.text(r, c)) or grid.text(r, c) for c in prefix_cols]
            if any(p.startswith("$") or p == "N/A" for p in prices) and any(prefix):
                table_rows.append(prefix + prices)
                continue
        flush()
        note = _keep_note(joined)
        if not note:
            rewritten = _rewrite_note(joined)
            if rewritten and not _FORBIDDEN_RE.search(rewritten):
                note = rewritten
        if note and "price list" not in note.casefold():
            note = re.sub(r"(?i)\b(?:finished|unfinished)\b", "", note).strip(" ,")
            title = first or note
            hardware = texts.get(2, "")
            collection = bool(
                re.search(
                    r"(?i)occasional|dining|bedroom|table|collection|hutch|desk",
                    title,
                )
            )
            if collection and len(title) < 100:
                section = title.rstrip(" .")
                if hardware and hardware not in section:
                    section = f"{section} ({hardware.strip(' #')})"
                pending_hardware = ""
            elif note and len(note) < 100 and not note.endswith("."):
                section = note
            elif note:
                _emit_note(out, note)
    flush()
    return out


# ---------------------------------------------------------------------------
# Ebony Woodworking
# ---------------------------------------------------------------------------

_EBONY_VISIBLE_WOODS = (
    "Wormy Maple",
    "Walnut, Spalted Maple, Cherry, QSWO",
)
_EBONY_SLAB_WOODS = (
    "Wormy Maple, Cherry and Oak",
    "Walnut, Spalted Maple, Hickory, Spalted Sycamore",
)


def process_ebony(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("ebony")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    grid = book["Prices"]
    woods = _EBONY_VISIBLE_WOODS
    header = ["Item #", "Size", "Description", *woods]
    table_rows: list[list[str]] = []
    section = "Tables"
    use_hidden_prices = False

    def flush() -> None:
        nonlocal table_rows
        if table_rows:
            _emit_section(out, section)
            _emit_table(out, header, table_rows)
            table_rows = []

    for r in range(grid.nrows):
        item = grid.text(r, 0)
        size = grid.text(r, 1)
        desc = grid.text(r, 2)
        visible_left = grid.raw(r, 3)
        visible_right = grid.raw(r, 4)
        hidden_left = grid.raw(r, 5, allow_hidden=True)
        hidden_right = grid.raw(r, 6, allow_hidden=True)
        joined = " ".join(x for x in (item, size, desc) if x)
        if _norm(item) in {"item", "item #"} or _norm(desc) == "item description":
            flush()
            continue
        if item and not desc and not size and not _is_number(visible_left):
            if "solid slab" in item.casefold():
                flush()
                section = item
                use_hidden_prices = True
                woods = _EBONY_SLAB_WOODS
                header = ["Item #", "Size", "Description", *woods]
                continue
            if item and not _is_number(visible_left):
                flush()
                cleaned = _keep_note(item) or _rewrite_note(item)
                if cleaned and "options" not in cleaned.casefold():
                    section = cleaned
                    use_hidden_prices = False
                    woods = _EBONY_VISIBLE_WOODS
                    header = ["Item #", "Size", "Description", *woods]
                continue
        left = hidden_left if use_hidden_prices else visible_left
        right = hidden_right if use_hidden_prices else visible_right
        priced = (
            _is_number(left)
            or _is_number(right)
            or _PLACEHOLDER_RE.match(_clean_text(left) or "x")
            or _PLACEHOLDER_RE.match(_clean_text(right) or "x")
            or _clean_text(left) in {"------"}
            or _clean_text(right) in {"------"}
            or re.search(r"(?i)call nathan", _clean_text(visible_left) or "")
        )
        if (item or desc) and priced and (item or size or desc):
            table_rows.append(
                [
                    item if not isinstance(grid.raw(r, 0), (int, float)) else _clean_text(grid.raw(r, 0)),
                    size,
                    desc,
                    _price_cell(left, multiplier) or "N/A",
                    _price_cell(right, multiplier) or "N/A",
                ]
            )
            continue
        flush()
        note_src = desc or item or joined
        if note_src:
            transformed = _transform_embedded_prices(note_src, multiplier)
            if transformed:
                _emit_note(out, transformed)

    flush()
    base_rows: list[list[str]] = []
    section_name = ""
    for r in range(grid.nrows):
        item = grid.text(r, 0)
        price = grid.raw(r, 3)
        if item and "options" in item.casefold():
            if base_rows:
                _emit_section(out, section_name)
                _emit_table(out, ["Description", "Price"], base_rows)
                base_rows = []
            section_name = item
            continue
        if section_name and item and _is_number(price):
            base_rows.append([item, format_retail(_as_decimal(price), multiplier)])
        elif section_name and item:
            note = _transform_embedded_prices(item, multiplier)
            if note:
                _emit_note(out, note)
    if base_rows:
        _emit_section(out, section_name or "Base Options")
        _emit_table(out, ["Description", "Price"], base_rows)
    return out


# ---------------------------------------------------------------------------
# Hillside Chair
# ---------------------------------------------------------------------------

def _hillside_header_info(grid: Grid, row: int) -> tuple[list[str], list[int], int] | None:
    woods: list[str] = []
    wood_cols: list[int] = []
    for c in range(4, min(grid.ncols, 16)):
        if c in grid.hidden_cols:
            continue
        text = grid.text(row, c)
        n = _norm(text)
        if not text or n in {"unf", "fin", "unfinished", "finished"}:
            continue
        if "$" in text or len(text) > 48 or "add" in n:
            continue
        if any(
            token in n
            for token in ("oak", "maple", "cherry", "hickory", "walnut", "elm", "qswo")
        ):
            woods.append(re.sub(r"\s+", " ", text.replace("\n", " ")).strip())
            wood_cols.append(c)
    if not woods:
        return None
    fin_row = row + 1
    # Some sheets leave a blank row between wood names and Unf/Fin.
    if fin_row < grid.nrows and not any(
        _norm(grid.text(fin_row, c)) in {"unf", "fin"}
        for c in range(4, min(grid.ncols, 16))
    ):
        fin_row = row + 2
    if fin_row >= grid.nrows:
        return None
    if not any(
        _norm(grid.text(fin_row, c)) in {"unf", "fin", "unfinished", "finished"}
        for c in range(4, min(grid.ncols, 16))
    ):
        return None
    finished_cols = [
        c
        for c in range(min(grid.ncols, 16))
        if c not in grid.hidden_cols and _norm(grid.text(fin_row, c)) in {"fin", "finished"}
    ]
    if not finished_cols:
        finished_cols = [c + 1 for c in wood_cols]
    return woods, finished_cols, fin_row


def process_hillside(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("hillside")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)

    finish = book["Sheet2"]
    _emit_section(out, "Finish Options")
    finish_rows = []
    for r in range(finish.nrows):
        label = finish.text(r, 0)
        amount = finish.raw(r, 12)
        if not label:
            continue
        if re.search(r"(?i)approx|unfinished|subject to change|effective|finishing", label):
            continue
        if _as_decimal(amount) is None:
            note = _keep_note(label)
            if note:
                _emit_note(out, note)
            continue
        # Drop unfinished-to-finished dollar adds; keep percent and distressing.
        if not _looks_percent(amount, finish.fmt(r, 12)) and re.search(
            r"(?i)chair|stool|bench", label
        ):
            continue
        finish_rows.append(
            [
                label,
                _price_cell(
                    amount, multiplier, number_format=finish.fmt(r, 12)
                ),
            ]
        )
    _emit_table(out, ["Option", "Price"], finish_rows)

    for name in [f"Sheet{i}" for i in range(3, 11)]:
        grid = book[name]
        woods: list[str] = []
        fin_cols: list[int] = []
        table_rows: list[list[str]] = []
        section = ""
        notes: list[str] = []
        desc_col = 2

        def flush() -> None:
            nonlocal table_rows
            if table_rows and woods:
                _emit_section(out, section or "Chairs")
                _emit_table(out, ["Item", "Description"] + woods, table_rows)
                table_rows = []

        r = 0
        while r < grid.nrows:
            info = _hillside_header_info(grid, r)
            if info is not None:
                flush()
                woods, fin_cols, fin_row = info
                title = grid.text(r, 0)
                if title:
                    section = re.sub(r"\s+", " ", title.replace("\n", " ")).strip()
                # description sits left of the first unfinished/finished pair
                first_price = min(fin_cols) - 1 if fin_cols else 5
                desc_col = 3 if grid.text(fin_row, 3) == "" else 2
                for c in range(1, first_price):
                    if grid.text(r + 1, c) or any(
                        grid.text(rr, c) for rr in range(fin_row + 1, min(fin_row + 4, grid.nrows))
                    ):
                        desc_col = c
                r = fin_row + 1
                continue
            suffix = grid.text(r, 0).replace("\u00a0", "").strip()
            desc = ""
            for c in (desc_col, 3, 2, 1):
                candidate = grid.text(r, c)
                if candidate and not _is_number(candidate) and _norm(candidate) not in {
                    "unf",
                    "fin",
                }:
                    desc = candidate
                    break
            prices = [
                _price_cell(
                    grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                )
                for c in fin_cols
            ] if fin_cols else []
            if prices and any(p.startswith("$") for p in prices) and (desc or suffix):
                item = suffix
                if not desc:
                    desc = suffix
                    item = ""
                # wood-specific adders sit on the unfinished columns
                if fin_cols and not any(prices) :
                    pass
                table_rows.append([item, desc] + prices)
                r += 1
                continue
            # option adders priced by wood on unfinished columns
            if woods and fin_cols:
                add_prices = []
                for c in fin_cols:
                    raw = grid.raw(r, c - 1)
                    if not _is_number(raw):
                        raw = grid.raw(r, c)
                    add_prices.append(
                        _price_cell(raw, multiplier, number_format=grid.fmt(r, c))
                    )
                label = grid.text(r, 0) or desc
                if label and any(p.startswith("$") for p in add_prices) and "add" in label.casefold():
                    table_rows.append(["", label] + add_prices)
                    r += 1
                    continue
            flush()
            blob_parts = []
            for c in range(0, 15):
                if c in grid.hidden_cols:
                    continue
                raw = grid.raw(r, c)
                if isinstance(raw, str) and raw.strip():
                    blob_parts.append(raw)
            if blob_parts:
                for part in blob_parts:
                    for line in str(part).splitlines():
                        transformed = _transform_embedded_prices(line, multiplier)
                        if transformed:
                            notes.append(transformed)
            r += 1
        flush()
        for note in notes:
            _emit_note(out, note)
    return out


# ---------------------------------------------------------------------------
# Indian Trail Furniture
# ---------------------------------------------------------------------------

def process_indian(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("indian")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path)
    grid = book["RETAIL"]
    _emit_note(out, "All finished prices are Category 1 prices.")
    _emit_note(out, "Category 2 colors add 24%. Category 3 colors add 41%.")
    _emit_note(out, "Two tone and 0 or 60 sheen add 12%.")

    woods: list[str] = []
    price_cols = [7, 8, 9]
    table_rows: list[list[str]] = []
    section = "Beds"
    last_size = ""
    started_products = False

    def flush() -> None:
        nonlocal table_rows
        if table_rows and woods:
            _emit_section(out, section)
            _emit_table(out, ["Item #", "Size", "Description"] + woods, table_rows)
            table_rows = []

    r = 0
    while r < grid.nrows:
        if not grid.visible_row(r):
            r += 1
            continue
        wood_cells = [grid.text(r, c) for c in price_cols]
        if all(wood_cells) and any(
            token in _norm(" ".join(wood_cells))
            for token in ("oak", "cherry", "maple", "hickory", "walnut")
        ):
            flush()
            woods = [
                re.sub(r"\s+", " ", w.replace("\n", ", ")).strip(" ,")
                for w in wood_cells
            ]
            started_products = True
            hb = grid.text(r, 2)
            if hb:
                _emit_note(out, hb)
            r += 1
            continue
        sku = grid.text(r, 0, allow_hidden=True)
        size = grid.text(r, 1)
        desc = grid.text(r, 2)
        prices_raw = [grid.raw(r, c) for c in price_cols]
        if sku and any(_is_number(v) for v in prices_raw):
            if size:
                last_size = size
            table_rows.append(
                [sku, size or last_size, desc]
                + [
                    _price_cell(v, multiplier, number_format=grid.fmt(r, c))
                    for v, c in zip(prices_raw, price_cols)
                ]
            )
            r += 1
            continue
        # Bed seats put the SKU in column B.
        if (not sku) and size and any(_is_number(v) for v in prices_raw):
            table_rows.append(
                ["", size, desc]
                + [
                    _price_cell(v, multiplier, number_format=grid.fmt(r, c))
                    for v, c in zip(prices_raw, price_cols)
                ]
            )
            r += 1
            continue
        flush()
        if not started_products and r < 146:
            # Drop the dealer letter, terms, and group index.
            r += 1
            continue
        # Special finished group tables keep wood names over columns H/I.
        special_woods = [grid.text(r, 7), grid.text(r, 8)]
        if (
            any(special_woods)
            and not any(_is_number(grid.raw(r, c)) for c in (7, 8))
            and any(
                token in _norm(" ".join(special_woods))
                for token in ("oak", "maple", "hickory", "cherry", "only")
            )
        ):
            group_name = grid.text(r, 2) or section
            group_rows = []
            rr = r + 1
            while rr < grid.nrows:
                label = grid.text(rr, 2)
                p1 = grid.raw(rr, 7)
                p2 = grid.raw(rr, 8)
                if label and (_is_number(p1) or _is_number(p2)):
                    group_rows.append(
                        [
                            label,
                            _price_cell(p1, multiplier, number_format=grid.fmt(rr, 7)),
                            _price_cell(p2, multiplier, number_format=grid.fmt(rr, 8)),
                        ]
                    )
                    rr += 1
                    continue
                break
            if group_rows:
                woods_now = [
                    re.sub(r"\s+", " ", w.replace("\n", ", ")).strip(" ,") or "Price"
                    for w in special_woods
                ]
                _emit_section(out, group_name)
                _emit_table(out, ["Size"] + woods_now, group_rows)
                r = rr
                continue
            r += 1
            continue
        label = grid.text(r, 1) or grid.text(r, 2)
        if grid.text(r, 1) and not sku and not any(_is_number(v) for v in prices_raw):
            if len(grid.text(r, 1)) < 60:
                section = grid.text(r, 1)
        opt_price = grid.raw(r, 7)
        opt_label = grid.text(r, 2) or grid.text(r, 1)
        if opt_label and _is_number(opt_price):
            unit = grid.text(r, 8)
            if _looks_percent(opt_price, grid.fmt(r, 7)) or (
                _as_decimal(opt_price) is not None
                and abs(_as_decimal(opt_price)) < 1
            ):
                price = _percent_text(_as_decimal(opt_price))
            else:
                price = _price_cell(
                    opt_price, multiplier, number_format=grid.fmt(r, 7)
                )
            extra = f"{opt_label}: {price}"
            if unit and not _is_number(unit):
                extra += f" {unit}"
            note = _keep_note(extra) or _rewrite_note(extra)
            if note:
                _emit_note(out, note)
            r += 1
            continue
        joined = " ".join(
            grid.text(r, c) for c in range(1, 11) if grid.text(r, c)
        )
        if "finished prices" in joined.casefold():
            r += 1
            continue
        note = _keep_note(joined)
        if note:
            _emit_note(out, note)
        r += 1
    flush()
    return out


# ---------------------------------------------------------------------------
# INTEG Wood Products
# ---------------------------------------------------------------------------

_INTEG_SKIP = {
    "personalization",
    "cover",
    "contents",
    "about us",
    "dealer notes",
    "back cover",
}


def process_integ(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("integ")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xls(path)
    info = book.get("Info")
    if info is not None:
        _emit_section(out, "Additional Wood Species")
        for r in range(info.nrows):
            left = info.text(r, 1) or info.text(r, 0)
            right = info.text(r, 2)
            blob = " ".join(x for x in (left, right) if x)
            if re.search(r"(?i)alder|maple|elm|hickory|oak|cherry|walnut", blob):
                note = _keep_note(blob.replace(".", " ").strip())
                if note:
                    _emit_note(out, note)
        _emit_note(out, "Any painted furniture: 10% upcharge on finished price.")
        _emit_note(out, "2-Tone: 10%. 2-Tone top only: 5%.")
        _emit_note(out, "Any 2 step stains: 15%. Any 3 step stains: 20%.")
        _emit_note(out, "Any non-stock hardware is $9 per pull or knob.")

    for name, grid in book.items():
        folded = name.strip().casefold()
        if folded in _INTEG_SKIP or folded == "info":
            continue
        if folded == "upgrades":
            rows = []
            for rr in range(grid.nrows):
                sku = grid.text(rr, 2)
                desc = grid.text(rr, 3)
                price = grid.raw(rr, 5)
                if sku and (_is_number(price) or _NA_RE.match(_clean_text(price) or "")):
                    rows.append(
                        [
                            sku,
                            desc,
                            _price_cell(
                                price, multiplier, number_format=grid.fmt(rr, 5)
                            ),
                        ]
                    )
            if rows:
                _emit_section(out, "Upgrades and Options")
                _emit_table(out, ["Item #", "Description", "Price"], rows)
            continue

        woods: list[str] = []
        price_cols: list[int] = []
        table_rows: list[list[str]] = []
        section = "TV Stands" if "quick" in folded else name.strip()
        item = ""
        size = ""

        def flush() -> None:
            nonlocal table_rows
            if table_rows and woods:
                _emit_section(out, section)
                _emit_table(out, ["Item #", "Size"] + woods, table_rows)
                table_rows = []

        r = 0
        while r < grid.nrows:
            if not grid.visible_row(r):
                r += 1
                continue
            if _norm(grid.text(r, 2)) in {"item", "item #"} or grid.text(r, 2) == "Item #":
                flush()
                cols = []
                top = []
                for c in grid.visible_cols(11):
                    t = grid.text(r, c)
                    n = _norm(t)
                    if n in {"item", "item #", "size"} or not t:
                        continue
                    if "finish" in n or n == "cost":
                        continue
                    cols.append(c)
                    top.append(t)
                bottom = (
                    [grid.text(r + 1, c) for c in cols] if r + 1 < grid.nrows else []
                )
                woods = []
                price_cols = cols
                for a, b in zip(top, bottom or [""] * len(top)):
                    woods.append(_stack_header(a, b) if b else a)
                r += 2 if bottom and any(bottom) else 1
                continue
            status = _norm(grid.text(r, 4))
            if status == "unfinished":
                if grid.text(r, 2) and grid.text(r, 2) not in {'"', '""'}:
                    item = grid.text(r, 2)
                if grid.text(r, 3):
                    size = grid.text(r, 3)
                r += 1
                continue
            if status == "finished" and price_cols:
                if grid.text(r, 2) and grid.text(r, 2) not in {'"', '""'}:
                    item = grid.text(r, 2)
                if grid.text(r, 3) and grid.text(r, 3) not in {'"', '""'}:
                    size = grid.text(r, 3)
                prices = [
                    _price_cell(
                        grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                    )
                    for c in price_cols
                ]
                if any(prices):
                    table_rows.append([item, size] + prices)
                r += 1
                continue
            if price_cols and any(_is_number(grid.raw(r, c)) or _NA_RE.match(grid.text(r, c) or "") for c in price_cols):
                label_item = grid.text(r, 2) or item
                label_size = grid.text(r, 3) or grid.text(r, 2)
                prices = [
                    _price_cell(
                        grid.raw(r, c), multiplier, number_format=grid.fmt(r, c)
                    )
                    or ("N/A" if _NA_RE.match(grid.text(r, c) or "") else "")
                    for c in price_cols
                ]
                if any(prices):
                    table_rows.append([label_item, label_size] + prices)
                r += 1
                continue
            flush()
            title = grid.text(r, 2) or grid.text(r, 1)
            cleaned = _keep_note(title)
            if cleaned and "integ wood" not in cleaned.casefold() and cleaned not in {
                "2026",
                "Pricelist",
            }:
                if len(cleaned) < 80:
                    section = cleaned
                else:
                    _emit_note(out, cleaned)
            r += 1
        flush()
    return out


PROCESSORS = {
    "buckeye": lambda sources, multiplier: process_buckeye(
        sources["chairs"], sources["leather"], multiplier=multiplier
    ),
    "criswell": lambda sources, multiplier: process_criswell(
        sources["bedroom"],
        sources["beds"],
        sources["living"],
        multiplier=multiplier,
    ),
    "crystal": lambda sources, multiplier: process_crystal(
        sources["book"], multiplier=multiplier
    ),
    "ebony": lambda sources, multiplier: process_ebony(
        sources["book"], multiplier=multiplier
    ),
    "hillside": lambda sources, multiplier: process_hillside(
        sources["book"], multiplier=multiplier
    ),
    "indian": lambda sources, multiplier: process_indian(
        sources["book"], multiplier=multiplier
    ),
    "integ": lambda sources, multiplier: process_integ(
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
    from scripts.pdf_builder import build_retail_pdf_processed

    spec = builder_by_key(key)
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
    parser = argparse.ArgumentParser(description="Build Savannah Batch A retail PDFs")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    parser.add_argument("--only", nargs="*", choices=[b["key"] for b in BUILDERS])
    args = parser.parse_args(argv)
    build_all(updated=args.updated, multiplier=args.multiplier, keys=args.only)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
