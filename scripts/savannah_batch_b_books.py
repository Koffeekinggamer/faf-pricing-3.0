"""Savannah Batch B retail books.

Rebuilds six finished-price PDFs from staged dealer workbooks:
Townline Furniture, Hoosier Crafts, Hoosier Home Furniture,
J&R Woodworking, Kohler Woodcraft, and L&N Woodworking.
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

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-19"
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/savannah-batch-b")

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
_FIN_COST_RE = re.compile(
    r"\[\s*fin\.?\s*cost\s*\$?\s*([\d,]+(?:\.\d+)?)\s*\]",
    re.I,
)
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|ftp access|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"lagrange|middlebury|nappanee|shipshewana|46761|46540|46550|46565|"
    r"purchase order|payment terms|finance charg|net\s*\d+|"
    r"enter markup|markup percentage|add markup|"
    r"unfinished deduct|all unfinished|unfinished product|"
    r"call for|contact us|please contact|"
    r"quick\s*ship|quickship|"
    r"internet policy|terms:"
    r")",
    re.I,
)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "townline",
        "name": "Townline Furniture",
        "pdf": "sheets/Townline_Furniture.pdf",
        "title": "Townline Furniture Retail Price List",
        "subtitle": "Effective Mar 1, 2026",
    },
    {
        "key": "hoosier_crafts",
        "name": "Hoosier Crafts",
        "pdf": "sheets/Hoosier_Crafts.pdf",
        "title": "Hoosier Crafts Retail Price List",
        "subtitle": "Effective Apr 1, 2026",
    },
    {
        "key": "hoosier_home",
        "name": "Hoosier Home Furniture",
        "pdf": "sheets/Hoosier_Home_Furniture.pdf",
        "title": "Hoosier Home Furniture Retail Price List",
        "subtitle": "Effective Mar 16, 2026",
    },
    {
        "key": "jr",
        "name": "J&R Woodworking",
        "pdf": "sheets/J_R_Woodworking.pdf",
        "title": "J&R Woodworking Retail Price List",
        "subtitle": "2026",
    },
    {
        "key": "kohler",
        "name": "Kohler Woodcraft",
        "pdf": "sheets/Kohler_Woodcraft.pdf",
        "title": "Kohler Woodcraft Retail Price List",
        "subtitle": "Effective May 1, 2026",
    },
    {
        "key": "ln",
        "name": "L&N Woodworking",
        "pdf": "sheets/L_N_Woodworking.pdf",
        "title": "L&N Woodworking Retail Price List",
        "subtitle": "Effective Mar 17, 2026",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}

_TOWNLINE_WOODS = (
    "Oak, Br. Maple,\nSap Cherry, Rough Sawn",
    "Rustic Wht Oak,\nRustic Cherry,\nRustic QSWO,\nRustic Hickory",
    "Hard Maple,\nCherry, Hickory",
    "Rustic Walnut,\nReclaimed Barn Wood,\nQSWO",
    "Plain Sawn\nWhite Oak, Elm,\nWalnut",
)
_HC_WOODS = (
    "Oak, Wormy Maple,\nRough Sawn Wormy Maple",
    "Rustic Hickory,\nRustic Cherry,\nSap Cherry,\nBrown Maple",
    "Grey Elm, Hard Maple,\nHickory, Rustic\nWhite Oak & Cherry",
    "White Oak,\nQuarter Sawn Oak",
    "Walnut",
)
_HHF_WOODS = (
    "Oak",
    "Rustic Cherry,\nSap Cherry,\nRustic Hickory,\nRustic QSWO",
    "Wormy Maple,\nBrown Maple",
    "Cherry, Hickory,\nHard Maple",
    "Rustic Walnut,\nElm, QSWO",
    "Walnut",
    "Rustic Cherry or\nRustic Hickory\nBrown Maple Combo",
    "Rustic Walnut\nBrown Maple Combo",
)
_HHF_PIE_WOODS = ("Red Oak", "Br Maple", "Cherry", "QSWO")
_LN_WOODS = ("Oak", "Cherry", "Walnut", "R. Cherry\nBr. Maple", "R. Walnut")
_KOHLER_WOODS = (
    "Oak",
    "QSWO",
    "Brown Maple, Elm,\nCherry and Brown Maple\nand Elm Mixed",
    "Hickory, Rustic Cherry,\nRustic QSWO",
)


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
        raise KeyError(f"Unknown Savannah Batch B builder {key!r} ({known})") from exc


def default_sources() -> dict[str, dict[str, Path]]:
    return {
        "townline": {"book": SOURCE_ROOT / "townline" / "Townline.xlsx"},
        "hoosier_crafts": {
            "book": SOURCE_ROOT / "hoosier-crafts" / "HC_2026_Pricelist_0326.xlsx",
        },
        "hoosier_home": {
            "book": SOURCE_ROOT
            / "hoosier-home-furniture"
            / "HHF_2026_Pricelist_0326-1.xlsx",
        },
        "jr": {"book": SOURCE_ROOT / "jr-woodworking" / "J_and_R_2026_306462.xlsx"},
        "kohler": {
            "book": SOURCE_ROOT / "kohler-woodcraft" / "KWC_2026_Pricelist_0526.xlsx",
        },
        "ln": {
            "furniture": SOURCE_ROOT
            / "ln-woodworking"
            / "LNWW_2026_Pricelist_1026.xlsx",
            "bookcase": SOURCE_ROOT
            / "ln-woodworking"
            / "LNWW_2026_Bookcase_Pricelist_1026.xlsx",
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
    t = _FIN_COST_RE.sub("", t)
    t = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", t)
    t = re.sub(r"(?i)\bquickships?\b", "", t)
    t = re.sub(r"(?i)\bhardware cost\b", "custom hardware", t)
    t = re.sub(r"(?i)\bunit cost\b", "unit price", t)
    t = re.sub(r"(?i)\btotal cost\b", "total price", t)
    t = re.sub(r"(?i)\bcost\b", "price", t)
    t = re.sub(r"(?i)\bfinish(?:ing)? cost\b", "finished price", t)
    t = re.sub(r"(?i)\bfinished cost\b", "finished price", t)
    t = re.sub(r"(?i)\bno additional cost\b", "no additional charge", t)
    t = re.sub(r"(?i)\badditional cost\b", "additional charge", t)
    t = re.sub(r"(?i)\bapprox(?:imate|imately)?\b\.?", "", t)
    t = re.sub(r"(?i)\bunfinished\b", "", t)
    t = re.sub(r"(?i)\bwholesale\b", "", t)
    t = re.sub(r"(?i)\bdealers?\b", "", t)
    t = re.sub(r"(?i)\bcall for exact pricing(?:\s*\([^)]*\))?", "", t)
    t = re.sub(r"(?i)\bcall for pricing(?:\s*,?\s*as it depends on design)?", "", t)
    t = re.sub(r"(?i)\bcall for\b.*$", "", t)
    t = re.sub(r"(?i)\bcontact us\b", "", t)
    t = re.sub(r"(?i)\bestimated finished prices are for standard colors only\.?", 
               "Finished prices are for standard colors.", t)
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
    if re.search(r"(?i)\b(?:enter|markup|below)\b", cleaned) and len(cleaned) < 24:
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
    if re.search(r"(?i)call for|contact|hardware cost", text):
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
    raw = _clean_text(text)
    fin = _FIN_COST_RE.search(raw)
    if fin:
        retail = format_retail(Decimal(fin.group(1).replace(",", "")), multiplier)
        raw = _FIN_COST_RE.sub("", raw)
        raw = re.sub(
            r"(?i)(?:add\s+)?\$\s*[\d,]+(?:\.\d+)?",
            f"add {retail}",
            raw,
            count=1,
        )
        if retail not in raw:
            raw = f"{raw} {retail}".strip()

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

    High outliers are more than 3x every adjacent neighbor. Low outliers are
    less than one third of every adjacent neighbor. Both are source typos
    until the vendor confirms the price.
    """
    numbers = [_as_decimal(v) for v in values]
    out = list(values)
    blanked: list[int] = []
    for i, number in enumerate(numbers):
        if number is None or number <= 0:
            continue
        neighbors: list[Decimal] = []
        if i > 0 and numbers[i - 1] is not None and numbers[i - 1] > 0:
            neighbors.append(numbers[i - 1])
        if i + 1 < len(numbers) and numbers[i + 1] is not None and numbers[i + 1] > 0:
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


# ---------------------------------------------------------------------------
# Townline Furniture
# ---------------------------------------------------------------------------

_TL_SKU_RE = re.compile(r"^TL-\d+", re.I)


def process_townline(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("townline")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grid = load_xlsx(path)["Finished"]
    _emit_note(
        out,
        "Finished prices are for standard colors. See the options list for additional finishing choices.",
    )
    _emit_note(out, "Top only is 55% of total price.")
    _emit_note(out, "Base only is 55% of total price.")
    _emit_note(out, "Flush doors are trimmed on back so light does not shine through.")
    _emit_note(out, 'Standard cabinet height is 80" high. Standard width is 20" wide.')
    _emit_note(
        out,
        "All hutches are available with leaded glass doors. Pricing varies by design.",
    )

    woods = list(_TOWNLINE_WOODS)
    price_cols = [3, 4, 5, 6, 7]  # D-H; hidden unlabeled column C is omitted
    table_rows: list[list[str]] = []
    option_rows: list[list[str]] = []
    section = ""
    pending: list[str] = []

    def flush_products() -> None:
        nonlocal table_rows
        if table_rows:
            if section:
                _emit_section(out, section)
            _emit_table(out, ["Item", "Description"] + woods, table_rows)
            table_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    def flush_options() -> None:
        nonlocal option_rows
        if option_rows:
            _emit_table(out, ["Standard Feature", "Option", "Price"], option_rows)
            option_rows = []

    r = 0
    while r < grid.nrows:
        item = grid.text(r, 0)
        desc = grid.text(r, 1)
        joined = " ".join(grid.text(r, c) for c in range(8) if grid.text(r, c))
        if not joined:
            r += 1
            continue
        if r < 47:
            r += 1
            continue
        if _norm(grid.text(r, 3)).startswith("oak br maple"):
            r += 1
            continue
        if _TL_SKU_RE.match(item):
            flush_options()
            raw_prices = [grid.raw(r, c) for c in price_cols]
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, price_cols[i]))
                for i, val in enumerate(scrubbed)
            ]
            table_rows.append([item, desc] + prices)
            if blanked:
                pending.extend(_pending_notes(item, woods, blanked))
            if not section:
                section = desc or item
            r += 1
            continue
        if item and not desc and not any(_is_number(grid.raw(r, c)) for c in price_cols):
            flush_products()
            flush_options()
            section = item
            r += 1
            continue
        if _norm(desc) == "standard features" or _norm(grid.text(r, 3)) == "options":
            flush_products()
            r += 1
            continue
        feature = desc.lstrip("* ").strip()
        option = grid.text(r, 3).lstrip("* ").strip()
        price_raw = grid.raw(r, 7)
        price_text = grid.text(r, 7)
        if feature or option or price_text:
            flush_products()
            if re.search(r"(?i)hardware cost", price_text) or re.search(
                r"(?i)custom hardware", option
            ):
                price = ""
                if re.search(r"(?i)hardware cost", price_text):
                    option = option or "Custom hardware"
            else:
                price = _price_cell(
                    price_raw, multiplier, number_format=grid.fmt(r, 7)
                )
            feature_c = _transform_embedded_prices(feature, multiplier)
            option_c = _transform_embedded_prices(option, multiplier)
            if feature_c or option_c or price:
                option_rows.append([feature_c, option_c, price])
            r += 1
            continue
        flush_products()
        flush_options()
        note = _transform_embedded_prices(joined, multiplier)
        if note:
            _emit_note(out, note)
        r += 1

    flush_products()
    flush_options()

    # Closing options block uses columns B/C and D/H.
    # Already consumed in the main loop when those rows appear.
    return out


# ---------------------------------------------------------------------------
# Hoosier Crafts
# ---------------------------------------------------------------------------

def process_hoosier_crafts(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("hoosier_crafts")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grid = load_xlsx(path)["2026 Wholesale"]
    woods = list(_HC_WOODS)
    price_cols = [17, 18, 19, 20, 21]
    table_rows: list[list[str]] = []
    section = ""
    pending: list[str] = []
    in_options = False
    option_rows: list[list[str]] = []

    def flush() -> None:
        nonlocal table_rows, option_rows
        if table_rows:
            if section:
                _emit_section(out, section)
            _emit_table(
                out,
                ["Item", "Depth", "Width", "Height"] + woods,
                table_rows,
            )
            table_rows = []
        if option_rows:
            _emit_table(out, ["Option"] + woods, option_rows)
            option_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    r = 0
    while r < grid.nrows:
        a = grid.text(r, 0)
        b = grid.text(r, 1)
        joined = " ".join(grid.text(r, c) for c in range(22) if grid.text(r, c))
        if not joined:
            r += 1
            continue
        if _norm(a) in {"description"} or _norm(b) == "item code":
            r += 1
            continue
        if "finished prices" in _norm(joined) or "unfinished prices" in _norm(joined):
            r += 1
            continue
        prices_here = any(_is_number(grid.raw(r, c)) for c in price_cols)
        if b and prices_here and not in_options:
            raw_prices = [grid.raw(r, c) for c in price_cols]
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, price_cols[i]))
                for i, val in enumerate(scrubbed)
            ]
            table_rows.append(
                [b, grid.text(r, 2), grid.text(r, 3), grid.text(r, 4)] + prices
            )
            if blanked:
                pending.extend(_pending_notes(b, woods, blanked))
            r += 1
            continue
        if a and not b and not prices_here:
            flush()
            title = _rewrite_note(a)
            if title and not _SKIP_NOTE_RE.search(a):
                if "option" in _norm(title):
                    in_options = True
                    section = title
                    _emit_section(out, title)
                elif (
                    len(title) < 80
                    and not title.endswith(".")
                    and "%" not in title
                ):
                    in_options = False
                    section = title
                else:
                    note = _transform_embedded_prices(a, multiplier)
                    if note and "50%" in note and "hutch" in note.casefold():
                        note = "Base of hutch is 50% of the hutch price."
                    if note:
                        _emit_note(out, note)
            r += 1
            continue
        if in_options or (grid.text(r, 2) and prices_here):
            label = grid.text(r, 2) or a or b
            raw_prices = [grid.raw(r, c) for c in price_cols]
            if any(_is_number(v) or _clean_text(v) for v in raw_prices):
                scrubbed, blanked = _blank_outlier_prices(raw_prices)
                prices = [
                    _price_cell(v, multiplier, number_format=grid.fmt(r, price_cols[i]))
                    if _is_number(v)
                    else (_transform_embedded_prices(str(v), multiplier) if v else "")
                    for i, v in enumerate(scrubbed)
                ]
                if any(prices):
                    option_rows.append([_clean_text(label)] + prices)
                    if blanked:
                        pending.extend(
                            _pending_notes(_clean_text(label), woods, blanked)
                        )
                    r += 1
                    continue
        flush()
        note = _transform_embedded_prices(joined, multiplier)
        if note and "50%" in note and "hutch" in note.casefold():
            note = "Base of hutch is 50% of the hutch price."
        if note:
            _emit_note(out, note)
        r += 1
    flush()
    return out


# ---------------------------------------------------------------------------
# Hoosier Home Furniture
# ---------------------------------------------------------------------------

def process_hoosier_home(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("hoosier_home")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grid = load_xlsx(path)["Wholesale"]
    table_rows: list[list[str]] = []
    header: list[str] = []
    section = ""
    pending: list[str] = []
    pie_mode = False

    def flush() -> None:
        nonlocal table_rows
        if table_rows and header:
            if section:
                _emit_section(out, section)
            _emit_table(out, header, table_rows)
            table_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    r = 0
    while r < grid.nrows:
        a = grid.text(r, 0)
        joined = " ".join(grid.text(r, c) for c in range(12) if grid.text(r, c))
        if not joined:
            r += 1
            continue
        woods_here = [
            _stacked_cell(grid.raw(r, c))
            for c in range(3, 11)
            if grid.text(r, c) and not _is_number(grid.raw(r, c))
        ]
        if a and woods_here and any(
            token in _norm(" ".join(woods_here))
            for token in ("oak", "cherry", "maple", "walnut")
        ):
            flush()
            section = a
            if "pie safe" in _norm(a):
                pie_mode = True
                header = ["Item", "Width", "Depth", "Height"] + list(_HHF_PIE_WOODS)
            else:
                pie_mode = False
                header = ["Description"] + list(_HHF_WOODS)
            r += 1
            continue
        if pie_mode and _norm(a) in {"id", "id#"}:
            r += 1
            continue
        if pie_mode and a and any(_is_number(grid.raw(r, c)) for c in range(4, 8)):
            raw_prices = [grid.raw(r, c) for c in range(4, 8)]
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, 4 + i))
                for i, val in enumerate(scrubbed)
            ]
            table_rows.append(
                [
                    a,
                    grid.text(r, 1),
                    grid.text(r, 2),
                    grid.text(r, 3),
                ]
                + prices
            )
            if blanked:
                pending.extend(
                    _pending_notes(
                        f"{section} {a}".strip(),
                        list(_HHF_PIE_WOODS),
                        blanked,
                    )
                )
            r += 1
            continue
        if (not pie_mode) and a and any(
            _is_number(grid.raw(r, c)) for c in range(3, 11)
        ):
            raw_prices = [grid.raw(r, c) for c in range(3, 11)]
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, 3 + i))
                for i, val in enumerate(scrubbed)
            ]
            table_rows.append([a] + prices)
            if blanked:
                pending.extend(
                    _pending_notes(
                        f"{section} {a}".strip(),
                        list(_HHF_WOODS),
                        blanked,
                    )
                )
            r += 1
            continue
        flush()
        if a and not any(_is_number(grid.raw(r, c)) for c in range(1, 12)):
            if _SKIP_NOTE_RE.search(a) or "password" in _norm(a) or "mast" in _norm(a):
                r += 1
                continue
            if _norm(a) in {
                "standard features on all furniture",
                "prices effective march 16 2026",
                "table",
            }:
                r += 1
                continue
            if _norm(a) == "leg":
                _emit_note(out, "Leg table")
                r += 1
                continue
            note = _transform_embedded_prices(a, multiplier)
            if note:
                _emit_note(out, note)
        r += 1
    flush()
    return out


# ---------------------------------------------------------------------------
# J&R Woodworking
# ---------------------------------------------------------------------------

def _jr_wood_label(text: str) -> str:
    stacked = _stacked_cell(text)
    stacked = re.sub(r"(?i)\bonly\b", "", stacked).strip(" ,")
    return stacked


def process_jr(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("jr")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grid = load_xlsx(path)["2025 Price List markup"]
    _emit_section(out, "Standard Features")
    for r in range(17, 22):
        note = _keep_note(grid.text(r, 0))
        if note:
            _emit_note(out, note)

    _emit_jr_option_notes(grid, out, multiplier)

    table_rows: list[list[str]] = []
    header: list[str] = []
    price_cols: list[int] = []
    section = ""
    pending: list[str] = []

    def flush() -> None:
        nonlocal table_rows
        if table_rows and header:
            if section:
                _emit_section(out, section)
            _emit_table(out, header, table_rows)
            table_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    r = 146
    while r < grid.nrows:
        a = grid.text(r, 0)
        if _norm(grid.text(r, 1)) == "hardware board":
            break
        if _jr_is_header_row(grid, r):
            flush()
            woods, price_cols = _jr_finished_columns(grid, r)
            if not price_cols:
                r += 1
                continue
            header = ["Item", "Description", "W", "D", "H"] + woods
            title = _jr_collection_title(grid, r)
            if title:
                section = title
            walnut = grid.text(r, 6) or grid.text(r - 1, 6)
            if walnut and "walnut" in _norm(walnut) and "%" in walnut:
                pending.append(_keep_note(walnut) or _rewrite_note(walnut))
            # If this header is the collection title, the ID row may hold the woods.
            if r + 1 < grid.nrows and _norm(grid.text(r + 1, 0)) in {"id no", "id"}:
                woods, price_cols = _jr_finished_columns(grid, r + 1)
                header = ["Item", "Description", "W", "D", "H"] + woods
                r += 2
                continue
            r += 1
            if r < grid.nrows and _norm(grid.text(r, 0)) in {"id no", "id"}:
                r += 1
            continue

        prices_here = bool(price_cols) and any(
            _is_number(grid.raw(r, c)) for c in price_cols
        )
        if a and prices_here and re.match(r"^JR", a, re.I):
            raw_prices = [grid.raw(r, c) for c in price_cols]
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, price_cols[i]))
                for i, val in enumerate(scrubbed)
            ]
            desc = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", grid.text(r, 1)).strip(" ,;-")
            table_rows.append(
                [a, desc, grid.text(r, 4), grid.text(r, 5), grid.text(r, 6)] + prices
            )
            if blanked:
                pending.extend(_pending_notes(a, woods, blanked))
            r += 1
            continue

        if table_rows and not prices_here:
            flush()
        note = _jr_row_note(grid, r, multiplier)
        if note:
            _emit_note(out, note)
        r += 1
    flush()

    hardware: list[list[str]] = []
    for rr in range(grid.nrows):
        if _norm(grid.text(rr, 1)) != "hardware board":
            continue
        for hr in range(rr + 1, grid.nrows):
            left = grid.text(hr, 1)
            left_price = grid.raw(hr, 3)
            right = grid.text(hr, 6)
            right_price = grid.raw(hr, 9)
            if left and _is_number(left_price):
                hardware.append(
                    [
                        left,
                        _price_cell(left_price, multiplier),
                        right,
                        _price_cell(right_price, multiplier) if right else "",
                    ]
                )
            elif right and _is_number(right_price):
                hardware.append(
                    ["", "", right, _price_cell(right_price, multiplier)]
                )
            note = grid.text(hr, 1)
            if note and not _is_number(left_price) and "hardware board" not in _norm(note):
                rewritten = _transform_embedded_prices(note, multiplier)
                if rewritten and not re.search(
                    r"(?i)gladly order|finish shop|password", rewritten
                ):
                    if hardware:
                        _emit_section(out, "Hardware")
                        _emit_table(
                            out,
                            ["Hardware", "Price", "Hardware", "Price"],
                            hardware,
                        )
                        hardware = []
                    _emit_note(out, rewritten)
        break
    if hardware:
        _emit_section(out, "Hardware")
        _emit_table(out, ["Hardware", "Price", "Hardware", "Price"], hardware)
    return out


_JR_SKIP_NOTE = re.compile(
    r"(?i)(?:"
    r"niwa|password|viztech|net\s*30|internet policy|terms:|"
    r"after 60 days|hidden compartment|hidden drawer|p\.o\.|"
    r"gladly order|finish shop|lead time|quick\s*ship|"
    r"store owner|promotion|how to quote|see information on pages|"
    r"unfinished|markup|enter|below|wholesale|dealer"
    r")"
)


def _jr_collection_title(grid: Grid, row: int) -> str:
    for rr in range(row, max(-1, row - 4), -1):
        title = grid.text(rr, 0)
        if not title or re.match(r"^JR", title, re.I):
            continue
        if _norm(title) in {"id no", "id", "standard features", "options"}:
            continue
        if "finished price" in _norm(title) or "unfinished price" in _norm(title):
            continue
        cleaned = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", title)
        cleaned = re.sub(r"(?i)continued on next page", "", cleaned)
        cleaned = re.sub(r"(?i)\(con'?t\)", "", cleaned)
        cleaned = cleaned.strip(" -")
        if cleaned and len(cleaned) < 48 and not cleaned.endswith("."):
            return cleaned
    return ""


def _jr_woodish(text: str) -> bool:
    normed = _norm(text)
    return any(
        token in normed
        for token in ("oak", "maple", "cherry", "walnut", "hickory", "elm")
    )


def _jr_is_header_row(grid: Grid, row: int) -> bool:
    title = grid.text(row, 0)
    joined = " ".join(grid.text(row, c) for c in range(7, 13))
    if _norm(title) in {"id no", "id"} and _jr_woodish(joined):
        return True
    if not title or re.match(r"^JR", title, re.I):
        return False
    if _jr_woodish(joined):
        return True
    # Empire, Finland, and Lexington put wood names on the ID row.
    if row + 1 < grid.nrows and _norm(grid.text(row + 1, 0)) in {"id no", "id"}:
        nxt = " ".join(grid.text(row + 1, c) for c in range(7, 13))
        return _jr_woodish(nxt)
    return False


def _jr_finished_columns(grid: Grid, row: int) -> tuple[list[str], list[int]]:
    # Finished prices live in columns 10-12. Labels may sit on this row or the next.
    label_rows = [row, row + 1, row - 1]
    price_row = None
    for rr in range(row, min(row + 4, grid.nrows)):
        if re.match(r"^JR", grid.text(rr, 0) or "", re.I):
            price_row = rr
            break
    cols: list[int] = []
    if price_row is not None:
        cols = [c for c in (10, 11, 12) if _is_number(grid.raw(price_row, c))]
    if not cols:
        cols = [
            c
            for c in (10, 11, 12)
            if any(
                grid.text(rr, c)
                and "price" not in _norm(grid.text(rr, c))
                and "markup" not in _norm(grid.text(rr, c))
                for rr in label_rows
                if 0 <= rr < grid.nrows
            )
        ]
    woods: list[str] = []
    for c in cols:
        label = ""
        search_cols = [c, c - 3, c - 1, c + 1]
        for rr in label_rows:
            if rr < 0 or rr >= grid.nrows:
                continue
            for cc in search_cols:
                if cc < 7 or cc > 12:
                    continue
                candidate = grid.text(rr, cc)
                if not candidate or not _jr_woodish(candidate):
                    continue
                if any(
                    token in _norm(candidate)
                    for token in ("finished", "unfinished", "markup", "price")
                ):
                    continue
                label = _jr_wood_label(grid.raw(rr, cc) or candidate)
                break
            if label:
                break
        woods.append(label or "Finished")
    return woods, cols


def _jr_row_note(grid: Grid, row: int, multiplier: Decimal) -> str:
    bits: list[str] = []
    for col in (0, 1, 4, 7, 8):
        raw = grid.raw(row, col)
        if _is_blank(raw) or _is_number(raw):
            continue
        text = str(raw).strip()
        if not text or _JR_SKIP_NOTE.search(text):
            continue
        if _norm(text) in {
            "standard features",
            "options",
            "nightstand options",
            "id no",
            "id",
            "description",
            "w",
            "d",
            "h",
        }:
            continue
        if _jr_woodish(text) and len(text) < 40:
            continue
        note = _transform_embedded_prices(text, multiplier)
        note = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", note).strip(" ,;-")
        if note and note not in bits:
            bits.append(note)
    return " ".join(bits)


def _emit_jr_option_notes(
    grid: Grid, out: list[ProcessedRow], multiplier: Decimal
) -> None:
    out.append(ProcessedRow(RowKind.SUBHEAD, ["Options"]))
    for r in range(52, 146):
        for col in (0, 1, 7, 8):
            raw = grid.raw(r, col)
            if _is_blank(raw) or _is_number(raw):
                continue
            text = str(raw).strip()
            if not text or _JR_SKIP_NOTE.search(text):
                continue
            if text.isupper() and len(text) < 48:
                out.append(ProcessedRow(RowKind.SUBHEAD, [text.title()]))
                continue
            note = _transform_embedded_prices(text, multiplier)
            if note:
                _emit_note(out, note)



# ---------------------------------------------------------------------------
# Kohler Woodcraft
# ---------------------------------------------------------------------------

def process_kohler(
    path: Path, *, multiplier: Decimal = MULTIPLIER
) -> list[ProcessedRow]:
    spec = builder_by_key("kohler")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book = load_xlsx(path, include_hidden=False)
    seen_sections: set[str] = set()

    for name, grid in book.items():
        if _norm(name) == "markup":
            continue
        # Detect left-panel columns from the Oak header.
        oak_col = None
        header_row = None
        for r in range(min(6, grid.nrows)):
            for c in range(min(8, grid.ncols)):
                if _norm(grid.text(r, c)) == "oak":
                    oak_col = c
                    header_row = r
                    break
            if oak_col is not None:
                break
        if oak_col is None or header_row is None:
            continue
        price_cols = [oak_col, oak_col + 1, oak_col + 2, oak_col + 3]
        tone_col = oak_col + 4
        item_col = 0 if grid.text(header_row + 2, 0) or grid.text(3, 0) else 1
        # Prefer the visible item column: first non-hidden text column.
        for c in range(0, oak_col):
            if c in grid.hidden_cols:
                continue
            item_col = c
            break
        desc_col = item_col + 1
        woods = list(_KOHLER_WOODS)
        table_rows: list[list[str]] = []
        section = ""
        pending: list[str] = []

        def flush() -> None:
            nonlocal table_rows
            if table_rows:
                if section:
                    _emit_section(out, section)
                    seen_sections.add(section)
                _emit_table(
                    out,
                    ["Item", "Description"] + woods + ["2-Tone Add"],
                    table_rows,
                )
                table_rows = []
            for note in pending:
                _emit_note(out, note)
            pending.clear()

        r = header_row + 1
        while r < grid.nrows:
            item = grid.text(r, item_col)
            desc = grid.text(r, desc_col)
            prices_here = any(_is_number(grid.raw(r, c)) for c in price_cols)
            if prices_here:
                raw_prices = [grid.raw(r, c) for c in price_cols]
                scrubbed, blanked = _blank_outlier_prices(raw_prices)
                prices = [
                    _price_cell(
                        val, multiplier, number_format=grid.fmt(r, price_cols[i])
                    )
                    for i, val in enumerate(scrubbed)
                ]
                tone = _price_cell(
                    grid.raw(r, tone_col),
                    multiplier,
                    number_format=grid.fmt(r, tone_col),
                )
                label_item = item
                label_desc = desc or item
                if label_item and label_desc and label_item == label_desc:
                    label_item = ""
                elif not desc and item and not re.match(r"^\d", item):
                    label_item = ""
                    label_desc = item
                table_rows.append([label_item, label_desc] + prices + [tone])
                if blanked:
                    pending.extend(_pending_notes(item or desc, woods, blanked))
                r += 1
                continue
            text = item or desc
            if text and _norm(text) not in {"item", "description", "item #"}:
                cleaned = _transform_embedded_prices(text, multiplier)
                cleaned = re.sub(r"(?i)^size:\s*", "Size: ", cleaned)
                size_like = bool(
                    re.search(r'(?i)\d|"|size|height|headboard|footboard', text)
                )
                if cleaned and size_like and table_rows:
                    prev = table_rows[-1]
                    if cleaned not in prev[1]:
                        prev[1] = f"{prev[1]} ({cleaned})" if prev[1] else cleaned
                    r += 1
                    continue
                flush()
                if cleaned:
                    if (
                        len(cleaned) < 60
                        and not cleaned.endswith(".")
                        and not size_like
                    ):
                        section = cleaned
                    else:
                        pending.append(cleaned)
            r += 1
        flush()
    return out


# ---------------------------------------------------------------------------
# L&N Woodworking
# ---------------------------------------------------------------------------

def _ln_upgrade_notes(grid: Grid, start: int, end: int, section: str) -> list[str]:
    notes: list[str] = []
    for r in range(start, min(end, grid.nrows)):
        label = grid.text(r, 16) or grid.text(r, 15)
        basis = grid.text(r, 18) or grid.text(r, 17)
        amount = grid.raw(r, 17)
        if _looks_percent(amount) or (
            isinstance(amount, float) and 0 < amount <= 1
        ):
            pct = _percent_text(_as_decimal(amount) or Decimal(0), stored_as_fraction=True)
            wood = label.rstrip(": ").strip()
            if wood and basis:
                piece = f"{wood}: {pct} over {basis}"
            else:
                piece = " ".join(p for p in (label, pct, basis) if p)
            piece = _rewrite_note(piece)
            if piece:
                notes.append(f"{section}: {piece}")
        elif label and _norm(label) not in {"unfinished", "finished", "based on"}:
            cleaned = _keep_note(label)
            if cleaned:
                notes.append(f"{section}: {cleaned}")
    # de-dupe while preserving order
    seen: set[str] = set()
    out: list[str] = []
    for note in notes:
        if note not in seen:
            seen.add(note)
            out.append(note)
    return out


def prices_here_safe(grid: Grid, r: int, price_cols: list[int]) -> bool:
    return any(
        _as_decimal(grid.raw(r, c)) is not None and _as_decimal(grid.raw(r, c)) >= 10
        for c in price_cols
    )


def _parse_ln_grid(
    grid: Grid,
    multiplier: Decimal,
    out: list[ProcessedRow],
    *,
    bookcase: bool,
) -> None:
    woods = list(_LN_WOODS)
    price_cols = [8, 9, 10, 11, 12]
    table_rows: list[list[str]] = []
    section = ""
    collection = "Bookcases" if bookcase else "Furniture"
    pending: list[str] = []
    header = (
        ["Item", "Description", "Adj. Shelves"] + woods
        if bookcase
        else ["Item", "Description", "Size"] + woods
    )

    def flush() -> None:
        nonlocal table_rows
        if table_rows:
            if section:
                _emit_section(out, section)
            _emit_table(out, header, table_rows)
            table_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    r = 0
    emitted_upgrades = False
    while r < grid.nrows:
        a = grid.text(r, 0)
        b = grid.text(r, 1)
        joined = " ".join(grid.text(r, c) for c in range(14) if grid.text(r, c))
        if not joined:
            r += 1
            continue
        upsize_col = next(
            (
                c
                for c in range(12)
                if _norm(grid.text(r, c)) == "upsize"
            ),
            None,
        )
        if upsize_col is not None:
            flush()
            chart: list[list[str]] = []
            rr = r + 1
            while rr < grid.nrows:
                label = grid.text(rr, upsize_col)
                if not label or _norm(label).startswith("minimum"):
                    break
                vals = []
                for c in range(upsize_col + 1, grid.ncols):
                    number = _as_decimal(grid.raw(rr, c))
                    if number is None or number <= 0 or number > 1:
                        continue
                    vals.append(_percent_text(number, stored_as_fraction=True))
                    if len(vals) == 3:
                        break
                if len(vals) == 3:
                    chart.append([label] + vals)
                rr += 1
            if chart:
                _emit_section(out, f"{collection} size changes")
                _emit_table(out, ["Change", "Width", "Depth", "Height"], chart)
                _emit_note(
                    out,
                    "Use the same percentages to downsize as the upcharge.",
                )
            # Skip the wholesale worked example that sits beside the chart.
            while r < grid.nrows and r <= rr + 6:
                row_text = " ".join(
                    grid.text(r, c) for c in range(12) if grid.text(r, c)
                )
                if re.search(r"(?i)\bcost\b|example|total price", row_text):
                    r += 1
                    continue
                if r < rr:
                    r += 1
                    continue
                if re.search(r"(?i)wider|depth \+|total\b|minimum upcharge", row_text):
                    r += 1
                    continue
                break
            continue
        if any(_norm(grid.text(r, c)) == "cost" for c in range(8)):
            r += 1
            continue
        if re.search(r"(?i)\bexample\b", joined) and not prices_here_safe(grid, r, price_cols):
            r += 1
            continue
        if _norm(grid.text(r, 1)) in {"item", "item #"} and _norm(grid.text(r, 4)) == "price":
            flush()
            option_rows: list[list[str]] = []
            rr = r + 1
            while rr < grid.nrows:
                code = grid.text(rr, 1)
                desc = grid.text(rr, 2)
                if not code and not desc:
                    break
                price_raw = grid.raw(rr, 4)
                if _is_number(price_raw):
                    price = _price_cell(
                        price_raw, multiplier, number_format=grid.fmt(rr, 4)
                    )
                else:
                    price = _rewrite_note(grid.text(rr, 4))
                option_rows.append([code, desc, price])
                rr += 1
            if option_rows:
                _emit_section(out, "Power supply options")
                _emit_table(out, ["Item", "Description", "Price"], option_rows)
            r = rr
            continue
        if _norm(a) in {"item", "item #"} or _norm(grid.text(r, 8)) == "oak":
            if not emitted_upgrades and collection:
                for note in _ln_upgrade_notes(grid, r, r + 12, collection):
                    _emit_note(out, note)
                emitted_upgrades = True
            r += 1
            continue
        raw_prices = [grid.raw(r, c) for c in price_cols]
        money_prices = [
            v
            for v in raw_prices
            if _as_decimal(v) is not None and _as_decimal(v) >= 10
        ]
        prices_here = bool(money_prices)
        if prices_here and (a or b) and _norm(b) not in {"price", "cost"}:
            scrubbed, blanked = _blank_outlier_prices(raw_prices)
            prices = [
                _price_cell(val, multiplier, number_format=grid.fmt(r, price_cols[i]))
                for i, val in enumerate(scrubbed)
            ]
            third = grid.text(r, 2)
            table_rows.append([a, b, third] + prices)
            if blanked:
                pending.extend(_pending_notes(a or b, woods, blanked))
            r += 1
            continue
        flush()
        emitted_upgrades = False
        if a and not prices_here:
            if _SKIP_NOTE_RE.search(a) or re.search(
                r"(?i)dealer|password|http|ibyfax|shipshewana|lambright|fax|phone",
                a,
            ):
                r += 1
                continue
            title = _rewrite_note(a)
            if title and not _SKIP_NOTE_RE.search(a):
                if len(title) < 80 and not any(ch.isdigit() and "$" in title for ch in title):
                    if title.endswith(".") or len(title) > 55:
                        note = _transform_embedded_prices(a, multiplier)
                        if note:
                            _emit_note(out, note)
                    else:
                        section = title
                        if not re.search(
                            r"(?i)top size|^\d|prices effective|customi[sz]|example|size changes",
                            title,
                        ):
                            collection = title
                else:
                    note = _transform_embedded_prices(a, multiplier)
                    if note:
                        _emit_note(out, note)
        elif b:
            note = _transform_embedded_prices(joined, multiplier)
            if note:
                _emit_note(out, note)
        r += 1
    flush()


def process_ln(
    furniture: Path,
    bookcase: Path,
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("ln")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    book_grid = load_xlsx(bookcase)["Wholesale"]
    furn_grid = load_xlsx(furniture)["Wholesale"]
    _emit_section(out, "Bookcases")
    _parse_ln_grid(book_grid, multiplier, out, bookcase=True)
    _emit_section(out, "Office and Occasional Furniture")
    _parse_ln_grid(furn_grid, multiplier, out, bookcase=False)
    return out


PROCESSORS = {
    "townline": lambda sources, multiplier: process_townline(
        sources["book"], multiplier=multiplier
    ),
    "hoosier_crafts": lambda sources, multiplier: process_hoosier_crafts(
        sources["book"], multiplier=multiplier
    ),
    "hoosier_home": lambda sources, multiplier: process_hoosier_home(
        sources["book"], multiplier=multiplier
    ),
    "jr": lambda sources, multiplier: process_jr(
        sources["book"], multiplier=multiplier
    ),
    "kohler": lambda sources, multiplier: process_kohler(
        sources["book"], multiplier=multiplier
    ),
    "ln": lambda sources, multiplier: process_ln(
        sources["furniture"], sources["bookcase"], multiplier=multiplier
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
        # The pinned layout treats a 3-cell row with no dollar price as a new
        # header. N/C is a real option price, so those rows must stay data.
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
    parser = argparse.ArgumentParser(description="Build Savannah Batch B retail PDFs")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    parser.add_argument("--only", nargs="*", choices=[b["key"] for b in BUILDERS])
    args = parser.parse_args(argv)
    build_all(updated=args.updated, multiplier=args.multiplier, keys=args.only)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
