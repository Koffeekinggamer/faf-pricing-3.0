"""Savannah Batch D retail books.

Rebuilds five finished-price PDFs from staged sources:
Country View Oak, Dover Road Wood, Farmside Woodworking,
Meadow Wood, and Nisley Cabinet LLC.

Country View Oak, Dover Road Wood, Meadow Wood, and Nisley
Cabinet LLC retail is ceil(wholesale x 2.7) once, in whole
dollars. Farmside item tables are already retail and pass
through unchanged. Farmside dollar options and adders follow
the existing retail convention of ceil(x 2.7). Percent adders
stay percentages. Sources stay outside git.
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
import pdfplumber
import xlrd

from scripts.builders_data import load_builders, save_builders
from scripts.dealer_book import ProcessedRow, RowKind

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-20"
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/savannah-batch-d")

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
_NA_RE = re.compile(r"^(?:#?n/?a|#n/a|n/?c|nc|none)$", re.I)
_HASH_RE = re.compile(r"^#+$")
_MONEY_TEXT_RE = re.compile(r"\$\s*([\d,]+(?:\.\d+)?)")
_PERCENT_TEXT_RE = re.compile(r"(-?\d+(?:\.\d+)?)\s*%")
_NUMERIC_TEXT_RE = re.compile(r"^-?\$?[\d,]+(?:\.\d+)?$")
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|ftp access|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"owen mast|state route|fredericksburg|"
    r"harrison road|apple creek|millersburg|twp rd|"
    r"nisleycabinet|farmsidewood|"
    r"portal|register\.|my account|"
    r"purchase order|payment terms|finance charg|net\s*\d+|"
    r"enter markup|markup percentage|add markup|"
    r"unfinished deduct|all unfinished|unfinished product|"
    r"10%\s*less for unfinished|less for unfinished|"
    r"call for|contact us|please contact|please call|"
    r"quick\s*ship|quickship|"
    r"credit application|tax exemption|"
    r"formula line|additional cost|"
    r"client portal|excel pricelist"
    r")",
    re.I,
)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "cvo",
        "name": "Country View Oak",
        "pdf": "sheets/Country_View_Oak.pdf",
        "title": "Country View Oak Retail Price List",
        "subtitle": "Effective April 15, 2025",
        "price_list_date": "2025-04-15",
    },
    {
        "key": "dover",
        "name": "Dover Road Wood",
        "pdf": "sheets/Dover_Road_Wood.pdf",
        "title": "Dover Road Wood Retail Price List",
        "subtitle": "Effective October 1, 2026",
        "price_list_date": "2026-10-01",
    },
    {
        "key": "farmside",
        "name": "Farmside Woodworking",
        "pdf": "sheets/Farmside_Woodworking.pdf",
        "title": "Farmside Woodworking Retail Price List",
        "subtitle": "Effective April 7, 2026",
        "price_list_date": "2026-04-07",
    },
    {
        "key": "meadow",
        "name": "Meadow Wood",
        "pdf": "sheets/Meadow_Wood.pdf",
        "title": "Meadow Wood Retail Price List",
        "subtitle": "Effective July 1, 2026",
        "price_list_date": "2026-07-01",
    },
    {
        "key": "nisley",
        "name": "Nisley Cabinet LLC",
        "pdf": "sheets/Nisley_Cabinet_LLC.pdf",
        "title": "Nisley Cabinet LLC Retail Price List",
        "subtitle": "Effective April 2026",
        "price_list_date": "2026-04-01",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}

# Source PDF prints these finished cells as ##### because the columns overflow.
# Recovered from the prior retail book, which was built from the full workbook.
_FARMSIDE_HASH_FINISHED: dict[str, tuple[str, ...]] = {
    "#800SET": ("$12,231", "$13,841", "$11,138", "$12,839"),
    "#801": ("$1,409", "$1,610", "$1,232", "$1,409"),
    "#802": ("$1,666", "$1,899", "$1,472", "$1,693"),
    "#804": ("$1,512", "$1,728", "$1,321", "$1,523"),
    "#805": ("$2,924", "$3,327", "$2,733", "$3,124"),
    "#808": ("$3,958", "$4,501", "$3,778", "$4,309"),
    "#809": ("$3,402", "$3,859", "$3,216", "$3,664"),
    "#811": ("$3,664", "$4,175", "$3,483", "$3,977"),
    "#812": ("$3,202", "$3,645", "$3,008", "$3,440"),
    "#813A": ("$977", "$1,107", "$778", "$896"),
    "#813B": ("$977", "$1,107", "$778", "$896"),
    "#818": ("$2,252", "$2,574", "$2,066", "$2,376"),
    "#821": ("$3,956", "$4,520", "$3,775", "$4,315"),
    "#822": ("$1,177", "$1,340", "$994", "$1,139"),
    "#400SET": ("$11,313", "$12,326", "$10,946", "$11,918"),
}

_CVO_WHOLESALE_COLS = (3, 5, 7, 9, 11)  # 0-based D, F, H, J, L
_MEADOW_SKIP = {
    "instructions",
    "toc wksht",
    "master",
    "end",
    "living collection",
    "vlookup increase log",
}
_NISLEY_SKIP = {
    "read first!",
    "front cover",
    "bedroom index",
    "island & top pricelist",
    "vanities index",
    "so-old",
}
_DOVER_SKIP = {
    "markup",
    "master",
    "master2",
    "master3",
    "mfarm",
    "mluray",
    "murban",
    "occ tables",
    "sheet1",
}
_WOOD_HINT_RE = re.compile(
    r"\b(?:oak|cherry|maple|hickory|walnut|elm|qswo|qwo|paint|wormy|"
    r"brown maple|sap cherry|rustic)\b",
    re.I,
)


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


def format_passthrough(amount: Decimal | int | float | str) -> str:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    whole = int(abs(value).to_integral_value(rounding=ROUND_CEILING))
    if value < 0:
        return f"-${whole:,}"
    return f"${whole:,}"


def builder_by_key(key: str) -> dict[str, str]:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown Savannah Batch D builder {key!r} ({known})") from exc


def default_sources() -> dict[str, dict[str, Path]]:
    return {
        "cvo": {
            "book": SOURCE_ROOT / "country-view-oak" / "Country_View_Oak_April2025.xlsx",
        },
        "dover": {
            "bath": SOURCE_ROOT
            / "dover-road-wood"
            / "DRW_2026_Bath_Cabinets_Pricelist_1026.xlsx",
            "bedroom": SOURCE_ROOT
            / "dover-road-wood"
            / "DRW_2026_Bedroom_Tables_Barstools_Pricelist_1026.xlsx",
            "work": SOURCE_ROOT
            / "dover-road-wood"
            / "DRW_2026_Work_Stations_Pricelist_0226.xlsx",
        },
        "farmside": {
            "book": SOURCE_ROOT
            / "farmside-woodworking"
            / "Farmside_Wood_2026_Retail_Pricelist.pdf",
        },
        "meadow": {
            "book": SOURCE_ROOT / "meadow-wood" / "Meadow_Wood.xlsx",
        },
        "nisley": {
            "book": SOURCE_ROOT / "nisley-cabinet-llc" / "NC_2026-Pricelist_031626.xlsx",
            "tables": SOURCE_ROOT
            / "nisley-cabinet-llc"
            / "NC_2026_Round_Table_Pricelist_1026.xls",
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
    text = text.replace("''", '"')
    text = re.sub(r"M-BM-\d+", "", text, flags=re.I)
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
    text = re.sub(r"(?i)\s*(finished|unfinished)\s*$", "", text).strip()
    if not text or not _NUMERIC_TEXT_RE.match(text.replace(" ", "")):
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
    t = re.sub(r"(?i)\bno additional costs?\b", "no charge", t)
    t = re.sub(r"(?i)\badditional costs?\b", "additional price", t)
    t = re.sub(r"(?i)\bcosts?\b", "price", t)
    t = re.sub(r"(?i)\bapprox(?:imate|imately)?\b\.?", "", t)
    t = re.sub(r"(?i)\bunfinished\b", "", t)
    t = re.sub(r"(?i)\bwholesale\b", "", t)
    t = re.sub(r"(?i)\bdealers?\b", "", t)
    t = re.sub(r"(?i)\bcall for\b.*$", "", t)
    t = re.sub(r"(?i)\bcontact us\b.*$", "", t)
    t = re.sub(r"(?i)\bplease call\b.*$", "", t)
    t = re.sub(r"(?i)\bpricelist\b", "price list", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;:-")
    t = re.sub(r"\(\s*\)", "", t).strip(" ,;:-")
    return t


def _keep_note(text: str) -> str:
    cleaned = _rewrite_note(text)
    if not cleaned:
        return ""
    if _FORBIDDEN_RE.search(cleaned):
        return ""
    if re.search(r"(?i)\bunfinished\b|deduct\s*10\s*%", text):
        return ""
    if _SKIP_NOTE_RE.search(text) and not re.search(r"\$|\d+\s*%", cleaned):
        return ""
    if re.search(r"(?i)\b(?:phone|fax|password|passcode|pricelist|master|customer)\b", cleaned):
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
    passthrough: bool = False,
) -> str:
    if _is_blank(value):
        return ""
    text = _clean_text(value)
    if _PLACEHOLDER_RE.match(text) or set(text) <= {"-"}:
        return ""
    if _HASH_RE.match(text.replace(" ", "")):
        return ""
    if _NA_RE.match(text) or text.upper() == "#N/A":
        if "c" in text.casefold() and "a" not in text.casefold():
            return "N/C"
        return ""
    if re.search(r"(?i)call for|contact", text):
        return ""
    if percent is True or (percent is None and _looks_percent(value, number_format)):
        number = _as_decimal(value)
        if number is None:
            match = _PERCENT_TEXT_RE.search(text)
            return f"{match.group(1).lstrip('-')}%" if match else ""
        return _percent_text(number, stored_as_fraction="%" in (number_format or "") or abs(number) <= 1)
    number = _as_decimal(value)
    if number is not None:
        if number == 0:
            return ""
        if passthrough:
            return format_passthrough(number)
        return format_retail(number, multiplier)
    money = _MONEY_TEXT_RE.search(text)
    if money:
        amount = Decimal(money.group(1).replace(",", ""))
        priced = format_passthrough(amount) if passthrough else format_retail(amount, multiplier)
        rewritten = _MONEY_TEXT_RE.sub(priced, text, count=1)
        return _keep_note(rewritten) or _rewrite_note(rewritten)
    return _keep_note(text)


def _transform_embedded_prices(
    text: str,
    multiplier: Decimal,
    *,
    passthrough: bool = False,
) -> str:
    raw = _clean_text(text)

    def _money(match: re.Match[str]) -> str:
        amount = Decimal(match.group(1).replace(",", ""))
        if passthrough:
            return format_passthrough(amount)
        return format_retail(amount, multiplier)

    out = _MONEY_TEXT_RE.sub(_money, raw)

    def _bare(match: re.Match[str]) -> str:
        amount = Decimal(match.group(2))
        if amount >= 1:
            priced = format_passthrough(amount) if passthrough else format_retail(amount, multiplier)
            return f"{match.group(1)}{priced}"
        return match.group(0)

    out = re.sub(
        r"(?i)((?:add|deduct)\s+)(\d+(?:\.\d+)?)\b(?!\s*%)(?!\s*[\"”″])",
        _bare,
        out,
    )
    return _keep_note(out) or _rewrite_note(out)


def _blank_outlier_prices(values: list[Any]) -> tuple[list[Any], list[int]]:
    """Blank a source price that is more than 3x off its row neighbors."""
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


def load_xlsx(path: Path, *, max_col: int = 40) -> dict[str, Grid]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        grids: dict[str, Grid] = {}
        for name in wb.sheetnames:
            ws = wb[name]
            rows: list[list[Cell]] = []
            for raw in ws.iter_rows(max_col=max_col, values_only=False):
                line = [
                    Cell(cell.value, getattr(cell, "number_format", "") or "")
                    for cell in raw
                ]
                rows.append(line)
            grids[name] = Grid(rows, name=name)
        return grids
    finally:
        wb.close()


def load_xls(path: Path) -> dict[str, Grid]:
    book = xlrd.open_workbook(path)
    grids: dict[str, Grid] = {}
    for name in book.sheet_names():
        sheet = book.sheet_by_name(name)
        rows: list[list[Cell]] = []
        for r in range(sheet.nrows):
            line = [Cell(sheet.cell_value(r, c)) for c in range(sheet.ncols)]
            rows.append(line)
        grids[name] = Grid(rows, name=name)
    return grids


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
            if re.search(r"(?i)#n/a|formula line|additional cost|m-bm-", text):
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


def _row_join(grid: Grid, row: int) -> str:
    parts = [grid.text(row, c) for c in range(grid.ncols) if grid.text(row, c)]
    return " ".join(parts)


def _first_text(grid: Grid, row: int) -> str:
    for c in range(min(grid.ncols, 6)):
        text = grid.text(row, c)
        if text:
            return text
    return ""


# ---------------------------------------------------------------------------
# Country View Oak
# ---------------------------------------------------------------------------

def _cvo_wood_headers(grid: Grid, row: int) -> list[tuple[int, str]]:
    woods: list[tuple[int, str]] = []
    for col in _CVO_WHOLESALE_COLS:
        label = _stacked_cell(grid.raw(row, col)) or _stacked_cell(grid.raw(row, col + 1))
        if label and not _is_number(label):
            woods.append((col, _wood_label(label)))
    return woods


def _cvo_option_wholesale(grid: Grid, row: int) -> tuple[Any, str] | None:
    """Return the wholesale option amount and its number format.

    The RETAIL sheet stores builder retail (wholesale x 2.82) beside
    wholesale. Use the wholesale side of that pair. When only the builder
    retail figure is present, divide it back to wholesale once.
    """
    numbers: list[tuple[int, Decimal]] = []
    for col in range(grid.ncols):
        number = _as_decimal(grid.raw(row, col))
        if number is not None and number > 0:
            numbers.append((col, number))
    for col, number in numbers:
        if _looks_percent(grid.raw(row, col), grid.fmt(row, col)):
            return grid.raw(row, col), grid.fmt(row, col)
    for i, (col, number) in enumerate(numbers):
        for other_col, other in numbers[i + 1 :]:
            small, large = (number, other) if number < other else (other, number)
            small_col = col if number < other else other_col
            if abs(large - (small * Decimal("2.82"))) <= Decimal("1"):
                return grid.raw(row, small_col), grid.fmt(row, small_col)
    if len(numbers) == 1:
        col, number = numbers[0]
        wholesale = (number / Decimal("2.82")).quantize(Decimal("0.01"))
        if wholesale >= 1:
            return wholesale, ""
    return None


def process_cvo(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    grids = load_xlsx(path, max_col=16)
    grid = grids["RETAIL"]
    spec = builder_by_key("cvo")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)

    woods: list[tuple[int, str]] = []
    table_rows: list[list[str]] = []
    header: list[str] = []
    only_wood = ""
    option_rows: list[list[str]] = []

    def flush_table() -> None:
        nonlocal table_rows, header
        if table_rows and header:
            _emit_table(out, header, table_rows)
        table_rows = []

    def flush_options() -> None:
        nonlocal option_rows
        if option_rows:
            _emit_table(out, ["Option", "Price"], option_rows)
        option_rows = []

    for r in range(grid.nrows):
        joined = _row_join(grid, r)
        if not joined:
            continue
        first = grid.text(r, 0)
        folded = _norm(first)

        if folded in {"finished price list", "april 15 2025"}:
            continue
        if "unfinished" in joined.casefold():
            continue
        if re.search(r"(?i)owen mast|state route|fredericksburg", joined):
            continue

        if folded == "item" or first.casefold() == "item" or (
            folded.startswith("item ") and _WOOD_HINT_RE.search(joined)
        ):
            flush_table()
            flush_options()
            woods = _cvo_wood_headers(grid, r)
            if only_wood and len(woods) == 1:
                woods = [(woods[0][0], only_wood)]
            labels = ["Item"]
            if grid.text(r, 1):
                labels.append(_wood_label(grid.text(r, 1)) or "Leaves")
            if grid.text(r, 2):
                labels.append(_wood_label(grid.text(r, 2)) or "Legs")
            labels.extend(label for _, label in woods)
            header = labels
            continue

        price_vals = [grid.raw(r, col) for col, _ in woods] if woods else []
        if woods and not first and grid.text(r, 1) and not _is_number(grid.text(r, 1)):
            flush_table()
            option = _cvo_option_wholesale(grid, r)
            label = grid.text(r, 1)
            if option and label:
                amount, fmt = option
                priced = _price_cell(amount, multiplier, number_format=fmt)
                if priced:
                    option_rows.append([_keep_note(label) or label, priced])
                    continue

        if woods and any(_is_number(v) for v in price_vals):
            flush_options()
            cleaned, blanked = _blank_outlier_prices(price_vals)
            label_parts = [grid.text(r, 0)]
            if len(header) > 1 and header[1] != woods[0][1]:
                if grid.text(r, 1):
                    label_parts.append(grid.text(r, 1))
            # identity columns follow header width before woods
            identity_count = len(header) - len(woods)
            cells = []
            for c in range(identity_count):
                cells.append(grid.text(r, c))
            if not any(cells):
                cells[0] = joined
            for value in cleaned:
                cells.append(_price_cell(value, multiplier) if value is not None else "")
            table_rows.append(cells)
            item_label = " ".join(p for p in cells[:identity_count] if p)
            for note in _pending_notes(item_label, [w for _, w in woods], blanked):
                flush_table()
                _emit_note(out, note)
            continue

        # priced option lines inside a table, such as extra leaves
        if woods and any(_is_number(grid.raw(r, col)) for col, _ in woods):
            continue

        flush_table()
        note_match = re.search(r"(?i)only available in\s+(.+)$", joined)
        if note_match:
            only_wood = _clean_text(note_match.group(1))
            _emit_note(out, joined)
            continue

        option = _cvo_option_wholesale(grid, r)
        label = first or grid.text(r, 1)
        if option and label and not _is_number(label):
            amount, fmt = option
            priced = _price_cell(amount, multiplier, number_format=fmt)
            if priced:
                option_rows.append([_keep_note(label) or label, priced])
                continue

        if first and not any(_is_number(grid.raw(r, c)) for c in range(grid.ncols)):
            flush_options()
            if re.search(
                r"(?i)(tables|beds|chairs|stools|benches|desks|options|standard features)",
                first,
            ) and len(first) < 80:
                _emit_section(out, first)
            else:
                transformed = _transform_embedded_prices(joined, multiplier)
                if transformed:
                    _emit_note(out, transformed)
            continue

        flush_options()
        transformed = _transform_embedded_prices(joined, multiplier)
        if transformed:
            _emit_note(out, transformed)

    flush_table()
    flush_options()
    return out


# ---------------------------------------------------------------------------
# Dover Road Wood
# ---------------------------------------------------------------------------

_PRICE_LINE_RE = re.compile(r"(?i)^price\s*([a-f])\s*:\s*(.+)$")


def _dover_price_map(grid: Grid) -> dict[str, str]:
    found: dict[str, str] = {}
    extras: list[str] = []
    for r in range(min(grid.nrows, 12)):
        text = grid.text(r, 0)
        match = _PRICE_LINE_RE.match(text)
        if not match:
            continue
        letter = match.group(1).upper()
        woods = _clean_text(match.group(2))
        if letter in found and letter == "B":
            extras.append(woods)
        else:
            found[letter] = woods
    if extras and "C" not in found:
        found["C"] = extras[0]
    return found


def _dover_header_row(grid: Grid) -> int | None:
    for r in range(min(grid.nrows, 20)):
        joined = _norm(_row_join(grid, r))
        if "product number" in joined or "producy number" in joined or joined.startswith("product"):
            return r
    return None


def _dover_finished_cols(grid: Grid, header_row: int) -> list[int]:
    cols: list[int] = []
    for c in range(grid.ncols):
        label = _norm(grid.text(header_row, c))
        if "unfinished" in label:
            continue
        if label.startswith("finished") or label == "finished":
            prev = _norm(grid.text(header_row, c - 1)) if c else ""
            if cols and "unfinished" not in prev and prev.startswith("finished"):
                continue
            cols.append(c)
    if cols:
        return cols
    # labeled price columns after dimensions, such as marble and ironstone
    for c in range(3, min(grid.ncols, 8)):
        label = grid.text(header_row, c)
        if not label or _is_number(label):
            continue
        if any(
            _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 1
            for r in range(header_row + 1, min(grid.nrows, header_row + 8))
        ):
            cols.append(c)
    if cols:
        return cols
    for c in range(3, min(grid.ncols, 8)):
        if any(_is_number(grid.raw(r, c)) for r in range(header_row + 1, min(grid.nrows, header_row + 8))):
            cols.append(c)
            break
    return cols


def _process_dover_sheet(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
) -> None:
    title = ""
    for r in range(min(3, grid.nrows)):
        for c in range(grid.ncols):
            text = grid.text(r, c)
            if text and text.casefold() not in {"drw", "bath cabinets"} and len(text) > 2:
                if not text.upper().startswith("PRICE"):
                    title = text
    section = _clean_text(grid.name)
    if title and _norm(title) not in _norm(section):
        section = f"{section}: {title}" if section else title
    _emit_section(out, section.replace("ETC.", "").strip(" :"))

    prices = _dover_price_map(grid)
    header_row = _dover_header_row(grid)
    if header_row is None:
        # options-style sheet
        rows: list[list[str]] = []
        for r in range(grid.nrows):
            left = grid.text(r, 0)
            right_label = grid.text(r, 5)
            for label, col in ((left, 1), (right_label, 6)):
                if not label or _norm(label) in {"options"}:
                    continue
                value = grid.raw(r, col)
                unit = grid.text(r, col + 1)
                priced = _price_cell(value, multiplier, number_format=grid.fmt(r, col))
                if not priced and _is_number(value):
                    priced = _price_cell(value, multiplier, number_format=grid.fmt(r, col), percent=False)
                if priced:
                    if unit and not _is_number(unit):
                        priced = f"{priced}, {_clean_text(unit)}"
                    rows.append([_keep_note(label) or label, priced])
                elif label and not _is_number(grid.raw(r, 1)):
                    note = _transform_embedded_prices(_row_join(grid, r), multiplier)
                    if note:
                        _emit_note(out, note)
        _emit_table(out, ["Option", "Price"], rows)
        return

    finished_cols = _dover_finished_cols(grid, header_row)
    letters = ["A", "B", "C", "D", "E", "F"]
    wood_headers: list[str] = []
    for i, _col in enumerate(finished_cols):
        letter = letters[i] if i < len(letters) else str(i + 1)
        woods = prices.get(letter, "")
        if woods:
            wood_headers.append(f"PRICE {letter}\n{woods}")
        elif len(finished_cols) == 1:
            wood_headers.append(grid.text(header_row, finished_cols[0]) or "Price")
        else:
            wood_headers.append(_wood_label(grid.text(header_row, finished_cols[i])) or f"PRICE {letter}")

    desc_header = grid.text(header_row, 1) or "Description"
    dim_header = grid.text(header_row, 2) or "Size"
    if _norm(dim_header) in {"dimensions", "dimension"}:
        dim_header = "Size"
    header = ["Item", desc_header, dim_header, *wood_headers]

    table_rows: list[list[str]] = []
    notes: list[str] = []
    r = header_row + 1
    while r < grid.nrows:
        joined = _row_join(grid, r)
        if not joined:
            r += 1
            continue
        if _dover_header_row_at(grid, r):
            if table_rows:
                _emit_table(out, header, table_rows)
                table_rows = []
            refreshed = _dover_price_map_from(grid, r)
            if refreshed:
                prices = {**prices, **refreshed}
            finished_cols = _dover_finished_cols(grid, r) or finished_cols
            wood_headers = []
            for i, _col in enumerate(finished_cols):
                letter = letters[i] if i < len(letters) else str(i + 1)
                woods = prices.get(letter, "")
                wood_headers.append(f"PRICE {letter}\n{woods}" if woods else f"PRICE {letter}")
            header = ["Item", "Description", "Size", *wood_headers]
            r += 1
            continue
        if _PRICE_LINE_RE.match(grid.text(r, 0)):
            r += 1
            continue
        if re.fullmatch(r"(?i)(?:[a-f]\s*){2,}", joined.strip()):
            r += 1
            continue

        values = [grid.raw(r, c) for c in finished_cols]
        if not any(_is_number(v) for v in values):
            bare = None
            bare_col = None
            for c in range(2, min(grid.ncols, 6)):
                if _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 1:
                    bare = grid.raw(r, c)
                    bare_col = c
                    break
            if bare is not None and (grid.text(r, 0) or grid.text(r, 1)):
                if table_rows:
                    _emit_table(out, header, table_rows)
                    table_rows = []
                label = grid.text(r, 0) or grid.text(r, 1)
                detail = grid.text(r, 1) if grid.text(r, 0) else grid.text(r, 2)
                priced = _price_cell(bare, multiplier, number_format=grid.fmt(r, bare_col or 0))
                woods = prices.get("A") or "Price"
                _emit_table(
                    out,
                    ["Item", "Description", woods],
                    [[label, detail, priced]],
                )
                r += 1
                continue
        if any(_is_number(v) for v in values):
            cleaned, blanked = _blank_outlier_prices(values)
            item = grid.text(r, 0)
            desc = grid.text(r, 1)
            dims = grid.text(r, 2)
            cells = [item, desc, dims]
            for value in cleaned:
                cells.append(_price_cell(value, multiplier) if value is not None else "")
            table_rows.append(cells)
            label = item or desc
            woods = [
                prices.get(letters[i], "") if i < len(letters) else ""
                for i in range(len(finished_cols))
            ]
            notes.extend(_pending_notes(label, woods, blanked))
        else:
            if table_rows:
                _emit_table(out, header, table_rows)
                table_rows = []
            note = _transform_embedded_prices(joined, multiplier)
            if note and not note.upper().startswith("PRICE "):
                _emit_note(out, note)
        r += 1
    if table_rows:
        _emit_table(out, header, table_rows)
    for note in notes:
        _emit_note(out, note)


def _dover_header_row_at(grid: Grid, row: int) -> bool:
    joined = _norm(_row_join(grid, row))
    return "product number" in joined or "producy number" in joined


def _dover_price_map_from(grid: Grid, header_row: int) -> dict[str, str]:
    found: dict[str, str] = {}
    extras: list[str] = []
    start = max(0, header_row - 16)
    for r in range(start, header_row):
        text = grid.text(r, 0)
        match = _PRICE_LINE_RE.match(text)
        if not match:
            continue
        letter = match.group(1).upper()
        woods = _clean_text(match.group(2))
        if letter in found and letter == "B":
            extras.append(woods)
        else:
            found[letter] = woods
    if extras and "C" not in found:
        found["C"] = extras[0]
    return found


def process_dover(
    sources: dict[str, Path],
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("dover")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    seen: set[str] = set()

    order = (
        ("bath", ("Farmhouse", "Luray", "Urban", "Bath Items Final", "Bath Items", "MVTop", "MPull", "MFiller", "Seneca-Noble", "Options", "Chef's Work Station ETC.")),
        ("bedroom", ("MEDINA", "NEW MISSION", "VINTON", "W CATHEDRAL", "WYANDOT", "WAYNESBURG ROUGH", "WAYNESBURG ROUGH 2", "PLATEAU MIDDLE", "Pub Tables 2", "Islands 2", "Bath Items")),
        ("work", ()),
    )
    loaded = {key: load_xlsx(path) for key, path in sources.items()}
    for book_key, preferred in order:
        grids = loaded[book_key]
        names = list(preferred) if preferred else list(grids)
        if not preferred:
            names = [name for name in grids if _norm(name) not in _DOVER_SKIP]
        for name in names:
            if name not in grids:
                continue
            key = _norm(name)
            base = re.sub(r"\s+2$", "", key)
            if key in _DOVER_SKIP or key in seen or base in seen:
                continue
            grid = grids[name]
            if not any(_is_number(grid.raw(r, c)) for r in range(grid.nrows) for c in range(min(grid.ncols, 12))):
                continue
            seen.add(key)
            seen.add(re.sub(r"\s+2$", "", key))
            _process_dover_sheet(grid, out, multiplier)
    return out


# ---------------------------------------------------------------------------
# Farmside Woodworking
# ---------------------------------------------------------------------------

_FARMSIDE_SKIP_LINE = re.compile(
    r"(?i)phone|fax|harrison|apple creek|viztech|support@|portal|password|"
    r"register|username|wholesale|table of contents|page \d+$|"
    r"prices subject to change"
)


def _farmside_money(text: str) -> str:
    raw = text or ""
    match = _MONEY_TEXT_RE.search(raw)
    if match:
        return format_passthrough(Decimal(match.group(1).replace(",", "")))
    # Some source cells overprint a price on top of a description.
    glued = re.search(r"\$([A-Za-z0-9,]+)", raw)
    if glued:
        digits = re.sub(r"[^0-9]", "", glued.group(1))
        if digits:
            return format_passthrough(Decimal(digits))
    return ""


def _farmside_wood_label(text: str) -> str:
    label = _wood_label(_stacked_cell(text).replace("\\", " "))
    label = re.sub(r"(?i)\bfinished\b", "", label).strip(" ,:-")
    label = re.sub(r"\b(?:[A-Za-z]\s+){2,}[A-Za-z]\b", lambda m: m.group(0).replace(" ", ""), label)
    return label or "Finished"


def _farmside_is_hash(text: str) -> bool:
    return bool(_HASH_RE.match((text or "").replace(" ", "")))


def _farmside_finished_indexes(header_row: list[str], finish_row: list[str] | None) -> list[int]:
    indexes: list[int] = []
    width = max(len(header_row), len(finish_row or []))
    for i in range(width):
        finish = ""
        if finish_row and i < len(finish_row):
            finish = _norm(finish_row[i])
        if "unfinished" in finish:
            continue
        if "finished" in finish:
            indexes.append(i)
    if indexes:
        return indexes
    # paired columns after description: finished, unfinished, finished, unfinished
    start = 2
    while start < width:
        indexes.append(start)
        start += 2
    return indexes


def _farmside_wood_headers(header_row: list[str], indexes: list[int]) -> list[str]:
    labels: list[str] = []
    for i in indexes:
        raw = header_row[i] if i < len(header_row) else ""
        labels.append(_farmside_wood_label(raw))
    return labels


def process_farmside(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    spec = builder_by_key("farmside")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    last_woods: list[str] = []
    last_indexes: list[int] = []
    collection = ""

    with pdfplumber.open(path) as pdf:
        for page_no, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            if page_no == 1:
                continue
            if page_no == 2:
                _emit_section(out, "Options")
                option_rows: list[list[str]] = []
                in_options = False
                for line in lines:
                    if _norm(line) == "options":
                        in_options = True
                        continue
                    if not in_options:
                        continue
                    if _FARMSIDE_SKIP_LINE.search(line):
                        continue
                    money = _MONEY_TEXT_RE.search(line)
                    percent = _PERCENT_TEXT_RE.search(line)
                    label = re.sub(r"(?i)\s*add\s+\$[\d,]+(?:\.\d+)?", "", line)
                    label = re.sub(r"(?i)\s*add\s+\d+(?:\.\d+)?\s*%", "", label)
                    label = _keep_note(label) or _rewrite_note(label)
                    if money:
                        amount = Decimal(money.group(1).replace(",", ""))
                        option_rows.append([label, format_retail(amount, multiplier)])
                    elif percent:
                        option_rows.append([label, f"{percent.group(1)}%"])
                _emit_table(out, ["Option", "Price"], option_rows)
                continue

            tables = page.extract_tables() or []
            priced_tables = [t for t in tables if t and any("$" in str(c) or (c and _HASH_RE.match(str(c).strip())) for row in t for c in row)]
            if not priced_tables and "$" not in text:
                continue

            for line in lines:
                if _FARMSIDE_SKIP_LINE.search(line):
                    continue
                if re.search(r"(?i)collection|bookcases|storage rails|^beds$", line) and "$" not in line:
                    collection = _clean_text(line)
                    _emit_section(out, collection)
                    break

            for line in lines:
                if _FARMSIDE_SKIP_LINE.search(line) or "$" in line and re.search(r"#?\d", line):
                    continue
                if re.fullmatch(r"(?i)(?:finished|unfinished|\s)+", line):
                    continue
                if re.search(r"(?i)\badd\b", line) and ("$" in line or "%" in line):
                    note = _transform_embedded_prices(line, multiplier, passthrough=False)
                    if note:
                        _emit_note(out, note)

            for table in tables:
                rows = [[("" if c is None else str(c)) for c in row] for row in table]
                if not rows:
                    continue
                finish_idx = None
                header_idx = None
                for i, row in enumerate(rows[:4]):
                    joined = " ".join(row).casefold()
                    if "finished" in joined and "unfinished" in joined:
                        finish_idx = i
                        header_idx = i - 1 if i else None
                        break
                    if "item" in joined:
                        header_idx = i
                if finish_idx is None and header_idx is None and last_woods:
                    indexes = last_indexes or list(range(2, 2 + 2 * len(last_woods), 2))
                    woods = last_woods
                    data_rows = rows
                else:
                    header_row = rows[header_idx] if header_idx is not None and header_idx >= 0 else rows[0]
                    finish_row = rows[finish_idx] if finish_idx is not None else None
                    # wood names sometimes sit on the row above ITEM
                    if header_idx and header_idx > 0:
                        above = rows[header_idx - 1]
                        if any(_WOOD_HINT_RE.search(c or "") for c in above):
                            merged = []
                            width = max(len(header_row), len(above))
                            for c in range(width):
                                a = above[c] if c < len(above) else ""
                                b = header_row[c] if c < len(header_row) else ""
                                merged.append(a or b)
                            header_row = merged
                    indexes = _farmside_finished_indexes(header_row, finish_row)
                    woods = _farmside_wood_headers(header_row, indexes)
                    if woods and any(w != "Finished" for w in woods):
                        last_woods = woods
                        last_indexes = indexes
                    elif last_woods and len(last_woods) == len(indexes):
                        woods = last_woods
                    data_start = (finish_idx + 1) if finish_idx is not None else ((header_idx + 1) if header_idx is not None else 0)
                    data_rows = rows[data_start:]

                if not woods:
                    continue
                header = ["Item", "Description", *woods]
                body: list[list[str]] = []
                pending: list[str] = []
                for row in data_rows:
                    sku = _clean_text(row[0] if row else "")
                    desc = _clean_text(row[1] if len(row) > 1 else "")
                    raw_prices = []
                    hash_flags = []
                    for idx in indexes:
                        cell = row[idx] if idx < len(row) else ""
                        raw_prices.append(cell)
                        hash_flags.append(_farmside_is_hash(cell.strip()) or "#####" in cell)
                    if any(not _farmside_money(cell) and not flag for cell, flag in zip(raw_prices, hash_flags)):
                        glued = _farmside_money(desc)
                        if glued:
                            for i, cell in enumerate(raw_prices):
                                if not _farmside_money(cell) and not hash_flags[i]:
                                    raw_prices[i] = glued
                                    desc = _MONEY_TEXT_RE.sub("", desc)
                                    desc = re.sub(r"\$[A-Za-z0-9,]+", "", desc)
                                    desc = _clean_text(desc)
                                    break
                    if not any(_farmside_money(c) or flag for c, flag in zip(raw_prices, hash_flags)):
                        recovered_money = [
                            _farmside_money(cell) for cell in row if _farmside_money(cell)
                        ]
                        if len(recovered_money) >= len(indexes):
                            raw_prices = recovered_money[0::2][: len(indexes)]
                            hash_flags = [False] * len(raw_prices)
                    if not any(_farmside_money(c) or flag for c, flag in zip(raw_prices, hash_flags)):
                        note = _clean_text(" ".join(row))
                        if note and not _FARMSIDE_SKIP_LINE.search(note) and not re.fullmatch(
                            r"(?i)(?:finished|unfinished|\s)+", note
                        ):
                            if body:
                                _emit_table(out, header, body)
                                body = []
                            transformed = _transform_embedded_prices(note, multiplier)
                            if transformed:
                                _emit_note(out, transformed)
                        continue
                    prices: list[str] = []
                    blanked: list[int] = []
                    recovered = _FARMSIDE_HASH_FINISHED.get(sku) or _FARMSIDE_HASH_FINISHED.get(f"#{sku.lstrip('#')}")
                    for i, (cell, hashed) in enumerate(zip(raw_prices, hash_flags)):
                        if hashed:
                            if recovered and i < len(recovered):
                                prices.append(recovered[i])
                            else:
                                prices.append("")
                                blanked.append(i)
                        else:
                            prices.append(_farmside_money(cell))
                    if not sku and not desc:
                        # continuation price row, such as #822
                        sku = ""
                    numeric_vals = [_as_decimal(p.replace("$", "").replace(",", "")) if p else None for p in prices]
                    cleaned, extra_blank = _blank_outlier_prices(numeric_vals)
                    for i in extra_blank:
                        prices[i] = ""
                        if i not in blanked:
                            blanked.append(i)
                    body.append([sku, desc, *prices])
                    pending.extend(_pending_notes(sku or desc, woods, blanked))
                _emit_table(out, header, body)
                for note in pending:
                    _emit_note(out, note)
    return out


# ---------------------------------------------------------------------------
# Meadow Wood
# ---------------------------------------------------------------------------

def _meadow_skip_sheet(name: str) -> bool:
    folded = name.casefold()
    if folded in _MEADOW_SKIP:
        return True
    if "(old)" in folded:
        return True
    return False


def _meadow_is_wood_header(grid: Grid, row: int) -> bool:
    texts = [grid.text(row, c) for c in range(grid.ncols)]
    hits = sum(
        1
        for c, t in enumerate(texts)
        if c >= 2 and t and _WOOD_HINT_RE.search(t) and not _is_number(t)
    )
    return hits >= 1 and not any(_is_number(grid.raw(row, c)) for c in range(grid.ncols))


def _meadow_finish_cols(grid: Grid, row: int) -> list[tuple[int, str]]:
    cols: list[tuple[int, str]] = []
    for c in range(grid.ncols):
        label = _norm(grid.text(row, c))
        if not label:
            continue
        if "unfinished" in label:
            continue
        if label in {"finished", "add"} or label.startswith("finished"):
            cols.append((c, label))
    return cols


def process_meadow(path: Path, *, multiplier: Decimal = MULTIPLIER) -> list[ProcessedRow]:
    grids = load_xlsx(path, max_col=16)
    spec = builder_by_key("meadow")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)

    for name, grid in grids.items():
        if _meadow_skip_sheet(name):
            continue
        if name.casefold() == "inside cover":
            _emit_section(out, "Inside Cover")
            rows: list[list[str]] = []
            for r in range(grid.nrows):
                joined = _row_join(grid, r)
                if not joined or _SKIP_NOTE_RE.search(joined):
                    continue
                if re.search(
                    r"(?i)table of contents|picked up|pleasant view|cunningham|"
                    r"thank you|logging into|downloads tab|portal|password|"
                    r"search for your manufacturer|\bpg\s*\d+",
                    joined,
                ):
                    continue
                label = grid.text(r, 2) or grid.text(r, 0)
                amount = None
                for c in range(grid.ncols):
                    if _is_number(grid.raw(r, c)):
                        amount = grid.raw(r, c)
                        break
                if amount is not None and label:
                    rows.append([_clean_text(label).rstrip(":"), format_retail(amount, multiplier)])
                else:
                    note = _keep_note(joined)
                    if note:
                        _emit_note(out, note)
            _emit_table(out, ["Option", "Price"], rows)
            continue

        _emit_section(out, name)
        wood_by_col: dict[int, str] = {}
        wood_history: list[dict[int, str]] = []
        price_cols: list[tuple[int, str]] = []
        identity = ["Item", "Description"]
        dim_col: int | None = 2
        table_rows: list[list[str]] = []
        header: list[str] = []
        pending: list[str] = []

        def flush() -> None:
            nonlocal table_rows, header
            if table_rows and header:
                _emit_table(out, header, table_rows)
            table_rows = []

        for r in range(grid.nrows):
            joined = _row_join(grid, r)
            if not joined:
                continue
            if re.search(r"(?i)formula line|#n/a|\bpg\s*\d+", joined) and not any(
                _is_number(grid.raw(r, c)) for c in range(grid.ncols)
            ):
                continue
            if _SKIP_NOTE_RE.search(joined) and "unfinished" in joined.casefold():
                continue

            if _meadow_is_wood_header(grid, r):
                flush()
                wood_by_col = {}
                for c in range(2, grid.ncols):
                    label = _stacked_cell(grid.raw(r, c))
                    if label and _WOOD_HINT_RE.search(label):
                        wood_by_col[c] = _wood_label(label)
                if wood_by_col:
                    wood_history.append(dict(wood_by_col))
                title = grid.text(r, 0)
                if title and not _WOOD_HINT_RE.search(title):
                    _emit_section(out, title)
                # Some bed blocks list woods, then prices, with no Finished row.
                nxt = r + 1
                while nxt < grid.nrows and not _row_join(grid, nxt):
                    nxt += 1
                if nxt < grid.nrows and not _meadow_finish_cols(grid, nxt) and any(
                    _is_number(grid.raw(nxt, c)) for c in wood_by_col
                ):
                    price_cols = [(c, "add" if "paint" in wood_by_col[c].casefold() else "finished") for c in wood_by_col]
                    header = ["Item", "Description", *[wood_by_col[c] for c, _ in price_cols]]
                    identity = ["Item", "Description"]
                continue

            finish = _meadow_finish_cols(grid, r)
            if finish:
                flush()
                price_cols = finish
                # identity headers
                heads = []
                for c in range(grid.ncols):
                    label = grid.text(r, c)
                    if _norm(label) in {"item", "item #", "sku"}:
                        heads.append("Item")
                    elif _norm(label) in {"description", "name"}:
                        heads.append("Description")
                    elif _norm(label) == "dimensions":
                        heads.append("Dimensions")
                        dim_col = c
                if not heads:
                    heads = ["Item", "Description"]
                ordered_woods = [
                    wood_by_col[c]
                    for c in sorted(wood_by_col)
                    if "paint" not in wood_by_col[c].casefold()
                ]
                ordered_adds = [
                    wood_by_col[c]
                    for c in sorted(wood_by_col)
                    if "paint" in wood_by_col[c].casefold()
                ]
                add_cols = [
                    c
                    for c, kind in price_cols
                    if kind == "add" or "paint" in (wood_by_col.get(c) or "").casefold()
                ]
                wood_price_cols = [c for c, _kind in price_cols if c not in add_cols]
                if len(ordered_woods) != len(wood_price_cols):
                    for snapshot in reversed(wood_history):
                        woods_only = [
                            snapshot[c]
                            for c in sorted(snapshot)
                            if "paint" not in snapshot[c].casefold()
                        ]
                        if len(woods_only) == len(wood_price_cols):
                            wood_by_col = dict(snapshot)
                            ordered_woods = woods_only
                            ordered_adds = [
                                snapshot[c]
                                for c in sorted(snapshot)
                                if "paint" in snapshot[c].casefold()
                            ]
                            break
                woods = []
                if ordered_woods and len(ordered_woods) == len(wood_price_cols):
                    wood_for = dict(zip(wood_price_cols, ordered_woods))
                    add_for = dict(zip(add_cols, ordered_adds))
                    for c, kind in price_cols:
                        woods.append(wood_for.get(c) or add_for.get(c) or wood_by_col.get(c) or ("Add" if kind == "add" else "Price"))
                else:
                    for c, kind in price_cols:
                        wood = wood_by_col.get(c) or wood_by_col.get(c - 1) or ""
                        woods.append(wood or ("Add" if kind == "add" else "Price"))
                header = heads + woods
                # if dimensions missing from header but present in data, keep two identity cols
                identity = heads
                continue

            # Bryce-style header with wood names and no Finished row
            if _norm(grid.text(r, 0)) in {"sku", "item", "item #"} and any(
                _WOOD_HINT_RE.search(grid.text(r, c)) for c in range(grid.ncols)
            ):
                flush()
                wood_by_col = {}
                price_cols = []
                for c in range(grid.ncols):
                    label = _stacked_cell(grid.raw(r, c))
                    if label and _WOOD_HINT_RE.search(label):
                        wood_by_col[c] = _wood_label(label)
                        price_cols.append((c, "finished"))
                header = ["Item", "Description", "Dimensions", *[wood_by_col[c] for c, _ in price_cols]]
                identity = ["Item", "Description", "Dimensions"]
                dim_col = 2
                continue

            values = [grid.raw(r, c) for c, _ in price_cols] if price_cols else []
            if price_cols and any(_is_number(v) for v in values):
                # skip rows whose price cells are all #N/A
                if all(
                    (not _is_number(v)) and (_is_blank(v) or _NA_RE.match(_clean_text(v)) or _clean_text(v).upper() == "#N/A")
                    for v in values
                ):
                    continue
                wood_positions = [
                    i
                    for i, (col, kind) in enumerate(price_cols)
                    if kind != "add" and "paint" not in (header[len(identity) + i] if len(header) > len(identity) + i else "").casefold()
                ]
                wood_values = [values[i] for i in wood_positions]
                wood_cleaned, wood_blanked = _blank_outlier_prices(wood_values)
                cleaned = list(values)
                blanked = []
                for pos, value in zip(wood_positions, wood_cleaned):
                    cleaned[pos] = value
                for local_index in wood_blanked:
                    blanked.append(wood_positions[local_index])
                cells: list[str] = []
                # map identity
                item = grid.text(r, 0)
                desc = grid.text(r, 1)
                cells.append(item)
                cells.append(desc)
                if "Dimensions" in header:
                    cells.append(grid.text(r, dim_col or 2))
                woods = header[len(cells) :]
                for value in cleaned:
                    cells.append(_price_cell(value, multiplier) if value is not None else "")
                if any(cells[len(identity) :]):
                    table_rows.append(cells)
                    pending.extend(_pending_notes(item or desc, woods, blanked))
                continue

            flush()
            note = _transform_embedded_prices(joined, multiplier)
            if note:
                if (
                    len(note) < 70
                    and not note.endswith(".")
                    and not re.search(r"\$|\d+\s*%|\badd\b", note, re.I)
                    and not note.startswith("*")
                ):
                    _emit_section(out, note)
                else:
                    _emit_note(out, note)
        flush()
        for note in pending:
            _emit_note(out, note)
    return out


# ---------------------------------------------------------------------------
# Nisley Cabinet LLC
# ---------------------------------------------------------------------------

# Letter-leading SKUs (AL-4039, PF-401) and digit-leading Storage Rail SKUs
# (532-SR-K, 685-FDS-K). Digit-leading IDs were previously treated as notes,
# so Storage Rail Upgrades printed with blank prices.
_NISLEY_SKU_RE = re.compile(r"^(?:[A-Z]{1,4}-?\d|\d{2,4}-[A-Z])", re.I)


def _nisley_skip_sheet(name: str) -> bool:
    return name.casefold() in _NISLEY_SKIP


def _nisley_price_cols(grid: Grid, row: int) -> list[int]:
    cols = [c for c in range(grid.ncols) if _is_number(grid.raw(row, c)) and (_as_decimal(grid.raw(row, c)) or 0) >= 10]
    if not cols:
        return []
    groups: list[list[int]] = [[cols[0]]]
    for c in cols[1:]:
        if c == groups[-1][-1] + 1:
            groups[-1].append(c)
        else:
            groups.append([c])
    for group in groups:
        if len(group) >= 3:
            return group[:4]
    return groups[0][:4]


def _nisley_wood_headers(grid: Grid, item_row: int, cols: list[int]) -> list[str]:
    labels: list[str] = []
    for col in cols:
        parts: list[str] = []
        # Prefer the nearest wood block above this item header.
        for r in range(item_row, -1, -1):
            text = _stacked_cell(grid.raw(r, col))
            if not text or _is_number(text):
                if parts and r < item_row - 1:
                    break
                continue
            if _norm(text) in {"item", "item #", "width", "height", "depth", "length", "w", "h", "l", "d"}:
                continue
            if not _WOOD_HINT_RE.search(text) and parts:
                break
            if _WOOD_HINT_RE.search(text) and text not in parts:
                parts.append(_wood_label(text))
        parts.reverse()
        if parts:
            labels.append(", ".join(parts))
            continue
        fallback = ""
        for r in range(item_row, max(-1, item_row - 4), -1):
            text = _stacked_cell(grid.raw(r, col))
            if text and not _is_number(text) and _norm(text) not in {
                "item", "item #", "item number", "width", "height", "depth", "length", "w", "h", "l", "d",
            }:
                fallback = _wood_label(text)
                break
        labels.append(fallback or "Price")
    return labels


def _process_nisley_grid(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
    *,
    section: str | None = None,
) -> None:
    title = section or grid.name
    title = re.sub(r"(?i)price\s*list", "", title).strip(" -")
    if title.casefold() in {"features", "entert features", "available features", "features_01", "slides and info"}:
        title = title.replace("_", " ")
    _emit_section(out, title or grid.name)

    # find item header rows
    item_rows = [
        r
        for r in range(grid.nrows)
        if _norm(grid.text(r, 1) or grid.text(r, 0)) in {"item", "item #", "item number"}
        or _norm(grid.text(r, 2)) in {"item", "item #", "item number"}
    ]
    if not item_rows:
        # features / notes with scattered prices, including side-by-side Add rows
        rows: list[list[str]] = []
        pending_label = {"left": "", "right": ""}

        def _side_text(row: int, start: int, end: int) -> str:
            parts = []
            for c in range(start, min(end, grid.ncols)):
                text = grid.text(row, c)
                if text and not _is_number(text):
                    parts.append(text)
            return _clean_text(" ".join(parts))

        def _side_amount(row: int, start: int, end: int) -> tuple[Any, int] | None:
            for c in range(start, min(end, grid.ncols)):
                if _is_number(grid.raw(row, c)) and (_as_decimal(grid.raw(row, c)) or 0) > 0:
                    if _as_decimal(grid.raw(row, c)) == 1:
                        continue
                    return grid.raw(row, c), c
            return None

        split = 7 if grid.ncols > 8 else grid.ncols
        for r in range(grid.nrows):
            joined = _row_join(grid, r)
            if not joined or _SKIP_NOTE_RE.search(joined):
                continue
            if re.search(r"(?i)deduct\s*10\s*%", joined) and "unfinished" not in joined.casefold():
                joined = re.sub(r"(?i)\*?\s*\(?\s*deduct\s*10\s*%\s*\)?\s*", "", joined).strip(" *")
                if not joined:
                    continue
            sides = [("left", 0, split), ("right", split, grid.ncols)] if split < grid.ncols else [("left", 0, grid.ncols)]
            emitted_side = False
            for side, start, end in sides:
                text = _side_text(r, start, end)
                found = _side_amount(r, start, end)
                if text and _norm(text) not in {"add", "option", "options"} and not text.casefold().startswith("add "):
                    pending_label[side] = text if not pending_label[side] or text.startswith("#") or text[:1].isupper() else f"{pending_label[side]} {text}"
                    if text.startswith("#") or (text[:1].isupper() and "add" not in text.casefold()):
                        pending_label[side] = text
                if found and (_norm(text) in {"add", ""} or text.casefold().startswith("add")):
                    label = pending_label[side] or text or "Option"
                    priced = _price_cell(found[0], multiplier, number_format=grid.fmt(r, found[1]))
                    if priced and label:
                        label = _transform_embedded_prices(label, multiplier) or label
                        rows.append([_keep_note(label) or label, priced])
                        emitted_side = True
                elif found and text and _norm(text) not in {"add"}:
                    priced = _price_cell(found[0], multiplier, number_format=grid.fmt(r, found[1]))
                    text = _transform_embedded_prices(text, multiplier) or text
                    if priced:
                        rows.append([_keep_note(text) or text, priced])
                        emitted_side = True
            if not emitted_side:
                note = _transform_embedded_prices(joined, multiplier)
                if note and not re.fullmatch(r"(?i)add(?:\s+\d+)?", note):
                    _emit_note(out, note)
        _emit_table(out, ["Option", "Price"], rows)
        return

    # split side-by-side tables by item-number columns
    starts = []
    header = item_rows[0]
    for c in range(grid.ncols):
        if _norm(grid.text(header, c)) in {"item", "item #", "item number"}:
            starts.append(c)
    if not starts:
        starts = [1]

    for start in starts:
        _emit_nisley_block(grid, out, multiplier, start, item_rows)


def _emit_nisley_block(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
    start_col: int,
    item_rows: list[int],
) -> None:
    header_row = item_rows[0]
    # locate a priced item below this header within this block
    price_cols: list[int] = []
    for r in range(header_row + 1, min(grid.nrows, header_row + 12)):
        cols = _nisley_price_cols(grid, r)
        cols = [c for c in cols if c >= start_col]
        if cols:
            price_cols = cols[:4]
            break
    if not price_cols:
        return
    woods = _nisley_wood_headers(grid, header_row, price_cols)
    dim_cols = []
    dim_headers = []
    for c in range(start_col + 1, price_cols[0]):
        label = grid.text(header_row, c)
        if label:
            dim_cols.append(c)
            dim_headers.append(label)
    header = ["Item", "Description", *dim_headers, *woods]
    table_rows: list[list[str]] = []
    option_rows: list[list[str]] = []
    pending: list[str] = []
    r = header_row + 1
    end_col = price_cols[-1]

    def _flush() -> None:
        nonlocal table_rows, option_rows
        if table_rows:
            _emit_table(out, header, table_rows)
            table_rows = []
        if option_rows:
            _emit_table(out, ["Option", "Price"], option_rows)
            option_rows = []

    while r < grid.nrows:
        sku = grid.text(r, start_col)
        if _norm(sku) in {"item", "item #", "item number"}:
            _flush()
            header_row = r
            price_cols = []
            for look in range(r + 1, min(grid.nrows, r + 12)):
                cols = [c for c in _nisley_price_cols(grid, look) if c >= start_col]
                if cols:
                    price_cols = cols[:4]
                    break
            if not price_cols:
                r += 1
                continue
            dim_cols = []
            dim_headers = []
            for c in range(start_col + 1, price_cols[0]):
                label = grid.text(header_row, c)
                if label:
                    dim_cols.append(c)
                    dim_headers.append(label)
            woods = _nisley_wood_headers(grid, r, price_cols)
            header = ["Item", "Description", *dim_headers, *woods]
            end_col = price_cols[-1]
            r += 1
            continue
        values = [grid.raw(r, c) for c in price_cols]
        if sku and _NISLEY_SKU_RE.match(sku) and any(_is_number(v) for v in values):
            cleaned, blanked = _blank_outlier_prices(values)
            cells = [sku, ""]
            for c in dim_cols:
                cells.append(grid.text(r, c))
            for value in cleaned:
                cells.append(_price_cell(value, multiplier) if value is not None else "")
            table_rows.append(cells)
            pending.extend(_pending_notes(sku, woods, blanked))
        elif grid.text(r, start_col).casefold().startswith("for sizes not listed"):
            cells = [grid.text(r, start_col), ""]
            for c in dim_cols:
                cells.append(grid.text(r, c))
            for c in price_cols:
                raw = grid.raw(r, c)
                priced = _price_cell(raw, multiplier, number_format=grid.fmt(r, c))
                if not priced:
                    priced = _transform_embedded_prices(grid.text(r, c), multiplier)
                cells.append(priced)
            if any(cells[2 + len(dim_cols) :]):
                table_rows.append(cells)
        else:
            text = grid.text(r, start_col) or grid.text(r, start_col + 1)
            if text and not _is_number(text):
                amount = None
                for c in range(start_col + 1, min(grid.ncols, end_col + 3)):
                    if c in price_cols:
                        continue
                    if _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) >= 1:
                        amount = grid.raw(r, c)
                        break
                label = _keep_note(text)
                if amount is not None and label and _norm(label) not in {"option", "options"}:
                    priced = _price_cell(amount, multiplier)
                    if priced:
                        option_rows.append([label, priced])
                elif (
                    label
                    and table_rows
                    and not table_rows[-1][0].casefold().startswith("for sizes not listed")
                    and label.casefold() not in {"not available", "n/a", "na"}
                    and not _NISLEY_SKU_RE.match(label)
                ):
                    prev = table_rows[-1][1]
                    table_rows[-1][1] = f"{prev}; {label}" if prev else label
                elif label:
                    _emit_note(out, label)
                elif label:
                    _emit_note(out, label)
        r += 1
    _flush()
    for note in pending:
        _emit_note(out, note)


def process_nisley(
    sources: dict[str, Path],
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("nisley")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grids = load_xlsx(sources["book"], max_col=24)
    for name, grid in grids.items():
        if _nisley_skip_sheet(name):
            continue
        if not any(
            _is_number(grid.raw(r, c))
            for r in range(grid.nrows)
            for c in range(min(grid.ncols, 16))
        ):
            # still keep feature notes without prices
            if "feature" not in name.casefold() and "slide" not in name.casefold():
                continue
        _process_nisley_grid(grid, out, multiplier, section=name)
    tables = load_xls(sources["tables"])
    for name, grid in tables.items():
        _emit_section(out, "Round Tables, effective October 2026")
        _process_nisley_grid(grid, out, multiplier, section=name or "Occasional Tables")
    return out


PROCESSORS = {
    "cvo": lambda sources, multiplier: process_cvo(sources["book"], multiplier=multiplier),
    "dover": lambda sources, multiplier: process_dover(sources, multiplier=multiplier),
    "farmside": lambda sources, multiplier: process_farmside(
        sources["book"], multiplier=multiplier
    ),
    "meadow": lambda sources, multiplier: process_meadow(
        sources["book"], multiplier=multiplier
    ),
    "nisley": lambda sources, multiplier: process_nisley(sources, multiplier=multiplier),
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
    wanted = {row["name"]: row for row in BUILDERS}
    for entry in builders:
        spec = wanted.get(entry.get("name"))
        if spec:
            entry["updated"] = updated
            if spec.get("price_list_date"):
                entry["price_list_date"] = spec["price_list_date"]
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
    parser = argparse.ArgumentParser(description="Build Savannah Batch D retail PDFs")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    parser.add_argument("--only", nargs="*", choices=[b["key"] for b in BUILDERS])
    args = parser.parse_args(argv)
    build_all(updated=args.updated, multiplier=args.multiplier, keys=args.only)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
