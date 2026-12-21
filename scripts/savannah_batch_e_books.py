"""Savannah Batch E retail books.

Rebuilds three finished-price PDFs from staged wholesale workbooks:
Wengerd Wood Products, Hershy Way LTD, and Hoosier Poly.

Retail is ceil(wholesale x 2.7) once, in whole dollars. Percent
adders stay percentages. Quick Ship pricing is omitted. Sources
stay outside git.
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
UPDATED = "2026-12-21"
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/savannah-batch-e")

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
_NA_RE = re.compile(r"^(?:#?n/?a|#n/a|n/?c|nc|none|-+)$", re.I)
_MONEY_TEXT_RE = re.compile(r"\$\s*([\d,]+(?:\.\d+)?)")
_PERCENT_TEXT_RE = re.compile(r"(-?\d+(?:\.\d+)?)\s*%")
_NUMERIC_TEXT_RE = re.compile(r"^-?\$?[\d,]+(?:\.\d+)?$")
_WOOD_HINT_RE = re.compile(
    r"\b(?:oak|cherry|maple|hickory|walnut|elm|qswo|qwo|paint|wormy|"
    r"brown maple|sap cherry|rustic|reclaimed|rough sawn)\b",
    re.I,
)
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|ftp access|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"ligonier|enter mark up|markup percentage|amount to add to mark|"
    r"unfinished|approx|finance charg|past due|annual percentage|net\s*\d+|"
    r"call for|contact us|please contact|please call|"
    r"quick\s*ship|quickship|"
    r"orders of \d+\+|pallet|"
    r"sug\.?\s*retail|suggested"
    r")",
    re.I,
)
_SKU_RE = re.compile(r"^[A-Z0-9][A-Z0-9./-]{0,20}$", re.I)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "wengerd",
        "name": "Wengerd Wood Products",
        "pdf": "sheets/Wengerd_Wood_Products.pdf",
        "title": "Wengerd Wood Products Retail Price List",
        "subtitle": "Effective April 1, 2026",
        "price_list_date": "2026-04-01",
    },
    {
        "key": "hershy",
        "name": "Hershy Way LTD",
        "pdf": "sheets/Hershy_Way_LTD.pdf",
        "title": "Hershy Way LTD Retail Price List",
        "subtitle": "Effective April 1, 2026",
        "price_list_date": "2026-04-01",
    },
    {
        "key": "hoosier",
        "name": "Hoosier Poly",
        "pdf": "sheets/Hoosier_Poly.pdf",
        "title": "Hoosier Poly Retail Price List",
        "subtitle": "Effective March 1, 2026",
        "price_list_date": "2026-03-01",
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
        raise KeyError(f"Unknown Savannah Batch E builder {key!r} ({known})") from exc


def default_sources() -> dict[str, dict[str, Path]]:
    return {
        "wengerd": {
            "book": SOURCE_ROOT
            / "wengerd-wood-products"
            / "WWP_2026_Pricelist_0426.xlsx",
        },
        "hershy": {
            "cyp": SOURCE_ROOT
            / "hershy-way-ltd"
            / "2026_Cyp and Treated Pricelist_0126.xlsx",
            "aurora": SOURCE_ROOT
            / "hershy-way-ltd"
            / "2026_Poly_Aurora_Pricelist_0426.xlsx",
            "eclipse": SOURCE_ROOT
            / "hershy-way-ltd"
            / "2026_Poly_Eclipse_Pricelist_0126.xlsx",
        },
        "hoosier": {
            "book": SOURCE_ROOT / "hoosier-poly" / "HP_2026_Pricelist_0326.xls",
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
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    text = text.replace("\u2022", " ").replace("•", " ")
    text = text.replace("¼", " 1/4").replace("½", " 1/2").replace("¾", " 3/4")
    text = text.replace("⅛", " 1/8").replace("⅜", " 3/8").replace("⅝", " 5/8")
    text = text.replace("⅞", " 7/8")
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("‘", "'").replace("’", "'")
    text = text.replace("×", "x")
    text = text.replace("''", '"')
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", ", ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"\s+,", ",", text)
    text = re.sub(r",\s*,+", ",", text)
    text = text.replace('""', '"')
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
    if not text or _NA_RE.match(text) or _PLACEHOLDER_RE.match(text):
        return None
    if not _NUMERIC_TEXT_RE.match(text.replace(" ", "")):
        return None
    try:
        return Decimal(text)
    except Exception:
        return None


def _is_number(value: Any) -> bool:
    return _as_decimal(value) is not None


def _wood_label(text: str) -> str:
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    parts = [_clean_text(line) for line in raw.split("\n")]
    joined = ", ".join(part for part in parts if part)
    joined = re.sub(r"\s*/\s*", ", ", joined)
    joined = re.sub(r"\s+,", ",", joined)
    joined = re.sub(r",\s*,+", ", ", joined)
    joined = re.sub(r"\s{2,}", " ", joined)
    return joined.strip(" ,")


def _rewrite_note(text: str) -> str:
    t = _clean_text(text)
    if not t:
        return ""
    t = re.sub(r"(?i)\bquick[\s\-]*ships?\b", "", t)
    t = re.sub(r"(?i)\bquickships?\b", "", t)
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
    t = re.sub(r"(?i)\bask for availability\b", "", t)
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
    if re.search(r"(?i)\bunfinished\b|deduct\s*12\s*%", text):
        return ""
    if _SKIP_NOTE_RE.search(text):
        return ""
    if re.search(r"(?i)\b(?:phone|fax|password|passcode)\b", cleaned):
        return ""
    if re.search(r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b", cleaned):
        return ""
    if _norm(cleaned) in {"price list", "2026 prices", "prices shown are finished prices"}:
        return ""
    return cleaned


def _price_cell(value: Any, multiplier: Decimal) -> str:
    if _is_blank(value):
        return ""
    text = _clean_text(value)
    if _PLACEHOLDER_RE.match(text) or set(text) <= {"-"}:
        return ""
    if _NA_RE.match(text) or text.upper() in {"#N/A", "#REF!", "#VALUE!"}:
        return ""
    if re.search(r"(?i)call for|contact", text):
        return ""
    number = _as_decimal(value)
    if number is not None:
        if number == 0:
            return ""
        return format_retail(number, multiplier)
    money = _MONEY_TEXT_RE.search(text)
    if money:
        amount = Decimal(money.group(1).replace(",", ""))
        priced = format_retail(amount, multiplier)
        rewritten = _MONEY_TEXT_RE.sub(priced, text, count=1)
        return _keep_note(rewritten) or _rewrite_note(rewritten)
    return _keep_note(text)


def _transform_embedded_prices(text: str, multiplier: Decimal) -> str:
    raw = _clean_text(text)

    def _money(match: re.Match[str]) -> str:
        amount = Decimal(match.group(1).replace(",", ""))
        return format_retail(amount, multiplier)

    out = _MONEY_TEXT_RE.sub(_money, raw)

    def _bare(match: re.Match[str]) -> str:
        amount = Decimal(match.group(2))
        if amount >= 1:
            return f"{match.group(1)}{format_retail(amount, multiplier)}"
        return match.group(0)

    out = re.sub(
        r"(?i)((?:add|deduct)\s*-?\s*)(\d+(?:\.\d+)?)\b(?!\s*%)(?!\s*[\"”″])",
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
            if re.search(r"(?i)#n/a|#ref!|#value!|formula line", text):
                bad.append(text)
    return bad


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


def _row_join(grid: Grid, row: int, *, max_col: int | None = None) -> str:
    limit = grid.ncols if max_col is None else min(grid.ncols, max_col)
    parts = [grid.text(row, c) for c in range(limit) if grid.text(row, c)]
    return " ".join(parts)


def _wengerd_visible_cols(kind: str) -> int:
    # Hidden wholesale copies sit to the right of the finished customer columns.
    return {"chairs": 11, "tables": 8, "hutches": 7}.get(kind, 12)


def _looks_sku(value: Any) -> bool:
    text = _clean_text(value)
    if not text or _is_number(text):
        return bool(text) and bool(re.fullmatch(r"\d{2,6}[A-Z]{0,4}", text))
    return bool(_SKU_RE.match(text)) and not _WOOD_HINT_RE.search(text)


# ---------------------------------------------------------------------------
# Wengerd Wood Products
# ---------------------------------------------------------------------------

_WENGERD_SKIP_NOTE = re.compile(
    r"(?i)enter mark up|amount to add to mark|prices subject to change|"
    r"prices shown are finished|information / options|tables price list"
)


def _wengerd_woods_on_row(grid: Grid, row: int) -> list[tuple[int, str]]:
    woods: list[tuple[int, str]] = []
    for c in range(grid.ncols):
        raw = grid.raw(row, c)
        if raw is None or _is_number(raw):
            continue
        label = _wood_label(raw)
        if not label or not _WOOD_HINT_RE.search(label):
            continue
        if _norm(label) in {"use brown maple prices", "use qswo price"}:
            continue
        if re.search(r"(?i)\b(?:add|deduct|use|pricing|prices|available)\b", label):
            continue
        if len(label) > 90:
            continue
        woods.append((c, label))
    return woods


def _wengerd_finished_cols(
    grid: Grid,
    header_row: int,
    wood_cols: list[int],
    sample_row: int | None,
    *,
    kind: str,
) -> list[int]:
    finished: list[int] = []
    next_row = header_row + 1
    unfinished_row = False
    if next_row < grid.nrows:
        labels = [_norm(grid.raw(next_row, c)) for c in range(grid.ncols)]
        unfinished_row = "finished" in labels or "unfinished" in labels
    wood_set = set(wood_cols)
    for col in wood_cols:
        if unfinished_row:
            if _norm(grid.raw(next_row, col + 1)) == "finished":
                finished.append(col + 1)
                continue
            if _norm(grid.raw(next_row, col)) == "finished":
                finished.append(col)
                continue
        if sample_row is not None:
            here = grid.raw(sample_row, col)
            right = grid.raw(sample_row, col + 1)
            here_priced = _is_number(here) or _norm(here) in {"n a", "na"}
            right_priced = _is_number(right) or _norm(right) in {"n a", "na"}
            # Chair sheets store unfinished then finished beside each wood label.
            if kind == "chairs" and right_priced and (col + 1) not in wood_set:
                finished.append(col + 1)
                continue
            # Table and hutch prices sit in the wood column. A neighboring N/A
            # is a missing wood, not the finished half of a pair.
            if here_priced:
                finished.append(col)
                continue
            if right_priced and (col + 1) not in wood_set:
                finished.append(col + 1)
                continue
        finished.append(col if sample_row is None or kind != "chairs" else col + 1)
    return finished


def _wengerd_item_row(grid: Grid, row: int) -> bool:
    sku = grid.raw(row, 0)
    if sku is None or _is_blank(sku):
        return False
    text = _clean_text(sku)
    if _norm(text) in {"item", "item #"}:
        return False
    if not (_looks_sku(sku) or re.fullmatch(r"\d{3,6}", text)):
        return False
    return any(_is_number(grid.raw(row, c)) or _norm(grid.raw(row, c)) in {"n a", "na"} for c in range(2, min(grid.ncols, 12)))


def _wengerd_size_row(grid: Grid, row: int) -> bool:
    text = grid.text(row, 0)
    if not text:
        return False
    if _wengerd_woods_on_row(grid, row):
        return False
    return any(_is_number(grid.raw(row, c)) for c in range(1, min(grid.ncols, 8)))


def _emit_wengerd_options(grid: Grid, out: list[ProcessedRow], multiplier: Decimal, *, start: int, end: int) -> None:
    option_rows: list[list[str]] = []
    header = ["Option", "Applies to", "Price"]
    multi_header: list[str] | None = None
    multi_rows: list[list[str]] = []

    def flush_simple() -> None:
        nonlocal option_rows
        if option_rows:
            _emit_table(out, header, option_rows)
        option_rows = []

    def flush_multi() -> None:
        nonlocal multi_rows, multi_header
        if multi_header and multi_rows:
            _emit_table(out, multi_header, multi_rows)
        multi_rows = []
        multi_header = None

    r = start
    while r < end:
        joined = _row_join(grid, r, max_col=11)
        if not joined or _WENGERD_SKIP_NOTE.search(joined):
            r += 1
            continue
        norms = [_norm(grid.raw(r, c)) for c in range(min(grid.ncols, 12))]
        if "birch wood now available" in joined.casefold():
            flush_simple()
            flush_multi()
            _emit_note(out, "Birch Wood Now Available, Use Brown Maple Prices")
            r += 1
            continue
        if "chair seat only" in norms or (
            "chairs" in norms and "tables" in norms and not any(_is_number(grid.raw(r, c)) for c in range(grid.ncols))
        ):
            flush_simple()
            flush_multi()
            labels = []
            cols = []
            for c in range(grid.ncols):
                label = grid.text(r, c)
                if _norm(label) in {"chair seat only", "chairs", "tables"}:
                    labels.append(label)
                    cols.append(c)
            if labels:
                multi_header = ["Option", *labels]
                r += 1
                continue
        if multi_header:
            desc = grid.text(r, 0) or grid.text(r, 1)
            amounts = []
            for c in range(grid.ncols):
                if _is_number(grid.raw(r, c)):
                    amounts.append(_price_cell(grid.raw(r, c), multiplier))
            if desc and amounts:
                mapped = [""] * (len(multi_header) - 1)
                amount_cols = [
                    c
                    for c in range(grid.ncols)
                    if _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 0
                ]
                # Prefer the visible finished/add columns that sit under the header labels.
                visible_cols = cols[:]
                for index, col in enumerate(visible_cols):
                    value = grid.raw(r, col)
                    if not _is_number(value) and _is_number(grid.raw(r, col + 1)):
                        value = grid.raw(r, col + 1)
                    mapped[index] = _price_cell(value, multiplier)
                if not any(mapped):
                    mapped = amounts[: len(mapped)]
                    while len(mapped) < len(multi_header) - 1:
                        mapped.append("")
                multi_rows.append([_keep_note(desc) or desc, *mapped])
                r += 1
                continue
            flush_multi()
        desc_parts = []
        for c in range(min(3, grid.ncols)):
            text = grid.text(r, c)
            if text and not _is_number(text) and _norm(text) not in {"add", "deduct", "add per leaf", "add per table"}:
                desc_parts.append(text)
        desc = _clean_text(" ".join(desc_parts))
        amounts: list[tuple[str, Any]] = []
        seen_raw: set[str] = set()
        for c in range(grid.ncols):
            if _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 0:
                raw_key = str(_as_decimal(grid.raw(r, c)))
                if raw_key in seen_raw:
                    continue
                seen_raw.add(raw_key)
                label = ""
                if c > 0 and grid.text(r, c - 1) and not _is_number(grid.raw(r, c - 1)):
                    prev = grid.text(r, c - 1)
                    if _norm(prev) not in {_norm(desc)}:
                        label = prev
                amounts.append((label, grid.raw(r, c)))
        percent = _PERCENT_TEXT_RE.search(joined)
        if desc and amounts:
            flush_multi()
            seen_amounts: set[str] = set()
            for label, amount in amounts:
                priced = _price_cell(amount, multiplier)
                if not priced or priced in seen_amounts:
                    continue
                seen_amounts.add(priced)
                applies = _keep_note(label) if label and _norm(label) not in {"add", "deduct"} else "Each"
                option_rows.append([_transform_embedded_prices(desc, multiplier) or desc, applies or "Each", priced])
            r += 1
            continue
        if percent:
            flush_simple()
            flush_multi()
            _emit_note(out, joined)
            r += 1
            continue
        note = _transform_embedded_prices(joined, multiplier)
        if note:
            flush_simple()
            flush_multi()
            if len(note) < 60 and not note.endswith(".") and "$" not in note and "%" not in note:
                _emit_section(out, note)
            else:
                _emit_note(out, note)
        r += 1
    flush_simple()
    flush_multi()


def _process_wengerd_price_grid(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
    *,
    kind: str,
    start: int = 0,
) -> None:
    woods: list[str] = []
    finished_cols: list[int] = []
    header: list[str] = []
    table_rows: list[list[str]] = []
    pending: list[str] = []
    feature_mode = False
    identity = ["Item #", "Description"] if kind == "chairs" else (["Description", "Size"] if kind == "hutches" else ["Size"])

    def flush() -> None:
        nonlocal table_rows
        if table_rows and header:
            _emit_table(out, header, table_rows)
        table_rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    r = start
    while r < grid.nrows:
        joined = _row_join(grid, r, max_col=_wengerd_visible_cols(kind))
        if not joined:
            r += 1
            continue
        if _WENGERD_SKIP_NOTE.search(joined) or _SKIP_NOTE_RE.search(joined):
            r += 1
            continue
        if "standard features" in joined.casefold():
            flush()
            feature_mode = True
            feature = _clean_text(joined.replace("Standard Features:", "Standard Features").replace("Standard Features", ""))
            _emit_note(out, "Standard Features" + (f": {feature}" if feature else ""))
            r += 1
            continue
        wood_hits = _wengerd_woods_on_row(grid, r)
        if wood_hits and not any(_is_number(grid.raw(r, c)) for c in range(grid.ncols)):
            # A lone leftover wood word is a header fragment, not a new price table.
            series = grid.text(r, 0) or grid.text(r, 1)
            if len(wood_hits) == 1 and woods and not series:
                r += 1
                continue
            flush()
            feature_mode = False
            wood_cols = [c for c, _ in wood_hits]
            sample = None
            for look in range(r + 1, min(grid.nrows, r + 6)):
                if kind == "chairs" and _wengerd_item_row(grid, look):
                    sample = look
                    break
                if kind != "chairs" and _wengerd_size_row(grid, look):
                    sample = look
                    break
            finished_cols = _wengerd_finished_cols(
                grid, r, wood_cols, sample, kind=kind
            )
            woods = [label for _, label in wood_hits]
            if kind == "chairs":
                header = ["Item #", "Description", *woods]
            elif kind == "hutches":
                header = ["Description", "Size", *woods]
            else:
                header = ["Size", *woods]
            section = grid.text(r, 0) or grid.text(r, 1)
            if section and not _WOOD_HINT_RE.search(section) and _norm(section) not in {"item", "item #"}:
                _emit_section(out, section)
            r += 1
            if r < grid.nrows and any(_norm(grid.raw(r, c)) in {"finished", "unfinished"} for c in range(grid.ncols)):
                r += 1
            continue

        if kind == "chairs" and _wengerd_item_row(grid, r) and finished_cols:
            sku = grid.text(r, 0)
            desc = grid.text(r, 1)
            values = [grid.raw(r, c) for c in finished_cols]
            cleaned, blanked = _blank_outlier_prices(values)
            cells = [sku, desc]
            for value in cleaned:
                cells.append(_price_cell(value, multiplier) if value is not None else "")
            if any(cells[2:]):
                table_rows.append(cells)
                pending.extend(_pending_notes(sku or desc, woods, blanked))
            r += 1
            continue

        if feature_mode and not any(_is_number(grid.raw(r, c)) for c in range(grid.ncols)):
            if grid.text(r, 0):
                feature_mode = False
            else:
                _emit_note(out, joined)
                r += 1
                continue
        if kind != "chairs" and _wengerd_size_row(grid, r) and finished_cols:
            feature_mode = False
            values = [grid.raw(r, c) for c in finished_cols]
            cleaned, blanked = _blank_outlier_prices(values)
            if kind == "hutches":
                cells = [grid.text(r, 0), grid.text(r, 1)]
            else:
                cells = [grid.text(r, 0)]
            for value in cleaned:
                cells.append(_price_cell(value, multiplier) if value is not None else "")
            if any(cells[len(identity) :]):
                table_rows.append(cells)
                pending.extend(_pending_notes(cells[0], woods, blanked))
            r += 1
            continue

        # Series title or note / adder
        flush()
        title = grid.text(r, 1) or grid.text(r, 0)
        amounts = [
            grid.raw(r, c)
            for c in range(grid.ncols)
            if _is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 0
        ]
        priced_title = bool(
            re.search(r"(?i)\b(?:add|deduct)\b", title or "")
            or "$" in (title or "")
            or re.search(r"\d+\.\d+", title or "")
        )
        formula_title = bool(re.search(r"[A-Z]\d+:[A-Z]\d+", title or ""))
        if (
            title
            and not amounts
            and not priced_title
            and not formula_title
            and not _WOOD_HINT_RE.search(title)
            and len(title) < 48
        ):
            if _norm(title) not in {"standard features"} and not title[:1].islower():
                _emit_section(out, title)
                extra = grid.text(r, 0) if grid.text(r, 1) else ""
                if extra and extra != title and not _looks_sku(extra):
                    _emit_note(out, extra)
                r += 1
                continue
        if formula_title:
            r += 1
            continue
        if amounts and title:
            option_rows = []
            # Pair each visible add/deduct label with the amount beside it.
            used_cols: set[int] = set()
            seen_raw: set[str] = set()
            for c in range(grid.ncols):
                if c in used_cols:
                    continue
                if not (_is_number(grid.raw(r, c)) and (_as_decimal(grid.raw(r, c)) or 0) > 0):
                    continue
                raw_key = str(_as_decimal(grid.raw(r, c)))
                if raw_key in seen_raw:
                    continue
                seen_raw.add(raw_key)
                priced = _price_cell(grid.raw(r, c), multiplier)
                label_parts = []
                for back in range(c - 1, -1, -1):
                    text = grid.text(r, back)
                    if not text or _is_number(grid.raw(r, back)):
                        if label_parts:
                            break
                        continue
                    if _norm(text) in {"add", "deduct"}:
                        continue
                    label_parts.append(text)
                    if _norm(text) not in {"for hutches add", "for buffets add"} and not re.search(r"(?i)\b(?:add|deduct)\b", text):
                        break
                label_parts.reverse()
                label = _clean_text(" ".join(label_parts))
                label = _keep_note(label) or _keep_note(title) or title
                if priced and priced not in label:
                    verb = "deduct" if re.search(r"(?i)deduct", label + " " + joined) else "add"
                    if re.search(r"(?i)\b(?:add|deduct)\b", label):
                        label = re.sub(r"(?i)\b(?:add|deduct)\b.*$", f"{verb} {priced}", label).strip(" ,")
                    else:
                        label = f"{label}, {verb} {priced}"
                option_rows.append([label, "This series", priced])
                used_cols.add(c)
            if option_rows:
                _emit_table(out, ["Option", "Applies to", "Price"], option_rows)
            yardage = ""
            for c in range(grid.ncols):
                text = grid.text(r, c)
                if re.search(r"(?i)\byds?\b|yardage", text):
                    yardage = _keep_note(text)
            if yardage:
                _emit_note(out, yardage)
            r += 1
            continue
        note = _transform_embedded_prices(joined, multiplier)
        if note:
            while re.search(r"\s+\d{1,4}$", note):
                note = re.sub(r"\s+\d{1,4}$", "", note).strip()
            _emit_note(out, note)
        r += 1
    flush()


def process_wengerd(
    sources: dict[str, Path],
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("wengerd")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grids = load_xlsx(sources["book"], max_col=20)
    chairs = grids["Chairs"]
    # Options occupy the top of the Chairs sheet, before the first ITEM # row.
    first_item = next(
        (r for r in range(chairs.nrows) if _norm(chairs.raw(r, 0)) in {"item", "item #"}),
        chairs.nrows,
    )
    chair_options_end = next(
        (
            r
            for r in range(first_item)
            if _norm(chairs.raw(r, 0)) in {"tables options", "hutches buffets options"}
        ),
        first_item,
    )
    _emit_section(out, "Chair Options")
    _emit_wengerd_options(chairs, out, multiplier, start=0, end=chair_options_end)
    _emit_section(out, "Chairs")
    _process_wengerd_price_grid(chairs, out, multiplier, kind="chairs", start=first_item)
    tables = grids["Tables"]
    first_table = next(
        (r for r in range(tables.nrows) if _wengerd_woods_on_row(tables, r)),
        tables.nrows,
    )
    _emit_section(out, "Tables")
    _emit_wengerd_options(tables, out, multiplier, start=0, end=first_table)
    _process_wengerd_price_grid(tables, out, multiplier, kind="tables", start=first_table)
    hutches = grids["Hutches"]
    first_hutch = next(
        (r for r in range(hutches.nrows) if _wengerd_woods_on_row(hutches, r)),
        hutches.nrows,
    )
    _emit_section(out, "Hutches and Buffets")
    _emit_wengerd_options(hutches, out, multiplier, start=0, end=first_hutch)
    _process_wengerd_price_grid(hutches, out, multiplier, kind="hutches", start=first_hutch)
    return out


# ---------------------------------------------------------------------------
# Hershy Way LTD
# ---------------------------------------------------------------------------

def _hershy_number(value: Any) -> Decimal | None:
    if isinstance(value, str) and (_NA_RE.match(value.strip()) or set(value.strip()) <= {"-"}):
        return None
    return _as_decimal(value)


def _process_hershy_cyp_treated(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
    *,
    model_col: int,
    desc_col: int,
    price_ea_col: int,
    sealed_col: int,
) -> None:
    header = ["Model #", "Description", "Price"]
    rows: list[list[str]] = []
    pending: list[str] = []

    def flush() -> None:
        nonlocal rows
        if rows:
            _emit_table(out, header, rows)
        rows = []
        for note in pending:
            _emit_note(out, note)
        pending.clear()

    for r in range(grid.nrows):
        model = grid.text(r, model_col)
        desc = grid.text(r, desc_col)
        joined = _row_join(grid, r)
        if not joined:
            continue
        if _norm(model) in {"model no", "model", "c"} or _norm(desc) == "description":
            continue
        sealed = _hershy_number(grid.raw(r, sealed_col))
        each = _hershy_number(grid.raw(r, price_ea_col))
        price = sealed if sealed is not None else each
        if model and desc and price is not None:
            rows.append([model, desc, format_retail(price, multiplier)])
            continue
        flush()
        note = _keep_note(desc or model or joined)
        if note and not re.search(r"(?i)catalog pg|net\s*\d+|subject to change", note):
            if len(note) < 70 and "$" not in note:
                _emit_section(out, note)
            else:
                _emit_note(out, note)
        elif desc and not model:
            cleaned = _keep_note(desc)
            if cleaned:
                _emit_section(out, cleaned)
    flush()


def _process_hershy_poly(
    grid: Grid,
    out: list[ProcessedRow],
    multiplier: Decimal,
    *,
    model_col: int,
    desc_col: int,
    price_col: int,
    wood_col: int,
    wood_header: str,
) -> None:
    header = ["Model #", "Description", "Price", wood_header]
    rows: list[list[str]] = []

    def flush() -> None:
        nonlocal rows
        if rows:
            _emit_table(out, header, rows)
        rows = []

    for r in range(grid.nrows):
        model = grid.text(r, model_col)
        desc = grid.text(r, desc_col)
        joined = _row_join(grid, r)
        if not joined:
            continue
        if _norm(model) in {"model", "model #"} or _norm(desc) == "description":
            continue
        price = _hershy_number(grid.raw(r, price_col))
        wood = _hershy_number(grid.raw(r, wood_col))
        if model and (price is not None or wood is not None):
            values = [price, wood]
            cleaned, blanked = _blank_outlier_prices(values)
            cells = [
                model,
                desc or model,
                _price_cell(cleaned[0], multiplier) if cleaned[0] is not None else "",
                _price_cell(cleaned[1], multiplier) if cleaned[1] is not None else "",
            ]
            rows.append(cells)
            for note in _pending_notes(model, ["Price", wood_header], blanked):
                flush()
                _emit_note(out, note)
            continue
        flush()
        note = _transform_embedded_prices(desc or model or joined, multiplier)
        if not note:
            continue
        if re.search(r"(?i)catalog pg|net\s*\d+|subject to change|lead time", note):
            continue
        if len(note) < 80 and "$" not in note:
            _emit_section(out, note)
        else:
            _emit_note(out, note)
    flush()


def process_hershy(
    sources: dict[str, Path],
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("hershy")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)

    cyp = load_xlsx(sources["cyp"], max_col=12)
    _emit_section(out, "Cypress & Treated")
    _emit_section(out, "Cypress")
    _process_hershy_cyp_treated(
        cyp["Cy price list "],
        out,
        multiplier,
        model_col=0,
        desc_col=1,
        price_ea_col=2,
        sealed_col=5,
    )
    _emit_section(out, "Treated")
    _process_hershy_cyp_treated(
        cyp["T price list"],
        out,
        multiplier,
        model_col=1,
        desc_col=2,
        price_ea_col=3,
        sealed_col=6,
    )

    aurora = load_xlsx(sources["aurora"], max_col=8)
    _emit_section(out, "Poly Aurora")
    _process_hershy_poly(
        aurora["Sheet1"],
        out,
        multiplier,
        model_col=1,
        desc_col=2,
        price_col=3,
        wood_col=4,
        wood_header="Woodgrain/Brights",
    )

    eclipse = load_xlsx(sources["eclipse"], max_col=8)
    _emit_section(out, "Poly Eclipse")
    _process_hershy_poly(
        eclipse["Sheet1"],
        out,
        multiplier,
        model_col=0,
        desc_col=1,
        price_col=2,
        wood_col=3,
        wood_header="Woodgrains/Brights",
    )
    return out


# ---------------------------------------------------------------------------
# Hoosier Poly
# ---------------------------------------------------------------------------

def _hoosier_item(value: Any) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return _clean_text(value)


def process_hoosier(
    sources: dict[str, Path],
    *,
    multiplier: Decimal = MULTIPLIER,
) -> list[ProcessedRow]:
    spec = builder_by_key("hoosier")
    out: list[ProcessedRow] = []
    _emit_title(out, spec)
    grids = load_xls(sources["book"])
    grid = grids["2026 Prices"]
    header = ["Item #", "Description", "Dining Ht", "Counter Ht", "Bar Ht"]
    rows: list[list[str]] = []
    coffee_rows: list[list[str]] = []
    section = ""

    def flush() -> None:
        nonlocal rows, coffee_rows
        if rows:
            _emit_table(out, header, rows)
        rows = []
        if coffee_rows:
            _emit_table(out, ["Item #", "Description", "Coffee Table Ht"], coffee_rows)
        coffee_rows = []

    r = 0
    while r < grid.nrows:
        item = grid.raw(r, 0)
        desc = grid.text(r, 1)
        joined = _row_join(grid, r)
        if not joined:
            r += 1
            continue
        if _norm(item) in {"item", "item #"} or desc.upper().startswith("DESCRIPTION"):
            flush()
            raw_desc = str(grid.raw(r, 1) or "")
            section = _clean_text(re.sub(r"(?i)description\s*-+\s*", "", raw_desc)) or "Items"
            _emit_section(out, section.title() if section.isupper() else section)
            labels = [grid.text(r, c) or header[c] for c in range(2, 5)]
            # End-table blocks relabel the height columns on the following row.
            next_labels = [grid.text(r + 1, c) for c in range(2, 5)] if r + 1 < grid.nrows else []
            if next_labels and all(re.fullmatch(r'\d+"', lab or "") for lab in next_labels if lab):
                header = ["Item #", "Description", *next_labels]
                r += 2
                continue
            header = ["Item #", "Description", *(lab or fallback for lab, fallback in zip(labels, ["Dining Ht", "Counter Ht", "Bar Ht"]))]
            r += 1
            continue
        height_labels = [grid.text(r, c) for c in range(2, 5)]
        if (
            not item
            and not desc
            and height_labels
            and all(re.fullmatch(r'\d+"', lab or "") for lab in height_labels)
        ):
            flush()
            header = ["Item #", "Description", *height_labels]
            r += 1
            continue
        if desc and "coffee table" in desc.casefold():
            price = grid.raw(r, 2)
            coffee_rows.append(
                [
                    _hoosier_item(item),
                    desc,
                    _price_cell(price, multiplier),
                ]
            )
            r += 1
            continue
        if item not in (None, "") and desc:
            values = [grid.raw(r, c) for c in range(2, 5)]
            cleaned, blanked = _blank_outlier_prices(values)
            cells = [_hoosier_item(item), desc]
            priced_any = False
            for value in cleaned:
                cell = _price_cell(value, multiplier) if value is not None else ""
                if not cell and _norm(value) in {"n a", "na"}:
                    cell = "N/A"
                if cell and cell != "N/A":
                    priced_any = True
                cells.append(cell or "N/A")
            if priced_any:
                rows.append(cells)
                pending = _pending_notes(_hoosier_item(item) or desc, header[2:], blanked)
                if pending:
                    flush()
                    for note in pending:
                        _emit_note(out, note)
            r += 1
            continue
        flush()
        option_price = grid.raw(r, 3)
        if desc and _is_number(option_price) and (_as_decimal(option_price) or 0) > 0:
            applies = grid.text(r, 2) or "Each"
            _emit_table(
                out,
                ["Option", "Applies to", "Price"],
                [[desc, applies, format_retail(option_price, multiplier)]],
            )
            r += 1
            continue
        note = _transform_embedded_prices(joined, multiplier)
        if note and not re.search(r"(?i)hoosier poly products|2026 prices", note):
            _emit_note(out, note)
        r += 1
    flush()
    return out


PROCESSORS = {
    "wengerd": lambda sources, multiplier: process_wengerd(sources, multiplier=multiplier),
    "hershy": lambda sources, multiplier: process_hershy(sources, multiplier=multiplier),
    "hoosier": lambda sources, multiplier: process_hoosier(sources, multiplier=multiplier),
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
        "size_by_longest_line": True,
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
    parser = argparse.ArgumentParser(description="Build Savannah Batch E retail PDFs")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    parser.add_argument("--only", nargs="*", choices=[b["key"] for b in BUILDERS])
    args = parser.parse_args(argv)
    build_all(updated=args.updated, multiplier=args.multiplier, keys=args.only)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
