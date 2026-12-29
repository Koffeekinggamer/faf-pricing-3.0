"""Reprice West Point, Hickory Lane, and Weavers from true wholesale workbooks.

Live books were built from source PDFs that already carried a markup, so the
2.7 retail step ran twice. This module keeps the current layout, notes, and
row order from those layout PDFs, then replaces every priced cell with
Decimal ceil(true wholesale × 2.7) from a visible workbook cell.

Add-on dollars that the layout parsers already marked once stay as printed.
Percentages stay percentages. Hidden rows, hidden columns, and hidden sheets
are ignored. Layout PDFs are never used as a price source.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict, deque
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from scripts.archive_batch2_book import pdf_build_kwargs as batch2_kwargs
from scripts.archive_batch2_book import process_builder_pdf as process_batch2
from scripts.archive_batch3_book import pdf_build_kwargs as batch3_kwargs
from scripts.archive_batch3_book import process_builder_pdf as process_batch3
from scripts.builders_data import slugify, upsert_builder
from scripts.dealer_book import ProcessedRow, RowKind
from scripts.multipliers_data import load_multipliers
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality
from scripts.west_point_book import (
    BUILDER as WEST_POINT,
    PRICE_LIST_DATE as WEST_POINT_DATE,
    process_west_point_pdf,
    west_point_forbidden,
    write_west_point_retail_pdf,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_INPUT = Path("/cursor/stores/bot/wholesale-fix-20261228")
UPDATED = "2026-12-28"
MULTIPLIER = Decimal("2.7")
HICKORY = "Hickory Lane Woodworking"
WEAVERS = "Weavers Custom Finishing"

_DOLLAR_CELL = re.compile(r"^\$\d[\d,]*$")
_FRACTIONS = (
    ("½", " 1/2"),
    ("¼", " 1/4"),
    ("¾", " 3/4"),
    ("⅓", " 1/3"),
    ("⅔", " 2/3"),
)
_WP_CHERRY_ONLY = {
    "LAMESA TRESTLE",
    "LAPORTE BENCH",
    "LAPORTE TRESTLE",
    "LIVE EDGE BENCH",
    "LIVE EDGE TABLE",
}
_WP_SKIP_TITLES = {
    "BENCH SIZE",
    "TABLE SIZE",
    "SIZE",
    "TOTAL LEAF AMOUNT OF TABLE",
    "FINISHED CAT. 1",
    "FINISHED CAT 1",
}


@dataclass
class PriceCell:
    sheet: str
    cell: str
    wholesale: Decimal | None
    retail: str
    raw: Any = None


@dataclass
class SourceRow:
    sheet: str
    row: int
    section: str
    item: str
    size: str
    prices: list[PriceCell]
    extra: dict[str, Any] = field(default_factory=dict)


@dataclass
class MatchStats:
    builder: str
    priced_cells: int = 0
    matched_cells: int = 0
    priced_rows: int = 0
    matched_rows: int = 0
    unmatched: list[str] = field(default_factory=list)
    addons_kept: int = 0
    traces: list[dict[str, Any]] = field(default_factory=list)

    def as_dict(self) -> dict[str, Any]:
        return {
            "builder": self.builder,
            "priced_cells": self.priced_cells,
            "matched_cells": self.matched_cells,
            "priced_rows": self.priced_rows,
            "matched_rows": self.matched_rows,
            "unmatched": self.unmatched[:40],
            "unmatched_count": len(self.unmatched),
            "addons_kept": self.addons_kept,
        }


def wholesale_decimal(value: Any) -> Decimal:
    """Turn a workbook number into Decimal after stripping binary float noise."""
    if value is None or value == "":
        raise ValueError("empty wholesale")
    if isinstance(value, Decimal):
        number = value
    elif isinstance(value, bool):
        raise ValueError(f"not a wholesale number: {value!r}")
    elif isinstance(value, int):
        number = Decimal(value)
    elif isinstance(value, float):
        cleaned = Decimal(format(value, ".10f")).quantize(
            Decimal("0.0000000001"), rounding=ROUND_HALF_UP
        )
        number = cleaned.normalize()
        if number == number.to_integral_value():
            number = number.to_integral_value()
    else:
        text = str(value).strip().replace(",", "").replace("$", "")
        number = Decimal(text)
    return number


def retail_once(value: Any) -> int:
    """Retail = ceil(wholesale × 2.7), once, whole dollars."""
    product = wholesale_decimal(value) * MULTIPLIER
    return int(product.to_integral_value(rounding=ROUND_CEILING))


def format_retail(value: Any) -> str:
    return f"${retail_once(value):,}"


def format_price_cell(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, str) and value.strip().upper() in {"N/A", "NA", "N / A"}:
        return "n/a"
    if isinstance(value, str) and not re.search(r"\d", value):
        return ""
    try:
        number = wholesale_decimal(value)
    except Exception:
        return ""
    if number <= 0:
        return ""
    return format_retail(number)


def _hidden_columns(ws: Worksheet) -> set[str]:
    hidden: set[str] = set()
    for letter, dim in ws.column_dimensions.items():
        if not dim.hidden:
            continue
        start = dim.min or column_index_from_string(letter)
        end = dim.max or start
        for col in range(start, end + 1):
            hidden.add(get_column_letter(col))
    return hidden


def _hidden_rows(ws: Worksheet) -> set[int]:
    return {idx for idx, dim in ws.row_dimensions.items() if dim.hidden}


def _visible(ws: Worksheet, row: int, col: int, hidden_cols: set[str], hidden_rows: set[int]) -> Any:
    if row in hidden_rows:
        return None
    letter = get_column_letter(col)
    if letter in hidden_cols:
        return None
    return ws.cell(row, col).value


def _print_area_cols(ws: Worksheet) -> tuple[int, int] | None:
    area = ws.print_area
    if not area:
        return None
    text = area.split("!")[-1].replace("$", "")
    match = re.search(r"([A-Z]+)\d+:([A-Z]+)\d+", text)
    if not match:
        return None
    return column_index_from_string(match.group(1)), column_index_from_string(match.group(2))


def _norm_text(value: Any) -> str:
    text = "" if value is None else str(value)
    text = text.replace("\u00a0", " ").replace("\n", " ")
    for src, dst in _FRACTIONS:
        text = text.replace(src, dst)
    text = text.replace('"', " ").replace("″", " ").replace("“", " ").replace("”", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _norm_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", _norm_text(value).casefold())


def _wp_item_key(value: Any) -> str:
    text = _norm_text(value).casefold()
    text = text.replace("butterfly leaf", "bf")
    text = text.replace("bf lf", "bf")
    text = text.replace("butterfly", "bf")
    text = re.sub(r"\bin\.?\b", " ", text)
    text = text.replace("leaves", "leaf")
    text = text.replace("solid top only", "solid top")
    if text.strip() == "solid":
        text = "solid top"
    return re.sub(r"[^a-z0-9]+", "", text)


def _norm_size(value: Any) -> str:
    text = _norm_text(value).casefold()
    text = text.replace("inches", " ").replace("inch", " ")
    text = re.sub(r"\bin\.?\b", " ", text)
    text = text.replace("high", " ").replace("round", " ")
    nums = re.findall(r"\d+(?:\s+\d/\d)?", text)
    compact = [re.sub(r"\s+", "", num) for num in nums]
    return "x".join(compact)


def _is_dollar_cell(value: Any) -> bool:
    return bool(_DOLLAR_CELL.match(str(value or "").strip()))


def _is_price_slot(value: Any) -> bool:
    text = str(value or "").strip()
    return _is_dollar_cell(text) or text.casefold() == "n/a"


def _price_cells_from_cols(
    ws: Worksheet,
    row: int,
    cols: list[int],
    hidden_cols: set[str],
    hidden_rows: set[int],
) -> list[PriceCell]:
    cells: list[PriceCell] = []
    for col in cols:
        raw = _visible(ws, row, col, hidden_cols, hidden_rows)
        letter = get_column_letter(col)
        wholesale = None
        retail = ""
        if isinstance(raw, (int, float)) and raw > 0:
            wholesale = wholesale_decimal(raw)
            retail = format_retail(raw)
        elif isinstance(raw, str) and raw.strip().upper() in {"N/A", "NA"}:
            retail = "n/a"
        cells.append(PriceCell(ws.title, f"{letter}{row}", wholesale, retail, raw))
    return cells


def _open_visible_sheet(path: Path, name: str) -> Worksheet:
    wb = load_workbook(path, data_only=True, read_only=False)
    ws = wb[name]
    if ws.sheet_state != "visible":
        raise ValueError(f"{path.name} sheet {name!r} is hidden")
    return ws


# ---------------------------------------------------------------------------
# Workbook readers
# ---------------------------------------------------------------------------


def _wp_item_label(value: Any) -> bool:
    text = _norm_text(value).upper()
    if not text:
        return False
    if text in {"SOLID TOP", "SOLID TOP ONLY", "SOLID"}:
        return True
    # Item labels start with a leaf count. Section names such as
    # HOMESTEAD SINGLE DROP LEAF also contain LEAF and must stay sections.
    return bool(re.match(r"^\d+\s*-\s*\d+", text) or text.startswith("BF ") or " BF LF" in text)


def _wp_section_key(value: Any) -> str:
    text = _norm_text(value).casefold()
    text = re.sub(r"\bin\.?\b", " ", text)
    return re.sub(r"[^a-z0-9]+", "", text)


def _wp_section_title(value: Any) -> str | None:
    if not isinstance(value, str):
        return None
    title = _norm_text(value)
    if not title or title.startswith("•") or title.startswith("*"):
        return None
    folded = title.upper()
    if folded in _WP_SKIP_TITLES or folded.startswith("NOTE"):
        return None
    if folded.startswith("TABLE") or folded.startswith("BENCH"):
        return None
    if _wp_item_label(title):
        return None
    if len(title) > 90:
        return None
    if "PRICE CHART" in folded or folded in {
        "CUSTOMIZING CHART",
        "FABRIC & LEATHER BENCH TOPS",
        "WOOD SPECIE UPCHARGES",
        "HEARTLAND FABRIC & LEATHER",
    }:
        return title
    # Product titles are short names. McCOY is mixed case in the workbook.
    if re.search(r"[A-Za-z]{3,}", title) and not re.search(r"\d{3,}", title):
        if title.endswith(".") or "price list" in folded or "thank" in folded:
            return None
        return title
    return None


def load_west_point_rows(path: Path) -> tuple[list[SourceRow], dict[str, Any]]:
    ws = _open_visible_sheet(path, "Finished & Unfinished Prices")
    hidden_cols = _hidden_columns(ws)
    hidden_rows = _hidden_rows(ws)
    rows: list[SourceRow] = []
    fabric: list[SourceRow] = []
    section = ""
    item = ""
    addons: dict[str, PriceCell] = {}
    in_fabric = False
    for r in range(1, ws.max_row + 1):
        if r in hidden_rows:
            continue
        a = _visible(ws, r, 1, hidden_cols, hidden_rows)
        c = _visible(ws, r, 3, hidden_cols, hidden_rows)
        title = _wp_section_title(a)
        if title:
            section = title
            item = ""
            in_fabric = "FABRIC" in title.upper() or title.upper().startswith("HEARTLAND FABRIC")
            if "PRICE CHART" in title.upper():
                section = title
        if isinstance(a, str) and a.strip() and not title:
            label = _norm_text(a)
            if label and not label.upper().startswith("TABLE") and "FINISHED CAT" not in label.upper():
                if c not in (None, "") or any(
                    isinstance(_visible(ws, r, col, hidden_cols, hidden_rows), (int, float))
                    for col in (14, 15, 16)
                ):
                    item = label
        if in_fabric and c not in (None, ""):
            # E and G are hidden on this sheet. The same fabric dollars sit in
            # visible H (standard), F (genuine), and M (premium).
            fabric_cols = (("H", 8), ("N", 14), ("Q", 17))
            raws = [_visible(ws, r, col, hidden_cols, hidden_rows) for _letter, col in fabric_cols]
            if all(isinstance(x, (int, float)) and x > 0 for x in raws):
                cells = []
                for (letter, col), raw in zip(fabric_cols, raws):
                    cells.append(
                        PriceCell(
                            sheet=ws.title,
                            cell=f"{letter}{r}",
                            wholesale=wholesale_decimal(raw),
                            retail=format_retail(raw),
                            raw=raw,
                        )
                    )
                fabric.append(SourceRow(ws.title, r, "Fabric and leather bench tops", item or "SOLID TOP ONLY", str(c), cells))
            continue
        prices = _price_cells_from_cols(ws, r, [14, 15, 16], hidden_cols, hidden_rows)
        if c not in (None, "") and any(p.wholesale is not None for p in prices):
            if section.upper().startswith("WOOD SPECIE"):
                continue
            extra = {}
            section_u = section.upper()
            if section_u in _WP_CHERRY_ONLY:
                extra["price_columns"] = "O"
            elif sum(1 for p in prices if p.wholesale is not None) == 1:
                extra["price_columns"] = "N"
            rows.append(SourceRow(ws.title, r, section, item, str(c), prices, extra=extra))
        for col in range(17, 40):
            raw = _visible(ws, r, col, hidden_cols, hidden_rows)
            if raw == 120 or raw == 120.0:
                addons["pub_bar"] = PriceCell(
                    ws.title, f"{get_column_letter(col)}{r}", Decimal(120), format_retail(120), raw
                )
    a87 = _visible(ws, 87, 1, hidden_cols, hidden_rows)
    if isinstance(a87, str) and "$75" in a87:
        addons["custom_min"] = PriceCell(ws.title, "A87", Decimal(75), format_retail(75), a87)
    return rows, {"fabric": fabric, "addons": addons}


def _hickory_price_cols(ws: Worksheet, hidden_cols: set[str], hidden_rows: set[int]) -> list[int]:
    area = _print_area_cols(ws)
    start, end = (1, ws.max_column) if area is None else area
    oak_col = None
    for r in range(1, min(ws.max_row, 8) + 1):
        if r in hidden_rows:
            continue
        for col in range(start, end + 1):
            raw = _visible(ws, r, col, hidden_cols, hidden_rows)
            if isinstance(raw, str) and raw.strip().upper() == "OAK":
                oak_col = col
                break
        if oak_col:
            break
    if oak_col is None:
        oak_col = 4
    cols = []
    for col in range(oak_col, end + 1):
        letter = get_column_letter(col)
        if letter in hidden_cols:
            continue
        cols.append(col)
    # Keep the species block; drop a trailing empty print-area column.
    while cols and all(
        _visible(ws, r, cols[-1], hidden_cols, hidden_rows) in (None, "", 0, 0.0)
        for r in range(1, ws.max_row + 1)
        if r not in hidden_rows
    ):
        cols.pop()
    return cols or [4, 5, 6, 7]


def load_hickory_rows(path: Path) -> tuple[list[SourceRow], dict[str, PriceCell]]:
    wb = load_workbook(path, data_only=True)
    rows: list[SourceRow] = []
    for index in range(2, 17):
        ws = wb[f"Page {index}"]
        if ws.sheet_state != "visible":
            continue
        hidden_cols = _hidden_columns(ws)
        hidden_rows = _hidden_rows(ws)
        price_cols = _hickory_price_cols(ws, hidden_cols, hidden_rows)
        section = ""
        for r in range(1, ws.max_row + 1):
            if r in hidden_rows:
                continue
            a = _visible(ws, r, 1, hidden_cols, hidden_rows)
            prices = _price_cells_from_cols(ws, r, price_cols, hidden_cols, hidden_rows)
            numeric = [p for p in prices if p.wholesale is not None]
            if isinstance(a, str) and a.strip() and not numeric:
                section = a.strip()
                continue
            if not numeric or not a:
                continue
            rows.append(SourceRow(ws.title, r, section, str(a).strip(), "", prices))
    addons: dict[str, PriceCell] = {}
    page1 = wb["Page 1"]
    hidden_cols = _hidden_columns(page1)
    hidden_rows = _hidden_rows(page1)
    wanted = {
        "fabric": (Decimal(30), re.compile(r"fabric seat", re.I)),
        "leather": (Decimal(50), re.compile(r"leather seat", re.I)),
        "rockers": (Decimal(40), re.compile(r"rockers", re.I)),
    }
    for r in range(1, page1.max_row + 1):
        raw = _visible(page1, r, 1, hidden_cols, hidden_rows)
        if not isinstance(raw, str):
            continue
        for key, (amount, pattern) in wanted.items():
            if pattern.search(raw) and f"${int(amount)}" in raw.replace(".00", ""):
                addons[key] = PriceCell("Page 1", f"A{r}", amount, format_retail(amount), raw)
    return rows, addons


def load_weavers_rows(path: Path) -> tuple[list[SourceRow], list[SourceRow], dict[str, PriceCell]]:
    wb = load_workbook(path, data_only=True)
    catalog: list[SourceRow] = []
    for sheet_name in ("Tables & Stands", "Dining & Bedroom"):
        ws = wb[sheet_name]
        hidden_cols = _hidden_columns(ws)
        hidden_rows = _hidden_rows(ws)
        section = ""
        for r in range(1, ws.max_row + 1):
            if r in hidden_rows:
                continue
            a = _visible(ws, r, 1, hidden_cols, hidden_rows)
            b = _visible(ws, r, 2, hidden_cols, hidden_rows)
            c = _visible(ws, r, 3, hidden_cols, hidden_rows)
            prices = _price_cells_from_cols(ws, r, [10, 11, 12, 13], hidden_cols, hidden_rows)
            if isinstance(a, str) and a.strip() and not any(p.wholesale is not None or p.retail == "n/a" for p in prices):
                if len(a.strip()) < 80 and "\n" not in a:
                    section = a.strip()
            if a and any(p.wholesale is not None or p.retail == "n/a" for p in prices):
                size = " ".join(str(x) for x in (b, c) if x not in (None, ""))
                catalog.append(
                    SourceRow(
                        sheet_name,
                        r,
                        section,
                        str(a).strip(),
                        size,
                        prices,
                        extra={"name": b, "dim": c if c not in (None, "") else b},
                    )
                )
        if sheet_name == "Tables & Stands":
            c629 = _visible(ws, 629, 3, hidden_cols, hidden_rows)
            l630 = _visible(ws, 630, 12, hidden_cols, hidden_rows)
            m630 = _visible(ws, 630, 13, hidden_cols, hidden_rows)
            catalog.append(
                SourceRow(
                    sheet_name,
                    629,
                    "Madison Mission Style",
                    "50-S",
                    str(c629 or ""),
                    [
                        PriceCell(sheet_name, "C629", Decimal(89), format_retail(89), c629),
                        PriceCell(sheet_name, "C629", Decimal(89), format_retail(89), c629),
                        PriceCell(sheet_name, "L630", wholesale_decimal(l630), format_retail(l630), l630),
                        PriceCell(sheet_name, "M630", wholesale_decimal(m630), format_retail(m630), m630),
                    ],
                    extra={"special": "50-S", "name": "Sofa Server", "dim": "Oak, Brown Maple, Rustic Cherry, Sap Cherry, Rustic Hickory"},
                )
            )
    quick: list[SourceRow] = []
    ws = wb["Quick Ship"]
    hidden_cols = _hidden_columns(ws)
    hidden_rows = _hidden_rows(ws)
    section = ""
    pending_set_section = ""
    for r in range(1, ws.max_row + 1):
        if r in hidden_rows:
            continue
        a = _visible(ws, r, 1, hidden_cols, hidden_rows)
        b = _visible(ws, r, 2, hidden_cols, hidden_rows)
        f = _visible(ws, r, 6, hidden_cols, hidden_rows)
        j = _visible(ws, r, 10, hidden_cols, hidden_rows)
        k = _visible(ws, r, 11, hidden_cols, hidden_rows)
        if isinstance(a, str) and "Style" in a:
            section = a.strip()
            pending_set_section = section
        if a and isinstance(f, (int, float)) and f > 0:
            quick.append(
                SourceRow(
                    "Quick Ship",
                    r,
                    section,
                    str(a).strip(),
                    str(b or ""),
                    [PriceCell("Quick Ship", f"F{r}", wholesale_decimal(f), format_retail(f), f)],
                    extra={"kind": "single"},
                )
            )
        elif (not a) and isinstance(b, str) and "set" in b.casefold() and isinstance(f, (int, float)) and f > 0:
            quick.append(
                SourceRow(
                    "Quick Ship",
                    r,
                    pending_set_section or section,
                    "4 piece Set",
                    "",
                    [PriceCell("Quick Ship", f"F{r}", wholesale_decimal(f), format_retail(f), f)],
                    extra={"kind": "single"},
                )
            )
        qrs = [_visible(ws, r, col, hidden_cols, hidden_rows) for col in (17, 18, 19)]
        if j and any(
            (isinstance(x, (int, float)) and x > 0) or (isinstance(x, str) and x.strip().upper() in {"N/A", "NA"})
            for x in qrs
        ):
            cells = []
            for col, raw in zip((17, 18, 19), qrs):
                letter = get_column_letter(col)
                wholesale = wholesale_decimal(raw) if isinstance(raw, (int, float)) and raw > 0 else None
                if isinstance(raw, (int, float)) and raw > 0:
                    retail = format_retail(raw)
                else:
                    # Missing Quick Ship chair prices stay in their species column as n/a.
                    retail = "n/a"
                cells.append(PriceCell("Quick Ship", f"{letter}{r}", wholesale, retail, raw))
            quick.append(
                SourceRow(
                    "Quick Ship",
                    r,
                    section,
                    str(j).strip(),
                    str(k or ""),
                    cells,
                    extra={"kind": "triple"},
                )
            )
    addons: dict[str, PriceCell] = {}
    tables = wb["Tables & Stands"]
    hidden_cols = _hidden_columns(tables)
    hidden_rows = _hidden_rows(tables)
    a375 = _visible(tables, 375, 1, hidden_cols, hidden_rows)
    if isinstance(a375, str) and "$100" in a375:
        addons["doors_bottom"] = PriceCell("Tables & Stands", "A375", Decimal(100), format_retail(100), a375)
    dining = wb["Dining & Bedroom"]
    hidden_cols = _hidden_columns(dining)
    hidden_rows = _hidden_rows(dining)
    a1437 = _visible(dining, 1437, 1, hidden_cols, hidden_rows)
    if isinstance(a1437, str) and "$130" in a1437:
        addons["leather"] = PriceCell("Dining & Bedroom", "A1437", Decimal(130), format_retail(130), a1437)
    return catalog, quick, addons


# ---------------------------------------------------------------------------
# Row rewriting
# ---------------------------------------------------------------------------


def _clear_unmatched_prices(cells: list[Any]) -> list[Any]:
    out = []
    for cell in cells:
        if _is_dollar_cell(cell):
            out.append("")
        else:
            out.append(cell)
    return out


def _consume(index: dict[Any, deque], key: Any) -> SourceRow | None:
    bucket = index.get(key)
    if bucket:
        return bucket.popleft()
    return None


def _consume_record(indexes: list[dict[Any, deque]], keys: list[Any], used: set[int]) -> SourceRow | None:
    for key in keys:
        for index in indexes:
            bucket = index.get(key)
            if not bucket:
                continue
            kept: deque = deque()
            found = None
            while bucket:
                rec = bucket.popleft()
                if found is None and id(rec) not in used:
                    found = rec
                    used.add(id(rec))
                else:
                    kept.append(rec)
            bucket.extend(kept)
            if found is not None:
                return found
    return None


_NON_PRICE_HEADERS = {
    "item",
    "size",
    "self-store",
    "self store",
    "base",
    "also",
    "storage",
}


def _price_column_indexes(cells: list[Any], headers: list[Any] | None = None) -> list[int]:
    if headers:
        indexes = []
        for i, header in enumerate(headers):
            if i >= len(cells):
                break
            name = _norm_text(header).casefold()
            if not name or name in _NON_PRICE_HEADERS:
                continue
            indexes.append(i)
        if indexes:
            return indexes
    return [i for i, cell in enumerate(cells) if _is_price_slot(cell)]


def _column_retails(rec: SourceRow, headers: list[Any] | None, cells: list[Any]) -> list[str]:
    values = [p.retail for p in rec.prices]
    indexes = _price_column_indexes(cells, headers)
    if rec.extra.get("price_columns") == "O":
        cherry = values[1] if len(values) > 1 else (values[0] if values else "")
        indexes = _price_column_indexes(cells, headers)
        return [cherry] * max(len(indexes), 1)
    if rec.extra.get("price_columns") == "N":
        indexes = _price_column_indexes(cells, headers)
        oak = values[0] if values else ""
        return [oak] * max(len(indexes), 1)
    if len(indexes) == len(values):
        return values
    usable = [v for v in values if v]
    if len(indexes) == len(usable):
        return usable
    if len(indexes) == 1 and len(usable) == 1:
        return usable
    if len(usable) >= len(indexes):
        return usable[: len(indexes)]
    return values[: len(indexes)]


def _apply_retail(
    cells: list[Any],
    rec: SourceRow,
    headers: list[Any] | None = None,
) -> list[Any]:
    """Replace existing dollar cells only, keeping each price in its species column."""
    new_cells = list(cells)
    indexes = _price_column_indexes(new_cells, headers)
    chosen = _column_retails(rec, headers, new_cells)
    dollar_slots = [i for i in indexes if i < len(new_cells) and _is_dollar_cell(new_cells[i])]
    if len(chosen) == len(indexes):
        pairs = list(zip(indexes, chosen))
    elif len(chosen) == len(dollar_slots):
        pairs = list(zip(dollar_slots, chosen))
    else:
        usable = [v for v in chosen if v and v != "n/a"]
        pairs = list(zip(dollar_slots, usable))
    for slot, value in pairs:
        if slot >= len(new_cells):
            continue
        current = new_cells[slot]
        if _is_dollar_cell(current):
            new_cells[slot] = value if value and value != "n/a" else ""
        elif str(current).strip() == "" and value == "n/a":
            new_cells[slot] = "n/a"
    if len(chosen) == len(indexes):
        for slot, value in zip(indexes, chosen):
            if slot < len(new_cells) and str(new_cells[slot]).strip() == "" and value == "n/a":
                new_cells[slot] = "n/a"
    return new_cells


def _trace(stats: MatchStats, rec: SourceRow, cells: list[Any]) -> None:
    stats.traces.append(
        {
            "sheet": rec.sheet,
            "row": rec.row,
            "cells": [p.cell for p in rec.prices if p.retail],
            "retail": [c for c in cells if _is_dollar_cell(c) or str(c).strip().casefold() == "n/a"],
        }
    )


def _wp_chart_key(section: str) -> str:
    text = section.casefold()
    if "1 3/4" in text or "1-3/4" in text:
        return "chart-1.75"
    if "1 1/4" in text or "1-1/4" in text:
        return "chart-1.25"
    if "price chart" in text or "1 in" in text:
        return "chart-1"
    return _norm_key(section)


def _wp_live_label(item: str) -> str:
    text = _norm_text(item).upper().replace('"', " ")
    text = text.replace("BF LF", "BUTTERFLY LEAF").replace(" BF", " BUTTERFLY")
    if text.strip() in {"SOLID TOP", "SOLID TOP ONLY", "SOLID"}:
        return "Solid top"
    match = re.match(r"^(\d+)\s*-\s*(\d+)\s*(.*)$", text.strip())
    if not match:
        return _norm_text(item)
    kind = match.group(3).strip()
    kind_map = {
        "LEAF": "leaf",
        "LEAVES": "leaves",
        "BUTTERFLY LEAF": "butterfly leaf",
        "BUTTERFLY": "butterfly leaf",
        "": "leaves",
    }
    return f"{match.group(1)}-{match.group(2)} in. {kind_map.get(kind, kind.lower())}".strip()


def _wp_layout_section_key(section: str) -> str:
    if "price chart" in section.casefold():
        return _wp_chart_key(section)
    return _wp_section_key(section)


def _wp_source_section_key(section: str) -> str:
    if "PRICE CHART" in section.upper():
        return _wp_chart_key(section)
    return _wp_section_key(section)


def reprice_west_point(layout_pdf: Path, workbook: Path) -> tuple[list[ProcessedRow], MatchStats]:
    parsed, _stats = process_west_point_pdf(layout_pdf)
    source_rows, extras = load_west_point_rows(workbook)
    stats = MatchStats(WEST_POINT)
    by_section: dict[str, deque] = defaultdict(deque)
    for rec in source_rows:
        by_section[_wp_source_section_key(rec.section)].append(rec)
    fabric_by_size = {_norm_size(rec.size): rec for rec in extras["fabric"]}
    denver_bm = None
    for rec in source_rows:
        if rec.row == 1505 and rec.prices:
            denver_bm = rec.prices[0].wholesale
            break
    section = ""
    headers: list[Any] = []
    out: list[ProcessedRow] = []
    for row in parsed:
        if row.kind == RowKind.SECTION:
            section = str(row.cells[0])
            headers = []
            out.append(row)
            continue
        if row.kind != RowKind.WIDE:
            text = " ".join(str(c) for c in row.cells)
            if "$324" in text or "$203" in text:
                stats.addons_kept += 1
            if "plus a $" in text and "upcharge" in text and denver_bm is not None and extras["fabric"]:
                premium = extras["fabric"][0].prices[2].wholesale
                bench = format_retail(denver_bm)
                up = format_retail(premium)
                total = f"${retail_once(denver_bm) + retail_once(premium):,}"
                text = (
                    "Example: a 12 1/2 x 48 in. Denver bench in brown maple with "
                    f"Revolution fabric is {bench} plus a {up} upcharge, {total}."
                )
                out.append(ProcessedRow(RowKind.PROSE, [text]))
                continue
            out.append(row)
            continue
        cells = list(row.cells)
        if cells and str(cells[0]) in {"Item", "Size"}:
            headers = list(cells)
            out.append(row)
            continue
        note_blob = " ".join(str(c) for c in cells)
        if "**Note" in note_blob or note_blob.strip().startswith("**Note"):
            # The layout parser parked a Mansfield note across price columns.
            # Keep the note, and do not leave the leaked dollar amount.
            out.append(
                ProcessedRow(
                    RowKind.PROSE,
                    [
                        "**Note; these self-store notes are correct. "
                        "The 2026 catalog has incorrect self-store notes**"
                    ],
                )
            )
            continue
        if not any(_is_dollar_cell(c) for c in cells):
            out.append(row)
            continue
        stats.priced_rows += 1
        dollar_count = sum(1 for c in cells if _is_dollar_cell(c))
        stats.priced_cells += dollar_count
        if section == "Fabric and leather bench tops":
            rec = fabric_by_size.get(_norm_size(cells[0]))
            if rec is None:
                stats.unmatched.append(f"fabric {cells[0]}")
                out.append(ProcessedRow(row.kind, _clear_unmatched_prices(cells)))
                continue
            new_cells = _apply_retail(cells, rec, headers)
            stats.matched_rows += 1
            stats.matched_cells += dollar_count
            _trace(stats, rec, new_cells)
            out.append(ProcessedRow(row.kind, new_cells))
            continue
        size_key = _norm_size(cells[1] if len(cells) > 1 else "")
        bucket = by_section.get(_wp_layout_section_key(section))
        rec = None
        if bucket:
            candidate = bucket[0]
            if _norm_size(candidate.size) == size_key:
                rec = bucket.popleft()
        if rec is None:
            stats.unmatched.append(f"{section} | {cells[0]} | {cells[1] if len(cells) > 1 else ''}")
            out.append(ProcessedRow(row.kind, _clear_unmatched_prices(cells)))
            continue
        new_cells = _apply_retail(cells, rec, headers)
        if new_cells:
            new_cells[0] = _wp_live_label(rec.item)
        stats.matched_rows += 1
        stats.matched_cells += dollar_count
        _trace(stats, rec, new_cells)
        out.append(ProcessedRow(row.kind, new_cells))
    return out, stats


def reprice_hickory(layout_pdf: Path, workbook: Path) -> tuple[list[ProcessedRow], MatchStats]:
    parsed, _stats = process_batch2(layout_pdf, "hickory")
    source_rows, addons = load_hickory_rows(workbook)
    stats = MatchStats(HICKORY)
    by_item: dict[str, deque] = defaultdict(deque)
    ordered = deque(source_rows)
    for rec in source_rows:
        by_item[_norm_key(rec.item)].append(rec)
    out: list[ProcessedRow] = []
    for row in parsed:
        text = " ".join(str(c) for c in row.cells)
        if "$81" in text or "$135" in text or "$108" in text:
            stats.addons_kept += 1
        if row.kind != RowKind.WIDE or not any(_is_dollar_cell(c) for c in row.cells):
            out.append(row)
            continue
        cells = list(row.cells)
        stats.priced_rows += 1
        price_slots = [i for i, c in enumerate(cells) if _is_dollar_cell(c)]
        stats.priced_cells += len(price_slots)
        rec = _consume(by_item, _norm_key(cells[0]))
        if rec is None and ordered:
            # Same-order fallback when a workbook label lost a space or a word.
            candidate = ordered[0]
            if _norm_key(candidate.item)[:8] == _norm_key(cells[0])[:8]:
                rec = ordered.popleft()
                bucket = by_item.get(_norm_key(candidate.item))
                if bucket and bucket[0] is candidate:
                    bucket.popleft()
        elif rec is not None and ordered and ordered[0] is rec:
            ordered.popleft()
        elif rec is not None:
            try:
                ordered.remove(rec)
            except ValueError:
                pass
        if rec is None:
            stats.unmatched.append(str(cells[0]))
            out.append(ProcessedRow(row.kind, _clear_unmatched_prices(cells)))
            continue
        new_cells = _apply_retail(cells, rec)
        stats.matched_rows += 1
        stats.matched_cells += len(price_slots)
        _trace(stats, rec, new_cells)
        out.append(ProcessedRow(row.kind, new_cells))
    for key in ("fabric", "leather", "rockers"):
        if key not in addons:
            stats.unmatched.append(f"missing add-on {key}")
    return out, stats


def _weavers_leaf_code(item: str, size: str) -> str:
    item_u = item.upper()
    size_u = size.upper()
    if re.search(r"\b2D\b", item_u) or "DROPS" in item_u:
        return "2D"
    chairish = bool(re.search(r"\b(SC|AC|SDC|ADC|SB|AB|SW)\b", item_u))
    if not chairish and (
        "SOLID TOP" in item_u
        or (re.search(r"\bST\b", item_u) and "LEAF" not in item_u and "LEAVES" not in item_u)
    ):
        return "ST"
    if re.search(r"\bIL\b", item_u) or re.search(r"\b1L\b", item_u):
        return "1L"
    match = re.search(r"\b([1-4])\b", size_u)
    if "LEAF" in item_u or "LEAVES" in item_u:
        if match:
            n = match.group(1)
            return "1L" if n == "1" else f"{n}L"
        if re.search(r"\b2\b", size_u):
            return "2L"
    return ""


def _weavers_sku_key(sku: str) -> str:
    text = _norm_text(sku).upper()
    text = text.replace("”", " ").replace('"', " ").replace("″", " ")
    text = re.sub(r"\bIL\b", "1L", text)
    text = re.sub(r"\bRD\b", "RD", text)
    return _norm_key(text)


def _weavers_parsed_keys(item: str, size: str) -> list[str]:
    text = _norm_text(item)
    size_text = _norm_text(size)
    keys: list[str] = []

    def add(value: str) -> None:
        key = _weavers_sku_key(value)
        if key and key not in keys:
            keys.append(key)

    if "4 piece set" in text.casefold():
        add("4 piece set")
        return keys

    style = re.match(r"^(\d+-[A-Z0-9]+)\b", text, re.I)
    if style:
        sku = style.group(1).upper()
        size_code = re.match(r"^(\d{2,4})\b", size_text)
        if size_code:
            add(f"{sku} {size_code.group(1)}")
            add(f"{sku}{size_code.group(1)}")
        add(sku)
        return keys

    bedroom = re.match(
        r"^(HHDR|HVDR|HHCH|HVCH|HHNS|HVNS|HHMR|HVMR|HHKB|HVKB|HHQB|HVQB|HHFB|HVFB|HHTB|HVTB|HHB|HHS)\b",
        text,
        re.I,
    )
    if bedroom:
        add(bedroom.group(1) + "|" + _norm_size(size_text))
        add(bedroom.group(1))
        return keys

    leaf = _weavers_leaf_code(text, size_text)
    glued = re.match(r"^(\d+)\s*[xX]\s*(\d+)(1L|IL)\s+([A-Z]{1,4})\b", text, re.I)
    if glued:
        add(f"{glued.group(4)} {glued.group(1)}x{glued.group(2)} 1L")
        add(f"{glued.group(4)} {glued.group(1)}x{glued.group(2)}1L")
        return keys
    rect = re.match(r"^(\d+)\s*[xX]\s*(\d+)\s+([A-Z]{1,4})\b", text, re.I)
    if rect and leaf:
        add(f"{rect.group(3)} {rect.group(1)}x{rect.group(2)} {leaf}")
        return keys
    bench = re.match(r"^(\d+)\s*[xX]\s*(\d+)\s+(BF B|HV B|HHB|RLB|STB|SSDB)\b", text, re.I)
    if bench:
        add(f"{bench.group(3)} {bench.group(1)}x{bench.group(2)}")
        return keys
    island = re.match(r"^(\d+x\d+x\d+)\s+(MBI|MBS|TY)\b", text, re.I)
    if island:
        kind = island.group(2).upper()
        if kind == "TY":
            ty = re.search(r"\b(I|SWS|S)\b", text, re.I)
            add(f"TY {ty.group(1) if ty else 'I'} {island.group(1)} H")
        else:
            add(f"{kind} {island.group(1)} H")
        return keys
    if "SSD" in text.upper() and re.search(r"server|hutch", text, re.I):
        add("ssd" + _norm_size(text))
        return keys

    arlington = re.match(r"^(\d+)\s+AR\s+(ST|IL|1L|2L|Leaf|Leaves)\b", text, re.I)
    if arlington:
        nums = re.findall(r"\d+", size_text)
        length = ""
        if len(nums) >= 2:
            length = nums[-1] if nums[-1] not in {"1", "2", "3", "4"} else nums[-2]
        code = leaf or ("1L" if arlington.group(2).upper() in {"IL", "1L", "LEAF"} else arlington.group(2).upper())
        if arlington.group(2).upper() == "ST":
            code = "ST"
        add(f"AR {arlington.group(1)} x {length} {code}")
        return keys

    rnd = re.match(
        r"^(\d+)\s*(?:in\.)?\s*(?:Rd)?\s+([A-Z]{1,4})(?:\s+SQ)?\b",
        text,
        re.I,
    )
    if rnd and (leaf or "RD" in size_text.upper() or "ROUND" in text.upper() or "SQ" in text.upper()):
        shape = "SQ" if "SQ" in text.upper() or "SQUARE" in text.upper() else "RD"
        code = leaf or "ST"
        add(f"{rnd.group(2)} {rnd.group(1)} {shape} {code}")
        add(f"{rnd.group(2)} {rnd.group(1)}{shape} {code}")
        return keys

    tyron = re.match(r"^(\d+x\d+x\d+)\s+TY\s+(I|S|SWS)\b", text, re.I)
    if tyron:
        add(f"TY {tyron.group(2)} {tyron.group(1)} H")
        return keys

    chair = re.match(
        r"^(?:(\d+)\s+)?(SSD\s+[A-Z]{2}|[A-Z]{2,4}|HHAC|HHADC|CD-AC)\s+"
        r"(?:(SW)\s+)?(?:(C)\s+)?(?:(WB|MB)\s+)?"
        r"(SC|AC|SDC|ADC|SB|AB|SW SB|SW AB|DC|SW C WB|SW C MB)?",
        text,
        re.I,
    )
    # Prefer an explicit chair rewrite over the loose pattern above.
    harvest = re.match(
        r"^(?:(\d+)\s+)?(?:(2S|3S|5S|55|BT)\s+HV|HV\s+(BT)|(55|2S|3S|5S)\s+HV)\s+"
        r"(SC|AC|SDC|ADC|SB|AB|SW SB|SW AB)\b",
        text,
        re.I,
    )
    bow = re.match(
        r"^(?:(\d+)\s+)?HV\s+BT\s+(SC|AC|SDC|ADC|SB|AB|SW SB|SW AB)\b",
        text,
        re.I,
    )
    slat_chair = re.match(
        r"^(?:(\d+)\s+)?(2S|3S|5S|55)\s+HV\s+(SC|AC|SDC|ADC|SB|AB|SW SB|SW AB)\b",
        text,
        re.I,
    )
    if bow or slat_chair:
        if bow:
            slat = "BT"
            height = bow.group(1) or ""
            kind = re.sub(r"\s+", " ", bow.group(2).upper())
        else:
            slat = slat_chair.group(2).upper()
            if slat == "55":
                slat = "5S"
            height = slat_chair.group(1) or ""
            kind = re.sub(r"\s+", " ", slat_chair.group(3).upper())
        nums = re.findall(r"\d+", size_text)
        if not height and kind in {"SB", "AB", "SW SB", "SW AB"} and nums:
            height = next((n for n in nums if n in {"24", "30"}), "")
        if slat == "BT":
            add(f"HV BT {height} {kind}".replace("  ", " "))
        elif height:
            add(f"HV {slat} {height} {kind}")
            add(f"HV {slat.replace('5S', '55')} {height} {kind}")
        else:
            add(f"HV {slat} {kind}")
            add(f"HV {'55' if slat == '5S' else slat} {kind}")
        return keys

    chair_bits = text.upper()
    height = ""
    lead = re.match(r"^(\d+)\s+", chair_bits)
    if lead and re.search(r"\b(SB|AB|SW|AC|BARCHAIR|BARSTOOL|CHAIR)\b", chair_bits):
        height = lead.group(1)
        chair_bits = chair_bits[lead.end() :]
    chair_bits = re.sub(
        r"\b(SIDE|ARM|DESK|DESKCHAIR|BARCHAIR|BARSTOOL|SWIVEL|CHAIR|WOOD|METAL|BASE|ECONOMY|LIMA|LAKEVILLE|BOW|TOP|SLAT)\b",
        " ",
        chair_bits,
    )
    chair_bits = re.sub(r"\bSW\b(?=\s+SW\b)", " ", chair_bits)
    chair_bits = re.sub(r"\s+", " ", chair_bits).strip()
    # "24 MT SW SB SW Side" leaves a trailing SW after the kind.
    chair_bits = re.sub(r"\s+SW$", "", chair_bits)
    if height and re.search(r"\b(SB|AB|SW|AC)\b", chair_bits):
        # Workbook puts the height after the series: AR 24 SB, DC 24 SW C WB.
        parts = chair_bits.split()
        if parts and parts[0] in {"DC", "RN", "CD"}:
            add(" ".join([parts[0], height, *parts[1:]]))
        elif len(parts) >= 2 and parts[0] == "SSD":
            add(" ".join([parts[0], parts[1], height, *parts[2:]]))
        elif parts:
            add(" ".join([parts[0], height, *parts[1:]]))
    if chair_bits:
        add(chair_bits)
    add(text.split(" ")[0])
    return keys


def _weavers_parsed_key(item: str, size: str) -> str:
    keys = _weavers_parsed_keys(item, size)
    return keys[0] if keys else ""


def _weavers_source_keys(rec: SourceRow) -> list[str]:
    sku = _norm_text(rec.item)
    keys: list[str] = []

    def add(value: str) -> None:
        if value and value not in keys:
            keys.append(value)

    if rec.extra.get("special") == "50-S" or sku.upper() == "50-S":
        add("50s")
        return keys
    if sku.casefold().startswith("4 piece"):
        add("4pieceset")
        return keys
    if re.match(r"^(HHDR|HVDR|HHCH|HVCH|HHNS|HVNS|HHMR|HVMR|HHKB|HVKB|HHQB|HVQB|HHFB|HVFB|HHTB|HVTB)\b", sku, re.I):
        add(_weavers_sku_key(sku.split()[0]) + "|" + _norm_size(rec.size or rec.extra.get("dim") or ""))
        add(_weavers_sku_key(sku.split()[0]) + "|" + _norm_size(str(rec.extra.get("name") or "")))
    add(_weavers_sku_key(sku))
    if re.search(r"\bIL\b", sku, re.I):
        add(_weavers_sku_key(re.sub(r"\bIL\b", "1L", sku, flags=re.I)))
    if sku.upper().startswith("SSD ") and re.search(r"\d", sku):
        add("ssd" + _norm_size(sku))
    if re.search(r"\b55\b", sku):
        add(_weavers_sku_key(re.sub(r"\b55\b", "5S", sku)))
    return keys


def _weavers_source_key(rec: SourceRow) -> str:
    keys = _weavers_source_keys(rec)
    return keys[0] if keys else ""


def _weavers_leak_row(row: ProcessedRow) -> str | None:
    text = " ".join(str(c) for c in row.cells)
    if row.kind == RowKind.PROSE and re.search(r"\b(50-S|59-C|59-D)\b", text):
        return text
    if row.kind == RowKind.WIDE:
        blob = " ".join(str(c) for c in row.cells)
        if re.search(r"\b(51-D|51-N)\b", blob) and (
            not any(_is_dollar_cell(c) for c in row.cells[:2]) or re.search(r"\b\d{3}\b", str(row.cells[1] if len(row.cells) > 1 else ""))
        ):
            return blob
    return None


def _weavers_size_text(rec: SourceRow) -> str:
    dim = _norm_text(rec.extra.get("dim") or rec.size or "")
    dim = dim.replace('"', " ").replace("″", " ")
    dim = re.sub(r"(\d+(?:\.\d+)?)\s*H\b", r"\1 in. high", dim, flags=re.I)
    dim = re.sub(r"(\d+(?:\s+\d/\d+)?)\s*wide\b", r"\1 in. wide", dim, flags=re.I)
    dim = re.sub(r"\s+", " ", dim).strip()
    dim = re.sub(r"\s+", " ", dim).strip()
    dim = dim.replace("24.5H", "24.5 in. high")
    return dim


def _weavers_rebuilt_row(rec: SourceRow) -> ProcessedRow:
    retail_values = [p.retail for p in rec.prices if p.retail]
    if rec.item == "50-S" or rec.extra.get("special") == "50-S":
        return ProcessedRow(
            RowKind.WIDE,
            [
                "50-S Sofa Server",
                "Oak, Brown Maple, Rustic Cherry, Sap Cherry, Rustic Hickory",
                *retail_values,
            ],
        )
    name = str(rec.extra.get("name") or "")
    dim = _weavers_size_text(rec)
    item = f"{rec.item} {name}".strip()
    if rec.item.upper().startswith("HVMR") or str(rec.extra.get("dim") or "").strip().casefold() == "mirror":
        item = "HVMR Mirror"
        size_src = str(rec.extra.get("name") or rec.size)
        dim = _weavers_size_text(
            SourceRow(
                rec.sheet,
                rec.row,
                rec.section,
                rec.item,
                size_src,
                rec.prices,
                {**rec.extra, "dim": size_src},
            )
        )
    if rec.item in {"59-C", "59-D"}:
        return ProcessedRow(RowKind.WIDE, [item, dim, retail_values[-1] if retail_values else ""])
    return ProcessedRow(RowKind.WIDE, [item, dim, *retail_values])


def reprice_weavers(layout_pdf: Path, workbook: Path) -> tuple[list[ProcessedRow], MatchStats]:
    parsed, _stats = process_batch3(layout_pdf, "weavers")
    catalog, quick, addons = load_weavers_rows(workbook)
    stats = MatchStats(WEAVERS)
    catalog_index: dict[str, deque] = defaultdict(deque)
    catalog_sku_size: dict[tuple[str, str], deque] = defaultdict(deque)
    for rec in catalog:
        for key in _weavers_source_keys(rec):
            catalog_index[key].append(rec)
        catalog_sku_size[(_norm_key(rec.item.split()[0]), _norm_size(rec.size))].append(rec)
    quick_single: dict[tuple[str, str], deque] = defaultdict(deque)
    quick_triple: dict[str, deque] = defaultdict(deque)
    for rec in quick:
        if rec.extra.get("kind") == "single":
            quick_single[(_norm_key(rec.section), _norm_key(rec.item))].append(rec)
        else:
            for key in _weavers_source_keys(rec):
                quick_triple[key].append(rec)
            quick_triple[_norm_key(rec.item)].append(rec)

    section = ""
    headers: list[Any] = []
    in_quick = False
    seen_hutton_bedroom = False
    used_catalog: set[int] = set()
    used_quick: set[int] = set()
    out: list[ProcessedRow] = []
    skip_next_species_fragment = False
    for row in parsed:
        if row.kind == RowKind.SECTION:
            section = str(row.cells[0])
            headers = []
            if seen_hutton_bedroom:
                in_quick = True
            if section == "Hutton Hills Bedroom":
                seen_hutton_bedroom = True
                in_quick = False
            out.append(row)
            continue
        if row.kind == RowKind.WIDE and row.cells and str(row.cells[0]) == "Item":
            headers = list(row.cells)
            out.append(row)
            continue
        text = " ".join(str(c) for c in row.cells)
        if "$270" in text or "$351" in text:
            stats.addons_kept += 1
        if skip_next_species_fragment and row.kind == RowKind.PROSE and re.fullmatch(r"Oak, Br\. Maple", text.strip()):
            skip_next_species_fragment = False
            continue
        if row.kind == RowKind.PROSE and text.strip() == "Oak, Br. Maple":
            # Species fragment that belongs to the 50-S leak row.
            skip_next_species_fragment = False
            continue

        leak = _weavers_leak_row(row)
        if leak is not None:
            stats.priced_rows += 1
            sku_match = re.search(r"\b(\d+-[A-Z0-9]+)\b", leak)
            sku = sku_match.group(1) if sku_match else ""
            rec = None
            if sku == "50-S":
                rec = next((item for item in catalog if item.extra.get("special") == "50-S"), None)
            elif sku:
                rec = _consume_record([catalog_index], [_weavers_sku_key(sku), _norm_key(sku)], used_catalog)
            if rec is None:
                stats.unmatched.append(f"leak {leak}")
                stats.priced_cells += 1
                out.append(ProcessedRow(RowKind.PROSE, [re.sub(r"\b\d{2,4}\b", "", leak).strip()]))
                continue
            rebuilt = _weavers_rebuilt_row(rec)
            retail_values = [c for c in rebuilt.cells if _is_dollar_cell(c)]
            stats.priced_cells += len(retail_values)
            stats.matched_rows += 1
            stats.matched_cells += len(retail_values)
            _trace(stats, rec, rebuilt.cells)
            out.append(rebuilt)
            continue

        if row.kind != RowKind.WIDE or not any(_is_price_slot(c) for c in row.cells):
            out.append(row)
            continue

        cells = list(row.cells)
        stats.priced_rows += 1
        price_slots = [i for i, c in enumerate(cells) if _is_price_slot(c)]
        stats.priced_cells += sum(1 for i in price_slots if _is_dollar_cell(cells[i]))
        item = str(cells[0])
        size = str(cells[1]) if len(cells) > 1 else ""
        rec = None
        if in_quick:
            if sum(1 for c in cells if _is_dollar_cell(c) or str(c).strip().casefold() == "n/a") <= 1 or "4 piece set" in item.casefold():
                key_item = "4 piece Set" if "4 piece set" in item.casefold() else item.split(" ")[0]
                rec = _consume_record(
                    [quick_single],
                    [(_norm_key(section), _norm_key(key_item))],
                    used_quick,
                )
            if rec is None:
                rec = _consume_record([quick_triple], _weavers_parsed_keys(item, size), used_quick)
                if rec is None:
                    rec = _consume_record(
                        [quick_triple],
                        [_norm_key(item.split(" Solid")[0].split(" Leaf")[0].split(" slat")[0])],
                        used_quick,
                    )
        else:
            rec = _consume_record([catalog_index], _weavers_parsed_keys(item, size), used_catalog)
            if rec is None:
                sku = item.split()[0] if item else ""
                rec = _consume_record(
                    [catalog_sku_size],
                    [(_norm_key(sku), _norm_size(size))],
                    used_catalog,
                )
        if rec is None:
            stats.unmatched.append(f"{section} | {item} | {size}")
            out.append(ProcessedRow(row.kind, _clear_unmatched_prices(cells)))
            continue
        new_cells = list(cells)
        if rec.item.upper().startswith("HVMR"):
            new_cells = _weavers_rebuilt_row(rec).cells
        else:
            if len(new_cells) > 1 and re.search(r"\bin\.|\bH\b", str(new_cells[1])):
                new_cells[1] = re.sub(r"(?:\s+\d{3})+$", "", str(new_cells[1])).strip()
            new_cells = _apply_retail(new_cells, rec, headers)
        stats.matched_rows += 1
        stats.matched_cells += sum(1 for c in new_cells if _is_dollar_cell(c))
        _trace(stats, rec, new_cells)
        out.append(ProcessedRow(row.kind, new_cells))
    for key in ("doors_bottom", "leather"):
        if key not in addons:
            stats.unmatched.append(f"missing add-on {key}")
    return out, stats


# ---------------------------------------------------------------------------
# Writers
# ---------------------------------------------------------------------------


def write_repriced_pdfs(
    input_dir: Path,
    output_dir: Path,
    *,
    updated: str = UPDATED,
    update_catalog: bool = True,
) -> dict[str, Any]:
    layout = input_dir / "layout-sources"
    reports: dict[str, Any] = {}

    wp_rows, wp_stats = reprice_west_point(
        layout / "west-point-2026.pdf",
        input_dir / "West_Point_2026_Wholesale_values_only.xlsx",
    )
    if wp_stats.unmatched:
        raise ValueError(f"West Point unmatched rows: {wp_stats.unmatched[:12]}")
    bad = west_point_forbidden(wp_rows)
    if bad:
        raise ValueError(f"West Point forbidden wording: {bad[:5]}")
    wp_pdf = output_dir / "West_Point_Woodworking.pdf"
    wp_pages = write_west_point_retail_pdf(wp_rows, wp_pdf, updated=updated)
    assert_pdfs_no_overlap([wp_pdf])
    assert_pdfs_quality([wp_pdf])
    reports[WEST_POINT] = {**wp_stats.as_dict(), "pages": wp_pages, "pdf": str(wp_pdf)}

    hl_rows, hl_stats = reprice_hickory(
        layout / "2026_HICKORY_LANE_RETAIL_PRICEBOOK.pdf",
        input_dir / "Hickory_Lane_2026_Wholesale_values_only.xlsx",
    )
    if hl_stats.unmatched:
        raise ValueError(f"Hickory Lane unmatched rows: {hl_stats.unmatched[:12]}")
    hl_pdf = output_dir / "Hickory_Lane_Woodworking.pdf"
    hl_pages = build_retail_pdf_processed(
        hl_rows,
        builder_name=HICKORY,
        updated=updated,
        output_path=hl_pdf,
        **batch2_kwargs(HICKORY),
    )
    assert_pdfs_no_overlap([hl_pdf])
    assert_pdfs_quality([hl_pdf])
    reports[HICKORY] = {**hl_stats.as_dict(), "pages": hl_pages, "pdf": str(hl_pdf)}

    wv_rows, wv_stats = reprice_weavers(
        layout / "2026_Weavers_custom_finishing_and_wholesale_06102026.pdf",
        input_dir / "Weavers_2026_June10_Wholesale_values_only.xlsx",
    )
    if wv_stats.unmatched:
        raise ValueError(f"Weavers unmatched rows: {wv_stats.unmatched[:12]}")
    wv_pdf = output_dir / "Weavers_Custom_Finishing.pdf"
    wv_pages = build_retail_pdf_processed(
        wv_rows,
        builder_name=WEAVERS,
        updated=updated,
        output_path=wv_pdf,
        **batch3_kwargs(WEAVERS),
    )
    assert_pdfs_no_overlap([wv_pdf])
    assert_pdfs_quality([wv_pdf])
    reports[WEAVERS] = {**wv_stats.as_dict(), "pages": wv_pages, "pdf": str(wv_pdf)}

    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name in (WEST_POINT, HICKORY, WEAVERS):
        if multipliers.get(name) != 2.7:
            raise ValueError(f"{name} multiplier is {multipliers.get(name)}, expected 2.7")
        if update_catalog:
            upsert_builder(
                name,
                f"sheets/{slugify(name)}.pdf",
                updated,
                price_list_date={
                    WEST_POINT: WEST_POINT_DATE,
                    HICKORY: "2026-04-01",
                    WEAVERS: "2026-04-06",
                }[name],
            )
    return reports


def match_only(input_dir: Path) -> dict[str, Any]:
    layout = input_dir / "layout-sources"
    _wp_rows, wp_stats = reprice_west_point(
        layout / "west-point-2026.pdf",
        input_dir / "West_Point_2026_Wholesale_values_only.xlsx",
    )
    _hl_rows, hl_stats = reprice_hickory(
        layout / "2026_HICKORY_LANE_RETAIL_PRICEBOOK.pdf",
        input_dir / "Hickory_Lane_2026_Wholesale_values_only.xlsx",
    )
    _wv_rows, wv_stats = reprice_weavers(
        layout / "2026_Weavers_custom_finishing_and_wholesale_06102026.pdf",
        input_dir / "Weavers_2026_June10_Wholesale_values_only.xlsx",
    )
    return {
        WEST_POINT: wp_stats.as_dict(),
        HICKORY: hl_stats.as_dict(),
        WEAVERS: wv_stats.as_dict(),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Reprice three builders from true wholesale workbooks.")
    parser.add_argument("--input-dir", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output-dir", type=Path, default=REPO_ROOT / "sheets")
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--match-only", action="store_true")
    parser.add_argument("--no-catalog", action="store_true")
    args = parser.parse_args()
    if args.match_only:
        print(json.dumps(match_only(args.input_dir), indent=2))
        return 0
    reports = write_repriced_pdfs(
        args.input_dir,
        args.output_dir,
        updated=args.updated,
        update_catalog=not args.no_catalog,
    )
    print(json.dumps(reports, indent=2))
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(REPO_ROOT))
    raise SystemExit(main())
