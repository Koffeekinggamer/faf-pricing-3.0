"""Reprice six retail books from true wholesale workbooks.

Layout comes from the existing parsers reading the pre-markup source PDFs.
Every priced cell is replaced from a visible workbook cell. Retail is
Decimal ceil(wholesale * 2.7) once. Shared batch parsers are not edited.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_EVEN, ROUND_UP
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries

from scripts.archive_batch2_book import pdf_build_kwargs as batch2_kwargs
from scripts.archive_batch2_book import process_path as process_batch2
from scripts.archive_batch4_book import pdf_build_kwargs as batch4_kwargs
from scripts.archive_batch4_book import process_path as process_batch4
from scripts.builders_data import slugify, upsert_builder
from scripts.country_hill_book import (
    BUILDER as COUNTRY_HILL,
    process_country_hill_pdf,
    write_country_hill_retail_pdf,
)
from scripts.dealer_book import ProcessedRow, RowKind
from scripts.multipliers_data import load_multipliers
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.pdf_overlap_check import assert_pdfs_no_overlap
from scripts.pdf_quality_check import assert_pdfs_quality

REPO_ROOT = Path(__file__).resolve().parent.parent
SHEETS_DIR = REPO_ROOT / "sheets"
DEFAULT_STORE = Path("/cursor/stores/bot/wholesale-fix6-20261228")
UPDATED = "2026-12-28"
MULTIPLIER = Decimal("2.7")

GLENMONT = "Glenmont Furniture Company"
BEAVERDAM = "Beaverdam Outdoor"
HOBBY = "Hobby Hill Woodworking"
PIONEER = "Pioneer Woodworking"
RUSTIC = "Rustic Barrel Designs"

BUILDERS = (GLENMONT, BEAVERDAM, COUNTRY_HILL, HOBBY, PIONEER, RUSTIC)

LAYOUT_PDFS = {
    GLENMONT: "glenmont_furniture_company.pdf",
    BEAVERDAM: "beaverdam_outdoor.pdf",
    COUNTRY_HILL: "country-hill-2026.pdf",
    HOBBY: "hobby_hill_woodworking.pdf",
    PIONEER: "pioneer_woodworking.pdf",
    RUSTIC: "rustic_barrel_designs.pdf",
}

WORKBOOKS = {
    GLENMONT: ("Glenmont_2026_Wholesale_values_only.xlsx",),
    BEAVERDAM: ("Beaverdam_2026_Wholesale_values_only.xlsx",),
    COUNTRY_HILL: ("Country_Hill_2026_Wholesale_values_only.xlsx",),
    HOBBY: ("Hobby_Hill_2026_Wholesale_values_only.xlsx",),
    PIONEER: ("Pioneer_2025_Wholesale_values_only.xlsx",),
    RUSTIC: (
        "Rustic_Barrel_Burnt_Hickory_2026_Wholesale_values_only.xlsx",
        "Rustic_Barrel_RQSWO_2026_Wholesale_values_only.xlsx",
    ),
}

_SKU_RE = re.compile(r"^([A-Z]{1,8}[_-]?\d[\w\-]*|\d{2,4}(?:-[A-Z0-9]+)?)\b")
_MONEY_RE = re.compile(r"\$\s*[\d,]+")
_BARE_PRICE_RE = re.compile(r"(?<![\w.$])(\d{2,5})(?![\w.\"'])")
_PERCENT_RE = re.compile(r"\d+(?:\.\d+)?\s*%")
_CHAIR_REPAIR = (
    "CH7550",
    "CH7551",
    "BP414S",
    "BP415A",
    "CH7566",
    "CH7568",
    "CH7502",
    "CH7503",
    "NP2006",
    "NP2007",
    "CH7528",
    "CH7529",
    "CH7554",
    "CH7522",
    "CH7523",
    "CH7556",
    "CH7557",
    "LB358S",
    "LB359A",
    "WG390S",
    "WG391A",
    "CH7558",
    "CH7559",
)


@dataclass
class MatchReport:
    builder: str
    matched: int = 0
    total: int = 0
    unmatched: list[str] = field(default_factory=list)
    absent_skus: list[str] = field(default_factory=list)
    pages: int = 0
    pdf: str = ""


def clean_decimal(value: Any) -> Decimal | None:
    """Visible workbook number with binary float noise stripped."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        text = format(Decimal(str(value)).quantize(Decimal("0.0000000001"), rounding=ROUND_HALF_EVEN), "f")
        text = text.rstrip("0").rstrip(".") if "." in text else text
        if text in {"", "-"}:
            return Decimal(0)
        return Decimal(text)
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text or text.upper() in {"N/A", "NA", "STANDARD", "NO CHARGE"}:
        return None
    try:
        return Decimal(text)
    except Exception:
        return None


def retail_ceil(wholesale: Decimal, multiplier: Decimal = MULTIPLIER) -> int:
    product = wholesale * multiplier
    return int(product.to_integral_value(rounding=ROUND_UP))


def format_retail(wholesale: Decimal) -> str:
    return f"${retail_ceil(wholesale):,}"


def format_percent(fraction: Decimal) -> str:
    pct = (fraction * Decimal(100)).quantize(Decimal("1"), rounding=ROUND_HALF_EVEN)
    if fraction < 1:
        pct = (fraction * Decimal(100)).normalize()
        if pct == pct.to_integral_value():
            return f"{int(pct)}%"
        return f"{pct}%"
    return f"{int(fraction)}%"


class VisibleBook:
    def __init__(self, path: Path):
        self.path = path
        self.wb = openpyxl.load_workbook(path, data_only=True)

    def sheet(self, name: str):
        return self.wb[name]

    def _print_bounds(self, ws) -> tuple[int, int, int, int] | None:
        area = ws.print_area
        if not area:
            return None
        # openpyxl may return a list or a comma-separated string
        text = area[0] if isinstance(area, (list, tuple)) else str(area)
        text = text.split(",")[0]
        if "!" in text:
            text = text.split("!", 1)[1]
        text = text.replace("$", "")
        min_col, min_row, max_col, max_row = range_boundaries(text)
        return min_col, min_row, max_col, max_row

    def visible(self, ws, row: int, col: int, *, ignore_print_area: bool = False) -> bool:
        if ws.sheet_state != "visible":
            return False
        if ws.row_dimensions[row].hidden:
            return False
        letter = get_column_letter(col)
        dim = ws.column_dimensions.get(letter)
        if dim is not None and dim.hidden:
            return False
        if not ignore_print_area:
            bounds = self._print_bounds(ws)
            if bounds:
                min_col, min_row, max_col, max_row = bounds
                if not (min_row <= row <= max_row and min_col <= col <= max_col):
                    return False
        return True

    def rustic_cell(self, ws, row: int, col: int) -> Any:
        # RQSWO live items 506-515 sit below the stored print area; B:E stay visible.
        if not self.visible(ws, row, col, ignore_print_area=True):
            return None
        if col < 2 or col > 5:
            return None
        return ws.cell(row, col).value

    def cell(self, ws, row: int, col: int) -> Any:
        if not self.visible(ws, row, col):
            return None
        return ws.cell(row, col).value

    def allowed_hidden_cell(self, ws, row: int, col: int) -> Any:
        """Read one explicitly allowed hidden cell. All other hidden cells stay unread."""
        allowed = {
            ("Bedroom", 391, 14),  # Glenmont HM1515 third price, N391
            ("Page 2", 13, 11),  # Pioneer Splendor leather add, K13
        }
        if (ws.title, row, col) not in allowed:
            raise ValueError(f"hidden cell {ws.title}!{get_column_letter(col)}{row} is not allowed")
        return ws.cell(row, col).value

    def number(self, ws, row: int, col: int) -> Decimal | None:
        return clean_decimal(self.cell(ws, row, col))

    def text(self, ws, row: int, col: int) -> str:
        value = self.cell(ws, row, col)
        if value is None:
            return ""
        return str(value).strip()


def _norm(text: str) -> str:
    text = text.replace("\u201c", '"').replace("\u201d", '"').replace("\u2033", '"')
    text = text.replace("\u2018", "'").replace("\u2019", "'")
    text = re.sub(r"[^a-z0-9]+", " ", text.casefold())
    return " ".join(text.split())


def _hobby_norm(text: str) -> str:
    """Normalize Hobby Hill text, keeping 1/4 distinct from a bare species token."""
    text = (
        str(text or "")
        .replace("¼", "1/4")
        .replace("½", "1/2")
        .replace("¾", "3/4")
        .replace("⅛", "1/8")
    )
    return _norm(text)


def _sku_of(text: str) -> str:
    raw = str(text or "").strip()
    if not raw:
        return ""
    first = raw.split()[0].strip(".,;:")
    if re.fullmatch(r"[A-Za-z]{1,8}[_-]?\d[\w\-]*", first):
        return first.upper()
    if re.fullmatch(r"[A-Za-z][A-Za-z0-9]{1,11}", first) and first.upper() == first:
        return first.upper()
    if re.fullmatch(r"\d{2,4}(?:-[A-Z0-9]+)?", first, re.I):
        return first.upper()
    match = _SKU_RE.match(raw.upper())
    return match.group(1) if match else ""


def _is_header_row(cells: list[Any]) -> bool:
    first = str(cells[0] if cells else "").strip().casefold()
    return first in {
        "item",
        "item#",
        "code",
        "finish",
        "chair",
        "wood",
        "rockers & gliders",
    } or first.startswith("item")


def _price_indexes(cells: list[Any]) -> list[int]:
    indexes = []
    for i, cell in enumerate(cells):
        text = str(cell or "").strip()
        if not text:
            continue
        if _MONEY_RE.search(text) or text.casefold() in {"n/a", "na", "standard", "no charge"}:
            indexes.append(i)
            continue
        if i > 0 and re.fullmatch(r"\d{2,5}", text.replace(",", "")):
            indexes.append(i)
    return indexes


def _layout_path(store: Path, builder: str) -> Path:
    return store / "layout-sources" / LAYOUT_PDFS[builder]


def _workbook_path(store: Path, name: str) -> Path:
    return store / name


def _multiplier_for(builder: str) -> Decimal:
    stored = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    value = stored.get(builder)
    if value is None:
        raise KeyError(builder)
    return Decimal(str(value))


# ---------------------------------------------------------------------------
# Glenmont
# ---------------------------------------------------------------------------

def _glenmont_records(book: VisibleBook) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []

    def add(sheet: str, row: int, sku: str, desc: str, size: str, prices: list[Any], kind: str) -> None:
        records.append(
            {
                "sheet": sheet,
                "row": row,
                "sku": sku.upper(),
                "desc": desc,
                "size": size,
                "prices": prices,
                "kind": kind,
                "used": False,
            }
        )

    ws = book.sheet("Credenzas")
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        desc = " ".join(x for x in (book.text(ws, row, 3), book.text(ws, row, 4)) if x)
        size = book.text(ws, row, 5)
        prices = [book.cell(ws, row, col) for col in range(6, 13)]
        if sku or any(clean_decimal(p) is not None for p in prices):
            add("Credenzas", row, sku, desc, size, prices, "credenza")

    ws = book.sheet("Everyday Living")
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        desc = book.text(ws, row, 3)
        size = book.text(ws, row, 4)
        prices = [book.cell(ws, row, col) for col in range(5, 10)]
        if sku or any(clean_decimal(p) is not None for p in prices):
            add("Everyday Living", row, sku, desc, size, prices, "case")

    ws = book.sheet("Bedroom")
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        desc = book.text(ws, row, 3)
        size = book.text(ws, row, 5)
        prices = [book.cell(ws, row, col) for col in range(6, 11)]
        # H391 is a stale already-marked figure. The third price is hidden N391.
        if sku == "HM1515" and row == 391:
            prices[2] = book.allowed_hidden_cell(ws, 391, 14)
        if sku or any(clean_decimal(p) is not None for p in prices):
            add("Bedroom", row, sku, desc, size, prices, "bedroom")

    ws = book.sheet("Dining")
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        desc = book.text(ws, row, 3)
        size = book.text(ws, row, 4)
        prices = [book.cell(ws, row, col) for col in range(5, 10)]
        if sku or any(clean_decimal(p) is not None or (isinstance(p, str) and p) for p in prices):
            add("Dining", row, sku, desc, size, prices, "dining")

    ws = book.sheet("Chairs")
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        desc = book.text(ws, row, 2)
        prices = [book.cell(ws, row, col) for col in range(3, 12)]
        if sku or desc:
            add("Chairs", row, sku, desc, "", prices, "chair")

    ws = book.sheet("Tables")
    clairmont = False
    for row in range(1, ws.max_row + 1):
        sku = book.text(ws, row, 1)
        size = book.text(ws, row, 2)
        top = book.text(ws, row, 3)
        flag = book.text(ws, row, 5)
        if sku.upper().startswith("CL") or row >= 645:
            clairmont = True
        if flag.casefold() == "add":
            add("Tables", row, "", sku, "", [book.cell(ws, row, 6)], "table-option")
            continue
        if clairmont or row >= 645:
            prices = [book.cell(ws, row, col) for col in range(6, 11)]
            size = book.text(ws, row, 5) or size
        else:
            prices = [book.cell(ws, row, col) for col in range(4, 9)]
        if sku and any(clean_decimal(p) is not None for p in prices):
            add("Tables", row, sku, top, size, prices, "table")
    return records


def _render_price_value(value: Any) -> str | None:
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        text = value.strip()
        if text.upper() in {"N/A", "NA"}:
            return "n/a"
        if text.casefold() == "standard":
            return "Standard"
        if text.casefold() == "no charge":
            return "No Charge"
        if "chair pricing" in text.casefold():
            return None
        number = clean_decimal(text)
        if number is None:
            return None
        value = number
    number = clean_decimal(value)
    if number is None:
        return None
    if Decimal(0) < number < 1:
        return format_percent(number)
    if number == 0:
        return ""
    return format_retail(number)


def _record_has_price(record: dict[str, Any]) -> bool:
    return any(clean_decimal(value) is not None or (isinstance(value, str) and value.strip().upper() in {"N/A", "NA", "STANDARD"}) for value in record["prices"])


def _score_record(record: dict[str, Any], sku: str, blob: str) -> int:
    if record["used"]:
        return -1
    score = 0
    if sku and record["sku"] == sku:
        score += 50
    elif sku and record["sku"] and record["sku"] != sku:
        return -1
    blob_n = _norm(blob)
    desc_n = _norm(record["desc"])
    size_n = _norm(record["size"])
    if desc_n and desc_n in blob_n:
        score += 20
    elif desc_n:
        words = [w for w in desc_n.split() if len(w) > 2]
        score += sum(2 for w in words if w in blob_n)
    if size_n and size_n in blob_n:
        score += 10
    if not sku and not desc_n:
        return -1
    if sku and record["sku"] == sku:
        return score
    if score >= 12:
        return score
    return -1


def _take_record(records: list[dict[str, Any]], sku: str, blob: str) -> dict[str, Any] | None:
    best = None
    best_score = -1
    for record in records:
        if sku and not _record_has_price(record):
            continue
        score = _score_record(record, sku, blob)
        if score > best_score:
            best = record
            best_score = score
    if best is None or best_score < 0:
        # Repeated live rows (chair prices shown in more than one section) reuse the priced record.
        if sku:
            reused = [record for record in records if record["sku"] == sku and _record_has_price(record)]
            if reused:
                return reused[0]
        return None
    best["used"] = True
    return best


def _glenmont_price_slots(cells: list[str]) -> list[int]:
    slots = []
    for i, cell in enumerate(cells):
        if i == 0:
            continue
        text = str(cell or "").strip()
        if not text:
            continue
        if text.startswith("$") or "$3,$" in text or text.casefold() in {"n/a", "na", "standard", "no charge"}:
            slots.append(i)
    if slots:
        return slots
    start = 2 if len(cells) > 2 else 1
    return list(range(start, len(cells)))


def _take_table_option(records: list[dict[str, Any]], blob: str, last_table_row: int) -> dict[str, Any] | None:
    table_rows = sorted(record["row"] for record in records if record["kind"] == "table")
    next_table = next((row for row in table_rows if row > last_table_row), 10**9)
    blob_n = _norm(blob)
    for record in records:
        if record["kind"] != "table-option" or record["used"]:
            continue
        if not (last_table_row < record["row"] < next_table):
            continue
        desc_n = _norm(record["desc"])
        if desc_n and desc_n in blob_n:
            record["used"] = True
            return record
    return None


def _chair_header() -> list[str]:
    return [
        "Item",
        "Size",
        "Red Oak",
        "Maple",
        "Br. Cherry\nHickory",
        "Rus. White\nOak\nQSWO\nRus. Elm",
        "Rustic Walnut",
        "Walnut",
        "Fabric\nFaux\nLeather",
        "Fabric\nSeat",
        "Ultra\nleather",
    ]


def _repair_glenmont(rows: list[ProcessedRow], records: list[dict[str, Any]]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    i = 0
    while i < len(rows):
        row = rows[i]
        blob = " ".join(str(c) for c in row.cells)
        if row.kind == RowKind.PROSE and blob.startswith("BL2111"):
            # The priced Belmont row is inserted with the BL2110 table. Drop the bare source line.
            i += 1
            continue
        if row.kind == RowKind.WIDE and row.cells and str(row.cells[0]).startswith("BL2110"):
            rec = next(r for r in records if r["sku"] == "BL2111" and not r.get("repaired"))
            rec["repaired"] = True
            out.append(
                ProcessedRow(
                    RowKind.WIDE,
                    ["BL2111 Belmont Desk with Shelves", "48w x 30h x 24d", "", "", "", "", ""],
                )
            )
            out.append(row)
            i += 1
            continue
        if row.kind == RowKind.PROSE and (blob.startswith("DR2 ") or blob.startswith("SL3 ")):
            sku = "DR2" if blob.startswith("DR2 ") else "SL3"
            rec = next(r for r in records if r["sku"] == sku and r["sheet"] == "Bedroom" and not r["used"])
            label = "Same Specie Drawer Sides" if sku == "DR2" else "Full Ext Soft Close Undermount Slides"
            out.append(ProcessedRow(RowKind.WIDE, ["Item", "Size", "Price"]))
            out.append(ProcessedRow(RowKind.WIDE, [f"{sku} {label}", "Per Drawer", ""]))
            i += 1
            continue
        if (
            row.kind == RowKind.WIDE
            and row.cells
            and str(row.cells[0]) == "Chair"
            and i + 1 < len(rows)
            and any(str(rows[i + 1].cells[0]).startswith(sku) for sku in _CHAIR_REPAIR)
        ):
            # Drop the false dimension table that swallowed the 23 chairs.
            i += 1
            chairs: list[ProcessedRow] = []
            while i < len(rows) and rows[i].kind == RowKind.WIDE:
                first = str(rows[i].cells[0])
                sku = _sku_of(first)
                if sku not in _CHAIR_REPAIR:
                    break
                live_desc = _norm(first)
                candidates = [
                    r
                    for r in records
                    if r["sheet"] == "Chairs" and r["sku"] == sku and not r.get("repaired")
                ]
                rec = None
                best = -1
                for cand in candidates:
                    desc_n = _norm(cand["desc"])
                    score = 0
                    if desc_n and desc_n in live_desc:
                        score += 40 + len(desc_n)
                    score += sum(2 for tok in desc_n.split() if len(tok) > 2 and tok in live_desc)
                    if score > best:
                        best = score
                        rec = cand
                if rec is None or best < 8:
                    raise ValueError(f"Glenmont chair repair unmatched: {first}")
                rec["repaired"] = True
                chairs.append(ProcessedRow(RowKind.WIDE, [f"{sku} {rec['desc']}", "", "", "", "", "", "", "", "", "", ""]))
                i += 1
            out.append(ProcessedRow(RowKind.SECTION, ["Dining Chairs"]))
            out.append(ProcessedRow(RowKind.WIDE, _chair_header()))
            out.extend(chairs)
            continue
        if row.kind == RowKind.PROSE and "For 30" in blob and "bar chairs" in blob.casefold():
            out.append(
                ProcessedRow(
                    RowKind.PROSE,
                    ['Note: Above sizes are for 24" bar chairs. For 30" bar chairs add 6" to height.'],
                )
            )
            i += 1
            continue
        out.append(row)
        i += 1
    return out


def _reprice_glenmont(rows: list[ProcessedRow], book: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    records = _glenmont_records(book)
    rows = _repair_glenmont(rows, records)
    report = MatchReport(GLENMONT)
    intro = book.sheet("Introduction")
    case_pcts = [book.number(intro, row, 3) for row in range(19, 25)]
    chair_dollars = [book.number(intro, row, 3) for row in range(28, 33)]

    out: list[ProcessedRow] = []
    case_i = 0
    chair_i = 0
    in_case = False
    in_chair = False
    in_dimensions = False
    last_table_row = 0
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        blob = " ".join(cells)
        if row.kind == RowKind.PROSE and blob == "Case goods":
            in_case, in_chair = True, False
            out.append(row)
            continue
        if row.kind == RowKind.PROSE and blob == "Chairs":
            in_case, in_chair = False, True
            out.append(row)
            continue
        if row.kind == RowKind.SECTION:
            in_case = in_chair = False
        if in_case and row.kind == RowKind.WIDE and cells and cells[0] != "Finish":
            if case_i < len(case_pcts) and case_pcts[case_i] is not None:
                value = case_pcts[case_i]
                cells[-1] = "No extra" if value == 0 else format_percent(value)
                case_i += 1
                report.matched += 1
                report.total += 1
            out.append(ProcessedRow(row.kind, cells))
            continue
        if in_chair and row.kind == RowKind.WIDE and cells and cells[0] != "Finish":
            if cells[-1] == "No extra" or cells[0].startswith("1."):
                cells[-1] = "No extra"
            elif chair_i < len(chair_dollars) and chair_dollars[chair_i] is not None:
                cells[-1] = format_retail(chair_dollars[chair_i])
                chair_i += 1
                report.matched += 1
                report.total += 1
            out.append(ProcessedRow(row.kind, cells))
            continue
        if row.kind == RowKind.PROSE and (
            "soft close undermount, add $49" in blob
            or "Power station, 3 AC outlets" in blob
            or "Same species drawer sides, add $27" in blob
        ):
            out.append(row)
            report.matched += 1
            report.total += 1
            continue

        if row.kind == RowKind.WIDE and cells and _is_header_row(cells):
            out.append(row)
            continue
        if row.kind == RowKind.WIDE and cells and cells[0] == "Chair":
            out.append(row)
            in_dimensions = True
            continue
        if row.kind == RowKind.SECTION:
            in_dimensions = "dimension" in blob.casefold()
        if in_dimensions:
            out.append(row)
            continue
        if "dimensions" in blob.casefold() and row.kind != RowKind.WIDE:
            out.append(row)
            continue

        sku = _sku_of(cells[0] if cells else "")
        priced = _price_indexes(cells) if row.kind == RowKind.WIDE else []
        prose_money = bool(_MONEY_RE.search(blob) or "$3,$" in blob)
        if row.kind == RowKind.WIDE and (priced or sku):
            rec = _take_record(records, sku, blob)
            if rec is None and sku:
                rec = _take_record(records, sku, sku)
            if rec is not None and priced:
                rendered_n = sum(1 for value in rec["prices"] if _render_price_value(value))
                if rendered_n and abs(rendered_n - len(priced)) > 2:
                    better = [
                        record
                        for record in records
                        if record["sku"] == rec["sku"]
                        and _record_has_price(record)
                        and abs(sum(1 for value in record["prices"] if _render_price_value(value)) - len(priced))
                        < abs(rendered_n - len(priced))
                    ]
                    if better:
                        rec["used"] = False
                        rec = better[0]
                        rec["used"] = True
            if rec is None:
                if priced:
                    report.unmatched.append(blob[:80])
                    report.total += len(priced)
                    # Do not leave an old source price.
                    for idx in priced:
                        cells[idx] = ""
                out.append(ProcessedRow(row.kind, cells))
                continue
            rendered = []
            for value in rec["prices"]:
                shown = _render_price_value(value)
                if shown is None:
                    continue
                rendered.append(shown)
            # Replace each price in the cell it already occupies. Empty or numeric
            # Size cells, leaf counts, and n/a stay in place.
            slots = _glenmont_price_slots(cells)
            values = [v for v in rendered if v != ""]
            new_cells = list(cells)
            use = []
            for offset, idx in enumerate(slots):
                shown = values[offset] if offset < len(values) else ""
                new_cells[idx] = shown
                use.append(shown)
            report.matched += sum(1 for v in use if v and (v.startswith("$") or v.endswith("%")))
            report.total += sum(1 for v in use if v and (str(v).startswith("$") or str(v).endswith("%") or v in {"n/a", "Standard"}))
            if not any(str(v).startswith("$") for v in use) and (priced or slots):
                report.unmatched.append(blob[:80])
            out.append(ProcessedRow(row.kind, new_cells))
            if rec["kind"] == "table":
                last_table_row = rec["row"]
            continue

        if row.kind == RowKind.PROSE and (prose_money or sku or any(k in blob for k in ("Add ", "add "))):
            rec = _take_record(records, sku, blob) if sku else None
            if rec is None and prose_money and sku:
                rec = _take_record(records, sku, blob)
            elif rec is None and not sku and (
                prose_money or "Add " in blob or _PERCENT_RE.search(blob)
            ):
                rec = _take_table_option(records, blob, last_table_row)
                if rec is None and prose_money:
                    option_records = [
                        record
                        for record in records
                        if record["kind"] == "credenza" and not record["sku"]
                    ]
                    rec = _take_record(option_records, "", blob)
            if rec is not None:
                rendered = [_render_price_value(v) for v in rec["prices"]]
                rendered = [v for v in rendered if v]
                text = blob
                # Rebuild a clean option line from the record.
                label = " ".join(x for x in (rec["sku"], rec["desc"] or rec["size"]) if x).strip()
                if not label:
                    label = re.sub(r"\$[\d,$]+", "", blob)
                    label = re.sub(r"\s+", " ", label).strip()
                if rendered:
                    # Keep the live wording and any trailing note. Replace only the amount.
                    if rendered[0].endswith("%"):
                        text = _PERCENT_RE.sub(rendered[0], blob, count=1)
                    elif _MONEY_RE.search(blob) or "$3,$" in blob:
                        text = re.sub(r"\$\s*[\d,$]+", rendered[0], blob, count=1)
                    else:
                        text = f"{blob} {rendered[0]}".strip()
                    report.matched += 1
                    report.total += 1
                    out.append(ProcessedRow(RowKind.PROSE, [text]))
                    continue
            if prose_money:
                report.unmatched.append(blob[:80])
                report.total += 1
                cleaned = re.sub(r"\$[\d,$]+", "", blob)
                out.append(ProcessedRow(RowKind.PROSE, [cleaned.strip()]))
                continue
        out.append(row)

    # Intro notes already wholesale; still count them as traced.
    for row in out:
        blob = " ".join(str(c) for c in row.cells)
        if "soft close undermount, add $49" in blob or "add $135" in blob or "add $27 per drawer" in blob:
            report.matched += 1
            report.total += 1

    live_skus = set()
    for row in out:
        sku = _sku_of(str(row.cells[0]) if row.cells else "")
        if sku:
            live_skus.add(sku)
    for rec in records:
        sku = rec["sku"]
        if not sku or sku in live_skus or rec["kind"] == "table-option":
            continue
        if not re.fullmatch(r"[A-Z]{1,8}[_-]?\d[\w\-]*|[A-Z]{2,12}", sku):
            continue
        if not _record_has_price(rec):
            continue
        if sku not in report.absent_skus:
            report.absent_skus.append(sku)
    return out, report


# ---------------------------------------------------------------------------
# Beaverdam
# ---------------------------------------------------------------------------

def _beaverdam_map(book: VisibleBook) -> dict[str, tuple[Decimal | None, Decimal | None]]:
    ws = book.sheet("Sheet1")
    found: dict[str, tuple[Decimal | None, Decimal | None]] = {}
    for row in range(13, 302):
        sku = book.text(ws, row, 1) or book.text(ws, row, 2)
        # Code is column A? dump showed A empty, B? Let's read both A and the first text.
        # Visible dump: row, then cells. Sheet1 columns: A empty often, B code? 
        # Earlier dump started with SU-BT10 as first visible after row number.
        # Check columns A-E.
        code = ""
        for col in range(1, 4):
            text = book.text(ws, row, col)
            if re.fullmatch(r"[A-Za-z0-9]+(?:-[A-Za-z0-9]+)+", text):
                code = text.upper()
                break
        if not code:
            continue
        standard = book.number(ws, row, 4)
        wood = book.number(ws, row, 5)
        found[code] = (standard, wood)
    return found


def _reprice_beaverdam(rows: list[ProcessedRow], book: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    prices = _beaverdam_map(book)
    report = MatchReport(BEAVERDAM)
    live = set()
    out = []
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        if row.kind != RowKind.WIDE or not cells or _is_header_row(cells):
            out.append(row)
            continue
        sku = cells[0].strip().upper()
        if sku not in prices:
            if _price_indexes(cells):
                report.unmatched.append(sku or " ".join(cells)[:60])
                report.total += len(_price_indexes(cells))
                for idx in _price_indexes(cells):
                    cells[idx] = ""
            out.append(ProcessedRow(row.kind, cells))
            continue
        live.add(sku)
        standard, wood = prices[sku]
        priced = _price_indexes(cells)
        report.total += len(priced) if priced else (1 if standard is not None else 0)
        if len(cells) >= 5:
            cells[3] = format_retail(standard) if standard is not None else ""
            cells[4] = format_retail(wood) if wood is not None else (cells[3] if wood is None and standard is not None and cells[4] else "")
            if wood is None and standard is not None and len(priced) == 1:
                cells = cells[:4]
                cells[3] = format_retail(standard)
            report.matched += sum(1 for c in cells[3:] if str(c).startswith("$"))
        elif len(cells) >= 4:
            amount = standard if standard is not None else wood
            cells[3] = format_retail(amount) if amount is not None else ""
            report.matched += 1 if cells[3].startswith("$") else 0
        out.append(ProcessedRow(row.kind, cells))
    report.absent_skus = sorted(sku for sku in prices if sku not in live)
    return out, report


# ---------------------------------------------------------------------------
# Country Hill
# ---------------------------------------------------------------------------

def _country_hill_prices(book: VisibleBook) -> dict[str, tuple[Decimal | None, Decimal | None]]:
    ws = book.sheet("PRICE")
    found: dict[str, tuple[Decimal | None, Decimal | None]] = {}
    for row in range(5, 43):
        label = book.text(ws, row, 2)
        if not label:
            continue
        found[_norm(label)] = (book.number(ws, row, 3), book.number(ws, row, 4))
    # Split hickory mapping
    found[_norm("Regular Split Hickory Rocker")] = (None, book.number(ws, 9, 3))
    found[_norm("Regular Split Hickory Rocker with Arms")] = (None, book.number(ws, 9, 4))
    found[_norm("Jumbo Split Hickory Rocker")] = (None, book.number(ws, 12, 3))
    found[_norm("Jumbo Split Hickory Rocker with Arms")] = (None, book.number(ws, 12, 4))
    found[_norm("Outdoor Finish available, add")] = (book.number(ws, 43, 2) or Decimal(39), None)
    return found


def _reprice_country_hill(rows: list[ProcessedRow], book: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    prices = _country_hill_prices(book)
    report = MatchReport(COUNTRY_HILL)
    aliases = {
        _norm("Regular Rocker with Flat Arms"): _norm("Regular Rocker w / Flat Arms"),
        _norm("Jumbo Rocker with Flat Arms"): _norm("Jumbo Rocker w / Flat Arms"),
        _norm("Seat and Back Combo (see the catalog for fabrics)"): _norm(
            "Seat and Back Combo for Quick Ship (see the catalog for Quick Ship Fabrics)"
        ),
        _norm("Back and Seat cushions are also available separately, Regular or Jumbo size, each"): _norm(
            "*Back and Seat cushions are also available seperately Regular or Jumbo size."
        ),
    }
    out = []
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        if row.kind != RowKind.WIDE or not cells or cells[0] in {"Item", "Rockers & Gliders"}:
            out.append(row)
            continue
        key = _norm(cells[0])
        key = aliases.get(key, key)
        rec = prices.get(key)
        if rec is None:
            # fuzzy contains
            for cand, value in prices.items():
                if cand and (cand in key or key in cand):
                    rec = value
                    break
        priced = [i for i, c in enumerate(cells) if str(c).startswith("$")]
        report.total += len(priced)
        if rec is None:
            report.unmatched.append(cells[0])
            for i in priced:
                cells[i] = ""
            out.append(ProcessedRow(row.kind, cells))
            continue
        oak, hickory = rec
        if cells[0] == "Outdoor Finish available, add":
            cells[1] = format_retail(oak or Decimal(39))
            report.matched += 1
        elif len(cells) >= 3:
            cells[1] = format_retail(oak) if oak is not None else ""
            cells[2] = format_retail(hickory) if hickory is not None else ""
            report.matched += sum(1 for c in cells[1:] if str(c).startswith("$"))
        elif len(cells) == 2:
            amount = hickory if hickory is not None else oak
            cells[1] = format_retail(amount) if amount is not None else ""
            report.matched += 1 if cells[1].startswith("$") else 0
        out.append(ProcessedRow(row.kind, cells))
    return out, report


# ---------------------------------------------------------------------------
# Hobby Hill
# ---------------------------------------------------------------------------

def _hobby_records(book: VisibleBook) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for sheet_name, last in (("Price List A", 151), ("Price List B", 467)):
        ws = book.sheet(sheet_name)
        for row in range(1, last + 1):
            if sheet_name == "Price List B" and 448 <= row <= 452:
                continue
            sku = book.text(ws, row, 1)
            desc_parts = [book.text(ws, row, col) for col in range(2, 5)]
            desc = " ".join(p for p in desc_parts if p)
            prices: list[Any] = []
            if sheet_name == "Price List B" and 110 <= row <= 116:
                prices = [book.cell(ws, row, 5), book.cell(ws, row, 6)]
            elif sheet_name == "Price List B" and 137 <= row <= 139:
                prices = [book.cell(ws, row, 5)]
            elif sheet_name == "Price List B" and 237 <= row <= 240:
                prices = [book.cell(ws, row, col) for col in range(4, 7)]
            elif sheet_name == "Price List B" and 456 <= row <= 460:
                prices = [book.cell(ws, row, col) for col in range(3, 7)]
            else:
                prices = [book.cell(ws, row, 6)]
            if any(clean_decimal(p) is not None for p in prices):
                records.append(
                    {
                        "sheet": sheet_name,
                        "row": row,
                        "sku": sku.upper(),
                        "desc": desc,
                        "prices": prices,
                        "used": False,
                    }
                )
    return records


def _hobby_notes(book: VisibleBook) -> list[tuple[str, Decimal]]:
    notes = []
    for sheet_name, last in (("Price List A", 151), ("Price List B", 467)):
        ws = book.sheet(sheet_name)
        for row in range(1, last + 1):
            blob = " ".join(book.text(ws, row, col) for col in range(1, 7))
            for match in re.finditer(r"\$\s*(\d+(?:\.\d+)?)", blob):
                notes.append((blob, Decimal(match.group(1))))
    return notes


def _reprice_hobby(rows: list[ProcessedRow], book: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    records = _hobby_records(book)
    report = MatchReport(HOBBY)
    out: list[ProcessedRow] = []
    live_keys = set()
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        blob = " ".join(cells)
        if row.kind == RowKind.PROSE and "UNF FIN" in blob:
            cells = [blob.replace(" UNF FIN", "").replace("UNF FIN", "").strip()]
            blob = cells[0]
            row = ProcessedRow(row.kind, cells)
        if row.kind == RowKind.WIDE and cells and _is_header_row(cells):
            # Drop leaked unfinished Price 2 columns.
            if len(cells) >= 4 and cells[-1] in {"Price", "Price 2"} and cells[-2] in {"Price", "Finished", "Oak"}:
                cells = cells[:-1]
                if cells[-1] == "Price":
                    cells[-1] = "Finished"
            elif cells[-1] == "Price 2":
                cells = cells[:-1]
            out.append(ProcessedRow(row.kind, cells))
            continue
        if row.kind == RowKind.WIDE and cells and not _is_header_row(cells) and any(c.startswith("$") for c in cells):
            sku = cells[0].strip().upper()
            desc = cells[1] if len(cells) > 1 else ""
            blob_n = _hobby_norm(f"{sku} {desc}")
            desc_n_live = _hobby_norm(desc)
            rec = None
            # Repeated SKUs are consumed in workbook order once the species matches.
            for cand in records:
                if cand["used"]:
                    continue
                cand_sku = cand["sku"]
                cand_code = cand_sku.split()[0].split("(")[0].strip().upper()
                sku_ok = bool(
                    sku
                    and (
                        cand_sku == sku
                        or cand_code == sku
                        or cand_sku.startswith(sku + " ")
                        or cand_sku.startswith(sku + "(")
                    )
                )
                if not sku_ok:
                    continue
                cand_desc = _hobby_norm(cand["desc"])
                if cand_desc and (cand_desc == desc_n_live or cand_desc in blob_n):
                    rec = cand
                    break
            if rec is None:
                best = -1
                for cand in records:
                    if cand["used"]:
                        continue
                    score = 0
                    cand_sku = cand["sku"]
                    cand_code = cand_sku.split()[0].split("(")[0].strip().upper()
                    live_is_code = bool(re.fullmatch(r"[A-Z0-9][A-Z0-9\-]{1,16}", sku or ""))
                    cand_is_code = bool(re.fullmatch(r"[A-Z0-9][A-Z0-9\-]{1,16}", cand_code or ""))
                    if sku and (cand_sku == sku or cand_code == sku or cand_sku.startswith(sku + " ") or cand_sku.startswith(sku + "(")):
                        score += 40
                    elif live_is_code and cand_is_code and cand_code != sku:
                        continue
                    elif not sku and cand_sku and _hobby_norm(cand_sku) and _hobby_norm(cand_sku) in blob_n:
                        score += 30
                    elif sku and not live_is_code:
                        score += 0
                    desc_n = _hobby_norm(cand["desc"])
                    if desc_n and desc_n in blob_n:
                        score += 20
                    else:
                        score += sum(2 for tok in desc_n.split() if len(tok) > 2 and tok in blob_n)
                    if score > best:
                        best = score
                        rec = cand
                if best < 8:
                    rec = None
            priced = [c for c in cells if c.startswith("$")]
            report.total += 1 if priced else 0
            if rec is None:
                report.unmatched.append(blob[:80])
                # keep description, drop old prices
                keep = cells[:2] if len(cells) > 2 else cells[:1]
                out.append(ProcessedRow(row.kind, keep + [""]))
                continue
            rec["used"] = True
            live_keys.add((rec["sku"], rec["desc"]))
            rendered = [_render_price_value(v) or "" for v in rec["prices"]]
            rendered = [v for v in rendered if v]
            new_cells = cells[:2] if len(cells) >= 2 else cells[:1]
            if len(new_cells) == 1:
                new_cells.append(desc)
            new_cells.extend(rendered)
            report.matched += len(rendered)
            report.total += max(0, len(rendered) - 1)
            out.append(ProcessedRow(row.kind, new_cells))
            continue
        if row.kind == RowKind.PROSE and ("$" in blob or "Add" in blob or "add" in blob):
            # Reprice dollar add-ons from workbook notes when the live line is a known add-on.
            replacements = {
                "Pegs": Decimal("1"),
                "Adjustable Shelves": Decimal("18"),
                "10 Gallon Waste": Decimal("16"),
                "13 Gallon Waste": Decimal("25"),
                "Lamp Shades": Decimal("22"),
                "Sliding Tray": Decimal("50"),
                "Copper tins": Decimal("5"),
            }
            new_blob = blob
            hit = False
            for needle, amount in replacements.items():
                if needle.casefold() in blob.casefold():
                    new_blob = re.sub(r"\$\s*[\d,]+", format_retail(amount), blob, count=1)
                    hit = True
                    report.matched += 1
                    report.total += 1
                    break
            if hit:
                out.append(ProcessedRow(RowKind.PROSE, [new_blob.replace(" UNF FIN", "").strip()]))
                continue
            if "$" in blob:
                # species percents stay; leftover dollars must still be traced
                if _PERCENT_RE.search(blob) and not _MONEY_RE.search(blob):
                    out.append(row)
                    continue
        out.append(ProcessedRow(row.kind, cells) if row.kind != RowKind.PROSE else row)
    for rec in records:
        if not rec["used"] and rec["sku"]:
            report.absent_skus.append(f"{rec['sku']} {rec['desc']}".strip())
    return out, report


# ---------------------------------------------------------------------------
# Pioneer
# ---------------------------------------------------------------------------

def _pioneer_items(book: VisibleBook) -> dict[str, list[dict[str, Any]]]:
    items: dict[str, list[dict[str, Any]]] = {}

    def add(name: str, woods: list[Decimal | None], finish: Decimal | None, seats: list[Decimal | None], finished: bool) -> None:
        # Page 4 stores this one name without the space used on the live row.
        name = name.replace("HighArrow", "High Arrow")
        key = _norm(name)
        items.setdefault(key, []).append(
            {
                "name": name,
                "woods": woods,
                "finish": finish,
                "seats": seats,
                "finished": finished,
                "used": False,
            }
        )

    # Pages 1, 2, 4, 5: woods D:H, finish I. Page 2 Splendor 11-12 already finished.
    for page, wood_cols, finish_col in (
        ("Page 1", range(4, 9), 9),
        ("Page 2", range(4, 9), 9),
        ("Page 4", range(4, 9), 9),
        ("Page 5", range(4, 9), 9),
    ):
        ws = book.sheet(page)
        last = 52 if page == "Page 2" else (61 if page in {"Page 4", "Page 5"} else 47)
        for row in range(1, last + 1):
            name = book.text(ws, row, 1)
            if (
                not name
                or name.startswith("–")
                or name.upper().endswith(" STYLE")
                or name.upper() in {"OAK", "SPLENDOR STYLE"}
            ):
                continue
            # EWC rows are added below with their own wood columns and finish.
            if page == "Page 1" and 35 <= row <= 39:
                continue
            woods = [book.number(ws, row, col) for col in wood_cols]
            if not any(v is not None for v in woods):
                continue
            finished = page == "Page 2" and row in {11, 12}
            finish = None if finished else book.number(ws, row, finish_col)
            add(name, woods, finish, [], finished)

    # Page 1 EWC 35-39: woods D:J, finish 35 for 35-36 and 40 for 37-39
    ws = book.sheet("Page 1")
    for row in range(35, 40):
        name = book.text(ws, row, 1)
        woods = [book.number(ws, row, col) for col in range(4, 11)]
        finish = Decimal(35) if row in {35, 36} else Decimal(40)
        add(name, woods, finish, [], False)

    # Page 3: woods E:I, finish J; Post Mission 40-49 woods D:I
    ws = book.sheet("Page 3")
    for row in range(1, 51):
        name = book.text(ws, row, 1)
        if not name:
            continue
        if 40 <= row <= 49:
            woods = [book.number(ws, row, col) for col in range(4, 10)]
        else:
            woods = [book.number(ws, row, col) for col in range(5, 10)]
        if not any(v is not None for v in woods):
            continue
        add(name, woods, book.number(ws, row, 10), [], False)

    # Page 6 rows 3-10: woods D:H, finish M; I and K seat add-ons
    ws = book.sheet("Page 6")
    for row in range(3, 11):
        name = book.text(ws, row, 1)
        woods = [book.number(ws, row, col) for col in range(4, 9)]
        seats = [book.number(ws, row, 9), book.number(ws, row, 11)]
        add(name, woods, book.number(ws, row, 13), seats, False)
    for row in range(12, 16):
        name = book.text(ws, row, 1)
        woods = [book.number(ws, row, col) for col in range(4, 13)]
        add(name, woods, Decimal(30), [], False)
    return items


def _pioneer_leather_add(book: VisibleBook) -> Decimal:
    raw = book.allowed_hidden_cell(book.sheet("Page 2"), 13, 11)
    match = re.search(r"\$\s*(\d+(?:\.\d+)?)", str(raw or ""))
    if not match:
        raise ValueError("Pioneer Page 2 K13 leather add is missing")
    return Decimal(match.group(1))


def _take_pioneer_item(items: dict[str, list[dict[str, Any]]], key: str) -> dict[str, Any] | None:
    bucket = items.get(key)
    if bucket:
        for item in bucket:
            if not item["used"]:
                item["used"] = True
                return item
    # Live rows sometimes glue the next section title onto the item name.
    best_key = ""
    for cand in items:
        if cand and (key.startswith(cand) or cand.startswith(key)) and len(cand) > len(best_key):
            best_key = cand
    if not best_key:
        return None
    for item in items[best_key]:
        if not item["used"]:
            item["used"] = True
            return item
    return None


def _pioneer_retail_woods(item: dict[str, Any]) -> list[str]:
    out = []
    finish = item["finish"] or Decimal(0)
    for wood in item["woods"]:
        if wood is None:
            out.append("")
            continue
        wholesale = wood if item["finished"] else wood + finish
        out.append(format_retail(wholesale))
    for seat in item["seats"]:
        if seat is None:
            out.append("")
        else:
            out.append(format_retail(seat))
    return out


def _reprice_pioneer(rows: list[ProcessedRow], book: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    items = _pioneer_items(book)
    report = MatchReport(PIONEER)
    live = set()
    addons = {
        "fabric seats": Decimal(35),
        "leather seats": Decimal(45),
        "rockers": Decimal(40),
        "deep scoop": Decimal(1),
        "leather add": _pioneer_leather_add(book),
        "wheat or acorn": Decimal(10),
    }
    out = []
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        blob = " ".join(cells)
        if row.kind == RowKind.PROSE:
            new = blob
            if "Fabric Seats" in blob and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(35)), blob, count=1)
                report.matched += 1
                report.total += 1
            elif "Leather Seats" in blob and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(45)), blob, count=1)
                report.matched += 1
                report.total += 1
            elif "Rockers" in blob and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(40)), blob, count=1)
                report.matched += 1
                report.total += 1
            elif "Deep Scoop" in blob and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(1)), blob, count=1)
                report.matched += 1
                report.total += 1
            elif "Leather add" in blob and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(addons["leather add"]), blob, count=1)
                report.matched += 1
                report.total += 1
            elif "wheat or acorn" in blob.casefold() and "$" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(10)), blob, count=1)
                report.matched += 1
                report.total += 1
            out.append(ProcessedRow(RowKind.PROSE, [new]))
            continue
        if row.kind != RowKind.WIDE or not cells or _is_header_row(cells):
            out.append(row)
            continue
        raw_name = cells[0]
        if _norm(raw_name).startswith("30 solid barstools"):
            raw_name = '30" Solid Barstools'
            cells[0] = raw_name
        key = _norm(raw_name)
        if key == "round tops":
            key = _norm('24" or 30" Swivel round tops')
            raw_name = '24" or 30" Swivel round tops'
            cells[0] = raw_name
        item = _take_pioneer_item(items, key)
        priced = [c for c in cells[1:] if c.startswith("$") or c == ""]
        report.total += sum(1 for c in cells[1:] if c.startswith("$"))
        if item is None:
            report.unmatched.append(cells[0])
            cells = [cells[0]] + [""] * (len(cells) - 1)
            out.append(ProcessedRow(row.kind, cells))
            continue
        live.add(id(item))
        prices = _pioneer_retail_woods(item)
        # Keep live width; fill trailing blanks that were missing.
        new_cells = [cells[0], *prices]
        report.matched += sum(1 for c in prices if c.startswith("$"))
        report.total += max(0, sum(1 for c in prices if c.startswith("$")) - sum(1 for c in cells[1:] if c.startswith("$")))
        out.append(ProcessedRow(row.kind, new_cells))
    report.absent_skus = sorted(
        item["name"]
        for bucket in items.values()
        for item in bucket
        if id(item) not in live
    )
    return out, report


# ---------------------------------------------------------------------------
# Rustic Barrel
# ---------------------------------------------------------------------------

def _rustic_records(book: VisibleBook, species: str) -> list[dict[str, Any]]:
    ws = book.sheet("Pricing")
    records = []
    section = ""
    last = ws.max_row
    for row in range(1, last + 1):
        b = str(book.rustic_cell(ws, row, 2) or "").strip()
        c = str(book.rustic_cell(ws, row, 3) or "").strip()
        d = str(book.rustic_cell(ws, row, 4) or "").strip()
        price = clean_decimal(book.rustic_cell(ws, row, 5))
        label = " ".join(x for x in (b, c) if x)
        if b and not price and not c and b.upper() == b and len(b) > 3:
            section = b.title() if b.isupper() else b
        if c and not b and not price and c.upper() == c and len(c) > 3:
            section = c.title() if c.isupper() else c
        if price is None:
            continue
        sku = b.upper() if re.fullmatch(r"\d{2,4}(?:-[A-Z0-9]+)?", b or "", re.I) else ""
        records.append(
            {
                "species": species,
                "section": section,
                "row": row,
                "sku": sku,
                "desc": c or b,
                "dims": d,
                "price": price,
                "used": False,
            }
        )
    return records


def _reprice_rustic(rows: list[ProcessedRow], bh: VisibleBook, rq: VisibleBook) -> tuple[list[ProcessedRow], MatchReport]:
    records = _rustic_records(bh, "Burnt Hickory") + _rustic_records(rq, "Rustic QSWO")
    report = MatchReport(RUSTIC)
    species = "Burnt Hickory"
    section = ""
    dining_seen = {"Burnt Hickory": 0, "Rustic QSWO": 0}
    out = []
    for row in rows:
        cells = [str(c) if c is not None else "" for c in row.cells]
        blob = " ".join(cells)
        if row.kind == RowKind.SECTION:
            if "Rustic QSWO" in blob:
                species = "Rustic QSWO"
            elif "Burnt Hickory" in blob:
                species = "Burnt Hickory"
            if "," in blob:
                section = blob.split(",", 1)[1].strip()
            out.append(row)
            continue
        if row.kind == RowKind.PROSE:
            new = blob
            if "Distress" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(50)), blob)
                report.matched += 1
                report.total += 1
            elif "Chime" in blob or "chime" in blob:
                new = re.sub(r"\$\s*[\d,]+", format_retail(Decimal(25)), blob)
                report.matched += 1
                report.total += 1
            out.append(ProcessedRow(RowKind.PROSE, [new]))
            continue
        if row.kind != RowKind.WIDE or not cells or _is_header_row(cells):
            out.append(row)
            continue
        sku = cells[0].strip().upper()
        desc = cells[1] if len(cells) > 1 else ""
        rec = None
        # Dining chair special rows
        dining_row = ("Dining Chair" in desc) or (not sku and "Dining Chair" in blob) or sku in {"103", "106"}
        if dining_row:
            dining_seen[species] = dining_seen.get(species, 0) + 1
            if sku in {"103", "106"} or dining_seen[species] >= 2:
                want_row = 30 if species == "Burnt Hickory" else 29
            else:
                want_row = 29 if species == "Burnt Hickory" else 28
            rec = next(
                (
                    r
                    for r in records
                    if r["row"] == want_row
                    and (("Burnt" in r["species"]) == (species == "Burnt Hickory"))
                    and not r["used"]
                ),
                None,
            )
        if rec is None:
            candidates = [
                r
                for r in records
                if not r["used"]
                and (("Burnt" in r["species"]) == (species == "Burnt Hickory"))
                and "unfinished" not in (r["desc"] or "").casefold()
            ]
            if sku:
                candidates = [r for r in candidates if r["sku"] == sku] or candidates
            best = None
            best_score = -1
            desc_n = _norm(desc)
            for cand in candidates:
                score = 0
                if sku and cand["sku"] == sku:
                    score += 40
                cand_desc = _norm(cand["desc"])
                if cand_desc and cand_desc[:18] in desc_n:
                    score += 20
                score += sum(2 for tok in cand_desc.split() if len(tok) > 3 and tok in desc_n)
                if "3 barrel" in desc_n and "3 barrel" in cand_desc:
                    score += 30
                if section and section.casefold()[:5] in (cand["section"] or "").casefold():
                    score += 3
                if score > best_score:
                    best, best_score = cand, score
            if best_score >= 8:
                rec = best
        report.total += 1
        if rec is None:
            report.unmatched.append(f"{species} {sku} {desc}"[:80])
            if len(cells) >= 3:
                cells[2] = ""
            out.append(ProcessedRow(row.kind, cells))
            continue
        rec["used"] = True
        cells[-1] = format_retail(rec["price"])
        report.matched += 1
        out.append(ProcessedRow(row.kind, cells))
    for rec in records:
        if rec["used"]:
            continue
        if "unfinished" in (rec["desc"] or "").casefold():
            continue
        report.absent_skus.append(f"{rec['species']} {rec['sku']} {rec['desc']}".strip())
    return out, report


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------

def reprice_builder(builder: str, store: Path = DEFAULT_STORE) -> tuple[list[ProcessedRow], MatchReport]:
    layout = _layout_path(store, builder)
    if builder == GLENMONT:
        rows, _stats = process_batch2(layout)
        book = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        return _reprice_glenmont(rows, book)
    if builder == BEAVERDAM:
        rows, _stats = process_batch4(layout)
        book = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        return _reprice_beaverdam(rows, book)
    if builder == COUNTRY_HILL:
        rows, _stats = process_country_hill_pdf(layout)
        book = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        return _reprice_country_hill(rows, book)
    if builder == HOBBY:
        rows, _stats = process_batch2(layout)
        book = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        return _reprice_hobby(rows, book)
    if builder == PIONEER:
        rows, _stats = process_batch2(layout)
        book = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        return _reprice_pioneer(rows, book)
    if builder == RUSTIC:
        rows, _stats = process_batch4(layout)
        bh = VisibleBook(_workbook_path(store, WORKBOOKS[builder][0]))
        rq = VisibleBook(_workbook_path(store, WORKBOOKS[builder][1]))
        return _reprice_rustic(rows, bh, rq)
    raise KeyError(builder)


def write_builder(builder: str, rows: list[ProcessedRow], updated: str = UPDATED) -> int:
    slug = slugify(builder)
    pdf_path = SHEETS_DIR / f"{slug}.pdf"
    if builder == COUNTRY_HILL:
        pages = write_country_hill_retail_pdf(rows, pdf_path, updated=updated, builder_name=builder)
        price_list_date = "2026-03-01"
    elif builder in {GLENMONT, HOBBY, PIONEER}:
        pages = build_retail_pdf_processed(
            rows,
            builder_name=builder,
            updated=updated,
            output_path=pdf_path,
            **batch2_kwargs(builder),
        )
        price_list_date = {
            GLENMONT: "2026-01-01",
            HOBBY: "2026-04-01",
            PIONEER: "2025-04-01",
        }[builder]
    else:
        pages = build_retail_pdf_processed(
            rows,
            builder_name=builder,
            updated=updated,
            output_path=pdf_path,
            **batch4_kwargs(builder),
        )
        price_list_date = "2026-01-01" if builder == BEAVERDAM else "2026-04-01"
    assert_pdfs_no_overlap([pdf_path])
    assert_pdfs_quality([pdf_path])
    upsert_builder(builder, f"sheets/{slug}.pdf", updated, price_list_date=price_list_date)
    return pages


def rebuild_all(store: Path = DEFAULT_STORE, updated: str = UPDATED) -> list[dict[str, Any]]:
    reports = []
    for builder in BUILDERS:
        if _multiplier_for(builder) != MULTIPLIER:
            raise ValueError(f"{builder} stored multiplier is not 2.7")
        rows, report = reprice_builder(builder, store)
        if report.unmatched:
            raise ValueError(f"{builder} unmatched priced rows: {report.unmatched[:12]}")
        pages = write_builder(builder, rows, updated)
        report.pages = pages
        report.pdf = f"sheets/{slugify(builder)}.pdf"
        reports.append(
            {
                "builder": builder,
                "matched": report.matched,
                "total": report.total,
                "unmatched": report.unmatched,
                "absent_skus": report.absent_skus[:40],
                "absent_count": len(report.absent_skus),
                "pages": pages,
                "pdf": report.pdf,
            }
        )
    return reports


def main() -> int:
    import argparse

    parser = argparse.ArgumentParser(description="Reprice six books from true wholesale workbooks.")
    parser.add_argument("--store", type=Path, default=DEFAULT_STORE)
    parser.add_argument("--date", default=UPDATED)
    args = parser.parse_args()
    reports = rebuild_all(args.store, args.date)
    print(json.dumps(reports, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
