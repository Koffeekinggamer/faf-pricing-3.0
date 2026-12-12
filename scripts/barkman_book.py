"""Barkman Furniture retail book from the visible dealer columns only.

Finished retail is ``ceil(visible_dealer_price * 2.7)`` once, using Decimal.
Hidden Barkman base-cost and markup columns are never read. Percentage
add-ons stay percentages. Dollar add-ons in notes scale once. Empty cells
stay blank.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.finished_only import drop_unfinished_note_text
from scripts.retail_text import strip_call_for_contact_phrases

BUILDER_NAME = "Barkman Furniture"
PDF_NAME = "Barkman_Furniture.pdf"
MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-12"
PRICE_LIST_DATE = "2026-06-01"
ELLISON_EFFECTIVE = "Effective August 2026."
QUICK_SHIP_NOTE = (
    "In-stock program effective June 1, 2026. 2 week production. Choice of color."
)

_SOURCE_DIR = Path(os.environ.get("BARKMAN_SOURCE_DIR", "/cursor/stores/bot"))
MASTER_NAME = "Barkman_Furniture_clean_BF_2026_Master_Pricelist_0526.xlsx"
ELLISON_NAME = "Barkman_Furniture_clean_BF_2026_Ellison_Office_Pricelist_1126.xlsx"
QUICK_NAME = "Barkman_Furniture_clean_BF_2026_Quick_Ship_Pricelist_0526.xlsx"

MASTER_BEFORE_ELLISON = (
    "Provincial Cottage",
    "Christy",
    "Rippleback",
    "Bristol",
    "Chelsea",
    "Salem",
    "Studio",
    "Astoria",
    "Bergen",
    "Jefferson",
    "Summit",
    "Verano",
    "Sawyer",
    "Carter",
    "Marshall",
    "Kenton",
    "Kiona",
    "Conway",
    "Houston",
    "Burrow",
    "Abilene",
    "Delta",
    "Celina",
    "Live Edge Tops & Servers",
    "Live Edge Bar",
    "Straight Edge Bar",
    "Brooklyn & Baylor",
    "SelecTable SE Tops",
    "SelecTable Round Tops",
    "Selectable Bases",
    "Chairs",
    "Chesapeaka",
    "Waterford",
    "Berkeley",
    "Bergen Bd",
    "Halley",
    "Oakley",
    "Arlington",
    "Highland",
    "Occasionals & Home Ent.",
    "Omni Office",
    "SoHo Office",
    "Christy, Patterson, Dawsyn",
    "Glendora Office",
    "Albany Office",
    "Camden Office",
    "Magnolia Office",
)
MASTER_AFTER_ELLISON = (
    "Boat Shelves",
    "Bryson Wine Rack",
    "Create A Credenza",
    "CYOT",
    "Farmhouse",
    "Greyson",
    "Nevada",
    "Urban Essence",
)
ELLISON_SHEETS = ("Bookcases", "Hutch Tops", "Cabinets", "Desks")
QUICK_SHEETS = (
    "Christy",
    "Houston",
    "Jefferson & Bryson Wine Rack",
    "Live Edge & Chairs",
    "Steel Bases",
    "Urban Essence",
)
PROGRAM_SHEETS = frozenset({"Create A Credenza", "CYOT", "Greyson", "Nevada"})

_SKIP_HEADER = re.compile(
    r"(?i)barkman\s+markup|\bwholesale\b|\bcost\b|addit\.?\s*options?"
)
_DIM_RE = re.compile(
    r"(?i)(?:"
    r"\d+\s*[\"”']\s*[wdh]\b|"
    r"\d+\s*[wdh]\s*x\b|"
    r"\d+\s*x\s*\d|"
    r"\bround\s*x\b|"
    r"\bseat\s*:|"
    r"\barm\s*:|"
    r"\bclosed\s*:|"
    r"\bopen\s*:|"
    r"\bweight\b|"
    r"height range|"
    r"depth will vary|"
    r"top depth|shelf depth"
    r")"
)
_NOTE_RE = re.compile(
    r"(?i)(?:"
    r"priced as|required per|not included|headboard not|"
    r"tempered glass|\badd\b|leaves|between wings|custom size|"
    r"available in|shown in|if using|\byards\b|com info|"
    r"four legs|one base|two bases|includes all|center support|"
    r"must be ordered|will vary|glass top"
    r")"
)
_LETTER_SKU_RE = re.compile(r"^[A-Z]{1,6}(?:-[A-Z0-9]{1,12})+$", re.I)
_EMBEDDED_SKU_RE = re.compile(r"\b(\d{3,5}-\d{2,}(?:-[A-Z0-9]+)*)\b", re.I)
_DOLLAR_RE = re.compile(r"\$\s*(\d{1,3}(?:,\d{3})*|\d+)(?:\.(\d{1,2}))?")
_PLAIN_NUM_RE = re.compile(r"^\$?\s*(\d{1,3}(?:,\d{3})*|\d+)(?:\.(\d{1,2}))?$")
_FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealer\b|markup|multiplier|call\s+for|contact|"
    r"225\s*%|discontinued|\bphone\b|\bfax\b|e-?mail|@|\u2014|\u2013",
    re.I,
)
_PAGE_REF_RE = re.compile(r"(?i)see\s+pages?\s*[\d\-\s,]+")


@dataclass
class Item:
    sku: str
    description: str
    prices: list[str]


@dataclass
class Section:
    title: str
    headers: list[str]
    items: list[Item] = field(default_factory=list)
    intro: list[str] = field(default_factory=list)
    footer: list[str] = field(default_factory=list)
    price_cols: list[int] = field(default_factory=list)


def format_retail(amount: Decimal) -> str:
    """Ceil finished dealer price times 2.7 to the next whole dollar."""
    if amount <= 0:
        return ""
    retail = (amount * MULTIPLIER).to_integral_value(ROUND_CEILING)
    return f"${int(retail):,}"


def scale_dollar_text(text: str) -> str:
    """Scale each wholesale dollar amount in prose once. Percents are untouched."""

    def repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(f"{whole}.{cents}") if cents else Decimal(whole)
        shown = format_retail(amount)
        return shown or match.group(0)

    return _DOLLAR_RE.sub(repl, text)


def _collapse(text: str) -> str:
    return re.sub(r"[ \t]+", " ", text.replace("\u00a0", " ")).strip()


def _as_text(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return str(value).strip()


def scrub_customer_text(text: str) -> str:
    """Drop wholesale, contact, and markup wording. Keep product words."""
    if not text:
        return ""
    raw = str(text).replace("\u2014", "-").replace("\u2013", "-").replace("\u2011", "-")
    raw = raw.replace("Wireless Phone Charger", "Wireless Charger")
    raw = raw.replace("wireless phone charger", "Wireless Charger")
    raw = re.sub(r"(?i)\bphone charger\b", "Charger", raw)
    kept: list[str] = []
    for line in raw.splitlines():
        line = _collapse(line)
        if not line:
            continue
        line = _PAGE_REF_RE.sub("", line)
        line = re.sub(r"(?i)prices\s+subject\s+to\s+change\s+without\s+notice", "", line)
        line = re.sub(r"(?i)\bapproximate\s+weight\s*:\s*", "Weight ", line)
        line = re.sub(r"(?i)\bapproximate(?:ly)?\b", "", line)
        line = re.sub(r"(?i)\bapprox\.?\b", "", line)
        line = strip_call_for_contact_phrases(line)
        line = drop_unfinished_note_text(line)
        line = re.sub(r"(?i)\bwholesale\b", "", line)
        line = re.sub(r"(?i)\bdealer\b", "", line)
        line = re.sub(r"(?i)\bmarkup\b", "", line)
        line = re.sub(r"(?i)\bmultiplier\b", "", line)
        line = re.sub(r"(?i)225\s*%", "", line)
        line = re.sub(r"(?i)\bdiscontinued\b", "", line)
        line = re.sub(r"(?i)barkman\s+markup", "", line)
        line = re.sub(r"\s{2,}", " ", line).strip(" -;,.")
        if not line or re.search(r"\.{4,}", line):
            continue
        if _FORBIDDEN_RE.search(line):
            continue
        line = scale_dollar_text(line)
        if line and not _FORBIDDEN_RE.search(line):
            kept.append(line)
    return "\n".join(kept)


def _percent_from_fraction(value: float) -> str:
    pct = Decimal(str(value)) * Decimal(100)
    if pct == pct.to_integral_value():
        return f"{int(pct)}%"
    text = format(pct.normalize(), "f").rstrip("0").rstrip(".")
    return f"{text}%"


def _percent_phrase(text: str) -> str:
    match = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
    if not match:
        return ""
    num = match.group(1)
    if num.endswith(".0"):
        num = num[:-2]
    if re.search(r"(?i)\badd\b", text):
        return f"Add {num}%"
    return f"{num}%"


def _classify(value: Any) -> tuple[str, Any]:
    if value is None or isinstance(value, bool):
        return "empty", None
    if isinstance(value, (int, float)):
        if value <= 0:
            return "empty", None
        if 0 < float(value) < 1:
            return "percent", _percent_from_fraction(float(value))
        return "money", Decimal(str(value))
    text = _collapse(str(value))
    if not text:
        return "empty", None
    if re.fullmatch(r"(?i)n/?a|-+", text):
        return "na", None
    if re.search(r"(?i)call\s+for|contact", text):
        return "forbidden", None
    if re.fullmatch(r"(?i)no\s+upcharge", text):
        return "note", "No upcharge"
    phrase = _percent_phrase(text)
    if phrase and "$" not in text:
        return "percent", phrase
    match = _PLAIN_NUM_RE.fullmatch(text.replace(" ", ""))
    if match and "$" in text or (match and re.fullmatch(r"[\d,]+(?:\.\d+)?", text.replace(" ", "").replace("$", ""))):
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(f"{whole}.{cents}") if cents else Decimal(whole)
        if amount > 1:
            return "money", amount
    if _DIM_RE.search(text) or ('"' in text and re.search(r"\d", text)):
        return "size", text
    return "label", text


def _hidden_indexes(ws: Worksheet) -> set[int]:
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        if letter is None:
            continue
        # A range like "B:E" is not used by these workbooks; letters are single.
        if ":" in str(letter):
            continue
        hidden.add(column_index_from_string(str(letter)) - 1)
    return hidden


def _matrix(ws: Worksheet) -> tuple[list[tuple[Any, ...]], set[int]]:
    hidden = _hidden_indexes(ws)
    rows = [
        tuple(row)
        for row in ws.iter_rows(
            min_row=1,
            max_row=ws.max_row or 1,
            max_col=ws.max_column or 1,
            values_only=True,
        )
    ]
    return rows, hidden


def _cell(row: tuple[Any, ...], index: int, hidden: set[int]) -> Any:
    if index in hidden:
        raise AssertionError(
            f"refusing hidden column {get_column_letter(index + 1)}"
        )
    if index < 0 or index >= len(row):
        return None
    return row[index]


def _filled_indexes(row: tuple[Any, ...], hidden: set[int]) -> list[int]:
    found: list[int] = []
    for index, value in enumerate(row):
        if index in hidden:
            continue
        if _as_text(value):
            found.append(index)
    return found


def _display_header(text: str) -> str:
    raw = _collapse(text.replace("\n", " "))
    raw = raw.replace("Finsh", "Finish").replace("finsh", "finish")
    low = raw.lower()
    if "paint" in low:
        return "Paint\n90 Sheen" if "90" in low else "Paint"
    if "2-tone" in low or "2 tone" in low or "two tone" in low or "two-tone" in low:
        if "60" in low or "commercial" in low:
            return "2-Tone\n60 Sheen\nCommercial"
        return "2-Tone"
    parts = [part.strip() for part in raw.split(",") if part.strip()]
    if len(parts) <= 1:
        return raw
    lines: list[str] = []
    buf: list[str] = []
    for part in parts:
        trial = ", ".join(buf + [part])
        if buf and len(trial) > 22:
            lines.append(", ".join(buf) + ",")
            buf = [part]
        else:
            buf.append(part)
    if buf:
        lines.append(", ".join(buf))
    return "\n".join(lines[:6])


def _price_columns(row: tuple[Any, ...], hidden: set[int]) -> tuple[list[int], list[str]]:
    cols: list[int] = []
    headers: list[str] = []
    for index, value in enumerate(row):
        if index == 0 or index in hidden or not isinstance(value, str):
            continue
        if not value.strip() or _SKIP_HEADER.search(value):
            continue
        cols.append(index)
        headers.append(_display_header(value))
    return cols, headers


def _heading(value: Any) -> tuple[str, list[str]]:
    if value is None:
        return "", []
    names: list[str] = []
    notes: list[str] = []
    for line in str(value).splitlines():
        line = _collapse(line).strip(" .")
        if not line:
            continue
        if re.search(
            r"(?i)subject to change|wholesale|price list|barkman markup|see pages?",
            line,
        ):
            continue
        if re.fullmatch(r"\d{3,5}", line):
            continue
        cleaned = scrub_customer_text(line)
        if not cleaned:
            continue
        if len(cleaned) > 48 or cleaned.startswith("("):
            notes.append(cleaned.strip("() "))
        else:
            names.append(cleaned)
    return " ".join(names).strip(), [note for note in notes if note]


def _is_spec(text: str) -> bool:
    return bool(text and (_DIM_RE.search(text) or _NOTE_RE.search(text)))


def _is_pure_spec(text: str) -> bool:
    """Weight, note, or dimension line rather than a priced product title.

    Names such as ``14 x 60 Live Edge Bench Top`` or ``60" Desk`` contain a
    size and still need to open an item. A pure size line does not.
    """
    if not text:
        return False
    if re.search(r"(?i)\bweight\b", text):
        return True
    if _NOTE_RE.search(text):
        return True
    cleaned = re.sub(
        r"(?i)\d+\s+\d+/\d+|\d+\s*[\"”']\s*[wdh]?\b|\b[wdh]\b|\bx\b|\bround\b",
        " ",
        text,
    )
    return not re.search(r"[A-Za-z]{3,}", cleaned)


def _split_sku(text: str) -> tuple[str, str] | None:
    compact = re.sub(r"\s*-\s*", "-", _collapse(text))
    if not compact:
        return None
    if _LETTER_SKU_RE.fullmatch(compact):
        return compact, ""
    match = re.match(r"^([A-Z0-9]+(?:-[A-Z0-9]+)*)\s*(.*)$", compact, re.I)
    if not match or not re.search(r"\d", match.group(1)):
        return None
    sku, rest = match.group(1), match.group(2).strip()
    if re.fullmatch(r"\d{1,4}", sku) and rest and not re.match(r"(?i)in\s+", rest):
        return None
    if rest and len(sku) <= 4 and "-" not in sku and re.search(
        r"(?i)\b(table|chair|desk|bed|buffet|hutch|server|top|base|shelf|unit)\b",
        rest,
    ):
        return None
    rest = re.sub(r"(?i)^in\s+", "", rest).strip()
    return sku, rest


def _is_header_blob(row: tuple[Any, ...], hidden: set[int]) -> bool:
    parts = [
        _as_text(_cell(row, index, hidden))
        for index in range(len(row))
        if index not in hidden
    ]
    blob = " ".join(part for part in parts if part).lower()
    return (
        "subject to change" in blob
        or "wholesale price list" in blob
        or "barkman markup" in blob
        or "quick ship wholesale" in blob
    )


def _is_sku_row(row: tuple[Any, ...], hidden: set[int]) -> bool:
    filled = _filled_indexes(row, hidden)
    if filled != [0]:
        return False
    text = _as_text(_cell(row, 0, hidden))
    if _is_spec(text) or _is_header_blob(row, hidden):
        return False
    return _split_sku(text) is not None


def _is_anchor(row: tuple[Any, ...], hidden: set[int], price_cols: list[int]) -> bool:
    if _is_header_blob(row, hidden) or _is_sku_row(row, hidden):
        return False
    text = _as_text(_cell(row, 0, hidden))
    if _is_pure_spec(text):
        return False
    signal = False
    for col in price_cols:
        kind, _payload = _classify(_cell(row, col, hidden))
        if kind in {"money", "percent", "na", "label", "note", "size"}:
            signal = True
            break
    return bool(signal and text)


def _row_kind(
    row: tuple[Any, ...], hidden: set[int], price_cols: list[int]
) -> str:
    if not _filled_indexes(row, hidden):
        return "blank"
    if _is_header_blob(row, hidden):
        return "header"
    if _is_sku_row(row, hidden):
        return "sku"
    if _is_anchor(row, hidden, price_cols):
        return "anchor"
    return "text"


def _next_kind(
    matrix: list[tuple[Any, ...]],
    start: int,
    hidden: set[int],
    price_cols: list[int],
) -> str:
    for index in range(start, len(matrix)):
        kind = _row_kind(matrix[index], hidden, price_cols)
        if kind != "blank":
            return kind
    return "blank"


def _embedded_sku(text: str) -> str:
    match = _EMBEDDED_SKU_RE.search(text)
    return match.group(1) if match else ""


def _shares_merge(
    merges: list[Any], anchor_row: int, excel_row: int, price_cols: list[int]
) -> bool:
    if excel_row <= anchor_row:
        return False
    wanted = {col + 1 for col in price_cols}
    for merged in merges:
        if merged.min_col != merged.max_col or merged.min_col not in wanted:
            continue
        if merged.min_row == anchor_row and merged.min_row <= excel_row <= merged.max_row:
            return True
    return False


def _take_prices(item: dict[str, Any], row: tuple[Any, ...], hidden: set[int]) -> None:
    for col in item["cols"]:
        if col in item["closed"]:
            continue
        kind, payload = _classify(_cell(row, col, hidden))
        if kind == "money":
            item["prices"][col] = format_retail(payload)
            item["closed"].add(col)
        elif kind == "percent":
            item["prices"][col] = str(payload)
            item["closed"].add(col)
        elif kind == "note":
            item["prices"][col] = str(payload)
            item["closed"].add(col)
        elif kind in {"na", "forbidden"}:
            item["prices"][col] = ""
            item["closed"].add(col)
        elif kind == "size":
            cleaned = scrub_customer_text(str(payload))
            if cleaned:
                item["specs"].append(cleaned)
        elif kind == "label":
            cleaned = scrub_customer_text(str(payload))
            if cleaned and cleaned not in item["labels"]:
                item["labels"].append(cleaned)


def _add_text(bucket: list[str], text: str) -> None:
    cleaned = scrub_customer_text(text)
    if cleaned and cleaned not in bucket:
        bucket.append(cleaned)


def _finalize(item: dict[str, Any], cols: list[int]) -> Item | None:
    names = list(item["names"])
    for label in item["labels"]:
        if label not in names:
            names.append(label)
    specs = list(item["specs"])
    if item["caption"]:
        caption = scrub_customer_text(item["caption"])
        if caption and caption not in specs and caption not in names:
            specs.insert(0, caption)
    description = "\n".join(names)
    if specs:
        description = f"{description}\n" + "\n".join(specs) if description else "\n".join(specs)
    prices = [item["prices"].get(col, "") for col in cols]
    if not item["sku"] and not description.strip() and not any(prices):
        return None
    return Item(item["sku"], description.strip(), prices)


def _drop_empty_columns(section: Section) -> Section:
    if not section.items or not section.headers:
        return section
    keep = [
        index
        for index in range(len(section.headers))
        if any((item.prices[index] or "").strip() for item in section.items if index < len(item.prices))
    ]
    if not keep:
        keep = [0]
    section.headers = [section.headers[index] for index in keep]
    for item in section.items:
        item.prices = [item.prices[index] if index < len(item.prices) else "" for index in keep]
    if section.price_cols:
        section.price_cols = [
            section.price_cols[index] for index in keep if index < len(section.price_cols)
        ]
    return section


def parse_standard_sheet(ws: Worksheet, *, title_prefix: str = "") -> list[Section]:
    """Parse a standard collection sheet using visible price columns only."""
    matrix, hidden = _matrix(ws)
    if not matrix:
        return []
    price_cols, headers = _price_columns(matrix[0], hidden)
    if not price_cols:
        raise RuntimeError(f"{ws.title}: no visible price columns")
    base, notes = _heading(_cell(matrix[0], 0, hidden))
    if not base:
        base = ws.title
    if title_prefix and title_prefix.lower() not in base.lower():
        base = f"{title_prefix}: {base}"
    sections: list[Section] = []
    current = Section(base, headers, intro=list(notes), price_cols=list(price_cols))
    pending_sku = ""
    pending_caption = ""
    item: dict[str, Any] | None = None

    def close_item() -> None:
        nonlocal item
        if item is None:
            return
        finalized = _finalize(item, item["cols"])
        if finalized is not None:
            current.items.append(finalized)
        item = None

    def start_section(title: str, cols: list[int], labels: list[str]) -> None:
        nonlocal current
        close_item()
        if current.items:
            sections.append(_drop_empty_columns(current))
        current = Section(title, labels, price_cols=list(cols))

    def open_item(row: tuple[Any, ...], excel_row: int, sku: str, caption: str) -> dict[str, Any]:
        created = {
            "sku": sku,
            "caption": caption,
            "names": [],
            "specs": [],
            "labels": [],
            "prices": {},
            "closed": set(),
            "cols": list(current.price_cols),
            "anchor": excel_row,
        }
        name = _as_text(_cell(row, 0, hidden))
        if name:
            created["names"].extend(
                part for part in scrub_customer_text(name).split("\n") if part
            )
        _take_prices(created, row, hidden)
        return created

    for index in range(1, len(matrix)):
        row = matrix[index]
        kind = _row_kind(row, hidden, current.price_cols)
        excel_row = index + 1
        if kind == "blank":
            continue
        if kind == "header":
            close_item()
            pending_sku = ""
            pending_caption = ""
            blob = " ".join(
                _as_text(_cell(row, col, hidden))
                for col in range(len(row))
                if col not in hidden
            ).lower()
            if "subject to change" in blob or "mattress" in blob:
                title, extra = _heading(_cell(row, 0, hidden))
                title = title or base
                if title_prefix and title_prefix.lower() not in title.lower():
                    title = f"{title_prefix}: {title}"
                found_cols: list[int] = []
                found_labels: list[str] = []
                for col in price_cols:
                    value = _cell(row, col, hidden)
                    if isinstance(value, str) and value.strip() and not _SKIP_HEADER.search(value):
                        found_cols.append(col)
                        found_labels.append(_display_header(value))
                if found_cols:
                    start_section(title, found_cols, found_labels)
                else:
                    start_section(title, [price_cols[0]], ["Price"])
                current.intro.extend(extra)
                base = title
            continue
        if kind == "sku":
            close_item()
            sku, caption = _split_sku(_as_text(_cell(row, 0, hidden))) or ("", "")
            pending_sku, pending_caption = sku, caption
            continue
        if kind == "anchor":
            close_item()
            item = open_item(row, excel_row, pending_sku, pending_caption)
            pending_sku = ""
            pending_caption = ""
            continue
        text = _as_text(_cell(row, 0, hidden))
        if item is not None and not text:
            _take_prices(item, row, hidden)
            continue
        if item is not None:
            nxt = _next_kind(matrix, index + 1, hidden, current.price_cols)
            if _is_spec(text):
                _add_text(item["specs"], text)
                _take_prices(item, row, hidden)
                continue
            embedded = _embedded_sku(text)
            if embedded and _shares_merge(
                list(ws.merged_cells.ranges), item["anchor"], excel_row, current.price_cols
            ):
                parent_prices = dict(item["prices"])
                parent_closed = set(item["closed"])
                parent_anchor = item["anchor"]
                close_item()
                visible = scrub_customer_text(_EMBEDDED_SKU_RE.sub("", text))
                item = {
                    "sku": embedded,
                    "caption": "",
                    "names": [part for part in visible.split("\n") if part],
                    "specs": [],
                    "labels": [],
                    "prices": parent_prices,
                    "closed": parent_closed,
                    "cols": list(current.price_cols),
                    "anchor": parent_anchor,
                }
                continue
            if item["specs"] and nxt == "sku":
                title = scrub_customer_text(text).replace("\n", " ")
                if title:
                    start_section(f"{base}: {title}", list(current.price_cols), list(current.headers))
                continue
            if item["specs"]:
                _add_text(item["specs"], text)
            else:
                _add_text(item["names"], text)
            _take_prices(item, row, hidden)
            continue
        if text and not _is_spec(text):
            nxt = _next_kind(matrix, index + 1, hidden, current.price_cols)
            if nxt in {"sku", "anchor"}:
                title = scrub_customer_text(text).replace("\n", " ")
                if title:
                    start_section(f"{base}: {title}", list(current.price_cols), list(current.headers))
        elif text:
            cleaned = scrub_customer_text(text)
            if cleaned:
                current.footer.append(cleaned)
    close_item()
    if current.items:
        sections.append(_drop_empty_columns(current))
    return [section for section in sections if section.items]


def _program_header(
    matrix: list[tuple[Any, ...]], hidden: set[int]
) -> tuple[int, dict[str, int]] | None:
    for index, row in enumerate(matrix[:25]):
        labels: dict[str, int] = {}
        for col in range(len(row)):
            if col in hidden:
                continue
            key = _collapse(_as_text(_cell(row, col, hidden))).lower()
            if key in {"sku#", "sku"}:
                labels["sku"] = col
            elif key == "description":
                labels["desc"] = col
            elif key == "price":
                labels["price"] = col
            elif key in {"comments", "comment", "size", "notes"}:
                labels["notes"] = col
        if "sku" in labels and "price" in labels:
            if labels["price"] in hidden:
                raise AssertionError("program price column is hidden")
            return index, labels
    return None


def parse_program_sheet(ws: Worksheet) -> list[Section]:
    matrix, hidden = _matrix(ws)
    found = _program_header(matrix, hidden)
    if found is None:
        raise RuntimeError(f"{ws.title}: no visible Sku/Price header")
    _header_index, labels = found
    base, notes = _heading(_cell(matrix[0], 0, hidden))
    corner = ""
    for col, value in enumerate(matrix[0]):
        if col in hidden or col == 0 or not isinstance(value, str):
            continue
        if len(value) > len(corner):
            corner = value
    corner_text = scrub_customer_text(corner)
    if corner_text:
        notes.append(corner_text)
    headers = ["Price"]
    if "notes" in labels:
        headers.append("Notes")
    title = base or ws.title
    current = Section(title, headers, intro=notes)
    sections: list[Section] = []

    def ensure_section(name: str) -> None:
        nonlocal current
        cleaned = scrub_customer_text(name).replace("\n", " ")
        if not cleaned:
            return
        titled = cleaned if cleaned.lower() in title.lower() else f"{title}: {cleaned}"
        if current.items or current.footer:
            sections.append(current)
            current = Section(titled, list(headers))
        else:
            current.title = titled

    # Group titles such as "2-Door Credenza" sit above the first Sku/Price
    # header. Walk the whole sheet and skip header rows instead of starting
    # after the first one.
    for row in matrix[1:]:
        sku = _as_text(_cell(row, labels["sku"], hidden)) if "sku" in labels else ""
        desc = _as_text(_cell(row, labels["desc"], hidden)) if "desc" in labels else ""
        price_value = _cell(row, labels["price"], hidden)
        notes_value = (
            _as_text(_cell(row, labels["notes"], hidden)) if "notes" in labels else ""
        )
        if _collapse(sku).lower() in {"sku#", "sku"} or _collapse(_as_text(price_value)).lower() == "price":
            continue
        kind, payload = _classify(price_value)
        if _collapse(_as_text(price_value)).lower() == "add":
            kind = "empty"
        if kind == "money":
            prices = [format_retail(payload)]
            if "notes" in labels:
                prices.append(scrub_customer_text(notes_value))
            description = scrub_customer_text(desc)
            sku_text, caption = _split_sku(sku) or ("", "")
            if not sku_text and sku and not _is_spec(sku):
                sku_text = scrub_customer_text(sku).replace("\n", " ")
            if caption:
                description = f"{description}\n{scrub_customer_text(caption)}".strip()
            current.items.append(Item(sku_text, description, prices))
            continue
        if kind == "note":
            prices = [str(payload)]
            if "notes" in labels:
                prices.append(scrub_customer_text(notes_value))
            current.items.append(Item("", scrub_customer_text(desc or sku), prices))
            continue
        texts = []
        for col in _filled_indexes(row, hidden):
            piece = scrub_customer_text(_as_text(_cell(row, col, hidden)))
            if piece:
                texts.append(piece.replace("\n", " "))
        if not texts:
            continue
        if len(texts) == 1:
            ensure_section(texts[0])
        else:
            current.footer.append(" | ".join(texts))
    if current.items or current.footer:
        sections.append(current)
    return _merge_same_title(
        [section for section in sections if section.items or section.footer]
    )


def parse_farmhouse_sheet(ws: Worksheet) -> list[Section]:
    matrix, hidden = _matrix(ws)
    title, notes = _heading(_cell(matrix[0], 0, hidden) if matrix else None)
    title = title or "Farmhouse Wall Units"
    main = Section(title, ["Species", "Price", "2-Tone", "Paint"], intro=notes)
    # Visible layout: A sku, B description, D species, G price, I 2-tone, J paint.
    columns = {"sku": 0, "desc": 1, "species": 3, "price": 6, "tone": 8, "paint": 9}
    for col in columns.values():
        if col in hidden:
            raise AssertionError(f"Farmhouse visible column {get_column_letter(col + 1)} is hidden")
    option_sections: list[Section] = []
    option: Section | None = None
    last_sku = ""

    def money_or_blank(value: Any) -> str:
        kind, payload = _classify(value)
        if kind == "money":
            return format_retail(payload)
        if kind == "note":
            return str(payload)
        return ""

    for row in matrix:
        species = _as_text(_cell(row, columns["species"], hidden))
        desc = _as_text(_cell(row, columns["desc"], hidden))
        sku = _as_text(_cell(row, columns["sku"], hidden))
        blob = f"{sku} {desc} {species}".lower()
        if "sku#" in blob or species.lower() == "species":
            continue
        if "puck light" in species.lower() or "optional" in desc.lower() or "upcharge" in desc.lower():
            label = scrub_customer_text(desc).replace("\n", " ") or "Options"
            option = Section(
                f"{title}: {label}",
                ["Puck Light", "RoughSawn"],
            )
            option_sections.append(option)
            continue
        price = money_or_blank(_cell(row, columns["price"], hidden))
        if option is not None and desc and price:
            rough = money_or_blank(_cell(row, columns["price"], hidden))
            puck = money_or_blank(_cell(row, columns["species"], hidden))
            # In the option block the puck price sits in D (species) and roughsawn in G.
            option.items.append(
                Item("", scrub_customer_text(desc).replace("\n", " "), [puck, rough])
            )
            continue
        if option is not None:
            continue
        if not price and not species:
            continue
        if sku and _split_sku(sku):
            last_sku = _split_sku(sku)[0]
        elif not sku:
            sku = ""
        else:
            last_sku = sku
        shown_sku = last_sku if not sku else (_split_sku(sku) or (sku, ""))[0]
        if not sku:
            shown_sku = last_sku
        tone = money_or_blank(_cell(row, columns["tone"], hidden))
        paint = money_or_blank(_cell(row, columns["paint"], hidden))
        if not price:
            continue
        main.items.append(
            Item(
                shown_sku,
                scrub_customer_text(desc),
                [scrub_customer_text(species), price, tone, paint],
            )
        )
    sections = [_drop_empty_columns(main)] if main.items else []
    sections.extend(section for section in option_sections if section.items)
    return sections


def _qs_label(text: str) -> str:
    key = _collapse(text).lower()
    labels = {
        "stain 2 tone": "Stain 2-Tone",
        "paint & stain 2 tone": "Paint & Stain",
        "paint and stain 2 tone": "Paint & Stain",
        "standard finish": "Standard Finish",
        "standard paint": "Standard Paint",
        "standard stain": "Standard Stain",
    }
    return labels.get(key, scrub_customer_text(text).replace("\n", " "))


def _merge_same_title(sections: list[Section]) -> list[Section]:
    """Join a collection that repeats its banner between page breaks."""
    merged: list[Section] = []
    for section in sections:
        previous = merged[-1] if merged else None
        if previous is None or previous.title != section.title:
            merged.append(section)
            continue
        for label in section.headers:
            if label not in previous.headers:
                previous.headers.append(label)
                for existing in previous.items:
                    existing.prices.append("")
        for item in section.items:
            by_label = dict(zip(section.headers, item.prices))
            item.prices = [by_label.get(label, "") for label in previous.headers]
            previous.items.append(item)
        previous.footer.extend(section.footer)
    return merged


def parse_quick_ship_sheet(ws: Worksheet) -> list[Section]:
    matrix, hidden = _matrix(ws)
    forbidden = {column_index_from_string(letter) - 1 for letter in ("E", "G", "H")}
    if not forbidden.issubset(hidden):
        missing = sorted(forbidden - hidden)
        raise AssertionError(
            f"{ws.title}: expected hidden Quick Ship columns, missing "
            + ", ".join(get_column_letter(index + 1) for index in missing)
        )
    sections: list[Section] = []
    current: Section | None = None
    item: dict[str, Any] | None = None
    fabric = False
    fabric_lines: list[str] = []
    standard_names: list[str] = []
    crypton_names: list[str] = []
    leather_names: list[str] = []
    crypton_price = ""
    leather_price = ""
    group = "standard"

    def flush_item() -> None:
        nonlocal item
        if item is None or current is None:
            item = None
            return
        names = [part for part in item["names"] if part]
        specs = [part for part in item["specs"] if part]
        description = "\n".join(names)
        if specs:
            description = f"{description}\n" + "\n".join(specs) if description else "\n".join(specs)
        prices = [item["values"].get(label, "") for label in current.headers]
        if item["sku"] or description.strip() or any(prices):
            current.items.append(Item(item["sku"], description.strip(), prices))
        item = None

    def start_section(title: str) -> None:
        nonlocal current
        flush_item()
        cleaned = scrub_customer_text(title).replace("\n", " ")
        if not cleaned:
            return
        if not cleaned.lower().startswith("quick ship"):
            cleaned = f"Quick Ship: {cleaned}"
        if current and current.items:
            sections.append(_drop_empty_columns(current))
        elif current and not current.items:
            current.title = cleaned
            return
        current = Section(cleaned, [])

    def ensure_header(label: str) -> None:
        if current is None or not label:
            return
        if label not in current.headers:
            current.headers.append(label)
            for existing in current.items:
                existing.prices.append("")

    for row in matrix:
        values = {
            index: _cell(row, index, hidden)
            for index in range(min(len(row), 8))
            if index not in hidden
        }
        texts = [_as_text(value) for value in values.values() if _as_text(value)]
        blob = " ".join(texts)
        low = blob.lower()
        if not texts:
            continue
        if (
            "quick ship wholesale" in low
            or "call for pricing" in low
            or "call for" in low
            or "subject to change" in low
            or "2 week production" in low
            or "customers choice of color" in low
        ):
            continue
        if "fabrics & leathers" in low or "fabrics and leathers" in low:
            flush_item()
            fabric = True
            continue
        if fabric:
            left = _as_text(values.get(0, ""))
            mid = _as_text(values.get(2, ""))
            amount = values.get(3)
            kind, payload = _classify(amount)
            priced = format_retail(payload) if kind == "money" else ""
            if mid and "crypton" in mid.lower():
                group = "crypton"
                if priced:
                    crypton_price = priced
                continue
            if mid and "leather" in mid.lower():
                group = "leather"
                if priced:
                    leather_price = priced
                continue
            if left and left.endswith(":") and "standard fabric" in left.lower():
                group = "standard"
            name = scrub_customer_text(left).replace("\n", " ")
            extra = scrub_customer_text(mid).replace("\n", " ")
            if name and not name.endswith(":"):
                standard_names.append(name)
            if extra and group == "crypton":
                crypton_names.append(extra)
            elif extra and group == "leather":
                leather_names.append(extra)
            continue
        col_a = _as_text(values.get(0, ""))
        col_b = values.get(1)
        col_c = _as_text(values.get(2, ""))
        col_d = _as_text(values.get(3, ""))
        col_f = values.get(5)
        sku_hit = _split_sku(col_a) if col_a else None
        b_kind, b_payload = _classify(col_b)
        if sku_hit and b_kind != "money":
            flush_item()
            if current is None:
                start_section(ws.title)
            sku, caption = sku_hit
            names = []
            for candidate in (caption, _as_text(col_b), col_c):
                cleaned = scrub_customer_text(candidate)
                if cleaned:
                    names.extend(part for part in cleaned.split("\n") if part)
            item = {"sku": sku, "names": names, "specs": [], "values": {}}
            continue
        if (
            col_a
            and sku_hit is None
            and b_kind != "money"
            and not col_c
            and not col_d
            and _classify(col_f)[0] != "money"
            and not _is_spec(col_a)
        ):
            start_section(col_a)
            continue
        if item is None or current is None:
            continue
        if b_kind == "money":
            ensure_header("As Shown")
            item["values"]["As Shown"] = format_retail(b_payload)
        elif _as_text(col_b) and _as_text(col_b).lower() not in {"as shown:", "as shown"}:
            cleaned = scrub_customer_text(_as_text(col_b))
            if cleaned:
                item["specs"].append(cleaned)
        if col_c and not re.fullmatch(r"(?i)as shown:?", col_c):
            cleaned = scrub_customer_text(col_c)
            if cleaned and cleaned not in item["names"] and cleaned not in item["specs"]:
                item["specs"].append(cleaned)
        f_kind, f_payload = _classify(col_f)
        if f_kind == "money" and col_d and col_d.lower() not in {"in other colors", "add"}:
            label = _qs_label(col_d)
            if label:
                ensure_header(label)
                item["values"][label] = format_retail(f_payload)
    flush_item()
    if current and current.items:
        sections.append(_drop_empty_columns(current))
    sections = _merge_same_title(sections)
    if any((standard_names, crypton_names, leather_names, crypton_price, leather_price)):
        lines = []
        if standard_names:
            lines.append("Standard fabrics included: " + ", ".join(standard_names))
        if crypton_names or crypton_price:
            addon = f", add {crypton_price}" if crypton_price else ""
            names = ", ".join(crypton_names) if crypton_names else "Crypton fabrics"
            lines.append(f"Crypton fabrics{addon}: {names}")
        if leather_names or leather_price:
            addon = f", add {leather_price}" if leather_price else ""
            names = ", ".join(leather_names) if leather_names else "Leathers"
            lines.append(f"Leathers{addon}: {names}")
        if sections:
            sections[-1].footer.extend(line for line in lines if not _FORBIDDEN_RE.search(line))
        elif lines:
            sections.append(
                Section("Quick Ship: Fabrics", ["Note"], footer=lines, items=[])
            )
    return [section for section in sections if section.items or section.footer]


def parse_master_sheet(ws: Worksheet) -> list[Section]:
    if ws.title == "Farmhouse":
        return parse_farmhouse_sheet(ws)
    if ws.title in PROGRAM_SHEETS:
        return parse_program_sheet(ws)
    return parse_standard_sheet(ws)


def sections_to_rows(sections: list[Section]) -> list[ProcessedRow]:
    from scripts.pdf_table_layout import _row_looks_like_header

    rows: list[ProcessedRow] = []
    for section in sections:
        if not section.items and not section.footer:
            continue
        rows.append(ProcessedRow(RowKind.SECTION, [section.title]))
        for note in section.intro:
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
        if section.items and section.headers:
            header = ["SKU", "Description", *section.headers]
            rows.append(ProcessedRow(RowKind.WIDE, header))
            for item in section.items:
                data = [item.sku, item.description, *item.prices]
                guard = 0
                while _row_looks_like_header([str(cell) for cell in data]) and guard < 6:
                    for index in range(len(data) - 1, 1, -1):
                        if str(data[index]).strip():
                            extra = str(data[index]).strip()
                            data[1] = f"{data[1]}\n{extra}".strip()
                            data[index] = ""
                            break
                    guard += 1
                rows.append(ProcessedRow(RowKind.WIDE, data))
        for note in section.footer:
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
    return rows


def _require_sheet(book: Any, name: str) -> Worksheet:
    if name not in book.sheetnames:
        raise KeyError(f"missing sheet {name}")
    return book[name]


def build_barkman_rows(
    master_path: Path,
    ellison_path: Path,
    quick_path: Path,
) -> tuple[list[ProcessedRow], list[Section]]:
    sections: list[Section] = []
    master = openpyxl.load_workbook(master_path, data_only=True)
    try:
        for name in MASTER_BEFORE_ELLISON:
            sections.extend(parse_master_sheet(_require_sheet(master, name)))
        ellison = openpyxl.load_workbook(ellison_path, data_only=True)
        try:
            ellison_sections: list[Section] = []
            for name in ELLISON_SHEETS:
                ellison_sections.extend(
                    parse_standard_sheet(_require_sheet(ellison, name))
                )
            if ellison_sections:
                ellison_sections[0].intro.insert(0, ELLISON_EFFECTIVE)
            sections.extend(ellison_sections)
        finally:
            ellison.close()
        for name in MASTER_AFTER_ELLISON:
            sections.extend(parse_master_sheet(_require_sheet(master, name)))
    finally:
        master.close()
    quick = openpyxl.load_workbook(quick_path, data_only=True)
    try:
        quick_sections: list[Section] = []
        for name in QUICK_SHEETS:
            quick_sections.extend(parse_quick_ship_sheet(_require_sheet(quick, name)))
        if quick_sections:
            quick_sections[0].intro.insert(0, QUICK_SHIP_NOTE)
        sections.extend(quick_sections)
    finally:
        quick.close()
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [BUILDER_NAME]),
        ProcessedRow(RowKind.SUBHEAD, ["Effective June 1, 2026"]),
    ]
    # Ellison and Quick Ship need a lead heading before their first table.
    emitted: list[ProcessedRow] = []
    seen_ellison = False
    seen_quick = False
    body = sections_to_rows(sections)
    for row in body:
        if row.kind == RowKind.SECTION and row.cells:
            title = str(row.cells[0])
            if title.startswith("Ellison") and not seen_ellison:
                emitted.append(ProcessedRow(RowKind.SECTION, ["Ellison Office"]))
                seen_ellison = True
            if title.startswith("Quick Ship") and not seen_quick:
                emitted.append(ProcessedRow(RowKind.SECTION, ["Quick Ship"]))
                seen_quick = True
        emitted.append(row)
    rows.extend(emitted)
    return rows, sections


def audit_rows(rows: list[ProcessedRow]) -> list[str]:
    problems: list[str] = []
    for row in rows:
        for cell in row.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                problems.append(text.replace("\n", " ")[:180])
            if "\u2014" in text or "\u2013" in text:
                problems.append(f"dash in {text[:80]}")
    return problems


def find_spot(sections: list[Section], sku: str) -> list[Item]:
    hits: list[Item] = []
    for section in sections:
        for item in section.items:
            if item.sku == sku:
                hits.append(item)
    return hits


def prices_contain(prices: list[str], expected: list[str]) -> bool:
    index = 0
    for wanted in expected:
        while index < len(prices) and prices[index] != wanted:
            index += 1
        if index >= len(prices):
            return False
        index += 1
    return True


# Retail figures only. These are the customer prices, not dealer costs.
SPOT_CHECKS: tuple[tuple[str, tuple[str, ...], str], ...] = (
    ("2016-0501DT-60", ("$4,847", "$5,819", "$7,169", "$297", "$594"), "Trestle"),
    ("2014-0001DT-60", ("$3,119", "$3,456", "$4,091", "$297", "$594"), "Dining Table"),
    ("2005-0001DTBE-60", ("$5,778", "$7,817", "$8,546", "$297", "$594"), "Breadboard"),
    ("2000-0401SC", ("$918", "$972", "$972", "$95", "$176"), "Edinburgh"),
    ("1460LE", ("$1,580", "$1,944"), "Bench"),
    ("4444-020CK", ("$7,085", "$8,149", "$9,210", "Add 10%"), "Urban Essence"),
    ("WFF-FWU01-S2D33", ("$2,817", "$195", "$387"), "Farmhouse"),
    ("48CAC-2DR", ("$3,956",), "48\""),
    ("2436EBC", ("$1,661", "$1,931", "$2,282", "$149", "$297"), "Bookcase"),
)


def verify_spots(sections: list[Section]) -> list[str]:
    problems: list[str] = []
    for sku, expected, needle in SPOT_CHECKS:
        hits = find_spot(sections, sku)
        if not hits:
            problems.append(f"missing {sku}")
            continue
        if not any(prices_contain(item.prices, list(expected)) for item in hits):
            shown = [item.prices for item in hits[:3]]
            problems.append(f"{sku} prices {shown} != {expected}")
        if needle and not any(needle.lower() in item.description.lower() for item in hits):
            problems.append(f"{sku} description missing {needle}")
    ellison = [item.sku for section in sections for item in section.items]
    if "2448EBC" not in ellison:
        problems.append("missing 2448EBC")
    quick_titles = [section.title for section in sections if section.title.startswith("Quick Ship")]
    if not quick_titles:
        problems.append("missing Quick Ship section")
    return problems


def write_barkman_pdf(rows: list[ProcessedRow], output_path: Path, *, updated: str = UPDATED) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=BUILDER_NAME,
        updated=updated,
        output_path=output_path,
        empty_table_cells_as_dash=False,
        document_title="Barkman Furniture Retail Price List",
    )


def default_source_paths() -> tuple[Path, Path, Path]:
    return (
        _SOURCE_DIR / MASTER_NAME,
        _SOURCE_DIR / ELLISON_NAME,
        _SOURCE_DIR / QUICK_NAME,
    )


def main() -> None:
    master, ellison, quick = default_source_paths()
    rows, sections = build_barkman_rows(master, ellison, quick)
    spot_problems = verify_spots(sections)
    audit_problems = audit_rows(rows)
    print(f"sections={len(sections)} items={sum(len(s.items) for s in sections)} rows={len(rows)}")
    for section in sections:
        if section.items:
            print(f"  {len(section.items):4}  {section.title}")
    if spot_problems or audit_problems:
        for problem in spot_problems + audit_problems[:30]:
            print("PROBLEM", problem)
        raise SystemExit(1)
    repo = Path(__file__).resolve().parent.parent
    output = repo / "sheets" / PDF_NAME
    pages = write_barkman_pdf(rows, output)
    print(f"wrote {output} pages={pages} bytes={output.stat().st_size}")


if __name__ == "__main__":
    main()
