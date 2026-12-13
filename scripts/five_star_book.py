"""Five Star Tables retail book.

The dining and saw-marked workbooks are two-up: each sheet row holds two
independent products, and each block has a hidden wholesale mirror beside the
visible formula columns. This reader walks one block at a time and prices the
visible formula once (or the mirror cell that formula points at). It never
emits both.

Retail is ``ceil(finished_wholesale * multiplier)`` with Decimal. Percent
adders stay percentages. Empty price cells stay blank.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path
from typing import Any, Iterable

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import transform_text_prices

BUILDER_NAME = "Five Star Tables"
MULTIPLIER_DEFAULT = 2.7
PRICE_LIST_DATE = "2026-05-01"
UPDATED = "2026-12-12"
DOC_TITLE = "Five Star Tables Effective May 1, 2026"

WOOD_HEADERS = (
    "Oak",
    "Cherry",
    "Maple",
    "Brown Maple",
    "Rustic Cherry",
    "Hickory",
    "QSWO",
    "Elm",
)
_WOOD_KEYS = {name.casefold() for name in WOOD_HEADERS}

_SIMPLE_RE = re.compile(
    r"^=(?P<col>[A-Z]+)(?P<row>\d+)\*\(1\+\$D\$(?P<m>\d+)\)\+\$D\$(?P<a>\d+)$"
)
_MROUND_RE = re.compile(
    r"^=MROUND\((?P<col>[A-Z]+)(?P<row>\d+)\*\(1\+\$D\$(?P<m>\d+)\)\+\$D\$(?P<a>\d+),(?P<mult>\d+)\)$"
)
_ROUND_RE = re.compile(
    r"^=ROUND\((?P<col>[A-Z]+)(?P<row>\d+)\*\(1\+\$D\$(?P<m>\d+)\)\+\$D\$(?P<a>\d+),(?P<digits>\d+)\)$"
)

_DROP_RE = re.compile(
    r"wholesale|\bmark\s*up\b|\bmarkup\b|\bmultiplier\b|\bnet\s*30\b|"
    r"\bpast\s+due\b|\bterms\s*:|\bunfinished\b|\bdiscontinued\b|"
    r"\bcall\s+for\b|\bplease\s+call\b|\bcontact\s+us\b|"
    r"not listed in our catalog|desk chairs\s*&\s*rockers",
    re.I,
)
_NOTE_RE = re.compile(
    r"\b(?:add|deduct)\b|additional leaves|not available|prices for|prices reflect|"
    r"customized|standard features|special table|pub height|for pub|"
    r"table top shape|self.store|no skirting|aprons not|top is standard|"
    r"for bar chairs|for arms on|two-?\s*toning|fabric seats|leather seats|"
    r"\bpainting\b|\bglaze\b|end extension|center insert|"
    r"included in (?:the )?prices|twisted\s*&|priced in|wood species|"
    r"hickory\s*&\s*rustic|rollers on bottom|without swivel|"
    r"all 2-toning|special stain|fancy claw|per foot|per drawer|per chair|"
    r"metal slides|drop legs",
    re.I,
)
_HEADER_RE = re.compile(
    r"^(?:"
    r"solid(?:\s+top)?|drops?|side|arm|"
    r"\d+\s*&\s*\d+\s*(?:leaves|leaf)|\d+\s*-\s*\d+\s*(?:leaves|leaf)|"
    r"\d+\s*&\s*\d+|\d+\s*-\s*\d+\"?|"
    r"\d+\s*-\s*\d+\"\s*(?:leaves|leaf)|\d+\"\s*(?:leaves|leaf)|"
    r"\d+\s*(?:leaves|leaf)|(?:leaves|leaf)|"
    r"karlisle|empire|jericho|"
    r"oak|cherry|maple|brown maple|rustic cherry|hickory|qswo|elm"
    r")$",
    re.I,
)
_SECTION_RE = re.compile(
    r"^(?:quick ship|double pedestal tables|single pedestal tables|"
    r"drop leaf tables|chairs|benches|child\s*/\s*youth chairs|"
    r"single pedestals|leg tables?|specialty tables|dining tables|saw marked)$",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued)\b|"
    r"net\s*30|call\s+for|contact\s+us|[\u2013\u2014]",
    re.I,
)
_SIZE_RE = re.compile(r'\d+\s*(?:"|in)\s*x|\d+\s*x\s*\d+', re.I)
_BULLET_RE = re.compile(r"^[\s\u2022\u00b7\-]+")


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    """Opt-in PDF flags. Shared builder defaults stay unchanged."""
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
    }


def retail_ceil(amount: Decimal, multiplier: Decimal | float | str | None = None) -> int:
    """Whole dollars: ceil(amount x multiplier) with Decimal."""
    mult = Decimal(str(MULTIPLIER_DEFAULT if multiplier is None else multiplier))
    return int((amount * mult).to_integral_value(rounding=ROUND_UP))


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if value == int(value):
            return Decimal(int(value))
        quant = Decimal(str(value)).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
        return quant
    if isinstance(value, Decimal):
        return value
    return None


def _mround(amount: Decimal, multiple: Decimal) -> Decimal:
    if multiple == 0:
        return amount
    steps = (amount / multiple).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return steps * multiple


def plain_text(text: str) -> str:
    """ASCII-ish cleanup. Em dashes and en dashes become hyphens."""
    if not text:
        return ""
    t = str(text).replace("Hick-\nory", "Hickory").replace("Hick-\r\nory", "Hickory")
    t = (
        t.replace("\u2013", "-")
        .replace("\u2014", "-")
        .replace("\u2010", "-")
        .replace("\u2011", "-")
        .replace("\u2012", "-")
        .replace("\u2212", "-")
    )
    t = t.replace("\u2018", "'").replace("\u2019", "'")
    t = t.replace("\u201c", '"').replace("\u201d", '"')
    t = re.sub(r"(\d)\s*\u00bc", r"\1-1/4", t)
    t = re.sub(r"(\d)\s*\u00bd", r"\1-1/2", t)
    t = re.sub(r"(\d)\s*\u00be", r"\1-3/4", t)
    t = t.replace("\u00bc", "1/4").replace("\u00bd", "1/2").replace("\u00be", "3/4")
    t = t.replace("\u00a0", " ")
    t = t.replace("\n", " ")
    t = re.sub(r'"\s*/\s*', '" ', t)
    t = _BULLET_RE.sub("", t)
    t = re.sub(r"\s+", " ", t).strip()
    return t


def _money(amount: Decimal, multiplier: float) -> str:
    return f"${retail_ceil(amount, multiplier):,}"


def clean_copy(text: str, multiplier: float) -> str:
    """Normalize wording and scale dollar amounts. Drop dealer-only lines."""
    t = plain_text(text)
    if not t or _DROP_RE.search(t):
        return ""
    t = transform_text_prices(t, multiplier)
    t = re.sub(r"\s+-\s*/\s*", " ", t)
    t = re.sub(r"[\s\-/]+$", "", t).strip()
    t = re.sub(r"\s{2,}", " ", t).strip()
    return t


def _is_header_token(text: str) -> bool:
    t = plain_text(text).strip()
    if not t or len(t) > 28:
        return False
    return bool(_HEADER_RE.match(t))


def _is_section_label(text: str) -> bool:
    t = plain_text(text).strip()
    if not t:
        return False
    if _SECTION_RE.match(t):
        return True
    letters = re.sub(r"[^A-Za-z]", "", t)
    return bool(letters) and letters.isupper() and " " in t and len(t) <= 28


def _product_title(text: str) -> str:
    t = plain_text(text)
    if re.search(r"chairs\s*-\s*in\s*wormy maple", t, re.I):
        return "Wormy Maple Chairs"
    if t.casefold() == "benches":
        return "Benches"
    return t


@dataclass
class PCell:
    price: Decimal | None = None
    text: str = ""
    source: str = ""
    na: bool = False

    @property
    def header_token(self) -> str:
        return self.text if _is_header_token(self.text) else ""


@dataclass
class BRow:
    label: str
    cells: list[PCell]
    extras: list[str] = field(default_factory=list)
    kind: str = "blank"


def _col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def _resolve_formula(ws: Any, formula: str) -> tuple[Decimal | None, str]:
    simple = _SIMPLE_RE.match(formula)
    wrapped = _MROUND_RE.match(formula) or _ROUND_RE.match(formula)
    match = simple or wrapped
    if match is None:
        return None, ""
    col = _col_index(match.group("col"))
    row = int(match.group("row"))
    source = f"{match.group('col')}{row}"
    base = _as_decimal(ws.cell(row, col).value)
    if base is None:
        return None, source
    markup = _as_decimal(ws.cell(int(match.group("m")), 4).value) or Decimal(0)
    adder = _as_decimal(ws.cell(int(match.group("a")), 4).value) or Decimal(0)
    amount = base * (Decimal(1) + markup) + adder
    if wrapped and wrapped.re is _MROUND_RE:
        amount = _mround(amount, Decimal(match.group("mult")))
    elif wrapped and wrapped.re is _ROUND_RE:
        digits = int(match.group("digits"))
        quantum = Decimal(1).scaleb(-digits)
        amount = amount.quantize(quantum, rounding=ROUND_HALF_UP)
    return amount, source


def _read_cell(ws: Any, row: int, col: int, multiplier: float) -> PCell:
    value = ws.cell(row, col).value
    if value is None or value == "":
        return PCell()
    if isinstance(value, str):
        raw = value.strip()
        if raw in {"-", "\u2013", "\u2014"}:
            return PCell(na=True)
        if raw.startswith("="):
            amount, source = _resolve_formula(ws, raw.replace(" ", ""))
            if amount is None:
                return PCell(na=True, source=source)
            return PCell(price=amount, source=source)
        text = clean_copy(raw, multiplier)
        return PCell(text=text)
    amount = _as_decimal(value)
    if amount is not None and amount > 0:
        return PCell(price=amount)
    return PCell()


def _classify(label: str, cells: list[PCell]) -> tuple[str, list[str]]:
    tokens = [c.header_token for c in cells]
    token_n = sum(1 for t in tokens if t)
    priced = any(c.price is not None or c.na for c in cells)
    texts = [c.text for c in cells if c.text and not c.header_token]
    if not label and not any(c.price is not None or c.na or c.text for c in cells):
        return "blank", []
    if priced:
        return "price", texts
    wood_n = sum(1 for t in tokens if t.casefold() in _WOOD_KEYS)
    if wood_n >= 6:
        return "wood", []
    if token_n >= 1:
        return "header", texts
    # A product name can share its row with a note in another column.
    # Drop only the note text; keep the name as the title.
    if label and re.match(r"standard\s+\d+.*\btall\b", label, re.I):
        return "note", texts
    if label and not _NOTE_RE.search(label):
        return "title", texts
    blob = " ".join([label, *texts]).strip()
    if blob and _NOTE_RE.search(blob):
        return "note", texts
    if label:
        return "title", texts
    if texts:
        return "note", texts
    return "blank", []


def _read_block(
    ws: Any,
    *,
    label_col: int,
    price_cols: range,
    multiplier: float,
    min_row: int,
    max_row: int,
) -> list[BRow]:
    rows: list[BRow] = []
    for r in range(min_row, max_row + 1):
        label = clean_copy(str(ws.cell(r, label_col).value or ""), multiplier)
        cells = [_read_cell(ws, r, c, multiplier) for c in price_cols]
        kind, extras = _classify(label, cells)
        extra_bits = [t for t in extras if t]
        if kind == "note":
            bits = [label] if label else []
            bits.extend(extra_bits)
            label = ""
            extra_bits = [b for b in bits if b]
        rows.append(BRow(label=label, cells=cells, extras=extra_bits, kind=kind))
    return _merge_header_continuations(rows)


def _merge_header_continuations(rows: list[BRow]) -> list[BRow]:
    merged: list[BRow] = []
    i = 0
    while i < len(rows):
        row = rows[i]
        nxt = rows[i + 1] if i + 1 < len(rows) else None
        if (
            row.kind == "header"
            and nxt is not None
            and nxt.kind == "header"
            and not nxt.label
            and nxt.cells
            and all(
                (not c.text)
                or c.text.casefold() in {"leaf", "leaves"}
                or _is_header_token(c.text)
                for c in nxt.cells
            )
            and any(c.text.casefold().strip() in {"leaf", "leaves"} for c in nxt.cells)
        ):
            cells: list[PCell] = []
            for left, right in zip(row.cells, nxt.cells):
                text = " ".join(p for p in (left.header_token or left.text, right.text) if p).strip()
                text = re.sub(r"\s{2,}", " ", text)
                cells.append(PCell(text=text))
            merged.append(
                BRow(
                    label=row.label,
                    cells=cells,
                    extras=[*row.extras, *nxt.extras],
                    kind="header",
                )
            )
            i += 2
            continue
        merged.append(row)
        i += 1
    return merged


@dataclass
class _Table:
    sections: list[str]
    title: str
    headers: list[str]
    intros: list[str]
    body: list[BRow]
    trailers: list[str]


def _join_title(parts: Iterable[str]) -> str:
    bits: list[str] = []
    for raw in parts:
        if not raw or _is_section_label(raw) or _NOTE_RE.search(raw):
            continue
        part = _product_title(raw)
        if not part:
            continue
        if bits and part.casefold() in bits[-1].casefold():
            continue
        if bits and bits[-1].casefold() in part.casefold():
            bits[-1] = part
            continue
        bits.append(part)
    return re.sub(r"\s{2,}", " ", " ".join(bits)).strip(" -/")


def _take_sections(parts: Iterable[str]) -> list[str]:
    out: list[str] = []
    for p in parts:
        if p and _is_section_label(p):
            label = _product_title(p)
            if label not in out:
                out.append(label)
    return out


def _header_labels(row: BRow) -> list[str]:
    labels: list[str] = []
    for cell in row.cells:
        token = cell.header_token or (
            cell.text if cell.text and _is_header_token(cell.text) else ""
        )
        text = plain_text(token) if token else ""
        # Keep "2-18"" as one token so the column header does not stack a lone hyphen.
        text = re.sub(r"(\d)\s*-\s*(\d)", r"\1-\2", text)
        labels.append(text)
    return labels


def _display_price_row(row: BRow, multiplier: float) -> list[str]:
    out = [row.label]
    for cell in row.cells:
        if cell.price is not None:
            out.append(_money(cell.price, multiplier))
        elif cell.text:
            out.append(cell.text)
        else:
            out.append("")
    return out


def _column_has_data(body: list[BRow], index: int) -> bool:
    for row in body:
        if index >= len(row.cells):
            continue
        cell = row.cells[index]
        if cell.price is not None or cell.na or cell.text:
            return True
    return False


def _pull_note_columns(headers: list[str], body: list[BRow]) -> list[str]:
    """Text stuffed into an unlabeled price column is a note, not a price."""
    ncol = max(len(headers), max((len(r.cells) for r in body), default=0))
    notes: list[str] = []
    for j in range(ncol):
        if j < len(headers) and headers[j]:
            continue
        texts: list[str] = []
        blocked = False
        for row in body:
            if j >= len(row.cells):
                continue
            cell = row.cells[j]
            if cell.price is not None or cell.na:
                blocked = True
                break
            if cell.text:
                texts.append(cell.text)
        if blocked or not texts:
            continue
        for row in body:
            if j < len(row.cells):
                row.cells[j].text = ""
        note = re.sub(r"\s{2,}", " ", " ".join(texts)).strip(" -")
        if note:
            notes.append(note)
    return notes


def _used_columns(headers: list[str], body: list[BRow]) -> list[int]:
    ncol = max(len(headers), max((len(r.cells) for r in body), default=0))
    keep: list[int] = []
    for j in range(ncol):
        if _column_has_data(body, j):
            keep.append(j)
    return keep


def _drop_duplicate_sources(indexes: list[int], body: list[BRow]) -> list[int]:
    seen: dict[tuple[str, ...], int] = {}
    kept: list[int] = []
    for j in indexes:
        sources = tuple(
            row.cells[j].source
            for row in body
            if j < len(row.cells) and row.cells[j].source
        )
        if sources and sources in seen:
            continue
        if sources:
            seen[sources] = j
        kept.append(j)
    return kept


def _label_header(title: str, labels: list[str], col_headers: list[str]) -> str:
    filled = [label.strip() for label in labels if label.strip()]
    if filled and all(re.match(r'^\d+\s*"$', label) for label in filled):
        return "Length"
    sample = " ".join(labels[:6])
    if _SIZE_RE.search(sample):
        return "Size"
    folded = {h.casefold() for h in col_headers}
    if "oak" in folded and "elm" in folded:
        return "Style"
    low = title.casefold()
    if "bench" in low:
        return "Length"
    if "chair" in low:
        return "Chair"
    if any(x in sample.casefold() for x in ("side", "arm", "stool", "rocker", "swivel")):
        return "Style"
    return "Item"


def _emit_table(table: _Table, multiplier: float, out: list[ProcessedRow]) -> None:
    if not table.body:
        return
    headers = list(table.headers)
    table.trailers.extend(_pull_note_columns(headers, table.body))
    if len(headers) < max((len(r.cells) for r in table.body), default=0):
        headers.extend([""] * (len(table.body[0].cells) - len(headers)))
    indexes = _drop_duplicate_sources(_used_columns(headers, table.body), table.body)
    if not indexes:
        return
    col_headers = [headers[j] if j < len(headers) else "" for j in indexes]
    used_names: set[str] = set()
    fixed: list[str] = []
    for i, label in enumerate(col_headers):
        name = label or "Price"
        if name in used_names:
            name = f"{name} {i + 1}"
        used_names.add(name)
        fixed.append(name)
    row_labels = [r.label for r in table.body]
    head = [_label_header(table.title, row_labels, fixed), *fixed]
    data: list[list[str]] = []
    for row in table.body:
        shown = [_display_price_row(row, multiplier)[0]]
        full = _display_price_row(row, multiplier)[1:]
        for j in indexes:
            shown.append(full[j] if j < len(full) else "")
        if any(cell.strip() for cell in shown):
            data.append(shown)
    if not data:
        return
    title = table.title or (table.sections[-1] if table.sections else "Price List")
    for section in table.sections:
        if section.casefold() != title.casefold():
            out.append(ProcessedRow(RowKind.SUBHEAD, [section]))
    out.append(ProcessedRow(RowKind.SECTION, [title]))
    for line in table.intros:
        if line and line.casefold() != title.casefold():
            out.append(ProcessedRow(RowKind.PROSE, [line]))
    out.append(ProcessedRow(RowKind.WIDE, head))
    for row in data:
        out.append(ProcessedRow(RowKind.WIDE, row))
    for line in table.trailers:
        if line:
            out.append(ProcessedRow(RowKind.PROSE, [line]))


def _parse_products(block: list[BRow], multiplier: float) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    title_buf: list[str] = []
    preface: list[str] = []
    woods: list[str] | None = None
    last_headers: list[str] | None = None
    current: _Table | None = None
    gap = False

    def close() -> None:
        nonlocal current
        if current and current.body:
            _emit_table(current, multiplier, out)
        current = None

    for row in block:
        if row.kind == "blank":
            gap = True
            continue
        if row.kind == "wood":
            woods = [plain_text(c.header_token or c.text) for c in row.cells]
            woods = [w for w in woods if w]
            continue
        if row.kind == "header":
            if current and current.body:
                close()
            labels = _header_labels(row)
            last_headers = labels
            label = "" if _NOTE_RE.search(row.label) else row.label
            note_bits = [row.label] if row.label and not label else []
            sections = _take_sections([*title_buf, label])
            title = _join_title([*title_buf, label])
            title_buf = []
            intros = [*preface, *note_bits, *row.extras]
            preface = []
            current = _Table(sections, title, labels, intros, [], [])
            gap = False
            continue
        if row.kind == "title":
            if current and current.body:
                close()
            if current and not current.body:
                if _is_section_label(row.label):
                    if row.label not in current.sections:
                        current.sections.append(_product_title(row.label))
                elif _NOTE_RE.search(row.label):
                    current.intros.append(row.label)
                else:
                    current.title = _join_title([current.title, row.label])
                current.intros.extend(row.extras)
            else:
                if row.label:
                    title_buf.append(row.label)
                preface.extend(row.extras)
            gap = False
            continue
        if row.kind == "note":
            lines = [row.label] if row.label else []
            lines.extend(row.extras)
            lines = [ln for ln in lines if ln]
            if lines and re.match(r"standard\s+\d+", lines[0], re.I):
                if current and current.body:
                    close()
                preface.extend(lines)
                gap = False
                continue
            if current and current.body and not gap:
                current.trailers.extend(lines)
            else:
                if current and current.body and gap:
                    close()
                preface.extend(lines)
            gap = False
            continue
        if row.kind == "price":
            if gap and current and current.body and title_buf:
                close()
            if current is None:
                sections = _take_sections(title_buf)
                title = _join_title(title_buf)
                title_buf = []
                if woods:
                    headers = list(woods)
                elif last_headers:
                    headers = list(last_headers)
                else:
                    headers = [""] * len(row.cells)
                current = _Table(sections, title, headers, list(preface), [], [])
                preface = []
            current.body.append(row)
            gap = False
    close()
    for line in preface:
        out.append(ProcessedRow(RowKind.PROSE, [line]))
    return out


def _option_table(
    title: str,
    pairs: list[tuple[str, str]],
    *,
    label: str,
    value: str,
) -> list[ProcessedRow]:
    # Two columns so a percent row is not treated as a new header.
    # Three text cells with no dollar amount would split the table.
    rows = [ProcessedRow(RowKind.SECTION, [title])]
    rows.append(ProcessedRow(RowKind.WIDE, [label, value]))
    for name, amount in pairs:
        if name and amount:
            rows.append(ProcessedRow(RowKind.WIDE, [name, amount]))
    return rows


def _sheet_max_row(ws: Any, cols: list[int], cap: int) -> int:
    last = 1
    for r in range(1, min(ws.max_row or 1, cap) + 1):
        for c in cols:
            if ws.cell(r, c).value not in (None, ""):
                last = r
    return last


def _dining_intro(ws: Any, multiplier: float) -> list[ProcessedRow]:
    out: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [f"{BUILDER_NAME} Retail Price List"]),
        ProcessedRow(RowKind.TITLE, ["Effective May 1, 2026"]),
    ]
    oak = clean_copy(str(ws.cell(8, 14).value or ""), multiplier)
    other = clean_copy(str(ws.cell(9, 14).value or ""), multiplier)
    if oak:
        out.append(ProcessedRow(RowKind.PROSE, [oak]))
    if other:
        out.append(ProcessedRow(RowKind.PROSE, [other]))

    species: list[tuple[str, str]] = []
    for r in range(10, 19):
        name = clean_copy(str(ws.cell(r, 14).value or ""), multiplier)
        amount = clean_copy(str(ws.cell(r, 19).value or ""), multiplier)
        if name and amount:
            species.append((name, amount))
    out.extend(
        _option_table(
            "Wood Species",
            species,
            label="Species",
            value="Upcharge",
        )
    )

    stain: list[tuple[str, str]] = []
    for r in range(21, 25):
        name = clean_copy(str(ws.cell(r, 14).value or ""), multiplier)
        amount = clean_copy(str(ws.cell(r, 19).value or ""), multiplier)
        if name and amount:
            stain.append((name, amount))
    out.extend(
        _option_table("Staining", stain, label="Finish", value="Charge")
    )

    extras: list[tuple[str, str]] = []
    for r in range(27, 33):
        name = clean_copy(str(ws.cell(r, 14).value or ""), multiplier)
        amount = clean_copy(str(ws.cell(r, 19).value or ""), multiplier)
        if name and amount:
            extras.append((name, amount))
    out.extend(
        _option_table("Extras", extras, label="Option", value="Charge")
    )

    for r in (34, 35):
        note = clean_copy(str(ws.cell(r, 14).value or ""), multiplier)
        if note:
            out.append(ProcessedRow(RowKind.PROSE, [note]))

    features: list[str] = []
    for r in range(8, 46):
        text = clean_copy(str(ws.cell(r, 1).value or ""), multiplier)
        if not text or "effective may" in text.casefold():
            continue
        if text.casefold().rstrip(":") == "standard table features":
            continue
        features.append(text)
    if features:
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Standard Table Features"]))
        for line in features:
            out.append(ProcessedRow(RowKind.PROSE, [line]))
    return out


def _block_rows(
    ws: Any,
    spec: tuple[int, range],
    multiplier: float,
    *,
    min_row: int,
    cap: int,
) -> list[ProcessedRow]:
    label_col, price_cols = spec
    last = _sheet_max_row(ws, [label_col, *list(price_cols)], cap)
    block = _read_block(
        ws,
        label_col=label_col,
        price_cols=price_cols,
        multiplier=multiplier,
        min_row=min_row,
        max_row=last,
    )
    return _parse_products(block, multiplier)


def process_five_star_workbooks(
    dining: Path,
    saw: Path,
    *,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> list[ProcessedRow]:
    """Build retail rows from the dining workbook and the saw-marked workbook."""
    import openpyxl

    dining_wb = openpyxl.load_workbook(dining, data_only=False)
    saw_wb = openpyxl.load_workbook(saw, data_only=False)
    try:
        tables = dining_wb["Tables"]
        chairs = dining_wb["Chairs"]
        saw_ws = saw_wb[saw_wb.sheetnames[0]]
        out: list[ProcessedRow] = []
        out.extend(_dining_intro(tables, multiplier))
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Tables"]))
        out.extend(
            _block_rows(tables, (1, range(2, 7)), multiplier, min_row=47, cap=931)
        )
        out.extend(
            _block_rows(tables, (14, range(15, 20)), multiplier, min_row=47, cap=931)
        )
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Chairs"]))
        out.extend(
            _block_rows(chairs, (1, range(2, 10)), multiplier, min_row=7, cap=1079)
        )
        out.extend(
            _block_rows(chairs, (19, range(20, 28)), multiplier, min_row=7, cap=1079)
        )
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Saw Marked"]))
        out.extend(
            _block_rows(saw_ws, (1, range(2, 5)), multiplier, min_row=8, cap=327)
        )
        out.extend(
            _block_rows(saw_ws, (9, range(10, 13)), multiplier, min_row=8, cap=327)
        )
    finally:
        dining_wb.close()
        saw_wb.close()
    return out


def five_star_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if "\u2014" in text or "\u2013" in text:
                bad.append(text)
    return bad


def iter_grids(rows: list[ProcessedRow]) -> list[tuple[str, list[list[str]]]]:
    """Section title plus the wide rows that belong to that table."""
    grids: list[tuple[str, list[list[str]]]] = []
    title: str | None = None
    buf: list[list[str]] = []
    for pr in rows:
        if pr.kind == RowKind.SECTION:
            if title and buf:
                grids.append((title, buf))
            title = str(pr.cells[0])
            buf = []
        elif pr.kind == RowKind.WIDE and title:
            buf.append([str(c) for c in pr.cells])
    if title and buf:
        grids.append((title, buf))
    return grids


def write_five_star_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    bad = five_star_forbidden(rows)
    if bad:
        raise ValueError("Retail rows contain forbidden wording: " + "; ".join(bad[:5]))
    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(builder_name),
    )


def main(argv: list[str] | None = None) -> int:
    import argparse

    parser = argparse.ArgumentParser(description="Build the Five Star Tables retail PDF")
    parser.add_argument(
        "--dining",
        type=Path,
        default=Path("/cursor/stores/bot/Five_Star_clean.xlsx"),
    )
    parser.add_argument(
        "--saw",
        type=Path,
        default=Path("/cursor/stores/bot/Five_Star_SawMarked_clean.xlsx"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parent.parent / "sheets" / "Five_Star_Tables.pdf",
    )
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", type=float, default=MULTIPLIER_DEFAULT)
    args = parser.parse_args(argv)
    rows = process_five_star_workbooks(
        args.dining, args.saw, multiplier=args.multiplier
    )
    pages = write_five_star_retail_pdf(
        rows, args.output, updated=args.updated
    )
    titles = [title for title, _grid in iter_grids(rows)]
    print(f"Wrote {pages} pages, {len(titles)} tables -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
