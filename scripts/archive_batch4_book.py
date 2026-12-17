"""Archive batch 4 sheets → customer ProcessedRows.

Genuine Oak Designs and Salt Creek Tables are already retail. Those prices
pass through at 1.0×, and any cents round up to the next whole dollar.
Beaverdam Outdoor and Rustic Barrel Designs sit below comparable retail in
this book, so each printed dollar is multiplied by 2.7 and rounded up once.
Percent add-ons stay percentages.

Floor sheets show finished prices only. Unfinished columns, unfinished-only
rows, and unfinished-only notes are dropped. Sources are read at import time
and are not committed.
"""

from __future__ import annotations

import re
import statistics
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path

import pdfplumber

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows

BUILDERS: tuple[dict[str, str | float | bool], ...] = (
    {
        "key": "beaverdam",
        "name": "Beaverdam Outdoor",
        "title": "Beaverdam Outdoor Retail Price List, Effective January 1, 2026",
        "price_list_date": "2026-01-01",
        "multiplier": 2.7,
        "passthrough": False,
    },
    {
        "key": "genuine",
        "name": "Genuine Oak Designs",
        "title": "Genuine Oak Designs Retail Price List, Effective July 1, 2025",
        "price_list_date": "2025-07-01",
        "multiplier": 1.0,
        "passthrough": True,
    },
    {
        "key": "rustic",
        "name": "Rustic Barrel Designs",
        "title": "Rustic Barrel Designs Retail Price List, Effective April 1, 2026",
        "price_list_date": "2026-04-01",
        "multiplier": 2.7,
        "passthrough": False,
    },
    {
        "key": "salt",
        "name": "Salt Creek Tables",
        "title": "Salt Creek Tables Retail Price List, Effective January 1, 2026",
        "price_list_date": "2026-01-01",
        "multiplier": 1.0,
        "passthrough": True,
    },
)

_BUILDER_BY_KEY = {str(b["key"]): b for b in BUILDERS}

_FRACTIONS = {
    "½": "1/2",
    "¼": "1/4",
    "¾": "3/4",
    "⅛": "1/8",
    "⅜": "3/8",
    "⅝": "5/8",
    "⅞": "7/8",
    "⅓": "1/3",
    "⅔": "2/3",
}
_MONEY_RE = re.compile(
    r"^(?:\$\d+(?:\.\d{1,2})?|\$?\d{1,3}(?:,\d{3})+(?:\.\d{1,2})?)$"
)
_FORBIDDEN_OUT_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|unfinished|suggested|quick\s*ship)\b"
    r"|net\s*30"
    r"|net\s*price"
    r"|call\s+for"
    r"|contact"
    r"|[\u2013\u2014]"
    r"|\$\d[\d,]*\.\d",
    re.I,
)
_CONTACT_OUT_RE = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bphone\b",
    re.I,
)
_PRICE_CELL_RE = re.compile(r"^\$([\d,]+)$")
_SKU_RE = re.compile(
    r"^(?:[A-Z]{1,4}\d*[A-Z]*-[A-Z0-9-]+|\d{3}(?:-[A-Z0-9]+)?)$",
    re.I,
)
_GO_WOOD_5 = [
    "Oak\nSap Cherry",
    "Wormy Maple\nRustic QSWO\nRustic Cherry",
    "Brown Maple\nCherry\nHickory\nRustic Hickory",
    "White Oak\nHard Maple\nQSWO\nElm\nReclaimed\nBarnwood",
    "Rustic Walnut\nWalnut",
]
_GO_WOOD_WORD = re.compile(
    r"(?i)^(oak|maple|cherry|walnut|hickory|elm|qswo|rustic|barnwood|"
    r"wormy|reclaimed|sap|ru\.?|br\.?|white|hard|brown)$"
)


class CentsPriceError(ValueError):
    """A price still shows cents after rounding."""


@dataclass
class Tok:
    text: str
    x0: float
    x1: float
    top: float


@dataclass
class Stats:
    source_pages: int = 0
    price_rows: int = 0
    dropped_unfinished: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    sections: list[tuple[str, int]] = field(default_factory=list)
    dropped_rows: list[str] = field(default_factory=list)
    duplicate_report: list[str] = field(default_factory=list)

    def drop(self, label: str) -> None:
        text = " ".join(label.split())
        if text and text not in self.dropped_unfinished:
            self.dropped_unfinished.append(text)

    def dropped(self, label: str) -> None:
        text = " ".join(label.split())
        if text and text not in self.dropped_rows:
            self.dropped_rows.append(text)


def builder_by_key(key: str) -> dict:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown archive batch 4 builder {key!r} ({known})") from exc


def ceil_whole_dollars(amount: Decimal) -> int:
    """Next whole dollar at or above ``amount`` (Decimal ceiling)."""
    return int(amount.to_integral_value(rounding=ROUND_CEILING))


def format_dollars(amount: int) -> str:
    return f"${abs(amount):,}" if amount >= 0 else f"-${abs(amount):,}"


def money_amount(token: str) -> Decimal | None:
    text = (token or "").strip().strip("()")
    text = text.replace(" ", "")
    if not text or not _MONEY_RE.match(text):
        return None
    if not (text.startswith("$") or "," in text or "." in text):
        return None
    body = text[1:] if text.startswith("$") else text
    if "." in body:
        whole, frac = body.split(".", 1)
        if len(frac) == 1:
            frac = frac + "0"
        if not frac.isdigit():
            return None
        return Decimal(f"{whole.replace(',', '')}.{frac}")
    digits = body.replace(",", "")
    if not digits.isdigit():
        return None
    return Decimal(digits)


def price_of(amount: Decimal, multiplier: float) -> str:
    product = amount * Decimal(str(multiplier))
    return format_dollars(ceil_whole_dollars(product))


def apply_dollars(text: str, multiplier: float) -> str:
    def repl(match: re.Match[str]) -> str:
        amount = money_amount(match.group(0))
        if amount is None:
            return match.group(0)
        return price_of(amount, multiplier)

    return re.sub(r"\$\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?", repl, text)


def polish(text: str) -> str:
    """Customer wording: whole words, inch marks, no dashes or cents."""
    if not text:
        return ""
    t = str(text)
    t = (
        t.replace("\u2019", "'")
        .replace("\u2018", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2033", '"')
        .replace("\u2032", "'")
        .replace("\u00a0", " ")
        .replace("\u2022", " ")
        .replace("\u00b7", ", ")
        .replace("\u00d7", "x")
        .replace("*", " ")
    )
    for uni, ascii_frac in _FRACTIONS.items():
        t = re.sub(rf"(\d)\s*{uni}", rf"\1 {ascii_frac}", t)
        t = t.replace(uni, ascii_frac)
    t = re.sub(r"(\d)-(\d/\d)", r"\1 \2", t)
    t = re.sub(r"(\d)\s*[\u2013\u2014]\s*(\d)", r"\1 to \2", t)
    t = re.sub(r"[\u2013\u2014]", ", ", t)
    t = re.sub(r"(\d+(?:\s+\d/\d+)?(?:\.\d+)?)\s*\"", r"\1 in.", t)
    t = re.sub(r"(\d+(?:\s+\d/\d+)?)'{2}", r"\1 in.", t)
    t = re.sub(r"\bapprox(?:imate)?\.?", "", t, flags=re.I)
    t = re.sub(r"\bcosts?\b", "price", t, flags=re.I)
    t = re.sub(r"(?i)\bsoftclose\b", "soft-close", t)
    t = re.sub(r"(?i)\bsidemount\b", "side mount", t)
    t = re.sub(r"(?i)\bwde\b", "wide", t)
    t = re.sub(r"(?i)\bthru\b", "through", t)
    t = re.sub(r"(?i)\bext\b\.?", "extension", t)
    t = re.sub(r"(\d)\s+-\s+(\d)", r"\1 to \2", t)
    t = unicodedata.normalize("NFKD", t)
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    t = re.sub(r"\s+,", ",", t)
    t = re.sub(r",(?:\s*,)+", ", ", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+([;,])", r"\1", t)
    t = re.sub(r"\(\s*\)", "", t)
    return t.strip(" ,;/")


def customer_text(text: str, multiplier: float = 1.0) -> str:
    """Finish a source fragment for a customer sheet."""
    if text is None:
        return ""
    raw = str(text)
    if re.search(r"(?i)\bunfinished\b|\bquick\s*ship\b|\bwholesale\b|\bdealers?\b", raw):
        return ""
    if re.search(r"(?i)\b(?:password|suggested|discontinued|contact)\b", raw):
        return ""
    if re.search(r"(?i)net\s*30|net\s*price", raw):
        return ""
    t = re.sub(r"(?i)\bw/o\b", "without", raw)
    t = t.replace("w/", "with ")
    t = re.sub(r"\s+&\s+", " and ", t)
    t = t.replace("No/Back", "no back").replace("W/Back", "with back")
    t = re.sub(r"(?i)\bR-?QSWO\b", "Rustic QSWO", t)
    t = re.sub(r"(?i)\bRQSWO\b", "Rustic QSWO", t)
    t = re.sub(r"(?i)two-tone stain\s*/\s*paint", "Two-Tone Stain and Paint", t)
    t = re.sub(r"(?i)two-tone stain\s*-\s*paint", "Two-Tone Stain and Paint", t)
    t = re.sub(r"(?i)\bmark\s*-?\s*ups?\b", "", t)
    t = re.sub(r"(?i)\bsubject to change\b", "", t)
    t = re.sub(r"(?i)\b170\s*%", "", t)
    t = re.sub(r"(?i),?\s*specify on (?:a )?po\b", "", t)
    t = re.sub(r"(?i)\bpurchase orders?\b", "", t)
    t = re.sub(r"(\d)x\"", r'\1"', t)
    t = re.sub(r'(\d(?:\.\d+)?)"(\d)', r'\1" x \2', t)
    t = polish(t)
    t = re.sub(r"\s+-\s+", ", ", t)
    t = re.sub(r"(?i)two-tone stain,\s*paint", "Two-Tone Stain and Paint", t)
    t = re.sub(r"(?i)40%\s+of\s+(?:the\s+)?price", "40% of the price", t)
    t = re.sub(r"(?i)(\$[\d,]+)\s+dollars\b", r"\1", t)
    t = re.sub(r"\bin\.x", "x", t)
    t = re.sub(r"\bx(?=\d)", "x ", t)
    t = re.sub(r"in\.([A-Za-z])", r"in. \1", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;")
    if not t:
        return ""
    t = apply_dollars(t, multiplier)
    t = re.sub(r"\(\s*(\$[\d,]+)\s*\)", r"\1", t)
    return t


def normalize_measure(text: str, multiplier: float = 1.0) -> str:
    t = customer_text(text, multiplier)
    if not t:
        return ""
    t = re.sub(r"\s*[xX]\s*", " x ", t)
    t = re.sub(r"(\d(?:\s+\d/\d+)?(?:\.\d+)?)\s+in\.\s+x", r"\1 x", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;")
    if re.search(r"\d", t) and re.search(r"\bx\b|\bround\b", t, re.I) and "in." not in t and "ft." not in t:
        t = t + " in."
    return t


def feet_or_inches(text: str) -> str:
    """A small foot-mark on a seat is inches. A picnic length stays feet."""

    def repl(match: re.Match[str]) -> str:
        number = int(match.group(1))
        if number <= 24 and re.search(r"(?i)seat|stool|round", text):
            return f"{number} in."
        return f"{number} ft."

    return re.sub(r"(\d+)\s*'", repl, text)


def should_drop_line(text: str) -> bool:
    raw = " ".join((text or "").split())
    if not raw:
        return True
    if re.fullmatch(r"(?i)(?:page\s+)?\d{1,2}", raw):
        return True
    if re.search(
        r"(?i)@|senff|dundee|millersburg|eli\s+miller|\bCR\s*160\b|"
        r"\bfax\b|\bphone\b|e-?mail|subject to change|unfinished|"
        r"330-359|610-273|330-698|use code|0740|scroll down|"
        r"table of contents|quick\s*ship|your source for",
        raw,
    ):
        return True
    if re.search(r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b", raw):
        return True
    return False


def forbidden_hits(rows: list[ProcessedRow]) -> list[str]:
    hits: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_OUT_RE.search(text) or _CONTACT_OUT_RE.search(text):
                hits.append(text[:180])
    return hits


def _words_to_lines(words: list[dict], ytol: float = 2.4) -> list[list[Tok]]:
    ordered = sorted(words, key=lambda w: (float(w["top"]), float(w["x0"])))
    lines: list[list[Tok]] = []
    for word in ordered:
        tok = Tok(str(word["text"]), float(word["x0"]), float(word["x1"]), float(word["top"]))
        if not lines or abs(tok.top - lines[-1][0].top) > ytol:
            lines.append([tok])
        else:
            lines[-1].append(tok)
    for line in lines:
        line.sort(key=lambda tok: tok.x0)
    return [_glue_money(line) for line in lines]


def _glue_money(line: list[Tok]) -> list[Tok]:
    out: list[Tok] = []
    index = 0
    while index < len(line):
        tok = line[index]
        if tok.text.startswith("$") and index + 1 < len(line):
            parts = [tok]
            nxt = index + 1
            while (
                nxt < len(line)
                and line[nxt].x0 - parts[-1].x1 <= 8
                and re.fullmatch(r"[\d.,]+", line[nxt].text)
            ):
                parts.append(line[nxt])
                nxt += 1
            if len(parts) > 1:
                out.append(
                    Tok(
                        "".join(part.text for part in parts),
                        parts[0].x0,
                        parts[-1].x1,
                        parts[0].top,
                    )
                )
                index = nxt
                continue
        out.append(tok)
        index += 1
    return out


def _pdf_lines(path: Path, ytol: float = 2.4) -> list[tuple[int, list[list[Tok]]]]:
    pages: list[tuple[int, list[list[Tok]]]] = []
    with pdfplumber.open(path) as pdf:
        for index, page in enumerate(pdf.pages, start=1):
            pages.append((index, _words_to_lines(page.extract_words() or [], ytol)))
    return pages


def _line_text(line: list[Tok]) -> str:
    return " ".join(tok.text for tok in line)


def _cluster_centers(xs: list[float], gap: float) -> list[list[float]]:
    if not xs:
        return []
    ordered = sorted(xs)
    groups: list[list[float]] = [[ordered[0]]]
    for value in ordered[1:]:
        if value - groups[-1][-1] <= gap:
            groups[-1].append(value)
        else:
            groups.append([value])
    return groups


def _nearest(x: float, centers: list[float]) -> int:
    return min(range(len(centers)), key=lambda i: abs(centers[i] - x))


def _unique_headers(headers: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for index, header in enumerate(headers):
        label = (header or "").strip() or ("Item" if index == 0 else "Price")
        key = " ".join(label.replace("\n", " ").split()).casefold()
        count = seen.get(key, 0) + 1
        seen[key] = count
        if count > 1 and index > 0:
            label = f"{label} {count}"
        out.append(label)
    return out


def _emit_table(
    rows: list[ProcessedRow],
    stats: Stats,
    section: str,
    headers: list[str],
    body: list[list[str]],
    notes: list[str] | None = None,
) -> None:
    body = [cells for cells in body if any(str(cell).strip() for cell in cells)]
    if not body:
        return
    if section:
        rows.append(ProcessedRow(RowKind.SECTION, [section]))
        stats.sections.append((section, len(body)))
    width = max(len(headers), max(len(cells) for cells in body))
    head = _unique_headers(list(headers) + [""] * (width - len(headers)))
    padded = [list(cells) + [""] * (width - len(cells)) for cells in body]
    rows.append(ProcessedRow(RowKind.WIDE, head[:width]))
    for cells in padded:
        rows.append(ProcessedRow(RowKind.WIDE, cells[:width]))
        if any(str(cell).startswith("$") for cell in cells):
            stats.price_rows += 1
    for note in notes or []:
        cleaned = customer_text(note)
        if cleaned:
            rows.append(ProcessedRow(RowKind.PROSE, [cleaned if cleaned.endswith(".") else cleaned + "."]))


def _dedupe_prose(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    seen: set[str] = set()
    out: list[ProcessedRow] = []
    for pr in rows:
        if pr.kind != RowKind.PROSE or not pr.cells:
            out.append(pr)
            continue
        key = " ".join(str(pr.cells[0]).split()).casefold()
        if not key or key in seen:
            continue
        seen.add(key)
        out.append(pr)
    return out


def find_row_price_outliers(table: list[list[str]]) -> list[tuple[int, int, int]]:
    """Prices more than 3x the median of the other woods on the row and the
    same column on the adjacent rows. A row with only one price is skipped.
    """

    def amounts(row: list[str]) -> list[tuple[int, int]]:
        found: list[tuple[int, int]] = []
        for index, cell in enumerate(row):
            match = _PRICE_CELL_RE.match((cell or "").strip())
            if match:
                found.append((index, int(match.group(1).replace(",", ""))))
        return found

    priced = [index for index, row in enumerate(table) if amounts(row)]
    hits: list[tuple[int, int, int]] = []
    for slot, row_index in enumerate(priced):
        values = amounts(table[row_index])
        if len(values) < 2:
            continue
        for col, value in values:
            neighbors = [other for other_col, other in values if other_col != col]
            for adj in (slot - 1, slot + 1):
                if not 0 <= adj < len(priced):
                    continue
                for other_col, other in amounts(table[priced[adj]]):
                    if other_col == col:
                        neighbors.append(other)
            if not neighbors:
                continue
            middle = statistics.median(neighbors)
            if middle > 0 and value > 3 * middle:
                hits.append((row_index, col, value))
    return hits


def _blank_price_outliers(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Blank a price the sheet prints that is more than 3x its wood neighbors."""
    out: list[ProcessedRow] = []
    index = 0
    while index < len(rows):
        current = rows[index]
        if current.kind != RowKind.WIDE or not current.cells:
            out.append(current)
            index += 1
            continue
        header = [str(cell) for cell in current.cells]
        if any(_PRICE_CELL_RE.match(cell.strip()) for cell in header):
            out.append(current)
            index += 1
            continue
        out.append(current)
        index += 1
        block: list[list[str]] = []
        while index < len(rows) and rows[index].kind == RowKind.WIDE:
            block.append([str(cell) for cell in rows[index].cells])
            index += 1
        table = [header, *block]
        notes: list[str] = []
        for row_index, col, _amount in find_row_price_outliers(table):
            data_index = row_index - 1
            if not 0 <= data_index < len(block) or col >= len(block[data_index]):
                continue
            woods = header[col].replace("\n", " ") if col < len(header) else "this wood"
            woods = re.sub(r"\s{2,}", " ", woods).strip()
            item = block[data_index][0].strip()
            block[data_index][col] = ""
            note = f"{item} in {woods}: price pending vendor confirmation."
            if note not in notes:
                notes.append(note)
        for cells in block:
            out.append(ProcessedRow(RowKind.WIDE, cells))
        for note in notes:
            out.append(ProcessedRow(RowKind.PROSE, [note]))
    return out


def _require(rows: list[ProcessedRow], needles: list[str], builder: str) -> None:
    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    missing = [needle for needle in needles if needle not in blob]
    if missing:
        raise ValueError(f"{builder} is missing expected floor text: {missing}")


def _outlier_notes(rows: list[ProcessedRow]) -> list[str]:
    return [
        str(pr.cells[0])
        for pr in rows
        if pr.kind == RowKind.PROSE
        and pr.cells
        and re.search(r" in .+: price pending vendor confirmation", str(pr.cells[0]))
    ]


# ---------------------------------------------------------------------------
# Genuine Oak Designs
# ---------------------------------------------------------------------------

_GO_DEPARTMENTS = (
    "bedrooms",
    "youth bedrooms",
    "curio & gun cabinet",
    "curio and gun cabinet",
    "dining",
    "office",
    "occasional tables",
)


def _go_is_grid_price(tok: Tok) -> bool:
    raw = tok.text.strip()
    if raw.startswith("$") or "." in raw or tok.x0 < 250:
        return False
    if re.fullmatch(r"20[2-3]\d", raw):
        return False
    if re.fullmatch(r"\d{1,3}(?:,\d{3})+", raw):
        return True
    return bool(re.fullmatch(r"\d{3,5}", raw))


def _go_is_wood_line(line: list[Tok]) -> bool:
    if any(_go_is_grid_price(tok) for tok in line):
        return False
    words = [tok.text.strip(".,") for tok in line]
    hits = sum(1 for word in words if _GO_WOOD_WORD.match(word))
    return hits >= 2 and hits >= len(words) - 1


def _go_is_dimensionish(text: str) -> bool:
    if not text:
        return True
    if re.search(r"(?i)\b(buffet|hutch|table|chair|desk|bed|chest|dresser|mirror|nightstand|curio|set|cabinet|bench)\b", text):
        if not re.search(r"(?i)\b(headboard|footboard)\b", text):
            return False
    return bool(
        re.search(r"(?i)\b(wide|high|deep|headboard|footboard|tall)\b", text)
        or (text.count("x") >= 1 and re.search(r"\d", text))
    )


def _go_department_name(text: str) -> str:
    key = " ".join(text.split()).casefold()
    names = {
        "bedrooms": "Bedrooms",
        "youth bedrooms": "Youth Bedrooms",
        "curio & gun cabinet": "Curio and Gun Cabinet",
        "curio and gun cabinet": "Curio and Gun Cabinet",
        "dining": "Dining",
        "office": "Office",
        "occasional tables": "Occasional Tables",
    }
    return names.get(key, customer_text(text) or text)


def _go_option_rows(lines: list[list[Tok]], multiplier: float) -> tuple[list[list[str]], list[str]]:
    body: list[list[str]] = []
    notes: list[str] = []
    for line in lines:
        raw = _line_text(line)
        if should_drop_line(raw):
            continue
        if re.search(r"(?i)customizing chart|increasing|decreasing|^width$|^depth$|^height$", raw):
            continue
        # The size chart is emitted once as Custom Sizes. Its source rows
        # ("1-5 Add 20% ...") are not finish options.
        if re.search(r"\d+\s*-\s*\d+", raw) and "%" in raw:
            continue
        if re.search(r"(?i)finish options|effective\s*7", raw):
            continue
        if re.fullmatch(r"(?i)(?:" + "|".join(re.escape(d) for d in _GO_DEPARTMENTS) + r")", raw.strip()):
            continue
        if re.search(r"(?i)call\s+for", raw):
            note = customer_text(re.sub(r"(?i)call\s+for\s+quote", "", raw))
            note = note or "Shiplap, wood, or mirror back"
            notes.append(f"{note}: price pending vendor confirmation")
            continue
        match = re.search(r"(?i)^(?P<name>.+?)\s+add\s+(?P<amt>\d+\s*%|\$[\d,.]+)\s*(?P<rest>.*)$", raw)
        if match:
            name = customer_text(match.group("name"), multiplier)
            rest = customer_text(match.group("rest"), multiplier)
            amount = match.group("amt").replace(" ", "")
            if amount.startswith("$"):
                amount = apply_dollars(amount, multiplier)
            detail = rest
            label = name
            if name and rest:
                label = name
            if not label:
                continue
            body.append([label, detail, amount])
            continue
        if re.search(r"(?i)not available|no upcharge|same price|40%\s+of", raw):
            note = customer_text(raw, multiplier)
            if note:
                notes.append(note)
    return body, notes


def _parse_genuine(path: Path, stats: Stats) -> list[ProcessedRow]:
    spec = builder_by_key("genuine")
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [str(spec["title"])])]
    multiplier = float(spec["multiplier"])
    pages = _pdf_lines(path)
    department = "Bedrooms"
    chart_done = False
    curio_chart_glitch = False
    buffer: list[list[str]] = []
    buf_section = ""
    buf_headers: list[str] = []
    buf_notes: list[str] = []
    collection = ""
    category = ""

    def flush() -> None:
        nonlocal buffer, buf_section, buf_headers, buf_notes
        if buffer:
            _emit_table(rows, stats, buf_section, buf_headers, buffer, buf_notes)
        buffer = []
        buf_notes = []

    def section_name() -> str:
        parts = [department]
        if category and category.casefold() not in department.casefold():
            parts.append(category)
        if collection and collection.casefold() not in " ".join(parts).casefold():
            parts.append(collection)
        return ", ".join(parts)

    def ensure_table(headers: list[str]) -> None:
        nonlocal buf_section, buf_headers
        name = section_name()
        if buffer and (name != buf_section or headers != buf_headers):
            flush()
        buf_section = name
        buf_headers = headers

    for page_no, lines in pages:
        if not lines:
            continue
        blob = "\n".join(_line_text(line) for line in lines)
        if len(blob.strip()) < 30:
            stats.dropped(f"Blank source page {page_no}")
            continue
        if re.search(r"(?i)effective 7/1/2025\s+subject to change", blob) and re.search(
            r"(?i)customizing", blob
        ):
            if "6-10" not in blob and "6–10" not in blob:
                curio_chart_glitch = True
        is_options = bool(re.search(r"(?i)finish options", blob))
        if is_options:
            flush()
            for line in lines:
                raw = _line_text(line).strip()
                key = " ".join(raw.split()).casefold()
                if key in _GO_DEPARTMENTS:
                    department = _go_department_name(raw)
                    collection = ""
                    category = ""
                    break
            if not chart_done:
                chart_done = True
                _emit_table(
                    rows,
                    stats,
                    "Custom Sizes",
                    ["Change", "Width", "Depth", "Height"],
                    [
                        ["1 to 5 in. increase", "20%", "20%", "20%"],
                        ["6 to 10 in. increase", "25%", "25%", "25%"],
                        ["10 to 15 in. increase", "30%", "30%", "30%"],
                        ["1 to 15 in. decrease", "10%", "10%", "10%"],
                    ],
                )
            body, notes = _go_option_rows(lines, multiplier)
            if body:
                _emit_table(
                    rows,
                    stats,
                    f"{department} Finish Options",
                    ["Finish", "Detail", "Add"],
                    body,
                    notes,
                )
            continue

        # Product page.
        centers: list[float] = []
        price_x1: list[float] = []
        for line in lines:
            for tok in line:
                if _go_is_grid_price(tok):
                    price_x1.append(tok.x1)
        groups = _cluster_centers(price_x1, 22)
        if len(groups) not in (4, 5):
            groups = _cluster_centers(price_x1, 16)
        if len(groups) not in (4, 5):
            stats.dropped(f"Genuine Oak page {page_no} has {len(groups)} price columns")
            continue
        centers = [sum(group) / len(group) for group in groups]
        headers = ["Item", *(_GO_WOOD_5 if len(centers) == 5 else _GO_WOOD_5[:4])]
        barnwood_col = next(
            (i for i, header in enumerate(headers) if "Barnwood" in header),
            -1,
        )
        pending: list[str] = []
        page_notes: list[str] = []
        preheader = True
        for line in lines:
            raw = _line_text(line).strip()
            if not raw or should_drop_line(raw):
                continue
            if re.search(r"(?i)^effective\b", raw):
                continue
            if _go_is_wood_line(line):
                preheader = False
                continue
            if re.fullmatch(r"(?i)item\s*#?\s+description", raw) or raw.upper() in {
                "ITEM #",
                "ITEM",
                "DESCRIPTION",
            }:
                preheader = False
                continue
            prices = [tok for tok in line if _go_is_grid_price(tok)]
            left_toks = [tok for tok in line if tok not in prices]
            left = _line_text(left_toks).strip()
            barnwood_only = bool(re.search(r"(?i)only available in barnwood", raw))
            if barnwood_only:
                left = re.sub(r"(?i)\(?\s*only available in barnwood\s*\)?", "", left).strip()
            if not prices and not barnwood_only:
                cleaned_left = customer_text(left, multiplier)
                if not cleaned_left:
                    continue
                if preheader and len(cleaned_left.split()) <= 6:
                    category = re.sub(r"(?i)\s+continued$", "", cleaned_left).strip()
                    continue
                if re.search(r"(?i)\bcollection\b", left):
                    collection = re.sub(r"(?i)\s*collection\b.*", "", cleaned_left).strip() or cleaned_left
                    glass = re.search(r"(?i)glass options?:\s*(.*)$", left)
                    if glass and glass.group(1).strip():
                        page_notes.append(customer_text(glass.group(1), multiplier))
                    pending = []
                    continue
                if re.search(r"(?i)^(no upcharge|glass options)\b", left):
                    page_notes.append(cleaned_left)
                    continue
                if re.search(r"(?i)\bhardware\b", left):
                    if buffer:
                        buffer[-1][0] = _join_desc(buffer[-1][0], cleaned_left)
                    else:
                        page_notes.append(cleaned_left)
                    continue
                cleaned_left = re.sub(r"(?i)^(?:options?|features?)\s*:\s*", "", cleaned_left)
                cleaned_left = re.sub(r"\((add [^)]+)\)", r"\1", cleaned_left, flags=re.I)
                if re.search(r"(?i)^(options?|features?|footboard)\b", left) or (
                    _go_is_dimensionish(cleaned_left)
                    and not re.search(r"(?i)\b(bed|chest|dresser|table|desk|curio|cabinet|mirror|nightstand|bench|hutch|buffet)\b", cleaned_left)
                ):
                    if buffer:
                        buffer[-1][0] = _join_desc(buffer[-1][0], cleaned_left)
                    else:
                        pending.append(cleaned_left)
                    continue
                pending.append(cleaned_left)
                continue

            # Price row.
            preheader = False
            cells = [""] * len(headers)
            slots: dict[int, str] = {}
            for tok in prices:
                slot = _nearest(tok.x1, centers) + 1
                amount = money_amount(tok.text) or Decimal(tok.text.replace(",", ""))
                slots[slot] = price_of(amount, multiplier)
            if barnwood_only and barnwood_col > 0 and len(slots) == 1:
                only = next(iter(slots.values()))
                slots = {barnwood_col: only}
                page_notes.append("available in reclaimed barnwood only")
            sku = ""
            desc_toks: list[Tok] = []
            for tok in left_toks:
                if not sku and _SKU_RE.match(tok.text):
                    sku = tok.text.upper()
                else:
                    desc_toks.append(tok)
            price_desc = customer_text(_line_text(desc_toks), multiplier)
            names = [customer_text(name, multiplier) for name in pending]
            names = [name for name in names if name]
            pending = []
            if price_desc and not _go_is_dimensionish(price_desc):
                item = price_desc
                if names:
                    category = names[-1]
            elif names:
                item = names[-1]
                if len(names) >= 2:
                    earlier = names[-2]
                    if re.search(r"(?i)collection|set|occasional|miscellaneous|hutch|server|office", earlier):
                        category = re.sub(r"(?i)\s+continued$", "", earlier).strip()
                    else:
                        collection = earlier
                if price_desc:
                    item = _join_desc(item, price_desc)
            else:
                item = price_desc
            if sku:
                item = f"{sku} {item}".strip()
            if re.search(r"(?i)only available in barnwood", item) or barnwood_only:
                item = re.sub(r"(?i)\(?\s*only available in barnwood\s*\)?", "", item)
                item = re.sub(r"\s{2,}", " ", item).strip(" .")
                named = sku or item
                note = f"{named}: available in reclaimed barnwood only"
                if note not in page_notes:
                    page_notes.append(note)
            if not item:
                stats.dropped(f"Genuine Oak page {page_no} price row without a name")
                continue
            cells[0] = item
            for slot, value in slots.items():
                if 0 <= slot < len(cells):
                    cells[slot] = value
            ensure_table(headers)
            if page_notes:
                buf_notes.extend(note for note in page_notes if note and note not in buf_notes)
                page_notes = []
            buffer.append(cells)
        if page_notes and buffer:
            for note in page_notes:
                if note and note not in buf_notes:
                    buf_notes.append(note)
    flush()
    if curio_chart_glitch:
        stats.notes.append(
            "Curio customizing chart prints the effective date over the 6 to 10 in. row. "
            "The sheet uses the standard chart: 1 to 5 in. add 20%, 6 to 10 in. add 25%, "
            "10 to 15 in. add 30%, and a decrease of 1 to 15 in. add 10%."
        )
    stats.drop("For unfinished prices, deduct 5%, and the unfinished wording")
    stats.drop("Subject to Change, cover address, phone, fax, and email")
    _require(rows, ["$3,594", "$921", "Two-Tone Stain and Paint", "GO-AVNKG", "$2,114"], "Genuine Oak Designs")
    return rows


def _join_desc(left: str, right: str) -> str:
    left = left.strip(" .")
    right = right.strip(" .")
    if not left:
        return right
    if not right:
        return left
    if right.casefold() in left.casefold():
        return left
    return f"{left}. {right}"


# ---------------------------------------------------------------------------
# Salt Creek Tables
# ---------------------------------------------------------------------------

_SALT_WOOD = re.compile(
    r"(?i)^(oak|maple|cherry|walnut|hickory|elm|qswo|rustic|wormy|brown|hard|"
    r"white|benches|bench|sap)$"
)
_SALT_PRICE_RE = re.compile(r"^\d{3,5}$")


def _salt_title(lines: list[list[Tok]]) -> str:
    for line in lines:
        if not line or line[0].top > 70:
            continue
        text = customer_text(_line_text(line))
        if not text or re.fullmatch(r"\d+", text):
            continue
        if re.search(r"(?i)^salt creek|^prices effective|^january", text):
            continue
        text = re.sub(r"(?i)\s*\((?:cont\.?|continued)\)\s*$", "", text).strip()
        return text
    return ""


def _salt_pairs(line: list[Tok]) -> list[tuple[float, float]]:
    fins = [tok.x0 for tok in line if tok.text == "Finished"]
    unfs = [tok.x0 for tok in line if tok.text == "Unfinished"]
    return list(zip(fins, unfs))


def _salt_finished(x0: float, pairs: list[tuple[float, float]]) -> int | None:
    for index, (fin_x, unfin_x) in enumerate(pairs):
        mid = (fin_x + unfin_x) / 2.0
        left = 0 if index == 0 else (pairs[index - 1][1] + fin_x) / 2.0
        right = 9999 if index + 1 == len(pairs) else (unfin_x + pairs[index + 1][0]) / 2.0
        if left - 8 <= x0 < right:
            if x0 <= mid + 6:
                return index
            return None
    return None


def _salt_headers(words: list[Tok], pairs: list[tuple[float, float]]) -> list[str]:
    xs = [tok.x0 for tok in words]
    chosen: list[list[float]] | None = None
    for gap in (32, 28, 38, 46, 22):
        groups = _cluster_centers(xs, gap)
        if len(groups) == len(pairs):
            chosen = groups
            break
    if not chosen:
        chosen = []
        for fin_x, _unfin in pairs:
            chosen.append([fin_x])
        buckets: list[list[Tok]] = [[] for _ in pairs]
        for tok in words:
            buckets[_nearest(tok.x0, [pair[0] for pair in pairs])].append(tok)
    else:
        buckets = []
        for group in chosen:
            low = min(group) - 1
            high = max(group) + 1
            buckets.append([tok for tok in words if low <= tok.x0 <= high])
    headers: list[str] = []
    expand = {"ru": "Rustic", "br": "Brown", "sap": "Sap"}
    for bucket in buckets:
        ordered = sorted(bucket, key=lambda tok: (tok.top, tok.x0))
        bits: list[str] = []
        for tok in ordered:
            word = tok.text.strip(".,").strip()
            key = word.casefold().rstrip(".")
            word = expand.get(key, word)
            if word.casefold() == "qswo":
                word = "QSWO"
            bits.append(word)
        label = " ".join(bits)
        label = re.sub(r"\s+,", ",", label)
        label = customer_text(label) or label
        parts = [part.strip() for part in label.split(",") if part.strip()]
        headers.append("\n".join(parts) if len(parts) > 1 else label)
    return headers


def _salt_is_size(text: str) -> bool:
    return bool(re.search(r"\d", text) and re.search(r"(?i)\"|round|x|leaf|bench", text))


def _parse_salt_options(lines: list[list[Tok]], stats: Stats, multiplier: float) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    colors: list[list[str]] = []
    chair = "15"
    table = "75"
    blob = "\n".join(_line_text(line) for line in lines)
    found = re.search(r"\$(\d+)\s+per chair and \$(\d+)\s+per table", blob, re.I)
    if found:
        chair, table = found.group(1), found.group(2)
    current: list[str] | None = None
    for line in lines:
        raw = _line_text(line)
        if should_drop_line(raw) or re.search(r"(?i)salt creek|prices effective|finish options|standard color", raw):
            continue
        if re.search(r"(?i)markup|cost|pricelist|unfinished|update our color", raw):
            continue
        codes = [tok.text for tok in line if re.match(r"(?i)^(?:OCS|FC|D22)", tok.text)]
        if any(tok.text.upper().startswith("OCS") for tok in line):
            if current:
                colors.append(current)
            ocs = next(tok.text for tok in line if tok.text.upper().startswith("OCS"))
            match = ""
            for tok in line:
                if tok.text != ocs and re.match(r"(?i)^(?:FC|D22)", tok.text):
                    match = tok.text
                    break
            name_bits = [
                tok.text
                for tok in line
                if tok.text not in {ocs, match} and not re.match(r"(?i)^(?:OCS|FC|D22)", tok.text)
            ]
            # Keep the name in the same cell as the match code. A third
            # filled text cell is treated as another table header.
            finish = ", ".join(
                part for part in (match, customer_text(" ".join(name_bits))) if part
            )
            current = [ocs, finish, ""]
            continue
        if current and not codes and line and line[0].x0 > 200:
            current[1] = customer_text(f"{current[1]} {raw}").strip()
            continue
        if current:
            colors.append(current)
            current = None
    if current:
        colors.append(current)
    _emit_table(
        rows,
        stats,
        "Finish Options",
        ["Color", "Finish", "Add"],
        colors,
        [
            f"Other colors add ${chair} per chair and ${table} per table",
            "The color list is updated once a year",
        ],
    )
    return rows


def _parse_salt_additional(lines: list[list[Tok]], stats: Stats, multiplier: float) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    seen: set[str] = set()
    body: list[list[str]] = []
    for line in lines:
        raw = _line_text(line).strip()
        if not raw or should_drop_line(raw):
            continue
        if re.search(r"(?i)salt creek|prices effective|additional options|below is a list|finishing chairs|finishing benches", raw):
            if re.search(r"(?i)^finishing", raw):
                label = customer_text(raw)
                if label and label not in seen:
                    seen.add(label.casefold())
                    body.append([label, "", ""])
            continue
        match = re.match(r"^(\d+)\.\s*(.+)$", raw)
        text = match.group(2) if match else raw
        cleaned = customer_text(text, multiplier)
        if not cleaned:
            continue
        key = cleaned.casefold()
        if key in seen:
            stats.dropped(f"Duplicate additional option: {cleaned}")
            continue
        seen.add(key)
        body.append([cleaned, "", ""])
    # A 3-column option list with an empty middle is still a real table.
    # Drop rows that are only a heading with no amount by keeping every cleaned line.
    kept = [row for row in body if row[0] and not re.fullmatch(r"(?i)finishing (?:chairs|benches)", row[0])]
    headings = [row[0] for row in body if re.fullmatch(r"(?i)finishing (?:chairs|benches)", row[0])]
    notes = headings + ["Tables, chairs, and benches only. Custom sizes have no warranty."]
    _emit_table(rows, stats, "Additional Options", ["Option", "Detail", "Add"], [[row[0], "", ""] for row in kept], notes)
    # The amount is already inside the option sentence, so Detail and Add stay blank.
    # Blank Add cells are fine. A header of 3 columns is required.
    return rows


def _parse_salt(path: Path, stats: Stats) -> list[ProcessedRow]:
    spec = builder_by_key("salt")
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [str(spec["title"])])]
    multiplier = float(spec["multiplier"])
    buffer: list[list[str]] = []
    buf_key = ""
    buf_headers: list[str] = []
    buf_notes: list[str] = []

    def flush() -> None:
        nonlocal buffer, buf_notes
        if buffer:
            _emit_table(rows, stats, buf_key, buf_headers, buffer, buf_notes)
        buffer = []
        buf_notes = []

    for page_no, lines in _pdf_lines(path):
        if not lines:
            stats.dropped(f"Blank source page {page_no}")
            continue
        blob = "\n".join(_line_text(line) for line in lines)
        title = _salt_title(lines)
        if re.search(r"(?i)quick\s*ship|table of contents", blob) or re.search(r"@", blob):
            stats.drop("Cover email, access code, and digital-copy charge" if "@" in blob else title or "Skipped front matter")
            continue
        if title.casefold().startswith("finish options"):
            flush()
            rows.extend(_parse_salt_options(lines, stats, multiplier))
            continue
        if title.casefold().startswith("additional options"):
            flush()
            rows.extend(_parse_salt_additional(lines, stats, multiplier))
            continue
        fin_at = next((i for i, line in enumerate(lines) if _salt_pairs(line)), None)
        if fin_at is None:
            stats.dropped(f"Salt Creek page {page_no} {title or 'untitled'} has no finished prices")
            continue
        pairs = _salt_pairs(lines[fin_at])
        header_words: list[Tok] = []
        pre_notes: list[str] = []
        single_rows: list[tuple[str, str, str]] = []
        single_detail = ""
        for line in lines[:fin_at]:
            raw = _line_text(line)
            if should_drop_line(raw) or re.search(r"(?i)^salt creek|^prices effective|^january", raw):
                continue
            if title and raw.strip().casefold().startswith(title.casefold()[:12]):
                continue
            vocab = [tok for tok in line if _SALT_WOOD.match(tok.text.strip(".,"))]
            if len(vocab) >= 2:
                header_words.extend(vocab)
                continue
            price_toks = [
                tok
                for tok in line
                if _SALT_PRICE_RE.match(tok.text) and tok.x0 >= 100
            ]
            text = customer_text(raw, multiplier)
            if not text:
                continue
            if price_toks and _salt_is_size(raw):
                amount = price_of(Decimal(price_toks[0].text), multiplier)
                size = normalize_measure(_line_text([tok for tok in line if tok not in price_toks]))
                single_rows.append((size, single_detail, amount))
                continue
            add = re.search(r"(?i)\badd\s+(\d+)\b", raw)
            if add and not raw.strip().startswith("$"):
                text = customer_text(re.sub(r"(?i)\badd\s+(\d+)\b", r"add $\1", raw), multiplier)
            if re.search(r"(?i)^benches\b|^tops\b|^resawn\b", text):
                single_detail = text
            pre_notes.append(text)
        headers = _salt_headers(header_words, pairs) if header_words else []
        if len(headers) != len(pairs):
            stats.dropped(
                f"Salt Creek page {page_no} {title}: header groups {len(headers)} vs {len(pairs)} finished columns"
            )
            headers = [f"Wood {i + 1}" for i in range(len(pairs))]
        if single_rows:
            flush()
            _emit_table(
                rows,
                stats,
                f"{title}, {single_detail}" if single_detail else title,
                ["Item", "Description", "Price"],
                [[size, detail, price] for size, detail, price in single_rows],
                [note for note in pre_notes if note and "add $" in note.casefold()],
            )
        size = ""
        group = ""
        page_notes = [note for note in pre_notes if note and "add $" not in note.casefold() or not single_rows]
        for line in lines[fin_at + 1 :]:
            raw = _line_text(line).strip()
            if not raw or should_drop_line(raw):
                continue
            if re.search(r"(?i)^salt creek|^prices effective|^january", raw):
                continue
            price_toks = [
                tok
                for tok in line
                if _SALT_PRICE_RE.match(tok.text) and tok.x0 >= 100
            ]
            finished: list[tuple[int, str]] = []
            for tok in price_toks:
                slot = _salt_finished(tok.x0, pairs)
                if slot is not None:
                    finished.append((slot, price_of(Decimal(tok.text), multiplier)))
            left = customer_text(_line_text([tok for tok in line if tok not in price_toks]), multiplier)
            if len(finished) < 2:
                if left and re.search(r"(?i)\badd\b|leaves are|comes standard|for ", left):
                    page_notes.append(left if "$" in left or not re.search(r"\badd\s+\d+\b", raw, re.I) else customer_text(re.sub(r"(?i)\badd\s+(\d+)\b", r"add $\1", raw), multiplier))
                elif left and _salt_is_size(raw):
                    size = normalize_measure(left)
                    group = ""
                elif left:
                    group = left
                    if re.search(r"(?i)^benches\b|^tops\b", left):
                        size = ""
                if price_toks and len(finished) < 2:
                    stats.dropped(f"Salt Creek page {page_no} stray price on {left or raw[:40]}")
                continue
            if left and _salt_is_size(left) and not re.search(r"(?i)\b(solid|leaf|leaves)\b", left):
                size = normalize_measure(left)
                label = size
            elif left and re.search(r"(?i)^(solid|\d+\s+leaves?)$", left):
                label = ", ".join(bit for bit in (size, left) if bit)
            elif left:
                label = ", ".join(bit for bit in (size, group, normalize_measure(left) if _salt_is_size(left) else left) if bit)
                if _salt_is_size(left):
                    size = normalize_measure(left)
            else:
                label = ", ".join(bit for bit in (size, group) if bit)
            cells = [label] + [""] * len(headers)
            for slot, value in finished:
                if slot + 1 < len(cells):
                    cells[slot + 1] = value
            key = title
            if buffer and (key != buf_key or ["Item", *headers] != buf_headers):
                flush()
            buf_key = key
            buf_headers = ["Item", *headers]
            buffer.append(cells)
        if page_notes:
            for note in page_notes:
                cleaned = customer_text(note, multiplier) if "$" not in note else note
                if cleaned and cleaned not in buf_notes:
                    buf_notes.append(cleaned)
    flush()
    stats.drop("Quick Ship page. Those sizes stay in the regular tables when they have finished prices")
    stats.drop("Trestle bench page prints January 1, 2025. Prices kept. Sheet date is January 1, 2026")
    _require(rows, ["$1,991", "$1,469", "$1,026"], "Salt Creek Tables")
    return rows


# ---------------------------------------------------------------------------
# Beaverdam Outdoor
# ---------------------------------------------------------------------------

def _parse_beaverdam(path: Path, stats: Stats) -> list[ProcessedRow]:
    spec = builder_by_key("beaverdam")
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [str(spec["title"])])]
    multiplier = float(spec["multiplier"])
    section = "Poly Furniture"
    notes: list[str] = []
    buffer: list[list[str]] = []
    headers = ["Item", "Description", "Size", "Standard", "Woodgrain"]
    one_price = False
    engraving = False
    seat_note_done = False

    def flush() -> None:
        nonlocal buffer
        head = ["Item", "Description", "Size", "Price"] if one_price else headers
        _emit_table(rows, stats, section, head, buffer, notes)
        buffer = []
        notes.clear()

    for _page_no, lines in _pdf_lines(path, ytol=2.2):
        for line in lines:
            raw = _line_text(line).strip()
            if not raw or should_drop_line(raw):
                continue
            if re.search(r"(?i)engraving|surcharge|pieces\s*=", raw):
                engraving = True
                stats.drop("Small-quantity engraving surcharge")
                continue
            if engraving and not re.search(r"(?i)collection|picnic|planter|accessor|console|add ons|casual", raw):
                continue
            engraving = False
            if re.search(r"(?i)please note", raw):
                if not seat_note_done:
                    notes.append("Chair dimensions are the seat, not the overall size")
                    seat_note_done = True
                continue
            moneys = [tok for tok in line if money_amount(tok.text) is not None and tok.text.startswith("$")]
            if not moneys:
                if re.search(r"(?i)^code\b|std=standard", raw) and not re.search(
                    r"(?i)collection|picnic|planter|accessor|add ons|casual|furniture", raw
                ):
                    continue
                label = customer_text(raw, multiplier)
                label = re.sub(
                    r"(?i)\b(?:l\.?\s*w\.?\s*h\.?|d\.?\s*w\.?\s*h\.?|l\.?\s*w\.?\s*d\.?|"
                    r"std price|wg price|standard|woodgrain)\b",
                    "",
                    label,
                )
                label = re.sub(r"\s{2,}", " ", label).strip(" ,;")
                if not label:
                    continue
                if re.search(
                    r"(?i)collection|picnic|planter|accessor|add ons|casual time|furniture|entertainment",
                    label,
                ):
                    flush()
                    section = re.sub(r"\([^)]*\)", "", label)
                    section = re.sub(r"\s{2,}", " ", section).strip(" ,;")
                    section = re.sub(r"(?i)\s+collection$", "", section).strip() or label
                    one_price = False
                    if re.search(r"(?i)6 color", raw):
                        one_price = True
                        notes.append("Available in 6 color options")
                    if re.search(r"(?i)cushion", raw):
                        notes.append("Chairs are priced with cushions")
                continue
            if re.search(r"(?i)available in 6 color", raw):
                one_price = True
            code = ""
            desc: list[str] = []
            dims: list[str] = []
            for tok in line:
                if tok in moneys:
                    continue
                if not code and re.match(r"(?i)^[A-Z]{1,4}(?:-[A-Z0-9]+)+$", tok.text):
                    code = tok.text.upper()
                    continue
                if tok.x0 >= 340 and re.search(r"\d", tok.text):
                    dims.append(tok.text)
                else:
                    desc.append(tok.text)
            description = feet_or_inches(customer_text(" ".join(desc), multiplier))
            size = normalize_measure(feet_or_inches(" ".join(dims)))
            if not code and not description:
                continue
            values = [price_of(money_amount(tok.text) or Decimal(0), multiplier) for tok in moneys[:2]]
            if len(values) == 1:
                if not one_price and buffer:
                    flush()
                one_price = True
                cells = [code, description, size, values[0]]
            else:
                if one_price and buffer:
                    flush()
                    one_price = False
                while len(values) < 2:
                    values.append(values[-1] if values else "")
                cells = [code, description, size, values[0], values[1]]
            buffer.append(cells)
    flush()
    stats.drop("Phone, fax, email, and the outdoor-poly tagline")
    _require(rows, ["$1,631", "$1,361", "$5,249", "CT-RC", "MA-A"], "Beaverdam Outdoor")
    return rows


# ---------------------------------------------------------------------------
# Rustic Barrel Designs
# ---------------------------------------------------------------------------

_RUSTIC_SECTIONS = {
    "tables": "Tables",
    "seating": "Seating",
    "seating, cont.": "Seating",
    "seating cont.": "Seating",
    "hutches": "Hutches",
    "wine": "Wine",
    "occasionals": "Occasionals",
    "vanities": "Vanities",
    "specialties": "Specialties",
    "outdoor": "Outdoor",
    "recliners & upholstered": "Recliners and Upholstered",
    "recliners and upholstered": "Recliners and Upholstered",
}


def _rustic_section_name(text: str) -> str | None:
    key = " ".join(text.replace("&", " and ").split()).casefold().strip(" .")
    key = key.replace(" and ", " & ") if "recliner" in key else key
    if key in _RUSTIC_SECTIONS:
        return _RUSTIC_SECTIONS[key]
    key2 = key.replace(" & ", " and ")
    return _RUSTIC_SECTIONS.get(key2)


def _rustic_continuation(name: str) -> bool:
    text = name.strip()
    if not text:
        return True
    if text.startswith("-") or text.startswith("("):
        return True
    if re.match(r"(?i)^(also|shown|all ocs|seat\b|back size|color\b|cushioned|add\b)", text):
        return True
    if re.match(r"^\d", text) and not re.match(r"(?i)^\d+\s+barrel", text):
        return True
    return False


def _parse_rustic(path: Path, stats: Stats) -> list[ProcessedRow]:
    spec = builder_by_key("rustic")
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [str(spec["title"])])]
    multiplier = float(spec["multiplier"])
    species = "Burnt Hickory"
    section = ""
    items: list[dict[str, str]] = []
    open_item: dict[str, object] | None = None
    seen_keys: set[tuple[str, str, str, str]] = set()

    def flush_item() -> None:
        nonlocal open_item
        if not open_item:
            return
        sku = str(open_item.get("sku") or "")
        names = [str(part) for part in open_item.get("names", [])]
        dims = [str(part) for part in open_item.get("dims", [])]
        prices: list[tuple[str, str]] = list(open_item.get("prices", []))  # type: ignore[arg-type]
        sec = str(open_item.get("section") or section)
        spec_name = str(open_item.get("species") or species)
        blob = " ".join(names)
        if re.search(r"(?i)\bunfinished\b", blob):
            stats.drop(f"{spec_name} item {sku or '?'} unfinished")
            open_item = None
            return
        if not prices or not (sku or names):
            label = sku or blob[:40] or "blank"
            stats.dropped(f"{spec_name} {sec}: dropped {label} with no price")
            open_item = None
            return
        names = [re.sub(r"(?i)^finished\s+", "", name).strip() for name in names]
        base = customer_text(" ".join(names), multiplier)
        dim = customer_text(feet_or_inches(" ".join(dims)), multiplier)
        description = _join_desc(base, dim)
        for index, (variant, price) in enumerate(prices):
            variant_text = customer_text(feet_or_inches(variant), multiplier)
            desc = description if index == 0 else _join_desc(base, variant_text)
            if index == 0 and variant_text and variant_text.casefold() not in desc.casefold():
                desc = _join_desc(desc, variant_text)
            key = (spec_name, sec, sku, price, desc.casefold())
            if key in seen_keys:
                stats.dropped(f"Duplicate row {sku} {desc[:40]} {price}")
                continue
            seen_keys.add(key)
            items.append(
                {
                    "species": spec_name,
                    "section": sec,
                    "sku": sku,
                    "description": desc,
                    "price": price,
                }
            )
        open_item = None

    for page_no, lines in _pdf_lines(path, ytol=3.0):
        for line in lines:
            if not line or line[0].top < 62:
                continue
            raw = _line_text(line).strip()
            if not raw or should_drop_line(raw):
                continue
            if re.search(r"(?i)continued on next page|item#|description|dimensions|^price$", raw):
                continue
            if re.search(r"(?i)pricing", raw) and re.search(r"(?i)hickory|qswo|elm", raw):
                flush_item()
                if re.search(r"(?i)qswo|elm", raw):
                    species = "Rustic QSWO, Hickory, and Elm"
                else:
                    species = "Burnt Hickory"
                continue
            section_name = _rustic_section_name(raw)
            if (
                section_name
                and len(line) <= 4
                and not any(tok.text.startswith("$") for tok in line)
            ):
                flush_item()
                section = section_name
                continue
            sku = ""
            price = ""
            names: list[str] = []
            dims: list[str] = []
            for tok in line:
                if not sku and 140 <= tok.x0 <= 200 and re.match(r"^\d{3}(?:-[A-Z0-9]+)?$", tok.text, re.I):
                    sku = tok.text.upper()
                elif tok.x0 > 540 and money_amount(tok.text):
                    price = price_of(money_amount(tok.text) or Decimal(0), multiplier)
                elif tok.x0 >= 400 and not (tok.x0 > 540):
                    dims.append(tok.text)
                elif (
                    tok.x0 > 340
                    and re.fullmatch(r"\d{3}", tok.text)
                    and not any(other.x0 < 250 and re.search(r"\d", other.text) for other in line)
                    and not any(other.text.startswith("$") for other in line)
                ):
                    stats.dropped(f"Rustic page {page_no} orphan item number {tok.text}")
                elif tok.x0 >= 190:
                    names.append(tok.text)
            name = " ".join(names).strip(" -")
            dim = " ".join(dims).strip()
            if re.match(r"(?i)^add\b", name) and not sku:
                flush_item()
                note = customer_text(raw, multiplier)
                if note and section:
                    items.append(
                        {
                            "species": species,
                            "section": section,
                            "sku": "",
                            "description": "",
                            "price": "",
                            "note": note,
                        }
                    )
                continue
            if re.search(r"(?i)clocks are available", raw):
                flush_item()
                note = customer_text(raw, multiplier)
                items.append(
                    {
                        "species": species,
                        "section": section,
                        "sku": "",
                        "description": "",
                        "price": "",
                        "note": note,
                    }
                )
                continue
            new_name = bool(name) and not _rustic_continuation(name)
            if open_item and new_name and (open_item.get("prices") or (sku and sku != open_item.get("sku") and open_item.get("sku"))):
                flush_item()
            if open_item is None and (sku or name or price):
                open_item = {
                    "sku": "",
                    "names": [],
                    "dims": [],
                    "prices": [],
                    "section": section or "Furniture",
                    "species": species,
                }
            if open_item is None:
                continue
            if sku and not open_item.get("sku"):
                open_item["sku"] = sku
            elif sku and sku != open_item.get("sku") and open_item.get("prices"):
                flush_item()
                open_item = {
                    "sku": sku,
                    "names": [],
                    "dims": [],
                    "prices": [],
                    "section": section or "Furniture",
                    "species": species,
                }
            if name:
                open_item["names"].append(name)  # type: ignore[union-attr]
            if dim:
                open_item["dims"].append(dim)  # type: ignore[union-attr]
            if price:
                variant = name if _rustic_continuation(name) else ""
                open_item["prices"].append((variant, price))  # type: ignore[union-attr]
        # A page break does not end an item that started at the bottom.
    flush_item()

    # Report same item numbers across the two species lists.
    by_sku: dict[str, list[dict[str, str]]] = {}
    for item in items:
        if item.get("sku") and item.get("price"):
            by_sku.setdefault(item["sku"], []).append(item)
    for sku, group in sorted(by_sku.items()):
        species_prices = {(item["species"], item["price"], item["description"][:48]) for item in group}
        prices = {item["price"] for item in group}
        species_set = {item["species"] for item in group}
        if len(species_set) > 1 and len(prices) > 1:
            stats.duplicate_report.append(
                f"Item {sku} differs by species: " + "; ".join(f"{a} {c} {b}" for a, b, c in species_prices)
            )
        elif len(species_set) > 1 and len(prices) == 1:
            stats.duplicate_report.append(f"Item {sku} is ${next(iter(prices)).lstrip('$')} in both species lists")

    current = ""
    body: list[list[str]] = []
    notes: list[str] = []

    def flush_sec() -> None:
        nonlocal body, notes, current
        if body or notes:
            _emit_table(rows, stats, current, ["Item", "Description", "Price"], body, notes)
        body = []
        notes = []

    for item in items:
        if item.get("note") and not item.get("price"):
            key = f"{item['species']}, {item['section']}"
            if key != current:
                flush_sec()
                current = key
            notes.append(str(item["note"]))
            continue
        key = f"{item['species']}, {item['section']}"
        if key != current:
            flush_sec()
            current = key
        body.append([item["sku"], item["description"], item["price"]])
    flush_sec()
    stats.drop("Vendor name, street, fax, and the scroll-down line")
    stats.drop("Unfinished plain barrel, both species lists")
    _require(rows, ["$9,607", "$1,283", "$1,836", "$864", "149"], "Rustic Barrel Designs")
    return rows


# ---------------------------------------------------------------------------
# Entry points
# ---------------------------------------------------------------------------

def detect_builder_key(path: Path) -> str:
    name = path.name.casefold()
    if "genuine" in name:
        return "genuine"
    if "salt" in name:
        return "salt"
    if "beaver" in name:
        return "beaverdam"
    if "rustic" in name or "barrel" in name:
        return "rustic"
    raise ValueError(f"Could not tell which archive-batch 4 builder this PDF is: {path}")


def process_builder_pdf(path: Path, builder_key: str) -> tuple[list[ProcessedRow], dict]:
    spec = builder_by_key(builder_key)
    stats = Stats()
    with pdfplumber.open(path) as pdf:
        stats.source_pages = len(pdf.pages)
    if builder_key == "genuine":
        parsed = _parse_genuine(path, stats)
    elif builder_key == "salt":
        parsed = _parse_salt(path, stats)
    elif builder_key == "beaverdam":
        parsed = _parse_beaverdam(path, stats)
    elif builder_key == "rustic":
        parsed = _parse_rustic(path, stats)
    else:
        raise KeyError(builder_key)
    rows = _blank_price_outliers(_dedupe_prose(collapse_blank_rows(parsed)))
    hits = forbidden_hits(rows)
    if hits:
        raise ValueError(f"{spec['name']} output still has customer-forbidden wording: {hits[:8]}")
    return rows, {
        "builder": spec["name"],
        "key": builder_key,
        "price_list_date": spec["price_list_date"],
        "multiplier": float(spec["multiplier"]),
        "passthrough": bool(spec["passthrough"]),
        "source_pages": stats.source_pages,
        "price_rows": stats.price_rows,
        "dropped_unfinished": stats.dropped_unfinished,
        "dropped_rows": stats.dropped_rows[:40],
        "duplicate_report": stats.duplicate_report[:40],
        "outlier_notes": _outlier_notes(rows),
        "notes": stats.notes[:12],
        "sections": [[name, count] for name, count in stats.sections[:80]],
    }


def process_path(path: Path) -> tuple[list[ProcessedRow], dict]:
    return process_builder_pdf(path, detect_builder_key(path))


def pdf_build_kwargs(builder_name: str) -> dict:
    spec = next(b for b in BUILDERS if b["name"] == builder_name)
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": spec["title"],
        "invariant": True,
        "description_min_only": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "keep_grouped_headers": True,
        "all_landscape": True,
        "percent_cells_are_values": True,
    }
