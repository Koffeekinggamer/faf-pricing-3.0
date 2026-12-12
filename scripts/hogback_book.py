"""Hogback Design And Finishing retail book.

Reads the visible Pricing sheet (two finished tiers) and the Title Page
global options. The hidden MASTER grid is never opened. Retail is
``ceil(amount * multiplier)`` once, with Decimal. Empty price cells stay
blank. Hogback-only; other builders do not import this module.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path
from typing import Any

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import transform_text_prices

BUILDER_NAME = "Hogback Design And Finishing"
MULTIPLIER_DEFAULT = 2.7
PRICE_LIST_DATE = "2026-04-01"
DOC_TITLE = f"{BUILDER_NAME} | Foothills Amish Furniture"

_MULT = Decimal(str(MULTIPLIER_DEFAULT))

_CODE_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9\-]*$")
_COLLECTION_RE = re.compile(r"\bcollection\b", re.I)
_EFFECTIVE_MDY_RE = re.compile(
    r"effective\s+(\d{1,2})/(\d{1,2})/(\d{2,4})",
    re.I,
)
_EFFECTIVE_LONG_RE = re.compile(
    r"effective\s+([A-Za-z]+)\s+(\d{1,2}),\s+(\d{4})",
    re.I,
)
_PERCENT_ADD_RE = re.compile(
    r"\b(?:add|deduct|subtract)\s+(\d+(?:\.\d+)?)\s*%",
    re.I,
)
_SPECIES_FOR_RE = re.compile(
    r"prices listed (?:are )?for:\s*(.+)",
    re.I,
)
_ADD_35_RE = re.compile(r"add\s+35%\s+for:\s*(.+)", re.I)
_PAINT_GLAZE_RE = re.compile(r"paint\s+and\s+glaze\s+add\s+(\d+)\s*%", re.I)
_PAINT_ONLY_RE = re.compile(r"paint\s+only\s+add\s+(\d+)\s*%", re.I)
_UNFINISHED_CLAUSE_RE = re.compile(
    r"\b(?:for\s+)?unfinished\s+items\s+(?:deduct|subtract)\s+\d+\s*%\.?",
    re.I,
)
_SHIP_CLAUSE_RE = re.compile(
    r"\bshipping\s+to\s+finish\s+shop\s+add\s+\$?\s*\d+\.?",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|unfinished|cost|approx|markup|multiplier|password)\b|"
    r"call\s+for|"
    r"[\w.+-]+@[\w.-]+\.\w+|"
    r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b|"
    r"https?://|\bwww\.",
    re.I,
)
_LABEL_ONLY = frozenset(
    {
        "standard features",
        "options",
        "option",
        "add",
        "deduct",
        "available glass options",
        "features",
    }
)

_FRACTIONS = {
    "\u00bc": "1/4",
    "\u00bd": "1/2",
    "\u00be": "3/4",
    "\u2153": "1/3",
    "\u215b": "1/8",
    "\u215c": "3/8",
    "\u215d": "5/8",
    "\u215e": "7/8",
    "\u00bc": "1/4",
}
_BULLETS = frozenset({"\u2219", "\u2022", "\u00b7", "\u2024", "\u2043", "\u25aa", "\u25a0"})
_DASHES = frozenset({"\u2010", "\u2011", "\u2012", "\u2013", "\u2014", "\u2015", "\u2212"})


@dataclass
class HogbackParse:
    rows: list[ProcessedRow] = field(default_factory=list)
    item_count: int = 0
    priced_cells: int = 0
    warnings: list[str] = field(default_factory=list)


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    """Opt-in PDF flags. Defaults in the shared builder stay unchanged."""
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
    }


def is_hogback_builder(builder_name: str | None) -> bool:
    return (builder_name or "").strip().casefold() == BUILDER_NAME.casefold()


def is_hogback_workbook(path: Path) -> bool:
    """True for this vendor's two-tier Pricing workbook, not every Viztech file."""
    if path.suffix.lower() not in {".xlsx", ".xlsm"} or not path.is_file():
        return False
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        names = {ws.title.casefold() for ws in wb.worksheets}
        if not {"pricing", "title page", "master"}.issubset(names):
            return False
        ws = next(w for w in wb.worksheets if w.title.casefold() == "pricing")
        rows = ws.iter_rows(min_row=1, max_row=4, max_col=5, values_only=True)
        header = None
        for row in rows:
            left = "" if row[0] is None else str(row[0]).strip().casefold()
            if left in {"item #", "item#"}:
                header = row
                break
        if header is None or len(header) < 5:
            return False
        woods = " ".join(
            "" if header[i] is None else str(header[i]) for i in (3, 4)
        ).casefold()
        return "hickory" in woods and "maple" in woods
    finally:
        wb.close()


def hogback_price_list_date(path: Path) -> date | None:
    """Printed effective date from Title Page or Pricing, when present."""
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        chunks: list[str] = []
        for title in ("Title Page", "Pricing"):
            ws = next((w for w in wb.worksheets if w.title.casefold() == title.casefold()), None)
            if ws is None:
                continue
            limit = 80 if title == "Title Page" else 30
            for i, row in enumerate(ws.iter_rows(max_col=5, values_only=True)):
                if i >= limit and title == "Title Page":
                    break
                if title == "Pricing" and i > 909:
                    break
                for cell in row:
                    if isinstance(cell, str) and "effective" in cell.casefold():
                        chunks.append(cell)
        return _date_from_texts(chunks)
    finally:
        wb.close()


def retail_ceil(amount: Decimal, multiplier: Decimal | float | str | None = None) -> int:
    """Whole dollars: ceil(amount x multiplier) with Decimal, never float math."""
    mult = _MULT if multiplier is None else Decimal(str(multiplier))
    return int((amount * mult).to_integral_value(rounding=ROUND_UP))


def ascii_plain(text: str) -> str:
    """Map fraction and bullet glyphs to ASCII. Drops other non-ASCII."""
    if not text:
        return ""
    out: list[str] = []
    for ch in str(text):
        if ch in _FRACTIONS:
            repl = _FRACTIONS[ch]
            if out and out[-1].isdigit():
                out.append(" ")
            out.append(repl)
            continue
        if ch == "\u2044":
            out.append("/")
            continue
        if ch in _BULLETS:
            out.append(", ")
            continue
        if ch in _DASHES:
            out.append("-")
            continue
        if ch in {"\u2018", "\u2019"}:
            out.append("'")
            continue
        if ch in {"\u201c", "\u201d"}:
            out.append('"')
            continue
        if ord(ch) < 128:
            out.append(ch)
    cleaned = "".join(out).replace("\n", " ")
    cleaned = re.sub(r"\s+,", ",", cleaned)
    cleaned = re.sub(r",(?:\s*,)+", ", ", cleaned)
    cleaned = re.sub(r"[ \t]+", " ", cleaned)
    return cleaned.strip(" ,")


def scrub_dropped_clauses(text: str) -> str:
    """Remove unfinished-deduct and finish-shop shipping. Keep the rest."""
    t = _UNFINISHED_CLAUSE_RE.sub("", text)
    t = _SHIP_CLAUSE_RE.sub("", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+\.", ".", t)
    t = t.strip(" .;-")
    if re.search(r"\bunfinished\b|\bfinish\s+shop\b", t, re.I):
        return ""
    return t


def hogback_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            s = str(cell)
            if _FORBIDDEN_RE.search(s):
                bad.append(s)
            if "\u2014" in s or "\u2013" in s:
                bad.append(s)
            if any(ord(ch) > 127 and ch not in " " for ch in s):
                # Allow nothing non-ASCII in Hogback output.
                if any(ord(ch) > 127 for ch in s):
                    bad.append(s)
    return bad


def assemble_hogback_rows(
    pricing_grid: list[list],
    title_grid: list[list] | None = None,
    *,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> HogbackParse:
    """Pure parse of plain grids. No file I/O and no MASTER sheet."""
    mult = Decimal(str(multiplier))
    parsed = HogbackParse()
    species_top = ""
    pricing_rows, species_top, item_count, priced = _parse_pricing(pricing_grid, mult)
    parsed.item_count = item_count
    parsed.priced_cells = priced
    title_rows, title_priced = _parse_title(title_grid or [], mult, species_top)
    parsed.priced_cells += title_priced
    parsed.rows = [ProcessedRow(RowKind.TITLE, [f"{BUILDER_NAME} Retail Price List"])]
    parsed.rows.extend(title_rows)
    parsed.rows.extend(pricing_rows)
    bad = hogback_forbidden_text(parsed.rows)
    if bad:
        parsed.warnings.extend(bad[:8])
    return parsed


def process_hogback_workbook(
    path: Path,
    *,
    multiplier: float = MULTIPLIER_DEFAULT,
) -> Any:
    """Load Pricing + Title Page caches only. Returns a ViztechBuildResult."""
    from scripts.viztech_book import ViztechBuildResult

    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        pricing = _grid_from_sheet(wb, "Pricing", max_col=5, max_row=909)
        title = _grid_from_sheet(wb, "Title Page", max_col=9, max_row=68)
    finally:
        wb.close()
    parsed = assemble_hogback_rows(pricing, title, multiplier=multiplier)
    if parsed.warnings:
        return ViztechBuildResult([], [], ["Markup", "Sheet1", "MASTER"], parsed.warnings)
    return ViztechBuildResult(
        parsed.rows,
        [],
        ["Markup", "Sheet1", "MASTER"],
        [],
    )


def write_hogback_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    opts = pdf_build_options(builder_name)
    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **opts,
    )


def _grid_from_sheet(wb: Any, title: str, *, max_col: int, max_row: int) -> list[list]:
    ws = next((w for w in wb.worksheets if w.title.casefold() == title.casefold()), None)
    if ws is None:
        return []
    last = min(ws.max_row or 0, max_row)
    grid: list[list] = []
    for r in range(1, last + 1):
        grid.append([ws.cell(r, c).value for c in range(1, max_col + 1)])
    return grid


def _date_from_texts(chunks: list[str]) -> date | None:
    for text in chunks:
        m = _EFFECTIVE_LONG_RE.search(text)
        if m:
            try:
                return datetime.strptime(
                    f"{m.group(1)} {int(m.group(2))} {m.group(3)}",
                    "%B %d %Y",
                ).date()
            except ValueError:
                continue
        m = _EFFECTIVE_MDY_RE.search(text)
        if m:
            month, day, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if year < 100:
                year += 2000
            try:
                return date(year, month, day)
            except ValueError:
                continue
    return None


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if value == int(value):
            return Decimal(int(value))
        return Decimal(str(value))
    if isinstance(value, Decimal):
        return value
    return None


def _is_wholesale_number(value: Any) -> bool:
    num = _as_decimal(value)
    return num is not None and num >= 1


def _is_percent_number(value: Any) -> bool:
    num = _as_decimal(value)
    return num is not None and Decimal("0") < num < 1


def _cell(row: list, idx: int) -> Any:
    if idx < len(row):
        return row[idx]
    return None


def _text(row: list, idx: int) -> str:
    value = _cell(row, idx)
    if value is None or isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
            return ""
    if not isinstance(value, str):
        return ""
    return ascii_plain(value)


def _money(amount: Decimal, multiplier: Decimal) -> str:
    return f"${retail_ceil(amount, multiplier):,}"


def _row_blank(row: list) -> bool:
    return not any(
        (isinstance(c, str) and c.strip()) or _is_wholesale_number(c) or _is_percent_number(c)
        for c in row[:5]
    )


def _is_code(text: str) -> bool:
    s = text.strip()
    if not s or " " in s or len(s) > 16:
        return False
    if not _CODE_RE.fullmatch(s):
        return False
    if not any(ch.isalpha() for ch in s):
        return False
    low = s.casefold()
    if low in _LABEL_ONLY or low in {"item", "item#"}:
        return False
    return True


def _is_item_row(row: list) -> bool:
    code = _text(row, 0)
    if not _is_code(code):
        return False
    return _is_wholesale_number(_cell(row, 3)) or _is_wholesale_number(_cell(row, 4))


def _is_col_header(row: list) -> bool:
    return _text(row, 0).casefold() in {"item #", "item#", "item"}


def _norm_label(text: str) -> str:
    return text.strip().rstrip(":").strip().casefold()


def _is_collection_name(text: str) -> bool:
    t = text.strip()
    if not t or len(t) > 60:
        return False
    if "price" in t.casefold():
        return False
    if _COLLECTION_RE.search(t):
        return True
    letters = [ch for ch in t if ch.isalpha()]
    return len(t) >= 8 and bool(letters) and t == t.upper()


def _looks_like_sentence(text: str) -> bool:
    words = text.split()
    return len(words) >= 6 or "price" in text.casefold()


def _is_policy_text(text: str) -> bool:
    low = text.casefold()
    return (
        "prices effective" in low
        or "prices listed" in low
        or "subject to change" in low
        or "unfinished" in low
        or "finish shop" in low
        or bool(_ADD_35_RE.search(text))
        or "pricelist effective" in low
    )


def _joined_text(row: list) -> str:
    parts = [_text(row, i) for i in range(min(5, len(row)))]
    return " ".join(p for p in parts if p).strip()


def _row_has_data(row: list[str]) -> bool:
    if row and row[0].strip():
        return True
    return any(cell.startswith("$") or cell.startswith("deduct") for cell in row[1:])


def _wood_key(label: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", label.casefold()).strip()


def _wood_label(text: str) -> str:
    t = ascii_plain(text.replace("\n", ", "))
    t = re.sub(r"\s*,\s*", ", ", t)
    t = re.sub(r"(?:,\s*)+", ", ", t)
    t = t.strip(" ,")
    if t.casefold() in {"", "finished"}:
        return ""
    return t


def _wrap_woods(label: str) -> str:
    parts = [p.strip() for p in label.split(",") if p.strip()]
    if not parts:
        return ""
    lines: list[str] = []
    buf: list[str] = []
    for part in parts:
        buf.append(part)
        if len(buf) == 2:
            lines.append(", ".join(buf))
            buf = []
    if buf:
        lines.append(", ".join(buf))
    return "\n".join(lines)


def _header_cells(tier1: str, tier2: str) -> list[str]:
    return [
        "Item #",
        "Description",
        "Dimensions",
        _wrap_woods(tier1) or tier1,
        _wrap_woods(tier2) or tier2,
    ]


def _only_text_cols(row: list) -> list[int]:
    found = []
    for i in range(5):
        if _text(row, i):
            found.append(i)
        elif i >= 3 and (_is_wholesale_number(_cell(row, i)) or _is_percent_number(_cell(row, i))):
            found.append(i)
    return found


def _finished_marker_row(row: list) -> bool:
    if _is_item_row(row) or _is_col_header(row):
        return False
    label = _text(row, 0)
    if not label:
        return False
    marks = {_text(row, 3).casefold(), _text(row, 4).casefold()}
    return "finished" in marks and not _is_wholesale_number(_cell(row, 3)) and not _is_wholesale_number(_cell(row, 4))


def _next_kind(rows: list[list], start: int) -> str:
    for j in range(start, min(start + 12, len(rows))):
        row = rows[j]
        if _row_blank(row):
            continue
        if _is_col_header(row):
            return "header"
        if _is_item_row(row):
            return "item"
        if _is_policy_text(_joined_text(row)):
            continue
        if _is_features_header(row):
            return "features"
        return "other"
    return "end"


def _is_features_header(row: list) -> bool:
    a = _norm_label(_text(row, 0))
    d = _norm_label(_text(row, 3))
    if _PERCENT_ADD_RE.search(_text(row, 0)) and ":" in (_cell(row, 0) or ""):
        # "Standard Features: Flush doors..." is a one-line note, not a block header.
        if a not in _LABEL_ONLY and not a.startswith("standard features"):
            return False
    labels = {a, d}
    if labels & {"standard features", "options", "available glass options"}:
        # A one-line "Standard Features: actual feature text" is not a block opener.
        raw_a = _text(row, 0)
        m = re.match(r"(?i)^(standard features|options|available glass options)\s*:\s*(.+)$", raw_a)
        if m and m.group(2).strip() and not _text(row, 3):
            return False
        return True
    return False


def _side_kind(label: str) -> str | None:
    low = _norm_label(label)
    if "feature" in low:
        return "features"
    if "option" in low or "glass" in low:
        return "options"
    return None


def _option_add(name: str, raw: Any, mode: str, multiplier: Decimal) -> tuple[str, str]:
    cleaned = ascii_plain(name)
    if not cleaned:
        return "", ""
    if isinstance(raw, str) and raw.strip():
        token = ascii_plain(raw)
        if token.casefold() in {"same", "same price"}:
            return cleaned, "same price"
        if "$" in token:
            return cleaned, transform_text_prices(token, float(multiplier))
    if _is_percent_number(raw):
        num = _as_decimal(raw) or Decimal("0")
        pct = (num * Decimal("100")).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        shown = f"{int(pct)}%"
        if mode == "deduct":
            return cleaned, f"deduct {shown}"
        return cleaned, shown
    if _is_wholesale_number(raw):
        amount = _as_decimal(raw)
        assert amount is not None
        shown = _money(amount, multiplier)
        if mode == "deduct":
            return cleaned, f"deduct {shown}"
        return cleaned, shown
    if "$" in cleaned:
        return transform_text_prices(cleaned, float(multiplier)), ""
    if cleaned.casefold() in {"same", "same price"}:
        return "Same price", "same price"
    return cleaned, ""


def _parse_block(
    rows: list[list],
    start: int,
    multiplier: Decimal,
) -> tuple[list[str], list[tuple[str, str]], int]:
    header = rows[start]
    left_kind = _side_kind(_text(header, 0)) or "features"
    right_kind = _side_kind(_text(header, 3))
    mode = "deduct" if "deduct" in _text(header, 4).casefold() else "add"
    features: list[str] = []
    options: list[tuple[str, str]] = []
    i = start + 1
    while i < len(rows):
        row = rows[i]
        if _row_blank(row):
            break
        if _is_col_header(row) or _is_item_row(row) or _is_features_header(row):
            break
        if _is_policy_text(_joined_text(row)) and not _text(row, 3):
            break
        label = _text(row, 0)
        if label and _is_collection_name(label) and not _text(row, 3):
            break
        if (
            label
            and not label.startswith("-")
            and not _text(row, 3)
            and not _is_wholesale_number(_cell(row, 4))
            and not _is_percent_number(_cell(row, 4))
            and i + 1 < len(rows)
            and _is_item_row(rows[i + 1])
            and _norm_label(label) not in _LABEL_ONLY
        ):
            break
        a = _text(row, 0)
        d = _text(row, 3)
        raw_e = _cell(row, 4)
        if a and _norm_label(a) not in _LABEL_ONLY:
            if left_kind == "features":
                features.append(a)
            else:
                options.append(_option_add(a, raw_e if right_kind is None else None, mode, multiplier))
        if d and _norm_label(d) not in _LABEL_ONLY:
            if right_kind == "features":
                features.append(d)
            else:
                options.append(_option_add(d, raw_e, mode, multiplier))
        i += 1
    # Drop empty option names and exact duplicates inside the block.
    seen: set[tuple[str, str]] = set()
    uniq: list[tuple[str, str]] = []
    for name, add in options:
        name = name.strip()
        if not name:
            continue
        key = (name.casefold(), add)
        if key in seen:
            continue
        seen.add(key)
        uniq.append((name, add))
    feat_out: list[str] = []
    seen_f: set[str] = set()
    for feat in features:
        feat = feat.strip(" -")
        if not feat or _norm_label(feat) in _LABEL_ONLY:
            continue
        key = feat.casefold()
        if key in seen_f:
            continue
        seen_f.add(key)
        feat_out.append(feat)
    return feat_out, uniq, i


def _append_feature_block(
    body: list[list[str]],
    features: list[str],
    options: list[tuple[str, str]],
) -> int:
    priced = 0
    if features:
        body.append(["", "Standard Features", "", "", ""])
        for feat in features:
            body.append(["", f"- {feat}", "", "", ""])
    if options:
        body.append(["", "Options", "", "", ""])
        for name, add in options:
            if add.startswith("$"):
                body.append(["", name, "", add, add])
                priced += 2
            elif add:
                body.append(["", name, add, "", ""])
            else:
                body.append(["", name, "", "", ""])
    return priced


def _parse_pricing(
    grid: list[list],
    multiplier: Decimal,
) -> tuple[list[ProcessedRow], str, int, int]:
    rows_out: list[ProcessedRow] = []
    body: list[list[str]] = []
    tier1 = "Tier 1"
    tier2 = "Tier 2"
    species_top = ""
    item_count = 0
    priced = 0

    def flush() -> None:
        nonlocal body
        if not body:
            return
        rows_out.append(ProcessedRow(RowKind.WIDE, _header_cells(tier1, tier2)))
        for row in body:
            rows_out.append(ProcessedRow(RowKind.WIDE, row))
        body = []

    def take_trailing_banners() -> list[list[str]]:
        """Rows with no item code and no price belong to the section that follows."""
        nonlocal body
        split = len(body)
        while split > 0 and not _row_has_data(body[split - 1]):
            split -= 1
        carried = body[split:]
        body = body[:split]
        return carried

    i = 0
    while i < len(grid):
        row = grid[i]
        if _row_blank(row):
            i += 1
            continue
        if _is_col_header(row):
            new1 = _wood_label(_text(row, 3))
            new2 = _wood_label(_text(row, 4))
            # A "Finished" header has no wood names. Keep the columns already in use.
            if new1 or new2:
                new1 = new1 or tier1
                new2 = new2 or tier2
                if _wood_key(new1) != _wood_key(tier1) or _wood_key(new2) != _wood_key(tier2):
                    carried = take_trailing_banners()
                    flush()
                    tier1, tier2 = new1, new2
                    body = carried
            i += 1
            continue
        if _is_features_header(row):
            features, options, i = _parse_block(grid, i, multiplier)
            priced += _append_feature_block(body, features, options)
            continue
        joined = _joined_text(row)
        if joined and _is_policy_text(joined):
            species = _ADD_35_RE.search(joined)
            if species and not species_top:
                species_top = ascii_plain(species.group(1))
            kept = scrub_dropped_clauses(joined)
            if kept and "$" in kept:
                kept = transform_text_prices(kept, float(multiplier))
            if kept:
                # Stay inside the product table so a note cannot open a short page.
                body.append(["", kept, "", "", ""])
            i += 1
            continue
        if _is_item_row(row):
            code = _text(row, 0)
            desc = _text(row, 1)
            dims = _text(row, 2)
            left_raw, right_raw = _cell(row, 3), _cell(row, 4)
            left = _money(_as_decimal(left_raw), multiplier) if _is_wholesale_number(left_raw) else ""
            right = _money(_as_decimal(right_raw), multiplier) if _is_wholesale_number(right_raw) else ""
            if left:
                priced += 1
            if right:
                priced += 1
            body.append([code, desc, dims, left, right])
            item_count += 1
            i += 1
            continue
        if _finished_marker_row(row):
            body.append(["", _text(row, 0), "", "", ""])
            i += 1
            continue
        label = _text(row, 0)
        if label and "options:" in label.casefold():
            note = scrub_dropped_clauses(label)
            if note and "$" in note:
                note = transform_text_prices(note, float(multiplier))
                priced += note.count("$")
            if note:
                body.append(["", note, "", "", ""])
            i += 1
            continue
        if label and _only_text_cols(row) == [0]:
            nxt = _next_kind(grid, i + 1)
            if _is_collection_name(label) or (
                nxt == "header" and not _looks_like_sentence(label)
            ):
                body.append(["", label, "", "", ""])
                i += 1
                continue
            if nxt == "item" and (
                len(label.split()) >= 4 or "shelf" in label.casefold() or "shelves" in label.casefold()
            ):
                body.append(["", label, "", "", ""])
                i += 1
                continue
            if _looks_like_sentence(label):
                kept = scrub_dropped_clauses(label)
                if kept and "$" in kept:
                    kept = transform_text_prices(kept, float(multiplier))
                    priced += kept.count("$")
                if kept:
                    body.append(["", kept, "", "", ""])
                i += 1
                continue
            body.append(["", label, "", "", ""])
            i += 1
            continue
        if label:
            body.append(["", label, _text(row, 1), "", ""])
        i += 1
    flush()
    return rows_out, species_top, item_count, priced


def _top_label(kind: str, name: str) -> str:
    match = re.search(r"(\d)\s*-?\s*door", name, re.I)
    if match:
        return f"{kind} top, {match.group(1)}-door"
    return f"{kind} top"


def _parse_title(
    grid: list[list],
    multiplier: Decimal,
    species_top: str,
) -> tuple[list[ProcessedRow], int]:
    if not grid:
        return [], 0
    prose: list[str] = []
    glass_names: list[str] = []
    glass_price: Decimal | None = None
    glass_unit = "per door"
    distress: list[tuple[str, Decimal]] = []
    percents: list[tuple[str, str]] = []
    barn: list[tuple[str, Decimal]] = []
    live: list[tuple[str, Decimal]] = []
    notes: list[str] = []
    in_glass = False
    priced = 0

    for row in grid:
        a = _text(row, 0)
        b = _text(row, 1)
        d = _text(row, 3)
        f = _text(row, 5)
        h = _text(row, 7)
        raw_a = _cell(row, 0)
        raw_d = _cell(row, 3)
        raw_i = _cell(row, 8)
        low_a = a.casefold()
        if "table of contents" in low_a or low_a.startswith("wholesale"):
            continue
        if _is_collection_name(a) and _as_decimal(raw_i) is not None and (_as_decimal(raw_i) or 0) < 40:
            # TOC page numbers sit in column I. Not part of the retail book.
            continue
        if low_a in {"hogback design & finishing", "hogback design and finishing"}:
            continue
        if "hutches" in low_a and "buffet" in low_a:
            prose.append("Finished hutches and buffets")
            continue
        if "available glass" in low_a:
            in_glass = True
        if in_glass and a and "available glass" not in low_a and not _is_wholesale_number(raw_a):
            if "per door" not in b.casefold():
                glass_names.append(a)
        if _is_wholesale_number(raw_a) and "door" in b.casefold():
            glass_price = _as_decimal(raw_a)
            glass_unit = "per door"
            in_glass = False
        if h and _is_wholesale_number(raw_i) and "distress" not in h.casefold() and h.casefold() != "add":
            amount = _as_decimal(raw_i)
            if amount is not None:
                distress.append((h, amount))
        if d:
            if _UNFINISHED_CLAUSE_RE.search(d):
                continue
            glaze = _PAINT_GLAZE_RE.search(d)
            only = _PAINT_ONLY_RE.search(d)
            if glaze:
                percents.append(("Paint and glaze", f"+{int(glaze.group(1))}%"))
            elif only:
                percents.append(("Paint only", f"+{int(only.group(1))}%"))
        if a.casefold().startswith("price for") and _is_wholesale_number(raw_d):
            amount = _as_decimal(raw_d)
            if amount is not None:
                barn.append((a, amount))
        if f.casefold().startswith("price for") and _is_wholesale_number(raw_i):
            amount = _as_decimal(raw_i)
            if amount is not None:
                live.append((f, amount))
        if "same price" in low_a:
            notes.append(a)
        if "hardware" in low_a or "glass knobs" in low_a:
            notes.append(a)
        if "subject to change" in low_a:
            prose.append("Prices are subject to change without notice.")
        if "effective" in low_a:
            when = _date_from_texts([a])
            if when:
                prose.insert(0, f"Effective {when.strftime('%B')} {when.day}, {when.year}")

    option_rows: list[list[str]] = []

    def add_option(name: str, detail: str, add: str, *, dollars: int = 0) -> None:
        nonlocal priced
        option_rows.append([ascii_plain(name), ascii_plain(detail), add])
        priced += dollars

    if glass_names and glass_price is not None:
        shown = _money(glass_price, multiplier)
        for name in glass_names:
            add_option(name, glass_unit, shown, dollars=1)
    for name, amount in distress:
        add_option(name, "distressing", _money(amount, multiplier), dollars=1)
    for name, add in percents:
        add_option(name, "", add)
    if species_top:
        add_option(species_top, "", "+35%")
    for name, amount in barn:
        add_option(_top_label("Barn floor", name), "top only", _money(amount, multiplier), dollars=1)
    for name, amount in live:
        add_option(_top_label("Live edge", name), "top only", _money(amount, multiplier), dollars=1)
    for note in notes:
        if "same price" in note.casefold():
            add_option(note, "", "same price")
        else:
            prose.append(note)

    out: list[ProcessedRow] = []
    for line in prose:
        if line:
            out.append(ProcessedRow(RowKind.PROSE, [line]))
    if option_rows:
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Options"]))
        out.append(ProcessedRow(RowKind.WIDE, ["Option", "Detail", "Add"]))
        for opt in option_rows:
            out.append(ProcessedRow(RowKind.WIDE, opt))
    return out, priced
