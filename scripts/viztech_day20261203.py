"""Day-pack (2026-12-03) Viztech parse rules.

Northpole Furniture, Oakland Wood, Oakwood Designs, Old Town Oak, and
Outdoor Retreat. All day-specific parsing lives here so the shared engine
stays a dispatch hook for every other builder.

These workbooks are two-up print grids (formula side empty when markup is
0, wholesale numbers on the source side), hidden Master grids, or an
unfinished-plus-finish-cost sheet. The shared row walker treats seat
counts, item numbers, and markup columns as prices and drops the finish
adder, so each builder is read from its own columns here. One wood is
never priced from another wood.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import is_dealer_terms_text
from scripts import price_list_date as _price_list_date
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.finished_only import drop_unfinished_note_text
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import (
    SpotSample,
    ViztechBuildResult,
    load_workbook_sheets,
    section_title_from_path,
)

DAY20261203_PROFILE_BUILDERS = frozenset(
    {
        "Northpole Furniture",
        "Oakland Wood",
        "Oakwood Designs",
        "Old Town Oak",
        "Outdoor Retreat",
    }
)

# Viztech page notice for Outdoor Retreat: dealers add 5% to retail.
# Applied to the finished wholesale amount before the stored multiplier
# when the workbook does not already say the 5% is included.
OUTDOOR_RETAIL_UPCHARGE = Decimal("1.05")

_ANCHOR_RE = re.compile(
    r"^(?:item\s*#?|item\s*(?:no\.?|number)\.?|sku|quick\s*ship\s*items)$",
    re.I,
)
_NON_PRICE_HDR_RE = re.compile(
    r"item\s*#?|description|overall\s*size|\bseats?\b|\bpage\s*#?|"
    r"\bsize\b|dimension|unfinished|subtract|\bstyles?\b|\bmarkup\b|"
    r"quick\s*ship\s*items|\bsku\b|group\s*#|product\s*number|\bname\b|"
    r"estimated\s+finishing",
    re.I,
)
_FIVE_PERCENT_INCLUDED_RE = re.compile(
    r"(?:prices?\s+(?:already\s+)?include|including|includes)\s+(?:a\s+)?5\s*%|"
    r"5\s*%\s+(?:already\s+)?(?:included|applied|in\s+the\s+price)",
    re.I,
)
_GROUP_RE = re.compile(r"^group\s*#?\s*\d+$", re.I)
_HEADER_LABEL_RE = re.compile(
    r"^(?:item(?:\s*#|\s*(?:no\.?|number)\.?)?|description|price|cost|finished|sku|"
    r"overall\s*size|seats?|size|dimensions?)$",
    re.I,
)
_SUBTRACT_BANNER_RE = re.compile(
    r"unfinished\s+subtract|column\s+[a-z]\s*=\s*(?:unfinished\s+)?subtract",
    re.I,
)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
# "add 2% to the cost" is a percent of that item's finished cost, not a flat dollar.
_COST_PERCENT_RE = re.compile(
    r"\badd\s+(\d+(?:\.\d+)?)\s*%\s+to\s+(?:the\s+)?cost\b",
    re.I,
)
# Staff notes about how the book was built. Not customer copy.
_PROCESS_NOTE_RE = re.compile(
    r"supplied\s+scans|were\s+not\s+present|separate\s+source\s+sheet",
    re.I,
)
# One Northpole cell holds the tops clause and the sliding-top add together.
_SLIDING_TOP_SPLIT_RE = re.compile(r"(?=\bFor Sliding Top\b)", re.I)
# A finished option sharing a cell with an unfinished subtract. Keep the option.
_UNFINISHED_SUBTRACT_CLAUSE_RE = re.compile(
    r"\bfor\s+unfinished\b(?:\s*[-–:])?\s*(?:subtract|deduct)\s*\$[\d,.]+",
    re.I,
)
_OPTION_ASIDE_RE = re.compile(r"\b(?:option|upcharge|deduct|add|screwless)\b", re.I)
# Collection-sheet adds whose dollar sits in a neighboring cell, not in the sentence.
_COLLECTION_OPTION_RE = re.compile(
    r"\b(?:add|deduct|upcharge|option|paint|tones?|hoofs?|bark|rings?|screwless)\b",
    re.I,
)
# Print-side list: =ROUND(H3+(H3*Markup!$C$6),0)
_ROUND_MARKUP_RE = re.compile(
    r"^=\s*ROUND\s*\(\s*(?P<base>\$?[A-Z]+\$?\d+)\s*\+\s*\(\s*(?P=base)\s*\*\s*"
    r"(?:(?P<msheet>'[^']+'|[A-Za-z0-9_ ]+)\s*!)?"
    r"(?P<mcell>\$?[A-Z]+\$?\d+)\s*\)\s*,\s*0\s*\)\s*$",
    re.I,
)
_CURRENT_LIST_HDR_RE = re.compile(r"\b(?:current|list\s*price|retail)\b", re.I)
_PRIOR_PRICE_HDR_RE = re.compile(r"\b(?:base|wholesale|previous|prior|old|source)\b", re.I)
# =TEXT(135*(1+markup),"$#,##0") and the concatenation form of the same factor.
_TEXT_FACTOR_RE = re.compile(
    r"""^=TEXT\(\s*(?P<amt>\d+(?:\.\d+)?)\s*\*\s*\(\s*1\s*\+\s*"""
    r"""(?P<name>markup|options_markup)\s*\)\s*,\s*"\$#,##0(?:\.00)?"\s*\)$""",
    re.I,
)
_CONCAT_TEXT_RE = re.compile(
    r"""^="(?P<pre>.*?)"\s*&\s*TEXT\(\s*(?P<amt>\d+(?:\.\d+)?)\s*\*\s*\(\s*1\s*\+\s*"""
    r"""(?P<name>markup|options_markup)\s*\)\s*,\s*"\$#,##0(?:\.00)?"\s*\)"""
    r"""(?P<dot>\s*&\s*"\.")?\s*$""",
    re.I,
)
_DOLLAR_FACTOR_RE = re.compile(
    r"""^="\$"\s*&\s*"(?P<amt>\d+(?:\.\d+)?)"\s*\*\s*\(\s*1\s*\+\s*"""
    r"""(?P<name>markup|options_markup)\s*\)$""",
    re.I,
)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261203_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def retail_from_amount(
    amount: Decimal | int | float | str,
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
) -> int:
    """ceil(amount x upcharge x multiplier) with Decimal math, whole dollars."""
    product = Decimal(str(amount)) * upcharge * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def option_add_from_finished(
    finished: Decimal | int | float | str,
    percent: Decimal | int | float | str,
    multiplier: float,
) -> int:
    """ceil(finished x percent x multiplier). percent is a fraction, such as 0.02."""
    return retail_from_amount(
        Decimal(str(finished)) * Decimal(str(percent)),
        multiplier,
    )


def finished_wholesale(unfinished: Decimal | int | float | str, finish_cost: Decimal | int | float | str) -> Decimal:
    """Finished wholesale for one wood: that wood's unfinished price plus its finish cost."""
    return Decimal(str(unfinished)) + Decimal(str(finish_cost))


def five_percent_already_included(texts: list[str]) -> bool:
    """True when the list itself says a 5% increase is already in the prices."""
    blob = "\n".join(t for t in texts if t)
    return bool(_FIVE_PERCENT_INCLUDED_RE.search(blob))


def _mmddyy_suffix(path: Path) -> _date_cls | None:
    m = _MMDDYY_SUFFIX_RE.search(path.name)
    if not m:
        return None
    mm, dd, yy = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return _date_cls(2000 + yy, mm, dd)
    except ValueError:
        return None


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Newest of a MMDDYY filename stamp and the shared effective-date scan.

    Oakwood's ``_091726`` stamp is September 17, 2026. A bare ``_2026_`` in
    the same name would otherwise become January 1. Outdoor Retreat's printed
    "Price Update: December 1, 2026" is newer than its ``_1126`` filename
    stamp and is picked up by the shared scan.
    """
    dates: list[_date_cls] = []
    for path in files:
        stamped = _mmddyy_suffix(path)
        if stamped is not None:
            dates.append(stamped)
        shared = _price_list_date.infer_for_viztech_files([path])
        if shared is not None:
            dates.append(shared)
    return max(dates) if dates else None


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _as_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    return str(value).replace("\n", " ").strip()


def _looks_like_code(value: object) -> bool:
    if _is_number(value):
        number = float(value)
        return number > 0 and number < 100_000 and abs(number - round(number)) < 1e-9
    if not isinstance(value, str):
        return False
    text = value.strip()
    if not text or len(text) > 32:
        return False
    if _ANCHOR_RE.match(text) or _GROUP_RE.match(text):
        return False
    if text.upper() in {"N/A", "#N/A", "NA", "FREE"}:
        return False
    # Northpole prints some SKUs with a size word: "UPK-King Bed", "NPMCK-Cal. King".
    if " " in text:
        if text.count(" ") > 3:
            return False
        head = text.split()[0]
        return bool(re.match(r"^[A-Za-z]{2,}[A-Za-z0-9]*[-/][A-Za-z0-9.]*$", head))
    if len(text) > 22:
        return False
    if re.search(r"\d", text):
        return True
    # Letter-only SKUs such as NPMPWCK-Pierwall and SCRBCCK-HBO have no digit.
    return bool(re.fullmatch(r"[A-Za-z]{2,12}(?:-[A-Za-z0-9]{1,12})+", text))


def _is_na(value: object) -> bool:
    return isinstance(value, str) and value.strip().upper() in {"N/A", "#N/A", "NA", "FREE", "N/A."}


def customer_text(
    text: str,
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
) -> str:
    """Retail wording: drop dealer/contact lines, keep percents, ceil dollar amounts."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = _UNFINISHED_SUBTRACT_CLAUSE_RE.sub(" ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    if not raw or is_dealer_terms_text(raw):
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"\bwholesale\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bpreferred\s+dealer\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bdealer\b", "", cleaned, flags=re.I)
    if _PROCESS_NOTE_RE.search(cleaned):
        return ""
    # Keep the percent. A flat dollar beside this phrase is not that percent.
    cleaned = _COST_PERCENT_RE.sub(lambda m: f"+{m.group(1)}%", cleaned)
    cleaned = re.sub(r"\bat the same cost\b", "at the same price", cleaned, flags=re.I)
    cleaned = re.sub(r"\(\s*source\s+price\s+groups[^)]*\)", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bsource\s+(?=price\s+groups\b)", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bmark-?ups?\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""

    def _repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(whole) if not cents else Decimal(f"{whole}.{cents}")
        if amount <= 0:
            return match.group(0)
        retail = retail_from_amount(amount, multiplier, upcharge=upcharge)
        return f"${retail:,}"

    cleaned = DOLLAR_RE.sub(_repl, cleaned)
    cleaned = re.sub(r"\bapproximately\b", "about", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapproximate\b", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _money(amount: Decimal | int | float, multiplier: float, *, upcharge: Decimal = Decimal("1")) -> str:
    retail = retail_from_amount(amount, multiplier, upcharge=upcharge)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _header_labels(rows: list[list], header_i: int, width: int) -> list[str]:
    labels = [""] * width
    for ridx in range(header_i, min(header_i + 2, len(rows))):
        row = rows[ridx]
        if ridx != header_i and any(_is_number(c) for c in row):
            break
        for j in range(min(width, len(row))):
            text = _as_text(row[j])
            if text and not labels[j]:
                labels[j] = re.sub(r"\s+", " ", text).strip()
    return labels


def _row_width(rows: list[list]) -> int:
    return max((len(r) for r in rows), default=0)


def _note_pieces(text: str) -> list[str]:
    """Split a tops clause and a sliding-top add that share one cell."""
    parts = [part.strip() for part in _SLIDING_TOP_SPLIT_RE.split(text) if part and part.strip()]
    return parts or [text.strip()]


def _option_asides(
    row: list,
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
    seen: set[str],
) -> list[str]:
    """Dollar option notes sitting on a row the item walker would otherwise skip."""
    found: list[str] = []
    for cell in row:
        if not isinstance(cell, str) or not cell.strip():
            continue
        if not _OPTION_ASIDE_RE.search(cell):
            continue
        if "$" not in cell and "%" not in cell:
            continue
        for piece in _note_pieces(cell):
            bit = customer_text(piece, multiplier, upcharge=upcharge)
            if not bit or ("$" not in bit and "%" not in bit):
                continue
            key = bit.casefold()
            if key in seen:
                continue
            seen.add(key)
            found.append(bit)
    return found


def _excel_round_whole(value: Decimal) -> Decimal:
    """Excel ROUND to a whole dollar (half away from zero)."""
    return value.quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def _a1_index(a1: str) -> tuple[int, int]:
    match = re.match(r"\$?([A-Z]+)\$?(\d+)$", a1.strip(), re.I)
    if not match:
        raise ValueError(a1)
    col = 0
    for ch in match.group(1).upper():
        col = col * 26 + (ord(ch) - 64)
    return col - 1, int(match.group(2)) - 1


def _sheet_cell(sheets: dict[str, list[list]], sheet: str, col: int, row: int) -> object:
    for name, rows in sheets.items():
        if name.casefold() != sheet.casefold():
            continue
        if row < 0 or row >= len(rows) or col >= len(rows[row]):
            return None
        return rows[row][col]
    return None


def _list_amounts(
    nums: list[tuple[int, object]],
    *,
    skip_cells: set[tuple[int, int]] | None = None,
    row_index: int = -1,
    keep_cols: set[int] | None = None,
) -> list[Decimal]:
    """One price per option.

    A header-named current-list column wins. Otherwise a cell that is the
    Excel round of another cell on the row is the print-side list, and the
    unrounded input is dropped. Formula inputs already recorded in skip_cells
    are not prices.
    """
    kept_nums = []
    for col, value in nums:
        if skip_cells and (row_index, col) in skip_cells:
            continue
        if keep_cols is not None and col not in keep_cols:
            continue
        kept_nums.append((col, Decimal(str(value))))
    values = [value for _, value in kept_nums]
    if keep_cols is not None:
        return values
    unrounded = [
        value
        for value in values
        if _excel_round_whole(value) != value and _excel_round_whole(value) in values
    ]
    if not unrounded:
        return values
    drop = set(unrounded)
    trimmed = [value for value in values if value not in drop]
    return trimmed or values


def _header_keep_cols(rows: list[list]) -> set[int] | None:
    """When price headers disagree, keep the column headed as the current list."""
    if not rows:
        return None
    width = _row_width(rows)
    labels = [""] * width
    for row in rows[:3]:
        if any(_is_number(c) and float(c) > 1 for c in row):
            break
        for col in range(min(width, len(row))):
            text = _as_text(row[col])
            if text and not labels[col]:
                labels[col] = text
    current = [col for col, label in enumerate(labels) if label and _CURRENT_LIST_HDR_RE.search(label)]
    prior = [col for col, label in enumerate(labels) if label and _PRIOR_PRICE_HDR_RE.search(label)]
    if current and prior and set(current).isdisjoint(prior):
        return set(current)
    return None


def _fill_outdoor_option_list_prices(
    path: Path, sheets: dict[str, list[list]]
) -> set[tuple[int, int]]:
    """Write the print-side ROUND formula into an empty cell and mark its input.

    Outdoor Options is two blocks, both headed Options. The print block's price
    is ROUND(input + input * markup, 0). That result is the current list. The
    input cell (column H on this book) is the unrounded sibling and is skipped.
    """
    import openpyxl

    skip: set[tuple[int, int]] = set()
    workbook = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        options = None
        for name in workbook.sheetnames:
            if name.strip().casefold() == "options":
                options = workbook[name]
                sheet_name = name
                break
        if options is None:
            return skip
        rows = sheets.get(sheet_name)
        if rows is None:
            return skip
        for row_index, excel_row in enumerate(options.iter_rows()):
            for col_index, cell in enumerate(excel_row):
                formula = cell.value
                if not isinstance(formula, str):
                    continue
                match = _ROUND_MARKUP_RE.match(formula.strip())
                if not match:
                    continue
                base_col, base_row = _a1_index(match.group("base"))
                mark_sheet = (match.group("msheet") or sheet_name).strip().strip("'")
                mark_col, mark_row = _a1_index(match.group("mcell"))
                base = _sheet_cell(sheets, sheet_name, base_col, base_row)
                markup = _sheet_cell(sheets, mark_sheet, mark_col, mark_row)
                if isinstance(markup, str) and markup.strip().endswith("%"):
                    try:
                        markup = Decimal(markup.strip().rstrip("%")) / Decimal("100")
                    except (ValueError, InvalidOperation):
                        markup = None
                # An empty markup cell is the workbook's unset "enter your markup" box.
                if markup in (None, ""):
                    markup = 0
                if not _is_number(base) or not _is_number(markup):
                    continue
                listed = _excel_round_whole(
                    Decimal(str(base)) * (Decimal("1") + Decimal(str(markup)))
                )
                while len(rows) <= row_index:
                    rows.append([])
                while len(rows[row_index]) <= col_index:
                    rows[row_index].append(None)
                if rows[row_index][col_index] in (None, ""):
                    rows[row_index][col_index] = int(listed)
                skip.add((base_row, base_col))
    finally:
        workbook.close()
    return skip


def parse_two_up_grid(
    rows: list[list],
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
) -> list[ProcessedRow]:
    """Print-side labels plus source-side finished prices from a two-up grid.

    Seat / size / unfinished-subtract / markup columns are not prices.
    A price row with no code of its own continues the previous item
    (Oakland quick-ship wraps the dollar cells onto the next line).
    """
    if not rows:
        return []
    width = _row_width(rows)
    header_i = None
    anchors: list[int] = []
    for i, row in enumerate(rows[:30]):
        found = [j for j, c in enumerate(row) if isinstance(c, str) and _ANCHOR_RE.match(c.strip())]
        if found:
            header_i = i
            anchors = found
            break
    if header_i is None or not anchors:
        return _parse_prose_only(rows, multiplier, upcharge=upcharge)

    labels = _header_labels(rows, header_i, width)
    # Source block is the anchor whose following columns actually hold numbers.
    # The print block (usually the first) keeps the item code and description.
    def _score(start: int, end: int) -> int:
        total = 0
        for row in rows[header_i + 1 :]:
            for c in row[start:end]:
                if _is_number(c) and float(c) > 0:
                    total += 1
        return total

    spans = []
    for n, start in enumerate(anchors):
        end = anchors[n + 1] if n + 1 < len(anchors) else width
        spans.append((start, end, _score(start, end)))
    price_start, price_end, _ = max(spans, key=lambda s: s[2])
    label_start = anchors[0]

    def _is_price_col(col: int) -> bool:
        if not (price_start <= col < price_end):
            return False
        header = labels[col] if col < len(labels) else ""
        if not header or _NON_PRICE_HDR_RE.search(header):
            return False
        if _ANCHOR_RE.match(header):
            return False
        return any(
            _is_number(row[col]) and float(row[col]) > 0
            for row in rows[header_i + 1 :]
            if col < len(row)
        )

    price_cols = [c for c in range(price_start, price_end) if _is_price_col(c)]
    if not price_cols:
        return _parse_prose_only(rows, multiplier, upcharge=upcharge)

    def _pick_desc(start: int, end: int) -> int | None:
        """Description column: the header that says so, else the longest prose column."""
        if end <= start + 1:
            return None
        for col in range(start + 1, end):
            header = labels[col] if col < len(labels) else ""
            if re.search(r"description", header, re.I):
                return col
        best: int | None = None
        best_len = 0
        sample = rows[header_i + 1 : header_i + 40]
        for col in range(start + 1, end):
            header = labels[col] if col < len(labels) else ""
            if header and (
                _NON_PRICE_HDR_RE.search(header)
                or _is_price_col(col)
                or _ANCHOR_RE.match(header)
            ):
                # A "description" header already returned above. Size, seats,
                # and subtract columns are not the description.
                if not re.search(r"description", header, re.I):
                    continue
            total = 0
            for sample_row in sample:
                if col >= len(sample_row) or not isinstance(sample_row[col], str):
                    continue
                bit = sample_row[col].strip()
                if not bit or _looks_like_code(bit) or _GROUP_RE.match(bit):
                    continue
                total += len(bit)
            if total > best_len:
                best, best_len = col, total
        return best

    desc_col = _pick_desc(label_start, min(price_start, width))
    price_desc_col = _pick_desc(price_start, price_cols[0])

    text_cols = []
    for col in range(label_start, price_start):
        if col in {label_start, desc_col}:
            continue
        header = labels[col] if col < len(labels) else ""
        if header and re.search(r"overall\s*size|\bseats?\b|\bsize\b|dimension", header, re.I):
            text_cols.append(col)

    header_cells = ["Item", "Description"]
    for col in text_cols:
        header_cells.append(customer_text(labels[col], multiplier, upcharge=upcharge) or "Size")
    for col in price_cols:
        label = customer_text(labels[col], multiplier, upcharge=upcharge) or "Price"
        header_cells.append(label)

    out: list[ProcessedRow] = []
    pending: dict | None = None

    def _flush() -> None:
        nonlocal pending
        if not pending or not pending["prices"]:
            pending = None
            return
        cells = [pending["code"], pending["desc"]]
        cells.extend(pending["extras"])
        cells.extend(pending["prices"])
        out.append(ProcessedRow(RowKind.WIDE, cells))
        pending = None

    def _cell(row: list, col: int | None) -> object:
        if col is None or col >= len(row):
            return None
        return row[col]

    for row in rows[header_i + 1 :]:
        if not any(_as_text(c) or _is_number(c) for c in row):
            continue
        if any(isinstance(c, str) and _ANCHOR_RE.match(c.strip()) for c in row):
            continue
        print_code = _cell(row, label_start)
        source_code = _cell(row, price_start)
        if not (isinstance(source_code, str) and _looks_like_code(source_code)):
            for col in range(price_start, price_cols[0]):
                cand = _cell(row, col)
                if isinstance(cand, str) and _looks_like_code(cand):
                    source_code = cand
                    break
        # Quick Ship prints a bare integer on the left and the catalog SKU
        # (KIN-SC) on the source side. Prefer the SKU when both are codes.
        if (
            _looks_like_code(print_code)
            and _looks_like_code(source_code)
            and _is_number(print_code)
            and isinstance(source_code, str)
        ):
            code_val = source_code
        elif _looks_like_code(print_code):
            code_val = print_code
        else:
            code_val = source_code
        prices: list[str] = []
        any_price = False
        for col in price_cols:
            raw = _cell(row, col)
            if _is_number(raw) and float(raw) > 0:
                prices.append(_money(Decimal(str(raw)), multiplier, upcharge=upcharge))
                any_price = True
            else:
                prices.append("")
        if _looks_like_code(code_val):
            _flush()
            desc = _as_text(_cell(row, desc_col))
            if not desc or _looks_like_code(desc) or _GROUP_RE.match(desc):
                alt = _as_text(_cell(row, price_desc_col))
                if alt and not _looks_like_code(alt) and not _GROUP_RE.match(alt):
                    desc = alt
                elif _looks_like_code(desc) or (desc and _GROUP_RE.match(desc)):
                    desc = ""
            extras = []
            for col in text_cols:
                raw = _cell(row, col)
                extras.append(_as_text(raw) if raw not in (None, "") else "")
            pending = {
                "code": _as_text(code_val),
                "desc": customer_text(desc, multiplier, upcharge=upcharge),
                "extras": extras,
                "prices": prices if any_price else [],
            }
            continue
        # A dollar option on its own row is a note, even when a leftover
        # number (an unfinished subtract, a twin price) shares the row.
        # Several wood-column amounts stay on those columns (gas-lift base).
        option_blob = " ".join(_as_text(c) for c in row if isinstance(c, str))
        if _COLLECTION_OPTION_RE.search(option_blob):
            _flush()
            pending = None
            priced: list[str] = []
            filled = 0
            for col in price_cols:
                raw = _cell(row, col)
                if _is_number(raw) and float(raw) > 0:
                    priced.append(_money(Decimal(str(raw)), multiplier, upcharge=upcharge))
                    filled += 1
                else:
                    priced.append("")
            if filled >= 2:
                label = ""
                seen_labels: set[str] = set()
                for cell in row:
                    if not isinstance(cell, str) or not cell.strip():
                        continue
                    bit = customer_text(cell, multiplier, upcharge=upcharge)
                    key = bit.casefold()
                    if not bit or key in seen_labels:
                        continue
                    seen_labels.add(key)
                    label = bit
                    break
                if label:
                    extras = [""] * len(text_cols)
                    out.append(ProcessedRow(RowKind.WIDE, ["", label, *extras, *priced]))
                    continue
        elif pending is not None:
            extra_desc = _as_text(_cell(row, desc_col)) or _as_text(_cell(row, price_desc_col))
            extra_desc = customer_text(extra_desc, multiplier, upcharge=upcharge)
            # A price wrap or a description wrap continues the open item.
            # A banner in another column is its own note, not part of that item.
            if any_price or extra_desc:
                if extra_desc:
                    pending["desc"] = (pending["desc"] + " " + extra_desc).strip()
                if any_price and not pending["prices"]:
                    pending["prices"] = prices
                    for i, col in enumerate(text_cols):
                        raw = _cell(row, col)
                        if raw not in (None, "") and not pending["extras"][i]:
                            pending["extras"][i] = _as_text(raw)
                continue
            _flush()
        notes: list[str] = []
        seen: set[str] = set()
        for c in row:
            if not isinstance(c, str) or not c.strip():
                continue
            if _GROUP_RE.match(c.strip()) or _HEADER_LABEL_RE.match(c.strip()):
                continue
            if _looks_like_code(c):
                continue
            for piece in _note_pieces(c):
                bit = customer_text(piece, multiplier, upcharge=upcharge)
                key = bit.casefold()
                if bit and key not in seen and not _HEADER_LABEL_RE.match(bit):
                    seen.add(key)
                    notes.append(bit)
        if (
            notes
            and _COLLECTION_OPTION_RE.search(option_blob)
            and not any("$" in bit or "%" in bit for bit in notes)
        ):
            raw_nums = [
                (col, cell)
                for col, cell in enumerate(row)
                if _is_number(cell) and float(cell) > 1
            ]
            amounts = _list_amounts(raw_nums)
            if len(amounts) == 1 and amounts[0] < Decimal("100"):
                notes = [
                    f"{notes[0]} - Add {_money(amounts[0], multiplier, upcharge=upcharge)}"
                ]
        if not notes:
            continue
        if len(notes) == 1 and len(notes[0]) <= 80 and "$" not in notes[0] and "%" not in notes[0]:
            _flush()
            out.append(ProcessedRow(RowKind.SUBHEAD, [notes[0]]))
            continue
        for bit in notes:
            out.append(ProcessedRow(RowKind.PROSE, [bit]))

    _flush()
    if not any(pr.kind == RowKind.WIDE for pr in out):
        return []
    body = [ProcessedRow(RowKind.WIDE, header_cells)] + out
    if text_cols:
        extra_start = 2
        extra_end = 2 + len(text_cols)
        used = [False] * len(text_cols)
        for pr in body[1:]:
            if pr.kind != RowKind.WIDE:
                continue
            for i in range(len(text_cols)):
                idx = extra_start + i
                if idx < len(pr.cells) and str(pr.cells[idx]).strip():
                    used[i] = True
        if not all(used):
            keep = [i for i, flag in enumerate(used) if flag]

            def _trim(cells: list) -> list:
                extras = [cells[extra_start + i] for i in keep if extra_start + i < len(cells)]
                tail = cells[extra_end:] if len(cells) > extra_end else []
                return cells[:extra_start] + extras + tail

            body = [
                ProcessedRow(pr.kind, _trim(pr.cells) if pr.kind == RowKind.WIDE else list(pr.cells))
                for pr in body
            ]
    return body


def _parse_prose_only(
    rows: list[list],
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    seen: set[str] = set()
    for row in rows:
        for c in row:
            if _is_number(c) and 1 < float(c) < 3:
                # Bare factors (color mix 1.32) are not dollar prices.
                continue
            if not isinstance(c, str) or not c.strip():
                continue
            bit = customer_text(c, multiplier, upcharge=upcharge)
            if not bit or bit.casefold() in seen:
                continue
            if len(bit) < 3:
                continue
            seen.add(bit.casefold())
            kind = RowKind.SUBHEAD if len(bit) <= 48 and "$" not in bit else RowKind.PROSE
            out.append(ProcessedRow(kind, [bit]))
    return out


def parse_old_town_wholesale(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Unfinished wood columns plus one Estimated Finishing Cost.

    Finished wholesale for each wood is that wood's own unfinished price
    plus the row's finish cost. A blank wood stays blank.
    """
    header_i = None
    for i, row in enumerate(rows):
        blob = " ".join(_as_text(c) for c in row)
        if re.search(r"item\s*#", blob, re.I) and re.search(r"finishing", blob, re.I):
            header_i = i
            break
    if header_i is None:
        return []
    header = rows[header_i]
    item_col = next(j for j, c in enumerate(header) if re.search(r"item\s*#", _as_text(c), re.I))
    desc_col = next(
        (j for j, c in enumerate(header) if re.search(r"description", _as_text(c), re.I)),
        item_col + 1,
    )
    finish_col = next(
        j for j, c in enumerate(header) if re.search(r"finishing", _as_text(c), re.I)
    )
    wood_cols = [
        j
        for j in range(desc_col + 1, finish_col)
        if _as_text(header[j])
    ]
    wood_names = []
    for j in wood_cols:
        label = customer_text(_as_text(header[j]), multiplier) or "Wood"
        label = re.sub(r"\(\s*\)", "", label)
        label = re.sub(r"\s{2,}", " ", label).strip(" ,/")
        wood_names.append(label)
    header_cells = ["Item", "Description", *wood_names]
    out: list[ProcessedRow] = [ProcessedRow(RowKind.WIDE, header_cells)]
    # Option notes above the grid (per-drawer adds) are not item rows.
    seen_notes: set[str] = set()
    for row in rows[:header_i]:
        for bit in _option_asides(row, multiplier, seen=seen_notes):
            out.append(ProcessedRow(RowKind.PROSE, [bit]))
    for row in rows[header_i + 1 :]:
        if any(isinstance(c, str) and re.search(r"item\s*#", c, re.I) for c in row):
            continue
        item = row[item_col] if item_col < len(row) else None
        desc = _as_text(row[desc_col]) if desc_col < len(row) else ""
        finish_raw = row[finish_col] if finish_col < len(row) else None
        finish = Decimal(str(finish_raw)) if _is_number(finish_raw) else Decimal("0")
        prices: list[str] = []
        any_price = False
        for col in wood_cols:
            raw = row[col] if col < len(row) else None
            if _is_number(raw) and float(raw) > 0:
                finished = finished_wholesale(raw, finish)
                prices.append(_money(finished, multiplier))
                any_price = True
            else:
                prices.append("")
        if _looks_like_code(item) and any_price:
            out.append(
                ProcessedRow(
                    RowKind.WIDE,
                    [_as_text(item), customer_text(desc, multiplier), *prices],
                )
            )
            continue
        texts = []
        for c in row:
            if isinstance(c, str) and c.strip():
                bit = customer_text(c, multiplier)
                if bit:
                    texts.append(bit)
        if not texts:
            continue
        joined = " ".join(dict.fromkeys(texts))
        if len(joined) > 70 or "$" in joined or "%" in joined:
            out.append(ProcessedRow(RowKind.PROSE, [joined]))
        else:
            out.append(ProcessedRow(RowKind.SUBHEAD, [texts[0]]))
    return out


def _wood_price_columns(header: list, rows: list[list], start: int) -> list[int]:
    cols = []
    for j, cell in enumerate(header):
        label = _as_text(cell)
        if not label or _NON_PRICE_HDR_RE.search(label):
            continue
        if any(
            _is_number(row[j]) and float(row[j]) > 0
            for row in rows[start:]
            if j < len(row)
        ):
            cols.append(j)
    return cols


def parse_oakwood_master(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Master base wood columns only. Markup columns and markup rates are dealer math."""
    out: list[ProcessedRow] = []
    header_i = None
    code_col = None
    text_cols: list[int] = []
    price_cols: list[int] = []
    emitted_header = False

    def _start_header(i: int, row: list) -> None:
        nonlocal header_i, code_col, text_cols, price_cols, emitted_header
        header_i = i
        code_col = next(
            (
                j
                for j, c in enumerate(row)
                if re.search(r"product\s*number|item\s*number", _as_text(c), re.I)
            ),
            1,
        )
        price_cols = _wood_price_columns(row, rows, i + 1)
        text_cols = []
        for j, c in enumerate(row):
            label = _as_text(c)
            if j == code_col or j in price_cols or not label:
                continue
            if re.search(r"\bpage\b|\bmarkup\b", label, re.I):
                continue
            if re.search(r"name|description|size|style", label, re.I):
                text_cols.append(j)
        emitted_header = False

    for i, row in enumerate(rows):
        if any(re.search(r"product\s*number|item\s*number", _as_text(c), re.I) for c in row):
            _start_header(i, row)
            continue
        if header_i is None or code_col is None:
            continue
        code = row[code_col] if code_col < len(row) else None
        prices = []
        any_price = False
        for col in price_cols:
            raw = row[col] if col < len(row) else None
            if _is_number(raw) and float(raw) > 0:
                prices.append(_money(Decimal(str(raw)), multiplier))
                any_price = True
            else:
                prices.append("")
        if _looks_like_code(code):
            if not any_price:
                # A style with no base price (n/a) is not a section title.
                continue
            if not emitted_header:
                names = ["Item"]
                names.extend(
                    customer_text(_as_text(rows[header_i][c]), multiplier) or "Detail"
                    for c in text_cols
                )
                names.extend(
                    customer_text(_as_text(rows[header_i][c]), multiplier) or "Price"
                    for c in price_cols
                )
                out.append(ProcessedRow(RowKind.WIDE, names))
                emitted_header = True
            texts = [
                customer_text(_as_text(row[c]) if c < len(row) else "", multiplier)
                for c in text_cols
            ]
            out.append(ProcessedRow(RowKind.WIDE, [_as_text(code), *texts, *prices]))
            continue
        bits = []
        for c in row:
            if isinstance(c, str) and c.strip() and not _is_number(c):
                if _looks_like_code(c) or _HEADER_LABEL_RE.match(c.strip()):
                    continue
                bit = customer_text(c, multiplier)
                if bit and not _looks_like_code(bit):
                    bits.append(bit)
        if bits and not any_price:
            joined = " ".join(dict.fromkeys(bits))
            if len(joined) > 60:
                out.append(ProcessedRow(RowKind.PROSE, [joined]))
            else:
                emitted_header = False
                out.append(ProcessedRow(RowKind.SUBHEAD, [bits[0]]))
    return out


def parse_simple_price_rows(
    rows: list[list],
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
    skip_cells: set[tuple[int, int]] | None = None,
) -> list[ProcessedRow]:
    """Description plus the current-list price on that row (option add-ons)."""
    out: list[ProcessedRow] = []
    header: list[str] | None = None
    keep_cols = _header_keep_cols(rows)
    for row_index, row in enumerate(rows):
        nums = [(j, c) for j, c in enumerate(row) if _is_number(c) and float(c) > 1]
        texts = [_as_text(c) for c in row if isinstance(c, str) and c.strip()]
        if not nums:
            bits = []
            for text in texts:
                bit = customer_text(text, multiplier, upcharge=upcharge)
                if bit:
                    bits.append(bit)
            if not bits:
                continue
            joined = " ".join(dict.fromkeys(bits))
            kind = RowKind.PROSE if len(joined) > 48 or "$" in joined or "%" in joined else RowKind.SUBHEAD
            out.append(ProcessedRow(kind, [joined]))
            header = None
            continue
        label = ""
        for text in texts:
            if re.fullmatch(r"add", text.strip(), re.I):
                continue
            bit = customer_text(text, multiplier, upcharge=upcharge)
            if bit:
                label = bit
                break
        if not label:
            continue
        amounts = _list_amounts(
            nums,
            skip_cells=skip_cells,
            row_index=row_index,
            keep_cols=keep_cols,
        )
        if not amounts:
            continue
        prices = [_money(amount, multiplier, upcharge=upcharge) for amount in amounts]
        if header is None or len(header) != 1 + len(prices):
            header = ["Item"] + [f"Price {n}" if len(prices) > 1 else "Price" for n in range(1, len(prices) + 1)]
            out.append(ProcessedRow(RowKind.WIDE, header))
        out.append(ProcessedRow(RowKind.WIDE, [label, *prices]))
    return out


def _master_price_map(rows: list[list]) -> dict[str, tuple[str, list[Decimal | None]]]:
    """Item code -> (description, finished wholesale amounts) from a hidden Master grid."""
    header_i = None
    for i, row in enumerate(rows[:12]):
        if any(re.search(r"item\s*#|sku", _as_text(c), re.I) for c in row):
            header_i = i
            break
    if header_i is None:
        return {}
    # Wood names may sit on the header row; a following "Finished" row confirms them.
    labels = [_as_text(c) for c in rows[header_i]]
    price_cols = []
    for j, label in enumerate(labels):
        if not label or re.search(r"item\s*#|description|dimension|sku", label, re.I):
            continue
        if any(
            _is_number(row[j]) and float(row[j]) > 0
            for row in rows[header_i + 1 :]
            if j < len(row)
        ):
            price_cols.append(j)
    found: dict[str, tuple[str, list[Decimal | None]]] = {}
    desc_col = 1 if len(labels) > 1 else 0
    for row in rows[header_i + 1 :]:
        code = row[0] if row else None
        if not _looks_like_code(code):
            continue
        amounts: list[Decimal | None] = []
        any_price = False
        for col in price_cols:
            raw = row[col] if col < len(row) else None
            if _is_number(raw) and float(raw) > 0:
                amounts.append(Decimal(str(raw)))
                any_price = True
            else:
                amounts.append(None)
        if not any_price:
            continue
        desc = _as_text(row[desc_col]) if desc_col < len(row) else ""
        found[_as_text(code)] = (desc, amounts)
    return found


def parse_lookup_sheet(
    rows: list[list],
    prices: dict[str, tuple[str, list[Decimal | None]]],
    multiplier: float,
    *,
    upcharge: Decimal = Decimal("1"),
    wood_names: list[str],
) -> list[ProcessedRow]:
    """Collection sheet layout, dollars taken from Master by item code."""
    out: list[ProcessedRow] = []
    header_open = False
    seen_notes: set[str] = set()
    for row in rows:
        asides = _option_asides(row, multiplier, upcharge=upcharge, seen=seen_notes)
        code = row[0] if row else None
        if _looks_like_code(code) and _as_text(code) in prices:
            desc_master, amounts = prices[_as_text(code)]
            sheet_desc = ""
            for c in row[1:4]:
                if isinstance(c, str) and c.strip() and not re.search(r"item\s*#", c, re.I):
                    sheet_desc = c
                    break
            desc = customer_text(sheet_desc or desc_master, multiplier, upcharge=upcharge)
            if not header_open:
                out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", *wood_names]))
                header_open = True
            shown = [
                _money(amount, multiplier, upcharge=upcharge) if amount is not None else ""
                for amount in amounts
            ]
            out.append(ProcessedRow(RowKind.WIDE, [_as_text(code), desc, *shown]))
            for bit in asides:
                out.append(ProcessedRow(RowKind.PROSE, [bit]))
            continue
        if any(isinstance(c, str) and re.search(r"^item\s*#?$", c.strip(), re.I) for c in row):
            header_open = False
            for bit in asides:
                out.append(ProcessedRow(RowKind.PROSE, [bit]))
            continue
        for bit in asides:
            header_open = False
            out.append(ProcessedRow(RowKind.PROSE, [bit]))
        bits = []
        for c in row:
            if isinstance(c, str) and c.strip():
                bit = customer_text(c, multiplier, upcharge=upcharge)
                if bit and bit.casefold() not in seen_notes:
                    bits.append(bit)
        if not bits:
            continue
        joined = " ".join(dict.fromkeys(bits))
        header_open = False
        if len(joined) > 70 or "$" in joined or "%" in joined:
            out.append(ProcessedRow(RowKind.PROSE, [joined]))
        else:
            out.append(ProcessedRow(RowKind.SUBHEAD, [bits[0]]))
    return out


_OUTDOOR_SKIP = frozenset(
    {
        "markup",
        "index",
        "ftp info",
        "page 1",
        "vlookup increase log",
        "master",
    }
)


def _sheet_texts(sheets: dict[str, list[list]]) -> list[str]:
    texts: list[str] = []
    for rows in sheets.values():
        for row in rows[:80]:
            for c in row:
                if isinstance(c, str) and c.strip():
                    texts.append(c)
    return texts


def _wrap_wood_header(label: str) -> str:
    """Stack a wood header on spaces so a narrow column does not clip a word.

    The shared table painter will not break WoodGrain, and a slash keeps the
    whole label on one line. Newlines are already how that painter wraps.
    """
    text = re.sub(r"wood\s*grain", "Wood Grain", label or "", flags=re.I)
    parts = [part for part in re.split(r"\s+", text.strip()) if part]
    if len(parts) <= 1:
        return text.strip()
    return "\n".join(parts)


def _formula_text(value: object) -> str | None:
    if isinstance(value, str) and value.startswith("="):
        return value.strip()
    text = getattr(value, "text", None)
    if isinstance(text, str) and text.startswith("="):
        return text.strip()
    return None


def _named_factor(sheets: dict[str, list[list]], name: str) -> Decimal:
    """Markup named ranges on the Oakland dining book. An empty box is 0."""
    coord = {"markup": (1, 3), "options_markup": (5, 3)}
    col, row = coord[name]
    raw = _sheet_cell(sheets, "Markup", col, row)
    if raw in (None, ""):
        return Decimal("0")
    if isinstance(raw, str) and raw.strip().endswith("%"):
        try:
            return Decimal(raw.strip().rstrip("%")) / Decimal("100")
        except InvalidOperation:
            return Decimal("0")
    if _is_number(raw):
        return Decimal(str(raw))
    return Decimal("0")


def _eval_display_formula(formula: str, factors: dict[str, Decimal]) -> object | None:
    """Evaluate a cached-empty TEXT or dollar factor. Other formulas stay empty."""
    text = formula.strip()
    match = _TEXT_FACTOR_RE.match(text)
    if match:
        factor = factors.get(match.group("name").lower(), Decimal("0"))
        amount = Decimal(match.group("amt")) * (Decimal("1") + factor)
        if amount == amount.to_integral_value():
            return int(amount)
        return float(amount)
    match = _CONCAT_TEXT_RE.match(text)
    if match:
        factor = factors.get(match.group("name").lower(), Decimal("0"))
        amount = Decimal(match.group("amt")) * (Decimal("1") + factor)
        tail = "." if match.group("dot") else ""
        return (match.group("pre") + f"${amount:,.2f}" + tail).strip()
    match = _DOLLAR_FACTOR_RE.match(text)
    if match:
        factor = factors.get(match.group("name").lower(), Decimal("0"))
        amount = Decimal(match.group("amt")) * (Decimal("1") + factor)
        if amount == amount.to_integral_value():
            return f"${int(amount):,}"
        return f"${amount:,.2f}"
    return None


def _fill_oakland_display_formulas(path: Path, sheets: dict[str, list[list]]) -> None:
    """Write unevaluated option formulas (2-tone add, gas-lift woods) into cells."""
    import openpyxl

    factors = {
        "markup": _named_factor(sheets, "markup"),
        "options_markup": _named_factor(sheets, "options_markup"),
    }
    workbook = openpyxl.load_workbook(path, data_only=False)
    try:
        for name in workbook.sheetnames:
            rows = sheets.get(name)
            if rows is None:
                continue
            for row_index, excel_row in enumerate(workbook[name].iter_rows()):
                for col_index, cell in enumerate(excel_row):
                    formula = _formula_text(cell.value)
                    if not formula:
                        continue
                    value = _eval_display_formula(formula, factors)
                    if value is None:
                        continue
                    while len(rows) <= row_index:
                        rows.append([])
                    while len(rows[row_index]) <= col_index:
                        rows[row_index].append(None)
                    if rows[row_index][col_index] in (None, ""):
                        rows[row_index][col_index] = value
    finally:
        workbook.close()


def _collection_option_rows(parsed: list[ProcessedRow]) -> list[ProcessedRow]:
    """Option prose, plus a wide option row turned into one priced sentence."""
    kept: list[ProcessedRow] = []
    for pr in parsed:
        if not pr.cells:
            continue
        if pr.kind == RowKind.WIDE and str(pr.cells[0]).strip().casefold() == "item":
            continue
        blob = " ".join(str(cell) for cell in pr.cells)
        if not _COLLECTION_OPTION_RE.search(blob):
            continue
        if pr.kind == RowKind.WIDE:
            label = ""
            dollars: list[str] = []
            for cell in pr.cells:
                text = str(cell).strip()
                if not text or text in {"—", "-"}:
                    continue
                if "$" in text:
                    dollars.append(text)
                elif not label:
                    label = text
            if label and dollars:
                sentence = label.rstrip(" :") + ": " + " / ".join(dollars)
                kept.append(ProcessedRow(RowKind.PROSE, [sentence]))
            continue
        if pr.kind in {RowKind.PROSE, RowKind.SUBHEAD}:
            kept.append(pr)
    return kept


def _drop_bare_when_priced(notes: list[ProcessedRow]) -> list[ProcessedRow]:
    """A heading with no dollar yields to the same words once they carry a price."""
    texts = [" ".join(str(cell) for cell in note.cells).strip() for note in notes]
    kept: list[ProcessedRow] = []
    seen: set[tuple] = set()
    for note, text in zip(notes, texts):
        if "$" not in text and "%" not in text:
            if any(other != text and other.startswith(text) and "$" in other for other in texts):
                continue
        key = (note.kind, tuple(str(cell) for cell in note.cells))
        if key in seen:
            continue
        seen.add(key)
        kept.append(note)
    return kept


def _sheet_option_notes(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    parsed = parse_two_up_grid(rows, multiplier)
    notes = _collection_option_rows(parsed)
    if not any(pr.kind == RowKind.PROSE and "$" in " ".join(pr.cells) for pr in notes):
        prose = [
            pr
            for pr in _parse_prose_only(rows, multiplier)
            if pr.cells and _COLLECTION_OPTION_RE.search(str(pr.cells[0]))
        ]
        notes = notes + [pr for pr in prose if pr not in notes]
    return _drop_bare_when_priced(notes)


def _splice_collection_notes(
    rows: list[ProcessedRow], notes_by_name: dict[str, list[ProcessedRow]]
) -> list[ProcessedRow]:
    """Put each sheet's notes on that collection. Unmatched notes are not a trailing page."""
    pending = {name.casefold(): notes for name, notes in notes_by_name.items() if notes}
    if not pending:
        return rows
    sub_indexes = [
        index
        for index, row in enumerate(rows)
        if row.kind == RowKind.SUBHEAD and row.cells
    ]
    insert_at: dict[str, int] = {}
    for name in pending:
        token = name.split()[0].casefold().strip("*:")
        last: int | None = None
        for pos, index in enumerate(sub_indexes):
            head = str(rows[index].cells[0]).split()[0].casefold().strip("*:")
            if head != token:
                continue
            last = sub_indexes[pos + 1] if pos + 1 < len(sub_indexes) else len(rows)
        if last is not None:
            insert_at[name] = last
    out = list(rows)
    for name, at in sorted(insert_at.items(), key=lambda item: item[1], reverse=True):
        out[at:at] = pending[name]
    return out


def _outdoor_wood_names(master_rows: list[list]) -> list[str]:
    for row in master_rows[:8]:
        if any(re.search(r"item\s*#", _as_text(c), re.I) for c in row):
            names = []
            for c in row:
                label = _as_text(c)
                if not label or re.search(r"item\s*#|description", label, re.I):
                    continue
                names.append(re.sub(r"\s+", " ", label).strip())
            return names
    return ["Standard", "Standard - WoodGrain / Tropical", "All WoodGrain"]


def _merge_paths(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
    parse_file,
) -> ViztechBuildResult:
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda p: p.name):
        all_rows.append(ProcessedRow(RowKind.SECTION, [section_title_from_path(path)]))
        parsed = parse_file(path, multiplier)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [r for r in all_rows if r.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)


def _parse_northpole(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    out: list[ProcessedRow] = []
    for name, rows in sheets.items():
        if name.strip().casefold() in {"markup", "cover"}:
            continue
        parsed = parse_two_up_grid(rows, multiplier)
        if not parsed:
            continue
        out.append(ProcessedRow(RowKind.SUBHEAD, [customer_text(name, multiplier) or name.strip()]))
        out.extend(parsed)
    return out


def _parse_oakland_chair(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    out: list[ProcessedRow] = []
    for name, rows in sheets.items():
        if name.strip().casefold() in {"markup", "cover", "index"}:
            continue
        parsed = parse_two_up_grid(rows, multiplier)
        if not parsed:
            parsed = _parse_prose_only(rows, multiplier)
        if not parsed:
            continue
        label = name.strip()
        if re.fullmatch(r"sheet\s*\d+", label, re.I):
            # First real collection title inside the sheet, else keep the sheet name.
            for row in rows[:8]:
                texts = [_as_text(c) for c in row if isinstance(c, str) and c.strip()]
                uniq = list(dict.fromkeys(texts))
                if len(uniq) == 1 and not _ANCHOR_RE.match(uniq[0]) and "price list" not in uniq[0].lower():
                    label = uniq[0]
                    break
        label = customer_text(label, multiplier) or label
        if (
            parsed
            and parsed[0].cells
            and parsed[0].kind in {RowKind.SUBHEAD, RowKind.PROSE}
            and str(parsed[0].cells[0]).casefold() == label.casefold()
        ):
            parsed = parsed[1:]
        if not parsed:
            continue
        out.append(ProcessedRow(RowKind.SUBHEAD, [label]))
        out.extend(parsed)
    return out


def _parse_oakland_table(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    _fill_oakland_display_formulas(path, sheets)
    master = None
    for name, rows in sheets.items():
        if name.strip().casefold() == "master":
            master = rows
            break
    out: list[ProcessedRow] = []
    if master:
        # Finished labels sit on the row under the wood names. Read the wood header.
        parsed = _parse_finished_master(master, multiplier)
        out.extend(parsed)
    notes_by_name: dict[str, list[ProcessedRow]] = {}
    for name, rows in sheets.items():
        key = name.strip().casefold()
        if key in {"master", "markup", "cover", "index", "seating guide"}:
            continue
        if key == "options":
            # Option dollars live on Master (OPT- codes). Keep the feature notes only.
            notes = _parse_prose_only(rows, multiplier)
            if notes:
                out.append(ProcessedRow(RowKind.SUBHEAD, ["Table Options"]))
                out.extend(pr for pr in notes if pr.kind != RowKind.WIDE)
            continue
        # Collection sheets repeat the Master grid. Their option notes belong
        # on that collection, not on a trailing page of orphan headings.
        notes = _sheet_option_notes(rows, multiplier)
        if notes:
            notes_by_name[name.strip()] = notes
    return _splice_collection_notes(out, notes_by_name)


def _parse_finished_master(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Oakland dining Master: wood header, then a Finished band, then items."""
    header_i = None
    for i, row in enumerate(rows[:8]):
        if any(re.search(r"item\s*#|^sku$", _as_text(c), re.I) for c in row):
            header_i = i
            break
    if header_i is None:
        return []
    header = rows[header_i]
    desc_col = next((j for j, c in enumerate(header) if re.search(r"description", _as_text(c), re.I)), 1)
    dim_col = next((j for j, c in enumerate(header) if re.search(r"dimension", _as_text(c), re.I)), None)
    price_cols = []
    for j, c in enumerate(header):
        label = _as_text(c)
        if not label or j in {0, desc_col, dim_col}:
            continue
        if re.search(r"item\s*#|sku|description|dimension", label, re.I):
            continue
        price_cols.append(j)
    names = ["Item", "Description"]
    if dim_col is not None:
        names.append("Dimensions")
    for j in price_cols:
        names.append(customer_text(_as_text(header[j]), multiplier) or "Price")
    out: list[ProcessedRow] = []
    header_open = False
    # Chair bands inside the dining master say column C is an unfinished
    # subtract. That column is the dimensions column on table rows. Drop the
    # number; the wood columns on those rows are already finished prices.
    subtract_mode = False
    for row in rows[header_i + 1 :]:
        if any(re.fullmatch(r"finished", _as_text(c), re.I) for c in row) and not _looks_like_code(row[0] if row else None):
            continue
        code = row[0] if row else None
        amounts = []
        any_price = False
        for col in price_cols:
            raw = row[col] if col < len(row) else None
            if _is_number(raw) and float(raw) > 0:
                amounts.append(_money(Decimal(str(raw)), multiplier))
                any_price = True
            else:
                amounts.append("")
        if _looks_like_code(code) and any_price:
            if not header_open:
                out.append(ProcessedRow(RowKind.WIDE, names))
                header_open = True
            desc = customer_text(_as_text(row[desc_col]) if desc_col < len(row) else "", multiplier)
            cells = [_as_text(code), desc]
            if dim_col is not None:
                raw_dim = row[dim_col] if dim_col < len(row) else None
                if subtract_mode or _is_number(raw_dim):
                    cells.append("")
                else:
                    cells.append(_as_text(raw_dim))
            cells.extend(amounts)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        bits = []
        for c in row:
            if isinstance(c, str) and c.strip():
                bit = customer_text(c, multiplier)
                if bit and not re.fullmatch(r"finished", bit, re.I):
                    bits.append(bit)
        if bits:
            header_open = False
            joined = " ".join(dict.fromkeys(bits))
            raw_joined = " ".join(_as_text(c) for c in row if isinstance(c, str) and c.strip())
            if _SUBTRACT_BANNER_RE.search(raw_joined):
                subtract_mode = True
                title = re.sub(r"\s*\(.*?\)\s*", "", bits[0]).strip(" -")
                title = re.sub(r"\bcolumn\s+[a-z].*", "", title, flags=re.I).strip(" -")
                if title:
                    out.append(ProcessedRow(RowKind.SUBHEAD, [title]))
                continue
            if re.search(r"\b(chairs?|tables?|collection|bench|sets?)\b", raw_joined, re.I):
                subtract_mode = False
            if len(joined) > 70:
                out.append(ProcessedRow(RowKind.PROSE, [joined]))
            else:
                out.append(ProcessedRow(RowKind.SUBHEAD, [bits[0]]))
    return out


def _parse_oakwood(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    out: list[ProcessedRow] = []
    master = sheets.get("Master")
    if master:
        out.extend(parse_oakwood_master(master, multiplier))
    options = sheets.get("Options")
    if options:
        parsed = parse_simple_price_rows(options, multiplier)
        if parsed:
            out.append(ProcessedRow(RowKind.SUBHEAD, ["Options"]))
            out.extend(parsed)
    return out


def _parse_old_town(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    wholesale = None
    for name, rows in sheets.items():
        if name.strip().casefold() == "wholesale":
            wholesale = rows
            break
    if not wholesale:
        return []
    return parse_old_town_wholesale(wholesale, multiplier)


def _parse_outdoor(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    upcharge = (
        Decimal("1")
        if five_percent_already_included(_sheet_texts(sheets))
        else OUTDOOR_RETAIL_UPCHARGE
    )
    master_rows = sheets.get("Master") or []
    price_map = _master_price_map(master_rows)
    wood_names = [
        _wrap_wood_header(customer_text(name, multiplier) or name)
        for name in _outdoor_wood_names(master_rows)
    ]
    out: list[ProcessedRow] = []
    shown: set[str] = set()
    for name, rows in sheets.items():
        key = name.strip().casefold()
        if key in _OUTDOOR_SKIP:
            continue
        if key == "options":
            skip_cells = _fill_outdoor_option_list_prices(path, sheets)
            parsed = parse_simple_price_rows(
                rows, multiplier, upcharge=upcharge, skip_cells=skip_cells
            )
        elif key in {"diamond table tops", "color options", "care tips"}:
            parsed = _parse_prose_only(rows, multiplier, upcharge=upcharge)
        else:
            parsed = parse_lookup_sheet(
                rows,
                price_map,
                multiplier,
                upcharge=upcharge,
                wood_names=wood_names,
            )
            if not any(pr.kind == RowKind.WIDE for pr in parsed):
                parsed = _parse_prose_only(rows, multiplier, upcharge=upcharge)
        if not parsed:
            continue
        label = customer_text(name, multiplier) or name.strip()
        if (
            parsed
            and parsed[0].kind in {RowKind.SUBHEAD, RowKind.PROSE}
            and parsed[0].cells
            and str(parsed[0].cells[0]).casefold() == label.casefold()
        ):
            parsed = parsed[1:]
        out.append(ProcessedRow(RowKind.SUBHEAD, [label]))
        out.extend(parsed)
        for pr in parsed:
            if pr.kind == RowKind.WIDE and pr.cells and pr.cells[0] not in {"Item", "Description"}:
                shown.add(str(pr.cells[0]))
    # Round tops, pedestal tables, and a few swivel variants are priced on
    # the hidden master and never placed on a collection sheet. Publish them
    # so those finished prices are not dropped.
    extra: list[ProcessedRow] = []
    for code, (desc, amounts) in price_map.items():
        if code in shown:
            continue
        if not extra:
            extra.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", *wood_names]))
        shown_prices = [
            _money(amount, multiplier, upcharge=upcharge) if amount is not None else ""
            for amount in amounts
        ]
        extra.append(
            ProcessedRow(
                RowKind.WIDE,
                [code, customer_text(desc, multiplier, upcharge=upcharge), *shown_prices],
            )
        )
    if extra:
        out.append(ProcessedRow(RowKind.SUBHEAD, ["Additional pieces"]))
        out.extend(extra)
    return out


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    if key == "northpole furniture":
        return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=_parse_northpole)
    if key == "oakland wood":
        def _parse(path: Path, mult: float) -> list[ProcessedRow]:
            if re.search(r"chair", path.name, re.I):
                return _parse_oakland_chair(path, mult)
            return _parse_oakland_table(path, mult)

        return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=_parse)
    if key == "oakwood designs":
        return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=_parse_oakwood)
    if key == "old town oak":
        return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=_parse_old_town)
    if key == "outdoor retreat":
        return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=_parse_outdoor)
    return ViztechBuildResult([], [], [], [f"No day20261203 handler for {builder_name}"])
