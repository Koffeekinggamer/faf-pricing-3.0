"""Day-pack (2026-12-04) Viztech parse rules.

Pasture Lane Woodworking, PatioKraft, Pet Furniture USA, Pigeon River
Designs, and Pines Wood Creations. Day-specific parsing lives here so the
shared engine stays a dispatch hook.

Finished wholesale only. Retail is ceil(finished x multiplier) with Decimal.
One wood or finish is never priced from another. A sheet labeled retail that
is an empty markup box over a wholesale grid is not used as the price source.
"""

from __future__ import annotations

import ast
import re
from datetime import date as _date_cls
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

from openpyxl.utils import get_column_letter

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import (
    EMAIL_RE,
    PHONE_NUMBER_RE,
    STREET_LINE_RE,
    ZIP_STATE_RE,
    is_dealer_terms_text,
)
from scripts import price_list_date as _price_list_date
from scripts.finished_only import drop_unfinished_note_text
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import (
    ViztechBuildResult,
    load_workbook_sheets,
    section_title_from_path,
)

DAY20261204_PROFILE_BUILDERS = frozenset(
    {
        "Pasture Lane Woodworking",
        "PatioKraft",
        "Pet Furniture USA",
        "Pigeon River Designs",
        "Pines Wood Creations",
    }
)

_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_SHORT_EFFECTIVE_RE = re.compile(
    r"prices?\s+effective\s*:?\s*(\d{1,2})\s*[-/]\s*(\d{1,2})\s*[-/]\s*(\d{2,4})",
    re.I,
)
_COST_PERCENT_RE = re.compile(
    r"\badd\s+(\d+(?:\.\d+)?)\s*%\s+to\s+(?:the\s+)?costs?\b",
    re.I,
)
_PROCESS_RE = re.compile(r"\b(?:scan(?:ned|s)?|sources?|supplied)\b", re.I)
_FORBIDDEN_LINE_RE = re.compile(
    r"\b(?:password|https?://|\bwww\.)|\bviztech\b",
    re.I,
)
_TERMS_LINE_RE = re.compile(
    r"\b(?:net\s+\d+|payment\s+terms|past\s+due|shipping|warehouse|f\.?\s*o\.?\s*b)\b",
    re.I,
)
_CELL_REF_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")
_VLOOKUP_RE = re.compile(
    r"^=VLOOKUP\(\$?([A-Z]+)\$?(\d+)\s*,\s*Master!\$A:\$K\s*,\s*(\d+)\s*,\s*FALSE\s*\)(\s*\*\s*markup)?\s*$",
    re.I,
)
_MASTER_REF_RE = re.compile(r"^=Master!([A-Z]+)(\d+)\s*$", re.I)
_PLUS_CONST_RE = re.compile(r"^=([A-Z]+)(\d+)\+(\d+(?:\.\d+)?)\s*$", re.I)
_FINISH_HDR_RE = re.compile(r"^estimated\s+finishing\s+cost$", re.I)
_ITEM_HDR_RE = re.compile(r"^item\s*#?$|^model\s*#?$|^product$", re.I)
_CODE_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9./-]{1,22}$")
_COLOR_ROUNDUP_RE = re.compile(
    r"^=ROUNDUP\(\$?([A-Z]{1,3})\$?(\d+)\s*\*\s*(\d+(?:\.\d+)?)\s*,\s*0\s*\)$",
    re.I,
)
_PET_PERCENT_RE = re.compile(r"^(?:add\s+)?\d+(?:\.\d+)?%(?:\s+upcharge)?$", re.I)
_PET_SECTION_TITLES = {
    "elite beds-pads-diners-personal": "Elite Beds, Pads, and Diners",
}

_PASTURE_PRICE_COLS = (2, 4, 6, 8)
_PASTURE_LABEL_COLS = (3, 5, 7, 9)


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261204_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars."""
    product = Decimal(str(amount)) * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def _roundup_whole(amount: Decimal) -> Decimal:
    """Excel ROUNDUP to a whole dollar.

    Binary float dust such as 231.00000000000003 snaps to the nearest dollar
    before the round-up, so a whole number stays whole.
    """
    nearest = amount.to_integral_value(rounding=ROUND_HALF_UP)
    if abs(amount - nearest) <= Decimal("0.0000001"):
        amount = nearest
    return amount.to_integral_value(rounding=ROUND_UP)


def _without_contact_invite(text: str) -> str:
    """Drop a contact-for-quote invite and keep the rest of a product note."""
    if (
        re.fullmatch(
            r"(?i)\s*(?:please\s+)?contact\b.*\b(?:quote|pricing|prices?)\b\s*\.?\s*",
            text,
        )
        and not re.search(r"\d", text)
    ):
        return ""
    stripped = re.sub(
        r"(?i)\bcontact\s+.+?\s+for\s+(?:a\s+)?quote\b",
        "Quote",
        text,
    )
    if re.search(r"(?i)\bcontact\b", stripped):
        if not re.search(r"\d", stripped):
            return ""
        stripped = re.sub(r"(?i)\bcontact\b", "", stripped)
    return re.sub(r"\s{2,}", " ", stripped).strip(" ,;/-")


def _money(amount: Decimal | int | float | str, multiplier: float) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)


def _positive(value: object) -> bool:
    return _is_number(value) and float(value) > 0


def _as_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    return str(value).replace("\n", " ").strip()


def _mmddyy_suffix(path: Path) -> _date_cls | None:
    match = _MMDDYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return _date_cls(2000 + year, month, day)
    except ValueError:
        return None


def _short_effective(text: str) -> _date_cls | None:
    match = _SHORT_EFFECTIVE_RE.search(text or "")
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    if year < 100:
        year += 2000
    try:
        return _date_cls(year, month, day)
    except ValueError:
        return None


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Newest specific date: printed effective date, MMDDYY stamp, or MMYY stamp.

    A bare year in the filename (``_2027_``) is the catalog year, not the
    effective day, and is not used when a specific date exists. The shared
    scanner still supplies month-name effective dates and ``_MMYY`` stamps.
    """
    found: list[_date_cls] = []
    for path in files:
        stamped = _mmddyy_suffix(path)
        if stamped is not None:
            found.append(stamped)
        month_stamp = _price_list_date.mmyy_from_path(path)
        if month_stamp is not None:
            found.append(month_stamp)
        try:
            sheets = load_workbook_sheets(path)
        except Exception:
            sheets = {}
        for rows in sheets.values():
            for row in rows:
                for cell in row:
                    if isinstance(cell, _date_cls):
                        found.append(cell)
                        continue
                    if not isinstance(cell, str) or not cell.strip():
                        continue
                    parsed = _price_list_date.parse_price_list_phrase(cell)
                    if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", cell):
                        found.append(parsed)
                    short = _short_effective(cell)
                    if short is not None:
                        found.append(short)
    return max(found) if found else None


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language.

    Product names stay as written. "Phone Holder", "Phone Stand", and
    "connector" are products. A contact-for-quote clause is removed and the
    rest of the note stays.
    """
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = re.sub(r"\s+", " ", raw).strip()
    if not raw:
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = _COST_PERCENT_RE.sub(lambda m: f"+{m.group(1)}%", cleaned)
    cleaned = re.sub(r"\bat no extra costs?\b", "included", cleaned, flags=re.I)
    cleaned = re.sub(r"\bno extra costs?\b", "included", cleaned, flags=re.I)
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    cleaned = _PROCESS_RE.sub("", cleaned)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    if (
        is_dealer_terms_text(cleaned)
        or _FORBIDDEN_LINE_RE.search(cleaned)
        or _TERMS_LINE_RE.search(cleaned)
        or ZIP_STATE_RE.search(cleaned)
        or EMAIL_RE.search(cleaned)
        or PHONE_NUMBER_RE.search(cleaned)
        or STREET_LINE_RE.search(cleaned)
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"preferred\s+dealer", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|invoice|\bfax\b", cleaned, re.I):
        return ""
    cleaned = _without_contact_invite(cleaned)
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""

    def _repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(whole) if not cents else Decimal(f"{whole}.{cents}")
        if amount <= 0:
            return match.group(0)
        return f"${retail_from_amount(amount, multiplier):,}"

    cleaned = DOLLAR_RE.sub(_repl, cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _stack_label(text: str) -> str:
    flat = re.sub(r"\s+", " ", text or "").strip(" ,/")
    if len(flat) <= 22 or "," not in flat:
        return flat
    parts = [part.strip() for part in flat.split(",") if part.strip()]
    if len(parts) <= 1:
        return flat
    return "\n".join(parts)


def _subhead_or_prose(text: str) -> ProcessedRow:
    if len(text) <= 48 and "$" not in text and "%" not in text:
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


def _safe_arith(expr: str) -> Decimal | None:
    if not re.fullmatch(r"[\d.+\-*/()\s]+", expr or ""):
        return None
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError:
        return None

    def _eval(node: ast.AST) -> Decimal:
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return Decimal(str(node.value))
        if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.USub):
            return -_eval(node.operand)
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
            left, right = _eval(node.left), _eval(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            return left / right
        raise ValueError

    try:
        return _eval(tree)
    except (ValueError, ZeroDivisionError, ArithmeticError):
        return None


def _eval_formula(formula: str, own_col: str, get_cell) -> Decimal | None:
    """Evaluate a constant or same-column formula. Cross-column refs are skipped."""
    body = formula.strip()
    if body.startswith("="):
        body = body[1:]
    refs = list(_CELL_REF_RE.finditer(body))
    if any(match.group(1) != own_col for match in refs):
        return None

    def _replace(match: re.Match[str]) -> str:
        value = get_cell(match.group(1), int(match.group(2)))
        if value is None:
            raise ValueError
        return str(value)

    try:
        expr = _CELL_REF_RE.sub(_replace, body)
    except ValueError:
        return None
    roundup = re.fullmatch(r"ROUNDUP\((.+),\s*(\d+)\s*\)", expr, re.I)
    if roundup:
        inner = _safe_arith(roundup.group(1))
        if inner is None:
            return None
        places = int(roundup.group(2))
        quant = Decimal("1") if places == 0 else Decimal("0." + ("0" * (places - 1)) + "1")
        return inner.quantize(quant, rounding=ROUND_UP)
    return _safe_arith(expr)


def _merge_paths(paths: list[Path], *, builder_name: str, multiplier: float, parse_file) -> ViztechBuildResult:
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda item: item.name):
        all_rows.append(ProcessedRow(RowKind.SECTION, [section_title_from_path(path)]))
        parsed = parse_file(path, multiplier)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)


def _pasture_fragment(row: list) -> bool:
    if any(_positive(cell) for cell in row):
        return False
    labels = 0
    for col in _PASTURE_LABEL_COLS:
        if col >= len(row) or not isinstance(row[col], str):
            continue
        text = row[col].strip()
        if not text or "$" in text or "%" in text or len(text) > 36:
            return False
        labels += 1
    return labels >= 1


def _pasture_trigger(row: list) -> bool:
    if not row or any(_positive(cell) for cell in row):
        return False
    head = _as_text(row[0]) if row else ""
    labels = 0
    for col in _PASTURE_LABEL_COLS:
        if col < len(row) and isinstance(row[col], str) and row[col].strip():
            text = row[col].strip()
            if "$" in text or "%" in text or len(text) > 36:
                return False
            labels += 1
    if head and _ITEM_HDR_RE.match(head):
        return labels >= 2
    if head and labels >= 2 and len(head) <= 48 and "$" not in head and "%" not in head:
        return True
    return False


def _pasture_names(rows: list[list], start: int, end: int) -> tuple[str, list[str]]:
    names: list[str] = []
    for label_col in _PASTURE_LABEL_COLS:
        parts: list[str] = []
        for index in range(start, end + 1):
            row = rows[index]
            if label_col >= len(row) or not isinstance(row[label_col], str):
                continue
            text = re.sub(r"\s+", " ", row[label_col]).strip()
            if not text or _ITEM_HDR_RE.match(text):
                continue
            if text not in parts:
                parts.append(text)
        names.append("\n".join(parts) if parts else "Price")
    title = ""
    head = _as_text(rows[end][0]) if rows[end] else ""
    if head and not _ITEM_HDR_RE.match(head):
        title = head
    return title, names


def _pasture_item(row: list, multiplier: float) -> ProcessedRow | None:
    prices: list[str] = []
    any_price = False
    for col in _PASTURE_PRICE_COLS:
        raw = row[col] if col < len(row) else None
        if _positive(raw):
            prices.append(_money(Decimal(str(raw)), multiplier))
            any_price = True
        else:
            prices.append("")
    if not any_price:
        return None
    left = _as_text(row[0]) if row else ""
    desc = _as_text(row[1]) if len(row) > 1 else ""
    if _CODE_RE.match(left) and re.search(r"\d", left):
        code = left
    else:
        code = ""
        if left and not desc:
            desc = left
    desc = customer_text(desc, multiplier) if desc else ""
    if not code and not desc:
        return None
    return ProcessedRow(RowKind.WIDE, [code, desc, *prices])


def _is_note_heading(text: str) -> bool:
    if not text or "$" in text or "%" in text or len(text) > 60:
        return False
    letters = [ch for ch in text if ch.isalpha()]
    if len(letters) < 4:
        return False
    upper = sum(1 for ch in letters if ch.isupper())
    return upper / len(letters) >= 0.8


def _terms_block_start(text: str) -> bool:
    if _TERMS_LINE_RE.search(text):
        return True
    return bool(
        re.search(
            r"thank you for choosing|prices subject|without notice|"
            r"per piece depending|pasture lane woodworking",
            text,
            re.I,
        )
    )


def parse_pasture_rows(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Finished wholesale sits in the source columns left of each wood label.

    The neighboring column is that amount times the markup box. A box of 1
    reprints the wholesale number, so the source column is the finished price.
    """
    triggers = [index for index, row in enumerate(rows) if _pasture_trigger(row)]
    consumed: set[int] = set()
    blocks: dict[int, int] = {}
    for trigger in triggers:
        start = trigger
        while start > 0 and (start - 1) not in consumed and _pasture_fragment(rows[start - 1]):
            start -= 1
        for index in range(start, trigger + 1):
            consumed.add(index)
        blocks[trigger] = start

    out: list[ProcessedRow] = []
    last_names: list[str] | None = None
    header_open = False
    pending_side: list[str] = []

    def _emit_note(text: str) -> None:
        nonlocal header_open
        if re.search(r"price\s*list|price\s+effective|woodworking$", text, re.I):
            return
        bit = customer_text(text, multiplier)
        if not bit:
            return
        header_open = False
        out.append(_subhead_or_prose(bit))

    def _flush_side() -> None:
        nonlocal pending_side
        lines = pending_side
        pending_side = []
        cut = next((i for i, line in enumerate(lines) if _terms_block_start(line)), None)
        if cut is not None:
            lines = lines[:cut]
        for line in lines:
            _emit_note(line)

    for index, row in enumerate(rows):
        if index in blocks:
            title, names = _pasture_names(rows, blocks[index], index)
            shown = customer_text(title, multiplier) if title else ""
            if shown:
                out.append(ProcessedRow(RowKind.SUBHEAD, [shown]))
                header_open = False
            if names != last_names or not header_open:
                out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", *names]))
                last_names = names
                header_open = True
            continue
        if index in consumed:
            continue
        item = _pasture_item(row, multiplier)
        if item is not None:
            if not header_open:
                out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Price", "Price", "Price", "Price"]))
                header_open = True
            out.append(item)
            _flush_side()
            continue
        main: list[str] = []
        side: list[str] = []
        seen: set[str] = set()
        for col, cell in enumerate(row):
            if not isinstance(cell, str) or not cell.strip() or cell.startswith("="):
                continue
            key = re.sub(r"\s+", " ", cell).strip().casefold()
            if not key or key in seen:
                continue
            seen.add(key)
            if col >= 5:
                side.append(cell)
            elif col <= 1:
                main.append(cell)
        if main and _is_note_heading(main[0]) and pending_side:
            _flush_side()
        for text in main:
            _emit_note(text)
        pending_side.extend(side)
    _flush_side()
    return out


def _parse_pasture(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    rows = sheets.get("Sheet1") or next(iter(sheets.values()), [])
    return parse_pasture_rows(rows, multiplier)


def _patio_amounts(path: Path) -> tuple[dict[tuple[int, int], str], dict[tuple[str, int], Decimal], int]:
    import openpyxl

    value_book = openpyxl.load_workbook(path, data_only=True)
    formula_book = openpyxl.load_workbook(path, data_only=False)
    try:
        values = value_book["Wholesale"]
        formulas = formula_book["Wholesale"]
        texts: dict[tuple[int, int], str] = {}
        amounts: dict[tuple[str, int], Decimal] = {}
        pending: dict[tuple[str, int], str] = {}
        max_row = values.max_row
        for row in range(1, values.max_row + 1):
            for col in range(1, max(values.max_column, formulas.max_column) + 1):
                letter = get_column_letter(col)
                formula = formulas.cell(row, col).value
                cached = values.cell(row, col).value
                if isinstance(formula, str) and formula.startswith("="):
                    # A stored cache is the vendor's published price. The lean
                    # pack leaves some color-column caches empty.
                    if _is_number(cached) and Decimal(str(cached)) > 0:
                        amounts[(letter, row)] = Decimal(str(cached))
                    else:
                        pending[(letter, row)] = formula
                elif _is_number(cached):
                    amounts[(letter, row)] = Decimal(str(cached))
                elif isinstance(cached, str) and cached.strip():
                    texts[(row, col)] = cached
                elif isinstance(formula, str) and formula.strip():
                    texts[(row, col)] = formula
        resolving: set[tuple[str, int]] = set()

        def _get(letter: str, row: int) -> Decimal | None:
            key = (letter, row)
            if key in amounts:
                return amounts[key]
            if key not in pending or key in resolving:
                return None
            resolving.add(key)
            value = _eval_formula(pending[key], letter, _get)
            resolving.remove(key)
            if value is not None and value > 0:
                amounts[key] = value
            return amounts.get(key)

        for key in list(pending):
            _get(*key)
        # Bright / Woodgrain planter columns are the vendor's own ROUNDUP
        # formula. The lean pack stores the formula and an empty cache, so
        # the published price is that ROUNDUP. A bare cross-column copy
        # (=H7) is still not a price.
        for key, formula in pending.items():
            if key in amounts:
                continue
            match = _COLOR_ROUNDUP_RE.match(formula.strip())
            if not match:
                continue
            base = amounts.get((match.group(1), int(match.group(2))))
            if base is None or base <= 0:
                continue
            amounts[key] = _roundup_whole(base * Decimal(match.group(3)))
        return texts, amounts, max_row
    finally:
        value_book.close()
        formula_book.close()


def parse_patio_grid(
    texts: dict[tuple[int, int], str],
    amounts: dict[tuple[str, int], Decimal],
    max_row: int,
    multiplier: float,
) -> list[ProcessedRow]:
    """Hidden Wholesale sheet. Three finish columns are independent stored prices.

    A formula that scales another finish column is not a price. A same-column
    package formula and a constant add are the wholesale amount for that cell.
    The visible Retail sheet is an extra-markup box and is not read.
    """
    start = None
    for row in range(1, max_row + 1):
        title = re.sub(r"\s+", " ", texts.get((row, 1), "")).strip()
        if (
            len(title) < 80
            and "•" not in title
            and re.search(r"\bcollection\b", title, re.I)
        ):
            start = row
            break
    if start is None:
        return []

    out: list[ProcessedRow] = []
    seen: set[str] = set()
    fabric = False
    header_open = False
    last_header: tuple | None = None

    def _text(row: int, col: int) -> str:
        return re.sub(r"\s+", " ", texts.get((row, col), "")).strip()

    def _amount(row: int, col: int) -> Decimal | None:
        value = amounts.get((get_column_letter(col), row))
        if value is None or value <= 0:
            return None
        return value

    def _emit_note(text: str) -> None:
        nonlocal header_open
        bit = customer_text(text, multiplier)
        if not bit:
            return
        if re.fullmatch(r"[•\-\s]*catalog pages?\b.*", bit, re.I):
            return
        if re.search(r"\b(?:terms|policy|warranty|invoice|ordering information)\b", bit, re.I):
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        if re.search(r"\bcollection\b", bit, re.I) and len(bit) < 80:
            out.append(ProcessedRow(RowKind.SUBHEAD, [bit]))
        else:
            out.append(ProcessedRow(RowKind.PROSE, [bit]))

    def _emit_wide(header: list[str], cells: list[str]) -> None:
        nonlocal header_open, last_header
        key = tuple(header)
        if key != last_header or not header_open:
            out.append(ProcessedRow(RowKind.WIDE, header))
            last_header = key
            header_open = True
        out.append(ProcessedRow(RowKind.WIDE, cells))

    price_cols = (8, 9, 10)
    active_labels = ["Price", "Price", "Price"]
    last_specific_header = -999
    fabric_labels = {
        (3, 4, 5): ["Price", "Price", "Price"],
        (8, 9, 10): ["Price", "Price", "Price"],
    }

    def _shown_price(row: int, col: int) -> str:
        amount = _amount(row, col)
        if amount is not None:
            return _money(amount, multiplier)
        token = _text(row, col)
        if token and re.fullmatch(r"quote", token, re.I):
            return "Quote"
        return ""

    def _take_header(row: int) -> bool:
        nonlocal active_labels, last_specific_header
        if _patio_item_code(_text(row, 1)):
            return False
        if any(_amount(row, col) for col in price_cols):
            return False
        found: dict[int, str] = {}
        specific = False
        for col in price_cols:
            bit = _text(row, col)
            if not bit:
                continue
            if bit.casefold() in {"price", "item #", "description", "product"}:
                found[col] = "Price"
                continue
            if len(bit) > 48:
                return False
            found[col] = _stack_label(bit)
            specific = True
        if not found:
            return False
        if specific:
            active_labels = [found.get(col, "Price") for col in price_cols]
            last_specific_header = row
        elif row - last_specific_header > 2:
            # A one-column "Price" label (furniture covers) must not become
            # Price / Price / Price. Blank labels are dropped with empty cells.
            active_labels = [found.get(col, "") for col in price_cols]
        return True

    for row in range(start, max_row + 1):
        left = _text(row, 1)
        group_hits = sum(1 for col in range(1, 11) if _text(row, col).casefold() == "group a")
        if group_hits:
            fabric = True
            header_open = False
            for cols in ((3, 4, 5), (8, 9, 10)):
                fabric_labels[cols] = [_stack_label(_text(row, col)) or "Price" for col in cols]
            continue
        if re.search(r"\bcollection\b", left, re.I):
            fabric = False
            _emit_note(left)
            continue
        if fabric:
            for name_col, cols in ((1, (3, 4, 5)), (6, (8, 9, 10))):
                name = _text(row, name_col)
                priced = [(col, _amount(row, col)) for col in cols]
                if not name or not any(amount for _, amount in priced):
                    continue
                shown = [
                    _money(amount, multiplier) if amount is not None else ""
                    for _, amount in priced
                ]
                _emit_wide(
                    ["Product", *fabric_labels[cols]],
                    [customer_text(name, multiplier) or name, *shown],
                )
            if not any(_amount(row, col) for col in (3, 4, 5, 8, 9, 10)):
                for col in range(1, 11):
                    bit = _text(row, col)
                    if bit and bit.casefold() not in {"product", "group a", "group b", "group c"}:
                        _emit_note(bit)
            continue
        if _ITEM_HDR_RE.match(left) or left.casefold() == "product":
            _take_header(row)
            continue
        if _take_header(row):
            continue
        code = left
        desc = _text(row, 2)
        shown = [_shown_price(row, col) for col in price_cols]
        if _patio_item_code(code) and any(shown):
            _emit_wide(
                ["Item", "Description", *active_labels],
                [code, customer_text(desc, multiplier), *shown],
            )
            continue
        for col in range(1, 12):
            bit = _text(row, col)
            if bit:
                _emit_note(bit)
    return out


def _patio_item_code(text: str) -> bool:
    """Item label, including covers whose names contain a space or apostrophe."""
    if not text or len(text) > 40:
        return False
    if text.casefold() in {"product", "item #", "description", "price"}:
        return False
    return len(text.split()) <= 5


def _parse_patio(path: Path, multiplier: float) -> list[ProcessedRow]:
    texts, amounts, max_row = _patio_amounts(path)
    return parse_patio_grid(texts, amounts, max_row, multiplier)


def _master_index(rows: list[list]) -> dict[str, list]:
    found: dict[str, list] = {}
    for row in rows:
        code = _as_text(row[0]) if row else ""
        if code and _CODE_RE.match(code):
            found[code.casefold()] = list(row)
    return found


def _pet_price_header(text: str) -> bool:
    lowered = text.casefold()
    if "unfinished" in lowered or re.search(r"dimension|\bsize\b", lowered):
        return False
    if lowered.strip() in {"w", "d", "h"}:
        return False
    return bool(re.search(r"finish|price|caster", lowered))


def _parse_pet(path: Path, multiplier: float) -> list[ProcessedRow]:
    """Current visible sheets. Prices are the Master finished column.

    Markup is a dealer box. At 1 it leaves the finished wholesale unchanged,
    so the master finished amount is the wholesale. Casters are that amount
    plus the constant written on the caster formula, not another wood.
    Sheets marked old are previous lists and are skipped.
    """
    import openpyxl

    value_book = openpyxl.load_workbook(path, data_only=True)
    formula_book = openpyxl.load_workbook(path, data_only=False)
    try:
        master_rows = [
            [cell.value for cell in row]
            for row in formula_book["Master"].iter_rows()
        ]
        # Prefer cached values for master numbers.
        cached_master = [
            [cell.value for cell in row]
            for row in value_book["Master"].iter_rows()
        ]
        for row_index, row in enumerate(cached_master):
            while len(master_rows) <= row_index:
                master_rows.append([])
            for col_index, value in enumerate(row):
                while len(master_rows[row_index]) <= col_index:
                    master_rows[row_index].append(None)
                if master_rows[row_index][col_index] in (None, "") or (
                    isinstance(master_rows[row_index][col_index], str)
                    and not str(master_rows[row_index][col_index]).startswith("=")
                ):
                    if value not in (None, ""):
                        master_rows[row_index][col_index] = value
                elif _is_number(value):
                    master_rows[row_index][col_index] = value
        by_code = _master_index(master_rows)
        by_coord = master_rows
        out: list[ProcessedRow] = []
        for name in formula_book.sheetnames:
            if name.strip().casefold() in {"markup", "master"}:
                continue
            if "old" in name.casefold():
                continue
            sheet = formula_book[name]
            rows = [[cell.value for cell in row] for row in sheet.iter_rows()]
            parsed = _pet_sheet(name, rows, by_code, by_coord, multiplier)
            if not any(row.kind == RowKind.WIDE for row in parsed):
                continue
            label = (
                _PET_SECTION_TITLES.get(name.strip().casefold())
                or customer_text(name.replace("-", " "), multiplier)
                or name.strip()
            )
            out.append(ProcessedRow(RowKind.SUBHEAD, [label]))
            out.extend(parsed)
        return out
    finally:
        value_book.close()
        formula_book.close()


def _pet_pair_notes(cells: list[tuple[int, str]]) -> list[tuple[int, str]]:
    """Join a finish label with the percent that sits a column or two to its right."""
    used: set[int] = set()
    paired: list[tuple[int, str]] = []
    for index, (col, bit) in enumerate(cells):
        if not _PET_PERCENT_RE.match(bit.strip()):
            continue
        partner = None
        for earlier in range(index - 1, -1, -1):
            if earlier in used:
                continue
            pcol, pbit = cells[earlier]
            if _PET_PERCENT_RE.match(pbit.strip()):
                continue
            if 0 < col - pcol <= 3:
                partner = earlier
                break
        if partner is None:
            continue
        used.add(partner)
        used.add(index)
        pcol, pbit = cells[partner]
        paired.append((pcol, f"{pbit.rstrip()} {bit}".strip()))
    lines = list(paired)
    for index, (col, bit) in enumerate(cells):
        if index not in used:
            lines.append((col, bit))
    lines.sort(key=lambda item: item[0])
    return lines


def _pet_sheet(
    name: str,
    rows: list[list],
    by_code: dict[str, list],
    by_coord: list[list],
    multiplier: float,
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    header: dict | None = None
    header_open = False

    def _cell(row_index: int, col: int) -> object:
        if row_index < 0 or row_index >= len(rows) or col >= len(rows[row_index]):
            return None
        return rows[row_index][col]

    def _resolve(row_index: int, col: int, resolving: set[tuple[int, int]] | None = None) -> object:
        resolving = resolving if resolving is not None else set()
        value = _cell(row_index, col)
        if value is None or value == "":
            return None
        if not (isinstance(value, str) and value.startswith("=")):
            return value
        key = (row_index, col)
        if key in resolving:
            return None
        resolving.add(key)
        master_ref = _MASTER_REF_RE.match(value.strip())
        if master_ref:
            master_col = ord(master_ref.group(1).upper()) - 65
            master_row = int(master_ref.group(2)) - 1
            if 0 <= master_row < len(by_coord) and master_col < len(by_coord[master_row]):
                return by_coord[master_row][master_col]
            return None
        lookup = _VLOOKUP_RE.match(value.strip())
        if lookup:
            code = _resolve(int(lookup.group(2)) - 1, ord(lookup.group(1).upper()) - 65, resolving)
            record = by_code.get(_as_text(code).casefold())
            master_col = int(lookup.group(3)) - 1
            if not record or master_col >= len(record):
                return None
            found = record[master_col]
            # markup scales the dealer view. Wholesale is the master amount.
            return found
        plus = _PLUS_CONST_RE.match(value.strip())
        if plus:
            base = _resolve(int(plus.group(2)) - 1, ord(plus.group(1).upper()) - 65, resolving)
            if not _positive(base):
                return None
            return Decimal(str(base)) + Decimal(plus.group(3))
        return None

    note_batch: list[list[tuple[int, str]]] = []

    def _flush_pet_notes() -> None:
        nonlocal note_batch, header_open
        batch = note_batch
        note_batch = []
        if not batch:
            return
        right: list[str] = []
        left: list[str] = []
        plain: list[str] = []
        has_finish = False
        for cells in batch:
            for col, text in _pet_pair_notes(cells):
                plain.append(text)
                if col >= 5:
                    right.append(text)
                    if re.search(r"finish\s+upcharge|\badd\s+\d", text, re.I):
                        has_finish = True
                else:
                    left.append(text)
        ordered = right + left if has_finish else plain
        for text in ordered:
            if text.split() and all(len(token) == 1 for token in text.split()):
                continue
            header_open = False
            out.append(_subhead_or_prose(text))

    for row_index, row in enumerate(rows):
        labels = [_as_text(cell) for cell in row]
        if any(_ITEM_HDR_RE.match(label) for label in labels if label):
            _flush_pet_notes()
            code_col = next(index for index, label in enumerate(labels) if label and _ITEM_HDR_RE.match(label))
            price_cols = [
                index
                for index, label in enumerate(labels)
                if label and _pet_price_header(label)
            ]
            desc_col = next(
                (
                    index
                    for index, label in enumerate(labels)
                    if index != code_col and index not in price_cols and label and "dimension" not in label.casefold()
                ),
                None,
            )
            dim_cols = [
                index
                for index, label in enumerate(labels)
                if label and re.search(r"dimension", label, re.I)
            ]
            section = ""
            if desc_col is not None:
                section = labels[desc_col]
                if section.casefold() in {"description", "item"}:
                    section = ""
            header = {
                "code": code_col,
                "prices": price_cols,
                "desc": desc_col,
                "dims": dim_cols,
                "price_labels": [_stack_label(labels[index]) or "Price" for index in price_cols],
            }
            header_open = False
            shown = customer_text(section, multiplier)
            if shown:
                out.append(ProcessedRow(RowKind.SUBHEAD, [shown]))
            continue
        if header is None:
            for cell in row:
                if isinstance(cell, str) and cell.strip() and not cell.startswith("="):
                    bit = customer_text(cell, multiplier)
                    if bit and "price list" not in bit.casefold():
                        out.append(_subhead_or_prose(bit))
                        break
            continue
        code = _resolve(row_index, header["code"])
        code_text = _as_text(code)
        if not code_text or not _CODE_RE.match(code_text):
            raw_cells = [
                (col, re.sub(r"\s+", " ", cell).strip())
                for col, cell in enumerate(row)
                if isinstance(cell, str) and cell.strip() and not cell.startswith("=")
            ]
            cells: list[tuple[int, str]] = []
            for col, text in _pet_pair_notes(raw_cells):
                bit = customer_text(text, multiplier)
                if bit and "price list" not in bit.casefold():
                    cells.append((col, bit))
            if cells:
                note_batch.append(cells)
            continue
        _flush_pet_notes()
        prices = []
        any_price = False
        for col in header["prices"]:
            raw = _resolve(row_index, col)
            if _positive(raw):
                prices.append(_money(Decimal(str(raw)), multiplier))
                any_price = True
            else:
                prices.append("")
        if not any_price:
            continue
        if not header_open:
            dim_labels = ["Dimensions"] if header["dims"] else []
            out.append(
                ProcessedRow(
                    RowKind.WIDE,
                    ["Item", "Description", *dim_labels, *header["price_labels"]],
                )
            )
            header_open = True
        desc = ""
        if header["desc"] is not None:
            desc = customer_text(_as_text(_resolve(row_index, header["desc"])), multiplier)
        skip_cols = {header["code"], *header["prices"], *header["dims"]}
        if header["desc"] is not None:
            skip_cols.add(header["desc"])
        extras: list[str] = []
        for col, cell in enumerate(row):
            if col in skip_cols:
                continue
            if isinstance(cell, str) and cell.strip() and not cell.startswith("="):
                bit = customer_text(cell, multiplier)
                if bit:
                    extras.append(bit)
        if extras:
            desc = f"{desc} {' '.join(extras)}".strip()
        dims = ""
        for col in header["dims"]:
            raw = _resolve(row_index, col)
            if isinstance(raw, str) and raw.strip() and not raw.startswith("="):
                dims = re.sub(r"\s+", " ", raw).strip()
                break
        cells = [code_text, desc]
        if header["dims"]:
            cells.append(dims)
        cells.extend(prices)
        out.append(ProcessedRow(RowKind.WIDE, cells))
    _flush_pet_notes()
    return out


def _is_finish_header(value: object) -> bool:
    text = re.sub(r"\s+", " ", _as_text(value)).strip()
    return bool(_FINISH_HDR_RE.fullmatch(text))


def _looks_dim(value: object) -> bool:
    if not isinstance(value, str):
        return False
    text = value.strip()
    if _CODE_RE.fullmatch(text):
        return False
    return bool(re.search(r"\d", text) and re.search(r"[xX×]", text))


def _pigeon_option_line(label: str, price: object, subtract: str, multiplier: float) -> str:
    shown = customer_text(label, multiplier).rstrip(".")
    if not shown:
        return ""
    if isinstance(price, str) and re.fullmatch(r"\d+(?:\.\d+)?%", price.strip()):
        if "subtract" in (subtract or "").casefold():
            return f"{shown}: deduct {price.strip()}"
        return ""
    if _is_number(price):
        amount = Decimal(str(price))
        if amount < 1 and "subtract" in (subtract or "").casefold():
            percent = int((amount * Decimal("100")).to_integral_value(rounding=ROUND_UP))
            return f"{shown}: deduct {percent}%"
        if amount >= 1:
            return f"{shown}: {_money(amount, multiplier)}"
        return ""
    if "$" in label:
        if isinstance(price, str) and price.strip() and not re.search(r"\d", price):
            status = customer_text(price, multiplier)
            if status:
                return f"{shown} - {status}"
        return shown
    return ""


def _pigeon_front(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Options and customer updates that sit in front of the collections.

    The finish-category table (x 1.65 and the rest) and the example bed
    calculator derive other finishes from category 1. They are not prices.
    """
    out: list[ProcessedRow] = []
    seen: set[str] = set()
    mode = ""

    def emit(line: str, kind: RowKind = RowKind.PROSE) -> None:
        key = line.casefold()
        if not line or key in seen:
            return
        seen.add(key)
        out.append(ProcessedRow(kind, [line]))

    for row in rows:
        left = _as_text(row[0]) if row else ""
        folded = left.strip('"').casefold()
        if folded == "options":
            mode = "options"
            emit("Options", RowKind.SUBHEAD)
            continue
        if "updates" in folded and len(left) < 40:
            mode = "updates"
            emit("Updates", RowKind.SUBHEAD)
            continue
        if folded.startswith("for 2-tone"):
            price = row[3] if len(row) > 3 else None
            emit(_pigeon_option_line(left, price, "", multiplier))
            continue
        if mode == "updates":
            emit(customer_text(left, multiplier))
            continue
        if mode != "options":
            continue
        priced = False
        for label_col, price_col in ((0, 3), (5, 10)):
            label = _as_text(row[label_col]) if label_col < len(row) else ""
            price = row[price_col] if price_col < len(row) else None
            subtract = _as_text(row[price_col - 1]) if price_col - 1 < len(row) else ""
            if _is_number(price) or "$" in label:
                priced = True
            emit(_pigeon_option_line(label, price, subtract, multiplier))
        if priced:
            continue
        for col in (0, 5):
            label = _as_text(row[col]) if col < len(row) else ""
            bit = customer_text(label, multiplier)
            if bit and len(bit) <= 48 and "$" not in bit:
                emit(bit, RowKind.SUBHEAD)
    return out


def _pigeon_collection(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    if not rows or any(re.search(r"multiplier", _as_text(cell), re.I) for cell in rows[0]):
        return []
    header = rows[0]
    finish_col = next(index for index, cell in enumerate(header) if _is_finish_header(cell))
    title = customer_text(_as_text(header[0]), multiplier)
    wood_cols = [
        index
        for index, cell in enumerate(header)
        if index not in {0, finish_col} and _as_text(cell)
    ]
    wood_names = [_stack_label(_as_text(header[index])) for index in wood_cols]
    out: list[ProcessedRow] = []
    if title:
        out.append(ProcessedRow(RowKind.SUBHEAD, [title]))
    header_open = False
    for item in rows[1:]:
        blob = " ".join(_as_text(cell) for cell in item)
        if re.search(
            r"pricing structure|storage footboard option|storage bed option|\bexample\b",
            blob,
            re.I,
        ):
            break
        code = _as_text(item[0]) if item else ""
        if not code or " " in code or not _CODE_RE.match(code):
            continue
        finish_raw = item[finish_col] if finish_col < len(item) else None
        if not _positive(finish_raw):
            continue
        finish = _roundup_whole(Decimal(str(finish_raw)))
        prices: list[str] = []
        any_price = False
        for col in wood_cols:
            raw = item[col] if col < len(item) else None
            if _positive(raw):
                # Vendor finished price is ROUNDUP(unfinished) + ROUNDUP(category-1 finishing).
                prices.append(_money(_roundup_whole(Decimal(str(raw))) + finish, multiplier))
                any_price = True
            else:
                prices.append("")
        if not any_price:
            continue
        if not header_open:
            out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", *wood_names]))
            header_open = True
        desc = customer_text(_as_text(item[1]) if len(item) > 1 else "", multiplier)
        dims = next((_as_text(cell) for cell in item if _looks_dim(cell)), "")
        out.append(ProcessedRow(RowKind.WIDE, [code, desc, dims, *prices]))
    return out


def parse_pigeon_rows(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Unfinished wood columns plus that row's estimated finishing cost.

    Finished wholesale for a wood is ROUNDUP of that wood's own unfinished
    price plus ROUNDUP of the row's category-1 finishing cost. Category
    multipliers are other finishes derived from category 1 and are not
    applied. The retail sheet is a markup box sitting at zero and is not
    the price source.
    """
    starts = [
        index
        for index, row in enumerate(rows)
        if any(_is_finish_header(cell) for cell in row)
        and not any(re.search(r"multiplier", _as_text(cell), re.I) for cell in row)
    ]
    if not starts:
        return []
    out = _pigeon_front(rows[: starts[0]], multiplier)
    for number, start in enumerate(starts):
        end = starts[number + 1] if number + 1 < len(starts) else len(rows)
        out.extend(_pigeon_collection(rows[start:end], multiplier))
    joined = " ".join(
        _as_text(cell) for row in rows for cell in row if isinstance(cell, str)
    )
    if re.search(r"storage footboard option|storage bed option", joined, re.I):
        out.append(
            ProcessedRow(
                RowKind.PROSE,
                [
                    "Storage footboard option is 50% of the bed plus the storage footboard. "
                    "Storage bed option is the bed plus the storage unit."
                ],
            )
        )
    return out


def _parse_pigeon(path: Path, multiplier: float) -> list[ProcessedRow]:
    sheets = load_workbook_sheets(path)
    wholesale = None
    for name, rows in sheets.items():
        if name.strip().casefold() == "wholesale":
            wholesale = rows
            break
    if not wholesale:
        return []
    return parse_pigeon_rows(wholesale, multiplier)


def _pines_finished(master: dict[str, tuple], code: str) -> list[Decimal | None] | None:
    record = master.get(code.casefold())
    if record is None:
        return None
    unfinished, finished, adder = record
    amounts: list[Decimal | None] = []
    for index in range(3):
        cached = finished[index]
        base = unfinished[index]
        if _positive(cached):
            amounts.append(Decimal(str(cached)))
        elif _positive(base) and _is_number(adder):
            amounts.append(Decimal(str(base)) + Decimal(str(adder)))
        else:
            amounts.append(None)
    return amounts


def _parse_pines(path: Path, multiplier: float) -> list[ProcessedRow]:
    """Visible pricelist order, finished category columns only.

    Master stores each category's unfinished price and one finish adder.
    A cached finished cell is that category's finished wholesale. When the
    cache is empty, finished is that category's own unfinished price plus
    the row's adder. The adder is not its own price column. Markup of 1
    leaves those finished amounts at wholesale. Specialty percents stay notes.
    """
    import openpyxl

    value_book = openpyxl.load_workbook(path, data_only=True)
    formula_book = openpyxl.load_workbook(path, data_only=False)
    try:
        master_values = list(value_book["Master"].iter_rows(values_only=True))
        master_formulas = list(formula_book["Master"].iter_rows(values_only=True))
        priced: dict[str, tuple] = {}
        for value_row, formula_row in zip(master_values, master_formulas):
            code = _as_text(value_row[0]) if value_row else ""
            if not code or not _CODE_RE.match(code):
                continue
            unfinished = []
            finished = []
            for offset in range(3):
                unfinished.append(value_row[4 + offset] if len(value_row) > 4 + offset else None)
                cached = value_row[7 + offset] if len(value_row) > 7 + offset else None
                formula = formula_row[7 + offset] if len(formula_row) > 7 + offset else None
                if not _positive(cached) and isinstance(formula, str) and formula.startswith("="):
                    cached = None
                finished.append(cached)
            adder = value_row[10] if len(value_row) > 10 else None
            priced[code.casefold()] = (unfinished, finished, adder)
        pricelist = list(formula_book["Pricelist"].iter_rows(values_only=True))
        out: list[ProcessedRow] = []
        header_open = False
        for row in pricelist:
            code = _as_text(row[0]) if row else ""
            if code and _CODE_RE.match(code) and code.casefold() not in {"item #"}:
                amounts = _pines_finished(priced, code)
                if not amounts or not any(amount is not None for amount in amounts):
                    continue
                if not header_open:
                    out.append(
                        ProcessedRow(
                            RowKind.WIDE,
                            ["Item", "Description", "Style", "Dimensions", "Category 1", "Category 2", "Category 3"],
                        )
                    )
                    header_open = True
                desc = customer_text(_as_text(row[1]) if len(row) > 1 else "", multiplier)
                style = customer_text(_as_text(row[2]) if len(row) > 2 else "", multiplier)
                dims = customer_text(_as_text(row[3]) if len(row) > 3 else "", multiplier)
                shown = [_money(amount, multiplier) if amount is not None else "" for amount in amounts]
                out.append(ProcessedRow(RowKind.WIDE, [code, desc, style, dims, *shown]))
                continue
            if any(isinstance(cell, str) and cell.startswith("=") for cell in row):
                continue
            texts = [_as_text(cell) for cell in row if isinstance(cell, str) and cell.strip()]
            if not texts:
                continue
            blob = " ".join(dict.fromkeys(texts))
            if re.search(r"new items", blob, re.I):
                header_open = False
                out.append(ProcessedRow(RowKind.SUBHEAD, ["New Items"]))
                continue
            if re.search(r"price list|prices?\s+effective", blob, re.I):
                continue
            if re.fullmatch(
                r"(?:item\s*#|description|style|d\s*x\s*w\s*x\s*h|category\s+[123]|unfinished|finished|\s)+",
                blob,
                re.I,
            ):
                continue
            bit = customer_text(blob, multiplier)
            if not bit:
                continue
            header_open = False
            out.append(_subhead_or_prose(bit))
        return out
    finally:
        value_book.close()
        formula_book.close()


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    parsers = {
        "pasture lane woodworking": _parse_pasture,
        "patiokraft": _parse_patio,
        "pet furniture usa": _parse_pet,
        "pigeon river designs": _parse_pigeon,
        "pines wood creations": _parse_pines,
    }
    parser = parsers.get(key)
    if parser is None:
        return ViztechBuildResult([], [], [], [f"No day20261204 handler for {builder_name}"])
    return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=parser)
