"""Lamb Woodworking Wholesale sheet → retail PDF.

Prices come from the Wholesale sheet only. Finished columns are the vendor's
cached values (read with data_only). Unfinished columns, finishing-cost
columns, and retail tabs are ignored. One wood is never computed from another.
Retail is ceil(finished wholesale × multiplier) once, via Decimal, in whole
dollars. Percent add-ons stay percentages.
"""

from __future__ import annotations

import hashlib
import re
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import is_builder_contact_text, is_dealer_terms_text
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.price_list_date import parse_price_list_phrase
from scripts.pricing_lib import assert_no_approx, retail_whole_dollar, transform_text_prices
from scripts.retail_text import (
    excel_percent_to_display,
    forbidden_phrases,
    strip_call_for_contact_phrases,
)

SHEET_NAME = "Wholesale"
BUILDER_TITLE = "Lamb Woodworking Retail Price List"

# Contact / artwork leftovers. Product names are handled separately.
DEALER_RE = re.compile(
    r"shipshewana|5510\s*w\s*200|260-768|260-264|send orders to:|"
    r"info@lambww\.com|companyartwork\.com",
    re.I,
)

# Dealer policy and workbook chrome. Not customer pricing.
_POLICY_RE = re.compile(
    r"discontinued items will be subject|"
    r"cancellation fee|"
    r"will not be processed|"
    r"send orders to|"
    r"customization spreadsheet|"
    r"only use this spreadsheet|"
    r"total cost|"
    r"\bcost per\b|"
    r"additional cost|"
    r"wholesale price list|"
    r"to access digital|"
    r"\bmarkup\b|"
    r"enter additional|"
    r"\bmultiplier\b",
    re.I,
)

_BANNED_OUTPUT_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|contact|markup|multiplier|approx)\b|"
    r"call\s+for|\bphone\b|\bfax\b|@",
    re.I,
)

_ITEM_RE = re.compile(r"^LA[-A-Z0-9]", re.I)
_EFFECTIVE_RE = re.compile(r"\beffective\b", re.I)
_WHOLESALE_TITLE_RE = re.compile(r"\bwholesale\b.*\bprice\s*list\b|\bprice\s*list\b.*\bwholesale\b", re.I)

# Product description, not a price. The only "unfinished" a customer PDF may keep.
_WALL_DESK_UNFINISHED = "Wall Desk w/unfinished back"

# ReportLab names the logo XObject from the path string passed to drawImage.
# Copying onto one fixed path makes that name identical on every machine.
_PINNED_LOGO_PATH = Path("/tmp/faf-lamb-logo.png")


def is_lamb_workbook(path: Path) -> bool:
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return False
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = wb.sheetnames
    finally:
        wb.close()
    return (
        "Wholesale" in names
        and "Retail Finished" in names
        and "Retail Unfinished" in names
    )


def _cell_str(c: Any) -> str:
    if c is None:
        return ""
    if isinstance(c, str):
        return c.strip()
    return ""


def _joined(row: list) -> str:
    return " ".join(_cell_str(c) for c in row if _cell_str(c))


def _at(row: list, j: int) -> Any:
    if j < 0 or j >= len(row):
        return None
    return row[j]


def _load_wholesale_rows(path: Path) -> list[list]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        if SHEET_NAME not in wb.sheetnames:
            raise ValueError(f"Missing {SHEET_NAME!r} sheet")
        ws = wb[SHEET_NAME]
        return [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _confirmed_effective_date(rows: list[list]) -> date | None:
    """Date from the Wholesale sheet banner. None unless that sheet is wholesale."""
    title_ok = False
    found: date | None = None
    for row in rows[:45]:
        for c in row:
            if not isinstance(c, str):
                continue
            if _WHOLESALE_TITLE_RE.search(c):
                title_ok = True
            if _EFFECTIVE_RE.search(c):
                parsed = parse_price_list_phrase(c)
                if parsed is not None:
                    found = parsed
    if not title_ok:
        return None
    return found


def lamb_price_list_date(path: Path) -> date | None:
    """Effective date printed on the Wholesale sheet (not the retail tabs)."""
    if not is_lamb_workbook(path):
        return None
    try:
        rows = _load_wholesale_rows(path)
    except ValueError:
        return None
    return _confirmed_effective_date(rows)


def _doc_title(effective: date) -> str:
    printed = f"{effective.strftime('%B')} {effective.day}, {effective.year}"
    return f"{BUILDER_TITLE} · Effective {printed}"


def lamb_text(text: str, multiplier: float) -> str:
    """Customer wording. Keeps product phrases such as an unfinished back."""
    if not text or not isinstance(text, str):
        return ""
    raw = clean_pdf_plain_text(text)
    raw = re.sub(r"\b[Ss]mart\s+[Pp]hone\b", "Smartphone", raw)
    raw = raw.strip()
    if not raw:
        return ""
    source_end = raw[-1] if raw[-1] in ".!?" else ""
    if _POLICY_RE.search(raw) or DEALER_RE.search(raw):
        return ""
    if is_dealer_terms_text(raw) or is_builder_contact_text(raw):
        return ""
    if raw.casefold() in {
        "unfinished",
        "finished",
        "price",
        "item no.",
        "item",
        "size",
        "description",
        "options",
        "add",
    }:
        return ""
    t = re.sub(r"\bwholesale\b", "", raw, flags=re.I)
    t = re.sub(r"\bdealer\b", "", t, flags=re.I)
    t = strip_call_for_contact_phrases(t)
    t = re.sub(r"\bapproximately\b", "about", t, flags=re.I)
    t = re.sub(r"\bapproximate\b", "estimated", t, flags=re.I)
    t = re.sub(r"\bapprox\.?\b", "", t, flags=re.I)
    t = re.sub(r"[ \t]{2,}", " ", t).strip(" -—|,;:")
    if source_end and t and t[-1] not in ".!?":
        t += source_end
    if not t:
        return ""
    if "$" in t:
        t = transform_text_prices(t, multiplier)
    assert_no_approx(t)
    if _POLICY_RE.search(t) or _BANNED_OUTPUT_RE.search(t):
        return ""
    return t


def _row_text_for_filters(row: list) -> str:
    """Joined text with product names that only look like contact labels."""
    joined = _joined(row)
    return re.sub(r"\b[Ss]mart\s+[Pp]hone\b", "Smartphone", joined)


def _drop_row(row: list) -> bool:
    joined = _row_text_for_filters(row)
    if not joined:
        return False
    if DEALER_RE.search(joined):
        return True
    if _POLICY_RE.search(joined):
        return True
    if is_builder_contact_text(joined):
        return True
    return False


def _is_number(val: Any) -> bool:
    return isinstance(val, (int, float)) and not isinstance(val, bool)


def _is_price_number(val: Any) -> bool:
    return _is_number(val) and float(val) >= 1


def _is_fraction(val: Any) -> bool:
    return _is_number(val) and 0 < abs(float(val)) < 1


def _money(val: float, multiplier: float) -> str:
    """One ceil(wholesale × multiplier) using Decimal. Whole dollars."""
    return f"${retail_whole_dollar(float(val), multiplier):,}"


def _format_amount(val: Any, multiplier: float) -> str:
    if val is None or val == "":
        return ""
    if isinstance(val, str):
        t = val.strip()
        if not t:
            return ""
        if t.casefold() in {"no charge", "n/a", "discontinued"}:
            return "No charge" if t.casefold() == "no charge" else t
        return lamb_text(t, multiplier)
    if _is_fraction(val):
        return excel_percent_to_display(float(val))
    if _is_price_number(val):
        return _money(float(val), multiplier)
    return ""


def _wood_label(val: Any) -> str:
    if not isinstance(val, str):
        return ""
    t = val.replace("\r\n", "\n").replace("\r", "\n")
    t = re.sub(r"[ \t]*\n[ \t]*", "\n", t)
    t = re.sub(r"[ \t]{2,}", " ", t)
    return t.strip()


def _status_word(row: list) -> str:
    for c in row:
        if isinstance(c, str) and c.strip().casefold() in {"discontinued", "n/a"}:
            word = c.strip()
            return "N/A" if word.casefold() == "n/a" else "Discontinued"
    return ""


def _priced_slice(row: list, cols: list[int], multiplier: float) -> list[str]:
    return [_format_amount(_at(row, j), multiplier) for j in cols]


def _has_amount(cells: list[str]) -> bool:
    return any(c and (c.startswith("$") or c.endswith("%") or c == "No charge") for c in cells)


def finished_price_row_count(rows: list[ProcessedRow]) -> int:
    """Wide rows that publish at least one finished retail dollar."""
    n = 0
    for pr in rows:
        if pr.kind != RowKind.WIDE:
            continue
        if any(isinstance(c, str) and "$" in c for c in pr.cells):
            n += 1
    return n


def _wide(cells: list[str]) -> ProcessedRow:
    return ProcessedRow(RowKind.WIDE, cells)


def _section(title: str) -> ProcessedRow:
    return ProcessedRow(RowKind.SECTION, [title])


def _prose(text: str) -> ProcessedRow:
    return ProcessedRow(RowKind.PROSE, [text])


class _TableGroups:
    def __init__(self) -> None:
        self.groups: list[tuple[str, list[list[str]]]] = []

    def add(self, title: str, cells: list[str]) -> None:
        if not any(c.strip() for c in cells):
            return
        if not self.groups or self.groups[-1][0] != title:
            self.groups.append((title, []))
        self.groups[-1][1].append(cells)


def _emit_groups(
    out: list[ProcessedRow],
    groups: _TableGroups,
    header: list[str],
    *,
    flow: bool = False,
) -> None:
    """Emit each group as its own table.

    `flow` uses a subhead instead of a section. The shared layout starts every
    narrow section on a fresh page and remembers that section, so short option
    tables would each sit alone. A subhead does not, and the tables share pages.
    """
    for title, rows in groups.groups:
        if not rows:
            continue
        if flow:
            out.append(ProcessedRow(RowKind.SUBHEAD, [title]))
        else:
            out.append(_section(title))
        out.append(_wide(header))
        for cells in rows:
            out.append(_wide(cells))


def _norm_head(val: Any) -> str:
    return _cell_str(val).casefold()


def _is_collection_header(row: list) -> bool:
    if _norm_head(_at(row, 8)) != "unfinished":
        return False
    if _norm_head(_at(row, 13)) != "finished":
        return False
    return bool(_cell_str(_at(row, 0)))


def _is_wood_header_pair(row: list) -> bool:
    left = _wood_label(_at(row, 8))
    right = _wood_label(_at(row, 13))
    return bool(left and right and "oak" in left.casefold() and "oak" in right.casefold())


def _desc_with_size(row: list, multiplier: float) -> str:
    size = lamb_text(_cell_str(_at(row, 2)), multiplier)
    desc = lamb_text(_cell_str(_at(row, 3)), multiplier)
    if size and desc:
        return f"{size}  {desc}"
    return desc or size


def _pretty_title(text: str) -> str:
    """Turn a shouted banner into title case; leave mixed-case product text."""

    def _conv(match: re.Match[str]) -> str:
        return match.group(0).title()

    return re.sub(r"[A-Z][A-Z0-9&/' -]{3,}", _conv, text.strip())


def _label_parts(multiplier: float, *parts: Any) -> str:
    bits: list[str] = []
    for p in parts:
        raw = p if isinstance(p, str) else _cell_str(p)
        t = lamb_text(raw, multiplier)
        if t and t not in bits:
            bits.append(t)
    return ": ".join(bits)


def _process_options(
    rows: list[list], multiplier: float
) -> tuple[list[ProcessedRow], list[str]]:
    """Left single-price block and right wood / single-price blocks."""
    notes: list[str] = []
    left = _TableGroups()
    wood = _TableGroups()
    single = _TableGroups()
    left_title = "Lighting"
    wood_labels = ["Oak", "Cherry", "Elm", "QSWO"]
    single_title = "More Options"
    seen_wood = False

    for row in rows:
        if _drop_row(row):
            continue
        if not _joined(row):
            continue
        c0 = _cell_str(_at(row, 0))
        c8 = _cell_str(_at(row, 8))

        woods = [_wood_label(_at(row, j)) for j in (13, 14, 15, 16)]
        if sum(1 for w in woods if w and "oak" in w.casefold()) >= 2:
            wood_labels = woods
            seen_wood = True
            continue

        if c0 and c0.isupper() and not _is_price_number(_at(row, 6)) and not _ITEM_RE.match(c0):
            title = lamb_text(c0, multiplier)
            if title:
                left_title = _pretty_title(title)
        if c8 and (
            c8.isupper()
            or c8.casefold().startswith("glass options")
            or c8.casefold().startswith("lift tops")
            or c8.casefold() == "materials"
        ):
            title = lamb_text(c8, multiplier)
            if title:
                single_title = _pretty_title(title)

        left_price = _format_amount(_at(row, 6), multiplier)
        if left_price and (c0 or _cell_str(_at(row, 5))):
            label = _label_parts(multiplier, c0, _at(row, 5))
            if label and label.casefold() != "price":
                left.add(left_title, [label, left_price])

        if _is_fraction(_at(row, 16)) and c8:
            pct = excel_percent_to_display(float(_at(row, 16)))
            note = lamb_text(c8, multiplier)
            if note:
                # The price cell is the percent. Repeating it in the label
                # printed "add 10%" and a 10% cell on the same row.
                single.add(single_title, [note, pct])
            continue

        wood_amounts = _priced_slice(row, [13, 14, 15, 16], multiplier)
        wood_prices = [c for c in wood_amounts if c.startswith("$")]
        if seen_wood and len(wood_prices) >= 2:
            label = _label_parts(multiplier, c8, _at(row, 12))
            if label:
                wood.add("Furniture Options", [label, *wood_amounts])
            continue

        right_one = _format_amount(_at(row, 16), multiplier)
        if right_one and c8 and c8.casefold() != "price" and right_one.casefold() != "price":
            label = _label_parts(multiplier, c8, _at(row, 15))
            if label and label.casefold() not in {"price", "add"}:
                single.add(single_title, [label, right_one])
            continue

        if not left_price:
            for raw in (c0, c8):
                note = lamb_text(raw, multiplier)
                if note and len(note) > 40 and note not in notes:
                    notes.append(note)

    out: list[ProcessedRow] = []
    _emit_groups(out, left, ["Item", "Price"], flow=True)
    _emit_groups(out, wood, ["Item", *[(w or "Wood") for w in wood_labels]], flow=True)
    _emit_groups(out, single, ["Item", "Price"], flow=True)
    return out, notes


def _process_custom(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    body: list[list[str]] = []
    for row in rows:
        if _drop_row(row):
            continue
        desc = lamb_text(_cell_str(_at(row, 2)), multiplier)
        if not desc or re.search(r"\bcost\b", desc, re.I):
            continue
        fee = _format_amount(_at(row, 10), multiplier)
        if not fee.startswith("$") and "$" not in desc:
            continue
        body.append([desc, fee])
    if not body:
        return []
    out = [_section("Customization"), _wide(["Change", "Add"])]
    out.extend(_wide(r) for r in body)
    return out


def _process_quick(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    body: list[list[str]] = []
    for row in rows:
        if _drop_row(row):
            continue
        code = _cell_str(_at(row, 0))
        if not _ITEM_RE.match(code):
            continue
        # Column 16 is the cached finished price. 14 is unfinished, 15 is finishing cost.
        price = _format_amount(_at(row, 16), multiplier)
        desc = _desc_with_size(row, multiplier)
        status = _status_word(row)
        if status and not price:
            desc = f"{desc}, {status}" if desc else status
            body.append([code, desc, ""])
            continue
        if not price and not desc:
            continue
        body.append([code, desc, price])
    if not body:
        return []
    blurb = ""
    for row in rows[:4]:
        raw = _cell_str(_at(row, 0))
        if raw.casefold().startswith("quick ship"):
            blurb = _pretty_title(lamb_text(raw, multiplier))
            break
    out = [_section("Quick Ship")]
    if blurb:
        out.append(_prose(blurb))
    out.append(_wide(["Item", "Description", "Price"]))
    out.extend(_wide(r) for r in body)
    return out


def _process_seating(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    woods = ["Red Oak", "Rustic Cherry", "Brown Maple", "QSWO", "Walnut"]
    for row in rows[:3]:
        labels = [_wood_label(_at(row, j)) for j in range(12, 17)]
        if sum(1 for lab in labels if lab) >= 3:
            woods = [lab or "Wood" for lab in labels]
            break
    header = ["Item", "Description", *woods]
    out: list[ProcessedRow] = [_section("Seating"), _wide(header)]
    pending: tuple[str, str] | None = None
    option_open = False

    def _ensure_option_table() -> None:
        nonlocal option_open
        if option_open:
            return
        out.append(_section("Seat Options"))
        out.append(_wide(header))
        option_open = True

    for row in rows:
        if _drop_row(row):
            continue
        code = _cell_str(_at(row, 0))
        mark = _norm_head(_at(row, 10))
        desc = lamb_text(_cell_str(_at(row, 3)), multiplier)
        if code.casefold() == "seating" or _norm_head(_at(row, 0)) == "item no.":
            continue
        if "seat options" in desc.casefold() or "seat options" in code.casefold():
            _ensure_option_table()
            continue
        if mark == "unfinished" and _ITEM_RE.match(code):
            # Prices on this row are unfinished. Keep the identity only.
            pending = (code, desc)
            continue
        if mark == "finished":
            code_s, desc_s = pending or ("", "")
            pending = None
            if desc and desc not in desc_s:
                desc_s = f"{desc_s} {desc}".strip()
            amounts = _priced_slice(row, [12, 13, 14, 15, 16], multiplier)
            # Column 11 is estimated finishing cost, not a wood price.
            if code_s or _has_amount(amounts):
                out.append(_wide([code_s, desc_s, *amounts]))
            continue
        if mark == "add" or (_has_amount(_priced_slice(row, [12, 13, 14, 15, 16], multiplier)) and not _ITEM_RE.match(code)):
            _ensure_option_table()
            amounts = _priced_slice(row, [12, 13, 14, 15, 16], multiplier)
            label = desc or lamb_text(_joined(row), multiplier)
            if label and _has_amount(amounts):
                out.append(_wide(["", label, *amounts]))
            continue
        if _ITEM_RE.match(code):
            amounts = _priced_slice(row, [12, 13, 14, 15, 16], multiplier)
            # Without an explicit Finished marker, a lone item row in this
            # band is the unfinished base. Do not publish those dollars.
            if mark == "unfinished" or not mark:
                if not mark:
                    pending = (code, desc)
                continue
    return out


def _process_catalog(
    rows: list[list],
    multiplier: float,
    woods: list[str],
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    header = ["Item", "Description", *[(w or "Wood") for w in woods]]
    section_open = False

    def _open(name: str) -> None:
        nonlocal section_open
        out.append(_section(name))
        out.append(_wide(header))
        section_open = True

    if not any(r.kind == RowKind.SECTION for r in out):
        pass

    for row in rows:
        if _drop_row(row):
            continue
        if _is_collection_header(row):
            name = lamb_text(_cell_str(_at(row, 0)), multiplier)
            if name:
                _open(name)
            continue
        if _norm_head(_at(row, 0)) == "item no.":
            continue
        code = _cell_str(_at(row, 0))
        desc = _desc_with_size(row, multiplier)
        note_only = lamb_text(_cell_str(_at(row, 3)) or _cell_str(_at(row, 0)), multiplier)
        amounts = _priced_slice(row, [13, 14, 15, 16], multiplier)
        status = _status_word(row)
        if _ITEM_RE.match(code):
            if not section_open:
                _open("Furniture")
            if status and not _has_amount(amounts):
                desc = f"{desc}, {status}" if desc else status
                out.append(_wide([code, desc, "", "", "", ""]))
                continue
            out.append(_wide([code, desc, *amounts]))
            continue
        if _has_amount(amounts):
            if not section_open:
                _open("Furniture")
            label = note_only
            add_bit = lamb_text(_cell_str(_at(row, 7)), multiplier)
            if add_bit and add_bit.casefold() not in (label or "").casefold():
                label = f"{label}: {add_bit}" if label else add_bit
            # Identical percents in every finished column are one note.
            # Empty price cells would print as a dash in each wood column.
            percents = [c for c in amounts if c.endswith("%")]
            if percents and len(percents) == len([c for c in amounts if c]) and len(set(percents)) == 1:
                base = (label or "Add").rstrip(" -—,")
                pct = percents[0]
                if pct.casefold() not in base.casefold():
                    phrase = f"{base}, add {pct}"
                else:
                    phrase = base
                out.append(_prose(phrase))
                continue
            out.append(_wide(["", label, *amounts]))
            continue
        if note_only and not code and len(note_only) > 8:
            if not section_open:
                _open("Furniture")
            out.append(_wide(["", note_only, "", "", "", ""]))
    return out


def process_lamb_workbook(path: Path, *, multiplier: float) -> list[ProcessedRow]:
    rows = _load_wholesale_rows(path)
    effective = _confirmed_effective_date(rows)
    if effective is None:
        raise ValueError(
            "Wholesale sheet is not a dated wholesale price list; retail tabs are not used"
        )

    # Split the sheet on its own section markers. Retail tabs are never opened.
    indexes = {
        "options": None,
        "custom": None,
        "quick": None,
        "seating": None,
        "catalog": None,
    }
    for i, row in enumerate(rows):
        c0 = _cell_str(_at(row, 0))
        c1 = _cell_str(_at(row, 1))
        blob = f"{c0} {c1}".casefold()
        if indexes["options"] is None and c0.casefold() == "furniture options":
            indexes["options"] = i
        elif indexes["custom"] is None and "customization spreadsheet" in blob:
            indexes["custom"] = i
        elif indexes["quick"] is None and c0.casefold().startswith("quick ship"):
            indexes["quick"] = i
        elif indexes["seating"] is None and c0.casefold() == "seating":
            indexes["seating"] = i
        elif indexes["catalog"] is None and _is_wood_header_pair(row):
            indexes["catalog"] = i

    out: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [_doc_title(effective)])]

    opt_at = indexes["options"] if indexes["options"] is not None else 0
    for row in rows[:opt_at]:
        if _drop_row(row):
            continue
        if _WHOLESALE_TITLE_RE.search(_joined(row)) or _EFFECTIVE_RE.search(_joined(row)):
            continue
        text = lamb_text(_cell_str(_at(row, 0)), multiplier)
        if text and len(text) > 40:
            out.append(_prose(text))

    def _span(start_key: str, end_keys: tuple[str, ...]) -> list[list]:
        start = indexes[start_key]
        if start is None:
            return []
        ends = [indexes[k] for k in end_keys if indexes[k] is not None and indexes[k] > start]
        end = min(ends) if ends else len(rows)
        return rows[start:end]

    if indexes["options"] is not None:
        opt_rows, opt_notes = _process_options(
            _span("options", ("custom", "quick", "seating", "catalog")),
            multiplier,
        )
        for note in opt_notes:
            if note not in {c for pr in out for c in pr.cells}:
                out.append(_prose(note))
        out.extend(opt_rows)

    out.extend(
        _process_custom(_span("custom", ("quick", "seating", "catalog")), multiplier)
    )

    quick_rows = _span("quick", ("seating", "catalog"))
    # Section blurb is the quick-ship line itself; items follow the header row.
    out.extend(_process_quick(quick_rows, multiplier))

    out.extend(_process_seating(_span("seating", ("catalog",)), multiplier))

    if indexes["catalog"] is not None:
        header_row = rows[indexes["catalog"]]
        woods = [_wood_label(_at(header_row, j)) or "Wood" for j in (13, 14, 15, 16)]
        walnut = lamb_text(_cell_str(_at(header_row, 0)), multiplier)
        if walnut:
            out.append(_prose(walnut))
        out.extend(
            _process_catalog(rows[indexes["catalog"] + 1 :], multiplier, woods)
        )

    cleaned = collapse_blank_rows(out)
    bad = lamb_forbidden_text(cleaned)
    if bad:
        raise ValueError("Retail text has dealer-only wording: " + "; ".join(bad[:5]))
    return cleaned


# Local time is D:YYYYMMDDHHmmss±HH'mm', same width as the UTC form.
# Replacing only +00'00' left other timezones unfrozen.
_PDF_STAMP_RE = re.compile(rb"D:\d{14}[+-]\d{2}'\d{2}'")
_PDF_ID_RE = re.compile(rb"/ID\s*\[<([0-9A-Fa-f]+)><([0-9A-Fa-f]+)>\]")
_FROZEN_STAMP = b"D:20261209000000+00'00'"


def write_lamb_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = "Lamb Woodworking",
) -> int:
    """Build the retail PDF so a second machine matches these bytes.

    ReportLab's invariant mode stamps UTC (and ignores the local clock).
    The logo is drawn from a fixed path so its XObject name is not the
    repo's absolute path. freeze_lamb_pdf then pins the date and trailer ID.
    """
    from reportlab import rl_config

    import scripts.pdf_builder as pdf_builder

    output_path = Path(output_path)
    prev_logo = pdf_builder.LOGO_PATH
    prev_invariant = rl_config.invariant
    if pdf_builder.LOGO_PATH.is_file():
        _PINNED_LOGO_PATH.write_bytes(pdf_builder.LOGO_PATH.read_bytes())
        pdf_builder.LOGO_PATH = _PINNED_LOGO_PATH
    rl_config.invariant = 1
    try:
        pages = pdf_builder.build_retail_pdf_processed(
            rows,
            builder_name=builder_name,
            updated=updated,
            output_path=output_path,
            # Empty price cells stay blank. A dash placeholder is an em dash.
            empty_table_cells_as_dash=False,
        )
    finally:
        pdf_builder.LOGO_PATH = prev_logo
        rl_config.invariant = prev_invariant
    freeze_lamb_pdf(output_path)
    return pages


def freeze_lamb_pdf(path: Path) -> None:
    """Replace ReportLab's clock and trailer ID with a content hash.

    Any timezone offset is rewritten to the same UTC stamp (same width, so
    the xref table stays valid). A second pass does not change the file.
    """
    raw = path.read_bytes()

    def _stamp(match: re.Match[bytes]) -> bytes:
        found = match.group(0)
        if len(found) != len(_FROZEN_STAMP):
            return found
        return _FROZEN_STAMP

    data = _PDF_STAMP_RE.sub(_stamp, raw)
    match = _PDF_ID_RE.search(data)
    if match is None:
        path.write_bytes(data)
        return
    width = len(match.group(1))
    zeros = b"0" * width
    blank = _PDF_ID_RE.sub(b"/ID [<" + zeros + b"><" + zeros + b">]", data, count=1)
    digest = hashlib.md5(blank, usedforsecurity=False).hexdigest().encode()[:width]
    frozen = _PDF_ID_RE.sub(b"/ID [<" + digest + b"><" + digest + b">]", data, count=1)
    path.write_bytes(frozen)


def _unfinished_outside_product(text: str) -> bool:
    """True when unfinished survives after the wall-desk product phrase is removed."""
    rest = text.replace(_WALL_DESK_UNFINISHED, "")
    return re.search(r"\bunfinished\b", rest, re.I) is not None


def lamb_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for c in pr.cells:
            s = str(c)
            bad.extend(forbidden_phrases(s))
            if _BANNED_OUTPUT_RE.search(s):
                bad.append(s)
            if "companyartwork" in s.casefold():
                bad.append(s)
            if re.search(r"\b(?:unfinished price|finishing cost)\b", s, re.I):
                bad.append(s)
            elif _unfinished_outside_product(s):
                bad.append(s)
            if re.search(r"\badd\s+0\.\d+", s, re.I):
                bad.append(s)
    # Preserve order, drop duplicates.
    seen: set[str] = set()
    uniq: list[str] = []
    for item in bad:
        if item not in seen:
            seen.add(item)
            uniq.append(item)
    return uniq
