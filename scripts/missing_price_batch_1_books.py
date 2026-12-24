"""Missing-Price Batch 1 retail books.

Rebuilds Dutch Boy Poly, Ashery Oak, Black Horse Furniture, and
Brookside Home Furnishings from staged 2026 workbooks.

Retail is Decimal ceil(amount x 2.7) once, in whole dollars.
Percent adders stay percentages. Unfinished columns and notes
are omitted. Source workbooks stay outside git.
"""

from __future__ import annotations

import argparse
import re
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Iterable

import openpyxl

from scripts.builders_data import upsert_builder
from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows

MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-24"
PENDING_NOTE = "price pending vendor confirmation."
REPO_ROOT = Path(__file__).resolve().parent.parent
SOURCE_ROOT = Path("/cursor/stores/bot/missing-price-batch-1")

DUTCH_BOY_WORKBOOK = SOURCE_ROOT / "dutch-boy-poly" / "DBP_2026-2027_Pricelist_0926.xlsx"
ASHERY_WORKBOOK = SOURCE_ROOT / "ashery-oak" / "AO_2026_Pricelist_0826.xlsx"
BLACK_HORSE_WORKBOOK = SOURCE_ROOT / "black-horse-furniture" / "BHF_Pricelist_0726.xlsx"
BROOKSIDE_WORKBOOK = SOURCE_ROOT / "brookside-home-furnishings" / "BH_2026_Pricelist_0526.xlsx"
BROOKSIDE_URBAN_WORKBOOK = (
    SOURCE_ROOT / "brookside-home-furnishings" / "BHF_2026_Urban_Collection_Pricelist_0426.xlsx"
)

BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "dutch-boy",
        "name": "Dutch Boy Poly",
        "pdf": "sheets/Dutch_Boy_Poly.pdf",
        "title": "Dutch Boy Poly Retail Price List",
        "subtitle": "Effective September 1, 2026.",
        "price_list_date": "2026-09-01",
    },
    {
        "key": "ashery",
        "name": "Ashery Oak",
        "pdf": "sheets/Ashery_Oak.pdf",
        "title": "Ashery Oak Retail Price List",
        "subtitle": "Effective September 1, 2026.",
        "price_list_date": "2026-09-01",
    },
    {
        "key": "black-horse",
        "name": "Black Horse Furniture",
        "pdf": "sheets/Black_Horse_Furniture.pdf",
        "title": "Black Horse Furniture Retail Price List",
        "subtitle": "Effective July 1, 2026.",
        "price_list_date": "2026-07-01",
    },
    {
        "key": "brookside",
        "name": "Brookside Home Furnishings",
        "pdf": "sheets/Brookside_Home_Furnishings.pdf",
        "title": "Brookside Home Furnishings Retail Price List",
        "subtitle": "Effective June 1, 2026. Urban Collection effective April 1, 2026.",
        "price_list_date": "2026-06-01",
    },
)
_BUILDER_BY_KEY = {row["key"]: row for row in BUILDERS}

_DASH_CHARS = ("\u2010", "\u2011", "\u2012", "\u2013", "\u2014", "\u2015", "\u2212")
_FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealers?\b|\bcosts?\b|markup|multiplier|net\s*30|net\s+price|"
    r"discontinued|approx|call\s+for|contact\s+us|\bcontact\b|password|suggested|"
    r"unfinished|quick\s+ship|#n/a|#ref!|#value!",
    re.I,
)
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"wholesale|dealer|password|passcode|viztech|portal|furniture llc|"
    r"phone|fax|e-?mail|@|www\.|https?://|"
    r"fredericksburg|orrville|township road|ely road|"
    r"unfinished|\bunf\b|approx|quick\s*ship|markup|"
    r"call for|contact us|please contact|please call|fax for|"
    r"client portal|download tab|excel pricelist|"
    r"prices subject to change|"
    r"3-piece special|3 piece special|in-stock program|"
    r"for unfinished deduct|deduct \d+%|"
    r"\bsamples?\b|sample boards|"
    r"page \d+$"
    r")",
    re.I,
)
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)
_ERROR_RE = re.compile(r"^#(?:n/a|ref!|value!|div/0!|name\?|null!|num!)$", re.I)
_NA_RE = re.compile(r"^(?:n/?a|na|none)$", re.I)
_DISC_RE = re.compile(r"discontinu|discontiu", re.I)
_ID_HEADERS = {
    "part #",
    "unit #",
    "sku",
    "item#",
    "item #",
    "model #",
    "description",
    "size",
    "dimensions",
}
_BROOKSIDE_SKIP = {
    "controls",
    "cover",
    "notes",
    "customer letter",
    "index",
    "index_",
    "customer lett",
    "customizatio",
    "customization",
    "introduction",
    "furniture customization",
    "contact information",
    "markup",
}


def retail_ceil(amount: Decimal | int | float | str) -> int:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    return int((value * MULTIPLIER).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str) -> str:
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    priced = retail_ceil(abs(value))
    if value < 0:
        return f"-${priced:,}"
    return f"${priced:,}"


def format_percent(value: Decimal | int | float | str) -> str:
    number = Decimal(str(value))
    if abs(number) <= 1:
        number *= Decimal("100")
    if number == number.to_integral_value():
        text = str(int(number))
    else:
        text = format(number.normalize(), "f").rstrip("0").rstrip(".")
    return f"{text}%"


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r", " ").replace("\n", " ").replace("\xa0", " ")
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", ", ")
    text = text.replace("”", '"').replace("“", '"').replace("’", "'").replace("‘", "'")
    text = text.replace("½", " 1/2").replace("¼", " 1/4").replace("¾", " 3/4")
    text = re.sub(r"[.…·]{2,}", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" .")
    return text


def _header_label(value: Any) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    return text.rstrip(" ,;:")


def _is_number(value: Any) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float, Decimal)):
        return True
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text or _ERROR_RE.match(text):
        return False
    try:
        Decimal(text)
        return True
    except Exception:
        return False


def _as_decimal(value: Any) -> Decimal | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip()
    if not text or _ERROR_RE.match(text) or _NA_RE.match(text):
        return None
    text = text.replace(",", "").replace("$", "")
    try:
        return Decimal(text)
    except Exception:
        return None


_SIZE_RE = re.compile(r"^\d+(?:\s*[xX]\s*|\s+)\d+")
_OPTION_LABELS = {
    "paint",
    "distressing",
    "fabric seat",
    "leather seat",
    "memory swivel",
    "paint & glaze",
    "stain and glaze",
    "protective footrail",
}


def _looks_like_sku(value: Any) -> bool:
    text = _clean_text(value)
    if not text or len(text) > 24:
        return False
    if text.casefold() in _ID_HEADERS or text.casefold() in _OPTION_LABELS:
        return False
    if text in {"0", "0.0"}:
        return False
    if _SIZE_RE.match(text):
        return False
    return any(ch.isdigit() for ch in text) or bool(re.match(r"^[A-Z]{2,}[A-Z0-9./-]*$", text, re.I))


def _skip_note(text: str) -> bool:
    if not text:
        return True
    if _SKIP_NOTE_RE.search(text) or _FORBIDDEN_RE.search(text):
        return True
    if _PHONE_RE.search(text) or _EMAIL_RE.search(text):
        return True
    return False


def _convert_money_in_text(text: str) -> str:
    def money(match: re.Match[str]) -> str:
        return format_retail(Decimal(match.group(1).replace(",", "")))

    text = re.sub(r"\$\s*([\d,]+(?:\.\d+)?)", money, text)
    text = re.sub(
        r"\bAdd\s+(\d+(?:\.\d+)?)(?!\s*%)\b",
        lambda m: f"Add {format_retail(Decimal(m.group(1)))}",
        text,
        flags=re.I,
    )
    return text.replace(".00", "")


def _price_cell(value: Any, *, zero_as_blank: bool = True) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, str):
        text = _clean_text(value)
        if not text or _ERROR_RE.match(text) or _NA_RE.match(text) or _DISC_RE.search(text):
            return ""
        if text.casefold() in {"n/c", "nc", "no charge", "no upcharge"}:
            return "N/C"
        if text.endswith("%") or text.casefold().startswith("add ") and "%" in text:
            pct = re.search(r"(\d+(?:\.\d+)?)\s*%", text)
            if pct:
                return f"{pct.group(1)}%"
        money = re.search(r"\$?\s*(\d+(?:\.\d+)?)", text)
        if money and ("$" in text or "less" in text.casefold() or re.fullmatch(r"\d+(?:\.\d+)?", text)):
            amount = Decimal(money.group(1))
            retail = format_retail(amount)
            if "less" in text.casefold():
                return f"{retail} less"
            return retail
        number = _as_decimal(text)
        if number is None:
            return ""
        value = number
    number = _as_decimal(value)
    if number is None:
        return ""
    if number == 0:
        return "" if zero_as_blank else "N/C"
    if Decimal("0") < abs(number) < 1:
        return format_percent(number)
    return format_retail(number)


def _blank_row_outliers(prices: list[str], label: str) -> tuple[list[str], list[str]]:
    values: list[Decimal | None] = []
    for cell in prices:
        if isinstance(cell, str) and cell.startswith("$"):
            values.append(Decimal(cell[1:].replace(",", "")))
        else:
            values.append(None)
    pending: list[str] = []
    out = list(prices)
    for idx, value in enumerate(values):
        if value is None:
            continue
        neighbors = [other for j, other in enumerate(values) if j != idx and other is not None]
        if not neighbors:
            continue
        if all(value > 3 * n or n > 3 * value for n in neighbors):
            out[idx] = ""
            pending.append(f"{label}: {PENDING_NOTE}")
    return out, pending


def forbidden_text(rows: Iterable[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for row in rows:
        for cell in row.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if _PHONE_RE.search(text) or _EMAIL_RE.search(text):
                bad.append(text)
            if re.search(r"\$[\d,]+\.\d{2}", text) or ".00" in text:
                bad.append(text)
    return bad


def _title_rows(spec: dict[str, str]) -> list[ProcessedRow]:
    return [
        ProcessedRow(RowKind.TITLE, [spec["title"]]),
        ProcessedRow(RowKind.PROSE, [spec["subtitle"]]),
    ]


def pdf_build_options(title: str) -> dict[str, Any]:
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": title,
        "invariant": True,
        "all_landscape": True,
        "compact_first_page": True,
        "size_by_longest_line": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
        "percent_cells_are_values": True,
    }


def write_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    builder_name: str,
    title: str,
    updated: str = UPDATED,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(title),
    )


def _sheet_matrix(ws) -> list[list[Any]]:
    last_row = 1
    last_col = 1
    rows: list[list[Any]] = []
    for r in range(1, ws.max_row + 1):
        values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        rows.append(values)
        if any(v not in (None, "") for v in values):
            last_row = r
            for c, v in enumerate(values, start=1):
                if v not in (None, ""):
                    last_col = max(last_col, c)
    trimmed = [row[:last_col] for row in rows[:last_row]]
    return trimmed


def _cell(row: list[Any], col_1based: int) -> Any:
    idx = col_1based - 1
    if idx < 0 or idx >= len(row):
        return None
    return row[idx]


# --- Dutch Boy Poly ---------------------------------------------------------

_DBP_GROUPS = (
    (2, 3, (4, 5, 6)),
    (8, 9, (10, 11, 12)),
    (14, 15, (16, 17, 18)),
    (20, 21, (22, 23, 24)),
)
_DBP_HEADERS = ["SKU", "Item", "Black Frame", "Standard Frame", "ALL WG Frame"]


def parse_dutch_boy_workbook(path: Path = DUTCH_BOY_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb["Wholesale Price List"]
        spec = _BUILDER_BY_KEY["dutch-boy"]
        rows = _title_rows(spec)
        rows.append(
            ProcessedRow(
                RowKind.PROSE,
                ["Black Frame, Standard Frame, and ALL WG Frame prices are finished retail."],
            )
        )
        matrix = _sheet_matrix(ws)
        for sku_c, name_c, price_cols in _DBP_GROUPS:
            table_open = False
            pending_notes: list[str] = []
            current_section = ""
            for raw in matrix:
                sku = _clean_text(_cell(raw, sku_c))
                name = _clean_text(_cell(raw, name_c))
                prices_raw = [_cell(raw, c) for c in price_cols]
                has_price = any(_is_number(p) for p in prices_raw)
                if sku.casefold() == "sku" or "price sheet" in sku.casefold():
                    continue
                if sku and not has_price and not name:
                    current_section = sku
                    rows.append(ProcessedRow(RowKind.SECTION, [sku]))
                    table_open = False
                    continue
                if not sku and name and not has_price:
                    if not _skip_note(name):
                        rows.append(ProcessedRow(RowKind.PROSE, [name]))
                    continue
                if sku and not has_price:
                    # Subsection labels such as Glider Chairs sit in the SKU column.
                    rows.append(ProcessedRow(RowKind.SUBHEAD, [sku]))
                    table_open = False
                    continue
                if not sku or not has_price:
                    continue
                if not table_open:
                    rows.append(ProcessedRow(RowKind.WIDE, list(_DBP_HEADERS)))
                    table_open = True
                prices = [_price_cell(p) for p in prices_raw]
                label = f"{sku} {name}".strip()
                prices, pending = _blank_row_outliers(prices, label)
                rows.append(ProcessedRow(RowKind.WIDE, [sku, name, *prices]))
                pending_notes.extend(pending)
            for note in pending_notes:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            _ = current_section
    finally:
        wb.close()
    rows = collapse_blank_rows(rows)
    bad = forbidden_text(rows)
    if bad:
        raise ValueError("Dutch Boy retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return rows


# --- Ashery Oak -------------------------------------------------------------

_ASHERY_HEADERS = [
    "Model",
    "Description",
    "Size",
    "Regular: Oak, Rustic Cherry, Sap Cherry, Brown Maple",
]


def parse_ashery_workbook(path: Path = ASHERY_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        spec = _BUILDER_BY_KEY["ashery"]
        rows = _title_rows(spec)
        rows.append(
            ProcessedRow(
                RowKind.PROSE,
                [
                    "Regular prices cover Oak, Rustic Cherry, Sap Cherry, and Brown Maple. "
                    "Wood species add-ons are listed after the item tables."
                ],
            )
        )
        products = wb["Products"]
        table_open = False
        for r in range(1, products.max_row + 1):
            a = products.cell(r, 1).value
            b = products.cell(r, 2).value
            c = products.cell(r, 3).value
            d = products.cell(r, 4).value
            label = _clean_text(a)
            desc = _clean_text(b)
            if not label and not desc:
                continue
            if label.casefold().startswith("client portal") or "password" in label.casefold():
                break
            if label.casefold() in {"model #", "model"}:
                table_open = False
                continue
            price = _as_decimal(d)
            if price is not None and desc:
                if not table_open:
                    rows.append(ProcessedRow(RowKind.WIDE, list(_ASHERY_HEADERS)))
                    table_open = True
                rows.append(
                    ProcessedRow(
                        RowKind.WIDE,
                        [label, desc, _clean_text(c), format_retail(price)],
                    )
                )
                continue
            if price is not None and label:
                rows.append(ProcessedRow(RowKind.PROSE, [f"{label}: {format_retail(price)}."]))
                table_open = False
                continue
            note = _convert_money_in_text(label)
            extra = _clean_text(d) if isinstance(d, str) else ""
            if extra and extra not in note:
                note = f"{note} {_convert_money_in_text(extra)}".strip()
            if _skip_note(note):
                continue
            if label.isupper() or label.endswith("COLLECTION") or label.endswith("BOOKCASES"):
                rows.append(ProcessedRow(RowKind.SECTION, [note]))
            else:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            table_open = False

        rows.append(ProcessedRow(RowKind.SECTION, ["Wood Species and Options"]))
        options = wb["Options&Portal"]
        rows.append(ProcessedRow(RowKind.WIDE, ["Option", "Add"]))
        for r in range(1, options.max_row + 1):
            label = _clean_text(options.cell(r, 1).value)
            raw = options.cell(r, 4).value
            if not label or _skip_note(label):
                continue
            if label.casefold() in {"wood species pricing", "options", "options to customize bookcases"}:
                rows.append(ProcessedRow(RowKind.SUBHEAD, [label]))
                rows.append(ProcessedRow(RowKind.WIDE, ["Option", "Add"]))
                continue
            if raw in (None, "", "ADD"):
                rows.append(ProcessedRow(RowKind.PROSE, [_convert_money_in_text(label)]))
                continue
            if isinstance(raw, str):
                cell = _convert_money_in_text(_clean_text(raw))
                if cell in {"0", "$0"}:
                    cell = "N/C"
            else:
                number = _as_decimal(raw)
                if number == 0:
                    cell = "N/C"
                else:
                    cell = _price_cell(raw, zero_as_blank=False)
            rows.append(ProcessedRow(RowKind.WIDE, [label, cell]))
    finally:
        wb.close()
    rows = collapse_blank_rows(rows)
    bad = forbidden_text(rows)
    if bad:
        raise ValueError("Ashery Oak retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return rows


# --- Black Horse Furniture --------------------------------------------------

_BH_COLLECTIONS = (
    "Brantbury",
    "Stillmore",
    "Krofton",
    "Krowndale",
    "Kolson",
    "Arnelle",
    "Myles",
    "Codeena",
    "Moraine",
    "Baltic",
    "Alani",
    "Nora",
)


def parse_black_horse_workbook(path: Path = BLACK_HORSE_WORKBOOK) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        spec = _BUILDER_BY_KEY["black-horse"]
        rows = _title_rows(spec)
        info = wb["Information"]
        stains: list[str] = []
        capture = False
        for r in range(1, info.max_row + 1):
            label = _clean_text(info.cell(r, 1).value)
            if label.casefold() == "stain options":
                capture = True
                continue
            if capture:
                if not label or label.casefold().startswith("portal"):
                    break
                if not label.casefold().startswith("many more"):
                    stains.append(label)
        if stains:
            rows.append(
                ProcessedRow(
                    RowKind.PROSE,
                    ["Stain options include " + ", ".join(stains) + ", and others."],
                )
            )
        for name in _BH_COLLECTIONS:
            ws = wb[name]
            rows.append(ProcessedRow(RowKind.SECTION, [name]))
            headers: list[str] | None = None
            pending_notes: list[str] = []
            covered: list[str] = []
            for r in range(1, ws.max_row + 1):
                values = [ws.cell(r, c).value for c in range(1, 8)]
                texts = [_clean_text(v) for v in values]
                a = texts[0]
                if not any(texts):
                    continue
                if a.casefold() in {"item#", "item #"}:
                    wood_headers = [_header_label(texts[i]) for i in range(3, 6) if texts[i]]
                    headers = ["Item", "Description", "Dimensions", *wood_headers]
                    rows.append(ProcessedRow(RowKind.WIDE, headers))
                    covered = []
                    continue
                prices_raw = values[3:6]
                if a and any(_is_number(p) and (_as_decimal(p) or 0) > 1 for p in prices_raw) and headers:
                    prices = [_price_cell(p) if _is_number(p) else "" for p in prices_raw]
                    prices = prices[: max(0, len(headers) - 3)]
                    while len(prices) < len(headers) - 3:
                        prices.append("")
                    label = f"{a} {texts[1]}".strip()
                    prices, pending = _blank_row_outliers(prices, label)
                    rows.append(ProcessedRow(RowKind.WIDE, [a, texts[1], texts[2], *prices]))
                    pending_notes.extend(pending)
                    covered.append(a)
                    continue
                note = a or texts[1]
                if not note or _skip_note(note) or "llc" in note.casefold() or "furniture llc" in note.casefold():
                    continue
                if note.casefold() in {"finished pricing", "options", "bookcase option"}:
                    if note.casefold() != "finished pricing":
                        rows.append(ProcessedRow(RowKind.SUBHEAD, [note]))
                    continue
                amount = None
                amount_text = ""
                for cell in values[1:]:
                    if cell in (None, ""):
                        continue
                    if _is_number(cell) or (
                        isinstance(cell, str)
                        and (
                            "$" in cell
                            or "%" in cell
                            or "less" in cell.casefold()
                            or "upcharge" in cell.casefold()
                        )
                    ):
                        amount = cell
                        if isinstance(cell, str) and "upcharge" in cell.casefold():
                            amount_text = "N/C"
                        else:
                            amount_text = _price_cell(cell, zero_as_blank=False)
                        break
                extra_bits = [
                    t
                    for t in texts[1:]
                    if t
                    and t != amount_text
                    and "fax" not in t.casefold()
                    and "$" not in t
                    and "less" not in t.casefold()
                    and not _skip_note(t)
                    and not _is_number(t)
                ]
                scope = ", ".join(covered) if covered else name
                if amount_text:
                    line = f"{name} {note} ({scope}): {amount_text}."
                    if extra_bits:
                        line = f"{name} {note} ({scope}): {amount_text}. {' '.join(extra_bits)}"
                    rows.append(ProcessedRow(RowKind.PROSE, [line]))
                else:
                    extra = f" {' '.join(extra_bits)}" if extra_bits else ""
                    rows.append(ProcessedRow(RowKind.PROSE, [f"{name}: {note}{extra}"]))
            for note in pending_notes:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
    finally:
        wb.close()
    rows = collapse_blank_rows(rows)
    bad = forbidden_text(rows)
    if bad:
        raise ValueError("Black Horse retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return rows


# --- Brookside --------------------------------------------------------------

def _is_unf_header(text: str) -> bool:
    folded = text.casefold()
    return "unfinished" in folded or folded in {"unf", "unf."} or "unfinished deduct" in folded


def _header_starts(row: list[Any]) -> list[int]:
    starts: list[int] = []
    texts = [_clean_text(v).casefold() for v in row]
    for idx, text in enumerate(texts):
        if text in {"part #", "unit #", "sku", "item#", "item #", "size"}:
            starts.append(idx)
        elif text == "description" and not any(
            _clean_text(row[j]).casefold() in {"part #", "unit #", "size", "sku", "item#", "item #"}
            for j in range(idx)
        ):
            starts.append(idx)
    # Size followed immediately by Part # is one table.
    filtered: list[int] = []
    for start in starts:
        if (
            filtered
            and texts[start] == "part #"
            and texts[filtered[-1]] == "size"
            and start - filtered[-1] <= 2
        ):
            continue
        filtered.append(start)
    return filtered


def _is_header_row(row: list[Any]) -> bool:
    texts = [_clean_text(v).casefold() for v in row]
    if any(t in {"part #", "unit #"} for t in texts):
        return True
    if texts and texts[0] == "description" and any(t and t not in _ID_HEADERS for t in texts[1:8]):
        return True
    return False


def _table_skus(matrix: list[list[Any]], start_row: int, start_col: int, end_col: int) -> set[str]:
    skus: set[str] = set()
    header = matrix[start_row - 1] if start_row else []
    sku_cols = [
        c
        for c in range(start_col, end_col)
        if _clean_text(header[c] if c < len(header) else None).casefold()
        in {"part #", "unit #", "sku", "item#", "item #"}
    ]
    scan_cols = sku_cols or list(range(start_col, end_col))
    for raw in matrix[start_row : start_row + 16]:
        for c in scan_cols:
            text = _clean_text(raw[c] if c < len(raw) else None)
            if _looks_like_sku(text):
                skus.add(text)
                break
            if text and (_SIZE_RE.match(text) or text.casefold() in {"part #"}):
                desc = ""
                for d in range(c + 1, min(end_col, len(raw))):
                    desc = _clean_text(raw[d])
                    if desc and not _is_number(raw[d]):
                        break
                    desc = ""
                skus.add(f"{text}|{desc}")
                break
    return skus


def _keep_tables(
    matrix: list[list[Any]], header_idx: int, starts: list[int]
) -> list[tuple[int, int]]:
    width = max(len(r) for r in matrix)
    header = matrix[header_idx]
    spans: list[tuple[int, int]] = []
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else width
        for c in range(start, end):
            header_text = _clean_text(header[c] if c < len(header) else None)
            if _is_unf_header(header_text):
                end = c
                break
        spans.append((start, end))
    if not spans:
        return []
    kept = [spans[0]]
    seen = _table_skus(matrix, header_idx + 1, spans[0][0], spans[0][1])
    for span in spans[1:]:
        skus = _table_skus(matrix, header_idx + 1, span[0], span[1])
        if skus and seen and (skus & seen):
            continue
        kept.append(span)
        seen |= skus
    return kept


def _column_roles(
    header: list[Any],
    span: tuple[int, int],
    sample_rows: list[list[Any]],
) -> tuple[list[int], list[int], list[str]]:
    start, end = span
    id_cols: list[int] = []
    price_cols: list[int] = []
    labels: list[str] = []
    for c in range(start, end):
        header_text = _header_label(header[c] if c < len(header) else None)
        folded = header_text.casefold()
        if _is_unf_header(header_text):
            continue
        sample_vals = [row[c] if c < len(row) else None for row in sample_rows]
        numeric_hits = sum(1 for v in sample_vals if _is_number(v) and (_as_decimal(v) or 0) > 1)
        deduct_hits = sum(
            1
            for v in sample_vals
            if _as_decimal(v) in {Decimal("0.08"), Decimal("0.15"), Decimal("30"), Decimal("15")}
        )
        text_hits = sum(
            1
            for v in sample_vals
            if _clean_text(v) and not _is_number(v) and not _ERROR_RE.match(_clean_text(v))
        )
        if not header_text and deduct_hits and numeric_hits == 0:
            continue
        if not header_text and deduct_hits >= 2 and all(
            (_as_decimal(v) or 0) <= 30 for v in sample_vals if _is_number(v)
        ):
            continue
        if folded in _ID_HEADERS or (not header_text and text_hits and not numeric_hits):
            id_cols.append(c)
            labels.append(header_text or ("Size" if not id_cols else "Description"))
            continue
        if header_text or numeric_hits:
            # Skip empty spacer columns and leftover markup factors.
            if not header_text and numeric_hits == 0:
                continue
            if not header_text and text_hits and numeric_hits == 0:
                id_cols.append(c)
                labels.append("Description")
                continue
            markup_hits = sum(
                1
                for v in sample_vals
                if _as_decimal(v) is not None and Decimal("1") <= (_as_decimal(v) or 0) <= Decimal("1.5")
            )
            if not header_text and markup_hits and numeric_hits == markup_hits:
                continue
            price_cols.append(c)
            labels.append(header_text or "Price")
    # If description header is missing but a text column exists, keep it.
    return id_cols, price_cols, labels


def _row_has_disc(raw: list[Any], cols: Iterable[int]) -> bool:
    for c in cols:
        text = _clean_text(raw[c] if c < len(raw) else None)
        if _DISC_RE.search(text):
            return True
    return False


def parse_brookside_sheet(ws, section_prefix: str = "") -> list[ProcessedRow]:
    matrix = _sheet_matrix(ws)
    rows: list[ProcessedRow] = []
    title = _clean_text(ws.title)
    if section_prefix:
        title = f"{section_prefix}{title}".strip()
    rows.append(ProcessedRow(RowKind.SECTION, [title]))

    header_idx: int | None = None
    tables: list[tuple[list[int], list[int], list[str]]] = []
    pending_notes: list[str] = []
    covered: list[str] = []
    last_item = title
    skip_rest = False

    def open_tables(idx: int) -> None:
        nonlocal header_idx, tables, covered
        header_idx = idx
        starts = _header_starts(matrix[idx])
        spans = _keep_tables(matrix, idx, starts)
        sample = matrix[idx + 1 : idx + 10]
        tables = []
        for span in spans:
            id_cols, price_cols, labels = _column_roles(matrix[idx], span, sample)
            if not price_cols:
                continue
            # Rebuild labels in column order, keeping group names such as Bottom Doors.
            group_row: list[Any] = []
            for look in range(idx + 1, min(idx + 10, len(matrix))):
                texts_look = [_header_label(v) for v in matrix[look][span[0] : span[1]]]
                if any(t.casefold() in {"bottom doors", "top doors"} for t in texts_look):
                    group_row = matrix[look]
                    break
            group_labels: dict[int, str] = {}
            current_group = ""
            for c in range(span[0], span[1]):
                group_text = _header_label(group_row[c] if c < len(group_row) else None)
                if group_text and not _is_number(group_row[c] if c < len(group_row) else None):
                    current_group = group_text
                if c in price_cols and current_group:
                    group_labels[c] = current_group
            ordered_cols = sorted(id_cols + price_cols)
            ordered_labels = []
            for c in ordered_cols:
                header_text = _header_label(matrix[idx][c] if c < len(matrix[idx]) else None)
                if c in price_cols:
                    wood = header_text or "Price"
                    group = group_labels.get(c, "")
                    ordered_labels.append(f"{group} {wood}".strip() if group else wood)
                else:
                    ordered_labels.append(header_text or "Item")
            wood_labels = [lab for c, lab in zip(ordered_cols, ordered_labels) if c in price_cols]
            if (
                len(wood_labels) >= 6
                and len(wood_labels) % 2 == 0
                and wood_labels[: len(wood_labels) // 2] == wood_labels[len(wood_labels) // 2 :]
                and not any(lab.startswith("Bottom ") or lab.startswith("Top ") for lab in wood_labels)
            ):
                half = len(wood_labels) // 2
                rebuilt = []
                price_i = 0
                for c, lab in zip(ordered_cols, ordered_labels):
                    if c in price_cols:
                        prefix = "Bottom Doors" if price_i < half else "Top Doors"
                        rebuilt.append(f"{prefix} {lab}")
                        price_i += 1
                    else:
                        rebuilt.append(lab)
                ordered_labels = rebuilt
            tables.append((id_cols, price_cols, ordered_labels))
            rows.append(ProcessedRow(RowKind.WIDE, ordered_labels))
        covered = []

    r = 0
    while r < len(matrix):
        if skip_rest:
            break
        raw = matrix[r]
        texts = [_clean_text(v) for v in raw]
        joined = " ".join(t for t in texts if t).casefold()
        if "display kiosk" in joined or joined.startswith("kiosk includes"):
            tables = []
            skip_rest = True
            r += 1
            continue
        if _is_header_row(raw):
            open_tables(r)
            r += 1
            continue
        if not tables:
            note = " ".join(t for t in texts[:8] if t)
            note = _convert_money_in_text(note)
            if (
                note
                and not _skip_note(note)
                and note not in {"0", "0.0"}
                and "june 1, 2026" not in note.casefold()
                and "apr 1, 2026" not in note.casefold()
            ):
                if note.casefold() not in {title.casefold(), "dining room set", "bedroom suite"}:
                    rows.append(ProcessedRow(RowKind.PROSE, [note]))
            r += 1
            continue

        emitted = False
        for id_cols, price_cols, labels in tables:
            cols = id_cols + price_cols
            if _row_has_disc(raw, cols):
                emitted = True
                continue
            id_vals = []
            for c in id_cols:
                cell = raw[c] if c < len(raw) else None
                text = _clean_text(cell)
                if text in {"0", "0.0"}:
                    text = ""
                id_vals.append(text)
            prices_raw = [raw[c] if c < len(raw) else None for c in price_cols]
            price_hits = sum(1 for p in prices_raw if _is_number(p) and (_as_decimal(p) or 0) > 1)
            sku_val = next((v for v in id_vals if _looks_like_sku(v)), "")
            desc_vals = [v for v in id_vals if v and v != sku_val]
            has_sku = bool(sku_val)
            has_desc = bool(desc_vals) or (bool(id_vals) and not has_sku and any(id_vals))
            option_label = (id_vals[0] if id_vals else "").casefold() in _OPTION_LABELS or (
                not desc_vals and price_hits == 1 and not has_sku
            )
            # Item rows carry a SKU plus description, or a description with wood prices.
            # A lone option amount stays prose so notes never sit in price cells.
            has_price = (not option_label) and (
                (has_sku and bool(desc_vals) and price_hits >= 1)
                or (has_sku and price_hits >= 2)
                or (has_desc and price_hits >= 2)
                or (has_desc and price_hits >= 1 and len(price_cols) == 1)
            )
            if has_price and not any("display" in v.casefold() or "sample" in v.casefold() for v in id_vals):
                prices = [_price_cell(p) for p in prices_raw]
                label = " ".join(v for v in id_vals if v) or title
                prices, pending = _blank_row_outliers(prices, label)
                # Rebuild in header order.
                id_iter = iter(id_vals)
                price_iter = iter(prices)
                out: list[str] = []
                for c in sorted(id_cols + price_cols):
                    if c in price_cols:
                        out.append(next(price_iter))
                    else:
                        out.append(next(id_iter))
                rows.append(ProcessedRow(RowKind.WIDE, out))
                pending_notes.extend(pending)
                token = sku_val or (desc_vals[0] if desc_vals else label)
                if token and token not in covered:
                    covered.append(token)
                if label:
                    last_item = label
                emitted = True
        if not emitted:
            # Option or note on the left side of the sheet.
            left = []
            amount = None
            limit = tables[0][0][-1] + 1 if tables[0][0] else 8
            scan_end = max((max(t[0] + t[1]) for t in tables), default=8) + 1
            for c, cell in enumerate(raw[:scan_end]):
                text = _clean_text(cell)
                if _is_number(cell) and (_as_decimal(cell) or 0) > 1:
                    if amount is None:
                        amount = cell
                    continue
                if text and not _ERROR_RE.match(text):
                    left.append(text)
            note = _convert_money_in_text(" ".join(left))
            if (
                note
                and not _skip_note(note)
                and "display" not in note.casefold()
                and "sample" not in note.casefold()
                and "kiosk" not in note.casefold()
                and "for chris" not in note.casefold()
                and note not in {"0", "0.0"}
            ):
                scope = ", ".join(covered[-6:]) if covered else last_item
                if amount is not None:
                    rows.append(
                        ProcessedRow(
                            RowKind.PROSE,
                            [f"{title} {note} ({scope}): {_price_cell(amount)}."],
                        )
                    )
                else:
                    if covered:
                        rows.append(ProcessedRow(RowKind.PROSE, [f"{note} ({scope})."]))
                    else:
                        rows.append(ProcessedRow(RowKind.PROSE, [note]))
        r += 1

    for note in pending_notes:
        rows.append(ProcessedRow(RowKind.PROSE, [note]))
    return rows


def parse_brookside_workbooks(
    main_path: Path = BROOKSIDE_WORKBOOK,
    urban_path: Path = BROOKSIDE_URBAN_WORKBOOK,
) -> list[ProcessedRow]:
    spec = _BUILDER_BY_KEY["brookside"]
    rows = _title_rows(spec)
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            ["Finished prices. Wood and fabric headers repeat with each table."],
        )
    )
    main = openpyxl.load_workbook(main_path, data_only=True)
    try:
        for name in main.sheetnames:
            ws = main[name]
            if ws.sheet_state != "visible":
                continue
            if name.strip().casefold() in _BROOKSIDE_SKIP or name.strip().casefold() == "index":
                continue
            rows.extend(parse_brookside_sheet(ws))
    finally:
        main.close()

    urban = openpyxl.load_workbook(urban_path, data_only=True)
    try:
        rows.append(ProcessedRow(RowKind.SECTION, ["Urban Collection"]))
        rows.append(ProcessedRow(RowKind.PROSE, ["Urban Collection effective April 1, 2026."]))
        for name in urban.sheetnames:
            ws = urban[name]
            if ws.sheet_state != "visible":
                continue
            key = name.strip().casefold()
            if key in _BROOKSIDE_SKIP or key == "index":
                continue
            rows.extend(parse_brookside_sheet(ws, section_prefix="Urban "))
    finally:
        urban.close()

    rows = collapse_blank_rows(rows)
    bad = forbidden_text(rows)
    if bad:
        raise ValueError("Brookside retail rows contain forbidden wording: " + "; ".join(bad[:12]))
    return rows


PARSERS = {
    "dutch-boy": parse_dutch_boy_workbook,
    "ashery": parse_ashery_workbook,
    "black-horse": parse_black_horse_workbook,
    "brookside": parse_brookside_workbooks,
}


def default_sources(key: str) -> list[Path]:
    if key == "dutch-boy":
        return [DUTCH_BOY_WORKBOOK]
    if key == "ashery":
        return [ASHERY_WORKBOOK]
    if key == "black-horse":
        return [BLACK_HORSE_WORKBOOK]
    if key == "brookside":
        return [BROOKSIDE_WORKBOOK, BROOKSIDE_URBAN_WORKBOOK]
    raise KeyError(key)


def parse_builder(key: str) -> list[ProcessedRow]:
    sources = default_sources(key)
    if key == "brookside":
        return parse_brookside_workbooks(*sources)
    return PARSERS[key](sources[0])


def build_one(key: str, *, updated: str = UPDATED) -> tuple[int, int]:
    spec = _BUILDER_BY_KEY[key]
    rows = parse_builder(key)
    output = REPO_ROOT / spec["pdf"]
    pages = write_retail_pdf(
        rows,
        output,
        builder_name=spec["name"],
        title=spec["title"],
        updated=updated,
    )
    upsert_builder(
        spec["name"],
        spec["pdf"],
        updated,
        price_list_date=spec["price_list_date"],
    )
    priced = sum(
        1
        for row in rows
        if row.kind == RowKind.WIDE and any(str(c).startswith("$") for c in row.cells)
    )
    return pages, priced


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--builder", choices=[row["key"] for row in BUILDERS])
    parser.add_argument("--updated", default=UPDATED)
    args = parser.parse_args(argv)
    keys = [args.builder] if args.builder else [row["key"] for row in BUILDERS]
    for key in keys:
        pages, priced = build_one(key, updated=args.updated)
        print(f"{key}: pages={pages} priced_rows={priced}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
