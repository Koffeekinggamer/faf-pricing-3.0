"""Sara Allen Furniture pricelist → retail rows (×2.7, whole dollars).

The visible Pricelist sheet supplies labels, item order, and dimensions.
Price cells there are formulas (Master × Markup!B1). Markup is 1, so a
cached value and the hidden Master price are the same wholesale figure.
Retail is Decimal ceil(wholesale × 2.7), applied once.

The hidden Cover sheet (address, phone, fax, email), hidden columns L and M,
and hidden rows are never printed. One-price rows merged across the wood
columns show that price once, under Oak, with an "Any wood" note.
"""

from __future__ import annotations

import re
from decimal import Decimal, ROUND_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string

from scripts.dealer_book import ProcessedRow, RowKind

BUILDER = "Sara Allen Furniture"
MULTIPLIER = 2.7
PRICE_LIST_DATE = "2027-01-01"
DOC_TITLE = "Sara Allen Furniture Retail Price List"

# Wood columns D:K on Pricelist. Master stores the same eight prices in E:L.
_WOOD_START = 4  # D
_WOOD_COUNT = 8
_LAST_VISIBLE_COL = 11  # K; L and M stay off the retail sheet

# Longer names first so "Hickory Cherry" stays one wood, and "Rustic Walnut"
# is not eaten by a trailing "Walnut".
_WOOD_NAMES: tuple[str, ...] = (
    "Hickory Cherry",
    "Wormy Maple",
    "Brown Maple",
    "Br. Maple",
    "Rustic Hickory",
    "Rustic Cherry",
    "Rustic Walnut",
    "Rustic QSWO",
    "Sap Cherry",
    "QSWO",
    "Elm",
    "Cherry",
    "Hickory",
    "Walnut",
    "Oak",
)

_ITEM_RE = re.compile(r"^[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*$")
_HEADER_RE = re.compile(r"^item\s*#?$", re.I)
_CONTINUED_RE = re.compile(r"^products(?:\s+continued)?$", re.I)
_EFFECTIVE_RE = re.compile(r"\bprices?\s+effective\b", re.I)
_DOLLAR_RE = re.compile(r"(-)?\$\s*(\d+(?:\.\d+)?)")
_RETAIL_DOLLAR_RE = re.compile(r"-?\$[\d,]+")
_PERCENT_RE = re.compile(r"(\d+(?:\.\d+)?)\s*%")
_MODEL_LIST_RE = re.compile(r"^\d{2,4}\b")
_VELVET_FROM_RE = re.compile(
    r"from\s+(?P<origin>.+?)\s+to\b[:\s]*(?P<colors>.+)$",
    re.I,
)
_MIRROR_CREDIT_RE = re.compile(
    r"(?P<price>-?\$[\d,]+)\s+for\s+(?P<kind>trifold|single)\s+mirror",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*)\b"
    r"|net\s*30"
    r"|call\s+for"
    r"|\bcontact\b"
    r"|[\w.+-]+@[\w.-]+\.\w+"
    r"|\b(?:phone|fax|e-?mail)\s*:"
    r"|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\b(?:twp|township)\s+rd\b"
    r"|\bpo\s+box\b",
    re.I,
)
_DASHES = (
    ("\u2013", ", "),
    ("\u2014", ", "),
    ("\u2010", "-"),
    ("\u2011", "-"),
    ("\u2212", "-"),
)


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    """Opt-in PDF flags. Shared builder defaults stay unchanged."""
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "description_min_only": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "trailing_spacer": False,
    }


def retail_ceil(amount: Decimal, multiplier: Decimal | float | str | None = None) -> int:
    """Whole dollars: ceil(amount × multiplier) with Decimal, away from zero."""
    if not isinstance(amount, Decimal):
        amount = Decimal(str(amount))
    mult = Decimal(str(MULTIPLIER if multiplier is None else multiplier))
    return int((amount * mult).to_integral_value(rounding=ROUND_UP))


def format_retail(amount: Decimal, multiplier: Decimal | float | str | None = None) -> str:
    retail = retail_ceil(amount, multiplier)
    if retail < 0:
        return f"-${abs(retail):,}"
    return f"${retail:,}"


def clean_customer_text(text: str) -> str:
    """Straight quotes, comma-separated dashes, the Armories typo, one spacing."""
    if not text:
        return ""
    t = str(text)
    for src, dst in _DASHES:
        t = t.replace(src, dst)
    t = (
        t.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2033", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u2032", "'")
    )
    t = re.sub(r"\bArmories\b", "Armoires", t)
    t = re.sub(r"\barmories\b", "armoires", t)
    t = re.sub(r"[ \t]+", " ", t)
    t = re.sub(r"\s+,", ",", t)
    t = re.sub(r",(?:\s*,)+", ", ", t)
    t = re.sub(r"\s{2,}", " ", t)
    return t.strip()


def normalize_dimension(text: str) -> str:
    """One straight inch mark. 48'', 48″, and 48” all become 48\"."""
    t = clean_customer_text(text)
    if not t:
        return ""
    t = t.replace("''", '"')
    return re.sub(r"[ \t]+", " ", t).strip()


def format_wood_header(raw: str) -> str:
    """One wood per line when a header names more than one species.

    Slashes, newlines, or a run of spaces already separate the names.
    Otherwise known species are pulled apart so "Br. Maple Wormy Maple"
    does not print as a single run-on label. A single two-word species
    such as Hickory Cherry stays one label.
    """
    if not raw:
        return ""
    text = str(raw).replace("\r\n", "\n").replace("\r", "\n")
    for src, _dst in _DASHES:
        if src in {"\u2013", "\u2014"}:
            text = text.replace(src, "/")
    if "/" in text or "\n" in text:
        parts = [clean_customer_text(p) for p in re.split(r"[/\n]+", text)]
        parts = [p for p in parts if p]
        return "\n".join(parts)
    if re.search(r"\s{2,}", text):
        parts = [clean_customer_text(p) for p in re.split(r"\s{2,}", text)]
        parts = [p for p in parts if p]
        if len(parts) >= 2:
            return "\n".join(parts)
    collapsed = clean_customer_text(text)
    tokenized = _tokenize_woods(collapsed)
    if tokenized and len(tokenized) >= 2:
        return "\n".join(tokenized)
    return collapsed


def sara_allen_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if "\u2014" in text or "\u2013" in text:
                bad.append(text)
            if re.search(r"\$\d[\d,]*\.\d", text):
                bad.append(text)
    return bad


def is_sara_allen_workbook(path: Path) -> bool:
    path = Path(path)
    if path.suffix.lower() not in {".xlsx", ".xlsm"} or not path.is_file():
        return False
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        names = {ws.title.casefold() for ws in wb.worksheets}
        if "pricelist" not in names:
            return False
        ws = next(w for w in wb.worksheets if w.title.casefold() == "pricelist")
        found_header = False
        for i, row in enumerate(ws.iter_rows(max_row=8, max_col=_LAST_VISIBLE_COL, values_only=True)):
            if i > 6:
                break
            left = "" if row[0] is None else str(row[0]).strip()
            if not _HEADER_RE.match(left):
                continue
            woods = " ".join("" if c is None else str(c) for c in row[3:11]).casefold()
            found_header = "oak" in woods and "walnut" in woods
            break
        return found_header and ("master" in names or "markup" in names)
    finally:
        wb.close()


def process_sara_allen_workbook(
    path: Path,
    *,
    multiplier: float = MULTIPLIER,
) -> tuple[list[ProcessedRow], dict[str, Any]]:
    path = Path(path)
    wb_formula = openpyxl.load_workbook(path, data_only=False)
    wb_values = openpyxl.load_workbook(path, data_only=True)
    try:
        ws_f = _require_sheet(wb_formula, "Pricelist")
        ws_v = _require_sheet(wb_values, "Pricelist")
        master = _master_index(_sheet(wb_values, "Master"))
        parsed = _parse_pricelist(ws_f, ws_v, master, multiplier)
    finally:
        wb_formula.close()
        wb_values.close()

    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [f"{BUILDER} Retail Price List"])]
    if parsed["effective"]:
        rows.append(ProcessedRow(RowKind.PROSE, [parsed["effective"]]))
    for block in parsed["blocks"]:
        rows.append(ProcessedRow(RowKind.SECTION, [block["title"]]))
        rows.append(ProcessedRow(RowKind.WIDE, block["headers"]))
        for item in block["items"]:
            rows.append(ProcessedRow(RowKind.WIDE, item))
    if parsed["options"]:
        rows.append(ProcessedRow(RowKind.SECTION, ["Options"]))
        for label, price in parsed["options"]:
            rows.append(ProcessedRow(RowKind.WIDE, [label, price]))

    stats = {
        "items": parsed["item_count"],
        "blocks": len(parsed["blocks"]),
        "options": len(parsed["options"]),
        "multiplier": float(multiplier),
    }
    return rows, stats


def write_sara_allen_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = BUILDER,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        all_landscape=True,
        **pdf_build_options(builder_name),
    )


def _parse_pricelist(
    ws_f: Any,
    ws_v: Any,
    master: dict[str, dict[str, Any]],
    multiplier: float,
) -> dict[str, Any]:
    hidden_rows = {r for r, dim in ws_f.row_dimensions.items() if dim.hidden}
    hidden_cols = _hidden_col_indexes(ws_f)
    merges = list(ws_f.merged_cells.ranges)
    last_row = ws_f.max_row or 0

    blocks: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None
    pending_title: str | None = None
    options: list[tuple[str, str]] = []
    mode = "products"
    effective = ""
    item_count = 0

    opening = _cell_text(ws_f, ws_v, 1, 4)
    if opening.casefold() == "products":
        pending_title = "Products"

    for r in range(1, last_row + 1):
        if r in hidden_rows:
            continue
        label = _cell_text(ws_f, ws_v, r, 1)
        if r <= 4 and not effective:
            effective = _effective_date(ws_f, ws_v, r, hidden_cols)

        if label.casefold() == "options":
            mode = "options"
            current = None
            continue
        if mode == "options":
            options.extend(
                _option_row(
                    _visible_values(ws_f, ws_v, r, hidden_cols),
                    multiplier,
                )
            )
            continue

        if _CONTINUED_RE.match(label):
            pending_title = clean_customer_text(label) or "Products"
            current = None
            continue
        if _HEADER_RE.match(label):
            headers = _header_cells(ws_f, ws_v, r)
            current = {
                "title": pending_title or "Products",
                "headers": headers,
                "items": [],
            }
            pending_title = None
            blocks.append(current)
            continue
        key = _item_key(ws_f.cell(r, 1).value)
        if not key or current is None or not _is_item_key(key):
            continue
        item = _item_row(
            ws_f,
            ws_v,
            r,
            key,
            master.get(key),
            merges,
            multiplier,
        )
        if item is None:
            continue
        current["items"].append(item)
        item_count += 1

    return {
        "blocks": [b for b in blocks if b["items"]],
        "options": _arrange_option_groups(_merge_model_notes(options)),
        "effective": effective,
        "item_count": item_count,
    }


def _item_row(
    ws_f: Any,
    ws_v: Any,
    row: int,
    key: str,
    master_row: dict[str, Any] | None,
    merges: list[Any],
    multiplier: float,
) -> list[str] | None:
    printed = _cell_text(ws_f, ws_v, row, 3)
    master_desc = "" if not master_row else str(master_row.get("desc") or "")
    description = _choose_description(printed, master_desc)
    dimension = normalize_dimension(_cell_text(ws_f, ws_v, row, 2))
    master_prices = [] if not master_row else list(master_row.get("prices") or [])
    amounts: list[Decimal | None] = []
    for i in range(_WOOD_COUNT):
        pl_value = _price_source(ws_f, ws_v, row, _WOOD_START + i)
        master_value = master_prices[i] if i < len(master_prices) else None
        amounts.append(_resolve_price(pl_value, master_value))
    positive = [(i, amt) for i, amt in enumerate(amounts) if amt is not None]
    if not positive:
        return None
    # Merged D:K is one price for every wood. Print it once, in the Oak column.
    prices = [""] * _WOOD_COUNT
    if _woods_merged(merges, row):
        amount = amounts[0] if amounts[0] is not None else positive[0][1]
        prices[0] = format_retail(amount, multiplier)
        if description and not description.casefold().endswith("(any wood)"):
            description = f"{description} (Any wood)"
    else:
        for i, amt in positive:
            prices[i] = format_retail(amt, multiplier)
    if _FORBIDDEN_RE.search(description) or _FORBIDDEN_RE.search(dimension):
        return None
    return [key, dimension, description, *prices]


def _choose_description(printed: str, master_desc: str) -> str:
    printed_c = clean_customer_text(printed)
    master_c = clean_customer_text(master_desc)
    if not printed_c:
        return master_c
    if not master_c:
        return printed_c
    folded = master_c.casefold()
    prefix = printed_c.casefold()
    if folded.startswith(prefix) and len(master_c) > len(printed_c):
        rest = master_c[len(printed_c) :]
        if not rest or rest[0].isspace():
            return master_c
    return printed_c


def _option_row(values: list[Any], multiplier: float) -> list[tuple[str, str]]:
    pending: list[str] = []
    priced: list[tuple[str, str]] = []
    for value in values:
        if _is_number(value):
            money = _as_money(value)
            label = clean_customer_text(pending.pop()) if pending else "Add-on"
            label = label.rstrip(";:").strip()
            label = re.sub(r"\s+add$", "", label, flags=re.I).strip()
            if money is None or money == 0 or not label or _FORBIDDEN_RE.search(label):
                continue
            priced.append((label, format_retail(money, multiplier)))
            continue
        text = "" if value is None else str(value).strip()
        if text:
            pending.append(text)
    notes: list[tuple[str, str]] = []
    for text in pending:
        notes.extend(_option_text(text, multiplier))
    return notes + priced


def _option_text(text: str, multiplier: float) -> list[tuple[str, str]]:
    cleaned = clean_customer_text(text)
    if not cleaned or cleaned.casefold() == "options" or _FORBIDDEN_RE.search(cleaned):
        return []
    chunks = [cleaned]
    if cleaned.count("$") > 1 and "/" in cleaned:
        chunks = [part.strip(" ;") for part in cleaned.split("/") if part.strip(" ;")]
    rows: list[tuple[str, str]] = []
    for chunk in chunks:
        if _FORBIDDEN_RE.search(chunk):
            continue
        if "$" not in chunk and _PERCENT_RE.search(chunk):
            rows.append(_percent_pair(chunk))
            continue
        if "$" not in chunk:
            rows.append((chunk.rstrip(";:").strip() or chunk, ""))
            continue
        marked = _markup_dollars(chunk, multiplier)
        found = list(_RETAIL_DOLLAR_RE.finditer(marked))
        if len(found) == 1:
            price = found[0].group(0)
            label = (marked[: found[0].start()] + marked[found[0].end() :]).strip(" ;:-")
            label = re.sub(r"\s{2,}", " ", label).strip()
            label = re.sub(r"\s+add$", "", label, flags=re.I).strip()
            label = _clarify_option_label(label)
            rows.append((label or "Add-on", price))
        else:
            rows.append((re.sub(r"\s{2,}", " ", marked).strip(), ""))
    return [(label, price) for label, price in rows if label]


def _clarify_option_label(label: str) -> str:
    """The sheet's $125 lines are the hidden-drawer charge for that group."""
    folded = label.casefold()
    if folded == "armoires":
        return "Hidden drawers, armoires"
    if folded == "dressing tables":
        return "Hidden drawers, dressing tables"
    return label


def _percent_pair(text: str) -> tuple[str, str]:
    match = _PERCENT_RE.search(text)
    if not match:
        return text, ""
    percent = f"{match.group(1)}%"
    label = (text[: match.start()] + text[match.end() :]).strip(" ;:-")
    label = re.sub(r"\s{2,}", " ", label).strip()
    if not label:
        return percent, ""
    return label, percent


def _markup_dollars(text: str, multiplier: float) -> str:
    def repl(match: re.Match[str]) -> str:
        sign = -1 if match.group(1) else 1
        amount = Decimal(match.group(2)) * sign
        return format_retail(amount, multiplier)

    return _DOLLAR_RE.sub(repl, text)


def _arrange_option_groups(rows: list[tuple[str, str]]) -> list[tuple[str, str]]:
    """Keep each option family together. Side-by-side sheet columns interleave."""
    buckets: dict[str, list[tuple[str, str]]] = {
        "velvet_head": [],
        "velvet_price": [],
        "finish_head": [],
        "finish_price": [],
        "hidden_head": [],
        "models": [],
        "hidden_price": [],
        "lock": [],
        "extra": [],
        "mirror": [],
        "other": [],
    }
    for label, price in rows:
        buckets[_option_bucket(label, price)].append((label, price))
    if not any(buckets[name] for name in buckets if name != "other"):
        return list(rows)

    out: list[tuple[str, str]] = []
    if buckets["velvet_head"] or buckets["velvet_price"]:
        source = buckets["velvet_head"][0][0] if buckets["velvet_head"] else ""
        out.append((_velvet_color_heading(source), ""))
        out.extend(buckets["velvet_price"])
    if buckets["finish_head"] or buckets["finish_price"]:
        out.append(("Finish Options", ""))
        out.extend(buckets["finish_price"])
    if buckets["hidden_head"] or buckets["models"] or buckets["hidden_price"]:
        notes = [label for label, _price in buckets["models"]]
        out.append((_hidden_drawers_heading(notes), ""))
        out.extend(
            (_hidden_item_label(label), price) for label, price in buckets["hidden_price"]
        )
    if buckets["lock"]:
        out.append(("Locks", ""))
        out.extend(buckets["lock"])
    if buckets["extra"]:
        out.append(("Extras", ""))
        out.extend((_plain_addon_label(label), price) for label, price in buckets["extra"])
    for label, price in buckets["mirror"]:
        grouped = _mirror_credit_rows(label)
        out.extend(grouped if grouped else [(label, price)])
    out.extend(buckets["other"])
    return out


def _option_bucket(label: str, price: str) -> str:
    folded = label.casefold().strip()
    bare = folded.rstrip(":")
    if not price and "velvet" in folded:
        return "velvet_head"
    if "all armoires" in folded or "small cabinets" in folded:
        return "velvet_price"
    if bare == "finish options":
        return "finish_head"
    if price and ("paint" in folded or "glaze" in folded):
        return "finish_price"
    if not price and (
        "available in models" in folded or bool(_MODEL_LIST_RE.match(label.strip()))
    ):
        return "models"
    if price and ("dressing table" in folded or re.search(r"\barmoires?\b", folded)):
        return "hidden_price"
    if not price and bare.startswith("hidden drawers"):
        return "hidden_head"
    if price and re.search(r"\block\b", folded):
        return "lock"
    if price and ("ring bar" in folded or "wood divider" in folded):
        return "extra"
    if "mirror" in folded:
        return "mirror"
    return "other"


def _velvet_color_heading(label: str) -> str:
    match = _VELVET_FROM_RE.search(label)
    if not match:
        return "Velvet color change"
    origin = match.group("origin").strip(" :")
    colors = _or_list(match.group("colors"))
    if not origin or not colors:
        return "Velvet color change"
    return f"Velvet color change (from {origin} to {colors})"


def _or_list(text: str) -> str:
    parts = [
        part.strip(" .")
        for part in re.split(r"\s*,\s*|\s+or\s+|\s*/\s*", text)
        if part.strip(" .")
    ]
    if len(parts) >= 2:
        return ", ".join(parts[:-1]) + " or " + parts[-1]
    if parts:
        return parts[0]
    return ""


def _hidden_drawers_heading(notes: list[str]) -> str:
    models: list[str] = []
    for note in notes:
        text = note.strip()
        match = re.search(r"available in models:?\s*(.*)$", text, re.I)
        if match:
            rest = match.group(1).strip(" .")
            if rest:
                models.append(rest)
            continue
        if text:
            models.append(text.strip(" ."))
    listed = " ".join(models).strip()
    if listed:
        return f"Hidden Drawers (available in models {listed})"
    return "Hidden Drawers"


def _hidden_item_label(label: str) -> str:
    folded = label.casefold()
    if "dressing" in folded:
        return "Dressing Tables"
    if "armoire" in folded:
        return "Armoires"
    return _plain_addon_label(label)


def _plain_addon_label(label: str) -> str:
    text = re.sub(r"^for\s+", "", label.strip(), flags=re.I)
    text = re.sub(r"\s+add$", "", text, flags=re.I)
    return text.strip()


def _mirror_credit_rows(label: str) -> list[tuple[str, str]] | None:
    found = list(_MIRROR_CREDIT_RE.finditer(label))
    if not found:
        return None
    rows = [("Dressing Table Mirror", "")]
    for match in found:
        name = match.group("kind").capitalize()
        rows.append((f"No {name} Mirror, credit", match.group("price")))
    return rows


def _merge_model_notes(rows: list[tuple[str, str]]) -> list[tuple[str, str]]:
    merged: list[tuple[str, str]] = []
    i = 0
    while i < len(rows):
        label, price = rows[i]
        if (
            price == ""
            and label.casefold().rstrip(":") == "available in models"
            and i + 1 < len(rows)
            and rows[i + 1][1] == ""
            and _MODEL_LIST_RE.match(rows[i + 1][0])
        ):
            merged.append((f"{label.rstrip(':')}: {rows[i + 1][0]}", ""))
            i += 2
            continue
        merged.append((label, price))
        i += 1
    return merged


def _header_cells(ws_f: Any, ws_v: Any, row: int) -> list[str]:
    headers = ["Item #", "Dimensions", "Description"]
    for offset in range(_WOOD_COUNT):
        raw = _cell_text(ws_f, ws_v, row, _WOOD_START + offset)
        headers.append(format_wood_header(raw) or f"Wood {offset + 1}")
    return headers


def _effective_date(ws_f: Any, ws_v: Any, row: int, hidden_cols: set[int]) -> str:
    for col in range(1, _LAST_VISIBLE_COL + 1):
        if col in hidden_cols:
            continue
        text = _cell_text(ws_f, ws_v, row, col)
        if text and _EFFECTIVE_RE.search(text) and not _FORBIDDEN_RE.search(text):
            return clean_customer_text(text)
    return ""


def _visible_values(ws_f: Any, ws_v: Any, row: int, hidden_cols: set[int]) -> list[Any]:
    values: list[Any] = []
    for col in range(1, _LAST_VISIBLE_COL + 1):
        if col in hidden_cols:
            continue
        value = ws_f.cell(row, col).value
        if value is None:
            value = ws_v.cell(row, col).value
        if isinstance(value, str) and value.startswith("="):
            cached = ws_v.cell(row, col).value
            value = cached if cached is not None else None
        if value is not None and not (isinstance(value, str) and not value.strip()):
            values.append(value)
    return values


def _master_index(ws: Any) -> dict[str, dict[str, Any]]:
    if ws is None:
        return {}
    found: dict[str, dict[str, Any]] = {}
    last = ws.max_row or 0
    for row in range(1, last + 1):
        key = _item_key(ws.cell(row, 1).value)
        if not key or not _is_item_key(key):
            continue
        prices = [ws.cell(row, 5 + i).value for i in range(_WOOD_COUNT)]
        found[key] = {"desc": ws.cell(row, 4).value or "", "prices": prices}
    return found


def _resolve_price(pricelist_value: Any, master_value: Any) -> Decimal | None:
    listed = _as_money(pricelist_value)
    if listed is not None and listed != 0:
        return listed
    if listed is None:
        master = _as_money(master_value)
        if master is not None and master != 0:
            return master
    return None


def _price_source(ws_f: Any, ws_v: Any, row: int, col: int) -> Any:
    cached = ws_v.cell(row, col).value
    if _is_number(cached):
        return cached
    literal = ws_f.cell(row, col).value
    if _is_number(literal):
        return literal
    if isinstance(literal, str) and not literal.startswith("="):
        return literal
    return None


def _as_money(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if value != value:
            return None
        return Decimal(format(value, ".2f"))
    if isinstance(value, str):
        text = value.strip().replace("$", "").replace(",", "")
        if re.fullmatch(r"-?\d+(?:\.\d+)?", text):
            return Decimal(text)
    return None


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _item_key(value: Any) -> str:
    if isinstance(value, bool) or value is None:
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    return str(value).strip()


def _is_item_key(text: str) -> bool:
    return bool(_ITEM_RE.match(text)) and any(ch.isdigit() for ch in text)


def _cell_text(ws_f: Any, ws_v: Any, row: int, col: int) -> str:
    value = ws_f.cell(row, col).value
    if value is None:
        value = ws_v.cell(row, col).value
    if value is None or (isinstance(value, str) and value.startswith("=")):
        return ""
    return str(value).strip()


def _woods_merged(merges: list[Any], row: int) -> bool:
    wood_end = _WOOD_START + _WOOD_COUNT - 1
    for span in merges:
        if span.min_row <= row <= span.max_row and span.min_col <= _WOOD_START and span.max_col >= wood_end:
            return True
    return False


def _tokenize_woods(text: str) -> list[str] | None:
    names = sorted(_WOOD_NAMES, key=len, reverse=True)
    remaining = text
    parts: list[str] = []
    while remaining:
        remaining = remaining.lstrip()
        if not remaining:
            break
        matched = ""
        for name in names:
            if remaining.casefold().startswith(name.casefold()):
                end = len(name)
                if end == len(remaining) or remaining[end].isspace():
                    matched = remaining[:end]
                    remaining = remaining[end:]
                    break
        if not matched:
            return None
        parts.append(matched)
    return parts


def _hidden_col_indexes(ws: Any) -> set[int]:
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not dim.hidden:
            continue
        try:
            hidden.add(column_index_from_string(letter))
        except ValueError:
            continue
    return hidden


def _sheet(wb: Any, title: str) -> Any:
    return next((ws for ws in wb.worksheets if ws.title.casefold() == title.casefold()), None)


def _require_sheet(wb: Any, title: str) -> Any:
    ws = _sheet(wb, title)
    if ws is None:
        raise ValueError(f"Workbook has no {title} sheet")
    return ws
