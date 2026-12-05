"""Day-pack (2026-12-05) Viztech parse rules.

Playmor, PolyFusion Designs LLC, PonVue Creations, Preferred Furnishings,
and Premier Woodcraft. Day-specific parsing lives here so the shared engine
stays a dispatch hook.

Finished wholesale only. Retail is ceil(finished x multiplier) with Decimal.
One wood or finish is never priced from another. A retail column, a retail
sheet that is only a markup box, and a per-column species factor other than
1 are not price sources. When a list is already retail, the multiplier is
not applied.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import (
    EMAIL_RE,
    PHONE_NUMBER_RE,
    STREET_LINE_RE,
    ZIP_STATE_RE,
    is_builder_contact_text,
    is_dealer_terms_text,
)
from scripts import price_list_date as _price_list_date
from scripts.finished_only import drop_unfinished_note_text
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import (
    ViztechBuildResult,
    section_title_from_path,
)

DAY20261205_PROFILE_BUILDERS = frozenset(
    {
        "Playmor",
        "PolyFusion Designs LLC",
        "PonVue Creations",
        "Preferred Furnishings",
        "Premier Woodcraft",
    }
)

# Why each uploaded list is wholesale (or would be left unmultiplied).
# Retail columns and species factors are not used as prices.
BASIS_NOTES = {
    "Playmor": (
        "Hidden To Print sheet has a Wholesale column beside a separate Retail "
        "column (about 1.5x, not one flat markup). Wholesale is the price. "
        "OLD To Print is a previous list and is skipped."
    ),
    "PolyFusion Designs LLC": (
        "Hidden sheet is titled 2026 Wholesale Price List. The visible Retail "
        "sheet is a markup box at 0 over those wholesale amounts. The Finishing "
        "sheet is a finish-cost table with no product base and is skipped."
    ),
    "PonVue Creations": (
        "Wholesale Std. and Wholesale Prem. are stored separately from Retail "
        "Standard and Retail Premium (about 1.5x). Both wholesale finishes are "
        "used. Retail columns are not."
    ),
    "Preferred Furnishings": (
        "Master stores Oak/Brown Maple and Laminated Tops as separate amounts. "
        "The Prices sheet multiplies them by a dealer markup box that is 1, so "
        "the master amounts are wholesale. The markup is not applied."
    ),
    "Premier Woodcraft": (
        "Instructions say a 100% markup is wholesale, and the workbook markup "
        "is 1. Finished prices are the stored bases. The second Finished "
        "column is published only from cached cell values. This pack has "
        "formulas there and no cache, so that column is omitted and is not "
        "computed from the first finished column. A note that adds a percent "
        "onto another wood is omitted with it."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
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
_CODE_RE = re.compile(r"^[A-Za-z0-9*][A-Za-z0-9./_-]{0,24}$")
_ITEM_HDR_RE = re.compile(r"^item\s*(?:#|no\.?|number)?$|^code$|^sku$", re.I)
_CHAIN_RE = re.compile(
    r"^=\s*\$?(?P<src>[A-Z]+)\$?(?P<row>\d+)\s*\*\s*Markup!\s*\$?(?P<kind>AB|B)\$?(?P<idx>\d+)\s*$",
    re.I,
)
_VLOOKUP_RE = re.compile(
    r"^=\s*VLOOKUP\(\s*\$?(?P<col>[A-Z]+)\$?(?P<row>\d+)\s*,\s*Master!\$?A:\$?E\s*,\s*(?P<idx>\d+)\s*,\s*FALSE\s*\)\s*(?P<mark>\*\s*markup)?\s*$",
    re.I,
)
_WHOLESALE_BANNER_RE = re.compile(
    r"wholesale\s*/\s*suggested\s+retail|suggested\s+retail\s+pricing",
    re.I,
)
_PRICE_LIST_LINE_RE = re.compile(
    r"price\s*list|prices?\s+effective|table\s+of\s+contents",
    re.I,
)
_SEE_PAGE_RE = re.compile(r"\bsee\s+page\s+\d+\b", re.I)
_PAGE_CELL_RE = re.compile(r"^page\s+\d+$", re.I)
_PAGE_TOKEN_RE = re.compile(r"\s*\bpage\s+\d+\b", re.I)
_TRUCKING_PAREN_RE = re.compile(r"\(\s*trucking\s+not\s+included\s*\)", re.I)
_MILEAGE_RE = re.compile(r"\bper\s+mile\b", re.I)
_TRUCKING_WORD_RE = re.compile(r"\btrucking\b", re.I)
_DERIVED_WOOD_NOTE_RE = re.compile(
    r"prime\s+walnut\b.*\badd\s+\d+\s*%\s+to\b"
    r"|\badd\s+\d+\s*%\s+to\b(?:\s+\w+\.?){0,6}\s+walnut\b",
    re.I,
)
_BARE_WAY_RE = re.compile(r"\d{1,5}\s+ways?", re.I)
_ONE = Decimal("1")
_FACTOR_DUST = Decimal("0.0000001")


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261205_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def retail_from_amount(amount: Decimal | int | float | str, multiplier: float) -> int:
    """ceil(amount x multiplier) with Decimal math, whole dollars."""
    product = Decimal(str(amount)) * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def _money(amount: Decimal | int | float | str, multiplier: float) -> str:
    retail = retail_from_amount(amount, multiplier)
    if retail <= 0:
        return ""
    return f"${retail:,}"


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float, Decimal)) and not isinstance(value, bool)


def _positive(value: object) -> bool:
    return _is_number(value) and Decimal(str(value)) > 0


def _as_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    text = str(value).replace("\u00a0", " ").replace("\u202f", " ")
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    return re.sub(r"[ \t]+", " ", text.replace("\n", " ")).strip()


def _factor_is_one(factor: Decimal) -> bool:
    return abs(factor - _ONE) <= _FACTOR_DUST


def _without_pricing_banner(text: str) -> str:
    """Drop a pricing banner and keep a heading that shares the cell."""
    cleaned = re.sub(
        r"wholesale\s*/\s*suggested\s+retail\s+pricing"
        r"(?:\s+\d{4}\s*-\s*[A-Za-z])?"
        r"(?:\s+\d{1,2}\s*[/-]\s*\d{1,2}\s*[/-]\s*\d{2,4})?",
        " ",
        text,
        flags=re.I,
    )
    cleaned = re.sub(r"suggested\s+retail\s+pricing", " ", cleaned, flags=re.I)
    return re.sub(r"\s+", " ", cleaned).strip(" ,;/-")


def _is_street_text(text: str) -> bool:
    """Address line. A bare number plus Way is a product name, not a street."""
    for match in STREET_LINE_RE.finditer(text or ""):
        if _BARE_WAY_RE.fullmatch(match.group(0).strip()):
            continue
        return True
    return False


def _is_derived_wood_note(text: str) -> bool:
    return bool(_DERIVED_WOOD_NOTE_RE.search(text or ""))


def _percent_addon(amount: object) -> str | None:
    """Options below 1 are percent add-ons. They are not multiplied."""
    if not _positive(amount):
        return None
    value = Decimal(str(amount))
    if value >= _ONE:
        return None
    pct = (value * Decimal("100")).to_integral_value(rounding=ROUND_HALF_UP)
    return f"Add {int(pct)}%"


def _shown_money(amount: object, multiplier: float) -> str:
    if not _is_number(amount) or Decimal(str(amount)) == 0:
        return ""
    retail = retail_from_amount(amount, multiplier)
    if retail == 0:
        return ""
    if retail < 0:
        return f"-${abs(retail):,}"
    return f"${retail:,}"


def _mileage_trucking(row: list) -> bool:
    blob = " ".join(_as_text(cell) for cell in row[:4])
    return bool(_TRUCKING_WORD_RE.search(blob) and _MILEAGE_RE.search(blob))


def _ponvue_desc(text: str, multiplier: float) -> str:
    cleaned = customer_text(text, multiplier)
    if not cleaned:
        return ""
    if _PAGE_CELL_RE.match(cleaned.strip()):
        return ""
    cleaned = _PAGE_TOKEN_RE.sub("", cleaned)
    return re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")


def _mmddyyyy_suffix(path: Path) -> _date_cls | None:
    match = _MMDDYYYY_SUFFIX_RE.search(path.name)
    if not match:
        return None
    month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    try:
        return _date_cls(year, month, day)
    except ValueError:
        return None


def _mmddyy_suffix(path: Path) -> _date_cls | None:
    if _mmddyyyy_suffix(path) is not None:
        return None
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
    """Newest specific date: printed date, MMDDYYYY, MMDDYY, or MMYY stamp.

    ``_07232021`` is July 23, 2021, not July 2023. A bare catalog year is not
    a day. An 8-digit stamp is not also read as a 4-digit month stamp.
    """
    found: list[_date_cls] = []
    for path in files:
        for stamped in (_mmddyyyy_suffix(path), _mmddyy_suffix(path)):
            if stamped is not None:
                found.append(stamped)
        if _mmddyyyy_suffix(path) is None and _mmddyy_suffix(path) is None:
            month_stamp = _price_list_date.mmyy_from_path(path)
            if month_stamp is not None:
                found.append(month_stamp)
        try:
            wb = openpyxl.load_workbook(path, data_only=False)
        except Exception:
            continue
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                for row in ws.iter_rows():
                    for cell in row:
                        value = cell.value
                        if isinstance(value, _date_cls):
                            found.append(value)
                            continue
                        if not isinstance(value, str) or not value.strip():
                            continue
                        parsed = _price_list_date.parse_price_list_phrase(value)
                        if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", value):
                            found.append(parsed)
                        short = _short_effective(value)
                        if short is not None:
                            found.append(short)
        finally:
            wb.close()
    return max(found) if found else None


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'").replace("\u202f", " ")
    raw = re.sub(r"\s+", " ", raw).strip()
    raw = _without_pricing_banner(raw)
    raw = _SEE_PAGE_RE.sub("See Product Options", raw)
    raw = re.sub(r"\s+", " ", raw).strip(" ,;/-")
    if not raw or _WHOLESALE_BANNER_RE.search(raw) or _PRICE_LIST_LINE_RE.search(raw):
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = re.sub(r"\bcustomer\s+supplied\b", "customer-provided", cleaned, flags=re.I)
    cleaned = _COST_PERCENT_RE.sub(lambda m: f"+{m.group(1)}%", cleaned)
    cleaned = re.sub(r"\bat no extra costs?\b", "included", cleaned, flags=re.I)
    cleaned = re.sub(r"\bno extra costs?\b", "included", cleaned, flags=re.I)
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    cleaned = _PROCESS_RE.sub("", cleaned)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\(\s*[^)]*not available as[^)]*\)", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned:
        return ""
    if (
        is_dealer_terms_text(cleaned)
        or is_builder_contact_text(cleaned)
        or _FORBIDDEN_LINE_RE.search(cleaned)
        or ZIP_STATE_RE.search(cleaned)
        or EMAIL_RE.search(cleaned)
        or PHONE_NUMBER_RE.search(cleaned)
        or _is_street_text(cleaned)
        or re.search(r"\b\d{2,5}\s+(?:[NSEW]\.?\s+)+\d+\b", cleaned, re.I)
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"preferred\s+dealer", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = _TRUCKING_PAREN_RE.sub("", cleaned)
    cleaned = re.sub(r"\(\s*\)", "", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|invoice|\bfax\b|\bcontact\b", cleaned, re.I):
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


def _subhead_or_prose(text: str) -> ProcessedRow:
    if len(text) <= 48 and "$" not in text and "%" not in text:
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


def _sheet_matrix(ws) -> list[list]:
    return [[cell.value for cell in row] for row in ws.iter_rows()]


def _load(path: Path):
    return openpyxl.load_workbook(path, data_only=False)


def _merge_paths(paths: list[Path], *, builder_name: str, multiplier: float, parse_file) -> ViztechBuildResult:
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda item: item.name):
        basis = detect_basis(path, builder_name)
        applied = multiplier if basis == "wholesale" else 1.0
        if basis != "wholesale":
            reason = (
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
            warnings.append(reason)
        section = section_title_from_path(path)
        if (
            normalize_builder_name(builder_name).casefold() == "preferred furnishings"
            and section.casefold() == "master"
        ):
            # The hidden sheet is named Master. The table title is Price list.
            section = "Price list"
        all_rows.append(ProcessedRow(RowKind.SECTION, [section]))
        parsed = parse_file(path, applied)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)


def _iter_text(path: Path):
    wb = _load(path)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.strip():
                        yield name, cell.value
    finally:
        wb.close()


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    if key == "playmor":
        return _detect_playmor(path)
    if key == "polyfusion designs llc":
        return _detect_polyfusion(path)
    if key == "ponvue creations":
        return _detect_ponvue(path)
    if key == "preferred furnishings":
        return _detect_preferred(path)
    if key == "premier woodcraft":
        return _detect_premier(path)
    return "unknown"


def _headerish(value: object) -> str:
    return _as_text(value).casefold().rstrip("^.").strip()


def _detect_playmor(path: Path) -> str:
    wb = _load(path)
    try:
        names = [name for name in wb.sheetnames if "old" not in name.casefold()]
        wholesale = retail = False
        for name in names:
            for row in wb[name].iter_rows(max_row=min(wb[name].max_row or 1, 400), max_col=8):
                for cell in row:
                    label = _headerish(cell.value)
                    if label == "wholesale" or label.startswith("wholesale"):
                        wholesale = True
                    elif label == "retail" or label.startswith("retail"):
                        retail = True
        if wholesale:
            return "wholesale"
        if retail:
            return "retail"
        return "unknown"
    finally:
        wb.close()


def _detect_polyfusion(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "wholesale" in names:
            ws = wb[names["wholesale"]]
            titled = False
            priced = False
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and re.search(r"wholesale", cell.value, re.I):
                        titled = True
                    if _positive(cell.value):
                        priced = True
            if titled and priced:
                return "wholesale"
        if "retail" in names:
            ws = wb[names["retail"]]
            for row in ws.iter_rows():
                for cell in row:
                    if _positive(cell.value) and not (
                        isinstance(cell.value, str)
                    ):
                        # A markup box sitting alone is not a retail price grid.
                        if cell.column < 11:
                            return "retail"
        return "unknown"
    finally:
        wb.close()


def _detect_ponvue(path: Path) -> str:
    wb = _load(path)
    try:
        wholesale = retail = False
        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows(max_col=8):
                labels = [_headerish(cell.value) for cell in row]
                if any(label.startswith("wholesale") for label in labels):
                    wholesale = True
                if any(label.startswith("retail") for label in labels):
                    retail = True
        if wholesale:
            return "wholesale"
        if retail:
            return "retail"
        return "unknown"
    finally:
        wb.close()


def _detect_preferred(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "master" not in names or "markup" not in names:
            return "retail" if "prices" in names else "unknown"
        markup = wb[names["markup"]]["B1"].value
        if not _is_number(markup) or not _factor_is_one(Decimal(str(markup))):
            return "unknown"
        prices = wb[names["prices"]]
        for row in prices.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and re.search(r"\*\s*markup\b", cell.value, re.I):
                    return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_premier(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "markup" not in names:
            return "unknown"
        markup = wb[names["markup"]]["B4"].value
        if not _is_number(markup) or not _factor_is_one(Decimal(str(markup))):
            return "unknown"
        for name in wb.sheetnames:
            if name.casefold() == "markup":
                continue
            for row in wb[name].iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and "Markup!" in cell.value:
                        return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _price_labels(labels: list[str]) -> list[str]:
    out: list[str] = []
    for label in labels:
        folded = label.casefold()
        if "prem" in folded:
            out.append("Premium")
        elif "std" in folded or "standard" in folded:
            out.append("Standard")
        else:
            out.append("Price")
    return out


def parse_playmor_rows(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Wholesale column only. The Retail column is the vendor's suggestion."""
    out: list[ProcessedRow] = []
    code_col = 0
    desc_col = 1
    ws_cols: list[int] = []
    dim_cols: list[int] = []
    dim_label = "Size"
    header_open = False
    seen: set[str] = set()

    def _emit_note(text: str) -> None:
        nonlocal header_open
        bit = customer_text(text, multiplier)
        if not bit:
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        out.append(_subhead_or_prose(bit))

    for row in rows:
        labels = [_headerish(cell) for cell in row]
        if any(label.startswith("wholesale") or label.startswith("retail") for label in labels if label):
            ws_cols = [i for i, label in enumerate(labels) if label.startswith("wholesale")]
            if not ws_cols:
                ws_cols = [i for i, label in enumerate(labels) if label.startswith("retail")]
            dim_cols = [
                i
                for i, label in enumerate(labels)
                if label
                and i not in (code_col, desc_col)
                and not label.startswith("wholesale")
                and not label.startswith("retail")
                and label not in {"code", "set#", "description"}
            ]
            dim_names = [_as_text(row[i]) for i in dim_cols if i < len(row) and _as_text(row[i])]
            if len(dim_names) == 1:
                dim_label = dim_names[0]
            elif dim_names:
                dim_label = "Size"
            header_open = False
            continue
        if ws_cols and any(_positive(row[i]) if i < len(row) else False for i in ws_cols):
            prices = []
            for col in ws_cols:
                raw = row[col] if col < len(row) else None
                prices.append(_money(raw, multiplier) if _positive(raw) else "")
            if not any(prices):
                continue
            code = _as_text(row[code_col]) if code_col < len(row) else ""
            desc = customer_text(_as_text(row[desc_col]) if desc_col < len(row) else "", multiplier)
            dims = _join_dims([row[i] if i < len(row) else None for i in dim_cols])
            if not header_open:
                header = ["Item", "Description"]
                if dim_cols:
                    header.append(dim_label or "Size")
                header.extend(["Price"] * len(ws_cols) if len(ws_cols) > 1 else ["Price"])
                out.append(ProcessedRow(RowKind.WIDE, header))
                header_open = True
            cells = [code, desc]
            if dim_cols:
                cells.append(dims)
            cells.extend(prices)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        texts = [_as_text(cell) for cell in row if isinstance(cell, str) and cell.strip()]
        if not texts:
            continue
        blob = texts[0] if len(texts) == 1 else " ".join(dict.fromkeys(texts))
        if _ITEM_HDR_RE.match(blob) or blob.casefold() in {"code", "set#", "description"}:
            continue
        _emit_note(blob)
    return out


def _join_dims(values: list) -> str:
    parts: list[str] = []
    for value in values:
        if _is_number(value):
            text = _as_text(value)
        else:
            text = _as_text(value)
        if text:
            parts.append(text)
    if len(parts) >= 2 and not any(re.search(r"[xX×]", part) for part in parts):
        return " x ".join(parts)
    return " ".join(parts)


def _parse_playmor(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        chosen = None
        for name in wb.sheetnames:
            if name.casefold() == "to print":
                chosen = name
                break
        if chosen is None:
            for name in wb.sheetnames:
                if "old" not in name.casefold():
                    chosen = name
                    break
        if chosen is None:
            return []
        return parse_playmor_rows(_sheet_matrix(wb[chosen]), multiplier)
    finally:
        wb.close()


def parse_polyfusion_rows(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """One wholesale amount per product. Finish-cost rows are not products."""
    out: list[ProcessedRow] = []
    price_label = "Price"
    header_open = False
    seen: set[str] = set()

    def _emit_note(text: str) -> None:
        nonlocal header_open
        bit = customer_text(text, multiplier)
        if not bit:
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        out.append(_subhead_or_prose(bit))

    for row in rows:
        code = _as_text(row[0]) if row else ""
        numbers = [
            (index, cell)
            for index, cell in enumerate(row)
            if index > 0 and _positive(cell)
        ]
        if code and _CODE_RE.match(code) and not _ITEM_HDR_RE.match(code) and len(numbers) == 1:
            _col, raw = numbers[0]
            desc = ""
            dims = ""
            for cell in row[1:]:
                if _is_number(cell) or (isinstance(cell, str) and cell.startswith("=")):
                    continue
                text = _as_text(cell)
                if not text:
                    continue
                if re.search(r"\d", text) and re.search(r"[xX×\"]", text):
                    dims = text
                elif not desc:
                    desc = customer_text(text, multiplier)
            if not header_open:
                out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", price_label]))
                header_open = True
            out.append(ProcessedRow(RowKind.WIDE, [code, desc, dims, _money(raw, multiplier)]))
            continue
        if any(isinstance(cell, str) and cell.startswith("=") for cell in row):
            continue
        texts = []
        side_label = ""
        for index, cell in enumerate(row):
            if not isinstance(cell, str) or not cell.strip() or cell.startswith("="):
                continue
            if index > 2 and len(_as_text(cell)) < 40 and not _PRICE_LIST_LINE_RE.search(cell):
                side_label = _as_text(cell)
            else:
                texts.append(_as_text(cell))
        blob = texts[0] if texts else ""
        if blob and _ITEM_HDR_RE.match(blob):
            continue
        if (
            side_label
            and not numbers
            and texts
            and len(texts[0]) < 40
            and not re.search(r"\b(?:w\s*x\s*h|dimensions?|sizes?)\b", side_label, re.I)
        ):
            price_label = _stack_label(side_label) or price_label
        if not blob:
            continue
        _emit_note(blob)
    return out


def _stack_label(text: str) -> str:
    raw = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    raw = re.sub(r"[ ]{2,}", "\n", raw.strip())
    lines = [re.sub(r"[ \t]+", " ", line).strip(" ,/") for line in raw.split("\n")]
    lines = [line for line in lines if line and line.casefold() != "finished"]
    return "\n".join(lines)


def _parse_polyfusion(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "wholesale" not in names:
            if "retail" not in names:
                return []
            return parse_polyfusion_rows(_sheet_matrix(wb[names["retail"]]), multiplier)
        return parse_polyfusion_rows(_sheet_matrix(wb[names["wholesale"]]), multiplier)
    finally:
        wb.close()


def parse_ponvue_rows(rows: list[list], multiplier: float) -> list[ProcessedRow]:
    """Wholesale Std and Wholesale Prem. Retail columns are not prices.

    A block whose header is retail-only is already retail: those amounts are
    not multiplied (pass multiplier 1 by calling this with the retail basis).
    """
    out: list[ProcessedRow] = []
    ws_cols: list[int] = []
    retail_only: list[int] = []
    labels: list[str] = []
    header_open = False
    seen: set[str] = set()
    using_retail = False

    def _emit_note(text: str) -> None:
        nonlocal header_open
        text = _without_pricing_banner(text)
        if not text or _WHOLESALE_BANNER_RE.search(text):
            return
        bit = customer_text(text, multiplier if not using_retail else 1.0)
        if not bit:
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        out.append(_subhead_or_prose(bit))

    for row in rows:
        raw_labels = [_as_text(cell) for cell in row]
        folded = [_headerish(cell) for cell in row]

        def _price_header(label: str) -> bool:
            if _WHOLESALE_BANNER_RE.search(label) or len(label) > 40:
                return False
            return label.startswith("wholesale") or label.startswith("retail")

        if any(_price_header(label) for label in folded):
            ws_cols = [i for i, label in enumerate(folded) if _price_header(label) and label.startswith("wholesale")]
            retail_only = []
            if not ws_cols:
                retail_only = [
                    i for i, label in enumerate(folded) if _price_header(label) and label.startswith("retail")
                ]
                labels = _price_labels([raw_labels[i] for i in retail_only])
                using_retail = True
            else:
                labels = _price_labels([raw_labels[i] for i in ws_cols])
                using_retail = False
            header_open = False
            continue
        price_cols = retail_only if using_retail else ws_cols
        applied = 1.0 if using_retail else multiplier
        code = _as_text(row[0]) if row else ""
        if code == "9990" or _mileage_trucking(row):
            continue
        priced = [
            i
            for i in price_cols
            if i < len(row) and _is_number(row[i]) and Decimal(str(row[i])) != 0
        ]
        if priced and code and not _ITEM_HDR_RE.match(code):
            desc_bits = []
            for cell in row[1:3]:
                text = _as_text(cell)
                if text and not text.startswith("="):
                    cleaned = _ponvue_desc(text, applied)
                    if cleaned:
                        desc_bits.append(cleaned)
            desc = " ".join(bit for bit in desc_bits if bit).strip()
            shown = []
            for col in price_cols:
                raw = row[col] if col < len(row) else None
                shown.append(_shown_money(raw, applied) if _is_number(raw) else "")
            if not any(shown):
                continue
            # A negative amount does not match the table price pattern, so a
            # row of them is treated as a header and the label wraps one word
            # per line. Keep the signed amount on the description instead.
            if all(not cell or cell.startswith("-") for cell in shown):
                bits = [cell for cell in shown if cell]
                desc = f"{desc}: {' / '.join(bits)}".strip(": ")
                shown = ["" for _ in shown]
            if not header_open:
                out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", *labels]))
                header_open = True
            out.append(ProcessedRow(RowKind.WIDE, [code, desc, *shown]))
            continue
        texts = [
            _as_text(cell)
            for cell in row
            if isinstance(cell, str) and cell.strip() and not cell.startswith("=")
        ]
        if not texts:
            continue
        if any(_ITEM_HDR_RE.match(text) for text in texts):
            continue
        _emit_note(texts[0] if len(texts) == 1 else " ".join(dict.fromkeys(texts)))
    return out


def _parse_ponvue(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        ws = wb[wb.sheetnames[0]]
        return parse_ponvue_rows(_sheet_matrix(ws), multiplier)
    finally:
        wb.close()


def _master_table(ws) -> dict[str, tuple]:
    found: dict[str, tuple] = {}
    for row in ws.iter_rows(values_only=True):
        code = _as_text(row[0] if row else "")
        if code and _CODE_RE.match(code) and not _ITEM_HDR_RE.match(code):
            found[code.casefold()] = tuple(row)
    return found


def _vlookup_index(value: object) -> int | None:
    if not isinstance(value, str):
        return None
    match = _VLOOKUP_RE.match(value.strip())
    if not match:
        return None
    return int(match.group("idx"))


def parse_preferred_prices(
    price_rows: list[list],
    master: dict[str, tuple],
    multiplier: float,
) -> list[ProcessedRow]:
    """Master amounts, not the dealer markup. The two wood columns stay independent."""
    out: list[ProcessedRow] = []
    labels: list[str] = []
    price_indexes: list[int] = []
    header_open = False
    seen: set[str] = set()

    def _emit_note(text: str) -> None:
        nonlocal header_open
        bit = customer_text(text, multiplier)
        if not bit:
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        out.append(_subhead_or_prose(bit))

    for row in price_rows:
        texts = [_as_text(cell) for cell in row]
        if any(_ITEM_HDR_RE.match(text) for text in texts if text):
            price_indexes = []
            labels = []
            for index, cell in enumerate(row):
                label = _as_text(cell)
                if not label or _ITEM_HDR_RE.match(label):
                    continue
                if re.search(r"description|dimension", label, re.I):
                    continue
                raw_label = cell if isinstance(cell, str) else label
                labels.append(_stack_label(raw_label) or "Price")
                price_indexes.append(index)
            header_open = False
            continue
        code = texts[0] if texts else ""
        if code and _CODE_RE.match(code) and not _ITEM_HDR_RE.match(code):
            record = master.get(code.casefold())
            if record is None or not price_indexes:
                continue
            prices: list[str] = []
            for index in price_indexes:
                cell = row[index] if index < len(row) else None
                master_idx = _vlookup_index(cell)
                raw = None
                if master_idx is not None and master_idx >= 4 and master_idx - 1 < len(record):
                    raw = record[master_idx - 1]
                elif _positive(cell):
                    raw = cell
                prices.append(_money(raw, multiplier) if _positive(raw) else "")
            if not any(prices):
                continue
            desc = customer_text(_as_text(record[1]) if len(record) > 1 else "", multiplier)
            dims = _as_text(record[2]) if len(record) > 2 else ""
            if not header_open:
                out.append(
                    ProcessedRow(
                        RowKind.WIDE,
                        ["Item", "Description", "Dimensions", *(labels or ["Price"] * len(prices))],
                    )
                )
                header_open = True
            out.append(ProcessedRow(RowKind.WIDE, [code, desc, dims, *prices]))
            continue
        joined = " ".join(text for text in texts if text and not text.startswith("="))
        if not joined:
            continue
        if (
            is_builder_contact_text(joined)
            or PHONE_NUMBER_RE.search(joined)
            or _is_street_text(joined)
            or ZIP_STATE_RE.search(joined)
        ):
            continue
        _emit_note(texts[0])
    return out


def _parse_preferred(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "master" not in names or "prices" not in names:
            return []
        master = _master_table(wb[names["master"]])
        return parse_preferred_prices(_sheet_matrix(wb[names["prices"]]), master, multiplier)
    finally:
        wb.close()


def _markup_factors(ws) -> dict[int, Decimal]:
    factors: dict[int, Decimal] = {}
    for row in range(1, (ws.max_row or 1) + 1):
        value = ws.cell(row, 28).value  # AB
        if _is_number(value):
            factors[row] = Decimal(str(value))
    return factors


def _cell(rows: list[list], row: int, col: int):
    if row < 1 or col < 1 or row > len(rows):
        return None
    line = rows[row - 1]
    if col > len(line):
        return None
    return line[col - 1]


def _resolve_chain(
    rows: list[list],
    row: int,
    col: int,
    factors: dict[int, Decimal],
    resolving: set[tuple[int, int]] | None = None,
) -> tuple[Decimal, bool] | None:
    """Stored amount and whether a species factor other than 1 was applied.

    The workbook markup (Markup!$B$4) is the dealer box. 100% leaves the
    stored amount at wholesale, so that factor is not applied. A per-column
    factor other than 1 prices one wood from another and marks the chain derived.
    """
    resolving = resolving if resolving is not None else set()
    key = (row, col)
    if key in resolving:
        return None
    value = _cell(rows, row, col)
    if _positive(value):
        return Decimal(str(value)), False
    if not isinstance(value, str):
        return None
    match = _CHAIN_RE.match(value.strip())
    if not match:
        return None
    resolving.add(key)
    src_col = column_index_from_string(match.group("src"))
    src_row = int(match.group("row"))
    base = _resolve_chain(rows, src_row, src_col, factors, resolving)
    resolving.remove(key)
    if base is None:
        return None
    amount, derived = base
    kind = match.group("kind").upper()
    if kind == "B":
        return amount, derived
    factor = factors.get(int(match.group("idx")))
    if factor is None:
        return None
    if not _factor_is_one(factor):
        return amount, True
    return amount, derived


def _looks_dim(value: object) -> bool:
    text = _as_text(value)
    if not text or text.startswith("="):
        return False
    return bool(re.search(r"\d", text) and re.search(r"[xX×HDW]", text))


def _is_sheet_banner(text: str, sheet_name: str) -> bool:
    alnum = re.sub(r"[^a-z0-9]", "", text.casefold())
    sheet = re.sub(r"[^a-z0-9]", "", sheet_name.casefold())
    if not alnum or not sheet:
        return False
    if alnum == sheet:
        return True
    if sheet.endswith("s") and alnum.startswith(sheet[:-1]) and "collection" in alnum:
        return True
    return False


def _parse_premier_options(rows: list[list], multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []

    def _emit(text: str, kind: str = "auto") -> None:
        if _is_derived_wood_note(text):
            return
        bit = customer_text(text, multiplier)
        if not bit or _is_derived_wood_note(bit):
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        if kind == "sub" or (kind == "auto" and len(bit) <= 48 and "$" not in bit and "%" not in bit):
            out.append(ProcessedRow(RowKind.SUBHEAD, [bit]))
        else:
            out.append(ProcessedRow(RowKind.PROSE, [bit]))

    for row in rows:
        joined = " ".join(_as_text(cell) for cell in row if isinstance(cell, str) and cell.strip())
        if joined and (
            is_builder_contact_text(joined)
            or PHONE_NUMBER_RE.search(joined)
            or _is_street_text(joined)
            or EMAIL_RE.search(joined)
        ):
            continue
        label = _as_text(row[0]) if row else ""
        if not label or _is_derived_wood_note(label):
            continue
        price = row[2] if len(row) > 2 else None
        unit = _as_text(row[3]) if len(row) > 3 else ""
        addon = _percent_addon(price)
        if addon:
            label_clean = customer_text(label, multiplier).rstrip(".")
            if not label_clean:
                continue
            line = f"{label_clean}: {addon}"
            key = line.casefold()
            if key in seen:
                continue
            seen.add(key)
            out.append(ProcessedRow(RowKind.PROSE, [line]))
            continue
        if _positive(price):
            label_clean = customer_text(label, multiplier)
            if not label_clean:
                continue
            line = f"{label_clean}: {_money(price, multiplier)}"
            if unit and unit.casefold() not in {"upcharge"}:
                extra = customer_text(unit, multiplier)
                if extra:
                    line = f"{line} {extra}"
            key = line.casefold()
            if key in seen:
                continue
            seen.add(key)
            out.append(ProcessedRow(RowKind.PROSE, [line]))
            continue
        if isinstance(price, str) and price.strip() and not price.startswith("="):
            _emit(f"{label} - {price}")
            continue
        _emit(label)
    if out and not any(
        row.kind == RowKind.SUBHEAD and row.cells[:1] == ["Product Options"] for row in out
    ):
        out.insert(0, ProcessedRow(RowKind.SUBHEAD, ["Product Options"]))
    return out


def _cached_amount(cache_rows: list[list] | None, row: int, col: int) -> Decimal | None:
    if not cache_rows:
        return None
    raw = _cell(cache_rows, row, col)
    if isinstance(raw, str) or not _positive(raw):
        return None
    return Decimal(str(raw))


def _published_finished(
    rows: list[list],
    cache_rows: list[list] | None,
    row: int,
    col: int,
    factors: dict[int, Decimal],
) -> Decimal | None:
    """Wholesale for one finished cell.

    A chain that applies a species factor other than 1 is not a price.
    A cached number on that cell is the published amount. It is not
    recomputed from another column.
    """
    resolved = _resolve_chain(rows, row, col, factors)
    if resolved is not None and not resolved[1] and resolved[0] > 0:
        return resolved[0]
    return _cached_amount(cache_rows, row, col)


def _parse_premier_sheet(
    sheet_name: str,
    rows: list[list],
    factors: dict[int, Decimal],
    multiplier: float,
    seen: set[str],
    cache_rows: list[list] | None = None,
) -> list[ProcessedRow]:
    finished_cols: list[int] = []
    labels: list[str] = []
    header_open = False
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SUBHEAD, [sheet_name])]
    has_dims = any(_looks_dim(row[2]) for row in rows if len(row) > 2)

    def _emit_note(text: str) -> None:
        nonlocal header_open
        if _is_sheet_banner(text, sheet_name):
            return
        bit = customer_text(text, multiplier)
        if not bit:
            return
        key = bit.casefold()
        if key in seen:
            return
        seen.add(key)
        header_open = False
        out.append(_subhead_or_prose(bit))

    for index, row in enumerate(rows):
        if any(_as_text(cell).casefold() == "finished" for cell in row):
            finished_cols = []
            labels = []
            for col, cell in enumerate(row, start=1):
                if _as_text(cell).casefold() != "finished":
                    continue
                published = False
                for later in range(index + 1, len(rows)):
                    if _published_finished(rows, cache_rows, later + 1, col, factors) is not None:
                        published = True
                        break
                if not published:
                    continue
                above = _cell(rows, index, col)  # previous row, 1-based index == previous
                raw_above = above if isinstance(above, str) else _as_text(above)
                label = _stack_label(raw_above) or "Price"
                finished_cols.append(col)
                labels.append(label)
            header_open = False
            continue
        code = _as_text(row[0]) if row else ""
        if code and (_CODE_RE.match(code) or _positive(row[0])) and not _ITEM_HDR_RE.match(code):
            prices: list[str] = []
            any_price = False
            for col in finished_cols:
                amount = _published_finished(rows, cache_rows, index + 1, col, factors)
                if amount is None or amount <= 0:
                    prices.append("")
                    continue
                prices.append(_money(amount, multiplier))
                any_price = True
            if not any_price:
                if not any(isinstance(cell, str) and cell.startswith("=") for cell in row):
                    _emit_note(code)
                continue
            desc = customer_text(_as_text(row[1]) if len(row) > 1 else "", multiplier)
            dims = _as_text(row[2]) if has_dims and len(row) > 2 and _looks_dim(row[2]) else ""
            if not header_open:
                header = ["Item", "Description"]
                if has_dims:
                    header.append("Dimensions")
                header.extend(labels or ["Price"] * len(prices))
                out.append(ProcessedRow(RowKind.WIDE, header))
                header_open = True
            cells = [code, desc]
            if has_dims:
                cells.append(dims)
            cells.extend(prices)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        texts = [
            _as_text(cell)
            for cell in row
            if isinstance(cell, str) and cell.strip() and not cell.startswith("=")
        ]
        if not texts:
            continue
        if any(_ITEM_HDR_RE.match(text) for text in texts):
            continue
        if any(text.casefold() == "finished" for text in texts):
            continue
        blob = " / ".join(dict.fromkeys(texts)) if len(texts) > 1 and all(len(text) < 48 for text in texts) else texts[0]
        _emit_note(blob)
    if not any(row.kind == RowKind.WIDE for row in out):
        return []
    return out


def _parse_premier(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        factors = _markup_factors(wb[names["markup"]]) if "markup" in names else {}
        cached = openpyxl.load_workbook(path, data_only=True)
        try:
            seen: set[str] = set()
            out: list[ProcessedRow] = []
            if "product options" in names:
                out.extend(
                    _parse_premier_options(
                        _sheet_matrix(wb[names["product options"]]), multiplier, seen
                    )
                )
            skip = {"instructions", "markup", "index", "product options"}
            for name in wb.sheetnames:
                if name.casefold() in skip:
                    continue
                cache_rows = (
                    _sheet_matrix(cached[name]) if name in cached.sheetnames else None
                )
                out.extend(
                    _parse_premier_sheet(
                        name,
                        _sheet_matrix(wb[name]),
                        factors,
                        multiplier,
                        seen,
                        cache_rows,
                    )
                )
            return out
        finally:
            cached.close()
    finally:
        wb.close()


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    parsers = {
        "playmor": _parse_playmor,
        "polyfusion designs llc": _parse_polyfusion,
        "ponvue creations": _parse_ponvue,
        "preferred furnishings": _parse_preferred,
        "premier woodcraft": _parse_premier,
    }
    parser = parsers.get(key)
    if parser is None:
        return ViztechBuildResult([], [], [], [f"No day20261205 handler for {builder_name}"])
    return _merge_paths(paths, builder_name=builder_name, multiplier=multiplier, parse_file=parser)
