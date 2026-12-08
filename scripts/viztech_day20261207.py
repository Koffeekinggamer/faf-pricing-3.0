"""Day-pack (2026-12-07) Viztech parse rules.

Sandtree Heirloom Furniture, Schrock's Furniture, and Sharp Run Wood.
Day-specific parsing lives here so the shared engine stays a dispatch hook.

Finished wholesale only. Retail is ceil(finished x multiplier) with Decimal.
One wood or finish is never priced from another. A species factor other than
1 is not a price. When a list is already retail, the multiplier is not applied.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.dealer_terms import (
    EMAIL_RE,
    PHONE_NUMBER_RE,
    ZIP_STATE_RE,
    is_builder_contact_text,
    is_dealer_terms_text,
)
from scripts import price_list_date as _price_list_date
from scripts.finished_only import drop_unfinished_note_text
from scripts.pdf_plain_text import clean_pdf_plain_text
from scripts.pricing_lib import DOLLAR_RE, assert_no_approx
from scripts.retail_text import strip_call_for_contact_phrases
from scripts.viztech_book import ViztechBuildResult, section_title_from_path

DAY20261207_PROFILE_BUILDERS = frozenset(
    {
        "Sandtree Heirloom Furniture",
        "Schrock's Furniture",
        "Sharp Run Wood",
    }
)

# Why each uploaded list is wholesale (or would be left unmultiplied).
BASIS_NOTES = {
    "Sandtree Heirloom Furniture": (
        "The Markup sheet is 1 and the printed columns are labeled Finished. "
        "Each wood is its own stored amount on the hidden Master. No retail "
        "column is used, and one wood is not priced from another."
    ),
    "Schrock's Furniture": (
        "Additional furniture markup and finishing markup are both 0, and the "
        "custom stain multiplier is 1, so the stored amounts are wholesale. "
        "Finished price is that wood's own base plus its finish cost. Species "
        "factors such as 1.06 are not applied. The finishing lookup is not a "
        "product list."
    ),
    "Sharp Run Wood": (
        "The index is titled Wholesale Pricelist and the Control mark-up is 1, "
        "so each stored finished amount is wholesale. Unfinished columns are "
        "dropped. A master cell that only multiplies another wood is not used."
    ),
}

_MMDDYYYY_SUFFIX_RE = re.compile(r"[_-](\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"[_-](\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_MMYY_SUFFIX_RE = re.compile(r"[_-](\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_CATALOG_YEAR_RE = re.compile(r"(?:^|[_-])(20\d{2})(?=[$/_-])")
_EFFECTIVE_RE = re.compile(
    r"prices?\s+effective\s*:?\s*([A-Za-z]+)\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(20\d{2})",
    re.I,
)
_VLOOKUP_INDEX_RE = re.compile(
    r"VLOOKUP\(\s*[^,]+,\s*Master!\$?A:\$?[A-Z]+\s*,\s*(\d+)\s*,",
    re.I,
)
_CONST_ROUNDUP_RE = re.compile(
    r"^=ROUNDUP\(\((\d+(?:\.\d+)?)\*(\d+(?:\.\d+)?)\),0\)$",
    re.I,
)
_FACTOR_RE = re.compile(
    r"^=ROUNDUP\(\(?\$?[A-Z]+\$?\d+\s*\*\s*\d+(?:\.\d+)?\)?,0\)$",
    re.I,
)
_FINISH_FORMULA_RE = re.compile(
    r"^=ROUNDUP\(\((\$?[A-Z]+\$?\d+)\+\1\*M\)\*S,0\)$",
    re.I,
)
_BASE_FORMULA_RE = re.compile(
    r"^=ROUNDUP\(\((\$?[A-Z]+\$?\d+)\+\1\*F\),0\)$",
    re.I,
)
# Finish amount with no stain factor, as on an options row.
_MARKUP_ROUND_RE = re.compile(
    r"^=ROUNDUP\(\((\$?[A-Z]+\$?\d+)\+\1\*M\),0\)$",
    re.I,
)
_SUM_RE = re.compile(r"^=(\$?[A-Z]+\$?\d+)\+(\$?[A-Z]+\$?\d+)$", re.I)
_EFC_RE = re.compile(
    r"^=IF\(EFC=TRUE,\(ROUNDUP\(\((?P<base>\$?[A-Z]+\$?\d+)\+(?P=base)\*F\)\+(?P<finish>.+),0\)\),\((?P=base)\+(?P=base)\*F\)\)$",
    re.I,
)
_CROSS_RE = re.compile(r"^='([^']+)'!(\$?[A-Z]+\$?\d+)$", re.I)
_CELL_REF_RE = re.compile(r"^\(?(\$?[A-Z]+\$?\d+)\)?$", re.I)
_INLINE_FINISH_RE = re.compile(r"^\(?(\$?[A-Z]+\$?\d+)\+\1\*M\)?$", re.I)
# ``=+TwoThreeNS`` is a named finish. The leading plus is not a price.
_NAME_RE = re.compile(r"^=\+?([A-Za-z_][A-Za-z0-9_]*)$")
_LOCAL_MULT_RE = re.compile(
    r"^=(?P<cell>\$?[A-Z]+\$?\d+)\s*\*\s*(?:Control!\$D\$2[36]|Mark_Up|options_markup)\s*$",
    re.I,
)
_LOCAL_ROUND_RE = re.compile(
    r"^=ROUND(?P<up>UP)?\(\s*(?P<cell>\$?[A-Z]+\$?\d+)\s*\*\s*(?:Control!\$D\$2[36]|Mark_Up|options_markup)\s*,\s*0\s*\)$",
    re.I,
)
_VLOOKUP_TEXT_RE = re.compile(
    r"^=VLOOKUP\(\s*\$?[A-Z]+\$?\d+\s*,\s*'Master in progress'!\$?A(?::\$?[A-Z]+)?\s*,\s*(\d+)\s*,\s*(?:0|FALSE)\s*\)$",
    re.I,
)
_VLOOKUP_MASTER_RE = re.compile(
    r"^=VLOOKUP\(\s*\$?[A-Z]+\$?\d+\s*,\s*'Master in progress'!\$?A(?::\$?[A-Z]+)?\s*,\s*(\d+)\s*,\s*(?:0|FALSE)\s*\)\s*\*\s*(?:Control!\$D\$23|Mark_Up)\s*$",
    re.I,
)
_NOTE_FORMULA_RE = re.compile(
    r'^="(?P<head>.*)"\s*&\s*ROUND\((?P<amt>\d+(?:\.\d+)?)\s*\*\s*options_markup\s*,\s*0\)\s*&\s*"(?P<tail>.*)"\s*$',
    re.I,
)
_CODE_RE = re.compile(r"^(?=.*\d)[A-Za-z0-9][A-Za-z0-9 ./_+-]{0,40}$")
_TOKEN_CODE_RE = re.compile(r"^[A-Za-z][A-Za-z0-9-]{1,24}$")
_NOT_CODE = frozenset(
    {
        "item",
        "sku",
        "code",
        "description",
        "notes",
        "note",
        "options",
        "option",
        "total",
        "price",
        "finished",
        "unfinished",
        "beds",
        "bed",
        "tables",
        "chairs",
        "twin",
        "full",
        "queen",
        "king",
        "mirror",
        "collection",
    }
)
_SPECIES_RE = re.compile(
    r"\b(?:oak|maple|cherry|walnut|poplar|hickory|elm|birch|qswo|pine|wormy)\b",
    re.I,
)
_HEADER_SKIP_RE = re.compile(
    r"^(?:sku\s*#?|item\s*#?|item|description|dimensions?|dim\.?|width|depth|height|length|wood|w\s*x\s*h\s*x\s*d|name)$",
    re.I,
)
_FORBIDDEN_LINE_RE = re.compile(r"\b(?:password|https?://|www\.)|\bviztech\b", re.I)
_ADD_DECIMAL_RE = re.compile(r"\bAdd\s+0\.(\d+)\b", re.I)
_ONE = Decimal("1")
_FACTOR_DUST = Decimal("0.0000001")
_DERIVED = object()


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return normalize_builder_name(builder_name).casefold() in {
        n.casefold() for n in DAY20261207_PROFILE_BUILDERS
    }


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def pdf_build_options(builder_name: str) -> dict:
    """PDF knobs for this day pack only.

    The shared layout still inserts a landscape trailing spacer. On these
    lists that spacer lands on its own page. Schrock's narrow option tables
    also stay on the current page so a short landscape table is not stranded.
    """
    key = normalize_builder_name(builder_name).casefold()
    return {
        "trailing_spacer": False,
        "fresh_narrow_page": key != "schrock's furniture",
    }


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


def _unwrap(value: object) -> object:
    if value is None:
        return None
    text = getattr(value, "text", None)
    if text is not None and not isinstance(value, str):
        raw = str(text).strip()
        return raw if raw.startswith("=") else f"={raw}"
    return value


def _as_text(value: object) -> str:
    value = _unwrap(value)
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    if isinstance(value, datetime):
        return ""
    text = str(value).replace("\u00a0", " ").replace("\u202f", " ")
    text = text.replace("\u2019", "'").replace("\u2018", "'")
    text = text.replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
    text = text.replace("\n", " ")
    return re.sub(r"[ \t]+", " ", text).strip()


def _compact_formula(formula: str) -> str:
    """Drop whitespace outside quoted sheet names."""
    out: list[str] = []
    quoted = False
    for ch in formula:
        if ch == "'":
            quoted = not quoted
            out.append(ch)
            continue
        if ch.isspace() and not quoted:
            continue
        out.append(ch)
    return "".join(out)


def _round_half_up(amount: Decimal) -> Decimal:
    return amount.to_integral_value(rounding=ROUND_HALF_UP)


def _round_up(amount: Decimal) -> Decimal:
    return amount.to_integral_value(rounding=ROUND_UP)


def _factor_is_one(factor: Decimal) -> bool:
    return abs(factor - _ONE) <= _FACTOR_DUST


def _code(value: object, *, priced_row: bool = False) -> str:
    text = _as_text(value).strip()
    if not text or text.startswith("="):
        return ""
    folded = text.casefold().rstrip(".")
    if folded in _NOT_CODE or folded in {"item #", "sku #"}:
        return ""
    if _CODE_RE.match(text):
        return re.sub(r"\s+", " ", text).strip()
    if _TOKEN_CODE_RE.match(text) and folded not in _NOT_CODE:
        return text
    # ``Ash QFB-FF`` has no digit, but it is still the item number.
    if (
        folded not in _NOT_CODE
        and len(text) <= 28
        and text.count(" ") <= 2
        and re.search(r"-", text)
        and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ./_+-]{0,28}", text)
    ):
        return re.sub(r"\s+", " ", text).strip()
    if (
        priced_row
        and folded not in _NOT_CODE
        and len(text) <= 24
        and ":" not in text
        and not re.search(r"\b(?:add|with|for|the|and|bed|drawer)\b", text, re.I)
        and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ./_+-]{0,24}", text)
    ):
        return re.sub(r"\s+", " ", text).strip()
    # ``VN Leg`` is an item code. A short token with a space is not a sentence.
    if (
        " " in text
        and text.count(" ") <= 2
        and len(text) <= 20
        and ":" not in text
        and folded not in _NOT_CODE
        and not re.search(
            r"\b(?:add|with|for|the|and|bed|drawer|option|options|collection|charge|base)\b",
            text,
            re.I,
        )
        and re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ._+-]{0,20}", text)
        and any(len(tok) <= 3 or any(ch.isdigit() for ch in tok) for tok in text.split())
    ):
        return re.sub(r"\s+", " ", text).strip()
    return ""


def _norm_code(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", value.casefold())


def _percent_number(value: object) -> str:
    if not _is_number(value):
        return ""
    number = Decimal(str(value))
    if number <= 0 or number >= 1:
        return ""
    pct = (number * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if pct == pct.to_integral_value():
        return f"{int(pct)}%"
    return f"{pct}%"


def _stamp_date(path: Path) -> _date_cls | None:
    name = path.name
    catalog = _CATALOG_YEAR_RE.search(name)
    catalog_year = int(catalog.group(1)) if catalog else None
    for pattern, kind in (
        (_MMDDYYYY_SUFFIX_RE, "mdy"),
        (_MMDDYY_SUFFIX_RE, "mdyy"),
        (_MMYY_SUFFIX_RE, "my"),
    ):
        match = pattern.search(name)
        if not match:
            continue
        if kind == "mdy":
            month, day, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        elif kind == "mdyy":
            month, day, year = int(match.group(1)), int(match.group(2)), 2000 + int(match.group(3))
        else:
            month, day, year = int(match.group(1)), 1, 2000 + int(match.group(2))
        if not (1 <= month <= 12):
            continue
        # ``_0809`` is August 2009 by the MMYY rule, while the same name says
        # ``_2026_``. The stamp is not a day when those years disagree.
        if kind == "my" and catalog_year is not None and catalog_year != year:
            return None
        try:
            return _date_cls(year, month, day)
        except ValueError:
            continue
    return None


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Newest printed date or filename stamp.

    ``-0926`` and ``_0326`` are month stamps (September 1 and March 1).
    A printed prices-effective day is newer than the month stamp and wins.
    A bare catalog year is not a day. A hidden letter from an older list is
    not the current list. A month stamp whose year disagrees with the
    catalog year in the filename is not a day.
    """
    found: list[_date_cls] = []
    for path in files:
        stamped = _stamp_date(path)
        if stamped is not None:
            found.append(stamped)
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
        except Exception:
            continue
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                if getattr(ws, "sheet_state", "visible") != "visible":
                    continue
                for row in ws.iter_rows(max_row=120, max_col=8):
                    for cell in row:
                        value = _unwrap(cell.value)
                        if isinstance(value, datetime):
                            if value.year >= 2024:
                                found.append(value.date())
                            continue
                        if isinstance(value, _date_cls):
                            if value.year >= 2024:
                                found.append(value)
                            continue
                        if not isinstance(value, str) or not value.strip():
                            continue
                        if re.fullmatch(r"\s*20\d{2}\s*", value):
                            continue
                        phrase = _price_list_date.parse_price_list_phrase(value)
                        if phrase is not None and not re.fullmatch(r"\s*20\d{2}\s*", value):
                            found.append(phrase)
                        match = _EFFECTIVE_RE.search(value)
                        if match:
                            parsed = _price_list_date.parse_price_list_phrase(
                                f"{match.group(1)} {match.group(2)}, {match.group(3)}"
                            )
                            if parsed is not None:
                                found.append(parsed)
        finally:
            wb.close()
    return max(found) if found else None


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and process language."""
    if not text or not str(text).strip():
        return ""
    raw = clean_pdf_plain_text(str(text)).replace("\n", " ")
    raw = raw.replace("\u2019", "'").replace("\u2018", "'")
    raw = re.sub(r"\.{3,}|…+", " ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    if not raw:
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""

    def _add_decimal(match: re.Match[str]) -> str:
        digits = match.group(1)
        pct = Decimal(f"0.{digits}") * Decimal("100")
        pct = pct.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        shown = str(int(pct)) if pct == pct.to_integral_value() else str(pct)
        return f"Add {shown}%"

    cleaned = _ADD_DECIMAL_RE.sub(_add_decimal, cleaned)
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
    # Vendor heading for the removed finish table. It is not a product.
    if re.search(r"wiping stain", cleaned, re.I):
        return ""
    cleaned = re.sub(r"\bAdd for finishing\b", "Finishing add", cleaned, flags=re.I)
    cleaned = re.sub(r"approximat\w*", "estimated", cleaned, flags=re.I)
    cleaned = re.sub(r"\bapprox\.?", "", cleaned, flags=re.I)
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
    ):
        return ""
    had_call_for = bool(re.search(r"\bcall\s+for\b", cleaned, re.I))
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\bcatalog\s+page\s+\d+\b", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s+to\s+finished\s+price\b", "", cleaned, flags=re.I)
    had_wood_derivation = bool(
        re.search(r"more than\s+.+?\blist price", cleaned, re.I)
    )
    cleaned = re.sub(
        r"(?:\d+\s*%\s*)?more than\s+.+?\blist price(?:\s*\([^)]*\))?",
        "",
        cleaned,
        flags=re.I,
    )
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;|/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if had_call_for and "$" not in cleaned:
        return ""
    if re.search(r"call\s+for|wholesale|dealer|\bcontact\b|\bfax\b", cleaned, re.I):
        return ""
    if re.search(
        r"on\s+1st\s+column\s+price|furniture\s+fast|\blead\s+time\b|custom\s+stain\s+match",
        cleaned,
        re.I,
    ):
        return ""
    if had_wood_derivation and not re.search(r"[,/]", cleaned):
        return ""
    # Finish multipliers and list-price instructions are process wording.
    # A real dollar upcharge is scaled below and kept.
    if re.search(
        r"\bmultipl(?:y|ier)\b|\btimes\s+list\s+price\b|\bof\s+the\s+list\s+price\b|\blist\s+price\b",
        cleaned,
        re.I,
    ):
        return ""
    # "Paint x 2.0" is a finish multiplier. A decimal at or above 10, or one
    # followed by an inch mark ("x 39.75\""), is a dimension and stays.
    if "$" not in cleaned:
        for match in re.finditer(r"(?:^|\s)x\s*(\d+\.\d+)\b", cleaned, re.I):
            if Decimal(match.group(1)) >= 10:
                continue
            tail = cleaned[match.end() : match.end() + 3]
            if re.match(r"\s*[\"″']", tail):
                continue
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


def _load(path: Path):
    return openpyxl.load_workbook(path, data_only=False)


def _sheet(wb, *names: str):
    folded = {name.casefold(): name for name in wb.sheetnames}
    for wanted in names:
        found = folded.get(wanted.casefold())
        if found:
            return wb[found]
    return None


def _defined_numbers(wb) -> dict[str, Decimal]:
    out: dict[str, Decimal] = {}
    for defined in wb.defined_names.values():
        attr = defined.attr_text or ""
        if "!" not in attr or "#REF" in attr:
            continue
        sheet_name, coord = attr.split("!", 1)
        sheet_name = sheet_name.strip("'")
        coord = coord.replace("$", "")
        if sheet_name not in wb.sheetnames:
            continue
        value = _unwrap(wb[sheet_name][coord].value)
        if _is_number(value):
            out[defined.name] = Decimal(str(value))
    return out


def _cell(ws, coord: str) -> object:
    return _unwrap(ws[coord.replace("$", "")].value)


def _coord(col: str, row: str, col_abs: str = "", row_abs: str = "") -> str:
    return f"{col_abs}{col}{row_abs}{row}".replace("$", "")


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    if key == "sandtree heirloom furniture":
        return _detect_sandtree(path)
    if key == "schrock's furniture":
        return _detect_schrock(path)
    if key == "sharp run wood":
        return _detect_sharp(path)
    return "unknown"


def _detect_sandtree(path: Path) -> str:
    wb = _load(path)
    try:
        markup = _sheet(wb, "Markup")
        factor = _unwrap(markup["A1"].value) if markup is not None else None
        retail = wholesale = False
        for name in wb.sheetnames:
            if name.casefold() in {"markup", "master", "item# structure"}:
                continue
            ws = wb[name]
            for row in ws.iter_rows(max_row=min(ws.max_row or 1, 30), max_col=12):
                for cell in row:
                    label = _as_text(cell.value).casefold()
                    if label == "retail" or label.startswith("retail "):
                        retail = True
                    elif label == "wholesale" or label.startswith("wholesale"):
                        wholesale = True
        if _is_number(factor) and not _factor_is_one(Decimal(str(factor))):
            return "retail"
        if retail and not wholesale:
            return "retail"
        if _is_number(factor) and _factor_is_one(Decimal(str(factor))):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_schrock(path: Path) -> str:
    wb = _load(path)
    try:
        names = _defined_numbers(wb)
        furniture = names.get("F")
        finishing = names.get("M")
        stain = names.get("S")
        if furniture is None or finishing is None or stain is None:
            return "unknown"
        if furniture == 0 and finishing == 0 and stain == 1:
            return "wholesale"
        if furniture != 0 or finishing != 0:
            return "retail"
        return "unknown"
    finally:
        wb.close()


def _detect_sharp(path: Path) -> str:
    wb = _load(path)
    try:
        control = _sheet(wb, "Control")
        factor = None
        if control is not None:
            factor = _unwrap(control["D23"].value)
        wholesale_word = False
        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows(max_row=min(ws.max_row or 1, 20), max_col=8):
                for cell in row:
                    if isinstance(cell.value, str) and re.search(r"\bwholesale\b", cell.value, re.I):
                        wholesale_word = True
        if not _is_number(factor):
            return "unknown"
        if not _factor_is_one(Decimal(str(factor))):
            return "retail"
        if wholesale_word:
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _master_index(ws) -> dict[str, list]:
    found: dict[str, list] = {}
    for row in ws.iter_rows(max_col=min(ws.max_column or 1, 16), values_only=True):
        code = _code(row[0] if row else None)
        if not code or code.casefold() in found:
            continue
        found[code.casefold()] = list(row)
    return found


def _master_amount(record: list, index: int) -> Decimal | None:
    if index < 1 or index > len(record):
        return None
    value = record[index - 1]
    if not _positive(value):
        return None
    return Decimal(str(value))


def _emit_note(out: list[ProcessedRow], text: str, multiplier: float) -> None:
    cleaned = customer_text(text, multiplier)
    if cleaned:
        out.append(_subhead_or_prose(cleaned))


def _parse_sandtree(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        master_ws = _sheet(wb, "Master")
        if master_ws is None:
            return []
        master = _master_index(master_ws)
        out: list[ProcessedRow] = []
        options = _sheet(wb, "Options")
        if options is not None:
            out.extend(_sandtree_options(options, multiplier))
        for name in ("Bedroom", "Occasionals", "Tables", "Premium Chairs", "Chairs"):
            ws = _sheet(wb, name)
            if ws is None:
                continue
            block = _sandtree_sheet(ws, master, multiplier)
            if not block:
                continue
            title = customer_text(name, multiplier)
            if title:
                out.append(ProcessedRow(RowKind.SUBHEAD, [title]))
            out.extend(block)
        return out
    finally:
        wb.close()


def _sandtree_wood_labels(texts: list[str]) -> dict[int, str]:
    labels: dict[int, str] = {}
    for index, text in enumerate(texts):
        if index < 3 or not text or text.startswith("="):
            continue
        if _HEADER_SKIP_RE.match(text) or re.fullmatch(r"finished", text, re.I):
            continue
        if re.fullmatch(r"column\d+", text, re.I):
            continue
        labels[index] = re.sub(r"\s+", " ", text).strip(" ,")
    return labels


def _sandtree_options(ws, multiplier: float) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    for row in ws.iter_rows(max_col=8, values_only=True):
        cells = [_unwrap(value) for value in row]
        texts = [_as_text(value) for value in cells if _as_text(value)]
        if not texts:
            continue
        bits: list[str] = []
        for value in cells:
            if _positive(value):
                bits.append(f"${_as_text(value)}")
            elif _percent_number(value):
                bits.append(_percent_number(value))
            else:
                text = _as_text(value)
                if text and not text.startswith("="):
                    bits.append(text)
        _emit_note(out, " ".join(bits), multiplier)
    return out


def _sandtree_sheet(ws, master: dict[str, list], multiplier: float) -> list[ProcessedRow]:
    woods: dict[int, str] = {}
    out: list[ProcessedRow] = []
    header: list[str] | None = None
    max_col = min(ws.max_column or 1, 12)
    for row in ws.iter_rows(max_col=max_col):
        values = [_unwrap(cell.value) for cell in row]
        texts = [_as_text(value) for value in values]
        joined = " ".join(text for text in texts if text)
        if re.search(r"formula line|don't edit", joined, re.I):
            continue
        if not any(isinstance(value, str) and value.startswith("=") for value in values):
            species = _sandtree_wood_labels(texts)
            if species:
                woods = species
                header = None
                label = customer_text(texts[0], multiplier) if texts and texts[0] else ""
                if label and label not in species.values():
                    out.append(ProcessedRow(RowKind.SUBHEAD, [label]))
                continue
        code = _code(values[0] if values else None)
        if not code:
            note = customer_text(texts[0], multiplier) if texts else ""
            if note and not _HEADER_SKIP_RE.match(note):
                header = None
                out.append(_subhead_or_prose(note))
            continue
        record = master.get(code.casefold())
        if record is None:
            continue
        prices: list[tuple[str, Decimal]] = []
        for index, value in enumerate(values):
            if not isinstance(value, str) or "VLOOKUP" not in value.upper():
                continue
            match = _VLOOKUP_INDEX_RE.search(value)
            if not match:
                continue
            master_index = int(match.group(1))
            if master_index <= 3:
                continue
            amount = _master_amount(record, master_index)
            if amount is None:
                continue
            if "ROUND(" in value.upper():
                amount = _round_half_up(amount)
            label = woods.get(index, "")
            if not label:
                continue
            prices.append((label, amount))
        if not prices:
            continue
        labels = [label for label, _amount in prices]
        if header != labels:
            header = labels
            out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", *labels]))
        desc = customer_text(_as_text(record[1]) if len(record) > 1 else "", multiplier)
        dims = customer_text(_as_text(record[2]) if len(record) > 2 else "", multiplier)
        shown = [_money(amount, multiplier) for _label, amount in prices]
        out.append(ProcessedRow(RowKind.WIDE, [code, desc, dims, *shown]))
    if not any(row.kind == RowKind.WIDE and row.cells and row.cells[0] != "Item" for row in out):
        return []
    return out


def _named_amount(ws, coord: str, names: dict[str, Decimal], seen: set[str]) -> Decimal | None:
    key = coord.replace("$", "")
    if key in seen:
        return None
    seen.add(key)
    value = _cell(ws, key)
    if _positive(value):
        return Decimal(str(value))
    if not isinstance(value, str) or not value.startswith("="):
        return None
    compact = _compact_formula(value)
    match = _CONST_ROUNDUP_RE.match(compact)
    if match:
        return _round_up(Decimal(match.group(1)) * Decimal(match.group(2)))
    if _FACTOR_RE.match(compact):
        return None
    named = _NAME_RE.match(compact)
    if named and named.group(1) in names:
        amount = names[named.group(1)]
        return amount if amount > 0 else None
    return None


def _finish_of(ws, coord: str, names: dict[str, Decimal]) -> Decimal:
    value = _cell(ws, coord)
    if not isinstance(value, str):
        return Decimal("0")
    compact = _compact_formula(value)
    match = _FINISH_FORMULA_RE.match(compact)
    if not match:
        return Decimal("0")
    base = _named_amount(ws, match.group(1), names, set())
    if base is None:
        return Decimal("0")
    markup = names.get("M", Decimal("0"))
    stain = names.get("S", _ONE)
    return _round_up((base + base * markup) * stain)


def _row_number(coord: str) -> int | None:
    match = re.search(r"(\d+)$", coord.replace("$", ""))
    if not match:
        return None
    return int(match.group(1))


def _col_letters(coord: str) -> str:
    match = re.match(r"\$?([A-Z]+)", coord.replace("$", ""))
    return match.group(1) if match else ""


def _cached_amount(cache_ws, coord: str) -> Decimal | None:
    """Vendor-stored result of a formula. Never a factor we apply ourselves."""
    if cache_ws is None:
        return None
    value = _cell(cache_ws, coord)
    if isinstance(value, str) or not _positive(value):
        return None
    return Decimal(str(value))


def _independent_base(
    ws, coord: str, names: dict[str, Decimal], cache_ws=None
) -> Decimal | object | None:
    amount = _named_amount(ws, coord, names, set())
    if amount is not None:
        return amount
    value = _cell(ws, coord)
    if isinstance(value, str) and _FACTOR_RE.match(_compact_formula(value)):
        cached = _cached_amount(cache_ws, coord)
        if cached is not None:
            return cached
        return _DERIVED
    return None


def _own_finish(ws, names: dict[str, Decimal], own_row: int | None, column: str = "L") -> Decimal:
    if not own_row or not column:
        return Decimal("0")
    return _finish_of(ws, f"{column}{own_row}", names)


def _finish_expr(
    ws, expr: str, names: dict[str, Decimal], own_row: int | None = None
) -> Decimal:
    if "#REF" in expr.upper():
        # The vendor formula lost its finish term. The row's own L finish remains.
        return _own_finish(ws, names, own_row, "L")
    cell_ref = _CELL_REF_RE.match(expr)
    if cell_ref:
        coord = cell_ref.group(1).replace("$", "")
        ref_row = _row_number(coord)
        # A finish cell on a different row is a copied formula, not this item's finish.
        if own_row and ref_row and ref_row != own_row:
            coord = f"{_col_letters(coord)}{own_row}"
        value = _cell(ws, coord)
        if _positive(value):
            return Decimal(str(value))
        return _finish_of(ws, coord, names)
    inline = _INLINE_FINISH_RE.match(expr)
    if inline:
        base = _named_amount(ws, inline.group(1), names, set())
        if base is None:
            return Decimal("0")
        markup = names.get("M", Decimal("0"))
        stain = names.get("S", _ONE)
        return _round_up((base + base * markup) * stain)
    return Decimal("0")


def _furniture_amount(base: Decimal, names: dict[str, Decimal]) -> Decimal:
    return _round_up(base * (_ONE + names.get("F", Decimal("0"))))


def _schrock_finished_pair(
    ws,
    formula: str,
    names: dict[str, Decimal],
    wb=None,
    depth: int = 0,
    cache_ws=None,
) -> tuple[str, Decimal] | None:
    if depth > 4 or not isinstance(formula, str) or not formula.startswith("="):
        return None
    compact = _compact_formula(formula)
    cross = _CROSS_RE.match(compact)
    if cross and wb is not None and cross.group(1) in wb.sheetnames:
        other = wb[cross.group(1)]
        target = _unwrap(other[cross.group(2).replace("$", "")].value)
        if _positive(target):
            return cross.group(2), Decimal(str(target))
        if isinstance(target, str):
            other_cache = None
            if cache_ws is not None and cross.group(1) in getattr(cache_ws.parent, "sheetnames", []):
                other_cache = cache_ws.parent[cross.group(1)]
            return _schrock_finished_pair(
                other, target, names, wb, depth + 1, cache_ws=other_cache
            )
        return None
    priced = _EFC_RE.match(compact)
    if priced:
        base = _independent_base(ws, priced.group("base"), names, cache_ws)
        if base is _DERIVED or not isinstance(base, Decimal):
            return None
        finish = _finish_expr(
            ws, priced.group("finish"), names, own_row=_row_number(priced.group("base"))
        )
        return priced.group("base"), _furniture_amount(base, names) + finish
    summed = _SUM_RE.match(compact)
    if summed:
        left = _schrock_part(ws, summed.group(1), names, wb, depth, cache_ws)
        right = _schrock_part(ws, summed.group(2), names, wb, depth, cache_ws)
        if left is None or right is None:
            return None
        return summed.group(1), left + right
    base_only = _BASE_FORMULA_RE.match(compact)
    if base_only:
        base = _independent_base(ws, base_only.group(1), names, cache_ws)
        if base is _DERIVED or not isinstance(base, Decimal):
            return None
        return base_only.group(1), _furniture_amount(base, names)
    marked = _MARKUP_ROUND_RE.match(compact)
    if marked:
        base = _named_amount(ws, marked.group(1), names, set())
        if base is None:
            return None
        amount = _round_up(base * (_ONE + names.get("M", Decimal("0"))))
        if amount <= 0:
            return None
        return marked.group(1), amount
    if _FINISH_FORMULA_RE.match(compact):
        amount = _finish_from_formula(ws, compact, names)
        if amount <= 0:
            return None
        return "finish", amount
    return None


def _finish_from_formula(ws, compact: str, names: dict[str, Decimal]) -> Decimal:
    match = _FINISH_FORMULA_RE.match(compact)
    if not match:
        return Decimal("0")
    base = _named_amount(ws, match.group(1), names, set())
    if base is None:
        return Decimal("0")
    markup = names.get("M", Decimal("0"))
    stain = names.get("S", _ONE)
    return _round_up((base + base * markup) * stain)


def _schrock_part(
    ws, coord: str, names: dict[str, Decimal], wb=None, depth: int = 0, cache_ws=None
) -> Decimal | None:
    value = _cell(ws, coord)
    if _positive(value):
        return Decimal(str(value))
    if not isinstance(value, str) or not value.startswith("="):
        return None
    compact = _compact_formula(value)
    if _FINISH_FORMULA_RE.match(compact):
        return _finish_of(ws, coord, names)
    if _BASE_FORMULA_RE.match(compact):
        match = _BASE_FORMULA_RE.match(compact)
        base = _independent_base(ws, match.group(1), names, cache_ws)
        if not isinstance(base, Decimal):
            return None
        return _furniture_amount(base, names)
    pair = _schrock_finished_pair(ws, value, names, wb, depth + 1, cache_ws)
    if pair is None:
        return None
    return pair[1]


def _wood_header(label: str) -> str:
    """Break a long grouped-species label so the shared header stacker does not
    put every word on its own line.
    """
    text = re.sub(r"\s+", " ", label).strip(" ,")
    if "\n" in text or text.count(" ") < 3:
        return text
    if text.count(",") >= 2:
        parts = [part.strip() for part in text.split(",") if part.strip()]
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
    if "/" in text:
        return text
    words = text.split()
    return "\n".join(" ".join(words[i : i + 3]) for i in range(0, len(words), 3))


def _header_labels(values: list) -> dict[int, str]:
    labels: dict[int, str] = {}
    for index, value in enumerate(values):
        text = _as_text(value)
        if not text or text.startswith("="):
            continue
        if _HEADER_SKIP_RE.match(text):
            continue
        if re.fullmatch(r"column\d+", text, re.I):
            continue
        labels[index] = re.sub(r"\s+", " ", text).strip(" ,")
    return labels


def _is_finish_label(label: str) -> bool:
    return bool(re.search(r"finish", label, re.I))


def _is_finished_price_label(label: str) -> bool:
    return bool(re.search(r"finished\s*price", label, re.I))


def _schrock_price_label(label: str) -> bool:
    """A wood or single price column. Category buckets are the raw price area."""
    if _is_finish_label(label) or _is_finished_price_label(label):
        return False
    if _SPECIES_RE.search(label):
        return True
    return bool(re.fullmatch(r"price", label.strip(), re.I))


def _parse_schrock_grid(
    ws, names: dict[str, Decimal], multiplier: float, wb=None, cache_ws=None
) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    labels: dict[int, str] = {}
    header: list[str] | None = None
    max_col = min(ws.max_column or 1, 40)
    priced: dict[str, list[tuple[str, Decimal]]] = {}
    skip_examples = False
    for row in ws.iter_rows(max_col=max_col):
        values = [_unwrap(cell.value) for cell in row]
        texts = [_as_text(value) for value in values]
        speciesish = sum(1 for text in texts if text and _SPECIES_RE.search(text))
        if speciesish >= 1 and any(_is_finish_label(text) or _is_finished_price_label(text) for text in texts):
            labels = _header_labels(values)
            header = None
            continue
        if speciesish >= 2 and not any(isinstance(value, str) and value.startswith("=") for value in values):
            labels = _header_labels(values)
            header = None
            continue
        lead = next((text for text in texts if text and not text.startswith("=")), "")
        if re.search(r"pricing examples", " ".join(texts), re.I):
            # Worked examples whose numbers do not survive as a readable total.
            skip_examples = True
            continue
        if skip_examples:
            resume = _code(values[0] if values else None) and any(
                isinstance(value, str) and "EFC=TRUE" in value.upper() for value in values
            )
            if resume:
                skip_examples = False
            else:
                continue
        if (
            lead
            and re.search(r"\bcollection\b", lead, re.I)
            and not any(isinstance(value, str) and value.startswith("=") for value in values)
        ):
            title = customer_text(lead, multiplier) or lead
            if title:
                header = None
                out.append(ProcessedRow(RowKind.SECTION, [title]))
            continue
        code = _code(values[0] if values else None)
        if labels and (code or (len(texts) > 1 and texts[1] and not texts[1].startswith("="))):
            # "Finished Price" contains the word finish, but it is the
            # completed price. A column that only estimates finishing is not.
            finished_cols = [
                index for index, label in labels.items() if _is_finished_price_label(label)
            ]
            columns = [
                index
                for index, label in labels.items()
                if index not in finished_cols and _schrock_price_label(label)
            ]
            use_cols = finished_cols or columns
            pairs: list[tuple[str, Decimal]] = []
            for index in use_cols:
                value = values[index] if index < len(values) else None
                amount: Decimal | None = None
                if _positive(value) and not isinstance(value, str):
                    # A typed price in the wood column is already that column's amount.
                    amount = Decimal(str(value))
                elif isinstance(value, str) and value.startswith("="):
                    resolved = _schrock_finished_pair(ws, value, names, wb, cache_ws=cache_ws)
                    if resolved is not None and resolved[1] > 0:
                        amount = resolved[1]
                if amount is None or amount <= 0:
                    continue
                label = labels[index]
                if _is_finished_price_label(label):
                    species = next(
                        (
                            labels[other]
                            for other in labels
                            if other < index and not _is_finish_label(labels[other]) and not _is_finished_price_label(labels[other])
                        ),
                        "Price",
                    )
                    label = species
                pairs.append((label, amount))
            if pairs:
                shown_labels = [_wood_header(label) for label, _amount in pairs]
                if header != shown_labels:
                    header = shown_labels
                    out.append(
                        ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", *shown_labels])
                    )
                desc = customer_text(texts[1] if len(texts) > 1 else "", multiplier)
                dims = ""
                for text in texts[2:6]:
                    if text and not text.startswith("=") and re.search(r"\d", text):
                        dims = customer_text(text, multiplier)
                        break
                extra = ""
                if len(texts) > 5 and texts[5] and not texts[5].startswith("=") and not re.search(r"\d", texts[5] or ""):
                    extra = customer_text(texts[5], multiplier)
                if extra:
                    desc = f"{desc} ({extra})" if desc else extra
                shown = [_money(amount, multiplier) for _label, amount in pairs]
                item = code or desc or "Option"
                desc_cell = desc if code and desc.casefold() != code.casefold() else ""
                out.append(ProcessedRow(RowKind.WIDE, [item, desc_cell, dims, *shown]))
                continue
        inset = _inset_solid_sides_note(ws, values)
        if inset is not None:
            if inset:
                _emit_note(out, inset, multiplier)
            continue
        _schrock_loose_notes(out, ws, values, names, multiplier, wb, cache_ws)
    return out


def _plain_cell_amount(ws, value) -> Decimal | None:
    """A typed number, or a formula that only points at one."""
    if _positive(value) and not isinstance(value, str):
        return Decimal(str(value))
    if not isinstance(value, str) or not value.startswith("="):
        return None
    match = _CELL_REF_RE.match(_compact_formula(value)[1:])
    if not match:
        return None
    target = _cell(ws, match.group(1))
    if isinstance(target, str) or not _positive(target):
        return None
    return Decimal(str(target))


def _inset_solid_sides_note(ws, values) -> str | None:
    """Pair each inset-side label with its own amount, or drop the note."""
    texts = [_as_text(value) for value in values]
    if not any(re.search(r"inset solid sides", text, re.I) for text in texts):
        return None
    lead = next(text for text in texts if re.search(r"inset solid sides", text, re.I))
    priced: list[str] = []
    index = 0
    while index < len(values):
        text = texts[index]
        if (
            not text
            or text.startswith("=")
            or re.search(r"inset solid sides", text, re.I)
            or _is_number(values[index])
        ):
            index += 1
            continue
        amount = _plain_cell_amount(ws, values[index + 1]) if index + 1 < len(values) else None
        if amount is None or amount <= 0:
            return ""
        priced.append(f"{text.rstrip(':').strip()}: ${amount}")
        index += 2
    if len(priced) < 2:
        return ""
    return lead.rstrip(" :") + " " + ", ".join(priced)


def _schrock_loose_notes(out, ws, values, names, multiplier, wb, cache_ws=None) -> None:
    """Join adjacent note cells, and keep a blank gap between side-by-side columns."""
    has_formula = any(isinstance(value, str) and str(value).startswith("=") for value in values)
    run: list[str] = []

    def flush() -> None:
        if not run:
            return
        text = " ".join(run)
        run.clear()
        # A bare dollar is a backing cell for a note, not a customer line.
        if re.fullmatch(r"\$[\d,]+(?:\.\d+)?", text.strip()):
            return
        _emit_note(out, text, multiplier)

    for value in values:
        if isinstance(value, str) and value.startswith("="):
            pair = _schrock_finished_pair(ws, value, names, wb, cache_ws=cache_ws)
            if pair is not None and pair[1] > 0:
                run.append(f"${pair[1]}")
            continue
        percent = _percent_number(value)
        if percent:
            run.append(percent)
            continue
        if _is_number(value):
            if _positive(value) and not has_formula:
                run.append(f"${_as_text(value)}")
            continue
        text = _as_text(value)
        if not text or _HEADER_SKIP_RE.match(text):
            flush()
            continue
        run.append(text)
    flush()


def _parse_schrock(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    cache_wb = None
    try:
        cache_wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:
        cache_wb = None
    try:
        names = _defined_numbers(wb)
        out: list[ProcessedRow] = []
        order = ["Customization", "Standard Options", "Quick Ship", "Storage Beds", "All Items", "Select Series"]
        present = {name.casefold(): name for name in wb.sheetnames}
        for wanted in order:
            actual = present.get(wanted.casefold())
            if not actual:
                continue
            cache_ws = None
            if cache_wb is not None and actual in cache_wb.sheetnames:
                cache_ws = cache_wb[actual]
            if wanted.casefold() == "customization":
                block = _schrock_customization(wb[actual], names, multiplier, wb)
            elif wanted.casefold() == "standard options":
                block = _parse_schrock_standard(wb[actual], names, multiplier, wb, cache_ws)
            else:
                block = _parse_schrock_grid(wb[actual], names, multiplier, wb, cache_ws)
            if not block:
                continue
            out.append(ProcessedRow(RowKind.SECTION, [wanted]))
            out.extend(block)
        return out
    finally:
        wb.close()
        if cache_wb is not None:
            cache_wb.close()


def _custom_charge(ws, values, names, wb) -> Decimal | None:
    for value in values:
        if isinstance(value, str) and value.startswith("="):
            pair = _schrock_finished_pair(ws, value, names, wb)
            if pair is not None and pair[1] > 0:
                return pair[1]
    return None


def _custom_band(values, size_index: int, pct_index: int) -> str:
    size = values[size_index] if size_index < len(values) else None
    pct = values[pct_index] if pct_index < len(values) else None
    bits: list[str] = []
    size_text = _as_text(size)
    if size_text and not size_text.startswith("="):
        bits.append(size_text)
    percent = _percent_number(pct)
    if percent:
        bits.append(percent)
    return " ".join(bits)


def _schrock_customization(ws, names: dict[str, Decimal], multiplier: float, wb=None) -> list[ProcessedRow]:
    """Left-hand guidelines only. The sheet repeats them in a second print pane."""
    out: list[ProcessedRow] = []
    table: list[ProcessedRow] | None = None
    bands_at: list[tuple[str, int, int]] = []

    def flush() -> None:
        nonlocal table
        if table:
            out.extend(table)
            table = None

    for row in ws.iter_rows(max_col=16):
        values = [_unwrap(cell.value) for cell in row]
        texts = [_as_text(value) for value in values]
        if not any(texts):
            continue
        found = [
            (text, index, index + 1)
            for index, text in enumerate(texts)
            if text.casefold() in {"wider", "higher", "deeper"}
        ]
        if found and not any(isinstance(value, str) and value.startswith("=") for value in values):
            flush()
            title = texts[0]
            if title and title.casefold() not in {"wider", "higher", "deeper"}:
                shown_title = customer_text(title, multiplier) or title
                if shown_title:
                    out.append(ProcessedRow(RowKind.SECTION, [shown_title]))
            bands_at = found
            table = [ProcessedRow(RowKind.WIDE, ["Item", "Charge", *[name for name, _size, _pct in found]])]
            continue
        charge = _custom_charge(ws, values, names, wb)
        if charge is None and len(values) > 4 and _positive(values[4]) and not isinstance(values[4], str):
            charge = Decimal(str(values[4]))
        bands = [_custom_band(values, size, pct) for _name, size, pct in bands_at]
        label = texts[0]
        addon = texts[3] if len(texts) > 3 else ""
        if addon.startswith("=") or _is_number(values[3] if len(values) > 3 else None):
            addon = ""
        if table is not None and (charge is not None or any(bands)):
            item = label
            if addon and addon.casefold() not in item.casefold():
                item = f"{item} {addon}".strip()
            # A band-only continuation is the same item's next size row, not a new header.
            if not item and charge is None and any(bands) and len(table) > 1:
                previous = table[-1].cells
                for offset, band in enumerate(bands):
                    if not band:
                        continue
                    slot = 2 + offset
                    while len(previous) <= slot:
                        previous.append("")
                    previous[slot] = f"{previous[slot]} / {band}" if previous[slot] else band
                continue
            shown = _money(charge, multiplier) if charge is not None else ""
            table.append(ProcessedRow(RowKind.WIDE, [item, shown, *bands]))
            continue
        flush()
        bands_at = []
        bits = [
            text
            for index, text in enumerate(texts)
            if text
            and not text.startswith("=")
            and not _percent_number(values[index])
            and not _is_number(values[index])
        ]
        if charge is not None:
            bits.append(f"${charge}")
        _emit_note(out, " ".join(bits), multiplier)
    flush()
    return out


def _pane_line(ws, values, indexes, names, wb, multiplier: float) -> str:
    bits: list[str] = []
    for index in indexes:
        if index >= len(values):
            continue
        value = values[index]
        if isinstance(value, str) and value.startswith("="):
            pair = _schrock_finished_pair(ws, value, names, wb)
            if pair is not None and pair[1] > 0:
                bits.append(f"${pair[1]}")
            continue
        percent = _percent_number(value)
        if percent:
            bits.append(percent)
            continue
        if _is_number(value):
            continue
        text = _as_text(value)
        if text:
            bits.append(text)
    line = customer_text(" ".join(bits), multiplier)
    if line and re.search(r"\bmultiplier\b|^\s*x\s*\d", line, re.I):
        return ""
    return line


def _option_prices(ws, values, indexes, names, wb, multiplier: float) -> list[str]:
    shown: list[str] = []
    for index in indexes:
        value = values[index] if index < len(values) else None
        if not isinstance(value, str) or not value.startswith("="):
            shown.append("")
            continue
        pair = _schrock_finished_pair(ws, value, names, wb)
        shown.append(_money(pair[1], multiplier) if pair is not None and pair[1] > 0 else "")
    while shown and not shown[0]:
        shown.pop(0)
    while shown and not shown[-1]:
        shown.pop()
    return shown


def _wood_bits(values, indexes) -> list[str]:
    labels: list[str] = []
    for index in indexes:
        if index >= len(values):
            continue
        text = _as_text(values[index])
        if not text or text.startswith("=") or not _SPECIES_RE.search(text):
            continue
        labels.append(re.sub(r"\s+", " ", text).strip(" ,"))
    return labels


class _OptionPane:
    """One print pane. Price rows stay in one table; notes stay in this pane."""

    def __init__(self) -> None:
        self.rows: list[ProcessedRow] = []
        self.woods: list[str] = []
        self.header: list[str] | None = None

    def set_woods(self, woods: list[str]) -> None:
        if woods:
            self.woods = woods
            self.header = None

    def add_note(self, text: str) -> None:
        if not text:
            return
        self.header = None
        self.rows.append(_subhead_or_prose(text))

    def add_prices(self, item: str, desc: str, prices: list[str]) -> None:
        labels = [_wood_header(label) for label in (self.woods or ["Price"])]
        if len(labels) < len(prices):
            labels.extend(["Price"] * (len(prices) - len(labels)))
        labels = labels[: len(prices)]
        header = ["Item", "Description", *labels]
        if self.header != header:
            self.header = header
            self.rows.append(ProcessedRow(RowKind.WIDE, header))
        self.rows.append(ProcessedRow(RowKind.WIDE, [item, desc, *prices]))


def _pane_fields(
    values, text_indexes, price_indexes, ws, names, wb, multiplier: float, skip_index: int | None = None
) -> tuple[str, list[str]]:
    prices = _option_prices(ws, values, price_indexes, names, wb, multiplier)
    bits: list[str] = []
    for index in text_indexes:
        if index >= len(values):
            continue
        value = values[index]
        if skip_index is not None and index == skip_index and _code(value):
            continue
        if isinstance(value, str) and value.startswith("="):
            continue
        if _is_number(value) or _percent_number(value):
            if _percent_number(value):
                bits.append(_percent_number(value))
            continue
        text = _as_text(value)
        if text:
            bits.append(text)
    line = customer_text(" ".join(bits), multiplier)
    return line, prices


def _parse_schrock_standard(ws, names, multiplier: float, wb, cache_ws) -> list[ProcessedRow]:
    """Keep the two print panes apart, and keep option headers on their price columns."""
    out: list[ProcessedRow] = []
    data = [[_unwrap(cell.value) for cell in row] for row in ws.iter_rows(max_col=16)]
    wood_labels: dict[int, str] = {}
    header: list[str] | None = None
    left_pane = _OptionPane()
    right_pane = _OptionPane()
    panes_open = False

    def flush_panes() -> None:
        nonlocal panes_open, header
        if not panes_open:
            return
        out.extend(left_pane.rows)
        out.extend(right_pane.rows)
        left_pane.rows = []
        right_pane.rows = []
        left_pane.header = None
        right_pane.header = None
        panes_open = False
        header = None

    index = 0
    while index < len(data):
        values = data[index]
        texts = [_as_text(value) for value in values]
        if not any(texts):
            index += 1
            continue
        species_cols = [i for i, text in enumerate(texts) if text and _SPECIES_RE.search(text)]
        full_width_woods = species_cols and min(species_cols) >= 6 and not any(
            isinstance(value, str) and value.startswith("=") for value in values
        )
        plywood_row = any(re.search(r"\b(?:plywood|slats)\b", text, re.I) for text in texts)
        efc_row = any(isinstance(value, str) and "EFC=TRUE" in value.upper() for value in values)
        if full_width_woods or plywood_row or efc_row:
            flush_panes()
        if full_width_woods:
            wood_labels = _header_labels(values)
            header = None
            index += 1
            continue
        if plywood_row:
            plywood = next((text for text in texts if re.search(r"plywood", text, re.I)), "Plywood")
            slats = next((text for text in texts if re.search(r"slats", text, re.I)), "Slats")
            title = next((text for text in texts if text and "plywood" not in text.casefold() and "slat" not in text.casefold()), "")
            if title:
                out.append(ProcessedRow(RowKind.SUBHEAD, [customer_text(title, multiplier) or title]))
            out.append(ProcessedRow(RowKind.WIDE, ["Size", "Dimensions", "Pieces", plywood, slats]))
            index += 1
            held_notes: list[str] = []
            while index < len(data):
                row_values = data[index]
                prices = _option_prices(ws, row_values, (4, 5), names, wb, multiplier)
                size = _as_text(row_values[1]) if len(row_values) > 1 else ""
                if not any(prices):
                    break
                dims = _as_text(row_values[2]) if len(row_values) > 2 else ""
                pieces = _as_text(row_values[3]) if len(row_values) > 3 else ""
                out.append(ProcessedRow(RowKind.WIDE, [size, dims, pieces, *prices]))
                right = _pane_line(ws, row_values, range(7, 12), names, wb, multiplier)
                if right:
                    held_notes.append(right)
                index += 1
            for note in held_notes:
                out.append(_subhead_or_prose(note))
            header = None
            continue
        if any(isinstance(value, str) and "EFC=TRUE" in value.upper() for value in values):
            pairs: list[tuple[str, Decimal]] = []
            for col, label in wood_labels.items():
                if col >= len(values) or _is_finish_label(label):
                    continue
                value = values[col]
                if not isinstance(value, str) or not value.startswith("="):
                    continue
                resolved = _schrock_finished_pair(ws, value, names, wb, cache_ws=cache_ws)
                if resolved is None or resolved[1] <= 0:
                    continue
                pairs.append((label, resolved[1]))
            if pairs:
                shown_labels = [_wood_header(label) for label, _amount in pairs]
                if header != shown_labels:
                    header = shown_labels
                    out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", *shown_labels]))
                code = _code(values[0] if values else None)
                desc = customer_text(texts[1] if len(texts) > 1 else "", multiplier)
                item = code or desc or "Option"
                shown = [_money(amount, multiplier) for _label, amount in pairs]
                out.append(ProcessedRow(RowKind.WIDE, [item, desc if code else "", "", *shown]))
                index += 1
                continue
        panes_open = True
        fresh_left = _wood_bits(values, (3, 4))
        fresh_right = _wood_bits(values, (10, 11))
        left_line, left_prices = _pane_fields(
            values, range(0, 6), (3, 4, 5), ws, names, wb, multiplier, skip_index=0
        )
        right_line, right_prices = _pane_fields(
            values, range(6, 12), (9, 10, 11), ws, names, wb, multiplier, skip_index=6
        )
        if fresh_left and not left_prices:
            left_pane.set_woods(fresh_left)
            left_line = ""
        if fresh_right and not right_prices:
            right_pane.set_woods(fresh_right)
            right_line = ""
        if left_line.casefold() in {"standard options", "item #", "item"}:
            left_line = ""
        if right_line.casefold() in {"standard options", "item #", "item"}:
            right_line = ""
        if left_prices:
            code = _code(values[0] if values else None)
            item = code or left_line or "Option"
            desc = left_line if code and left_line.casefold() != code.casefold() else ""
            left_pane.add_prices(item, desc, left_prices)
        elif left_line:
            left_pane.add_note(left_line)
        if right_prices:
            code = _code(values[6] if len(values) > 6 else None)
            item = code or right_line or "Option"
            desc = right_line if code and right_line.casefold() != code.casefold() else ""
            right_pane.add_prices(item, desc, right_prices)
        elif right_line and right_line != left_line:
            right_pane.add_note(right_line)
        index += 1
    flush_panes()
    return out


def _merge_owner(ws, max_col: int) -> dict[tuple[int, int], object]:
    owner: dict[tuple[int, int], object] = {}
    for merged in ws.merged_cells.ranges:
        value = ws.cell(merged.min_row, merged.min_col).value
        for row_index in range(merged.min_row, merged.max_row + 1):
            for col_index in range(merged.min_col, min(merged.max_col, max_col) + 1):
                owner[(row_index, col_index)] = value
    return owner


def _sharp_factor(wb) -> Decimal | None:
    control = _sheet(wb, "Control")
    if control is None:
        return None
    value = _unwrap(control["D23"].value)
    if not _is_number(value):
        return None
    return Decimal(str(value))


def _sharp_options_factor(wb) -> Decimal:
    control = _sheet(wb, "Control")
    if control is None:
        return _ONE
    value = _unwrap(control["D26"].value)
    if not _is_number(value):
        return _ONE
    return Decimal(str(value))


def _master_by_code(ws) -> dict[str, list]:
    found: dict[str, list] = {}
    width = min(ws.max_column or 1, 24)
    for row in ws.iter_rows(max_col=width):
        code = _code(_unwrap(row[0].value))
        if not code:
            continue
        key = code.casefold()
        if key in found:
            continue
        found[key] = [_unwrap(cell.value) for cell in row]
    return found


def _sharp_master_text(master: dict[str, list], sku: str, formula: str) -> str:
    match = _VLOOKUP_TEXT_RE.match(_compact_formula(formula))
    if not match:
        return ""
    record = master.get(sku.casefold())
    if record is None:
        return ""
    index = int(match.group(1)) - 1
    if index < 0 or index >= len(record):
        return ""
    stored = record[index]
    if isinstance(stored, str) and stored.startswith("="):
        return ""
    return _as_text(stored)


def _sharp_stored(ws, coord: str, factor: Decimal) -> Decimal | None:
    value = _cell(ws, coord)
    if isinstance(value, str) and value.startswith("="):
        return None
    if not _positive(value):
        return None
    return Decimal(str(value)) * factor


def _sharp_price(
    ws, value: object, sku: str, master: dict[str, list], factor: Decimal, options_factor: Decimal | None = None
) -> Decimal | None:
    applied = options_factor if options_factor is not None else factor
    if _positive(value) and not isinstance(value, str):
        return Decimal(str(value)) * factor
    if not isinstance(value, str) or not value.startswith("="):
        return None
    compact = _compact_formula(value)
    used = applied if re.search(r"D\$26|options_markup", compact, re.I) else factor
    local = _LOCAL_MULT_RE.match(compact)
    if local:
        return _sharp_stored(ws, local.group("cell"), used)
    rounded = _LOCAL_ROUND_RE.match(compact)
    if rounded:
        amount = _sharp_stored(ws, rounded.group("cell"), used)
        if amount is None:
            return None
        if rounded.group("up"):
            return _round_up(amount)
        return _round_half_up(amount)
    looked = _VLOOKUP_MASTER_RE.match(compact)
    if not looked:
        return None
    record = master.get(sku.casefold())
    if record is None:
        return None
    index = int(looked.group(1)) - 1
    if index < 0 or index >= len(record):
        return None
    stored = record[index]
    if isinstance(stored, str) and stored.startswith("="):
        return None
    if not _positive(stored):
        return None
    return Decimal(str(stored)) * factor


def _banner_row(texts: list[str]) -> dict[int, str] | None:
    roles: dict[int, str] = {}
    current = ""
    seen = False
    for index, text in enumerate(texts):
        folded = text.casefold()
        if re.search(r"unfinished", folded):
            current = "unfinished"
            seen = True
        elif re.search(r"\bfinished\b", folded):
            current = "finished"
            seen = True
        if current:
            roles[index] = current
    if not seen:
        return None
    return roles


def _looks_header(texts: list[str]) -> bool:
    blob = " ".join(texts).casefold()
    return bool(re.search(r"\b(?:sku\s*#?|item\s*#?|finished\s*price)\b", blob))


def _dim_text(value: object) -> str:
    text = _as_text(value)
    if not text or text.startswith("="):
        return ""
    if re.search(r"[A-Za-z]", text) and not re.search(r"\d", text):
        return ""
    if re.search(r"\d", text) and '"' not in text and "″" not in text and not re.search(r"[A-Za-z]", text):
        return f'{text}"'
    return text


def _parse_sharp_sheet(ws, master: dict[str, list], factor: Decimal, options_factor: Decimal, multiplier: float) -> list[ProcessedRow]:
    max_col = min(ws.max_column or 1, 28)
    owner = _merge_owner(ws, max_col)
    out: list[ProcessedRow] = []
    banners: dict[int, str] = {}
    labels: dict[int, str] = {}
    dim_indexes: list[int] = []
    wood_index: int | None = None
    header: list[str] | None = None
    for row_index, row in enumerate(ws.iter_rows(max_col=max_col), start=1):
        values = []
        for col_index, cell in enumerate(row, start=1):
            value = _unwrap(cell.value)
            if value is None:
                value = _unwrap(owner.get((row_index, col_index)))
            values.append(value)
        texts = [_as_text(value) for value in values]
        banner = _banner_row(texts)
        if banner is not None and not _looks_header(texts):
            banners = banner
            continue
        if _looks_header(texts):
            labels = _header_labels(values)
            dim_indexes = [
                index
                for index, text in enumerate(texts)
                if re.fullmatch(r"width|depth|height|length", text, re.I)
            ]
            wood_index = next(
                (index for index, text in enumerate(texts) if re.fullmatch(r"wood", text, re.I)),
                None,
            )
            header = None
            continue
        priced_row = any(
            isinstance(value, str)
            and value.startswith("=")
            and re.search(r"Mark_Up|Control!|options_markup", value, re.I)
            for value in values
        )
        code = _code(values[0] if values else None, priced_row=priced_row)
        note_formula = next(
            (
                value
                for value in values
                if isinstance(value, str) and value.startswith('="')
            ),
            None,
        )
        if note_formula:
            match = re.match(
                r'^="(?P<head>.*)"\s*&\s*ROUND\((?P<amt>\d+(?:\.\d+)?)\s*\*\s*options_markup\s*,\s*0\)\s*&\s*"(?P<tail>.*)"\s*$',
                note_formula.strip(),
                re.I,
            )
            if match:
                amount = _round_half_up(Decimal(match.group("amt")) * options_factor)
                _emit_note(
                    out,
                    f'{match.group("head")}{amount}{match.group("tail")}',
                    multiplier,
                )
                header = None
                continue
        if not code:
            bits: list[str] = []
            has_formula = any(isinstance(value, str) and value.startswith("=") for value in values)
            for value in values:
                if isinstance(value, str) and value.startswith("="):
                    amount = _sharp_price(ws, value, "", master, factor, options_factor)
                    if amount is not None and amount > 0:
                        bits.append(f"${amount}")
                    continue
                if _is_number(value):
                    if _positive(value) and not has_formula:
                        bits.append(f"${_as_text(value)}")
                    continue
                text = _as_text(value)
                if not text or text == "0" or text.startswith("="):
                    continue
                if re.fullmatch(r"other wood species available", text, re.I):
                    continue
                if bits and bits[-1] == text:
                    continue
                bits.append(text)
            note = " ".join(bits)
            if note and not re.fullmatch(r"standard features", note, re.I):
                header = None
                _emit_note(out, note, multiplier)
            continue
        pairs: list[tuple[str, Decimal]] = []
        wood_cell = ""
        if wood_index is not None and wood_index < len(values):
            wood_cell = _as_text(values[wood_index])
        for index, label in labels.items():
            if index >= len(values):
                continue
            if banners.get(index) == "unfinished":
                continue
            if index == wood_index:
                continue
            amount = _sharp_price(ws, values[index], code, master, factor, options_factor)
            if amount is None or amount <= 0:
                continue
            shown = label
            if _is_finished_price_label(label) or label.casefold() == "finished":
                shown = "Price"
            pairs.append((shown, amount))
        if not pairs:
            continue
        shown_labels = [label for label, _amount in pairs]
        if header != shown_labels:
            header = shown_labels
            out.append(ProcessedRow(RowKind.WIDE, ["Item", "Description", "Dimensions", *shown_labels]))
        raw_desc = values[1] if len(values) > 1 else ""
        if isinstance(raw_desc, str) and raw_desc.startswith("="):
            raw_desc = _sharp_master_text(master, code, raw_desc)
        desc = customer_text(_as_text(raw_desc), multiplier)
        if wood_cell and wood_cell.casefold() not in desc.casefold():
            desc = f"{desc} — {wood_cell}" if desc else wood_cell
        dim_parts: list[str] = []
        for index in dim_indexes:
            if index >= len(values):
                continue
            raw_dim = values[index]
            if isinstance(raw_dim, str) and raw_dim.startswith("="):
                raw_dim = _sharp_master_text(master, code, raw_dim)
            bit = _dim_text(raw_dim)
            if bit:
                dim_parts.append(bit)
        dims = customer_text(" x ".join(dim_parts), multiplier)
        shown = [_money(amount, multiplier) for _label, amount in pairs]
        out.append(ProcessedRow(RowKind.WIDE, [code, desc, dims, *shown]))
    if not any(row.kind == RowKind.WIDE and row.cells and row.cells[0] != "Item" for row in out):
        return []
    return out


def _cover_lines(values) -> list[str]:
    """One cover column. A cell that already has line breaks stays one note per line."""
    lines: list[str] = []
    pending: list[str] = []

    def flush() -> None:
        if pending:
            lines.append(" ".join(pending))
            pending.clear()

    def attach_same_price() -> None:
        if pending:
            pending[-1] = f"{pending[-1]} — Same Price"
        elif lines:
            lines[-1] = f"{lines[-1]} — Same Price"

    for value in values:
        percent = _percent_number(value)
        if percent:
            pending.append(percent)
            continue
        if _positive(value) and not isinstance(value, str):
            pending.append(f"${_as_text(value)}")
            continue
        if isinstance(value, str) and "\n" in value:
            flush()
            for part in value.splitlines():
                text = _as_text(part)
                if not text or text.startswith("="):
                    continue
                if text.casefold() == "same price":
                    attach_same_price()
                elif re.search(r"\blist price\b|\bmore than\b", text, re.I) or re.fullmatch(
                    r"\(?unless listed differently\)?", text, re.I
                ):
                    continue
                else:
                    lines.append(text)
            continue
        text = _as_text(value)
        if not text or text.startswith("="):
            continue
        if text.casefold() == "same price":
            attach_same_price()
            continue
        # A derivation note shares the species row. Keep the species; drop the note.
        if re.search(r"\blist price\b|\bmore than\b", text, re.I) or re.fullmatch(
            r"\(?unless listed differently\)?", text, re.I
        ):
            flush()
            continue
        pending.append(text)
    flush()
    return lines


def _sharp_species_list(text: str) -> bool:
    """A cover line that only names woods. The price note beside it is dropped."""
    folded = text.casefold().strip()
    if not folded or folded == "other woods":
        return folded == "other woods"
    if "same price" in folded or "wood species" in folded:
        return False
    if re.search(
        r"\b(?:collection|bed|table|chair|dresser|note|add|price|finish)\b",
        folded,
    ):
        return False
    return bool(_SPECIES_RE.search(text))


def _label_other_woods(lines: list[str]) -> list[str]:
    """Name the wood groups whose price relationship was not kept."""
    labeled: list[str] = []
    armed = False
    inserted = False
    for line in lines:
        if "same price" in line.casefold():
            armed = True
            labeled.append(line)
            continue
        if armed and not inserted and _sharp_species_list(line) and line.casefold().strip() != "other woods":
            labeled.append("Other woods")
            inserted = True
        labeled.append(line)
    return labeled


def _parse_sharp_cover(ws, multiplier: float) -> list[ProcessedRow]:
    """Read each cover column fully so finish labels stay with finishes."""
    out: list[ProcessedRow] = []
    started = False
    left_lines: list[str] = []
    right_lines: list[str] = []
    max_col = min(ws.max_column or 1, 8)
    for row in ws.iter_rows(max_col=max_col):
        values = [_unwrap(cell.value) for cell in row]
        texts = [_as_text(value) for value in values]
        blob = " ".join(text for text in texts if text)
        if re.search(r"special pricing notes", blob, re.I):
            started = True
        if not started or not blob:
            continue
        left_lines.extend(_cover_lines(values[:4]))
        right_lines.extend(_cover_lines(values[4:8]))
    for line in left_lines + _label_other_woods(right_lines):
        _emit_note(out, line, multiplier)
    return out


def _parse_sharp(path: Path, multiplier: float) -> list[ProcessedRow]:
    wb = _load(path)
    try:
        factor = _sharp_factor(wb) or _ONE
        options_factor = _sharp_options_factor(wb)
        master_ws = _sheet(wb, "Master in progress")
        master = _master_by_code(master_ws) if master_ws is not None else {}
        out: list[ProcessedRow] = []
        skip = {"control", "index", "letter", "master in progress", "pricing", "notes_1"}
        for name in wb.sheetnames:
            ws = wb[name]
            if ws.sheet_state != "visible":
                continue
            if name.casefold() in skip:
                continue
            if name.casefold() == "cover":
                notes = _parse_sharp_cover(ws, multiplier)
                if notes:
                    out.append(ProcessedRow(RowKind.SUBHEAD, ["Pricing notes"]))
                    out.extend(notes)
                continue
            block = _parse_sharp_sheet(ws, master, factor, options_factor, multiplier)
            if not block:
                continue
            first = next((row.cells[0] for row in block if row.cells), "")
            if name.casefold() not in first.casefold():
                out.append(ProcessedRow(RowKind.SUBHEAD, [name]))
            out.extend(block)
        return out
    finally:
        wb.close()


def _is_group_heading(text: str) -> bool:
    if not text or "$" in text or "%" in text:
        return False
    if len(text) > 120 or ":" in text:
        return False
    # A comma in a long or punctuated line is a sentence, not a table title.
    if "," in text and ("." in text or len(text) > 80):
        return False
    folded = text.casefold()
    if folded.startswith("when ") or "percentage" in folded:
        return False
    if folded in {"item", "item #", "sku", "sku #", "description"}:
        return False
    if re.search(r"\b(?:is|are|standard|same price)\b", text, re.I):
        return False
    if re.search(r"\b(?:special features|notes?|includes|deduct)\b", text, re.I):
        return False
    return True


def _lead_note(text: str) -> bool:
    """A one-line label that introduces the next table, not a closing remark."""
    if not text or len(text) > 160:
        return False
    if _sharp_species_list(text):
        return False
    folded = text.casefold()
    if folded.startswith("when ") or "special features" in folded:
        return False
    return True


def _sharp_table_heading(text: str) -> bool:
    """Collection titles stay with the next table. Feature lines do not."""
    if not text or "$" in text or "%" in text:
        return False
    if _sharp_species_list(text):
        return False
    folded = text.casefold().strip()
    if "other wood" in folded or "same price" in folded:
        return False
    if re.search(r"\b(?:slides|pulls|construction|features|joinery|hinges|legs)\b", folded):
        return False
    if re.search(r"\b(?:collection|beds?)\b", folded) and len(text) <= 90:
        return True
    return _is_group_heading(text) and len(text) <= 42


def _schrock_table_heading(text: str) -> bool:
    folded = text.casefold().strip()
    if "collection" in folded and "$" not in text and len(text) <= 120:
        return True
    if folded in {"standard options", "customization", "quick ship", "storage beds", "all items", "select series"}:
        return True
    return _is_group_heading(text)


def _keep_headings_with_tables(rows: list[ProcessedRow], heading=None) -> list[ProcessedRow]:
    """Put a group title on the following table so it is not left on the previous page.

    Short notes between that title and the table stay with it. A closing note
    that follows the previous table, with no title after it, stays put.
    """
    leads_table: set[int] = set()
    index = 0
    while index < len(rows):
        if rows[index].kind != RowKind.WIDE:
            index += 1
            continue
        cursor = index - 1
        passed_heading = False
        while cursor >= 0:
            row = rows[cursor]
            if row.kind == RowKind.BLANK:
                cursor -= 1
                continue
            if row.kind not in (RowKind.SUBHEAD, RowKind.PROSE):
                break
            text = row.cells[0] if row.cells else ""
            if (heading or _is_group_heading)(text):
                leads_table.add(cursor)
                passed_heading = True
                cursor -= 1
                continue
            if passed_heading or not _lead_note(text):
                break
            cursor -= 1
        while index < len(rows) and rows[index].kind == RowKind.WIDE:
            index += 1
    converted: list[ProcessedRow] = []
    for cursor, row in enumerate(rows):
        if cursor in leads_table:
            converted.append(ProcessedRow(RowKind.SECTION, list(row.cells)))
        else:
            converted.append(row)
    return converted


def _merge_paths(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
    parse_file,
    heading=None,
) -> ViztechBuildResult:
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in sorted(paths, key=lambda item: item.name.casefold()):
        basis = detect_basis(path, builder_name)
        applied = multiplier if basis == "wholesale" else 1.0
        if basis != "wholesale":
            warnings.append(
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
        label = section_title_from_path(path)
        # "Price list" is only the filename. Sheet titles carry these two books.
        generic = label.casefold() == "price list" and normalize_builder_name(builder_name).casefold() in {
            "schrock's furniture",
            "sharp run wood",
        }
        if not generic:
            all_rows.append(ProcessedRow(RowKind.SECTION, [label]))
        parsed = parse_file(path, applied)
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(
        collapse_blank_rows(_keep_headings_with_tables(all_rows, heading=heading)),
        [],
        [],
        warnings,
    )


def merge_builder_files(
    paths: list[Path], *, builder_name: str, multiplier: float
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    parsers = {
        "sandtree heirloom furniture": _parse_sandtree,
        "schrock's furniture": _parse_schrock,
        "sharp run wood": _parse_sharp,
    }
    parser = parsers.get(key)
    if parser is None:
        return ViztechBuildResult([], [], [], [f"No day20261207 handler for {builder_name}"])
    headings = {
        "schrock's furniture": _schrock_table_heading,
        "sharp run wood": _sharp_table_heading,
    }
    return _merge_paths(
        paths,
        builder_name=builder_name,
        multiplier=multiplier,
        parse_file=parser,
        heading=headings.get(key),
    )
