"""Day-pack (2026-12-06) Viztech parse rules.

Prestige Furniture, Quad M Rustics, Quality Fabrications, Rainbow Bedding,
and Rock Country Furniture. Day-specific parsing lives here so the shared
engine stays a dispatch hook.

Finished wholesale only. Retail is ceil(finished x multiplier) with Decimal.
One wood is never priced from another. A markup box that is not the vendor's
wholesale setting is not a price source. When that setting cannot be
confirmed, no prices are published and the multiplier is not applied.

Rainbow Bedding is recognized so its date is explicit. The live catalog is
newer, so this pack does not publish a Rainbow book.

Rock Country collections that are unfinished with no finish upcharge are not
priced. Mobile Murphy's finished wholesale is that wood's own unfinished
price plus the category-1 finish for that size.
"""

from __future__ import annotations

import re
from datetime import date as _date_cls
from decimal import Decimal, ROUND_UP
from pathlib import Path

import openpyxl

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
from scripts.viztech_book import ViztechBuildResult

DAY20261206_PROFILE_BUILDERS = frozenset(
    {
        "Prestige Furniture",
        "Quad M Rustics",
        "Quality Fabrications",
        "Rainbow Bedding",
        "Rock Country Furniture",
    }
)

PRESTIGE_NOTE = (
    "Nov 25, 2026 update had no price changes; Rustic Walnut added."
)

_ROCK_ORDER = (
    ("murphy", "Mobile Murphy's"),
    ("yukon", "Yukon"),
    ("legacy", "Legacy"),
    ("beaumont", "Beaumont"),
    ("youth", "Youth"),
    ("edgewood", "Edgewood"),
)

_MMDDYYYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{4})\.(?:xlsx|xls)$", re.I)
_MMDDYY_SUFFIX_RE = re.compile(r"_(\d{2})(\d{2})(\d{2})\.(?:xlsx|xls)$", re.I)
_MONTH_YEAR_RE = re.compile(
    r"(January|February|March|April|May|June|July|August|September|"
    r"October|November|December)\s*(20\d{2})",
    re.I,
)
_ROUND_SRC_RE = re.compile(
    r"^=ROUND\(\$?([A-Z]{1,3})\$?(\d+)\*\((?:1\+)?(?:'[^']+'!|MARKUP!)\$?[A-Z]+\$?\d+\),0\)$",
    re.I,
)
_TIMES_MARKUP_RE = re.compile(
    r"^=\$?([A-Z]{1,3})\$?(\d+)\*(?:MARKUP!\$B\$\d+|MARKUP)$",
    re.I,
)
_COST_PERCENT_RE = re.compile(
    r"\badd\s+(\d+(?:\.\d+)?)\s*%\s+to\s+(?:the\s+)?(?:standard\s+)?costs?\b",
    re.I,
)
_WOOD_DERIVE_LINE_RE = re.compile(
    r"^[A-Za-z][A-Za-z &'./-]{0,40}\buse\b.+\bprices?\b",
    re.I,
)
_WOOD_DERIVE_CLAUSE_RE = re.compile(
    r"\s*[-–—:]?\s*\buse\b.{0,80}\bprices?\b\.?",
    re.I,
)
_ONLY_PERIOD_RE = re.compile(r"(\b[Oo]nly)\.$")
# A short capitalized token at the end of a line is an abbreviation, not a sentence.
_TRAILING_ABBREV_RE = re.compile(r"\b([A-Z][a-z]{2,5})\.$")
_ESTIMATE_RANGE_RE = re.compile(r"\$\s*\d[\d,]*(?:\.\d+)?\s*[-–]\s*\$\s*\d")
_YARD_RE = re.compile(r"\d\s*(?:yd|yds|yards?)\b", re.I)
_SPAN_UNIT_RE = re.compile(r"add(?:\s+per\s+[\w/]+)?", re.I)
_DIM_TEXT_RE = re.compile(r"\d|\"|'|½|¼|¾|⅓|⅔|⅛")
_FORBIDDEN_LINE_RE = re.compile(r"\b(?:password|https?://|www\.)|\bviztech\b", re.I)
_PRICE_LIST_LINE_RE = re.compile(
    r"price\s*list|prices?\s+effective|table\s+of\s+contents",
    re.I,
)
_CODE_RE = re.compile(r"^(?:[A-Z]{1,5}-?\d|\d{3,4}-\d)", re.I)
_ITEM_HDR_RE = re.compile(r"^item\s*#?$|^item\s*number$", re.I)
_ROCK_CODE_RE = re.compile(r"^[A-Z]{1,5}(?:-[A-Z0-9\"']+)+$", re.I)
_MONEY_TEXT_RE = re.compile(r"\$(\d+(?:\.\d+)?)")
_DIM_RE = re.compile(r"\d")
_ONE = Decimal("1")
_ZERO = Decimal("0")
_FACTOR_DUST = Decimal("0.0000001")
_FINISH_INCLUDED = "Category 1 finish included."
# Workbook cells split "Yardage" / "Needed" across lines; joined labels must not
# show a comma. Narrow no-break space keeps a unique test literal off workbooks.
_QF_YARDAGE_HDR = "Yardage\u202fNeeded"
QUAD_M_TABLE_BANNER_COUNT = 46
QUAD_M_WOOD_SPECIES_LINE_COUNT = 11
QUAD_M_DECOR_TITLE_COUNT = 2
QUAD_PULL_NOTE_PREFIXES = (
    "Country Classic:",
    "Yellowstone:",
    "Grand Canyon:",
    "Hidden Canyon:",
    "Appalachian:",
)
_DECOR_TABLE_TITLE = "D\u00c9COR"


def quad_m_decor_title_count(pdf_text: str) -> int:
    return (pdf_text or "").count(_DECOR_TABLE_TITLE)


def _quad_species_prose(text: str) -> ProcessedRow:
    """Prose row (not SUBHEAD) so Yellowstone tables stay on the same page."""
    return ProcessedRow(RowKind.PROSE, [text])


def build_quad_m_retail_pdf_processed(
    processed: list[ProcessedRow],
    *,
    builder_name: str,
    updated: str,
    output_path: Path,
    **kwargs: object,
) -> int:
    """Build Quad M PDF with local 9.2pt Helvetica-Bold Wood Species paragraphs."""
    from contextlib import contextmanager

    import scripts.pdf_builder as pdf_builder
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Spacer

    from scripts.dealer_terms import filter_prose_cells, is_dealer_terms_text
    from scripts.pdf_plain_text import escape_for_paragraph_markup

    species_pt = 8 + 1.2

    @contextmanager
    def _quad_species_pdf_layout():
        orig_p = pdf_builder._p
        orig_prose = pdf_builder._prose_flowables

        def _species_style(parent):
            return ParagraphStyle(
                "quadMWoodSpecies",
                parent=parent,
                fontName="Helvetica-Bold",
                fontSize=species_pt,
                leading=species_pt + 1.8,
                spaceBefore=1,
                spaceAfter=1,
            )

        def _p_quad_species(text: str, style):
            plain = clean_pdf_plain_text(text)
            assert_no_approx(plain)
            if is_wood_species_banner(plain):
                inner = escape_for_paragraph_markup(plain, bold=False)
                return Paragraph(inner, _species_style(style))
            return orig_p(text, style)

        def _prose_quad_species(cells: list, body):
            parts = filter_prose_cells(cells)
            if not parts:
                return []
            flow: list = []
            for part in parts:
                if is_dealer_terms_text(part):
                    continue
                flow.append(_p_quad_species(part, body))
                gap = 1 if is_wood_species_banner(clean_pdf_plain_text(part)) else 3
                flow.append(Spacer(1, gap))
            return flow

        pdf_builder._p = _p_quad_species
        pdf_builder._prose_flowables = _prose_quad_species
        try:
            yield
        finally:
            pdf_builder._p = orig_p
            pdf_builder._prose_flowables = orig_prose

    with _quad_species_pdf_layout():
        return pdf_builder.build_retail_pdf_processed(
            processed,
            builder_name=builder_name,
            updated=updated,
            output_path=output_path,
            **kwargs,
        )


def normalize_builder_name(name: str) -> str:
    n = (name or "").strip().lstrip("@")
    return n.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')


def is_day_pack_builder(builder_name: str) -> bool:
    return (
        normalize_builder_name(builder_name).casefold()
        in {n.casefold() for n in DAY20261206_PROFILE_BUILDERS}
    )


def uses_compact_first_page(builder_name: str) -> bool:
    return False


def index_note(builder_name: str) -> str | None:
    if normalize_builder_name(builder_name).casefold() == "prestige furniture":
        return PRESTIGE_NOTE
    return None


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
    return re.sub(r"[ \t]+", " ", text).strip()


def _factor_is(value: object, target: Decimal) -> bool:
    return _is_number(value) and abs(Decimal(str(value)) - target) <= _FACTOR_DUST


def _header_label(value: object) -> str:
    raw = "" if value is None else str(value).replace("\u00a0", " ")
    lines = [re.sub(r"\s+", " ", part).strip(" ,/") for part in raw.splitlines()]
    lines = [part for part in lines if part]
    merged: list[str] = []
    for line in lines:
        if merged and line.casefold() in {"upcharge", "up charge"}:
            merged[-1] = f"{merged[-1]} {line}"
        else:
            merged.append(line)
    return ", ".join(merged)


def _yardage_column_label(label: str) -> str:
    folded = re.sub(r"[\s,]+", " ", (label or "")).casefold()
    if "yardage" in folded and "needed" in folded:
        return _QF_YARDAGE_HDR
    return label


def _demath_bold(text: str) -> str:
    out: list[str] = []
    for ch in text:
        code = ord(ch)
        if 0x1D400 <= code <= 0x1D419:
            out.append(chr(code - 0x1D400 + ord("A")))
        elif 0x1D41A <= code <= 0x1D433:
            out.append(chr(code - 0x1D41A + ord("a")))
        elif 0x1D7CE <= code <= 0x1D7D7:
            out.append(chr(code - 0x1D7CE + ord("0")))
        else:
            out.append(ch)
    return "".join(out)


def is_wood_species_banner(text: str) -> bool:
    plain = _demath_bold(text or "")
    return plain.casefold().startswith("wood species")


def _plain(text: str) -> str:
    cleaned = clean_pdf_plain_text(text or "")
    cleaned = cleaned.replace("\u2019", "'").replace("\u2018", "'")
    cleaned = cleaned.replace("\n", " ")
    return re.sub(r"\s+", " ", cleaned).strip()


def _is_street_text(text: str) -> bool:
    return bool(STREET_LINE_RE.search(text or ""))


def _strip_wood_derivation(text: str) -> str:
    """Drop notes that price one wood from another. Keep the rest of a sentence."""
    compact = re.sub(r"\s+", " ", text).strip()
    if not compact:
        return ""
    if _WOOD_DERIVE_LINE_RE.match(compact) and len(compact) <= 80:
        return ""
    return _WOOD_DERIVE_CLAUSE_RE.sub("", compact).strip(" -–—")


def _retail_dollars_in_text(text: str, multiplier: float) -> str:
    def _repl(match: re.Match[str]) -> str:
        whole = match.group(1).replace(",", "")
        cents = match.group(2)
        amount = Decimal(whole) if not cents else Decimal(f"{whole}.{cents}")
        if amount <= 0:
            return match.group(0)
        return f"${retail_from_amount(amount, multiplier):,}"

    retailed = DOLLAR_RE.sub(_repl, text)
    return re.sub(r"(\d)\s*-\s*(\$)", r"\1 - \2", retailed)


def customer_text(text: str, multiplier: float) -> str:
    """Retail wording. Drops dealer, contact, and unfinished-only language."""
    if not text or not str(text).strip():
        return ""
    raw = _plain(str(text))
    trailing_abbrev = _TRAILING_ABBREV_RE.search(raw)
    raw = _strip_wood_derivation(raw)
    if not raw or _PRICE_LIST_LINE_RE.search(raw):
        return ""
    if re.search(r"wholesale|\bdealers?\b|call\s+for|\bcontact\b|\bfax\b", raw, re.I):
        return ""
    cleaned = drop_unfinished_note_text(raw)
    if not cleaned:
        return ""
    cleaned = _COST_PERCENT_RE.sub(lambda m: f"+{m.group(1)}%", cleaned)
    cleaned = re.sub(r"\bcosts?\b", "price", cleaned, flags=re.I)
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
        or _is_street_text(cleaned)
    ):
        return ""
    cleaned = strip_call_for_contact_phrases(cleaned)
    cleaned = re.sub(r"wholesale", "", cleaned, flags=re.I)
    cleaned = re.sub(r"dealers?", "", cleaned, flags=re.I)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;/-")
    if not cleaned or is_dealer_terms_text(cleaned):
        return ""
    if re.search(r"call\s+for|wholesale|dealer|\bfax\b|\bcontact\b", cleaned, re.I):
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
    # Shared phrase cleanup drops every trailing period, including abbreviations.
    if (
        trailing_abbrev
        and cleaned.endswith(trailing_abbrev.group(1))
        and not cleaned.endswith(".")
    ):
        cleaned = f"{cleaned}."
    cleaned = _ONLY_PERIOD_RE.sub(r"\1", cleaned)
    if not cleaned:
        return ""
    assert_no_approx(cleaned)
    return cleaned


def _subhead_or_prose(text: str) -> ProcessedRow:
    folded = text.casefold().rstrip(" .")
    if text.casefold().startswith("wood species:"):
        return _quad_species_prose(text)
    if re.search(r"\bN/A\b", text, re.I):
        return ProcessedRow(RowKind.PROSE, [text])
    if folded.endswith("information") and len(text) >= 20:
        return ProcessedRow(RowKind.SUBHEAD, [text])
    if (
        len(text) <= 48
        and "$" not in text
        and "%" not in text
        and not re.search(
            r"\b(?:if|specify|please|price|with|option|available|included|add|use)\b",
            text,
            re.I,
        )
    ):
        return ProcessedRow(RowKind.SUBHEAD, [text])
    return ProcessedRow(RowKind.PROSE, [text])


def _collection_short_name(title: str) -> str:
    bit = title.strip()
    if "collection" in bit.casefold():
        bit = re.sub(r"\s+collection\s*$", "", bit, flags=re.I).strip()
    if bit.isupper():
        return bit.title()
    return bit


def _last_collection_section(rows: list[ProcessedRow]) -> str:
    for row in reversed(rows):
        if row.kind == RowKind.SECTION and row.cells:
            title = row.cells[0]
            if _is_collection_heading(title):
                return title
    return ""


def _is_collection_heading(text: str) -> bool:
    """A collection title is drawn on the table that follows it.

    Only titles that name a collection. Other short labels stay notes, so a
    narrow table is not forced onto its own page.
    """
    folded = text.casefold()
    if "wood species" in folded or "$" in text:
        return False
    return "collection" in folded and len(text) <= 60


def _series_heading(text: str) -> bool:
    return bool(re.fullmatch(r"\d{3,4}\s+series", text.strip(), re.I))


def _category_heading(text: str) -> bool:
    """A product-group title that must replace the previous table banner.

    Collection names are handled separately. Short all-caps labels such as
    upgrades stay notes so they do not steal the collection banner.
    """
    if _series_heading(text):
        return True
    letters = [ch for ch in text if ch.isalpha()]
    if len(letters) < 4 or len(text) > 40 or "$" in text or re.search(r"\d", text):
        return False
    if not all(ch.isupper() for ch in letters):
        return False
    folded = text.casefold().strip()
    if folded in {"upgrades", "upgrade"} or "wood species" in folded or "collection" in folded:
        return False
    return True


def _is_published_dimension(label: str) -> bool:
    """A size column besides W/L/D/H, such as a top size."""
    folded = re.sub(r"\s+", " ", label).strip().casefold()
    if folded in {"w", "l", "d", "h", "size", "price", "description", "item"}:
        return False
    return bool(re.search(r"\bsize\b", folded))


def _is_dimension_text(text: str) -> bool:
    return bool(text) and bool(re.search(r"\d", text)) and bool(re.search(r"[x×\"]|'", text, re.I))


def _fit_header_label(label: str, *, limit: float = 28.0) -> str:
    """Wrap a header at spaces and at hyphens that are already in the word.

    A price column is at least 0.48in, so a bold word of about 31pt still
    sits inside it. A wider word has to lead the label: shared layout sizes
    the column from the first line and will not break a word. ``limit`` is
    kept so existing callers stay valid; words are not cut to it.
    """
    del limit
    from reportlab.pdfbase.pdfmetrics import stringWidth

    raw = label.replace("\n", " ").strip()
    tokens: list[str] = []
    for piece in raw.split():
        # A hyphen that is already in a too-wide token is a legal break.
        bare = piece.strip("-")
        if "-" in bare and stringWidth(piece, "Helvetica-Bold", 8.0) > 31.0:
            bits = [bit for bit in piece.split("-") if bit]
            for index, bit in enumerate(bits):
                tokens.append(bit + ("-" if index < len(bits) - 1 else ""))
        else:
            tokens.append(piece)
    tokens = [token for token in tokens if token]
    if len(tokens) <= 1:
        return tokens[0] if tokens else label

    def _bold(text: str) -> float:
        return stringWidth(text, "Helvetica-Bold", 8.0)

    def _reg(text: str) -> float:
        return stringWidth(text, "Helvetica", 8.0)

    # Inside a 0.48in column after 3pt of padding on each side.
    fits_price_col = 31.0
    widest = max(tokens, key=_bold)
    if _bold(widest) <= fits_price_col:
        return " ".join(tokens)

    def _gap(text: str) -> float:
        return _bold(text) - _reg(text)

    def _covers(first: str) -> bool:
        # regular(first) + 8pt is the column; 3pt pad keeps the word in the cell.
        return _reg(first) >= _bold(widest) - 5.0 and _gap(first) < 6.5

    lines = list(tokens)
    guard = 0
    while len(lines) > 1 and not _covers(lines[0]) and guard < 8:
        guard += 1
        trial = f"{lines[0]} {lines[1]}".strip()
        # A bold/regular gap under 6.5pt still ends inside the next cell's padding.
        if _gap(trial) >= 6.5 or _reg(trial) > 130:
            break
        lines[0] = trial
        del lines[1]
    if not _covers(lines[0]):
        rest = [token for token in tokens if token != widest]
        lines = [widest, *rest]
    if len(lines) > 2:
        # Short words share a line when they still fit the column the first line opened.
        budget = _reg(lines[0]) + 2
        packed = [lines[0]]
        current = ""
        for token in lines[1:]:
            trial = f"{current} {token}".strip()
            if current and (_bold(trial) > budget or _gap(trial) >= 6.5):
                packed.append(current)
                current = token
            else:
                current = trial
        if current:
            packed.append(current)
        lines = packed
    if len(lines) == 1:
        return lines[0]
    return "\n".join(lines)


def _load(path: Path):
    return openpyxl.load_workbook(path, data_only=False)


def _sheet_map(path: Path) -> dict[str, object]:
    wb = _load(path)
    return {name.casefold(): name for name in wb.sheetnames}, wb


def _resolve_amount(ws, value: object) -> Decimal | None:
    """Wholesale from a display cell.

    A formula is used only when it points at one numeric cell. Sums and
    other formulas are derived and are not prices.
    """
    if isinstance(value, str) and value.startswith("="):
        compact = re.sub(r"\s+", "", value)
        match = _ROUND_SRC_RE.match(compact) or _TIMES_MARKUP_RE.match(compact)
        if not match:
            return None
        source = ws[f"{match.group(1).upper()}{match.group(2)}"].value
        if isinstance(source, str) or not _positive(source):
            return None
        return Decimal(str(source))
    if _positive(value):
        return Decimal(str(value))
    return None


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


def _iter_sheet_text(path: Path):
    suffix = path.suffix.lower()
    if suffix == ".xls":
        import xlrd

        book = xlrd.open_workbook(str(path))
        for name in book.sheet_names():
            sheet = book.sheet_by_name(name)
            for r in range(min(sheet.nrows, 80)):
                for c in range(min(sheet.ncols, 16)):
                    cell = sheet.cell(r, c)
                    if cell.ctype == xlrd.XL_CELL_TEXT and str(cell.value).strip():
                        yield str(cell.value)
        return
    wb = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            for row in ws.iter_rows(max_row=80, max_col=16):
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.strip() and not cell.value.startswith("="):
                        yield cell.value
    finally:
        wb.close()


def infer_for_viztech_files(files: list[Path]) -> _date_cls | None:
    """Newest of a printed date, MMDDYYYY, MMDDYY, MMYY, or MonthYYYY.

    A bare catalog year does not replace a more specific stamp. An 8-digit
    stamp is not also read as a month stamp.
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
        month_year = _MONTH_YEAR_RE.search(path.name)
        if month_year is not None:
            parsed_name = _price_list_date._month_day_year(
                month_year.group(1), 1, int(month_year.group(2))
            )
            if parsed_name is not None:
                found.append(parsed_name)
        named = _price_list_date._price_list_date_from_upload_name(path)
        if named is not None:
            found.append(named)
        try:
            texts = list(_iter_sheet_text(path))
        except Exception:
            texts = []
        for text in texts:
            parsed = _price_list_date.parse_price_list_phrase(text)
            if parsed is not None and not re.fullmatch(r"\s*20\d{2}\s*", text):
                found.append(parsed)
    return max(found) if found else None


def detect_basis(path: Path, builder_name: str) -> str:
    """Return wholesale, retail, or unknown before any multiplier is applied."""
    key = normalize_builder_name(builder_name).casefold()
    if key == "prestige furniture":
        return _detect_prestige(path)
    if key == "quad m rustics":
        return _detect_quad(path)
    if key == "quality fabrications":
        return _detect_quality(path)
    if key == "rock country furniture":
        return _detect_rock(path)
    if key == "rainbow bedding":
        return "wholesale"
    return "unknown"


def _detect_prestige(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "markup" not in names:
            return "unknown"
        if _factor_is(wb[names["markup"]]["A1"].value, _ONE):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_quad(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        if "markup" not in names:
            return "unknown"
        if _factor_is(wb[names["markup"]]["B12"].value, _ONE):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _detect_quality(path: Path) -> str:
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        sheet = names.get("mark up!")
        if sheet is None:
            return "unknown"
        ws = wb[sheet]
        if _factor_is(ws["D25"].value, _ZERO) and _factor_is(ws["D28"].value, _ZERO):
            return "wholesale"
        return "unknown"
    finally:
        wb.close()


def _rock_title(path: Path) -> str:
    folded = path.name.casefold()
    for token, title in _ROCK_ORDER:
        if token in folded:
            return title
    return "Price list"


def _rock_sort_key(path: Path) -> tuple[int, str]:
    wanted = ("yukon", "legacy", "beaumont", "murphy", "youth", "edgewood")
    folded = path.name.casefold()
    for index, token in enumerate(wanted):
        if token in folded:
            return (index, path.name)
    return (len(wanted), path.name)


def _workbook_matrices(path: Path) -> dict[str, list[list]]:
    if path.suffix.lower() == ".xlsx":
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            sheets: dict[str, list[list]] = {}
            for name in wb.sheetnames:
                sheets[name] = [
                    [cell.value for cell in row] for row in wb[name].iter_rows()
                ]
            return sheets
        finally:
            wb.close()
    import xlrd

    book = xlrd.open_workbook(str(path))
    try:
        sheets = {}
        for name in book.sheet_names():
            sheet = book.sheet_by_name(name)
            rows: list[list] = []
            for r in range(sheet.nrows):
                row = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
            sheets[name] = rows
        return sheets
    finally:
        book.release_resources()


def _markup_factor(rows: list[list]) -> object | None:
    for index, row in enumerate(rows[:-1]):
        for col, cell in enumerate(row):
            if isinstance(cell, str) and cell.strip().casefold() == "markup":
                below = rows[index + 1][col] if col < len(rows[index + 1]) else None
                if _is_number(below):
                    return below
    return None


def _detect_rock(path: Path) -> str:
    sheets = _workbook_matrices(path)
    markup_name = next((name for name in sheets if "markup" in name.casefold()), None)
    product_name = next((name for name in sheets if "markup" not in name.casefold()), None)
    if markup_name is None or product_name is None:
        return "unknown"
    rows = sheets[product_name]
    titled = any(
        isinstance(cell, str) and re.search(r"unfinished\s+price\s+list", cell, re.I)
        for row in rows[:15]
        for cell in row
    )
    factor = _markup_factor(sheets[markup_name])
    if titled and factor is not None and (
        _factor_is(factor, _ZERO) or _factor_is(factor, _ONE)
    ):
        return "wholesale"
    return "unknown"


def _emit_note(out: list[ProcessedRow], text: str, multiplier: float, seen: set[str]) -> None:
    bit = customer_text(text, multiplier)
    if not bit:
        return
    key = bit.casefold()
    if key in seen:
        return
    seen.add(key)
    out.append(_subhead_or_prose(bit))


def _parse_prestige(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Prestige Furniture") != "wholesale":
        return []
    wb = _load(path)
    try:
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        for name in wb.sheetnames:
            if name.casefold() == "markup":
                continue
            parsed = _parse_prestige_sheet(wb[name], name, multiplier, seen)
            out.extend(parsed)
        return out
    finally:
        wb.close()


def _parse_prestige_sheet(ws, sheet_name: str, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    header_row = None
    header_index = None
    for index, row in enumerate(ws.iter_rows(max_row=min(ws.max_row or 1, 8)), start=1):
        values = [cell.value for cell in row]
        if any(_ITEM_HDR_RE.match(_as_text(value)) for value in values[:2]):
            header_row = values
            header_index = index
            break
        if index == 1 and not any(_resolve_amount(ws, cell.value) for cell in row):
            header_row = values
            header_index = index
            break
    if header_row is None or header_index is None:
        return []
    item_col = 0
    if _ITEM_HDR_RE.match(_as_text(header_row[0]) if header_row else ""):
        desc_col = 1
        code_col: int | None = 0
    else:
        desc_col = 0
        code_col = None
    size_col = next(
        (
            index
            for index, value in enumerate(header_row)
            if _as_text(value).casefold() in {"size", "dimensions"}
        ),
        None,
    )
    skip_cols = {item_col, desc_col}
    if code_col is not None:
        skip_cols.add(code_col)
    if size_col is not None:
        skip_cols.add(size_col)
    labeled = [
        index
        for index, value in enumerate(header_row)
        if index not in skip_cols and _header_label(value)
    ]
    price_cols = []
    for col in labeled:
        for excel_row in range(header_index + 1, (ws.max_row or 1) + 1):
            if _resolve_amount(ws, ws.cell(excel_row, col + 1).value) is not None:
                price_cols.append(col)
                break
    if not price_cols:
        return []
    labels = [_header_label(header_row[col]) for col in price_cols]
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SUBHEAD, [_plain(sheet_name) or sheet_name])]
    header_open = False
    has_size = size_col is not None and any(
        _plain(_as_text(ws.cell(r, size_col + 1).value))
        for r in range(header_index + 1, (ws.max_row or 1) + 1)
    )

    def _open_header() -> None:
        nonlocal header_open
        if header_open:
            return
        header = []
        if code_col is not None:
            header.append("Item")
        header.append("Description")
        if has_size:
            header.append("Size")
        header.extend(labels)
        out.append(ProcessedRow(RowKind.WIDE, header))
        header_open = True

    for excel_row in range(header_index + 1, (ws.max_row or 1) + 1):
        amounts = [
            _resolve_amount(ws, ws.cell(excel_row, col + 1).value) for col in price_cols
        ]
        if any(amount is not None for amount in amounts):
            _open_header()
            code = _plain(_as_text(ws.cell(excel_row, code_col + 1).value)) if code_col is not None else ""
            desc = customer_text(_as_text(ws.cell(excel_row, desc_col + 1).value), multiplier)
            cells: list[str] = []
            if code_col is not None:
                cells.append(code)
            cells.append(desc)
            if has_size and size_col is not None:
                cells.append(_plain(_as_text(ws.cell(excel_row, size_col + 1).value)))
            cells.extend(_money(amount, multiplier) if amount is not None else "" for amount in amounts)
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        texts = [
            _as_text(ws.cell(excel_row, col).value)
            for col in range(1, min(ws.max_column or 1, 8) + 1)
            if _as_text(ws.cell(excel_row, col).value)
            and not str(ws.cell(excel_row, col).value).startswith("=")
        ]
        if not texts:
            continue
        if any(_ITEM_HDR_RE.match(text) for text in texts):
            continue
        note = texts[0]
        if re.search(r"\bspecify if you want\b", note, re.I):
            attached = customer_text(note, multiplier)
            if (
                attached
                and out
                and out[-1].kind == RowKind.WIDE
                and out[-1].cells
                and out[-1].cells[0] not in {"Item", "Description"}
            ):
                desc_at = 1 if len(out[-1].cells) > 1 else 0
                current = out[-1].cells[desc_at]
                if attached.casefold() not in current.casefold():
                    lead = attached[0].lower() + attached[1:]
                    out[-1].cells[desc_at] = f"{current} ({lead})"
            continue
        before = len(out)
        _emit_note(out, note, multiplier, seen)
        if len(out) > before:
            header_open = False
    if not any(row.kind == RowKind.WIDE for row in out):
        return []
    return out


def _second_item_column(ws) -> int | None:
    found: list[int] = []
    for row in ws.iter_rows(max_row=min(ws.max_row or 1, 30), max_col=ws.max_column or 1):
        for cell in row:
            if isinstance(cell.value, str) and _ITEM_HDR_RE.match(cell.value.strip()):
                if cell.column not in found:
                    found.append(cell.column)
    if len(found) >= 2:
        return found[1]
    return None


def _parse_quad(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Quad M Rustics") != "wholesale":
        return []
    wb = _load(path)
    try:
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        for name in wb.sheetnames:
            if name.casefold() == "markup":
                continue
            out.extend(_parse_quad_sheet(wb[name], multiplier, seen))
        return out
    finally:
        wb.close()


def _parse_quad_sheet(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    split = _second_item_column(ws)
    max_col = (split - 1) if split else (ws.max_column or 1)
    out: list[ProcessedRow] = []
    pending: list[list] = []
    header: dict | None = None
    block: list[dict] = []
    group_title = ""

    def _row_values(excel_row: int) -> list:
        return [ws.cell(excel_row, col).value for col in range(1, max_col + 1)]

    def _emit_local(text: str) -> None:
        nonlocal group_title
        bit = customer_text(text, multiplier)
        if not bit:
            return
        if out and out[-1].cells == [bit]:
            return
        if _is_collection_heading(bit):
            # Section titles are kept with the next table, including across a page break.
            group_title = ""
            out.append(ProcessedRow(RowKind.SECTION, [bit]))
            return
        if _category_heading(bit):
            # A new product group gets its own banner. Leaving the previous
            # collection title in place mislabels the tables that follow it.
            if _series_heading(bit) and group_title:
                titled = f"{group_title} - {bit}"
                if out and out[-1].kind == RowKind.SECTION and out[-1].cells == [group_title]:
                    out[-1] = ProcessedRow(RowKind.SECTION, [titled])
                else:
                    out.append(ProcessedRow(RowKind.SECTION, [titled]))
                return
            group_title = "" if _series_heading(bit) else bit
            out.append(ProcessedRow(RowKind.SECTION, [bit]))
            return
        if bit.casefold().startswith("wood species:"):
            out.append(_quad_species_prose(bit))
            return
        out.append(_subhead_or_prose(bit))

    def _covered_label(excel_row: int, col: int) -> str:
        def _clean(value: object) -> str:
            if value is None or _is_number(value):
                return ""
            text = _header_label(value)
            if not text or text.startswith("="):
                return ""
            return text

        direct = _clean(ws.cell(excel_row, col).value)
        if direct:
            return direct
        for merged in ws.merged_cells.ranges:
            if (
                merged.min_row <= excel_row <= merged.max_row
                and merged.min_col <= col <= merged.max_col
            ):
                return _clean(ws.cell(merged.min_row, merged.min_col).value)
        return ""

    def _column_resolves(col_index: int, start_row: int) -> bool:
        for row_no in range(start_row, (ws.max_row or 0) + 1):
            lead = _as_text(ws.cell(row_no, 1).value)
            if row_no != start_row and _ITEM_HDR_RE.match(lead):
                break
            if _resolve_amount(ws, ws.cell(row_no, col_index + 1).value) is not None:
                return True
        return False

    def _attach_wide(text: str) -> None:
        # ``text`` is already retail. Running it through customer_text again
        # multiplies a converted dollar a second time.
        bit = (text or "").strip()
        if not bit or not out or out[-1].kind != RowKind.WIDE:
            if bit:
                out.append(ProcessedRow(RowKind.PROSE, [bit]))
            return
        width = len(out[-1].cells)
        cells = [""] * width
        cells[1 if width > 1 else 0] = bit
        out.append(ProcessedRow(RowKind.WIDE, cells))

    def _compose_note(values: list) -> str:
        texts = [
            (index, _as_text(value))
            for index, value in enumerate(values)
            if _as_text(value) and not str(value).startswith("=")
        ]
        if not texts:
            return ""
        first = texts[0][1]
        if len(texts) >= 3 or "wood species" in first.casefold():
            return first
        if len(texts) == 2 and texts[1][0] >= 2:
            return f"{first}: {texts[1][1]}"
        return " ".join(text for _, text in texts)

    def _flush() -> None:
        nonlocal block
        if not block or header is None:
            block = []
            return
        price_cols = [
            col
            for col in header["price_cols"]
            if any(item["amounts"].get(col) is not None for item in block)
        ]
        if not price_cols:
            block = []
            return
        dim_show = [
            (col, label)
            for col, label in header.get("extra_dims", [])
            if any(_is_dimension_text(item["extras"].get(col, "")) for item in block)
        ]
        labels = [header["labels"].get(col) or "Price" for col in price_cols]
        out.append(
            ProcessedRow(
                RowKind.WIDE,
                ["Item", "Description", "Size", *[label for _col, label in dim_show], *labels],
            )
        )
        for item in block:
            cells = [item["code"], item["desc"], item["size"]]
            cells.extend(item["extras"].get(col, "") for col, _label in dim_show)
            cells.extend(
                _money(item["amounts"][col], multiplier) if item["amounts"].get(col) is not None else ""
                for col in price_cols
            )
            out.append(ProcessedRow(RowKind.WIDE, cells))
        block = []

    def _label_row(values: list) -> bool:
        code = _as_text(values[0]) if values else ""
        desc = _as_text(values[1]) if len(values) > 1 else ""
        if "wood species" in f"{code} {desc}".casefold():
            return True
        # A note such as "Bench Footboard / no extra charge" is not a column title.
        return not desc and not _CODE_RE.match(code)

    def _labels_from(rows: list[list], header_values: list) -> dict[int, str]:
        labels: dict[int, str] = {}
        usable = [row for row in rows if _label_row(row)]
        for values in usable[-1:] + [header_values]:
            for index, value in enumerate(values):
                label = _header_label(value)
                folded = label.casefold()
                if (
                    not label
                    or folded in {"item", "item #", "item#", "description", "w", "l", "d", "h"}
                    or folded == "price"
                ):
                    # A specific name above the grid wins over a generic PRICE cell.
                    if folded == "price" and index not in labels:
                        labels[index] = "Price"
                    continue
                if index >= 2:
                    labels[index] = label
        return labels

    mode = ""

    def _heading(text: str) -> str:
        folded = text.casefold()
        if "burl" in folded and "table" in folded:
            return "burl"
        if "antler" in folded and "lamp" in folded:
            return "antler"
        return ""

    def _next_kind(start_row: int) -> str:
        for row_no in range(start_row + 1, (ws.max_row or 0) + 1):
            vals = _row_values(row_no)
            lead = _as_text(vals[0]) if vals else ""
            if _ITEM_HDR_RE.match(lead):
                return "header"
            blob = " ".join(_as_text(value) for value in vals if _as_text(value))
            if not blob:
                continue
            if _heading(lead) or _is_collection_heading(blob):
                return "title"
            letters = [ch for ch in blob if ch.isalpha()]
            if letters and all(ch.isupper() for ch in letters) and len(blob) <= 48:
                return "title"
            return "other"
        return "end"

    def _next_collection_title(start_row: int) -> str:
        for row_no in range(start_row + 1, (ws.max_row or 0) + 1):
            vals = _row_values(row_no)
            lead = _as_text(vals[0]) if vals else ""
            if _ITEM_HDR_RE.match(lead):
                return ""
            blob = " ".join(_as_text(value) for value in vals if _as_text(value))
            if not blob:
                continue
            if _is_collection_heading(lead or blob):
                return lead if _is_collection_heading(lead) else blob
            return ""
        return ""

    for excel_row in range(1, (ws.max_row or 0) + 1):
        values = _row_values(excel_row)
        code = _as_text(values[0]) if values else ""
        title = code.strip()
        section = _heading(title) if title and not _CODE_RE.match(code) else ""
        if section in {"burl", "antler"}:
            # Estimate ranges are not finished prices. Real priced antler
            # items are rows with an item code and are kept above.
            _flush()
            mode = section
            continue
        if mode in {"burl", "antler"}:
            continue
        if _ITEM_HDR_RE.match(code):
            _flush()
            mode = ""
            dim_cols = [
                index
                for index, value in enumerate(values)
                if _as_text(value).casefold() in {"w", "l", "d", "h"}
            ]
            labels = _labels_from(pending, values)
            extra_dims = [
                (index, labels.pop(index))
                for index in sorted(labels)
                if _is_published_dimension(labels[index])
            ]
            for index in range(2, len(values)):
                if index in labels or index in dim_cols or any(index == col for col, _label in extra_dims):
                    continue
                label = _covered_label(excel_row, index + 1)
                folded = label.casefold()
                if (
                    not label
                    or folded in {"item", "item #", "item#", "description", "w", "l", "d", "h", "price"}
                    or _is_published_dimension(label)
                    or not _column_resolves(index, excel_row)
                ):
                    if label and _is_published_dimension(label) and not any(index == col for col, _name in extra_dims):
                        extra_dims.append((index, label))
                    continue
                if label.isupper():
                    label = label.title()
                # Wrap at spaces so a long price-column name stays a whole word.
                label = _fit_header_label(label)
                labels[index] = label
            price_cols = sorted(
                index for index in labels if index not in dim_cols and index >= 2
            )
            header = {
                "dim_cols": dim_cols,
                "labels": labels,
                "price_cols": price_cols,
                "extra_dims": extra_dims,
            }
            pending = []
            continue
        if header is not None and _CODE_RE.match(code):
            amounts = {
                col: _resolve_amount(ws, ws.cell(excel_row, col + 1).value)
                for col in header["price_cols"]
            }
            if not any(amount is not None for amount in amounts.values()):
                continue
            size_bits = [
                _plain(_as_text(values[col]))
                for col in header["dim_cols"]
                if col < len(values) and _plain(_as_text(values[col]))
            ]
            extras = {
                col: _plain(_as_text(values[col])) if col < len(values) else ""
                for col, _label in header.get("extra_dims", [])
            }
            block.append(
                {
                    "code": _plain(code),
                    "desc": customer_text(_as_text(values[1]) if len(values) > 1 else "", multiplier),
                    "size": " x ".join(size_bits),
                    "amounts": amounts,
                    "extras": extras,
                }
            )
            continue
        _flush()
        note_bits = []
        for index in range(min(2, len(values))):
            text = _as_text(values[index])
            if text and not str(values[index]).startswith("=") and not _ITEM_HDR_RE.match(text):
                note_bits.append(text)
        resolved = [
            amount
            for value in values
            if (amount := _resolve_amount(ws, value)) is not None
        ]
        if len(resolved) == 1 and note_bits:
            label = customer_text(" ".join(note_bits), multiplier)
            if label:
                out.append(
                    ProcessedRow(RowKind.PROSE, [f"{label}: {_money(resolved[0], multiplier)}"])
                )
            continue
        texts = [
            (index, _as_text(value))
            for index, value in enumerate(values)
            if _as_text(value) and not str(value).startswith("=")
        ]
        lead = [text for index, text in texts if index <= 1]
        joined = _compose_note(values) if lead else ""
        if joined and _ESTIMATE_RANGE_RE.search(joined):
            continue
        # A phrase in the description column plus a later cell is a charge note.
        # Cells that sit only above the price columns are the next header's labels.
        side_note = (
            len(texts) == 2
            and texts[0][0] <= 1
            and texts[1][0] >= 2
            and "wood species" not in texts[0][1].casefold()
        )
        if joined:
            cleaned = customer_text(joined, multiplier)
            follows_table = bool(out) and out[-1].kind == RowKind.WIDE
            # A price-column phrase stays on the table above it. A sentence
            # parked in front of the next title does too. A title for the next
            # grid does not.
            if (
                cleaned
                and re.search(r"\bshades?\b", cleaned, re.I)
                and re.search(r"\b(?:separately|extras|sold)\b", cleaned, re.I)
            ):
                out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
            elif (
                cleaned
                and follows_table
                and not _is_collection_heading(cleaned)
                and (side_note or _next_kind(excel_row) == "title")
            ):
                # Pull notes are sentences under the table, not a one-row grid.
                if re.search(r"\bpulls?\b", cleaned, re.I):
                    note = cleaned
                    next_collection = _next_collection_title(excel_row)
                    if next_collection:
                        prior = _last_collection_section(out)
                        if prior and prior.casefold() != next_collection.casefold():
                            note = f"{_collection_short_name(prior)}: {cleaned}"
                    out.append(ProcessedRow(RowKind.PROSE, [note]))
                else:
                    _attach_wide(cleaned)
            else:
                _emit_local(joined)
        pending.append(values)
    _flush()
    del seen
    return out


def _quality_header_row(values: list) -> bool:
    """A column-header row. Long sentences in column A are notes, not headers."""
    for index, value in enumerate(values[:12]):
        if index == 0:
            continue
        label = _header_label(value)
        if not label or len(label) > 80:
            continue
        folded = label.casefold()
        if folded in {"d", "w", "h", "price", "size"}:
            return True
        if any(token in folded for token in ("red oak", "yardage", "any wood", "upcharge")):
            return True
    return False


def _quality_header_has_dims(values: list) -> bool:
    return any(_header_label(value).casefold() in {"d", "w", "h"} for value in values[:12])


def _dims_only_header(values: list) -> bool:
    """A D/W/H line with no price labels. It retargets dimensions only."""
    saw = False
    for index, value in enumerate(values[:12]):
        if index == 0:
            continue
        label = _header_label(value)
        if not label:
            continue
        if label.casefold() not in {"d", "w", "h"}:
            return False
        saw = True
    return saw


def _looks_dim(text: str) -> bool:
    return bool(text) and bool(_DIM_TEXT_RE.search(text))


def _looks_yard(text: str) -> bool:
    return bool(_YARD_RE.search(text or ""))


def _parse_quality(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Quality Fabrications") != "wholesale":
        return []
    wb = _load(path)
    try:
        names = {name.casefold(): name for name in wb.sheetnames}
        out: list[ProcessedRow] = []
        seen: set[str] = set()
        if "customization" in names:
            out.extend(_parse_quality_options(wb[names["customization"]], multiplier, seen))
        if "wholesale" in names:
            out.extend(_parse_quality_wholesale(wb[names["wholesale"]], multiplier, seen))
        return out
    finally:
        wb.close()


def _quality_banners(ws) -> set[int]:
    banners: set[int] = set()
    for merged in ws.merged_cells.ranges:
        if merged.min_col == 1 and merged.max_col >= 4:
            banners.add(merged.min_row)
    return banners


def _pane_bits(ws, excel_row: int, cols: range) -> tuple[list[str], Decimal | None]:
    texts: list[str] = []
    amount: Decimal | None = None
    for col in cols:
        value = ws.cell(excel_row, col).value
        resolved = _resolve_amount(ws, value)
        if resolved is not None and amount is None:
            amount = resolved
            continue
        text = _as_text(value)
        if not text or str(value).startswith("="):
            continue
        if text.casefold() in {"n/a", "na"}:
            texts.append("N/A")
            continue
        texts.append(text)
    return texts, amount


def _is_quality_span(ws, excel_row: int) -> bool:
    """Description in A, unit in D, price in E. One record, not two columns."""
    description = _as_text(ws.cell(excel_row, 1).value)
    if not description or _as_text(ws.cell(excel_row, 2).value) or _as_text(ws.cell(excel_row, 3).value):
        return False
    unit = _as_text(ws.cell(excel_row, 4).value)
    amount = _resolve_amount(ws, ws.cell(excel_row, 5).value)
    return amount is not None and bool(_SPAN_UNIT_RE.fullmatch(unit.strip()))


def _with_na(text: str) -> str:
    if not re.search(r"\bN/A\b", text):
        return text
    label = re.sub(r"\bN/A\b", "", text).strip(" :-")
    return f"{label}: N/A" if label else "N/A"


def _coalesce_continuations(lines: list[str]) -> list[str]:
    joined: list[str] = []
    for line in lines:
        text = re.sub(r"\s+", " ", line).strip()
        if not text:
            continue
        if joined and (
            text.startswith("&")
            or (
                not re.search(r"[.!?]$", joined[-1])
                and (text[:1].islower() or text.casefold().startswith("a "))
            )
        ):
            joined[-1] = f"{joined[-1]} {text}".strip()
        else:
            joined.append(text)
    return joined


def _append_quality_line(out: list[ProcessedRow], text: str, multiplier: float, seen: set[str]) -> None:
    del seen
    bit = customer_text(text, multiplier)
    if not bit:
        return
    if bit.casefold() in {"barnwood", "other wood species"}:
        return
    if out and " ".join(out[-1].cells).casefold() == bit.casefold():
        return
    out.append(_subhead_or_prose(bit))


def _parse_quality_options(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    """Read each customization column top to bottom, then the other column.

    Rows that put the description on the left and the price on the right stay
    one line. Continuation rows are joined before wording is cleaned.
    """
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SUBHEAD, ["Customization"])]
    banners = _quality_banners(ws)
    left_buf: list[tuple[str, Decimal | None]] = []
    right_buf: list[tuple[str, Decimal | None]] = []
    skip_left: set[int] = set()
    skip_right: set[int] = set()
    last = ws.max_row or 0

    def _flush_columns() -> None:
        for buf in (left_buf, right_buf):
            pending_notes: list[str] = []

            def _dump_notes() -> None:
                for line in _coalesce_continuations(pending_notes):
                    _append_quality_line(out, line, multiplier, seen)
                pending_notes.clear()

            for text, amount in buf:
                if amount is None:
                    pending_notes.append(text)
                    continue
                _dump_notes()
                label = customer_text(text, multiplier) or "Add"
                line = f"{label}: {_money(amount, multiplier)}"
                key = line.casefold()
                if key not in seen:
                    seen.add(key)
                    out.append(ProcessedRow(RowKind.PROSE, [line]))
            _dump_notes()
            buf.clear()

    def _take(excel_row: int, cols: range, skip: set[int], buf: list[tuple[str, Decimal | None]]) -> None:
        if excel_row in skip:
            return
        texts, amount = _pane_bits(ws, excel_row, cols)
        if amount is not None and excel_row < last:
            nxt_texts, nxt_amount = _pane_bits(ws, excel_row + 1, cols)
            nxt = " ".join(nxt_texts)
            if nxt_amount is None and re.match(r"add\s+per\b", nxt, re.I):
                texts.append(nxt)
                skip.add(excel_row + 1)
        if amount is not None or texts:
            buf.append((_with_na(" ".join(texts)), amount))

    for excel_row in range(1, last + 1):
        if _is_quality_span(ws, excel_row):
            _flush_columns()
            description = customer_text(_as_text(ws.cell(excel_row, 1).value), multiplier)
            unit = re.sub(r"(?i)^add\b", "", _as_text(ws.cell(excel_row, 4).value)).strip()
            amount = _resolve_amount(ws, ws.cell(excel_row, 5).value)
            if description and amount is not None:
                # The name is the heading. The charge sits under that name,
                # not under the previous block.
                price = _money(amount, multiplier)
                line = f"{price} {unit}".strip() if unit else price
                key = f"{description} {line}".casefold()
                if key not in seen:
                    seen.add(key)
                    out.append(ProcessedRow(RowKind.SUBHEAD, [description]))
                    out.append(ProcessedRow(RowKind.PROSE, [line]))
            continue
        if excel_row in banners:
            _flush_columns()
            banner = _as_text(ws.cell(excel_row, 1).value)
            if banner:
                _append_quality_line(out, banner, multiplier, seen)
            continue
        _take(excel_row, range(1, 4), skip_left, left_buf)
        _take(excel_row, range(4, 8), skip_right, right_buf)
    _flush_columns()
    if not any(row.kind == RowKind.PROSE for row in out):
        return []
    return out


def _parse_quality_wholesale(ws, multiplier: float, seen: set[str]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = []
    labels: dict[int, str] = {}
    dim_cols: list[int] = []
    price_cols: list[int] = []
    yard_cols: list[int] = []
    named_price: set[int] = set()
    named_dims: set[int] = set()
    named_yards: set[int] = set()
    buffer: list[dict] = []

    def _flush_products() -> None:
        nonlocal buffer
        if not buffer:
            return
        dim_show = [
            col
            for col in dim_cols
            if col in named_dims or any(_looks_dim(item["raw"].get(col, "")) for item in buffer)
        ]
        price_show = [
            col
            for col in price_cols
            if col in named_price or any(item["amounts"].get(col) is not None for item in buffer)
        ]
        yard_show = [
            col
            for col in yard_cols
            if col in named_yards or any(_looks_yard(item["raw"].get(col, "")) for item in buffer)
        ]
        if not yard_show:
            for col in range(1, 12):
                if col in dim_show or col in price_show:
                    continue
                if any(_looks_yard(item["raw"].get(col, "")) for item in buffer):
                    yard_show.append(col)
                    labels.setdefault(col, _QF_YARDAGE_HDR)
        dim_show.sort()
        price_show.sort()
        yard_show.sort()
        if not price_show:
            buffer = []
            return
        header = ["Description"]
        header.extend(labels.get(col) or "Size" for col in dim_show)
        header.extend(labels.get(col) or "Price" for col in price_show)
        if yard_show:
            header.append(labels.get(yard_show[0], _QF_YARDAGE_HDR))
        out.append(ProcessedRow(RowKind.WIDE, header))
        for item in buffer:
            extras = list(item["extras"])
            cells = [item["desc"]]
            for col in dim_show:
                raw = item["raw"].get(col, "")
                if _looks_dim(raw) or raw in {"--", "—"}:
                    cells.append(raw)
                else:
                    if raw and raw.casefold() not in {"add", "n/a", "na"}:
                        extras.append(raw)
                    cells.append("")
            cells.extend(
                _money(item["amounts"][col], multiplier) if item["amounts"].get(col) is not None else ""
                for col in price_show
            )
            if yard_show:
                cells.append(item["raw"].get(yard_show[0], ""))
            for col, raw in item["raw"].items():
                if col in dim_show or col in price_show or (yard_show and col == yard_show[0]):
                    continue
                if raw and re.fullmatch(r"per\s+[\w/]+", raw, re.I):
                    extras.append(raw)
            if extras:
                extra = ", ".join(dict.fromkeys(extras))
                cells[0] = f"{cells[0]}, {extra}" if cells[0] else extra
            out.append(ProcessedRow(RowKind.WIDE, cells))
        buffer = []

    def _apply_header(values: list) -> None:
        nonlocal dim_cols, price_cols, yard_cols, named_price, named_dims, named_yards
        full = _quality_header_has_dims(values)
        if full:
            labels.clear()
            dim_cols, price_cols, yard_cols = [], [], []
        named_price, named_dims, named_yards = set(), set(), set()
        for index, value in enumerate(values):
            if index == 0:
                continue
            label = _header_label(value)
            if not label:
                continue
            folded = label.casefold()
            labels[index] = label
            if folded in {"d", "w", "h"}:
                if index not in dim_cols:
                    dim_cols.append(index)
                named_dims.add(index)
                continue
            if "yardage" in folded:
                if index not in yard_cols:
                    yard_cols.append(index)
                named_yards.add(index)
                labels[index] = _yardage_column_label(label)
                continue
            if index not in price_cols:
                price_cols.append(index)
            named_price.add(index)
            labels[index] = _fit_header_label(label)

    def _retarget_dims(values: list) -> None:
        """Keep price and yardage columns; replace D/W/H with this sub-header."""
        nonlocal dim_cols, named_dims, named_price
        new_dims: list[int] = []
        for index, value in enumerate(values):
            if index == 0:
                continue
            label = _header_label(value)
            if label.casefold() not in {"d", "w", "h"}:
                continue
            labels[index] = label
            new_dims.append(index)
        for index in list(dim_cols):
            if index not in new_dims and index not in price_cols and index not in yard_cols:
                labels.pop(index, None)
        dim_cols = new_dims
        named_dims = set(new_dims)
        # Empty inherited price columns (no amount on these rows) stay hidden.
        named_price = set()

    def _next_is_product(start: int) -> bool:
        for row_no in range(start + 1, (ws.max_row or 0) + 1):
            vals = [ws.cell(row_no, col).value for col in range(1, 13)]
            if not any(_as_text(value) for value in vals):
                continue
            if _quality_header_row(vals):
                return False
            if not price_cols:
                return False
            amounts = [
                _resolve_amount(ws, ws.cell(row_no, col + 1).value) for col in price_cols
            ]
            second = _as_text(vals[1]) if len(vals) > 1 else ""
            return any(amount is not None for amount in amounts) and second.casefold() not in {
                "add",
                "n/a",
                "na",
            }
        return False

    def _table_heading(text: str) -> bool:
        cleaned = text.strip()
        if not cleaned or len(cleaned) > 48 or "$" in cleaned or "%" in cleaned:
            return False
        if cleaned[:1] in {"•", "-", "–"}:
            return False
        if re.search(r"\b(?:if|please|specify|add|deduct|terms)\b", cleaned, re.I):
            return False
        return True

    for excel_row in range(1, (ws.max_row or 0) + 1):
        values = [ws.cell(excel_row, col).value for col in range(1, 13)]
        if _quality_header_row(values):
            _flush_products()
            if _dims_only_header(values) and price_cols:
                # A second width/height line under a series keeps that series' prices.
                _retarget_dims(values)
                continue
            _apply_header(values)
            name = _as_text(values[0])
            if name and "series" in name.casefold():
                # A section title is drawn on the table, so it cannot sit alone at the bottom of a page.
                bit = customer_text(name, multiplier)
                if bit:
                    out.append(ProcessedRow(RowKind.SECTION, [bit]))
            elif name and len(name) > 8:
                _emit_note(out, name, multiplier, seen)
            continue
        amounts = {
            col: _resolve_amount(ws, ws.cell(excel_row, col + 1).value) for col in price_cols
        }
        second = _as_text(values[1]) if len(values) > 1 else ""
        is_product = any(amount is not None for amount in amounts.values()) and second.casefold() not in {
            "add",
            "n/a",
            "na",
        }
        if is_product:
            raw = {
                col: _plain(_as_text(values[col]) if col < len(values) else "")
                for col in range(1, 12)
            }
            extras: list[str] = []
            buffer.append(
                {
                    "desc": customer_text(_as_text(values[0]), multiplier),
                    "raw": raw,
                    "amounts": amounts,
                    "extras": extras,
                }
            )
            continue
        if any(_resolve_amount(ws, ws.cell(excel_row, col).value) for col in range(1, 13)):
            _flush_products()
            _emit_quality_options(out, ws, excel_row, multiplier, seen)
            continue
        texts = [
            _as_text(value)
            for value in values
            if _as_text(value) and not str(value).startswith("=")
        ]
        if not texts:
            continue
        _flush_products()
        note = texts[0] if len(texts) == 1 else " ".join(texts[:2])
        if "series" in note.casefold():
            bit = customer_text(note, multiplier)
            if bit:
                out.append(ProcessedRow(RowKind.SECTION, [bit]))
        elif len(texts) == 1 and _table_heading(note) and _next_is_product(excel_row):
            # Drawn on the following table, so the heading cannot sit alone
            # at the bottom of the previous page.
            bit = customer_text(note, multiplier)
            if bit:
                out.append(ProcessedRow(RowKind.SECTION, [bit]))
        else:
            _emit_note(out, note, multiplier, seen)
    _flush_products()
    return out


def _emit_quality_options(out, ws, excel_row: int, multiplier: float, seen: set[str]) -> None:
    pending: list[str] = []
    skip_unit = False
    for col in range(1, 13):
        if skip_unit:
            skip_unit = False
            continue
        value = ws.cell(excel_row, col).value
        amount = _resolve_amount(ws, value)
        if amount is not None:
            label = customer_text(" ".join(pending), multiplier) or "Add"
            unit = _as_text(ws.cell(excel_row, col + 1).value)
            if unit.startswith("=") or _resolve_amount(ws, ws.cell(excel_row, col + 1).value) is not None:
                unit = ""
            unit = customer_text(unit, multiplier)
            line = f"{label}: {_money(amount, multiplier)}"
            if unit and len(unit) < 32:
                line = f"{line} {unit}"
                # The unit cell is the suffix. Do not also read it as the next label.
                skip_unit = True
            key = line.casefold()
            if key not in seen:
                seen.add(key)
                out.append(ProcessedRow(RowKind.PROSE, [line]))
            pending = []
            continue
        text = _as_text(value)
        if text and not str(value).startswith("="):
            pending.append(text)


def _finish_map(rows: list[list]) -> dict[str, Decimal]:
    found: dict[str, Decimal] = {}
    started = False
    for row in rows:
        blob = " ".join(_as_text(cell) for cell in row)
        if re.search(r"finishing\s+cost", blob, re.I):
            started = True
            continue
        if not started:
            continue
        label = _as_text(row[0]).casefold() if row else ""
        amount = None
        for cell in row[1:4]:
            match = _MONEY_TEXT_RE.search(_as_text(cell))
            if match:
                amount = Decimal(match.group(1))
                break
        if amount is None or amount <= 0 or not label:
            continue
        if "twin" in label:
            found["twin xl"] = amount
        elif label.startswith("king"):
            found["king"] = amount
        elif label.startswith("queen"):
            found["queen"] = amount
        elif label.startswith("full"):
            found["full"] = amount
    return found


def _size_key(text: str) -> str | None:
    folded = text.casefold().strip()
    if "twin" in folded:
        return "twin xl"
    if folded.startswith("king"):
        return "king"
    if folded.startswith("queen"):
        return "queen"
    if folded.startswith("full"):
        return "full"
    return None


def _rock_entries(path: Path) -> list[tuple[str, bool, list[list]]]:
    """(sheet name, visible, rows). xlrd visibility 0 is the shown sheet."""
    if path.suffix.lower() == ".xlsx":
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            entries: list[tuple[str, bool, list[list]]] = []
            for name in wb.sheetnames:
                ws = wb[name]
                rows = [[cell.value for cell in row] for row in ws.iter_rows()]
                entries.append((name, ws.sheet_state == "visible", rows))
            return entries
        finally:
            wb.close()
    import xlrd

    book = xlrd.open_workbook(str(path), formatting_info=True)
    try:
        entries = []
        for sheet in book._sheet_list:
            rows = []
            for r in range(sheet.nrows):
                row = []
                for c in range(sheet.ncols):
                    cell = sheet.cell(r, c)
                    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                        row.append(None)
                    else:
                        row.append(cell.value)
                rows.append(row)
            entries.append((sheet.name, sheet.visibility == 0, rows))
        return entries
    finally:
        book.release_resources()


def _rock_finish_rows(entries: list[tuple[str, bool, list[list]]]) -> list[list]:
    """Finishing estimates from the visible Markup sheet."""
    markup = [entry for entry in entries if "markup" in entry[0].casefold()]
    visible = [entry for entry in markup if entry[1]]
    chosen = visible[0] if visible else (markup[0] if markup else None)
    return chosen[2] if chosen else []


def _rock_base_rows(entries: list[tuple[str, bool, list[list]]]) -> list[list]:
    """Unfinished grid. The hidden plain sheet has one wood block, not the markup copy."""
    plain = [entry for entry in entries if "markup" not in entry[0].casefold()]
    hidden = [entry for entry in plain if not entry[1]]
    chosen = hidden[0] if hidden else (plain[0] if plain else None)
    return chosen[2] if chosen else []


def _parse_rock(path: Path, multiplier: float) -> list[ProcessedRow]:
    if detect_basis(path, "Rock Country Furniture") != "wholesale":
        return []
    entries = _rock_entries(path)
    finish = _finish_map(_rock_finish_rows(entries))
    if not finish:
        return []
    return _parse_rock_matrix(_rock_base_rows(entries), multiplier, finish)


def _parse_rock_matrix(rows: list[list], multiplier: float, finish: dict[str, Decimal]) -> list[ProcessedRow]:
    out: list[ProcessedRow] = [ProcessedRow(RowKind.PROSE, [_FINISH_INCLUDED])]
    seen: set[str] = set()
    band: list[list] = []
    labels: dict[int, str] = {}
    header_open = False

    def _labels_from(band_rows: list[list]) -> dict[int, str]:
        found: dict[int, str] = {}
        width = max((len(row) for row in band_rows), default=0)
        for col in range(3, width):
            parts: list[str] = []
            for row in band_rows:
                if col >= len(row):
                    continue
                text = _plain(_as_text(row[col]))
                if not text or text.casefold() in {"only", "item", "description", "dimensions"}:
                    continue
                if text not in parts:
                    parts.append(text)
            if parts:
                found[col] = ", ".join(parts)
        return found

    for row in rows:
        blob = " ".join(_as_text(cell) for cell in row)
        if re.search(r"finishing\s+cost", blob, re.I):
            break
        code = _plain(_as_text(row[0])) if row else ""
        numbers = {
            index: Decimal(str(cell))
            for index, cell in enumerate(row)
            if index >= 3 and _positive(cell) and not isinstance(cell, str)
        }
        if _ROCK_CODE_RE.match(code) and numbers:
            if band:
                labels = _labels_from(band)
                band = []
                header_open = False
            size = _size_key(_as_text(row[1]) if len(row) > 1 else "")
            adder = finish.get(size or "")
            if adder is None:
                continue
            cols = [col for col in sorted(labels) if col in numbers or col in labels]
            priced = [col for col in cols if col in numbers]
            if not priced:
                continue
            if not header_open:
                out.append(
                    ProcessedRow(
                        RowKind.WIDE,
                        ["Item", "Description", "Dimensions", *[labels[col] for col in cols]],
                    )
                )
                header_open = True
            desc = customer_text(_as_text(row[1]) if len(row) > 1 else "", multiplier)
            dims = _plain(_as_text(row[2]) if len(row) > 2 else "")
            cells = [code, desc, dims]
            for col in cols:
                if col not in numbers:
                    cells.append("")
                    continue
                cells.append(_money(numbers[col] + adder, multiplier))
            out.append(ProcessedRow(RowKind.WIDE, cells))
            continue
        woodish = any(
            _plain(_as_text(cell))
            and _plain(_as_text(cell)).casefold() not in {"only"}
            for index, cell in enumerate(row)
            if index >= 3
        )
        if code.casefold() == "item" or (woodish and not code):
            band.append(row)
            continue
        if woodish and code and not _ROCK_CODE_RE.match(code):
            band.append(row)
        if code and code.casefold() != "item":
            if band and not _ROCK_CODE_RE.match(code):
                labels = _labels_from(band)
                band = []
                header_open = False
            bit = customer_text(code, multiplier)
            if bit:
                row = _subhead_or_prose(bit)
                key = bit.casefold()
                if key not in seen:
                    seen.add(key)
                    # Collection titles are drawn on the following table.
                    if row.kind == RowKind.SUBHEAD:
                        out.append(ProcessedRow(RowKind.SECTION, [bit]))
                    else:
                        out.append(row)
                header_open = False
    if not any(row.kind == RowKind.WIDE for row in out):
        return []
    return out


def _parse_rainbow(path: Path, multiplier: float) -> list[ProcessedRow]:
    del path, multiplier
    return []


def _section_title(path: Path, builder_name: str) -> str:
    if normalize_builder_name(builder_name).casefold() == "rock country furniture":
        return _rock_title(path)
    return "Price list"


def merge_builder_files(
    paths: list[Path],
    *,
    builder_name: str,
    multiplier: float,
) -> ViztechBuildResult:
    key = normalize_builder_name(builder_name).casefold()
    parsers = {
        "prestige furniture": _parse_prestige,
        "quad m rustics": _parse_quad,
        "quality fabrications": _parse_quality,
        "rock country furniture": _parse_rock,
        "rainbow bedding": _parse_rainbow,
    }
    parser = parsers.get(key)
    if parser is None:
        return ViztechBuildResult([], [], [], [f"No day20261206 handler for {builder_name}"])
    if key == "rainbow bedding":
        return ViztechBuildResult(
            [],
            [],
            [],
            ["Rainbow Bedding is not published from this pack"],
        )
    ordered = sorted(paths, key=_rock_sort_key if key == "rock country furniture" else lambda item: item.name)
    title = f"{builder_name} Retail Price List"
    all_rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    warnings: list[str] = []
    for path in ordered:
        basis = detect_basis(path, builder_name)
        if basis != "wholesale":
            reason = (
                "already retail; multiplier not applied"
                if basis == "retail"
                else "could not confirm wholesale; multiplier not applied"
            )
            warnings.append(f"{path.name}: {reason}")
            continue
        parsed = parser(path, multiplier)
        if key == "rock country furniture" and not any(
            row.kind == RowKind.WIDE for row in parsed
        ):
            warnings.append(
                f"{_rock_title(path)}: unfinished only, no finish upcharge, not published"
            )
            continue
        if not parsed:
            warnings.append(f"No rows from {path.name}")
            continue
        all_rows.append(ProcessedRow(RowKind.SECTION, [_section_title(path, builder_name)]))
        all_rows.extend(parsed)
    data = [row for row in all_rows if row.kind not in (RowKind.TITLE, RowKind.SECTION)]
    if not data:
        return ViztechBuildResult([], [], [], warnings + ["No content after merge"])
    return ViztechBuildResult(collapse_blank_rows(all_rows), [], [], warnings)
