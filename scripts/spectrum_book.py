"""Spectrum Finishing dealer charges → retail finishing charges (× 2.7).

The source workbook is a per-piece finishing list, not a furniture price list.
Dealer dollars are the printed Cat 1 / Cat 2 / Cat 3 / 2-tone / sheen amounts
on the visible category tabs. Retail is Decimal ceil(source × 2.7), whole
dollars, applied once. The Cover Page markup cell is ignored.

Hidden sheets (Orginal, Setting's) are read only to confirm the category
math. The Stain samples-Pens tab, Net Price rows, direct-ship and out-of-state
columns, and calculator instructions are not printed.

Section order follows the Paper Version table of contents (by printed page).
The source file is read at import time and is not committed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path
from typing import Any

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import retail_whole_dollar

BUILDER = "Spectrum Finishing"
MULTIPLIER = 2.7
PRICE_LIST_DATE = "2027-05-01"
EFFECTIVE = "Effective May 1, 2027"
DOC_TITLE = f"Spectrum Finishing Retail Finishing Charges, {EFFECTIVE}"
HEADER_NAME = f"Spectrum Finishing, {EFFECTIVE}"

# Setting's! rates. Category factors are the stored percent plus 100%.
# Sheen is the stored percent itself (commercial, and 0 or 60 sheen).
_EXPECTED_PARTS = {
    "cat1_add": Decimal("0"),
    "cat2_add": Decimal("0.8"),
    "cat3_add": Decimal("1.4"),
    "tone_add": Decimal("0.4"),
    "sheen": Decimal("0.4"),
}

_SETTINGS_SHEET = "Setting's"
_PAPER_SHEET = "Paper Version"
_SAMPLES_SHEET = "Stain samples-Pens"
_DROPPED_SHEETS = frozenset(
    {_SAMPLES_SHEET, "Cover Page", _PAPER_SHEET, "Orginal", _SETTINGS_SHEET}
)

# Paper Version table of contents, in reading order by printed page.
SECTION_SPECS: tuple[tuple[str, str, str], ...] = (
    (
        "Bedroom Cases",
        "Bedroom Cases",
        "Cedar chests and blanket chests are in this section.",
    ),
    ("Hallseats", "Hall Seats", ""),
    (
        "Beds",
        "Beds",
        "Headboard only, platform only, wall bed, daybeds, bunk beds, and trundle.",
    ),
    ("Benches", "Benches", "Backless, extenda, and with backs."),
    ("Chairs", "Chairs", "Barstools, desk chairs, and folding chairs."),
    (
        "Bookcase",
        "Bookcase",
        "Same charges for a display cabinet, ladder shelves, a stereo cabinet, and a tier stand.",
    ),
    (
        "Tables",
        "Tables",
        "Includes buffet, island, and hutch pullout tables.",
    ),
    (
        "Entertainment",
        "Entertainment",
        "TV plasmas, entertainment centers, and wall units.",
    ),
    ("Fireplaces", "Fireplaces", ""),
    ("Livingroom", "Livingroom", ""),
    (
        "Hutches, Buffets",
        "Hutches and Buffets",
        "Also buffets, servers, sideboards, islands, a lavatory, a leaf storage cabinet, a clock tower, and a wine tower.",
    ),
    ("Office", "Office", ""),
    (
        "Pantry -etc.",
        "Pantry",
        "Curio, jelly cupboard, gun cabinet, pantry, and pie safe.",
    ),
    (
        "Occasional",
        "Occasional",
        "End tables, coffee tables, and sofa tables.",
    ),
    (
        "Childrens Furniture",
        "Children's Furniture",
        "Cribs, toddler tables, chairs, benches, a rocker, highchairs, and youth chairs.",
    ),
    ("Misc.", "Misc.", ""),
)

_OPTION_LABELS = {
    "doors, drawers": "Per door or drawer",
    "extenda bench leaves": "Bench leaves",
    "storage in bench": "Storage in bench",
    "wine-rack": "Wine rack",
    "wine rack": "Wine rack",
    "mirror back": "Mirror back",
    "leaves": "Leaves",
    "butterfly leaf": "Butterfly leaf",
    "lift top": "Lift top",
    "glass top": "Glass top",
    "interior slide out": "Interior slide out",
}

# Non-breaking spaces keep these labels on one line. A normal space is stacked
# into "Cat" / "1", which collides with the 2-tone columns.
_NBSP = "\u00a0"
_PRICE_HEADERS = [
    "Item",
    f"Cat{_NBSP}1",
    f"Cat{_NBSP}2",
    f"Cat{_NBSP}3",
    f"2-tone{_NBSP}1",
    f"2-tone{_NBSP}2",
    f"2-tone{_NBSP}3",
    "Sheen",
]

_NET_PRICE_RE = re.compile(r"net\s*price", re.I)
_FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealers?\b|\bcosts?\b|mark-?ups?|\bmultipliers?\b|"
    r"net\s*30|net\s*price|discontinued|approx|call\s+for|contact\s+us|"
    r"password|unfinished|\bunf\b|\bsamples?\b|"
    r"direct\s+ship|out\s+of\s+state|christmas|\bpcl\b|"
    r"[\u2013\u2014]|"
    r"\$\d[\d,]*\.\d|"
    r"[\w.+-]+@[\w.-]+\.\w+|"
    r"\b(?:fax|e-?mail)\b|"
    r"\bwww\.|\bhttps?://|"
    r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b|"
    r"\bphones?\b(?!\s+stands?\b)",
    re.I,
)


class SpectrumError(ValueError):
    """The source workbook does not match the finishing-charge rules."""


@dataclass
class Rates:
    cat1: Decimal
    cat2: Decimal
    cat3: Decimal
    tone1: Decimal
    tone2: Decimal
    tone3: Decimal
    sheen: Decimal

    def as_dict(self) -> dict[str, Decimal]:
        return {
            "cat1": self.cat1,
            "cat2": self.cat2,
            "cat3": self.cat3,
            "tone1": self.tone1,
            "tone2": self.tone2,
            "tone3": self.tone3,
            "sheen": self.sheen,
        }


@dataclass
class Option:
    label: str
    amount: int


@dataclass
class PricedItem:
    name: str
    raw_name: str
    base: int
    cat1: int
    cat2: int
    cat3: int
    tone1: int
    tone2: int
    tone3: int
    sheen: int


@dataclass
class Section:
    title: str
    blurb: str
    options: list[Option] = field(default_factory=list)
    items: list[PricedItem] = field(default_factory=list)


def excel_roundup(amount: Decimal) -> int:
    """Excel ROUNDUP(..., 0) for a positive finishing charge."""
    if amount < 0:
        raise SpectrumError(f"Negative finishing amount {amount}")
    return int(amount.to_integral_value(rounding=ROUND_UP))


def category_prices(base: int, rates: Rates) -> dict[str, int]:
    """Printed dealer dollars for one base charge. Markup is not applied."""
    base_d = Decimal(int(base))
    return {key: excel_roundup(base_d * rate) for key, rate in rates.as_dict().items()}


def format_retail(amount: int, multiplier: float = MULTIPLIER) -> str:
    return f"${retail_whole_dollar(int(amount), multiplier):,}"


def clean_item_name(text: str) -> str:
    """Customer item wording: inch marks, no em or en dashes, no calculator notes."""
    t = str(text or "").replace("\u00a0", " ")
    t = (
        t.replace("\u2019", "'")
        .replace("\u2018", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2033", '"')
    )
    t = t.replace("\u2013", ", ").replace("\u2014", ", ")
    t = re.sub(r"\s+", " ", t).strip()
    if re.search(r"canopy rails", t, re.I):
        return "Canopy rails (set only), added to the bed price"
    t = re.sub(r"\bwith out\b", "without", t, flags=re.I)
    t = re.sub(r"(?i)cedar\s*/\s*blanket", "Cedar or blanket", t)
    t = re.sub(r"\bw/", "with ", t, flags=re.I)
    t = t.replace("&", " and ")
    t = re.sub(r"([a-z])([A-Z])", r"\1 \2", t)
    t = re.sub(r"\s*/\s*", ", ", t)
    # 30"WX is the one Bookcase row that glues W to X.
    t = re.sub(r'(\d+)\s*"\s*W\s*X\b', r"\1 in. wide x", t, flags=re.I)
    t = re.sub(r'(\d+)\s*"\s*W\b', r"\1 in. wide", t, flags=re.I)
    t = re.sub(r'(\d+)\s*"\s*H\b', r"\1 in. high", t, flags=re.I)
    t = re.sub(r'(\d+)\s*"', r"\1 in.", t)
    # (5x5post) has no boundary after the second digit.
    t = re.sub(r"(\d+)\s*[xX]\s*(\d+)", r"\1 x \2", t)
    t = re.sub(r"(\d)([A-Za-z])", r"\1 \2", t)
    t = re.sub(r"\s+[xX]\s+", " x ", t)
    t = re.sub(r"(\d)\s*-\s+", r"\1 ", t)
    t = re.sub(r",\s*", ", ", t)
    t = re.sub(r"\s+", " ", t).strip(" ,")
    t = re.sub(r"\(\s+", "(", t)
    t = re.sub(r"\s+\)", ")", t)
    t = re.sub(r"(\d+) in\. x (\d+) in\.", r"\1 x \2 in.", t)
    return t


def _norm_source_name(text: str) -> str:
    """Key for the Paper Version cross-check (source spelling, not retail wording)."""
    n = re.sub(r"\s+", " ", str(text).replace("\u00a0", " ")).strip().casefold()
    n = n.replace("w/rails & foot board", "")
    n = n.replace("cheval/", "")
    return re.sub(r"\s+", " ", n).strip(" ,")


def _part(value: Any, label: str) -> Decimal:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise SpectrumError(f"Settings {label} is {value!r}, expected a number")
    return Decimal(str(value)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)


def _whole_dollars(value: Any, where: str) -> int | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    if isinstance(value, float) and not value.is_integer():
        raise SpectrumError(f"{where} has cents: {value}")
    number = int(value)
    if number < 0:
        raise SpectrumError(f"{where} is negative: {number}")
    return number


def load_rates(workbook: openpyxl.Workbook) -> Rates:
    if _SETTINGS_SHEET not in workbook.sheetnames:
        raise SpectrumError(f"Missing {_SETTINGS_SHEET!r} sheet")
    ws = workbook[_SETTINGS_SHEET]
    parts = {
        "cat1_add": _part(ws["B3"].value, "Cat 1"),
        "cat2_add": _part(ws["B4"].value, "Cat 2"),
        "cat3_add": _part(ws["B5"].value, "Cat 3"),
        "tone_add": _part(ws["B9"].value, "2-tone"),
        "sheen": _part(ws["B13"].value, "sheen"),
    }
    if parts != _EXPECTED_PARTS:
        raise SpectrumError(f"Settings rates {parts} != {_EXPECTED_PARTS}")
    one = Decimal(1)
    return Rates(
        cat1=one + parts["cat1_add"],
        cat2=one + parts["cat2_add"],
        cat3=one + parts["cat3_add"],
        tone1=one + parts["tone_add"],
        tone2=one + parts["cat2_add"] + parts["tone_add"],
        tone3=one + parts["cat3_add"] + parts["tone_add"],
        sheen=parts["sheen"],
    )


def _option_label(raw: str, sheet: str) -> str:
    key = re.sub(r"\s+", " ", raw).strip().casefold()
    if key.startswith("enter"):
        return "Over 84 in. wide, per inch"
    if sheet == "Office" and key == "lift top":
        return "Desk lift top"
    if key not in _OPTION_LABELS:
        raise SpectrumError(f"{sheet}: unknown option label {raw!r}")
    return _OPTION_LABELS[key]


def _options_for(ws, sheet: str) -> list[Option]:
    options: list[Option] = []
    for col in (2, 3, 4, 5):
        label = ws.cell(5, col).value
        amount = _whole_dollars(ws.cell(3, col).value, f"{sheet} option col {col}")
        if not isinstance(label, str) or not label.strip():
            continue
        if amount is None or amount == 0:
            continue
        options.append(Option(_option_label(label, sheet), amount))
    if not options:
        raise SpectrumError(f"{sheet}: no option charges")
    return options


def _take(cached: int | None, computed: int, where: str) -> int:
    if cached is None:
        return computed
    if cached != computed:
        raise SpectrumError(f"{where}: printed {cached} != formula {computed}")
    return cached


def _items_for(ws, sheet: str, rates: Rates) -> tuple[list[PricedItem], list[str]]:
    items: list[PricedItem] = []
    dropped: list[str] = []
    for row in range(6, ws.max_row + 1):
        raw = ws.cell(row, 1).value
        base = _whole_dollars(ws.cell(row, 6).value, f"{sheet} row {row}")
        if not isinstance(raw, str) or not raw.strip() or base is None:
            continue
        if _NET_PRICE_RE.search(raw):
            dropped.append(re.sub(r"\s+", " ", raw).strip())
            continue
        computed = category_prices(base, rates)
        where = f"{sheet} row {row} {raw!r}"
        item = PricedItem(
            name=clean_item_name(raw),
            raw_name=raw,
            base=base,
            cat1=_take(_whole_dollars(ws.cell(row, 7).value, where), computed["cat1"], where + " cat1"),
            cat2=_take(_whole_dollars(ws.cell(row, 9).value, where), computed["cat2"], where + " cat2"),
            tone1=_take(_whole_dollars(ws.cell(row, 10).value, where), computed["tone1"], where + " tone1"),
            tone2=_take(_whole_dollars(ws.cell(row, 12).value, where), computed["tone2"], where + " tone2"),
            sheen=_take(_whole_dollars(ws.cell(row, 13).value, where), computed["sheen"], where + " sheen"),
            cat3=_take(
                _whole_dollars(ws.cell(row + 1, 9).value, where),
                computed["cat3"],
                where + " cat3",
            ),
            tone3=_take(
                _whole_dollars(ws.cell(row + 1, 12).value, where),
                computed["tone3"],
                where + " tone3",
            ),
        )
        if not item.name:
            raise SpectrumError(f"{where}: empty customer name")
        items.append(item)
    if not items:
        raise SpectrumError(f"{sheet}: no finishing charges")
    return items, dropped


def _paper_pairs(ws) -> list[tuple[str, int]]:
    pairs: list[tuple[str, int]] = []
    for row in range(1, ws.max_row + 1):
        for name_col, price_col in ((1, 6), (10, 15)):
            raw = ws.cell(row, name_col).value
            price = _whole_dollars(
                ws.cell(row, price_col).value,
                f"Paper Version {name_col}:{row}",
            )
            if not isinstance(raw, str) or price is None:
                continue
            if _NET_PRICE_RE.search(raw):
                continue
            pairs.append((_norm_source_name(raw), price))
    return pairs


def _cross_check_paper(sections: list[Section], paper) -> None:
    from collections import Counter

    sheet_pairs = [
        (_norm_source_name(item.raw_name), item.base)
        for section in sections
        for item in section.items
    ]
    paper_pairs = _paper_pairs(paper)
    sheet_c = Counter(sheet_pairs)
    paper_c = Counter(paper_pairs)
    if sheet_c != paper_c:
        missing = list((sheet_c - paper_c).items())[:8]
        extra = list((paper_c - sheet_c).items())[:8]
        raise SpectrumError(
            f"Paper Version mismatch. Only on tabs: {missing}. Only on paper: {extra}."
        )


def _assert_markup_ignored(workbook: openpyxl.Workbook) -> None:
    if "Cover Page" not in workbook.sheetnames:
        return
    markup = workbook["Cover Page"]["U16"].value
    if markup not in (0, 0.0, None):
        raise SpectrumError(f"Cover Page markup cell is {markup!r}; refusing to apply it")


def parse_spectrum_workbook(
    path: Path,
    *,
    require_all: bool = True,
    require_paper: bool = True,
) -> tuple[list[Section], dict[str, Any]]:
    """Read a Spectrum workbook. Cached printed dollars must match the category formula."""
    workbook = openpyxl.load_workbook(path, data_only=True)
    try:
        _assert_markup_ignored(workbook)
        rates = load_rates(workbook)
        sections: list[Section] = []
        dropped: list[str] = []
        missing: list[str] = []
        for sheet, title, blurb in SECTION_SPECS:
            if sheet not in workbook.sheetnames:
                missing.append(sheet)
                continue
            ws = workbook[sheet]
            items, dropped_here = _items_for(ws, sheet, rates)
            dropped.extend(dropped_here)
            sections.append(
                Section(
                    title=title,
                    blurb=blurb,
                    options=_options_for(ws, sheet),
                    items=items,
                )
            )
        if missing and require_all:
            raise SpectrumError(f"Missing category sheets: {missing}")
        if require_paper:
            if _PAPER_SHEET not in workbook.sheetnames:
                raise SpectrumError(f"Missing {_PAPER_SHEET!r}")
            _cross_check_paper(sections, workbook[_PAPER_SHEET])
        sample_rows = 0
        if _SAMPLES_SHEET in workbook.sheetnames:
            samples = workbook[_SAMPLES_SHEET]
            for row in range(1, samples.max_row + 1):
                if _whole_dollars(samples.cell(row, 6).value, "samples") is not None:
                    sample_rows += 1
        priced = sum(len(section.items) for section in sections)
        stats = {
            "priced_rows": priced,
            "sections": len(sections),
            "dropped_net_price": dropped,
            "dropped_sample_rows": sample_rows,
            "rates": {key: str(value) for key, value in rates.as_dict().items()},
        }
        return sections, stats
    finally:
        workbook.close()


def _option_line(option: Option, multiplier: float) -> str:
    return f"{option.label}: {format_retail(option.amount, multiplier)}"


def _item_cells(item: PricedItem, multiplier: float) -> list[str]:
    return [
        item.name,
        format_retail(item.cat1, multiplier),
        format_retail(item.cat2, multiplier),
        format_retail(item.cat3, multiplier),
        format_retail(item.tone1, multiplier),
        format_retail(item.tone2, multiplier),
        format_retail(item.tone3, multiplier),
        format_retail(item.sheen, multiplier),
    ]


def rows_from_sections(
    sections: list[Section],
    *,
    multiplier: float = MULTIPLIER,
) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [DOC_TITLE]),
        ProcessedRow(RowKind.SECTION, ["Color categories"]),
        ProcessedRow(RowKind.PROSE, [f"{EFFECTIVE}."]),
        ProcessedRow(RowKind.PROSE, ["Per piece finishing charges."]),
        ProcessedRow(
            RowKind.PROSE,
            [
                "Category 2: paints, or a Cat 1 stain with burnishing, distressing, handplaning, or a handworn edge."
            ],
        ),
        ProcessedRow(
            RowKind.PROSE,
            [
                "Category 3: stain with distress and handplane, stain with distress and burnish, or paints with distressing."
            ],
        ),
        ProcessedRow(
            RowKind.PROSE,
            ["2-tone prices also cover grooved leg dye."],
        ),
        ProcessedRow(
            RowKind.PROSE,
            ["Sheen is the commercial finish and the 0 or 60 sheen charge."],
        ),
        ProcessedRow(
            RowKind.PROSE,
            [
                "Each table lists Cat 1, Cat 2, Cat 3, 2-tone Cat 1, 2-tone Cat 2, 2-tone Cat 3, and sheen."
            ],
        ),
    ]
    for section in sections:
        rows.append(ProcessedRow(RowKind.SECTION, [section.title]))
        if section.blurb:
            rows.append(ProcessedRow(RowKind.PROSE, [section.blurb]))
        for option in section.options:
            rows.append(ProcessedRow(RowKind.PROSE, [_option_line(option, multiplier)]))
        rows.append(ProcessedRow(RowKind.WIDE, list(_PRICE_HEADERS)))
        for item in section.items:
            rows.append(ProcessedRow(RowKind.WIDE, _item_cells(item, multiplier)))
    return rows


def process_spectrum_workbook(
    path: Path,
    *,
    multiplier: float = MULTIPLIER,
    require_all: bool = True,
    require_paper: bool = True,
) -> tuple[list[ProcessedRow], dict[str, Any]]:
    sections, stats = parse_spectrum_workbook(
        path, require_all=require_all, require_paper=require_paper
    )
    rows = rows_from_sections(sections, multiplier=multiplier)
    stats["multiplier"] = multiplier
    return rows, stats


def spectrum_forbidden(rows: list[ProcessedRow]) -> list[str]:
    hits: list[str] = []
    for row in rows:
        for cell in row.cells:
            text = str(cell)
            match = _FORBIDDEN_RE.search(text)
            if match:
                hits.append(f"{match.group()!r} in {text!r}")
    return hits


def pdf_build_options() -> dict[str, Any]:
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "description_min_only": False,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "trailing_spacer": False,
        "percent_cells_are_values": True,
        "keep_grouped_headers": True,
    }


def write_spectrum_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=HEADER_NAME,
        updated=updated,
        output_path=output_path,
        all_landscape=True,
        **pdf_build_options(),
    )
