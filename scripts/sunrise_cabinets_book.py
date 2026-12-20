"""Sunrise Cabinets retail book.

Reads the visible Retail sheet of the March 18, 2026 price list. Markup
on that sheet is 0, so the stored amounts are the wholesale base. Retail
is Decimal ceil(amount x 2.7) once, in whole dollars. Collection tables
print finished Category 1 / 2 / 3 prices and drop the included finishing
charge column. The staged workbook stays outside git.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind

BUILDER_NAME = "Sunrise Cabinets"
MULTIPLIER = Decimal("2.7")
PRICE_LIST_DATE = "2026-03-18"
UPDATED = "2026-12-19"
PDF_NAME = "sheets/Sunrise_Cabinets.pdf"
DOC_TITLE = "Sunrise Cabinets Retail Price List"
PAGE_TITLE = "Sunrise Cabinets Retail Price List"
PAGE_SUBTITLE = "Effective March 18, 2026"
EXPECTED_ITEMS = 143
CAT2_FINISH_ADD = Decimal("0.8")
CAT3_FINISH_ADD = Decimal("1.4")

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SOURCE = Path(
    "/cursor/stores/bot/sunrise-cabinets/SC_2026_Pricelist_0326.xlsx"
)
DEFAULT_PDF = REPO_ROOT / "sheets" / "Sunrise_Cabinets.pdf"

COLLECTION_ORDER = (
    "Arlington Collection",
    "Canton Collection",
    "Carlston Collection",
    "(Wormy Maple) Carlston Collection",
    "Florence Collection",
    "Livingston Collection",
    "Madison Collection",
    "Audrey Collection",
    "Lincoln Collection",
    "Storage Units",
)
STORAGE_MODELS = ("SFK", "SFQ", "SB6M", "SB4M")
CALIFORNIA_KING_NOTE = "California King = Same Price as King."
CANTON_QSWO_NOTE = "Rustic QSWO = ADD 15%"
STORAGE_FOOTBOARD_RULE = (
    "Storage Footboard Option: 50% of bed price + Storage Footboard price = Total price"
)
STORAGE_BED_RULE = (
    "Storage Bed Option: 100% of bed price + Storage Unit price = Total price"
)
FINISH_SECTION = "Finish Categories & Adders"
OPTION_SECTIONS = (
    "Bed Options",
    "Bedroom Set Options",
    "Hardware Options",
)
OPTION_HEADER = ("Option", "Price")
FINISH_HEADER = ("Finish", "Details")
COLLECTION_PREFIX = ("Model #", "Description", "Dimensions")
STORAGE_PREFIX = ("Model #", "Description")

_DASH_CHARS = (
    "\u2010",
    "\u2011",
    "\u2012",
    "\u2013",
    "\u2014",
    "\u2015",
    "\u2212",
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued|approx|"
    r"password|suggested|unfinished)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|quick\s+ship",
    re.I,
)
_MODEL_RE = re.compile(r"^[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)*$")
_SKIP_NOTE_RE = re.compile(
    r"(?:"
    r"quick\s*ship|"
    r"\d+\s+days\s+available|"
    r"#VALUE!|"
    r"excel\s+spreadsheet|"
    r"enter your finishing|"
    r"printed copy|"
    r"estimated finish|"
    r"sunrisecabinets|"
    r"companyartwork|"
    r"lagrange|"
    r"suncab@|"
    r"delivering the best|"
    r"subject to change|"
    r"lumber cost|"
    r"phone:|fax:|email:"
    r")",
    re.I,
)


def retail_ceil(
    amount: Decimal | int | float | str,
    multiplier: Decimal | float | str | None = None,
) -> int:
    """Whole dollars: ceil(amount x multiplier) with Decimal ROUND_CEILING."""
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    mult = MULTIPLIER if multiplier is None else Decimal(str(multiplier))
    return int((value * mult).to_integral_value(rounding=ROUND_CEILING))


def format_retail(amount: Decimal | int | float | str, multiplier=None) -> str:
    return f"${retail_ceil(amount, multiplier):,}"


def finished_retail(
    finished_wholesale: Decimal,
    finish_wholesale: Decimal,
    extra_finish: Decimal,
    multiplier: Decimal | float | str | None = None,
) -> int:
    """Category finished retail: ceil((J + extra x I) x multiplier)."""
    amount = finished_wholesale + extra_finish * finish_wholesale
    return retail_ceil(amount, multiplier)


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "percent_cells_are_values": True,
        "all_landscape": True,
        "compact_first_page": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
    }


def sunrise_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if re.search(r"\.\d{2}\b", text) and "$" in text:
                bad.append(text)
    return bad


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value)
    text = text.replace("\u00a0", " ").replace("\u200b", "")
    text = text.replace("“", '"').replace("”", '"').replace("„", '"')
    text = text.replace("‘", "'").replace("’", "'")
    text = text.replace("×", "x")
    for ch in _DASH_CHARS:
        text = text.replace(ch, ", ")
    text = text.replace("--", " ")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\s*\n\s*", " ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def _norm(value: Any) -> str:
    text = _clean_text(value).casefold()
    text = text.replace("&", " and ")
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    text = _clean_text(value).replace(",", "").replace("$", "")
    if not text:
        return None
    try:
        return Decimal(text)
    except Exception:
        return None


def _cell(sheet, row: int, col: int) -> Any:
    return sheet.cell(row, col).value


def _text(sheet, row: int, col: int) -> str:
    return _clean_text(_cell(sheet, row, col))


def _collection_title(raw: str) -> str | None:
    cleaned = _clean_text(raw)
    if not cleaned:
        return None
    folded = _norm(cleaned)
    aliases = {
        "arlington collection": "Arlington Collection",
        "canton collection": "Canton Collection",
        "carlston collection": "Carlston Collection",
        "wormy maple carlston collection": "(Wormy Maple) Carlston Collection",
        "florence collection": "Florence Collection",
        "livingston collection": "Livingston Collection",
        "madison collection": "Madison Collection",
        "audrey collection": "Audrey Collection",
        "lincoln collection": "Lincoln Collection",
        "storage units": "Storage Units",
    }
    return aliases.get(folded)


def _woods_label(raw: Any) -> str:
    text = _clean_text(raw)
    text = text.replace(" ,", ",")
    return text


def _cat_headers(woods: str) -> tuple[str, str, str]:
    cat1 = f"Cat 1 Finished ({woods})" if woods else "Cat 1 Finished"
    return (
        cat1,
        "Cat 2 Finished (+80% Fin.)",
        "Cat 3 Finished (+140% Fin.)",
    )


def _option_price(label: str, raw: Any, subtract: Any, multiplier: Decimal) -> str:
    text = _clean_text(raw)
    folded = text.casefold()
    if folded in {"no upcharge", "n/c", "nc", "no charge"}:
        return "No Upcharge"
    amount = _as_decimal(raw)
    if amount is None:
        return text
    subtract_flag = _norm(subtract) == "subtract"
    if subtract_flag or (Decimal("0") < amount <= Decimal("1") and "headboard" in label.casefold()):
        pct = int((amount * Decimal(100)).to_integral_value(rounding=ROUND_CEILING))
        return f"Less {pct}%"
    if Decimal("0") < amount < Decimal("1"):
        pct = int((amount * Decimal(100)).to_integral_value(rounding=ROUND_CEILING))
        return f"Add {pct}%"
    if amount == 0:
        return "No Upcharge"
    return format_retail(amount, multiplier)


@dataclass
class CatalogItem:
    section: str
    model: str
    description: str
    dimensions: str
    unfinished: Decimal
    finish: Decimal
    finished: Decimal
    cat1: str
    cat2: str
    cat3: str


def _open_retail(path: Path):
    workbook = openpyxl.load_workbook(path, data_only=True)
    if "Retail" not in workbook.sheetnames:
        workbook.close()
        raise ValueError("Sunrise workbook is missing the visible Retail sheet")
    return workbook, workbook["Retail"]


def _assert_wholesale_base(sheet) -> None:
    furniture = _as_decimal(_cell(sheet, 19, 12))
    finishing = _as_decimal(_cell(sheet, 19, 13))
    if furniture not in {None, Decimal("0")} or finishing not in {None, Decimal("0")}:
        raise ValueError(
            "Retail sheet markup is not 0; stored prices are not the wholesale base"
        )


def _parse_finish_guide(sheet) -> list[tuple[str, str]]:
    cat1_bits: list[str] = []
    cat2_bits: list[str] = []
    cat3_bits: list[str] = []
    adders: list[tuple[str, str]] = []
    mode = ""
    for row in range(41, 62):
        label = _text(sheet, row, 3)
        if not label:
            continue
        key = _norm(label)
        if key == "category 1":
            mode = "cat1"
            continue
        if key == "category 2":
            mode = "cat2"
            continue
        if key == "category 3":
            mode = "cat3"
            continue
        if key in {"3 or 60 sheen", "two tone", "direct ship"}:
            pct = _as_decimal(_cell(sheet, row, 8))
            if pct is None:
                continue
            whole = int((pct * Decimal(100)).to_integral_value(rounding=ROUND_CEILING))
            adders.append((label, f"Add {whole}% of base finish charge"))
            continue
        if mode == "cat1":
            cat1_bits.append(label)
        elif mode == "cat2":
            cat2_bits.append(label)
        elif mode == "cat3":
            cat3_bits.append(label)
    if not cat1_bits:
        cat1_bits = ["Standard Wiping Stains"]
    if not cat2_bits:
        cat2_bits = [
            "Paints",
            "Category 1 Stains w/Burnishing",
            "Category 1 Stains w/Distressing",
            "Category 1 Stains w/Handplaning",
            "Category 1 Stains w/Handworn Edge",
        ]
    if not cat3_bits:
        cat3_bits = [
            "Stain w/Distress & Handplane",
            "Stain w/Distress & Burnish",
            "Paint w/Distress",
        ]
    cat2_detail = ", ".join(
        bit.replace("Category 1 Stains w/", "Cat 1 Stains w/") for bit in cat2_bits
    )
    cat2_detail = f"{cat2_detail}; included in Cat 2 column"
    cat3_detail = f"{', '.join(cat3_bits)}; included in Cat 3 column"
    rows = [
        ("Category 1", cat1_bits[0] if len(cat1_bits) == 1 else ", ".join(cat1_bits)),
        ("Category 2", cat2_detail),
        ("Category 3", cat3_detail),
    ]
    rows.extend(adders)
    return rows


def _parse_option_block(
    sheet, start_row: int, stop_row: int, multiplier: Decimal
) -> list[tuple[str, str]]:
    rows: list[tuple[str, str]] = []
    for row in range(start_row, stop_row):
        label = _text(sheet, row, 1)
        if not label:
            continue
        if _norm(label) in {_norm(name) for name in OPTION_SECTIONS}:
            continue
        raw = _cell(sheet, row, 6)
        if raw is None or _clean_text(raw) == "":
            continue
        price = _option_price(label, raw, _cell(sheet, row, 5), multiplier)
        rows.append((label, price))
    return rows


def _find_option_starts(sheet) -> dict[str, int]:
    found: dict[str, int] = {}
    for row in range(1, sheet.max_row + 1):
        title = _collection_title(_text(sheet, row, 1))
        if title:
            break
        key = _norm(_text(sheet, row, 1))
        for name in OPTION_SECTIONS:
            if key == _norm(name):
                found[name] = row
    return found


def _item_prices(
    sheet, row: int, multiplier: Decimal
) -> tuple[Decimal, Decimal, Decimal, str, str, str] | None:
    unfinished = _as_decimal(_cell(sheet, row, 8))
    finish = _as_decimal(_cell(sheet, row, 9))
    finished = _as_decimal(_cell(sheet, row, 10))
    if unfinished is None or finish is None or finished is None:
        return None
    if finished != unfinished + finish:
        finished = unfinished + finish
    cat1 = format_retail(finished, multiplier)
    cat2_amount = finished + CAT2_FINISH_ADD * finish
    cat3_amount = finished + CAT3_FINISH_ADD * finish
    cat2 = format_retail(cat2_amount, multiplier)
    cat3 = format_retail(cat3_amount, multiplier)
    return unfinished, finish, finished, cat1, cat2, cat3


def _parse_collections(
    sheet, multiplier: Decimal
) -> tuple[list[ProcessedRow], list[CatalogItem]]:
    out: list[ProcessedRow] = []
    items: list[CatalogItem] = []
    current: str | None = None
    woods = ""
    header_emitted = False
    pending_notes: list[str] = []
    include_dimensions = True

    def flush_notes() -> None:
        nonlocal pending_notes
        for note in pending_notes:
            out.append(ProcessedRow(RowKind.PROSE, [note]))
        pending_notes = []

    for row in range(1, sheet.max_row + 1):
        title = _collection_title(_text(sheet, row, 1))
        if title:
            if current:
                flush_notes()
            current = title
            woods = ""
            header_emitted = False
            include_dimensions = title != "Storage Units"
            section = title
            if title == "Canton Collection":
                section = f"{title} · {CANTON_QSWO_NOTE}"
            out.append(ProcessedRow(RowKind.SECTION, [section]))
            wood_cell = _cell(sheet, row, 8)
            wood_text = _woods_label(wood_cell)
            if (
                wood_text
                and _as_decimal(wood_cell) is None
                and "maple" in wood_text.casefold()
            ):
                woods = wood_text
            continue
        if current is None:
            continue
        wood_cell = _cell(sheet, row, 8)
        wood_text = _woods_label(wood_cell)
        if wood_text and _as_decimal(wood_cell) is None and "maple" in wood_text.casefold():
            woods = wood_text
            continue
        model = _text(sheet, row, 1)
        if _norm(model) == "model":
            continue
        prices = _item_prices(sheet, row, multiplier) if model else None
        if model and prices and _MODEL_RE.match(model):
            unfinished, finish, finished, cat1, cat2, cat3 = prices
            description = _text(sheet, row, 2)
            dimensions = _text(sheet, row, 7)
            if not header_emitted:
                prefix = COLLECTION_PREFIX if include_dimensions else STORAGE_PREFIX
                header = list(prefix) + list(_cat_headers(woods))
                out.append(ProcessedRow(RowKind.WIDE, header))
                header_emitted = True
            if include_dimensions:
                cells = [model, description, dimensions, cat1, cat2, cat3]
            else:
                cells = [model, description, cat1, cat2, cat3]
            out.append(ProcessedRow(RowKind.WIDE, cells))
            items.append(
                CatalogItem(
                    current,
                    model,
                    description,
                    dimensions,
                    unfinished,
                    finish,
                    finished,
                    cat1,
                    cat2,
                    cat3,
                )
            )
            continue
        note_bits = [
            _text(sheet, row, col)
            for col in range(1, 11)
            if _text(sheet, row, col)
        ]
        joined = " ".join(note_bits)
        if not joined or _SKIP_NOTE_RE.search(joined):
            continue
        if CALIFORNIA_KING_NOTE.casefold() in joined.casefold():
            for prev in reversed(out):
                if prev.kind != RowKind.SECTION:
                    continue
                if current and str(prev.cells[0]).startswith(current):
                    if CALIFORNIA_KING_NOTE not in str(prev.cells[0]):
                        prev.cells[0] = f"{prev.cells[0]} · {CALIFORNIA_KING_NOTE}"
                break
            continue
        if CANTON_QSWO_NOTE.casefold() in joined.casefold() and current == "Canton Collection":
            # Already in the Canton section title so continuation pages keep it.
            continue
        if current == "Storage Units" and (
            "storage footboard option" in joined.casefold()
            or "storage bed option" in joined.casefold()
            or "pricing structure for storage" in joined.casefold()
        ):
            continue
    if current:
        flush_notes()
        if current == "Storage Units" or any(
            item.section == "Storage Units" for item in items
        ):
            out.append(ProcessedRow(RowKind.PROSE, [STORAGE_FOOTBOARD_RULE]))
            out.append(ProcessedRow(RowKind.PROSE, [STORAGE_BED_RULE]))
    return out, items


def process_sunrise_workbook(
    source_path: Path = DEFAULT_SOURCE,
    *,
    multiplier: Decimal | float | str = MULTIPLIER,
) -> tuple[list[ProcessedRow], list[CatalogItem]]:
    mult = Decimal(str(multiplier))
    workbook, sheet = _open_retail(source_path)
    try:
        _assert_wholesale_base(sheet)
        out: list[ProcessedRow] = [
            ProcessedRow(RowKind.TITLE, [PAGE_TITLE]),
            ProcessedRow(RowKind.TITLE, [PAGE_SUBTITLE]),
        ]
        collection_rows, items = _parse_collections(sheet, mult)
        out.extend(collection_rows)

        finish_rows = _parse_finish_guide(sheet)
        out.append(ProcessedRow(RowKind.SECTION, [FINISH_SECTION]))
        out.append(ProcessedRow(RowKind.TABLE_HEADER, list(FINISH_HEADER)))
        for label, detail in finish_rows:
            out.append(ProcessedRow(RowKind.SKU, [label, detail]))

        starts = _find_option_starts(sheet)
        ordered = [name for name in OPTION_SECTIONS if name in starts]
        for index, name in enumerate(ordered):
            start = starts[name] + 1
            if index + 1 < len(ordered):
                stop = starts[ordered[index + 1]]
            else:
                stop = sheet.max_row + 1
                for row in range(start, sheet.max_row + 1):
                    if _collection_title(_text(sheet, row, 1)):
                        stop = row
                        break
            option_rows = _parse_option_block(sheet, start, stop, mult)
            out.append(ProcessedRow(RowKind.SECTION, [name]))
            out.append(ProcessedRow(RowKind.TABLE_HEADER, list(OPTION_HEADER)))
            for label, price in option_rows:
                out.append(ProcessedRow(RowKind.SKU, [label, price]))
    finally:
        workbook.close()

    bad = sunrise_forbidden(out)
    if bad:
        raise ValueError("Retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return out, items


def write_sunrise_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    bad = sunrise_forbidden(rows)
    if bad:
        raise ValueError("Retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(builder_name),
    )


def build_sunrise_pdf(
    source_path: Path = DEFAULT_SOURCE,
    output_path: Path = DEFAULT_PDF,
    *,
    updated: str = UPDATED,
    multiplier: Decimal | float | str = MULTIPLIER,
) -> tuple[int, int]:
    rows, items = process_sunrise_workbook(source_path, multiplier=multiplier)
    if len(items) != EXPECTED_ITEMS:
        raise ValueError(f"expected {EXPECTED_ITEMS} items, parsed {len(items)}")
    pages = write_sunrise_retail_pdf(rows, output_path, updated=updated)
    return pages, len(items)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build the Sunrise Cabinets retail PDF")
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE)
    parser.add_argument("--output", type=Path, default=DEFAULT_PDF)
    parser.add_argument("--updated", default=UPDATED)
    parser.add_argument("--multiplier", default=str(MULTIPLIER))
    args = parser.parse_args(argv)
    pages, count = build_sunrise_pdf(
        args.source,
        args.output,
        updated=args.updated,
        multiplier=args.multiplier,
    )
    print(f"Wrote {pages} pages, {count} items -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
