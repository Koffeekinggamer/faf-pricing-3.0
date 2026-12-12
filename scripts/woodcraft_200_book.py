"""200 Woodcraft retail book.

Reads the April 6, 2026 price list and the Summer 2026 Benning Bookcase
flyer. Retail for each wood column is

    ceil(Decimal(str(red_oak_wholesale)) * (1 + tier) * 2.7)

from column E. The Markup helper (columns R, T, U) is ignored. Colwood
sections also show the dedicated Rustic Hickory (Burnt) / Rustic Maple
(Stained) wholesale in column F, priced with the same 2.7 factor and no
extra tier. Benning Bookcase 3676BC is wholesale 1095 with tiers through
+50%. It has no Walnut Prime price.
"""

from __future__ import annotations

import argparse
import html
import re
import zipfile
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_UP
from pathlib import Path
from typing import Any

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import transform_text_prices

BUILDER_NAME = "200 Woodcraft"
MULTIPLIER = Decimal("2.7")
PRICE_LIST_DATE = "2026-04-06"
UPDATED = "2026-12-12"
PDF_NAME = "sheets/200_Woodcraft.pdf"
DOC_TITLE = "200 Woodcraft - Foothills Amish Furniture"
PAGE_TITLE = "200 Woodcraft Retail Price List"
PAGE_SUBTITLE = "Effective April 6, 2026"
BENNING_SECTION = "Benning Bookcase (New for Summer 2026)"
BENNING_SKU = "3676BC"
BENNING_DESCRIPTION = "Bookcase"

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_PRICELIST = Path(
    "/cursor/stores/bot/200_Woodcraft_2026_Pricelist_0526_clean.xlsx"
)
DEFAULT_BENNING = Path(
    "/cursor/stores/bot/200_Woodcraft_Benning_Bookcase_0626_clean.xlsx"
)

# Approved D2: the flyer drawing lists Walnut Prime, and we do not price it.
BENNING_EXCLUDED_TIER = Decimal("0.90")

_PERCENT_LINE_RE = re.compile(r"^\+?\d+\s*%$")
_PERCENT_VALUE_RE = re.compile(r"(\d+(?:\.\d+)?)\s*%")
_SECTION_DRW_RE = re.compile(r"^#00\s+DRW\s+Units$", re.I)
_FLOOR_MODEL_RE = re.compile(r"floor\s+model", re.I)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier)\b|"
    r"call\s+for|contact\s+us|net\s+30|first\s+time\s+floor\s+model|"
    r"\bsheet1\b",
    re.I,
)
_DASHES = ("\u2010", "\u2011", "\u2012", "\u2013", "\u2014", "\u2015")

LEGEND = (
    "Wood prices run left to right after Dimensions. "
    "1 Red Oak. "
    "2 Sap Cherry, Wormy Maple, Brown Maple, Rustic Cherry, "
    "Rustic Red Oak, Rustic Brown Maple. "
    "3 Flat Sawn Rustic White Oak. "
    "4 Rustic QSWO, Rustic Hickory, Cherry. "
    "5 Rustic Walnut, Elm, Hickory, Rustic Walnut & Wormy Maple Combo. "
    "6 Curly Tiger Maple, Hard Maple. "
    "7 QSWO, Flat Sawn White Oak. "
    "8 Walnut Prime. "
    "Colwood sections insert Rustic Hickory (Burnt) and Rustic Maple (Stained) "
    "immediately after Red Oak. "
    "Benning Bookcase is new for Summer 2026 and has no Walnut Prime column."
)


@dataclass
class PriceColumn:
    header: str
    tier: Decimal | None
    source: str  # "E" red-oak basis, or "F" Colwood finish price


@dataclass
class CatalogItem:
    sku: str
    description: str
    dimensions: str
    wholesale_e: Decimal
    wholesale_f: Decimal | None = None
    section: str = ""


@dataclass
class CatalogSection:
    title: str
    columns: list[PriceColumn]
    items: list[CatalogItem] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def colwood(self) -> bool:
        return any(col.source == "F" for col in self.columns)


@dataclass
class WoodcraftCatalog:
    sections: list[CatalogSection]
    columns: list[PriceColumn]

    @property
    def items(self) -> list[CatalogItem]:
        return [item for section in self.sections for item in section.items]

    @property
    def priced_count(self) -> int:
        return len(self.items)


def pdf_build_options() -> dict[str, Any]:
    """Opt-in PDF flags. Shared builder defaults stay unchanged."""
    return {
        "all_landscape": True,
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "compact_first_page": True,
        "document_title": DOC_TITLE,
        "invariant": True,
    }


def retail_amount(wholesale: Decimal, tier: Decimal = Decimal(0)) -> int:
    """ceil(wholesale * (1 + tier) * 2.7) in whole dollars."""
    product = wholesale * (Decimal(1) + tier) * MULTIPLIER
    return int(product.to_integral_value(rounding=ROUND_UP))


def money(amount: int) -> str:
    return f"${amount:,}"


def _as_decimal(value: Any) -> Decimal:
    if isinstance(value, bool) or value is None:
        raise TypeError(value)
    if isinstance(value, Decimal):
        return value
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        return Decimal(str(value))
    text = str(value).strip().replace(",", "").replace("$", "")
    return Decimal(text)


def _is_number(value: Any) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float, Decimal)):
        return True
    if isinstance(value, str):
        try:
            _as_decimal(value)
        except Exception:
            return False
        return True
    return False


def clean_inline(value: Any) -> str:
    """Single-line display text. No em/en dashes, no non-breaking spaces."""
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").replace("\u00ad", "")
    text = (
        text.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
    )
    for dash in _DASHES:
        text = text.replace(dash, "-")
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", " ")
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def clean_note(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").replace("\u00ad", "")
    text = (
        text.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
    )
    for dash in _DASHES:
        text = text.replace(dash, "-")
    lines = []
    for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = re.sub(r"[ \t]+", " ", line).strip()
        if line:
            lines.append(line)
    return "\n".join(lines)


def _section_title(value: Any) -> str:
    title = clean_inline(value)
    title = re.sub(r"\s+", " ", title).strip()
    if _SECTION_DRW_RE.match(title):
        return "#00 Drawer Units"
    return title


def _percent_tier(value: Any) -> Decimal | None:
    if value is None:
        return None
    match = _PERCENT_VALUE_RE.search(str(value))
    if not match:
        return None
    return Decimal(match.group(1)) / Decimal(100)


def _species_words(cell: Any) -> list[str]:
    words: list[str] = []
    for raw_line in str(cell or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = clean_inline(raw_line)
        if not line or _PERCENT_LINE_RE.match(line):
            continue
        if line == "&":
            if words:
                words[-1] = f"{words[-1]} &"
            continue
        if line.startswith("R. "):
            line = "Rustic " + line[3:]
        words.append(line)
    return words


def _colwood_header(cell: Any) -> str:
    parts: list[str] = []
    for raw_line in str(cell or "").replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        line = clean_inline(raw_line)
        if not line:
            continue
        line = re.sub(r"^R\.?\s+", "Rustic ", line)
        if ":" in line:
            wood, finish = line.split(":", 1)
            parts.append(f"{wood.strip()} ({finish.strip()})")
        else:
            parts.append(line)
    return " ".join(parts)


def _price_columns(ws: Any) -> list[PriceColumn]:
    """Red Oak plus one column per distinct upcharge tier in H:P."""
    red = clean_inline(ws.cell(3, 5).value) or "Red Oak"
    columns = [PriceColumn(red, Decimal(0), "E")]
    grouped: list[tuple[Decimal, list[str]]] = []
    for col in range(8, 17):  # H:P
        tier = _percent_tier(ws.cell(4, col).value)
        if tier is None:
            tier = _percent_tier(ws.cell(3, col).value)
        if tier is None:
            raise ValueError(f"Missing wood tier percent in column {col}")
        words = _species_words(ws.cell(3, col).value)
        if grouped and grouped[-1][0] == tier:
            grouped[-1][1].extend(words)
        else:
            grouped.append((tier, list(words)))
    if len(grouped) != 7:
        raise ValueError(f"Expected 7 wood tiers, found {len(grouped)}")
    for tier, words in grouped:
        header = " ".join(words).strip()
        if not header:
            raise ValueError(f"Empty wood header for tier {tier}")
        columns.append(PriceColumn(header, tier, "E"))
    return columns


def _scale_note(text: str) -> str:
    lines = []
    for line in text.split("\n"):
        lines.append(transform_text_prices(line, float(MULTIPLIER)))
    return "\n".join(lines)


def _sku_cell(value: Any) -> str:
    sku = clean_inline(value)
    if not sku or not re.search(r"\d", sku):
        return ""
    return sku


def parse_pricelist(path: Path) -> tuple[list[CatalogSection], list[PriceColumn]]:
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb.active
        columns = _price_columns(ws)
        sections: list[CatalogSection] = []
        current: CatalogSection | None = None
        for row in range(1, (ws.max_row or 0) + 1):
            raw_a = ws.cell(row, 1).value
            raw_e = ws.cell(row, 5).value
            raw_f = ws.cell(row, 6).value
            label = clean_inline(raw_a)
            if label.startswith("#") and not _is_number(raw_e):
                title = _section_title(raw_a)
                section_columns = list(columns)
                header_f = clean_inline(raw_f) if isinstance(raw_f, str) else ""
                if header_f:
                    section_columns = [
                        columns[0],
                        PriceColumn(_colwood_header(raw_f), None, "F"),
                        *columns[1:],
                    ]
                current = CatalogSection(title, section_columns)
                sections.append(current)
                continue
            if _is_number(raw_e):
                if current is None:
                    raise ValueError(f"Priced row {row} is outside a section")
                wholesale_f = _as_decimal(raw_f) if _is_number(raw_f) else None
                if current.colwood and wholesale_f is None:
                    raise ValueError(f"Colwood row {row} is missing its finish price")
                current.items.append(
                    CatalogItem(
                        sku=_sku_cell(raw_a),
                        description=clean_inline(ws.cell(row, 2).value),
                        dimensions=clean_inline(ws.cell(row, 3).value),
                        wholesale_e=_as_decimal(raw_e),
                        wholesale_f=wholesale_f,
                        section=current.title,
                    )
                )
                continue
            note = clean_note(raw_a)
            if not note or current is None:
                continue
            if _FORBIDDEN_RE.search(note):
                continue
            current.notes.append(_scale_note(note))
        return sections, columns
    finally:
        wb.close()


def _drawing_texts(path: Path) -> list[str]:
    texts: list[str] = []
    with zipfile.ZipFile(path) as archive:
        names = [
            name
            for name in archive.namelist()
            if name.startswith("xl/drawings/drawing") and name.endswith(".xml")
        ]
        for name in names:
            xml = archive.read(name).decode("utf-8")
            texts.extend(html.unescape(part) for part in re.findall(r"<a:t[^>]*>(.*?)</a:t>", xml))
    return texts


def benning_tiers(path: Path, known: list[PriceColumn]) -> list[Decimal]:
    """Tiers printed on the flyer, excluding the floor-model note and Walnut Prime."""
    found: list[Decimal] = []
    for text in _drawing_texts(path):
        if _FLOOR_MODEL_RE.search(text):
            continue
        if re.search(r"walnut\s+prime", text, re.I):
            continue
        if text.strip().startswith("-"):
            continue
        match = _PERCENT_VALUE_RE.search(text)
        if not match:
            continue
        tier = Decimal(match.group(1)) / Decimal(100)
        if tier == BENNING_EXCLUDED_TIER or tier <= 0:
            continue
        if tier not in found:
            found.append(tier)
    if not found:
        found = [
            col.tier
            for col in known
            if col.tier is not None and col.tier > 0 and col.tier != BENNING_EXCLUDED_TIER
        ]
    known_tiers = {col.tier for col in known if col.tier is not None}
    missing = [tier for tier in found if tier not in known_tiers]
    if missing:
        raise ValueError(f"Benning tiers not on the main list: {missing}")
    return found


def _fix_benning_dimensions(dimensions: str) -> str:
    """The flyer labels the width with H. 36"H x 13 3/4"D x 76"H is 36"W."""
    return re.sub(
        r'^(\d+(?: \d+/\d+)?)"H\b',
        lambda match: f'{match.group(1)}"W',
        dimensions,
        count=1,
    )


def parse_benning(path: Path, known: list[PriceColumn]) -> CatalogSection:
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        ws = wb.active
        sku = ""
        dimensions = ""
        wholesale: Decimal | None = None
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                if isinstance(cell, str) and BENNING_SKU in cell:
                    sku = BENNING_SKU
                elif isinstance(cell, str) and "x" in cell.casefold() and any(
                    ch.isdigit() for ch in cell
                ):
                    dimensions = _fix_benning_dimensions(clean_inline(cell))
                elif _is_number(cell) and wholesale is None:
                    wholesale = _as_decimal(cell)
        if sku != BENNING_SKU or wholesale is None or not dimensions:
            raise ValueError("Benning flyer is missing 3676BC, its price, or its size")
    finally:
        wb.close()

    tiers = benning_tiers(path, known)
    by_tier = {col.tier: col for col in known if col.tier is not None}
    columns = [by_tier[Decimal(0)]]
    for tier in tiers:
        columns.append(by_tier[tier])
    if any(col.tier == BENNING_EXCLUDED_TIER for col in columns):
        raise ValueError("Benning must not price Walnut Prime")
    return CatalogSection(
        BENNING_SECTION,
        columns,
        [
            CatalogItem(
                sku=sku,
                description=BENNING_DESCRIPTION,
                dimensions=dimensions,
                wholesale_e=wholesale,
                section=BENNING_SECTION,
            )
        ],
    )


def load_catalog(pricelist: Path, benning: Path) -> WoodcraftCatalog:
    sections, columns = parse_pricelist(pricelist)
    sections.append(parse_benning(benning, columns))
    catalog = WoodcraftCatalog(sections, columns)
    _validate_catalog(catalog)
    return catalog


def _validate_catalog(catalog: WoodcraftCatalog) -> None:
    main = [section for section in catalog.sections if section.title != BENNING_SECTION]
    if len(main) != 50:
        raise ValueError(f"Expected 50 main sections, found {len(main)}")
    main_items = [item for section in main for item in section.items]
    if len(main_items) != 291:
        raise ValueError(f"Expected 291 main priced rows, found {len(main_items)}")
    if catalog.priced_count != 292:
        raise ValueError(f"Expected 292 priced rows, found {catalog.priced_count}")
    benning = [section for section in catalog.sections if section.title == BENNING_SECTION]
    if len(benning) != 1 or len(benning[0].items) != 1:
        raise ValueError("Benning Bookcase 3676BC was not added")
    if benning[0].items[0].sku != BENNING_SKU:
        raise ValueError("Benning SKU missing")
    colwood = [section for section in main if section.colwood]
    if len(colwood) != 3:
        raise ValueError(f"Expected 3 Colwood sections, found {len(colwood)}")
    for section in catalog.sections:
        if not section.items:
            raise ValueError(f"Section {section.title!r} has no priced rows")
        for note in section.notes:
            if _FORBIDDEN_RE.search(note) or "\u2014" in note or "\u2013" in note:
                raise ValueError(f"Note failed the retail text check: {note!r}")
    if retail_amount(Decimal(1095)) != 2957:
        raise ValueError("Benning Red Oak retail is not $2,957")


def item_prices(item: CatalogItem, columns: list[PriceColumn]) -> list[int | None]:
    prices: list[int | None] = []
    for column in columns:
        if column.source == "F":
            if item.wholesale_f is None:
                prices.append(None)
            else:
                prices.append(retail_amount(item.wholesale_f))
            continue
        if column.tier is None:
            prices.append(None)
            continue
        prices.append(retail_amount(item.wholesale_e, column.tier))
    return prices


def _assert_retail_text(value: str) -> None:
    if _FORBIDDEN_RE.search(value) or "\u2014" in value or "\u2013" in value:
        raise ValueError(f"Retail text failed the wording check: {value!r}")


def catalog_rows(catalog: WoodcraftCatalog) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [PAGE_TITLE]),
        ProcessedRow(RowKind.SUBHEAD, [PAGE_SUBTITLE]),
        ProcessedRow(RowKind.PROSE, [LEGEND]),
    ]
    _assert_retail_text(PAGE_TITLE)
    _assert_retail_text(PAGE_SUBTITLE)
    _assert_retail_text(LEGEND)
    _assert_retail_text(DOC_TITLE)
    for section in catalog.sections:
        _assert_retail_text(section.title)
        rows.append(ProcessedRow(RowKind.SECTION, [section.title]))
        headers = ["Item", "Description", "Dimensions"] + [
            column.header for column in section.columns
        ]
        for header in headers:
            _assert_retail_text(header)
        rows.append(ProcessedRow(RowKind.WIDE, headers))
        for item in section.items:
            cells: list[str] = [item.sku, item.description, item.dimensions]
            for price in item_prices(item, section.columns):
                cells.append("" if price is None else money(price))
            for cell in cells:
                _assert_retail_text(cell)
            rows.append(ProcessedRow(RowKind.WIDE, cells))
        for note in section.notes:
            _assert_retail_text(note)
            rows.append(ProcessedRow(RowKind.PROSE, [note]))
    return rows


def write_woodcraft_pdf(
    catalog: WoodcraftCatalog,
    output_path: Path,
    *,
    updated: str = UPDATED,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    rows = catalog_rows(catalog)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    return build_retail_pdf_processed(
        rows,
        builder_name=BUILDER_NAME,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(),
    )


def update_builder_record() -> None:
    from scripts.builders_data import upsert_builder

    upsert_builder(
        BUILDER_NAME,
        PDF_NAME,
        UPDATED,
        price_list_date=PRICE_LIST_DATE,
    )


def build_woodcraft_pdf(
    pricelist: Path,
    benning: Path,
    output_path: Path,
    *,
    updated: str = UPDATED,
    update_catalog: bool = False,
) -> WoodcraftCatalog:
    catalog = load_catalog(pricelist, benning)
    write_woodcraft_pdf(catalog, output_path, updated=updated)
    if update_catalog:
        update_builder_record()
    return catalog


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Build the 200 Woodcraft retail PDF")
    parser.add_argument("--pricelist", type=Path, default=DEFAULT_PRICELIST)
    parser.add_argument("--benning", type=Path, default=DEFAULT_BENNING)
    parser.add_argument(
        "--output",
        type=Path,
        default=REPO_ROOT / "sheets" / "200_Woodcraft.pdf",
    )
    parser.add_argument("--updated", default=UPDATED)
    args = parser.parse_args(argv)
    if not args.pricelist.is_file():
        raise SystemExit(f"Price list not found: {args.pricelist}")
    if not args.benning.is_file():
        raise SystemExit(f"Benning flyer not found: {args.benning}")
    official = (REPO_ROOT / "sheets" / "200_Woodcraft.pdf").resolve()
    catalog = build_woodcraft_pdf(
        args.pricelist,
        args.benning,
        args.output,
        updated=args.updated,
        update_catalog=args.output.resolve() == official,
    )
    print(
        f"Wrote {args.output} "
        f"({catalog.priced_count} priced items, {len(catalog.sections)} sections)"
    )


if __name__ == "__main__":
    main()
