"""LuxCraft retail price list.

Reads the contact-stripped text extract of the 2027 poly furniture list
(effective October 5, 2026) and writes sheets/LuxCraft.pdf. Retail is
``ceil(amount * Decimal("2.5"))`` once. The staged extract is never copied
into the repo.

Left price column is Standard poly colors. Right price column is Premium
Woodgrain. Seating, tables, and fire tables keep six height columns.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path

from scripts.dealer_book import ProcessedRow, RowKind

BUILDER_NAME = "LuxCraft"
MULTIPLIER = Decimal("2.5")
UPDATED = "2026-12-12"
PRICE_LIST_DATE = "2026-10-05"
PDF_TITLE = "LuxCraft Retail Price List"
EFFECTIVE_LABEL = "Effective October 5, 2026"
DOC_TITLE = PDF_TITLE

DEFAULT_SOURCE = Path("/cursor/stores/bot/luxcraft_raw_clean.txt")
REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT = REPO_ROOT / "sheets" / "LuxCraft.pdf"

HEIGHT_NOTE = "Std = Standard Colors; Prem. WG = Premium Woodgrain."
COMPONENTS_NOTE = "Please reference ordering guide."

# The plain glider series has no swivel, so the extract has 27 glider rows
# (5APG through 2PPBAG), 147 item rows in all.
EXPECTED_COUNTS = {
    "Swings": 8,
    "Gliders": 27,
    "Benches": 6,
    "Deck Chairs": 11,
    "Deep Seating": 7,
    "Deep Seating Components": 6,
    "Seating": 15,
    "Tables": 18,
    "Fire Tables": 3,
    "Fire Pits": 2,
    "Accessories": 23,
    "Swing Accessories": 8,
    "Soft Goods": 13,
}
EXPECTED_TOTAL = sum(EXPECTED_COUNTS.values())

CUSHION_SKUS = ("LDSCSSB", "LDSCCS")
FRAME_SKUS = ("LDSAES", "LDSSBS", "LDSCOS", "LDSCS")
CLEANER_SKUS = ("POLBRI", "PBCK", "1224SSBC", "1242SSBC", "20RSSBC")

TWO_TIER = ("Item", "Description", "Standard", "Premium Woodgrain")
DEEP_SEATING = (
    "Item",
    "Description",
    "Sunbrella\nStandard",
    "Sunbrella Prem.\nWoodgrain",
    "Marine Leatherette\nStandard",
    "Marine Leatherette\nPrem. Woodgrain",
)
CUSHION = ("Item", "Description", "Sunbrella Fabric", "Marine Leatherette")
HEIGHTS = (
    "Item",
    "Description",
    "Dining Std",
    "Dining Prem. WG",
    "Counter Std",
    "Counter Prem. WG",
    "Bar Std",
    "Bar Prem. WG",
)
ONE_PRICE = ("Item", "Description", "Price")

_SECTION_LABELS = (
    "Deep Seating Components",
    "Swing Accessories",
    "Deck Chairs",
    "Deep Seating",
    "Fire Tables",
    "Fire Pits",
    "Tables Continued",
    "Soft Goods",
    "Accessories",
    "Swings",
    "Gliders",
    "Benches",
    "Seating",
    "Tables",
)
_ITEM_RE = re.compile(
    r"^([A-Z0-9]+)\s+(.+?)\s{2,}((?:NA|\d+\.\d{2})(?:\s+(?:NA|\d+\.\d{2}))*)\s*$"
)
_SKIP_RE = re.compile(r"Wholesale|PolyFrn|Continued\s", re.I)
_NOTE_RE = re.compile(
    r"See 2026 Master Catalog for each item's stock colors\.\s*"
    r"For non-stock colors,\s*add\s+(\d+\.\d{2})",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier)\b|"
    r"call\s+for|contact\s+us|polyfrnws|sugarcreek|"
    r"\b(?:phone|fax|email)\b|"
    r"[\w.+-]+@[\w.-]+\.\w+|"
    r"https?://|\bwww\.|"
    r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b",
    re.I,
)
_DASHES = ("\u2013", "\u2014")


@dataclass
class Item:
    sku: str
    description: str
    prices: list[str]


@dataclass
class ParsedList:
    sections: dict[str, list[Item]] = field(default_factory=dict)
    order: list[str] = field(default_factory=list)
    nonstock: Decimal = Decimal("50.00")

    def skus(self) -> list[str]:
        out: list[str] = []
        for name in self.order:
            out.extend(item.sku for item in self.sections[name])
        return out


def retail_ceil(amount: Decimal, multiplier: Decimal | None = None) -> int:
    """Whole dollars: ceil(amount x multiplier) with Decimal, once."""
    mult = MULTIPLIER if multiplier is None else Decimal(str(multiplier))
    value = amount if isinstance(amount, Decimal) else Decimal(str(amount))
    return int((value * mult).to_integral_value(rounding=ROUND_CEILING))


def format_retail(token: str) -> str:
    if token.upper() == "NA":
        return "NA"
    return f"${retail_ceil(Decimal(token)):,}"


def nonstock_note(amount: Decimal) -> str:
    retail = retail_ceil(amount)
    return (
        "See 2026 Master Catalog for each item's stock colors. "
        f"For non-stock colors, add ${retail:,}."
    )


def _header_cell(header: str) -> str:
    """Keep each header line wide enough for its longest word.

    The shared layout sizes a column from the first header line, then stacks
    a spaced header. A later word such as Woodgrain or Leatherette is wider
    than Premium or Marine, and the grid line slices it. A non-breaking space
    is measured as part of that line and becomes a normal space when drawn,
    so the wrapped word stays inside the column.
    """
    return "\n".join(part.replace(" ", "\u00a0") for part in header.split("\n"))


def _headers(*cells: str) -> list[str]:
    return [_header_cell(cell) for cell in cells]


def pdf_build_options() -> dict:
    """Opt-in PDF flags. Shared builder defaults stay unchanged."""
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
    }


def _section_name(line: str) -> str | None:
    for label in _SECTION_LABELS:
        if line == label or line.startswith(label + " "):
            if label == "Tables Continued":
                return "Tables"
            return label
    return None


def parse_luxcraft_text(text: str) -> ParsedList:
    """Parse the layout extract. Raises if a row or section count drifts."""
    parsed = ParsedList()
    current: str | None = None
    for lineno, raw in enumerate(text.splitlines(), start=1):
        line = raw.strip()
        if not line:
            continue
        note = _NOTE_RE.search(line)
        if note:
            parsed.nonstock = Decimal(note.group(1))
            continue
        if _SKIP_RE.search(line):
            continue
        section = _section_name(line)
        if section:
            current = section
            if section not in parsed.sections:
                parsed.sections[section] = []
                parsed.order.append(section)
            continue
        match = _ITEM_RE.match(line)
        if match is None or current is None:
            raise ValueError(f"line {lineno} is not an item or section: {line!r}")
        sku = match.group(1)
        description = re.sub(r"\s+", " ", match.group(2)).strip()
        prices = match.group(3).split()
        parsed.sections[current].append(Item(sku, description, prices))

    if parsed.order != list(EXPECTED_COUNTS):
        raise ValueError(f"section order {parsed.order} != {list(EXPECTED_COUNTS)}")
    for name, count in EXPECTED_COUNTS.items():
        got = len(parsed.sections.get(name, []))
        if got != count:
            raise ValueError(f"{name}: expected {count} items, parsed {got}")
    skus = parsed.skus()
    if len(skus) != EXPECTED_TOTAL or len(set(skus)) != EXPECTED_TOTAL:
        raise ValueError(f"expected {EXPECTED_TOTAL} unique SKUs, parsed {len(skus)}")
    _require_price_counts(parsed)
    return parsed


def _require_price_counts(parsed: ParsedList) -> None:
    two = (
        "Swings",
        "Gliders",
        "Benches",
        "Deck Chairs",
        "Deep Seating Components",
        "Fire Pits",
    )
    six = ("Seating", "Tables", "Fire Tables")
    for name in two:
        for item in parsed.sections[name]:
            if len(item.prices) != 2:
                raise ValueError(f"{item.sku} expected 2 prices, got {item.prices}")
    for item in parsed.sections["Deep Seating"]:
        if len(item.prices) != 4:
            raise ValueError(f"{item.sku} expected 4 prices, got {item.prices}")
    for name in six:
        for item in parsed.sections[name]:
            if len(item.prices) != 6:
                raise ValueError(f"{item.sku} expected 6 prices, got {item.prices}")
    for item in parsed.sections["Accessories"]:
        expect = 1 if item.sku in CLEANER_SKUS else 2
        if len(item.prices) != expect:
            raise ValueError(f"{item.sku} expected {expect} prices, got {item.prices}")
    for name in ("Swing Accessories", "Soft Goods"):
        for item in parsed.sections[name]:
            if len(item.prices) != 1:
                raise ValueError(f"{item.sku} expected 1 price, got {item.prices}")
    component_skus = [item.sku for item in parsed.sections["Deep Seating Components"]]
    if tuple(sku for sku in component_skus if sku in FRAME_SKUS) != FRAME_SKUS:
        raise ValueError(f"frame SKUs {component_skus}")
    if tuple(sku for sku in component_skus if sku in CUSHION_SKUS) != CUSHION_SKUS:
        raise ValueError(f"cushion SKUs {component_skus}")
    accessory_skus = [item.sku for item in parsed.sections["Accessories"]]
    if tuple(sku for sku in accessory_skus if sku in CLEANER_SKUS) != CLEANER_SKUS:
        raise ValueError(f"cleaner SKUs {accessory_skus}")


def _table(header: tuple[str, ...] | list[str], items: list[Item]) -> list[ProcessedRow]:
    rows = [ProcessedRow(RowKind.WIDE, _headers(*header))]
    width = len(header) - 2
    for item in items:
        if len(item.prices) != width:
            raise ValueError(f"{item.sku} has {len(item.prices)} prices for {header}")
        cells = [item.sku, item.description, *[format_retail(p) for p in item.prices]]
        rows.append(ProcessedRow(RowKind.WIDE, cells))
    return rows


def _by_sku(items: list[Item], skus: tuple[str, ...]) -> list[Item]:
    wanted = set(skus)
    picked = [item for item in items if item.sku in wanted]
    if tuple(item.sku for item in picked) != skus:
        raise ValueError(f"SKU order {[i.sku for i in picked]} != {skus}")
    return picked


def build_rows(parsed: ParsedList) -> list[ProcessedRow]:
    """Retail rows for the shared PDF builder. No source amounts remain."""
    note = nonstock_note(parsed.nonstock)
    components = parsed.sections["Deep Seating Components"]
    accessories = parsed.sections["Accessories"]
    frames = _by_sku(components, FRAME_SKUS)
    cushions = _by_sku(components, CUSHION_SKUS)
    cleaners = _by_sku(accessories, CLEANER_SKUS)
    accessory_items = [item for item in accessories if item.sku not in CLEANER_SKUS]

    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [PDF_TITLE]),
        ProcessedRow(RowKind.SUBHEAD, [EFFECTIVE_LABEL]),
        ProcessedRow(RowKind.SUBHEAD, [note]),
        ProcessedRow(RowKind.SECTION, ["Swings"]),
        *_table(TWO_TIER, parsed.sections["Swings"]),
        ProcessedRow(RowKind.SECTION, ["Gliders"]),
        *_table(TWO_TIER, parsed.sections["Gliders"]),
        ProcessedRow(RowKind.SECTION, ["Benches"]),
        *_table(TWO_TIER, parsed.sections["Benches"]),
        ProcessedRow(RowKind.SECTION, ["Deck Chairs"]),
        *_table(TWO_TIER, parsed.sections["Deck Chairs"]),
        ProcessedRow(RowKind.SECTION, ["Deep Seating"]),
        *_table(DEEP_SEATING, parsed.sections["Deep Seating"]),
        ProcessedRow(RowKind.SECTION, ["Deep Seating Components"]),
        ProcessedRow(RowKind.PROSE, [COMPONENTS_NOTE]),
        ProcessedRow(RowKind.SECTION, ["Deep Seating Frame Components"]),
        *_table(TWO_TIER, frames),
        ProcessedRow(RowKind.SECTION, ["Deep Seating Cushion Sets"]),
        *_table(CUSHION, cushions),
        ProcessedRow(RowKind.SECTION, ["Seating"]),
        ProcessedRow(RowKind.PROSE, [HEIGHT_NOTE]),
        *_table(HEIGHTS, parsed.sections["Seating"]),
        ProcessedRow(RowKind.SECTION, ["Tables"]),
        ProcessedRow(RowKind.PROSE, [HEIGHT_NOTE]),
        *_table(HEIGHTS, parsed.sections["Tables"]),
        ProcessedRow(RowKind.SECTION, ["Fire Tables"]),
        ProcessedRow(RowKind.PROSE, [HEIGHT_NOTE]),
        *_table(HEIGHTS, parsed.sections["Fire Tables"]),
        ProcessedRow(RowKind.SECTION, ["Fire Pits"]),
        *_table(TWO_TIER, parsed.sections["Fire Pits"]),
        ProcessedRow(RowKind.SECTION, ["Accessories"]),
        *_table(TWO_TIER, accessory_items),
        ProcessedRow(RowKind.SECTION, ["Accessories: Cleaners & Burner Covers"]),
        *_table(ONE_PRICE, cleaners),
        ProcessedRow(RowKind.SECTION, ["Swing Accessories"]),
        *_table(ONE_PRICE, parsed.sections["Swing Accessories"]),
        ProcessedRow(RowKind.SECTION, ["Soft Goods"]),
        *_table(ONE_PRICE, parsed.sections["Soft Goods"]),
        ProcessedRow(RowKind.SUBHEAD, [note]),
    ]
    bad = forbidden_text(rows)
    if bad:
        raise ValueError("retail rows contain forbidden text: " + "; ".join(bad[:8]))
    return rows


def forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for row in rows:
        for cell in row.cells:
            text = str(cell).replace("\n", " ")
            if _FORBIDDEN_RE.search(text) or any(dash in text for dash in _DASHES):
                bad.append(text)
    return bad


def write_luxcraft_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    output_path.parent.mkdir(parents=True, exist_ok=True)
    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(),
    )


def write_from_path(source: Path, output_path: Path) -> ParsedList:
    if not source.is_file():
        raise FileNotFoundError(f"LuxCraft source extract not found: {source}")
    parsed = parse_luxcraft_text(source.read_text(encoding="utf-8"))
    rows = build_rows(parsed)
    write_luxcraft_pdf(rows, output_path)
    return parsed


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build the LuxCraft retail price list PDF.")
    parser.add_argument("source", nargs="?", type=Path, default=DEFAULT_SOURCE)
    parser.add_argument("-o", "--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args(argv)
    parsed = write_from_path(args.source, args.output)
    print(f"Wrote {args.output} ({len(parsed.skus())} SKUs)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
