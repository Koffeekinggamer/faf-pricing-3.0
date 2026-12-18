"""Country Hill Rocker Shop one-page list → retail rows (×2.7, whole dollars).

The source is a single pdftotext -layout page. Retail is Decimal
ceil(wholesale × 2.7), applied once. Address, phone, fax, and the
call-for fabric line never print. Blank wood cells stay blank.
"""

from __future__ import annotations

import re
import subprocess
from decimal import Decimal, ROUND_UP
from pathlib import Path
from typing import Any

from scripts.dealer_book import ProcessedRow, RowKind

BUILDER = "Country Hill Rocker Shop"
MULTIPLIER = 2.7
PRICE_LIST_DATE = "2026-03-01"
DOC_TITLE = "Country Hill Rocker Shop Retail Price List"

# pdftotext -layout puts the Oak dollar sign before this column and the
# Rustic Hickory dollar sign after it. Split-hickory lines are not assigned
# this way; both of those prices belong in the hickory column.
OAK_PRICE_BEFORE = 100

_ROCKERS_HEADER = [
    "Item",
    "Oak (Standard)",
    "Rustic Hickory\nWalnut & Wormy Maple",
]
_TABLES_HEADER = ["Item", "Oak", "Rustic Hickory"]
_CHAIRS_HEADER = [
    "Item",
    "Oak",
    "Rustic Hickory\nWalnut & Wormy Maple",
]
_BENCH_HEADER = ["Item", "Oak", "Rustic Hickory"]

_PRICE_RE = re.compile(r"\$\s*(\d[\d,]*(?:\.\d+)?)")
_EFFECTIVE_RE = re.compile(
    r"\beffective\s+([A-Za-z]+),?\s*(\d{4})\b",
    re.I,
)
_SPLIT_RE = re.compile(
    r"^(?P<label>.*?Rocker)\s+Split Hickory\s*[-–—]?\s*\$\s*(?P<plain>\d[\d,]*(?:\.\d+)?)"
    r".*?Split Hickory\s+w\s*/\s*Arms\s*[-–—]?\s*\$\s*(?P<arms>\d[\d,]*(?:\.\d+)?)",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*)\b"
    r"|net\s*30"
    r"|call\s+for"
    r"|\bcontact\b"
    r"|[\w.+-]+@[\w.-]+\.\w+"
    r"|\b(?:phone|fax|e-?mail)\s*:"
    r"|\bph\s*:"
    r"|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bfredericksburg\b"
    r"|\bsalt\s+creek\b"
    r"|\b44627\b"
    r"|quick\s*ship",
    re.I,
)
_DASHES = ("\u2010", "\u2011", "\u2012", "\u2013", "\u2014", "\u2212")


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
        "keep_grouped_headers": True,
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
    if retail <= 0:
        return ""
    return f"${retail:,}"


def country_hill_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(mark in text for mark in _DASHES) or "-" in text:
                bad.append(text)
            if re.search(r"\$\d[\d,]*\.\d", text):
                bad.append(text)
            if text.strip() in {"$0", "0"}:
                bad.append(text)
    return bad


def read_country_hill_layout(path: Path) -> str:
    """Read one price list with pdftotext -layout. The file is not copied."""
    path = Path(path)
    if not path.is_file():
        raise ValueError(f"Not found: {path}")
    try:
        proc = subprocess.run(
            ["pdftotext", "-layout", str(path), "-"],
            check=True,
            capture_output=True,
            text=True,
        )
    except (OSError, subprocess.CalledProcessError) as exc:
        raise ValueError(f"pdftotext -layout failed for {path.name}") from exc
    return proc.stdout


def is_country_hill_layout(text: str) -> bool:
    low = text.casefold()
    return (
        "rockers & gliders" in low
        and "rocker cushions" in low
        and "dining tables" in low
        and "dining chairs" in low
        and "bench with slatted top" in low
        and "outdoor finish" in low
        and "hall tree" in low
        and "optional rubbed through" in low
    )


def process_country_hill_text(
    text: str,
    *,
    multiplier: float = MULTIPLIER,
) -> tuple[list[ProcessedRow], dict[str, Any]]:
    if not is_country_hill_layout(text):
        raise ValueError("Text is not a Country Hill Rocker Shop price list")

    parsed = _parse_layout(text)
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [DOC_TITLE])]
    rows.append(ProcessedRow(RowKind.SECTION, ["Rockers & Gliders"]))
    if parsed["effective"]:
        rows.append(ProcessedRow(RowKind.PROSE, [parsed["effective"]]))
    if parsed["finishing"]:
        rows.append(ProcessedRow(RowKind.PROSE, [parsed["finishing"]]))
    rows.append(ProcessedRow(RowKind.SUBHEAD, ["Optional rubbed through finish"]))
    rows.append(ProcessedRow(RowKind.WIDE, list(_ROCKERS_HEADER)))
    for name, oak, hickory in parsed["rockers"]:
        rows.append(ProcessedRow(RowKind.WIDE, [_cell(name), _price(oak, multiplier), _price(hickory, multiplier)]))

    rows.append(ProcessedRow(RowKind.SECTION, ["Rocker Cushions"]))
    for name, amount in parsed["cushions"]:
        rows.append(ProcessedRow(RowKind.WIDE, [_cell(name), _price(amount, multiplier)]))

    rows.append(ProcessedRow(RowKind.SECTION, ["Dining Tables"]))
    rows.append(ProcessedRow(RowKind.WIDE, list(_TABLES_HEADER)))
    for name, oak, hickory in parsed["tables"]:
        rows.append(ProcessedRow(RowKind.WIDE, [_cell(name), _price(oak, multiplier), _price(hickory, multiplier)]))

    rows.append(ProcessedRow(RowKind.SECTION, ["Dining Chairs"]))
    rows.append(ProcessedRow(RowKind.WIDE, list(_CHAIRS_HEADER)))
    for name, oak, hickory in parsed["chairs"]:
        rows.append(ProcessedRow(RowKind.WIDE, [_cell(name), _price(oak, multiplier), _price(hickory, multiplier)]))

    rows.append(ProcessedRow(RowKind.SECTION, ["Bench with Slatted Top"]))
    rows.append(ProcessedRow(RowKind.WIDE, list(_BENCH_HEADER)))
    for name, oak, hickory in parsed["benches"]:
        rows.append(ProcessedRow(RowKind.WIDE, [_cell(name), _price(oak, multiplier), _price(hickory, multiplier)]))

    rows.append(ProcessedRow(RowKind.SECTION, ["Add ons"]))
    for amount in parsed["addons"]:
        rows.append(
            ProcessedRow(
                RowKind.WIDE,
                ["Outdoor Finish available, add", _price(amount, multiplier)],
            )
        )

    item_count = (
        len(parsed["rockers"])
        + len(parsed["cushions"])
        + len(parsed["tables"])
        + len(parsed["chairs"])
        + len(parsed["benches"])
        + len(parsed["addons"])
    )
    stats = {
        "items": item_count,
        "blocks": 6,
        "rockers": len(parsed["rockers"]),
        "cushions": len(parsed["cushions"]),
        "tables": len(parsed["tables"]),
        "chairs": len(parsed["chairs"]),
        "benches": len(parsed["benches"]),
        "addons": len(parsed["addons"]),
        "multiplier": float(multiplier),
    }
    return rows, stats


def process_country_hill_pdf(
    path: Path,
    *,
    multiplier: float = MULTIPLIER,
) -> tuple[list[ProcessedRow], dict[str, Any]]:
    return process_country_hill_text(read_country_hill_layout(path), multiplier=multiplier)


def write_country_hill_retail_pdf(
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


def _parse_layout(text: str) -> dict[str, Any]:
    rockers: list[tuple[str, Decimal | None, Decimal | None]] = []
    cushions: list[tuple[str, Decimal]] = []
    tables: list[tuple[str, Decimal | None, Decimal | None]] = []
    chairs: list[tuple[str, Decimal | None, Decimal | None]] = []
    benches: list[tuple[str, Decimal | None, Decimal | None]] = []
    addons: list[Decimal] = []
    effective = ""
    finishing = ""
    current = ""
    buckets = {
        "rockers": rockers,
        "tables": tables,
        "chairs": chairs,
        "benches": benches,
    }

    for raw in text.splitlines():
        line = raw.rstrip()
        found = _EFFECTIVE_RE.search(line)
        if found and not effective:
            effective = f"Prices effective {found.group(1)} {found.group(2)}"
        if re.search(r"all prices include finishing", line, re.I):
            finishing = "All Prices Include Finishing"
            continue
        if _skip_line(line):
            continue
        if re.search(r"optional\s+rubbed\s+through", line, re.I):
            continue
        kind = _section_kind(line)
        if kind and kind != "outdoor":
            current = kind
            continue
        if kind == "outdoor":
            current = "outdoor"
        if current == "outdoor":
            amount = _only_price(line)
            if amount is not None:
                addons.append(amount)
            continue
        if not current or "$" not in line:
            continue
        if current == "cushions":
            amount = _only_price(line)
            label = _with_each(_product_label(line), line)
            if amount is None or not label:
                continue
            cushions.append((label, amount))
            continue
        split = _SPLIT_RE.search(line)
        if split and current == "rockers":
            label = _clean_label(split.group("label"))
            plain = _decimal(split.group("plain"))
            arms = _decimal(split.group("arms"))
            rockers.append((label, None, plain))
            rockers.append((f"{label} with Arms", None, arms))
            continue
        if current not in buckets:
            continue
        label = _product_label(line)
        oak, hickory = _column_prices(line)
        if not label or (oak is None and hickory is None):
            continue
        buckets[current].append((label, oak, hickory))

    if not rockers or not cushions or not tables or not chairs or not benches or not addons:
        raise ValueError("Country Hill price list is missing a priced section")
    if not effective:
        raise ValueError("Country Hill price list has no effective month")
    return {
        "rockers": rockers,
        "cushions": cushions,
        "tables": tables,
        "chairs": chairs,
        "benches": benches,
        "addons": addons,
        "effective": _clean_label(effective),
        "finishing": finishing,
    }


def _section_kind(line: str) -> str:
    low = line.casefold()
    if "rockers" in low and "gliders" in low:
        return "rockers"
    if "rocker cushions" in low:
        return "cushions"
    if "dining tables" in low:
        return "tables"
    if "dining chairs" in low:
        return "chairs"
    if "bench with slatted top" in low and "$" not in line:
        return "benches"
    if "outdoor finish" in low:
        return "outdoor"
    return ""


def _skip_line(line: str) -> bool:
    stripped = line.strip()
    if not stripped:
        return True
    if re.fullmatch(r"[-–—\s]+", stripped):
        return True
    low = stripped.casefold()
    if re.search(r"call\s+for", low):
        return True
    if "more fabric options" in low:
        return True
    if "wholesale" in low:
        return True
    if re.search(r"\b(?:fax|phone|e-?mail)\b", low) or re.search(r"\bph\s*:", low):
        return True
    if re.search(r"\d{3}[-.\s]\d{3}[-.\s]\d{4}", stripped):
        return True
    if "@" in stripped:
        return True
    if "salt creek" in low or "fredericksburg" in low:
        return True
    if re.search(r"\b\d{5}\b", stripped) and re.search(r"\boh\b", low):
        return True
    return False


def _column_prices(line: str) -> tuple[Decimal | None, Decimal | None]:
    oak: Decimal | None = None
    hickory: Decimal | None = None
    for match in _PRICE_RE.finditer(line):
        amount = _decimal(match.group(1))
        if match.start() < OAK_PRICE_BEFORE:
            oak = amount
        else:
            hickory = amount
    return oak, hickory


def _only_price(line: str) -> Decimal | None:
    found = list(_PRICE_RE.finditer(line))
    if not found:
        return None
    return _decimal(found[-1].group(1))


def _decimal(text: str) -> Decimal:
    return Decimal(text.replace(",", ""))


def _product_label(line: str) -> str:
    cut = line
    dollar = cut.find("$")
    if dollar != -1:
        cut = cut[:dollar]
    cut = re.sub(r"\bHickory\s*-\s*$", "", cut.strip())
    return _clean_label(cut)


def _with_each(label: str, line: str) -> str:
    dollar = line.find("$")
    tail = line[dollar:] if dollar != -1 else ""
    if not re.search(r"\beach\b", tail, re.I):
        return label
    if re.search(r"\beach\b", label, re.I):
        return label
    return f"{label}, each"


def _clean_label(text: str) -> str:
    t = str(text)
    for mark in _DASHES:
        t = t.replace(mark, " ")
    t = (
        t.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
    )
    t = re.sub(r"\bseperately\b", "separately", t, flags=re.I)
    t = re.sub(r"\s+for\s+Quick Ship\b", "", t, flags=re.I)
    t = re.sub(r"\bQuick Ship\s+", "", t, flags=re.I)
    t = re.sub(r"\bQuick Ship\b", "", t, flags=re.I)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(
        r"Seat and Back Combo\s*\(\s*see the catalog\s+Fabrics\s*\)",
        "Seat and Back Combo (see the catalog for fabrics)",
        t,
        flags=re.I,
    )
    t = re.sub(r"\bseparately\s+Regular\b", "separately, Regular", t)
    t = re.sub(r"\bw\s*/\s*", "with ", t, flags=re.I)
    t = t.replace("*", "")
    t = re.sub(r"\s+-\s+", " ", t)
    t = re.sub(r"(?:^|\s)-+(?:\s|$)", " ", t)
    t = t.replace("-", " ")
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+,", ",", t)
    return t.strip(" .")


def _price(amount: Decimal | None, multiplier: float) -> str:
    if amount is None:
        return ""
    return format_retail(amount, multiplier)


def _cell(text: str) -> str:
    cleaned = _clean_label(text)
    if not cleaned or _FORBIDDEN_RE.search(cleaned):
        raise ValueError("Country Hill row label is empty or not customer facing")
    return cleaned
