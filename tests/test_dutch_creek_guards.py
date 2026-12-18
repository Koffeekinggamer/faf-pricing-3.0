"""Guards for the Dutch Creek Design retail price list.

The staged .xls workbooks stay outside git. Regen checks skip when those
files are not on the machine. The committed PDF is always checked.
"""

from __future__ import annotations

import re
from collections import defaultdict
from decimal import Decimal
from pathlib import Path

import pdfplumber
import pytest
import xlrd

from scripts.builders_data import load_builders
from scripts.dutch_creek_book import (
    BAYPORT_WOOD_HEADERS,
    BUILDER_NAME,
    DEFAULT_BOOKCASE,
    DEFAULT_FURNITURE,
    EXPECTED_BOOKCASE_ITEMS,
    EXPECTED_FURNITURE_ITEMS,
    EXPECTED_ITEMS,
    PAGE_SUBTITLE,
    PAGE_TITLE,
    PRICE_LIST_DATE,
    UPDATED,
    WOOD_HEADERS,
    process_dutch_creek_workbooks,
    retail_ceil,
    write_dutch_creek_retail_pdf,
)
from scripts.multipliers_data import load_multipliers
from scripts.pdf_quality_check import CALL_FOR_CONTACT_EXEMPT_PDFS

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Dutch_Creek_Design.pdf"

FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier|discontinued|approx|"
    r"password|suggested|unfinished)\b|"
    r"net\s*30|net\s+price|call\s+for|contact\s+us|quick\s+ship|"
    r"dutchcreek|timbercraft|330\.698|sales@",
    re.I,
)
FRAGMENT_RE = re.compile(r"\bBK-(?:CT|MI|TR)-\s")
CENTS_RE = re.compile(r"\$[\d,]+\.\d{2}")
WOOD_TOKENS = ("Br", "Maple", "Oak", "Cherry", "Hickory", "Walnut")
PRICE_TOKEN_RE = re.compile(r"\$[\d,]+|N/A")


def _pdf_pages() -> list[str]:
    with pdfplumber.open(PDF) as pdf:
        return [page.extract_text() or "" for page in pdf.pages]


def _pdf_text() -> str:
    return "\n".join(_pdf_pages())


def _sources_ready() -> bool:
    return DEFAULT_BOOKCASE.is_file() and DEFAULT_FURNITURE.is_file()


def _require_sources() -> tuple[Path, Path]:
    if not _sources_ready():
        pytest.skip("Dutch Creek workbooks are not on this machine")
    return DEFAULT_BOOKCASE, DEFAULT_FURNITURE


def _woods_on_page(text: str, *, bayport: bool) -> bool:
    compact = re.sub(r"\s+", " ", text)
    if not all(token in compact for token in WOOD_TOKENS):
        return False
    if bayport:
        return "White" in compact and "QSWO" in compact
    return "1/4" in compact and "Sawn" in compact


def _hidden_cols(sheet) -> set[int]:
    hidden: set[int] = set()
    for col in range(sheet.ncols):
        info = sheet.colinfo_map.get(col)
        if info and info.hidden:
            hidden.add(col)
    return hidden


def _hidden_row(sheet, row: int) -> bool:
    info = sheet.rowinfo_map.get(row)
    return bool(info and info.hidden)


def _visible_values(sheet, row: int) -> list:
    hidden = _hidden_cols(sheet)
    values = []
    for col in range(sheet.ncols):
        if col in hidden:
            continue
        value = sheet.cell_value(row, col)
        if str(value).strip() != "":
            values.append(value)
    return values


def _reconstructed_rows(pages: list[str]) -> list[str]:
    rows: list[str] = []
    stop_prefixes = (
        "Item #",
        "Page ",
        "Because",
        "All ",
        "See ",
        "Dutch ",
        "Updated",
        "Foothills",
        "Entertainment",
        "To make ",
        "The following",
        "Please see",
        "Any hardware",
        "Ask about",
        "Sit-Stand",
    )
    for text in pages:
        lines = text.splitlines()
        index = 0
        while index < len(lines):
            line = lines[index]
            if PRICE_TOKEN_RE.search(line) and not line.startswith("Item #"):
                buf = line
                nxt = index + 1
                while nxt < len(lines):
                    follow = lines[nxt].strip()
                    if not follow:
                        nxt += 1
                        continue
                    if follow.startswith(stop_prefixes) or PRICE_TOKEN_RE.search(follow):
                        break
                    buf += " " + follow
                    nxt += 1
                rows.append(buf)
                index = nxt
                continue
            index += 1
    return rows


def _source_wood_prices(sku: str, description: str) -> list[str] | None:
    books = [
        xlrd.open_workbook(str(DEFAULT_BOOKCASE), formatting_info=True),
        xlrd.open_workbook(str(DEFAULT_FURNITURE), formatting_info=True),
    ]
    try:
        for book in books:
            for name in book.sheet_names():
                if name.strip().casefold() in {"markup sheet", "options (no markups)"}:
                    continue
                sheet = book.sheet_by_name(name)
                for row in range(sheet.nrows):
                    if _hidden_row(sheet, row):
                        continue
                    values = _visible_values(sheet, row)
                    texts = [str(v).strip() for v in values]
                    if sku not in texts:
                        continue
                    joined = " ".join(texts)
                    joined_norm = (
                        joined.replace("“", '"')
                        .replace("”", '"')
                        .replace("’", "'")
                        .replace("‘", "'")
                    )
                    desc_key = description.split()[0]
                    if desc_key not in joined_norm and description[:12] not in joined_norm:
                        continue
                    nums = []
                    seen = False
                    for value in values:
                        if str(value).strip() == sku:
                            seen = True
                            continue
                        if not seen:
                            continue
                        if isinstance(value, float) or str(value).strip().upper() == "N/A":
                            nums.append(value)
                    if len(nums) < 6:
                        continue
                    expected = []
                    for raw in nums[:6]:
                        if str(raw).strip().upper() == "N/A":
                            expected.append("N/A")
                        else:
                            expected.append(f"${retail_ceil(Decimal(str(raw)), 2.7):,}")
                    return expected
        return None
    finally:
        for book in books:
            book.release_resources()


def test_retail_ceil_uses_round_ceiling():
    assert retail_ceil(Decimal("279"), 2.7) == 754
    assert retail_ceil(Decimal("850"), 2.7) == 2295
    assert retail_ceil(Decimal("30"), 2.7) == 81
    assert retail_ceil(Decimal("2182"), 2.7) == 5892
    assert retail_ceil(Decimal("2929"), 2.7) == 7909
    assert retail_ceil(Decimal("845"), 2.7) == 2282


def test_builders_index_dates_multiplier_and_exemption():
    builders = {row["name"]: row for row in load_builders(REPO / "data" / "builders.json")}
    entry = builders[BUILDER_NAME]
    assert entry["pdf"] == "sheets/Dutch_Creek_Design.pdf"
    assert entry["updated"] == UPDATED == "2026-12-18"
    assert entry["price_list_date"] == PRICE_LIST_DATE == "2026-01-01"
    multipliers = load_multipliers(REPO / "data" / "multipliers.json")
    assert multipliers[BUILDER_NAME] == 2.7
    assert "Dutch_Creek_Design.pdf" not in CALL_FOR_CONTACT_EXEMPT_PDFS


def test_committed_pdf_headers_items_and_wording():
    pages = _pdf_pages()
    blob = "\n".join(pages)
    compact = re.sub(r"\s+", " ", blob)
    assert PAGE_TITLE in blob
    assert PAGE_SUBTITLE in blob
    assert "Updated Dec 18, 2026" in blob
    assert FRAGMENT_RE.search(blob) is None
    assert blob.count("BK-CT-") == EXPECTED_BOOKCASE_ITEMS // 3
    assert blob.count("BK-MI-") == EXPECTED_BOOKCASE_ITEMS // 3
    assert blob.count("BK-TR-") == EXPECTED_BOOKCASE_ITEMS // 3
    assert FORBIDDEN_RE.search(blob) is None
    assert "\u2014" not in blob and "\u2013" not in blob
    assert "--" not in blob
    assert CENTS_RE.search(blob) is None
    assert ".00" not in blob
    assert "-------" not in blob
    assert "please call" not in blob.casefold()
    assert "White" in blob and "QSWO" in blob

    wood_pages = 0
    for index, text in enumerate(pages, start=1):
        product_lines = [
            line
            for line in text.splitlines()
            if len(PRICE_TOKEN_RE.findall(line)) >= 5
        ]
        if not product_lines:
            continue
        wood_pages += 1
        bayport = "QSWO" in text or "White Oak" in text
        assert _woods_on_page(text, bayport=bayport), (index, text[:500])
        assert "Item #" in text
        assert "Description" in text
        for line in product_lines:
            assert len(PRICE_TOKEN_RE.findall(line)) < 12, (index, line)
            # Item number and a description token sit ahead of the prices.
            head = PRICE_TOKEN_RE.split(line, maxsplit=1)[0].strip()
            assert len(head.split()) >= 2, (index, line)
    assert wood_pages >= 10

    if _sources_ready():
        _rows, items = process_dutch_creek_workbooks()
        assert len(items) == EXPECTED_ITEMS
        assert len({(item.sku, item.description) for item in items}) == EXPECTED_ITEMS
        assert sum(1 for item in items if item.sku.startswith("BK-")) == EXPECTED_BOOKCASE_ITEMS
        assert (
            sum(1 for item in items if not item.sku.startswith("BK-"))
            == EXPECTED_FURNITURE_ITEMS
        )
        reconstructed = _reconstructed_rows(pages)
        for item in items:
            matches = [
                row
                for row in reconstructed
                if row.startswith(item.sku + " ")
                and all(token in row for token in item.description.split())
            ]
            assert matches, (item.sku, item.description)
            assert item.description
            assert len(item.prices) == 6
    else:
        assert "BK-CT-1224-36" in blob
        assert '12"D x 24"W x 36"H' in compact


def test_spot_prices_in_committed_pdf():
    blob = _pdf_text()
    spots = {
        "BK-CT-1224-36": ("$754", "$692", "$989"),
        "BK-MI-1224-36": ("$1,037", "$945", "$1,288"),
        "BK-TR-1224-36": ("$1,083", "$981", "$1,350"),
        "WRIT-1201": ("$2,295", "$2,147", "$2,943"),
        "BUC-101": ("$5,892", "$5,427", "$6,699"),
        "HOM-201": ("$5,673", "$5,236", "$6,391"),
        "LEX-301": ("$7,288", "$6,642", "$8,192"),
        "BAY-2001": ("$6,810", "$6,572", "$7,909"),
        "BUC-199-96": ("$5,913", "$5,600", "$7,477"),
        "VIL-1956": ("$8,379", "$7,952", "$10,296"),
        "BCL": ("$81",),
        "LEDLI": ("$324",),
        "GL-1400": ("$270",),
        "Bradford": ("$2,282",),
    }
    for sku, prices in spots.items():
        assert sku in blob, sku
        for price in prices:
            assert price in blob, (sku, price)


def test_source_prices_match_ceil_multiplier():
    _require_sources()
    rows, items = process_dutch_creek_workbooks(
        DEFAULT_BOOKCASE, DEFAULT_FURNITURE, multiplier=2.7
    )
    assert len(items) == EXPECTED_ITEMS
    by_section: dict[str, list] = defaultdict(list)
    for item in items:
        by_section[item.section].append(item)
    assert len(by_section) >= 20
    for section, group in by_section.items():
        spots = group[:3] if len(group) >= 3 else group
        assert len(spots) >= min(3, len(group))
        for item in spots:
            expected = _source_wood_prices(item.sku, item.description)
            assert expected == item.prices, (section, item.sku, item.prices, expected)

    blob = "\n".join(str(cell) for pr in rows for cell in pr.cells)
    assert "1/4 Sawn Oak" in blob
    assert "White Oak & QSWO" in blob
    assert WOOD_HEADERS[2] == "1/4 Sawn Oak"
    assert BAYPORT_WOOD_HEADERS[2] == "White Oak & QSWO"

    option_prices = {
        str(pr.cells[0]): str(pr.cells[2])
        for pr in rows
        if pr.kind.name == "SKU" and len(pr.cells) == 3
    }
    assert option_prices["BCL"] == "$81"
    assert option_prices["LEDLI"] == "$324"
    assert option_prices["GL-1400"] == "$270"
    assert option_prices["GL-000"] == ""
    assert option_prices["RP8"] == "Add 25%"


def test_regen_matches_committed_pdf(tmp_path: Path):
    bookcase, furniture = _require_sources()
    rows, items = process_dutch_creek_workbooks(bookcase, furniture)
    assert len(items) == EXPECTED_ITEMS
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_dutch_creek_retail_pdf(rows, first)
    write_dutch_creek_retail_pdf(rows, second)
    assert first.read_bytes() == second.read_bytes() == PDF.read_bytes()
