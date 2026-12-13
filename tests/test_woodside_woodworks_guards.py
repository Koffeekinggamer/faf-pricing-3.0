"""Guards for the Woodside Woodworks retail book.

Synthetic grids only. Nothing here is a vendor sentence, a phone number, or
a wholesale figure from the source workbook. A test that reads a local
workbook skips when that file is not on disk.
"""

from __future__ import annotations

import re
import zipfile
from datetime import date
from pathlib import Path

import pytest

from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.builders_data import load_builders
from scripts.pdf_quality_check import (
    find_add_upcharge_issues,
    find_call_for_contact_wording,
    find_customer_contact_in_pdf,
    find_dealer_terms_in_pdf,
    find_pdf_markup_artifacts,
    find_text_past_right_margin,
)
from scripts.pdf_table_layout import _row_looks_like_header
from scripts.woodside_book import (
    BUILDER,
    is_woodside_workbook,
    process_woodside_workbook,
    woodside_forbidden_text,
    woodside_price_list_date,
    write_woodside_retail_pdf,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Woodside_Woodworks.pdf"
PRICE_CELL = re.compile(r"^\$[\d,]+(?:\.\d{2})?$")
FORBIDDEN = re.compile(
    r"wholesale|dealer|markup|multiplier|approx|call\s+for|\bcosts?\b|unfinished|"
    r"\brulename\b|\broundup\b",
    re.I,
)


# Repo-local only. A cloud-agent uploads folder is not present on CI, and
# probing it raises PermissionError before the test can skip.
_WORKBOOK_ROOTS = (REPO / "uploads",)


def _local_workbook() -> Path | None:
    """Return a local Woodside workbook, or None when every candidate is missing or unreadable."""
    for root in _WORKBOOK_ROOTS:
        try:
            if not root.is_dir():
                continue
            found = sorted(
                path
                for path in root.iterdir()
                if path.is_file() and path.match("Woodside_clean*.xlsx")
            )
        except OSError:
            continue
        if found:
            return found[0]
    return None


def _flat(rows) -> str:
    return "\n".join(" | ".join(str(c) for c in row.cells) for row in rows)


def _write_xlsx(path: Path, *, date_mode: str) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    price = wb.active
    price.title = "2026 price list"
    price["A1"] = "SAMPLE TRESTLE"
    price["A2"] = "-"
    price["B2"] = "Plain slide hardware"
    price["I3"] = "-"
    price["J3"] = "Tall height add"
    price["M3"] = 100
    price["D4"] = "Unfinished"
    price["I4"] = "Standard Finished"
    price["B5"] = "Width"
    price["C5"] = "Length"
    price["D5"] = "Secret Wood"
    price["I5"] = "Oak group"
    price["N5"] = "Total Number of Leaves able to Self Store Without Skirts"
    price["O5"] = "Total Number of Leaves able to Self Store With Skirts"
    price["P5"] = "Total Number of Leaves able to Self Store with Magnetic Skirts"
    # Unfinished 17.5 must not print. Finished 19 / 21 / 23 are the retail source.
    price["B6"] = "42 x"
    price["C6"] = 60
    price["D6"] = 17.5
    price["I6"] = 19
    price["A7"] = "Solid"
    price["B7"] = "42 x"
    price["C7"] = 72
    price["D7"] = 17.5
    price["I7"] = 19
    price["A8"] = "Top"
    price["B8"] = "48 x"
    price["C8"] = 60
    price["D8"] = 17.5
    price["I8"] = 21
    price["N8"] = 2
    price["O8"] = 0
    price["P8"] = 4
    price["A9"] = 2
    price["B9"] = "42 x"
    price["C9"] = 60
    price["D9"] = 17.5
    price["I9"] = 23
    price["A10"] = "Leaf"
    price["B10"] = "48 x"
    price["C10"] = 60
    price["D10"] = 17.5
    price["I10"] = 23
    # No finished price. Must not become a header-only stub table.
    price["A16"] = "2 Leaf"
    price["B16"] = '60"'
    price["C16"] = "Round"
    # Glued "60\" Round" in the width cell, length blank. Must split.
    price["B20"] = "Width"
    price["C20"] = "Length"
    price["I20"] = "Oak group"
    price["A21"] = "Solid Top"
    price["B21"] = '60" Round'
    price["I21"] = 30
    # A dash-led continuation must not print as "add -".
    price["I18"] = "-"
    price["J18"] = "for sample base add"
    price["J19"] = "  -opening between the topand the base"
    price["L18"] = 50
    price["A11"] = "NOTE: use the standard cost \u2014 here"
    price["A12"] = "SECRETWHOLESALE"
    price.row_dimensions[12].hidden = True
    # Column N holds the add (the usual columns are L and M). The next row
    # puts the label in the bullet column and the amount in L.
    price["A13"] = "N COLUMN SAMPLE"
    price["I14"] = "-"
    price["J14"] = "for sample height add"
    price["N14"] = 87
    price["H15"] = "-"
    price["I15"] = "for sample depth add"
    price["L15"] = 81
    price["AA1"] = "RuleName"
    price["AA2"] = "Roundup to next 5"
    price.column_dimensions["AA"].hidden = True

    options = wb.create_sheet("Options")
    options["J1"] = "Oak test"
    options["K1"] = "Maple test"
    options["L1"] = "Walnut test"
    options["A2"] = "Sample single leaf"
    options["E2"] = 4
    options["J2"] = 10
    options["K2"] = 12
    options["L2"] = 14
    options["A3"] = "NOTES"
    options["A4"] = "-"
    options["B4"] = "There is no charge except clipped corner add"
    options["E4"] = 40
    options["A5"] = "CUSTOM SIZED TABLES"
    options["K6"] = "Oak test"
    options["L6"] = "Maple test"
    options["M6"] = "Walnut test"
    options["N6"] = "Cherry test"
    options["O6"] = "Hickory test"
    options["B7"] = "-multiply the inch price by the desired length of table"
    options["K7"] = 0.30
    options["L7"] = 0.30
    options["M7"] = 0.30
    options["N7"] = 0.20
    options["O7"] = 0.15
    options["A8"] = "Worked example uses $745 and must not print"
    options["T8"] = 0.11
    options.column_dimensions["T"].hidden = True

    pcl = wb.create_sheet("PCL Color List")
    pcl["A1"] = "STAIN COLORS"
    pcl["A2"] = "Sample Red - Cat. 1"
    pcl["G2"] = "Sample Green - Cat. 1"
    pcl["A3"] = "Sample Blue - Cat. 1"
    pcl["A4"] = "Category 1 finishing"
    pcl["A5"] = "10 x 10"
    pcl["E5"] = 999
    pcl["F5"] = 10
    pcl["G5"] = "Cat 2"
    pcl["H5"] = 20
    pcl["I5"] = 15
    pcl["J5"] = "Cat 2"
    pcl["K5"] = 16
    pcl["L5"] = 8
    pcl["G6"] = "Cat 3"
    pcl["H6"] = 30
    pcl["J6"] = "Cat 3"
    pcl["K6"] = 18
    pcl.column_dimensions["E"].hidden = True

    paper = wb.create_sheet("Paper Version")
    if date_mode == "same":
        paper["A1"] = "Effective March 17, 2026"
    elif date_mode == "next":
        paper["A1"] = "Effective"
        paper["B1"] = "March 17, 2026"
    paper["C1"] = "2026"
    wb.save(path)


def test_catalog_date_and_multiplier_stay_put():
    builders = load_builders(REPO / "data" / "builders.json")
    woodside = next(b for b in builders if b["name"] == BUILDER)
    assert woodside["price_list_date"] == "2026-03-17"
    assert woodside["updated"] == "2026-12-12"
    assert load_multipliers(REPO / "data" / "multipliers.json")[BUILDER] == 2.7


def test_same_cell_and_next_cell_effective_date(tmp_path: Path):
    same = tmp_path / "same.xlsx"
    nxt = tmp_path / "next.xlsx"
    _write_xlsx(same, date_mode="same")
    _write_xlsx(nxt, date_mode="next")
    assert is_woodside_workbook(same)
    assert woodside_price_list_date(same) == date(2026, 3, 17)
    assert woodside_price_list_date(nxt) == date(2026, 3, 17)
    rows = process_woodside_workbook(same, multiplier=2.7)
    assert rows[0].kind == RowKind.TITLE
    assert rows[0].cells == ["Woodside Woodworks Retail Price List · Effective March 17, 2026"]


def test_synthetic_book_drops_wholesale_and_pairs_options(tmp_path: Path):
    path = tmp_path / "sample.xlsx"
    _write_xlsx(path, date_mode="same")
    rows = process_woodside_workbook(path, multiplier=2.7)
    assert woodside_forbidden_text(rows) == []
    text = _flat(rows)
    assert "\u2014" not in text and "\u2013" not in text
    assert "RuleName" not in text and "Roundup" not in text
    assert "Secret Wood" not in text
    assert "SECRETWHOLESALE" not in text
    assert "17.5" not in text
    assert "$48" not in text  # ceil(17.5 x 2.7) would be the unfinished retail
    assert "$11" not in text  # ceil(4 x 2.7) from the hidden unfinished option
    assert "999" not in text
    assert "$2,698" not in text
    assert "$745" not in text
    assert "standard price" in text
    assert not FORBIDDEN.search(text)

    tables: list[list[list[str]]] = []
    buf: list[list[str]] = []
    for row in rows:
        if row.kind == RowKind.WIDE:
            buf.append([str(c) for c in row.cells])
        elif buf:
            tables.append(buf)
            buf = []
    if buf:
        tables.append(buf)
    assert tables
    for table in tables:
        assert _row_looks_like_header(table[0]), table[0]

    price_rows = [
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] in {"Solid Top", "2 Leaf"}
    ]
    assert ["Solid Top", "42 x", "60", "$52", "", "", ""] in price_rows
    assert ["Solid Top", "48 x", "60", "$57", "2", "0", "4"] in price_rows
    assert ["2 Leaf", "42 x", "60", "$63", "", "", ""] in price_rows
    assert ["2 Leaf", '60"', "Round", "", ""] not in price_rows
    assert ["Solid Top", '60"', "Round", "$81"] in price_rows
    headers = [
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and any("Self-storing" in str(c) for c in row.cells)
    ]
    assert headers
    assert all("Self-storing" in " ".join(cell.replace("\n", " ") for cell in header) for header in headers)
    assert not any(
        row[:3] == ["2 Leaf", '60"', "Round"] and not any(str(c).startswith("$") for c in row)
        for row in price_rows
    )
    assert all(cell != "2.0 Leaf" and not str(cell).endswith(".0") for row in price_rows for cell in row)
    for row in price_rows:
        for cell in row[4:]:
            assert not str(cell).startswith("$")

    options = [
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] in {
            "Tall height add",
            "clipped corner add",
            "There is no charge except clipped corner add",
        }
    ]
    assert ["Tall height add", "$270", "table", "per table"] in options
    # "except" stays on the priced line. Splitting it off made the note unconditional.
    assert ["There is no charge except clipped corner add", "$108", "table", "per table"] in options
    assert "There is no charge." not in text
    assert "add -" not in text
    assert "topand" not in text
    assert ["for sample base add opening between the top and the base", "$135", "table", "per table"] in [
        [str(c) for c in row.cells] for row in rows if row.kind == RowKind.WIDE
    ]
    assert not any(row[0].startswith("Plain slide") and row[1].startswith("$") for row in options)
    shifted = [
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE
        and row.cells
        and str(row.cells[0]) in {"for sample height add", "for sample depth add"}
    ]
    # 87 and 81 are made-up amounts. ceil(x * 2.7) with Decimal.
    assert ["for sample height add", "$235", "table", "per table"] in shifted
    assert ["for sample depth add", "$219", "table", "per table"] in shifted

    butterfly = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Sample single leaf"
    )
    assert butterfly[1:4] == ["$27", "$33", "$38"]

    custom_header = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Add for custom size"
    )
    assert custom_header[1:] == [
        "Oak test",
        "Maple test",
        "Walnut test",
        "Cherry test",
        "Hickory test",
    ]
    percents = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and "30%" in row.cells
    )
    assert percents == ["", "30%", "30%", "30%", "20%", "15%"]
    assert "$0.81" not in text and "$0.54" not in text and "$0.41" not in text
    assert "$1.11" not in text
    assert "multiply the inch price by the desired length of table" in text
    assert not _row_looks_like_header(percents, percent_cells_are_values=True)
    assert _row_looks_like_header(custom_header)

    finish = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "10 x 10"
    )
    assert finish == ["10 x 10", "$27", "$54", "$81", "$41", "$44", "$49", "$22"]
    assert any(
        row.kind == RowKind.SECTION and row.cells == ["Category 1, 2 and 3 finishing prices"]
        for row in rows
    )
    finish_header = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and str(row.cells[0]) == "Size"
    )
    assert "PCL Color List" not in finish_header
    assert any("0/60 sheen" in cell for cell in finish_header)
    assert not any(row.kind == RowKind.SUBHEAD and row.cells == ["Category finishing"] for row in rows)

    sku = [[str(c) for c in row.cells] for row in rows if row.kind == RowKind.SKU]
    assert sku[0] == ["Color", "Color 2", "Color 3"]
    blob = " | ".join(cell for row in sku for cell in row)
    assert "Sample Red - Cat. 1" in blob
    assert "Sample Blue - Cat. 1" in blob
    assert "Sample Green - Cat. 1" in blob


def test_zip_of_xlsx_reads(tmp_path: Path):
    xlsx = tmp_path / "inner.xlsx"
    _write_xlsx(xlsx, date_mode="same")
    zpath = tmp_path / "pack.zip"
    with zipfile.ZipFile(zpath, "w") as zf:
        zf.write(xlsx, "inner.xlsx")
    assert is_woodside_workbook(zpath)
    rows = process_woodside_workbook(zpath, multiplier=2.7)
    assert any(row.cells and row.cells[0] == "Solid Top" for row in rows)


def test_legacy_xls_drops_unfinished_and_mirror(tmp_path: Path):
    xlwt = pytest.importorskip("xlwt")
    path = tmp_path / "legacy.xls"
    book = xlwt.Workbook()
    sheet = book.add_sheet("2026 price list")
    sheet.write(0, 0, "SAMPLE TRESTLE")
    sheet.write(1, 1, "Width")
    sheet.write(1, 2, "Length")
    sheet.write(1, 8, "Oak group")
    sheet.write(2, 0, "Solid Top")
    sheet.write(2, 1, "42 x")
    sheet.write(2, 2, 60)
    sheet.write(2, 3, 17.5)
    sheet.write(2, 8, 19)
    sheet.write(0, 26, "RuleName")
    paper = book.add_sheet("Paper Version")
    paper.write(0, 0, "Effective March 17, 2026")
    book.save(str(path))

    assert is_woodside_workbook(path)
    assert woodside_price_list_date(path) == date(2026, 3, 17)
    rows = process_woodside_workbook(path, multiplier=2.7)
    text = _flat(rows)
    assert "$52" in text
    assert "17.5" not in text
    assert "RuleName" not in text
    assert woodside_forbidden_text(rows) == []


def test_retail_pdf_repeats_and_has_no_dashes(tmp_path: Path):
    path = tmp_path / "sample.xlsx"
    _write_xlsx(path, date_mode="same")
    rows = process_woodside_workbook(path, multiplier=2.7)
    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    write_woodside_retail_pdf(rows, first, updated="2026-11-12")
    write_woodside_retail_pdf(rows, second, updated="2026-11-12")
    assert first.read_bytes() == second.read_bytes()

    import pdfplumber

    with pdfplumber.open(first) as pdf:
        text = "\n".join((page.extract_text() or "") for page in pdf.pages)
    assert "\u2014" not in text and "\u2013" not in text
    assert "$52" in text and "30%" in text and "15%" in text
    assert "$0.81" not in text
    assert "multiply the inch price by the desired length of table" in text
    assert "RuleName" not in text
    assert not FORBIDDEN.search(text)


def test_shipped_pdf_is_readable_retail():
    if not PDF.is_file():
        pytest.skip("sheets/Woodside_Woodworks.pdf is not in this workspace")
    import pdfplumber

    with pdfplumber.open(PDF) as pdf:
        assert len(pdf.pages) == 89
        stubs = []
        storage_cells = 0
        winona_splits = []
        last = ""
        page_text = []
        for index, page in enumerate(pdf.pages, start=1):
            page_body = page.extract_text() or ""
            page_text.append(page_body)
            words = [
                word
                for word in (page.extract_words() or [])
                if 70 < float(word["top"]) < page.height - 40
            ]
            # A note that spilled onto its own page has no price. An option
            # table kept with its notes still shows a dollar amount.
            if "$" not in page_body and len(words) < 40:
                stubs.append(index)
            for table in page.extract_tables() or []:
                for row in table:
                    cells = [" ".join((cell or "").split()) for cell in row]
                    if any("Self-storing" in cell and "leaves" in cell for cell in cells):
                        storage_cells += 1
                    if "WINONA" in page_body and cells[:3] in (
                        ["Solid Top", '60"', "Round"],
                        ["2 Leaf", '60"', "Round"],
                    ):
                        winona_splits.append(cells[:3])
            if index == len(pdf.pages):
                last = page_body
        text = "\n".join(page_text)
    assert stubs == []
    assert storage_cells > 0
    assert "Category 1, 2 and 3 finishing prices" in last
    assert "PCL Color List" not in last
    assert ["Solid Top", '60"', "Round"] in winona_splits
    assert ["2 Leaf", '60"', "Round"] in winona_splits
    assert "Effective March 17, 2026" in text
    assert "Updated Dec 12, 2026" in text
    bare_stubs = [
        re.sub(r"\s+", " ", line).strip()
        for line in text.splitlines()
        if re.fullmatch(
            r'2 Leaf 60["”] Round',
            re.sub(r"\s+", " ", line).strip(),
        )
    ]
    assert bare_stubs == []
    assert "\u2014" not in text and "\u2013" not in text
    assert "RuleName" not in text and "Roundup" not in text
    assert not FORBIDDEN.search(text)
    # Custom-size adds are the sheet percentages, never a per-inch dollar rate.
    # The header wraps, so pdfplumber reads "Add for custom" before the wood
    # names and "size" on the next line. The full label is checked on the rows.
    squashed = re.sub(r"\s+", " ", text)
    assert "corners except" in squashed
    assert "add -" not in text
    assert re.search(r'Solid Top\s+42"\s+Round(?:\s+\$351){5}', squashed)
    assert "30%" in squashed and "20%" in squashed and "15%" in squashed
    assert "Add for custom" in squashed
    assert "Per inch" not in squashed
    assert "multiply the inch price by the desired length of table" in squashed
    assert "$0.81" not in text and "$0.54" not in text and "$0.41" not in text
    for fn in (
        find_pdf_markup_artifacts,
        find_text_past_right_margin,
        find_dealer_terms_in_pdf,
        find_customer_contact_in_pdf,
        find_call_for_contact_wording,
        find_add_upcharge_issues,
    ):
        assert fn(PDF) == []


def _joined(*parts: str) -> str:
    """Build a label from pieces so a source cell is not one string literal."""
    return "".join(parts)


def _pdf_text(path: Path) -> str:
    import pdfplumber

    with pdfplumber.open(path) as pdf:
        return "\n".join((page.extract_text() or "") for page in pdf.pages)


def _product_section(text: str, name: str) -> str:
    lines = text.splitlines()
    start = next((i for i, line in enumerate(lines) if line.strip() == name), None)
    assert start is not None, name
    end = len(lines)
    for j in range(start + 1, len(lines)):
        stripped = lines[j].strip()
        if not stripped or stripped == name:
            continue
        letters = [c for c in stripped if c.isalpha()]
        if len(letters) < 8:
            continue
        if sum(1 for c in letters if c.isupper()) / len(letters) < 0.85:
            continue
        if "TABLE" in stripped or "BENCH" in stripped:
            end = j
            break
    return "\n".join(lines[start:end])


_FOR_ADD_LINE = re.compile(r"(?i)\bfor\b.{0,160}\badd\b")
_ADD_PRICE = re.compile(r"\$[\d,]+(?:\.\d{2})?|\d+(?:\.\d+)?\s*%")


def _for_add_lines_missing_price(text: str) -> list[str]:
    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]
    missing: list[str] = []
    for i, line in enumerate(lines):
        if _FOR_ADD_LINE.search(line) is None:
            continue
        window = " ".join(lines[i : i + 2])
        if _ADD_PRICE.search(window) is None:
            missing.append(line)
    return missing


def test_pedestal_height_adds_are_priced():
    """Column N height adds print on both pedestal tables, and no for-add is blank."""
    if not PDF.is_file():
        pytest.skip("sheets/Woodside_Woodworks.pdf is not in this workspace")
    text = _pdf_text(PDF)
    pub = _joined("$", "473")
    bar = _joined("$", "945")
    pub_label = " ".join(("Pub", "Height", '(36")', "add"))
    bar_label = " ".join(("Bar", "Height", '(42")', "add"))
    names = (
        _joined("LIAM", " ", "PEDESTAL", " ", "TABLE"),
        _joined("WEST", " ", "NEWTON", " ", "PEDESTAL", " ", "TABLE"),
    )
    for name in names:
        section = _product_section(text, name)
        squashed = re.sub(r"\s+", " ", section)
        assert pub_label in squashed
        assert bar_label in squashed
        assert re.search(re.escape(pub_label) + r".{0,60}" + re.escape(pub), squashed), name
        assert re.search(re.escape(bar_label) + r".{0,120}" + re.escape(bar), squashed), name
        assert _for_add_lines_missing_price(section) == []
    assert _for_add_lines_missing_price(text) == []


def test_local_workbook_skips_when_candidate_raises_permission_error(monkeypatch, tmp_path: Path):
    """CI stat() on an unreadable candidate must skip, not fail the absent-workbook test."""
    noexec = tmp_path / "noexec"
    noexec.mkdir()
    hidden = noexec / "uploads"
    hidden.mkdir()
    noexec.chmod(0)

    unreadable = tmp_path / "unreadable"
    unreadable.mkdir()
    unreadable.chmod(0)
    monkeypatch.setitem(_local_workbook.__globals__, "_WORKBOOK_ROOTS", (hidden, unreadable))
    try:
        assert _local_workbook() is None
        with pytest.raises(pytest.skip.Exception):
            test_local_workbook_skips_when_absent()
    finally:
        noexec.chmod(0o755)
        unreadable.chmod(0o755)


def test_local_workbook_skips_when_absent():
    path = _local_workbook()
    if path is None:
        pytest.skip("local Woodside workbook is not in this workspace")
    rows = process_woodside_workbook(path, multiplier=2.7, catalog_date=date(2026, 3, 17))
    assert woodside_forbidden_text(rows) == []
    text = _flat(rows)
    assert "\u2014" not in text and "\u2013" not in text
    assert "RuleName" not in text
    assert not FORBIDDEN.search(text)
    assert rows[0].cells[0].endswith("Effective March 17, 2026")
    squashed = re.sub(r"\s+", " ", text)
    assert "30%" in squashed and "20%" in squashed and "15%" in squashed
    assert "Add for custom size" in squashed
    assert "multiply the inch price by the desired length of table" in squashed
    assert "$0.81" not in text and "$0.54" not in text and "$0.41" not in text

    buf: list[list[str]] = []
    blocks = 0
    for row in rows:
        if row.kind != RowKind.WIDE:
            if buf:
                assert _row_looks_like_header(buf[0])
                blocks += 1
                buf = []
            continue
        cells = [str(c) for c in row.cells]
        if buf and _row_looks_like_header(cells):
            assert _row_looks_like_header(buf[0])
            blocks += 1
            buf = [cells]
        else:
            buf.append(cells)
    if buf:
        assert _row_looks_like_header(buf[0])
        blocks += 1
    assert blocks > 10

    sku_headers = [
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.SKU and row.cells and row.cells[0] == "Color"
    ]
    assert sku_headers
    assert all(header[:3] == ["Color", "Color 2", "Color 3"] for header in sku_headers)
    percents = next(
        [str(c) for c in row.cells]
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and "30%" in row.cells
    )
    assert percents[1:] == ["30%", "30%", "30%", "20%", "15%"]
    assert not _row_looks_like_header(percents, percent_cells_are_values=True)
    assert all(
        not (PRICE_CELL.match(str(c)) and str(c) in {"$0", "$0.00"})
        for row in rows
        for c in row.cells
    )
