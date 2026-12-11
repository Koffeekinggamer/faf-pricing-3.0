"""Guards for Viztech day20261211 extraction.

Sample amounts are made-up look-alikes. They are not cells from the Troyer
Design Company, Troyer Ridge Furniture, True Wood Furniture, TrueHaven
Outdoors, or Trusty Wood workbooks (hidden sheets included). Retail
expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal, ROUND_UP
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261211 import (
    DAY20261211_PROFILE_BUILDERS,
    customer_text,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    pdf_build_options,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
VIZTECH_BOOK_SHA256 = "6b0ef0c95e58db134fd862dc0385814a0e5a779dc62ff7b9d8eee26fd1235c0b"
IMPORT_VIZTECH_BATCH_SHA256 = "87c6cf7204f5b0cbdcc209ce3a9b9f280e7b0f084cff059665d86d589133d9e5"

# Look-alike amounts. None of these are vendor cells.
A = Decimal("7.13")
B = Decimal("8.29")
C = Decimal("9.47")
D = Decimal("11.53")
E = Decimal("13.71")
F = Decimal("16.89")
G = Decimal("19.37")
H = Decimal("23.59")

BUILDERS = (
    "Troyer Design Company",
    "Troyer Ridge Furniture",
    "True Wood Furniture",
    "TrueHaven Outdoors LLC",
    "Trusty Wood",
)
DATES = {
    "Troyer Design Company": "2026-11-01",
    "Troyer Ridge Furniture": "2026-08-01",
    "True Wood Furniture": "2027-01-01",
    "TrueHaven Outdoors LLC": "2026-10-01",
    "Trusty Wood": "2026-04-01",
}
PACK_FILES = {
    "Troyer Design Company": ("troyer-design-company__TDC_2026_Pricelist_Finished_1126.xls",),
    "Troyer Ridge Furniture": ("troyer-ridge-furniture__TRF_2026_Pricelist_0826.xlsx",),
    "True Wood Furniture": ("true-wood-furniture__TWF_2027_Pricelist_1226.xlsx",),
    "TrueHaven Outdoors LLC": ("truehaven-outdoors__THO_2026_Pricelist_1026.xlsx",),
    "Trusty Wood": ("trusty-wood__TWB_2026_Pricelist_0426.xlsx",),
}
PACK_ITEMS = {
    "Troyer Design Company": 1902,
    "Troyer Ridge Furniture": 292,
    "True Wood Furniture": 3072,
    "TrueHaven Outdoors LLC": 143,
    "Trusty Wood": 571,
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _money(amount: Decimal, multiplier: float = 2.7) -> str:
    return f"${retail_from_amount(amount, multiplier):,}"


def _wide(rows):
    return [
        row
        for row in rows
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] not in {"Item", "Length"}
    ]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _save(wb: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _day_pack_dir() -> Path | None:
    for folder in (
        Path("/tmp/day20261211"),
        Path("/tmp/day20261211/day20261211"),
        Path("/tmp/viztech-day20261211/day20261211"),
    ):
        if (folder / "manifest.tsv").is_file():
            return folder
    return None


def _pack_or_skip() -> Path:
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    return root


def _plant_cached_number(path: Path, coord: str, value: str) -> None:
    """Write a vendor cached formula result without recomputing the factor."""
    import zipfile
    from io import BytesIO

    buf = BytesIO()
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and f'r="{coord}"'.encode() in data:
                pattern = re.compile(rf'(<c r="{coord}"[^>]*>)(.*?)(</c>)'.encode())

                def _insert(match: re.Match[bytes]) -> bytes:
                    body = match.group(2)
                    planted = f"<v>{value}</v>".encode()
                    if re.search(rb"<v\s*/>", body):
                        body = re.sub(rb"<v\s*/>", planted, body, count=1)
                    elif re.search(rb"<v>\s*</v>", body):
                        body = re.sub(rb"<v>\s*</v>", planted, body, count=1)
                    elif b"<v>" not in body:
                        body = body + planted
                    return match.group(1) + body + match.group(3)

                data = pattern.sub(_insert, data, count=1)
            zout.writestr(item, data)
    path.write_bytes(buf.getvalue())


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261211_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
        assert pdf_build_options(name) == {"empty_table_cells_as_dash": False}
    assert not is_day_pack_builder("J. Troyer and Co.")
    assert not is_day_pack_builder("Sunrise Cabinets")
    assert not is_day_pack_builder("Troy Acres")


def test_retail_ceil_uses_decimal():
    factor = Decimal("2" + ".7")
    assert retail_from_amount(A, factor) == int((A * factor).to_integral_value(rounding=ROUND_UP))
    assert retail_from_amount(E, factor) == int((E * factor).to_integral_value(rounding=ROUND_UP))


def test_customer_text_drops_contact_and_renders_tilde_as_slash():
    assert customer_text(f"-${E}~Sample+${F}", 2.7) == f"-{_money(E)}/Sample+{_money(F)}"
    assert customer_text("Orders can be emailed to: or faxed to:", 2.7) == ""
    assert customer_text("call for a sample finish", 2.7) == ""
    assert customer_text("wholesale dealer price", 2.7) == ""
    assert "approx" not in customer_text("approx sample note", 2.7)
    assert customer_text("Finished Prices (10% Less for Unfinished)", 2.7) == ""
    assert customer_text("See front cover for a sample", 2.7) == ""


def test_printed_effective_date_ignores_holidays_and_formulas(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Notes"
    sheet["A1"] = "Effective on January 1, 2027"
    sheet["A2"] = "January 1 2028"
    sheet["A3"] = "=_xlfn.CEILING.MATH(2028 * MarkupPercent, RoundTo)"
    path = _save(book, tmp_path / "sample_1226.xlsx")
    assert infer_for_viztech_files([path]).isoformat() == "2027-01-01"

    older = Workbook()
    cover = older.active
    cover["A1"] = "Prices effective July 27, 2026"
    stamped = _save(older, tmp_path / "sample_0826.xlsx")
    assert infer_for_viztech_files([stamped]).isoformat() == "2026-08-01"


def test_troyer_design_uses_wholesale_sheets_only(tmp_path):
    book = Workbook()
    retail = book.active
    retail.title = "Retail Furniture Prices Markup"
    retail["C3"] = float(H)
    wholesale = book.create_sheet("Wholesale Furniture Prices")
    wholesale["C1"] = "Sample Oak"
    wholesale["D1"] = "Sample Cherry"
    wholesale["B2"] = "Sample Line"
    wholesale["B3"] = "42 x 60"
    wholesale["C3"] = float(A)
    wholesale["D3"] = float(B)
    wholesale["L3"] = "call for a sample finish"
    steel = book.create_sheet("Steel Bases Wholesale Prices")
    steel["G1"] = "PRICE"
    steel["C2"] = "UB-10"
    steel["D2"] = "Sample base"
    steel["G2"] = float(F)
    path = _save(book, tmp_path / "TDC_sample.xlsx")
    assert detect_basis(path, "Troyer Design Company") == "wholesale"
    result = merge_builder_files([path], builder_name="Troyer Design Company", multiplier=2.7)
    blob = _blob(result.rows)
    assert _money(A) in blob
    assert _money(B) in blob
    assert _money(F) in blob
    assert _money(H) not in blob
    assert "call for" not in blob.casefold()
    assert not viztech_forbidden(result.rows)


def test_ridge_drops_unfinished_and_uses_the_stored_amount(tmp_path):
    book = Workbook()
    factor = book.active
    factor.title = "Price Multiplier"
    factor["A1"] = 1
    sheet = book.create_sheet("Sample Collection")
    sheet["C1"] = "Sample Oak"
    sheet["C2"] = "Finished"
    sheet["D1"] = "Sample Oak"
    sheet["D2"] = "Unfinished"
    sheet["E2"] = "Finished"
    sheet["A3"] = "S-2"
    sheet["B3"] = "Sample piece"
    sheet["C3"] = "=ROUNDUP(J3*'Price Multiplier'!$A$1,0)"
    sheet["D3"] = float(C)
    sheet["E3"] = float(D)
    sheet["J3"] = float(G)
    path = _save(book, tmp_path / "TRF_sample.xlsx")
    result = merge_builder_files([path], builder_name="Troyer Ridge Furniture", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2] == _money(G)
    assert _money(C) not in row.cells
    assert _money(D) not in row.cells
    assert "unfinished" not in _blob(result.rows).casefold()


def test_true_wood_prices_the_constant_not_the_round_to_step(tmp_path):
    book = Workbook()
    mark = book.active
    mark.title = "Mark Up"
    mark["A2"] = 1
    mark["A3"] = 5
    sheet = book.create_sheet("Tables")
    sheet["A1"] = "ALAMO LEG TABLES"
    sheet["C2"] = "For Unfinished Price"
    sheet["G2"] = "deduct 10%"
    sheet["A3"] = "Item #"
    sheet["B3"] = "Description"
    sheet["C3"] = "Sample Oak\nSample Cherry"
    sheet["D3"] = "Sample Walnut"
    sheet["A4"] = "S-2"
    sheet["B4"] = "Sample table"
    sheet["C4"] = f"=_xlfn.CEILING.MATH({A} * MarkupPercent, RoundTo)"
    sheet["D4"] = f"=CEILING({B}*MarkupPercent,RoundTo)"
    sheet["A5"] = "Total"
    sheet["C5"] = "=SUM(C4:C4)"
    path = _save(book, tmp_path / "TWF_sample.xlsx")
    assert detect_basis(path, "True Wood Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="True Wood Furniture", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2] == _money(A)
    assert row.cells[3] == _money(B)
    blob = _blob(result.rows)
    assert "unfinished" not in blob.casefold()
    assert "MarkupPercent" not in blob
    assert "Total" not in blob


def test_truehaven_uses_master_amounts_and_not_a_surcharge(tmp_path):
    book = Workbook()
    mark = book.active
    mark.title = "Markup"
    mark["A1"] = 1
    master = book.create_sheet("Master")
    master.sheet_state = "hidden"
    master["A2"] = "S-2"
    master["C2"] = float(H)
    master["D2"] = float(A)
    master["E2"] = float(B)
    visible = book.create_sheet("Swing n Glider")
    visible["A2"] = "S-2"
    visible["B2"] = "Sample glider"
    visible["A3"] = f"Borders on Tables are ${E} Extra"
    path = _save(book, tmp_path / "THO_sample.xlsx")
    assert detect_basis(path, "TrueHaven Outdoors LLC") == "wholesale"
    result = merge_builder_files([path], builder_name="TrueHaven Outdoors LLC", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2:] == [_money(H), _money(A), _money(B)]
    blob = _blob(result.rows)
    assert _money(E) in blob
    assert "surcharge" not in blob.casefold()


def test_trusty_base_uses_the_stored_amount_and_cross_wood_uses_cache(tmp_path):
    book = Workbook()
    cover = book.active
    cover.title = "Front Cover"
    cover["D13"] = "Markup"
    cover["D14"] = 1
    cover["B9"] = "Prices effective January 2026"
    cover["B11"] = "Finished Prices (10% Less for Unfinished)"
    sheet = book.create_sheet("Southerland")
    sheet["E5"] = "Sample Maple"
    sheet["E6"] = "Sample Oak"
    sheet["F6"] = "Sample Cherry"
    sheet["B7"] = "Item #"
    sheet["C7"] = "Size"
    sheet["I8"] = float(A)
    sheet["I9"] = float(B)
    sheet["I10"] = float(C)
    for row, code in ((8, "S-2"), (9, "S-3"), (10, "S-4")):
        sheet[f"B{row}"] = code
        sheet[f"C{row}"] = "Sample size"
        sheet[f"E{row}"] = f"=ROUND(I{row}*'Front Cover'!$D$14,0)"
        sheet[f"F{row}"] = "=ROUND(E" + str(row) + "*" + "1" + ".1" + ",0)"
        sheet[f"G{row}"] = "=ROUND(E" + str(row) + "*" + "1" + ".2" + ",0)"
    sheet.column_dimensions["I"].hidden = True
    path = _save(book, tmp_path / "TWB_sample.xlsx")
    _plant_cached_number(path, "F8", format(D, "f"))
    result = merge_builder_files([path], builder_name="Trusty Wood", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2] == _money(A)
    assert _money(D) in row.cells
    assert row.cells[-1] == ""
    blob = _blob(result.rows)
    assert "unfinished" not in blob.casefold()
    assert "markup" not in blob.casefold()


def test_catalog_entries_match_the_pack():
    builders = {row["name"]: row for row in load_builders(REPO_ROOT / "data" / "builders.json")}
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    for name in BUILDERS:
        row = builders[name]
        assert row["price_list_date"] == DATES[name]
        assert row["updated"] == "2026-12-11"
        assert row["pdf"].endswith(f"{slugify(name)}.pdf")
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / row["pdf"]).is_file()


def test_pack_literals_do_not_match_workbook_cells():
    """Decimal look-alikes in this file are not numeric cells, hidden sheets included."""
    root = _pack_or_skip()
    import ast

    import openpyxl

    cells: set[str] = set()

    def _add(value: object) -> None:
        if isinstance(value, bool) or value is None:
            return
        if isinstance(value, (int, float)):
            cells.add(format(Decimal(str(value)).normalize(), "f"))
        elif isinstance(value, str):
            cells.add(value.strip())

    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        if path.suffix.lower() == ".xls":
            import xlrd

            book = xlrd.open_workbook(str(path))
            for index in range(book.nsheets):
                sheet = book.sheet_by_index(index)
                for r in range(sheet.nrows):
                    for c in range(sheet.ncols):
                        _add(sheet.cell_value(r, c))
            continue
        for data_only in (True, False):
            wb = openpyxl.load_workbook(path, data_only=data_only)
            try:
                for name in wb.sheetnames:
                    for row in wb[name].iter_rows(values_only=True):
                        for value in row:
                            _add(value)
            finally:
                wb.close()
    tree = ast.parse(Path(__file__).read_text())
    decimals: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            decimals.update(re.findall(r"\d+\.\d+", node.value))
    leaked = sorted(token for token in decimals if token in cells or str(Decimal(token)) in cells)
    assert leaked == []


def test_pack_confirms_wholesale_dates_and_row_counts():
    root = _pack_or_skip()
    for name, filenames in PACK_FILES.items():
        paths = [root / filename for filename in filenames]
        for path in paths:
            assert detect_basis(path, name) == "wholesale"
        assert infer_for_viztech_files(paths).isoformat() == DATES[name]
        result = merge_builder_files(paths, builder_name=name, multiplier=2.7)
        assert not result.warnings
        assert len(_wide(result.rows)) == PACK_ITEMS[name]
        blob = _blob(result.rows)
        assert "\u2014" not in blob and "\u2013" not in blob
        assert not viztech_forbidden(result.rows)
        for banned in ("wholesale", "dealer", "unfinished", "approx", "markup", "call for", "surcharge"):
            assert banned not in blob.casefold()


def test_truehaven_pack_does_not_mention_a_surcharge():
    """The October workbook does not contain the June surcharge notice."""
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["TrueHaven Outdoors LLC"][0]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        texts = []
        for name in book.sheetnames:
            for row in book[name].iter_rows(values_only=True):
                for value in row:
                    if isinstance(value, str):
                        texts.append(value.casefold())
    finally:
        book.close()
    blob = "\n".join(texts)
    assert "surcharge" not in blob
    result = merge_builder_files([path], builder_name="TrueHaven Outdoors LLC", multiplier=2.7)
    assert "surcharge" not in _blob(result.rows).casefold()


def test_day_pdfs_have_no_em_or_en_dash():
    import pdfplumber

    for name in BUILDERS:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        if not path.is_file():
            pytest.skip("day pack PDFs are not built yet")
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert "\u2013" not in text


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    for name, filenames in PACK_FILES.items():
        result = merge_builder_files(
            [root / filename for filename in filenames],
            builder_name=name,
            multiplier=2.7,
        )
        assert not result.warnings
        built = tmp_path / f"{slugify(name)}.pdf"
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-11",
            output_path=built,
            compact_first_page=False,
            **pdf_build_options(name),
        )
        committed = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        if not committed.is_file():
            pytest.skip("day pack PDFs are not built yet")
        assert _text(built) == _text(committed)
