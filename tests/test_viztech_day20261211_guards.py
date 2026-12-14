"""Guards for Viztech day20261211 extraction.

Sample amounts are made-up look-alikes. They are not cells from the Troyer
Design Company, Troyer Ridge Furniture, True Wood Furniture, TrueHaven
Outdoors, or Trusty Wood workbooks (hidden sheets included). Retail
expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from collections import Counter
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
# Re-pinned for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "efb087caf1ecc1bcabaccd052a6d41e3a96d75cb71999231fed43b63c023410f"
IMPORT_VIZTECH_BATCH_SHA256 = "8517064d1fe697288cfb470b98390c57e0ca18f78d6bf19f843894322eff7f35"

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
_PDF_BUILD_OPTIONS = {
    "Troyer Design Company": {"empty_table_cells_as_dash": False},
    "Troyer Ridge Furniture": {"empty_table_cells_as_dash": False},
    "True Wood Furniture": {
        "empty_table_cells_as_dash": False,
        "match_cent_prices": True,
    },
    "TrueHaven Outdoors LLC": {"empty_table_cells_as_dash": False},
    "Trusty Wood": {
        "empty_table_cells_as_dash": False,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
    },
}
PACK_ITEMS = {
    "Troyer Design Company": 1902,
    "Troyer Ridge Furniture": 811,
    "True Wood Furniture": 3078,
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
        assert pdf_build_options(name) == _PDF_BUILD_OPTIONS[name]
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
    assert customer_text("15% less for unfinished sample", 2.7) == ""
    assert customer_text("See front cover for a sample", 2.7) == ""
    assert customer_text("Cslifornia Twin", 2.7) == "California Twin"
    assert customer_text('36" height add 75.00', 2.7) == 'For 36" Height Add $203'
    assert customer_text('For 36" Height Add $120', 2.7) == 'For 36" Height Add $324'
    assert "catalog" not in customer_text("See Catalog sample", 2.7).casefold()
    only = customer_text("Sample only: $6.13", 2.7)
    assert only == "Sample only: $17"
    assert not only.endswith(".")


def test_printed_effective_date_ignores_holidays_and_formulas(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Notes"
    sheet["A1"] = "Effective on March 4, 2027"
    sheet["A2"] = "March 4 2029"
    sheet["A3"] = "=_xlfn.CEILING.MATH(2028 * MarkupPercent, RoundTo)"
    path = _save(book, tmp_path / "sample_1226.xlsx")
    assert infer_for_viztech_files([path]).isoformat() == "2027-03-04"

    older = Workbook()
    cover = older.active
    cover["A1"] = "Prices effective June 18, 2026"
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


def _round_step(amount: Decimal, step: Decimal = Decimal("5")) -> Decimal:
    units = (amount / step).to_integral_value(rounding=ROUND_UP)
    return units * step


def _cents(amount: Decimal, multiplier: float = 2.7) -> str:
    product = Decimal(str(amount)) * Decimal(str(multiplier))
    cents = product.quantize(Decimal("0.01"), rounding=ROUND_UP)
    return f"${cents:,.2f}"


def test_true_wood_prices_the_visible_round_to_step(tmp_path):
    book = Workbook()
    mark = book.active
    mark.title = "Mark Up"
    mark["A2"] = 1
    mark["A3"] = 5
    sheet = book.create_sheet("Tables")
    sheet["A1"] = "SAMPLE LEG TABLES"
    sheet["C2"] = "Sample grade unfinished price"
    sheet["G2"] = "sample rate lower"
    sheet["A3"] = "Item #"
    sheet["B3"] = "Description"
    sheet["C3"] = "Sample Oak\nSample Cherry"
    sheet["D3"] = "Sample Walnut"
    sheet["A4"] = "S-2"
    sheet["B4"] = "Sample table"
    sheet["C4"] = f"=_xlfn.CEILING.MATH({E} * MarkupPercent, RoundTo)"
    sheet["D4"] = f"=CEILING({H}*MarkupPercent,RoundTo)"
    sheet["A5"] = "Total"
    sheet["C5"] = "=SUM(C4:C4)"
    sheet["A6"] = "Example Block"
    sheet["A7"] = "S-9"
    sheet["B7"] = "worked sample"
    sheet["C7"] = f"=_xlfn.CEILING.MATH({A} * MarkupPercent, RoundTo)"
    sheet["B8"] = "Total"
    sheet["A9"] = "To order a sample piece. Example: a worked size."
    sheet["A11"] = "S-8"
    sheet["B11"] = "Kept after the worked block"
    sheet["C11"] = f"=_xlfn.CEILING.MATH({B} * MarkupPercent, RoundTo)"
    sheet["D15"] = "Sample add-on"
    sheet["F15"] = f"=CEILING({F}*MarkupPercent,RoundTo)"
    sheet["G15"] = "per sample"
    sheet["A16"] = "Sample unfinished note"
    sheet["C16"] = "Sample drawer face"
    sheet["F16"] = f"=CEILING({G}*MarkupPercent,RoundTo)"
    sheet["G16"] = "/sample"
    sheet["F17"] = "Sample Oak"
    sheet["G17"] = "Sample Other"
    sheet["C18"] = "Sample shelf"
    sheet["F18"] = f"=CEILING({A}*MarkupPercent,RoundTo)"
    sheet["G18"] = f"=CEILING({B}*MarkupPercent,RoundTo)"
    sheet["C19"] = "Sample splash"
    sheet["F19"] = f"=CEILING({E}*MarkupPercent,RoundTo)"
    sheet["G19"] = f"=CEILING({H}*MarkupPercent,RoundTo)"
    sheet["A12"] = "Item #"
    sheet["C12"] = "Sample Oak"
    sheet["D12"] = "Sample Cherry"
    sheet["B13"] = "per square inch sample"
    sheet["C13"] = float(Decimal("0.37"))
    sheet["D13"] = float(Decimal("1.13"))
    sheet["B14"] = "per linear inch sample"
    sheet["C14"] = 6
    sheet["D14"] = 6
    path = _save(book, tmp_path / "TWF_sample.xlsx")
    assert detect_basis(path, "True Wood Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="True Wood Furniture", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2] == _money(_round_step(E))
    assert row.cells[3] == _money(_round_step(H))
    assert row.cells[2] != _money(E)
    blob = _blob(result.rows)
    assert "unfinished" not in blob.casefold()
    assert "MarkupPercent" not in blob
    assert "S-9" not in blob
    assert "worked size" not in blob.casefold()
    assert "To order a sample piece" in blob
    kept = next(item for item in _wide(result.rows) if item.cells[0] == "S-8")
    assert kept.cells[2] == _money(_round_step(B))
    addon = next(item for item in _wide(result.rows) if "add-on" in item.cells[1])
    assert addon.cells[2] == _money(_round_step(F))
    face = next(item for item in _wide(result.rows) if "drawer face" in item.cells[1])
    assert face.cells[2] == _money(_round_step(G))
    assert "unfinished" not in blob.casefold()
    splash = next(item for item in _wide(result.rows) if "splash" in item.cells[1])
    assert splash.cells[2:] == [_money(_round_step(E)), _money(_round_step(H))]
    inch = next(item for item in _wide(result.rows) if "square inch" in item.cells[1])
    assert inch.cells[2] == _cents(Decimal("0.37"))
    assert inch.cells[3] == _cents(Decimal("1.13"))
    linear = next(item for item in _wide(result.rows) if "linear inch" in item.cells[1])
    assert linear.cells[2] == _cents(Decimal(6))
    assert linear.cells[2] != _money(Decimal(6))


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
    visible["A1"] = "Item #"
    visible["B1"] = 'Sample dining 30" Height'
    visible["A2"] = "S-2"
    visible["B2"] = "Sample glider"
    visible["A3"] = f"Sample edge trim ${E} more"
    path = _save(book, tmp_path / "THO_sample.xlsx")
    assert detect_basis(path, "TrueHaven Outdoors LLC") == "wholesale"
    result = merge_builder_files([path], builder_name="TrueHaven Outdoors LLC", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert row.cells[2:] == [_money(H), _money(A), _money(B)]
    blob = _blob(result.rows)
    assert _money(E) in blob
    assert '30" Height' in blob
    assert "surcharge" not in blob.casefold()


def test_trusty_base_uses_the_stored_amount_and_cross_wood_uses_cache(tmp_path):
    book = Workbook()
    cover = book.active
    cover.title = "Front Cover"
    cover["D13"] = "Markup"
    cover["D14"] = 1
    cover["B9"] = "Prices revised June 2026"
    cover["B11"] = "Sample finished prices for this file"
    cover["B12"] = "Sample index marker QX"
    sheet = book.create_sheet("Sample Room")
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
    assert "marker QX" not in blob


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


def test_ridge_keeps_later_blocks_and_hides_the_span(tmp_path):
    """A later Finished row keeps both woods. A hidden span is not a third price."""
    book = Workbook()
    factor = book.active
    factor.title = "Price Multiplier"
    factor["A1"] = 1
    sheet = book.create_sheet("Sample Collection")
    sheet["C1"] = "Sample Oak"
    sheet["E1"] = "Sample Cherry"
    sheet["J1"] = "Sample Oak"
    sheet["C2"] = "Finished"
    sheet["E2"] = "Finished"
    sheet["J2"] = "Finished"
    sheet["A3"] = "S-2"
    sheet["B3"] = "Sample piece"
    sheet["C3"] = "=ROUNDUP(K3*'Price Multiplier'!$A$1,0)"
    sheet["E3"] = "=ROUNDUP(M3*'Price Multiplier'!$A$1,0)"
    sheet["J3"] = float(C)
    sheet["K3"] = float(G)
    sheet["M3"] = float(H)
    sheet["E8"] = 0
    sheet["C9"] = "Finished"
    sheet["E9"] = "Finished"
    sheet["A10"] = "S-3"
    sheet["B10"] = "Later piece"
    sheet["C10"] = "=ROUNDUP(K10*'Price Multiplier'!$A$1,0)"
    sheet["E10"] = "=ROUNDUP(M10*'Price Multiplier'!$A$1,0)"
    sheet["K10"] = float(A)
    sheet["M10"] = float(B)
    sheet["B20"] = "Finished"
    sheet["F20"] = "Finished"
    sheet["A21"] = "S-4"
    sheet["B21"] = "=ROUNDUP(K21*'Price Multiplier'!$A$1,0)"
    sheet["F21"] = "=ROUNDUP(M21*'Price Multiplier'!$A$1,0)"
    sheet["K21"] = float(D)
    sheet["M21"] = float(E)
    sheet["A22"] = "Cslifornia Twin"
    sheet["A23"] = "See Catalog sample"
    span = sheet.column_dimensions["I"]
    span.min = 9
    span.max = 12
    span.hidden = True
    path = _save(book, tmp_path / "TRF_sample.xlsx")
    result = merge_builder_files([path], builder_name="Troyer Ridge Furniture", multiplier=2.7)
    by_code = {item.cells[0]: item for item in _wide(result.rows)}
    assert by_code["S-2"].cells[2:] == [_money(G), _money(H)]
    assert by_code["S-3"].cells[2:] == [_money(A), _money(B)]
    assert by_code["S-4"].cells[2:] == [_money(D), _money(E)]
    blob = _blob(result.rows)
    assert _money(C) not in blob
    assert "Cslifornia" not in blob
    assert "California Twin" in blob
    assert "catalog" not in blob.casefold()
    assert max(sum(1 for cell in item.cells if str(cell).startswith("$")) for item in _wide(result.rows)) == 2


def test_design_keeps_inches_extra_woods_and_each_height_note(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Wholesale Furniture Prices"
    sheet["B1"] = "Harbor Line"
    sheet["C1"] = "Wormy Maple"
    sheet["D1"] = "Sample Oak"
    sheet["E1"] = "Brown Maple"
    sheet["F1"] = "Cherry"
    sheet["E2"] = "Rough Sawn"
    sheet["B3"] = "42 x 60"
    sheet["C3"] = float(A)
    sheet["D3"] = float(B)
    sheet["E3"] = float(E)
    sheet["F3"] = float(H)
    sheet["I3"] = 41.25
    sheet["J3"] = 16.75
    note = 'For 36" Height Add $6.13'
    sheet["L3"] = note
    extras = (
        (5, "Cedar Line"),
        (7, "Birch Line"),
        (9, "Alder Line"),
    )
    for row, style in extras:
        sheet[f"B{row}"] = style
        sheet[f"C{row}"] = "Sample Oak"
        sheet[f"D{row}"] = "Sample Cherry"
        sheet[f"B{row + 1}"] = "42 x 48"
        sheet[f"C{row + 1}"] = float(A)
        sheet[f"D{row + 1}"] = float(B)
        sheet[f"L{row + 1}"] = note
    steel = book.create_sheet("Steel Bases Wholesale Prices")
    steel["G1"] = "PRICE"
    steel["C2"] = "UB-10"
    steel["D2"] = "Sample base"
    steel["E2"] = 16.75
    steel["G2"] = float(A)
    path = _save(book, tmp_path / "TDC_sample.xlsx")
    result = merge_builder_files([path], builder_name="Troyer Design Company", multiplier=2.7)
    blob = _blob(result.rows)
    sized = next(item for item in _wide(result.rows) if item.cells[0] == "42 x 60")
    assert sized.cells[2:] == [_money(A), _money(B), _money(E), _money(H)]
    assert "Brown Maple / Rough Sawn" in " | ".join(
        row.cells[0] for row in result.rows if row.kind == RowKind.WIDE and row.cells[0] == "Item"
    ) or any(
        "Brown Maple / Rough Sawn" in " | ".join(row.cells)
        for row in result.rows
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]
    )
    assert '41.25"' in sized.cells[1]
    assert '16.75"' in sized.cells[1]
    assert "$112" not in sized.cells[1]
    steel_row = next(item for item in _wide(result.rows) if item.cells[0] == "UB-10")
    assert '16.75"' in steel_row.cells[1]
    assert steel_row.cells[2] == _money(A)
    assert blob.count('For 36" Height Add $17') == 4


def _hidden_columns(ws) -> set[int]:
    """1-based columns. A hidden dimension can span several columns."""
    hidden: set[int] = set()
    for letter, dim in ws.column_dimensions.items():
        if not getattr(dim, "hidden", False):
            continue
        start = getattr(dim, "min", None)
        end = getattr(dim, "max", None)
        if isinstance(start, int) and isinstance(end, int) and 1 <= start <= end:
            hidden.update(range(start, end + 1))
            continue
        token = str(letter)
        if re.fullmatch(r"[A-Z]+", token):
            n = 0
            for ch in token:
                n = n * 26 + (ord(ch) - 64)
            hidden.add(n)
    return hidden


def _published_sheet_title(name: str) -> str:
    title = re.sub(r"\s+", " ", name).strip()
    return re.sub(r"CollectionS\s*-?\s*", "Collections ", title)


def test_ridge_pack_price_count_matches_visible_finished_columns():
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["Troyer Ridge Furniture"][0]
    book = openpyxl.load_workbook(path, data_only=False)
    expect: dict[str, int] = {}
    visible_width: dict[str, int] = {}
    roundup = re.compile(
        r"^=ROUNDUP\(\s*([A-Z]{1,3})(\d+)\s*\*\s*'Price Multiplier'!\$A\$1\s*,\s*0\s*\)$",
        re.I,
    )
    skip = {
        "pricemultiplier",
        "frontcover",
        "insidefrontcover",
        "insidebackcover",
        "backcover",
        "furniturecustomization",
    }
    try:
        for name in book.sheetnames:
            ws = book[name]
            token = re.sub(r"[^a-z]", "", name.casefold())
            if ws.sheet_state != "visible" or token in skip:
                continue
            hidden = _hidden_columns(ws)
            finished: set[int] = set()
            for row in ws.iter_rows():
                for cell in row:
                    if cell.column in hidden:
                        continue
                    if isinstance(cell.value, str) and re.sub(r"[^a-z]", "", cell.value.casefold()) == "finished":
                        finished.add(cell.column)
            count = 0
            for column in finished:
                for cell in ws.iter_cols(min_col=column, max_col=column, values_only=False):
                    for item in cell:
                        value = item.value
                        if isinstance(value, (int, float)) and not isinstance(value, bool) and value > 0:
                            count += 1
                            continue
                        if not isinstance(value, str):
                            continue
                        match = roundup.match(value.strip())
                        if not match:
                            continue
                        source_col = 0
                        for ch in match.group(1):
                            source_col = source_col * 26 + (ord(ch.upper()) - 64)
                        source = ws.cell(int(match.group(2)), source_col).value
                        if isinstance(source, (int, float)) and not isinstance(source, bool) and source > 0:
                            count += 1
            title = _published_sheet_title(name)
            expect[title] = count
            visible_width[title] = len(finished)
    finally:
        book.close()
    result = merge_builder_files([path], builder_name="Troyer Ridge Furniture", multiplier=2.7)
    parsed: dict[str, int] = {}
    widest: dict[str, int] = {}
    current = ""
    for row in result.rows:
        if row.kind == RowKind.SECTION and row.cells:
            current = row.cells[0]
            continue
        if row.kind != RowKind.WIDE or not row.cells or row.cells[0] in {"Item", "Length"}:
            continue
        dollars = sum(1 for cell in row.cells if str(cell).startswith("$"))
        parsed[current] = parsed.get(current, 0) + dollars
        widest[current] = max(widest.get(current, 0), dollars)
    assert sum(expect.values()) == 1612
    for title, count in expect.items():
        assert parsed.get(title, 0) == count, title
        assert widest.get(title, 0) <= visible_width[title]
    blob = _blob(result.rows)
    assert "Cslifornia" not in blob
    assert "California King" in blob
    assert "catalog" not in blob.casefold()
    assert "$351." not in blob
    assert "$122." not in blob


def test_design_pack_keeps_fractional_inches_and_every_height_note():
    root = _pack_or_skip()
    import xlrd

    path = root / PACK_FILES["Troyer Design Company"][0]
    book = xlrd.open_workbook(str(path))
    inches: set[str] = set()
    notes: list[str] = []
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        if "wholesale" not in sheet.name.casefold():
            continue
        price_cols = set(range(2, 8))
        if "steel" in sheet.name.casefold():
            price_cols = set()
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    if sheet.cell_type(r, c) == xlrd.XL_CELL_TEXT and re.search(
                        r"\bprice\b", str(sheet.cell_value(r, c)), re.I
                    ):
                        price_cols.add(c)
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                if sheet.cell_type(r, c) == xlrd.XL_CELL_TEXT:
                    text = str(sheet.cell_value(r, c)).strip()
                    if "$" in text and re.search(r"height", text, re.I):
                        notes.append(text)
                if sheet.cell_type(r, c) != xlrd.XL_CELL_NUMBER:
                    continue
                if "steel" not in sheet.name.casefold() and c not in {8, 9, 10}:
                    continue
                if c in price_cols:
                    continue
                number = Decimal(str(sheet.cell_value(r, c)))
                if number == number.to_integral_value():
                    continue
                inches.add(f'{format(number.normalize(), "f")}"')
    result = merge_builder_files([path], builder_name="Troyer Design Company", multiplier=2.7)
    blob = _blob(result.rows)
    assert inches
    for token in inches:
        assert token in blob
    assert len(notes) == 4

    def _retail_note(text: str) -> str:
        def _repl(match: re.Match[str]) -> str:
            amount = Decimal(match.group(1).replace(",", ""))
            if match.group(2):
                amount = Decimal(f"{match.group(1)}.{match.group(2)}")
            retail = int((amount * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
            return f"${retail:,}"

        return re.sub(r"\$\s*(\d+)(?:\.(\d{2}))?", _repl, text)

    rendered = [_retail_note(note) for note in notes]
    assert len(rendered) == 4
    assert len(set(rendered)) == 1
    assert blob.count(rendered[0]) == 4
    species_re = re.compile(
        r"\b(?:oak|maple|cherry|hickory|walnut|qswo|pswo|wormy|rustic|rough|sawn)\b",
        re.I,
    )
    wide_rows = [row.cells for row in _wide(result.rows)]
    cursor = 0
    four_wood_rows = 0
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        if "wholesale" not in sheet.name.casefold() or "steel" in sheet.name.casefold():
            continue
        labels = [""] * 6
        pending = False
        for r in range(sheet.nrows):
            texts = [
                str(sheet.cell_value(r, c)).strip() if sheet.cell_type(r, c) == xlrd.XL_CELL_TEXT else ""
                for c in range(min(8, sheet.ncols))
            ]
            numbers = []
            for c in range(2, min(8, sheet.ncols)):
                if sheet.cell_type(r, c) == xlrd.XL_CELL_NUMBER and sheet.cell_value(r, c) > 0:
                    numbers.append(c)
            species_cols = [c for c in range(2, len(texts)) if species_re.search(texts[c])]
            if not numbers and (len(species_cols) >= 2 or (pending and species_cols)):
                if len(species_cols) >= 2 and not pending:
                    labels = [""] * 6
                for c in species_cols:
                    labels[c - 2] = texts[c]
                pending = True
                continue
            if numbers and pending:
                labeled = [c for c in numbers if labels[c - 2]]
                if len(labeled) >= 4:
                    size = texts[1]
                    matched = next(
                        (
                            cells
                            for cells in wide_rows[cursor:]
                            if cells[0] == size and sum(str(cell).startswith("$") for cell in cells) == len(labeled)
                        ),
                        None,
                    )
                    assert matched is not None, size
                    cursor = wide_rows.index(matched, cursor) + 1
                    four_wood_rows += 1
                pending = False
    assert four_wood_rows >= 9


def test_true_wood_pack_unit_rates_keep_cents_and_drop_examples():
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["True Wood Furniture"][0]
    cached = openpyxl.load_workbook(path, data_only=True, read_only=True)
    expected: set[str] = set()
    try:
        for name in cached.sheetnames:
            token = re.sub(r"[^a-z]", "", name.casefold())
            if token in {"markup", "dealerinfopages", "bestsellers"}:
                continue
            for row in cached[name].iter_rows(max_col=8, values_only=True):
                label = " ".join(str(cell) for cell in row[:2] if isinstance(cell, str))
                if not re.search(r"per\s+(?:square|linear)\s+inch", label, re.I):
                    continue
                for cell in row[2:8]:
                    if isinstance(cell, bool) or not isinstance(cell, (int, float)) or cell <= 0:
                        continue
                    expected.add(_cents(Decimal(str(cell))))
    finally:
        cached.close()
    result = merge_builder_files([path], builder_name="True Wood Furniture", multiplier=2.7)
    blob = _blob(result.rows)
    assert expected
    for price in expected:
        assert price in blob
        whole = Decimal(price.replace("$", "").replace(",", ""))
        if whole != whole.to_integral_value():
            assert price != f"${int(whole.to_integral_value(rounding=ROUND_UP)):,}"
    worked = _true_wood_worked_example_bits(path)
    assert worked
    for bit in worked:
        assert bit.casefold() not in blob.casefold()


def _true_wood_worked_example_bits(path: Path) -> list[str]:
    """Headings and worked-example tails from the workbook. The test does not paste them."""
    import openpyxl

    bits: list[str] = []
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        for name in book.sheetnames:
            for row in book[name].iter_rows(max_col=4, values_only=True):
                for value in row:
                    if not isinstance(value, str):
                        continue
                    token = re.sub(r"[^a-z]", "", value.casefold())
                    if token in {"orderexample", "exampleblock"}:
                        bits.append(value.strip())
                    if re.search(r"calculating\s+custom\s+sizes", value, re.I):
                        first = value.splitlines()[0].strip()
                        if first:
                            bits.append(first)
                    match = re.search(r"example\s*:\s*(.+)", value, re.I | re.S)
                    if match:
                        tail = re.sub(r"\s+", " ", match.group(1)).strip()
                        if tail:
                            bits.append(tail)
    finally:
        book.close()
    return bits


def test_true_wood_pack_price_count_matches_rounded_formulas():
    """Each sheet publishes every cached price that was rounded up to the step."""
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["True Wood Furniture"][0]
    formulas = openpyxl.load_workbook(path, data_only=False)
    cached = openpyxl.load_workbook(path, data_only=True)
    step = Decimal("5")
    if "Mark Up" in formulas.sheetnames and formulas["Mark Up"]["A3"].value:
        step = Decimal(str(formulas["Mark Up"]["A3"].value))
    ceiling = re.compile(r"^=(?:_xlfn\.)?CEILING(?:\.MATH)?\(", re.I)
    skip = {"markup", "dealerinfopages", "bestsellers"}
    expected: dict[str, Counter] = {}
    try:
        for name in formulas.sheetnames:
            token = re.sub(r"[^a-z]", "", name.casefold())
            if token in skip:
                continue
            ws = formulas[name]
            wv = cached[name]
            counts: Counter = Counter()
            for row in range(1, (ws.max_row or 1) + 1):
                for col in range(1, 9):
                    raw = ws.cell(row, col).value
                    if not isinstance(raw, str) or not ceiling.search(raw.strip()):
                        continue
                    cached_value = wv.cell(row, col).value
                    if isinstance(cached_value, bool) or not isinstance(cached_value, (int, float)):
                        continue
                    amount = Decimal(str(cached_value))
                    if amount <= 0 or amount % step != 0:
                        continue
                    counts[_money(amount)] += 1
            expected[name] = counts
    finally:
        formulas.close()
        cached.close()
    assert sum(sum(counts.values()) for counts in expected.values()) == 14104
    result = merge_builder_files([path], builder_name="True Wood Furniture", multiplier=2.7)
    parsed: dict[str, Counter] = {}
    current = ""
    for row in result.rows:
        if row.kind == RowKind.SECTION and row.cells and row.cells[0] in expected:
            current = row.cells[0]
            parsed.setdefault(current, Counter())
            continue
        if not current or row.kind != RowKind.WIDE or not row.cells or row.cells[0] in {"Item", "Length"}:
            continue
        for cell in row.cells:
            if str(cell).startswith("$"):
                parsed[current][str(cell)] += 1
    codes = [row.cells[0] for row in _wide(result.rows)]
    for code in ("196 K FD", "196 Q FD", "196 F FD", "196 T FD", "Platform-K", "Platform-T"):
        assert code in codes
    for name, counts in expected.items():
        available = parsed.get(name, Counter()).copy()
        matched = 0
        for price, count in counts.items():
            take = min(count, available[price])
            matched += take
            available[price] -= take
        assert matched == sum(counts.values()), name
        if name in {"Tables and Gathering Tables", "Hutches Buffets Servers", "Bedrooms"}:
            assert sum(parsed.get(name, Counter()).values()) == sum(counts.values()), name


def test_truehaven_pack_keeps_height_labels():
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["TrueHaven Outdoors LLC"][0]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    labels: list[str] = []
    try:
        for name in book.sheetnames:
            if book[name].sheet_state != "visible":
                continue
            for row in book[name].iter_rows(max_col=2, values_only=True):
                item = row[0] if row else None
                desc = row[1] if len(row) > 1 else None
                token = re.sub(r"[^a-z]", "", str(item or "").casefold())
                if token not in {"item", "item#"}:
                    continue
                text = str(desc or "").strip()
                if text and "$" not in text:
                    labels.append(customer_text(text, 1.0) or text)
    finally:
        book.close()
    result = merge_builder_files([path], builder_name="TrueHaven Outdoors LLC", multiplier=2.7)
    blob = _blob(result.rows)
    assert len(labels) >= 5
    for label in labels:
        assert label in blob
    assert "surcharge" not in blob.casefold()


def test_trusty_pack_drops_front_cover_page_index():
    root = _pack_or_skip()
    import openpyxl

    path = root / PACK_FILES["Trusty Wood"][0]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    pages: list[str] = []
    try:
        cover = book["Front Cover"]
        for row in cover.iter_rows(values_only=True):
            for cell in row:
                if isinstance(cell, str) and re.search(r"page\s+\d+", cell, re.I):
                    pages.append(cell.strip())
    finally:
        book.close()
    assert pages
    result = merge_builder_files([path], builder_name="Trusty Wood", multiplier=2.7)
    blob = _blob(result.rows)
    for page in pages:
        assert page not in blob


# Sheets the day parser does not publish. Tokens are structural, not workbook sentences.
_SKIP_SHEET_TOKENS = frozenset(
    {
        "dealerinfopages",
        "markup",
        "bestsellers",
        "readfirst",
        "frontcover",
        "vanityindex",
        "pricemultiplier",
        "insidefrontcover",
        "insidebackcover",
        "backcover",
        "master",
    }
)


def _sheet_token(name: str) -> str:
    return re.sub(r"[^a-z]", "", name.casefold())


def _published_sheet(name: str) -> bool:
    if _sheet_token(name) in _SKIP_SHEET_TOKENS:
        return False
    folded = name.casefold()
    return not ("retail" in folded and "wholesale" not in folded)


def _drop_plain_price(text: str, *, unfinished_column: bool) -> bool:
    """Worked examples and an unfinished deduct are not retail option lines."""
    if re.search(r"calculating\s+custom\s+sizes|\bexample\s*:", text, re.I):
        return True
    if unfinished_column and re.search(r"\bdeduct\b", text, re.I):
        return True
    return False


def _height_add_without_dollar(text: str) -> bool:
    return bool(
        "$" not in text
        and re.search(r"\bheight\b", text, re.I)
        and re.search(r"\badd\b", text, re.I)
        and re.search(r"\d+\.\d{2}\b", text)
    )


def _plain_price_phrases(path: Path) -> Counter:
    """Retail wording of each visible plain-text option price."""
    expected: Counter = Counter()
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        import openpyxl

        book = openpyxl.load_workbook(path, data_only=False)
        try:
            for name in book.sheetnames:
                sheet = book[name]
                if sheet.sheet_state != "visible" or not _published_sheet(name):
                    continue
                unfinished: set[int] = set()
                for row in sheet.iter_rows():
                    for cell in row:
                        value = cell.value
                        if isinstance(value, str) and re.search(r"\bunfinished\b", value, re.I):
                            unfinished.add(cell.column)
                for row in sheet.iter_rows():
                    for cell in row:
                        value = cell.value
                        if not isinstance(value, str) or value.startswith("="):
                            continue
                        if "$" not in value and not _height_add_without_dollar(value):
                            continue
                        if _drop_plain_price(value, unfinished_column=cell.column in unfinished):
                            continue
                        rendered = customer_text(value, 2.7)
                        assert rendered and "$" in rendered, f"{path.name} {name} {cell.coordinate}"
                        expected[rendered] += 1
        finally:
            book.close()
        return expected
    import xlrd

    book = xlrd.open_workbook(str(path))
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        if not _published_sheet(sheet.name):
            continue
        unfinished: set[int] = set()
        texts: list[tuple[int, int, str]] = []
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                if sheet.cell_type(r, c) != xlrd.XL_CELL_TEXT:
                    continue
                value = str(sheet.cell_value(r, c))
                texts.append((r, c, value))
                if re.search(r"\bunfinished\b", value, re.I):
                    unfinished.add(c)
        for r, c, value in texts:
            if "$" not in value and not _height_add_without_dollar(value):
                continue
            if _drop_plain_price(value, unfinished_column=c in unfinished):
                continue
            rendered = customer_text(value, 2.7)
            assert rendered and "$" in rendered, f"{path.name} {sheet.name} r{r + 1}c{c + 1}"
            expected[rendered] += 1
    return expected


def test_plain_text_dollar_cells_publish_retail():
    """A plain-text option price has to show at retail. Formula cells are a separate guard."""
    root = _pack_or_skip()
    for name, filenames in PACK_FILES.items():
        expected: Counter = Counter()
        for filename in filenames:
            expected.update(_plain_price_phrases(root / filename))
        assert expected
        result = merge_builder_files(
            [root / filename for filename in filenames],
            builder_name=name,
            multiplier=2.7,
        )
        blob = _blob(result.rows)
        for phrase, count in expected.items():
            assert blob.count(phrase) >= count, (name, count, blob.count(phrase))
