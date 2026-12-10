"""Guards for Viztech day20261210 extraction.

Sample costs are made-up look-alikes. They are not cells from the SunRise
Wood, Superior Woodcrafts, TH Woodcraft, Timberside Woodworking, or Troy
Acres workbooks (hidden sheets included). Retail expectations go through
Decimal ceil.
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
from scripts.viztech_book import section_title_from_path, viztech_forbidden
from scripts.viztech_day20261210 import (
    DAY20261210_PROFILE_BUILDERS,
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
VIZTECH_BOOK_SHA256 = "4c4b9a908c9ee92a5790dbab9c8d4f500108cb460ac7c2c84827595880021e1f"
IMPORT_VIZTECH_BATCH_SHA256 = "8f1a41c6815d42de9c7e24e2e05136ed73ce26da3a29f3afbd1dfe39bc85be6b"

# Look-alike amounts. None of these are vendor cells.
A = Decimal("41.27")
B = Decimal("18.63")
C = Decimal("27.91")
D = Decimal("63.07")
E = Decimal("14.83")
F = Decimal("33.17")
G = Decimal("52.49")
H = Decimal("6.41")

BUILDERS = (
    "SunRise Wood",
    "Superior Woodcrafts",
    "TH Woodcraft",
    "Timberside Woodworking",
    "Troy Acres",
)
DATES = {
    "SunRise Wood": "2026-04-01",
    "Superior Woodcrafts": "2026-04-01",
    "TH Woodcraft": "2026-08-27",
    "Timberside Woodworking": "2026-09-01",
    "Troy Acres": "2026-02-01",
}
PACK_FILES = {
    "SunRise Wood": (
        "sunrise-wood__SRW_2026_Bedroom_Occasionals_Pricelist_0426.xls",
        "sunrise-wood__SRW_2026_Pricelist_0426.xlsx",
    ),
    "Superior Woodcrafts": ("superior-woodcrafts__SWC_2026_Pricelist_032626-1.xlsx",),
    "TH Woodcraft": ("th-woodcraft__THWC_2026_Pricelist_082726.xlsx",),
    "Timberside Woodworking": ("timberside-woodworking__TW_2026_Pricelist_0926.xlsx",),
    "Troy Acres": ("troy-acres-2__TA_2026_Pricelist_0226.xlsx",),
}
PACK_ITEMS = {
    "SunRise Wood": 395,
    "Superior Woodcrafts": 1742,
    "TH Woodcraft": 44,
    "Timberside Woodworking": 277,
    "Troy Acres": 309,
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
        Path("/tmp/day20261210"),
        Path("/tmp/day20261210/day20261210"),
        Path("/tmp/viztech-day20261210/day20261210"),
    ):
        if (folder / "manifest.tsv").is_file():
            return folder
    return None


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
    assert DAY20261210_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
        assert pdf_build_options(name) == {"empty_table_cells_as_dash": False}
    assert not is_day_pack_builder("Sunrise Cabinets")
    assert not is_day_pack_builder("J. Troyer and Co.")
    assert normalize_builder_name("Sample\u2019s") == "Sample's"


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(A, 2.7) == int((A * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
    product = A * Decimal("2.7")
    assert product != product.to_integral_value()
    combined = retail_from_amount(A + B, 2.7)
    split = retail_from_amount(A, 2.7) + retail_from_amount(B, 2.7)
    assert combined != split


def test_customer_text_strips_dealer_language():
    assert customer_text(f"Add ${H} per slide", 2.7) == f"Add {_money(H)} per slide"
    assert customer_text("Elm add 30% on Red Oak", 2.7) == "Elm add 30% on Red Oak"
    assert customer_text("For unfinished, deduct 8%.", 2.7) == ""
    assert customer_text("Terms: Net 30", 2.7) == ""
    assert customer_text("Net 30 days from invoice date.", 2.7) == ""
    assert customer_text("#VALUE!", 2.7) == ""
    assert customer_text("PH: (555) 555-0100", 2.7) == ""
    assert customer_text("1185 W US 20", 2.7) == ""
    assert customer_text("To deliver furniture to other finish shops, add $5.", 2.7) == ""
    assert customer_text('Wine Cabinet 30" wide', 2.7) == 'Wine Cabinet, 30" wide'
    assert "unfinished" not in customer_text("Sample unfinished chest", 2.7).casefold()


def test_filename_dates_and_printed_dates(tmp_path):
    assert infer_for_viztech_files([Path("SRW_2026_Pricelist_0426.xlsx")]).isoformat() == "2026-04-01"
    assert infer_for_viztech_files([Path("THWC_2026_Pricelist_082726.xlsx")]).isoformat() == "2026-08-27"
    assert infer_for_viztech_files([Path("TW_2026_Pricelist_0926.xlsx")]).isoformat() == "2026-09-01"
    assert infer_for_viztech_files([Path("TA_2026_Pricelist_0226.xlsx")]).isoformat() == "2026-02-01"
    book = Workbook()
    book.active["A1"] = "Prices Effective July 1, 2026"
    stamped = _save(book, tmp_path / "TW_2026_Pricelist_0926.xlsx")
    assert infer_for_viztech_files([stamped]).isoformat() == "2026-09-01"
    older = Workbook()
    older.active["A1"] = "April 1, 2026"
    older_path = _save(older, tmp_path / "sample_0226.xlsx")
    assert infer_for_viztech_files([older_path]).isoformat() == "2026-04-01"


def test_sunrise_uses_stored_columns_not_the_markup_formula(tmp_path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Wholesale Price"
    sheet["A1"] = "WHOLESALE PRICE LIST"
    sheet["A5"] = "KITCHEN AND DINING ROOM"
    sheet["A6"] = "Sample Board"
    sheet["E6"] = "ITEM SB-1"
    sheet["M6"] = "Sample Oak"
    sheet["N6"] = "Sample Cherry"
    sheet["G7"] = "=ROUND(M7*2,0)"
    sheet["M7"] = float(A)
    sheet["N7"] = float(B)
    sheet["A8"] = "Sample Tray"
    sheet["M8"] = "=ROUND(N8*1.17,0)"
    sheet["N8"] = float(C)
    path = _save(wb, tmp_path / "SRW_2026_Pricelist_0426.xlsx")
    assert detect_basis(path, "SunRise Wood") == "wholesale"
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "SB-1" in blob
    assert _money(A) in blob
    assert _money(B) in blob
    assert _money(C) in blob
    assert "=ROUND" not in blob
    tray = next(row for row in _wide(result.rows) if "Sample Tray" in row.cells[1])
    assert tray.cells[2] == ""
    assert tray.cells[3] == _money(C)


def test_sunrise_bedroom_publishes_visible_columns_only(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    sheet = wb.create_sheet("Sample Occasionals")
    sheet["A1"] = "Sample Occasionals"
    sheet["C2"] = "W x D x H"
    sheet["E2"] = "Sample Oak"
    sheet["J2"] = "Unfinished"
    sheet["A3"] = 1001
    sheet["B3"] = "Sample Nightstand"
    sheet["C3"] = "22 x 18 x 28"
    sheet["E3"] = float(A)
    sheet["J3"] = float(F)
    sheet["K3"] = float(B)
    sheet.column_dimensions["K"].hidden = True
    sheet["B4"] = "1 Drawer Open"
    path = _save(wb, tmp_path / "SRW_Bedroom_Occasionals.xlsx")
    assert detect_basis(path, "SunRise Wood") == "wholesale"
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "Sample Nightstand, 1 Drawer Open" in blob
    assert _money(A) in blob
    assert _money(B) not in blob
    assert _money(F) not in blob
    assert "unfinished" not in blob.casefold()
    assert "22 x 18 x 28" in blob


def test_sunrise_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Wholesale Price"
    sheet["A1"] = "Retail Price List"
    sheet["A6"] = "Sample Board"
    sheet["E6"] = "ITEM SB-9"
    sheet["M6"] = "Sample Oak"
    sheet["M7"] = float(A)
    path = _save(wb, tmp_path / "SRW_retail.xlsx")
    assert detect_basis(path, "SunRise Wood") == "retail"
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    blob = _blob(result.rows)
    assert _money(A, 1.0) in blob
    assert _money(A, 2.7) not in blob


def test_superior_publishes_finished_not_the_retail_column(tmp_path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Price List"
    sheet["A2"] = "Wholesale Price List"
    sheet["A10"] = "Two tone add 12%"
    sheet["A11"] = "Terms: Net 30"
    sheet["A12"] = "#VALUE!"
    sheet["A22"] = "ITEM #"
    sheet["B22"] = "DESCRIPTION"
    sheet["C22"] = "WOOD SPECIES"
    sheet["D22"] = "UNFINISHED"
    sheet["E22"] = "FINISHED"
    sheet["F22"] = "FIN.RETAIL"
    sheet["A23"] = "S-1"
    sheet["B23"] = "Sample game"
    sheet["C23"] = "Sample Oak"
    sheet["D23"] = float(B)
    sheet["E23"] = float(A)
    sheet["F23"] = float(D)
    path = _save(wb, tmp_path / "SWC_Pricelist.xlsx")
    assert detect_basis(path, "Superior Woodcrafts") == "wholesale"
    result = merge_builder_files([path], builder_name="Superior Woodcrafts", multiplier=2.7)
    assert result.warnings == []
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-1")
    assert row.cells == ["S-1", "Sample game", "Sample Oak", _money(A)]
    blob = _blob(result.rows)
    assert _money(B) not in blob
    assert _money(D) not in blob
    assert "Two tone add 12%" in blob
    assert "net 30" not in blob.casefold()
    assert "#VALUE!" not in blob
    assert "unfinished" not in blob.casefold()


def test_th_finished_source_and_cross_wood_cache(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    sheet = wb.create_sheet("Pricelist")
    sheet["A4"] = "Sample Swivel"
    sheet["A6"] = "2026 Wholesale Pricelist"
    sheet["A7"] = "Quality sample stools designed for comfort and built as a sample only."
    sheet["C8"] = "Sample Oak"
    sheet["C9"] = "Unfinished"
    sheet["D9"] = "Finished"
    sheet["E8"] = "Sample Walnut"
    sheet["E9"] = "Unfinished"
    sheet["F9"] = "Finished"
    sheet["A10"] = "TH-1"
    sheet["B10"] = "24 inch Counter"
    sheet["C10"] = float(B)
    sheet["D10"] = "=ROUNDUP((Y10*Markup!$A$1),0)"
    sheet["Y10"] = float(A)
    sheet["F10"] = "=ROUNDUP((AC10*Markup!$A$1),0)"
    sheet["AC10"] = "=ROUND(U10*1.17,0)"
    sheet["U10"] = float(D)
    sheet["A11"] = "TH-2"
    sheet["B11"] = "30 inch Bar"
    sheet["D11"] = "=ROUNDUP((Y11*Markup!$A$1),0)"
    sheet["Y11"] = float(E)
    sheet["F11"] = "=ROUNDUP((AC11*Markup!$A$1),0)"
    sheet["AC11"] = "=ROUND(U11*1.17,0)"
    sheet["U11"] = float(D)
    path = _save(wb, tmp_path / "THWC_2026_Pricelist_082726.xlsx")
    _plant_cached_number(path, "AC10", str(C))
    assert detect_basis(path, "TH Woodcraft") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-08-27"
    result = merge_builder_files([path], builder_name="TH Woodcraft", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    first = next(row for row in _wide(result.rows) if row.cells[0] == "TH-1")
    second = next(row for row in _wide(result.rows) if row.cells[0] == "TH-2")
    assert first.cells[2] == _money(A)
    assert first.cells[3] == _money(C)
    assert second.cells[2] == _money(E)
    assert second.cells[3] == ""
    assert _money(B) not in blob
    assert _money(D) not in blob
    assert "unfinished" not in blob.casefold()
    assert "Quality sample stools" in blob
    assert any(row.cells[0] == "Sample Swivel" for row in result.rows if row.kind == RowKind.SECTION)


def test_timberside_uses_stored_side_and_drops_dealer_notes(tmp_path):
    wb = Workbook()
    notes = wb.active
    notes.title = "Pricing Notes"
    notes["A1"] = "Elm add 30% on Red Oak"
    notes["A2"] = "Please Note: finished prices. For unfinished, deduct 8%."
    notes["A3"] = "Net 30 days from invoice date."
    notes["A4"] = "1% Discount if paid within 10 days of invoice date."
    page = wb.create_sheet("Page 4")
    page["A1"] = "Sample Consoles"
    page["I1"] = "Sample Oak"
    page["J1"] = "Sample Cherry"
    page["C2"] = "Wholesale Price"
    page["A3"] = "TV-1"
    page["B3"] = "Left sample console"
    page["C3"] = "=ROUND(I3*(MARKUP!$A$2),0)"
    page["G3"] = "RIGHT-1"
    page["H3"] = "Right side name that must not win"
    page["I3"] = float(A)
    page["J3"] = float(B)
    page["B4"] = "with sample doors"
    path = _save(wb, tmp_path / "TW_2026_Pricelist_0926.xlsx")
    assert detect_basis(path, "Timberside Woodworking") == "wholesale"
    result = merge_builder_files([path], builder_name="Timberside Woodworking", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "TV-1")
    assert row.cells[1] == "Left sample console, with sample doors"
    assert row.cells[2] == _money(A)
    assert row.cells[3] == _money(B)
    assert "Right side name" not in blob
    assert "RIGHT-1" not in blob
    assert "=ROUND" not in blob
    assert "Elm add 30% on Red Oak" in blob
    assert "unfinished" not in blob.casefold()
    assert "net 30" not in blob.casefold()
    assert "invoice" not in blob.casefold()
    assert "wholesale" not in blob.casefold()


def test_troy_publishes_the_stored_column_once(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["B2"] = 0
    master = wb.create_sheet("Master")
    master["A2"] = "HIDDEN-1"
    master["C2"] = float(G)
    master.sheet_state = "hidden"
    sheet = wb.create_sheet("Sheet1")
    sheet["A1"] = "Item #"
    sheet["B1"] = "Description"
    sheet["C1"] = "Price"
    sheet["E1"] = "Item #"
    sheet["F1"] = "Description"
    sheet["G1"] = "Price"
    sheet["A2"] = "TA-1"
    sheet["B2"] = "Longer sample description with a drawer"
    sheet["C2"] = "=G2+G2*Markup!$B$2"
    sheet["E2"] = "TA-1"
    sheet["F2"] = "Short"
    sheet["G2"] = float(A)
    sheet["E3"] = "TA-2"
    sheet["F3"] = "Sample buggies"
    sheet["G3"] = f"{H} each"
    path = _save(wb, tmp_path / "TA_2026_Pricelist_0226.xlsx")
    assert detect_basis(path, "Troy Acres") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-02-01"
    result = merge_builder_files([path], builder_name="Troy Acres", multiplier=2.7)
    assert result.warnings == []
    rows = [row for row in _wide(result.rows) if row.cells[0] == "TA-1"]
    assert len(rows) == 1
    assert rows[0].cells[1] == "Longer sample description with a drawer"
    assert rows[0].cells[2] == _money(A)
    text_row = next(row for row in _wide(result.rows) if row.cells[0] == "TA-2")
    assert text_row.cells[2] == f"{_money(H)} each"
    blob = _blob(result.rows)
    assert "HIDDEN-1" not in blob
    assert _money(G) not in blob
    assert "Sheet1" not in blob


def test_builders_are_registered_with_dates_and_multiplier():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name, when in DATES.items():
        entry = builders[name]
        assert entry["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert entry["updated"] == "2026-12-10"
        assert entry["price_list_date"] == when
        assert "multiplier" not in entry
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / entry["pdf"]).is_file()


def test_pack_literals_do_not_match_workbook_cells():
    """Decimal look-alikes in this file are not numeric cells, hidden sheets included."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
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


def test_pack_confirms_wholesale_and_row_counts():
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    for name, filenames in PACK_FILES.items():
        paths = [root / filename for filename in filenames]
        for path in paths:
            assert detect_basis(path, name) == "wholesale"
        assert infer_for_viztech_files(paths).isoformat() == DATES[name]
        result = merge_builder_files(paths, builder_name=name, multiplier=2.7)
        assert result.warnings == []
        sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
        if name == "SunRise Wood":
            assert sections[0] == "Bedroom Occasionals"
            assert "Price list" in sections
            assert section_title_from_path(paths[0]) == "Bedroom Occasionals"
        else:
            assert sections[0] == "Price list"
        for index, row in enumerate(result.rows[:-1]):
            nxt = result.rows[index + 1]
            if row.kind not in (RowKind.SUBHEAD, RowKind.PROSE):
                continue
            if nxt.kind != RowKind.WIDE or nxt.cells[:1] not in (["Item"], ["Length"]):
                continue
            previous = None
            for earlier in reversed(result.rows[:index]):
                if earlier.kind in (RowKind.SUBHEAD, RowKind.PROSE, RowKind.BLANK):
                    continue
                previous = earlier
                break
            assert previous is not None and previous.kind == RowKind.SECTION
        assert len(_wide(result.rows)) == PACK_ITEMS[name]
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows)
        assert not re.search(r"\$\d[\d,]*\.\d", blob)
        assert not re.search(
            r"\b(?:wholesale|dealers?|unfinished|markup|viztech|fax|portal)\b",
            blob,
            re.I,
        )
        assert not re.search(r"\bcosts?\b", blob, re.I)
        assert "finish shop" not in blob.casefold()
        assert "net 30" not in blob.casefold()
        from scripts.pdf_table_layout import _row_looks_like_header

        for row in result.rows:
            if row.kind != RowKind.WIDE or not row.cells:
                continue
            if row.cells[0] in {"Item", "Length"}:
                continue
            assert not _row_looks_like_header(row.cells), row.cells


def test_day_pdfs_have_no_em_or_en_dash():
    import pdfplumber

    for name in BUILDERS:
        path = REPO_ROOT / "sheets" / f"{slugify(name)}.pdf"
        assert path.is_file()
        with pdfplumber.open(path) as pdf:
            text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        assert "\u2014" not in text
        assert "\u2013" not in text
        assert not re.search(r"net\s+30", text, re.I)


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
            updated="2026-12-10",
            output_path=built,
            compact_first_page=False,
            **pdf_build_options(name),
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / f"{slugify(name)}.pdf")
