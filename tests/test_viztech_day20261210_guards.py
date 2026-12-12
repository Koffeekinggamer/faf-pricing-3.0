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
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "5c96041a8909381c886f4763c79f0b6ecc78085a98869368d25fb3eae6b4bf80"
IMPORT_VIZTECH_BATCH_SHA256 = "76deb490023b9caac810d2d03af425b2ac3c7cfe3ad59e74d1220a049f61f6f7"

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
    "SunRise Wood": 292,
    "Superior Woodcrafts": 1742,
    "TH Woodcraft": 44,
    "Timberside Woodworking": 276,
    "Troy Acres": 308,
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


def _header_before(rows, target) -> list[str]:
    header: list[str] = []
    for row in rows:
        if row is target:
            return header
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            header = list(row.cells)
    return header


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
    assert customer_text("Birch add 15% on Sample Oak", 2.7) == "Birch add 15% on Sample Oak"
    assert customer_text("zz unfinished 12% qq", 2.7) == ""
    assert customer_text("token net 45 token", 2.7) == ""
    assert customer_text("token net 45 days token", 2.7) == ""
    assert customer_text("#VALUE!", 2.7) == ""
    assert customer_text("PH: (555) 555-0100", 2.7) == ""
    assert customer_text("4400 W US 99", 2.7) == ""
    assert customer_text("zz finish shop zz $41", 2.7) == ""
    assert customer_text('Wine Cabinet 30" wide', 2.7) == 'Wine Cabinet, 30" wide'
    assert "unfinished" not in customer_text("Sample unfinished chest", 2.7).casefold()


def test_filename_dates_and_printed_dates(tmp_path):
    assert infer_for_viztech_files([Path("SRW_2026_Pricelist_0426.xlsx")]).isoformat() == "2026-04-01"
    assert infer_for_viztech_files([Path("THWC_2026_Pricelist_082726.xlsx")]).isoformat() == "2026-08-27"
    assert infer_for_viztech_files([Path("TW_2026_Pricelist_0926.xlsx")]).isoformat() == "2026-09-01"
    assert infer_for_viztech_files([Path("TA_2026_Pricelist_0226.xlsx")]).isoformat() == "2026-02-01"
    book = Workbook()
    book.active["A1"] = "qxstamp 3/2/2024 qx"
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
    sheet["A1"] = "Sample wholesale sheet"
    sheet["A5"] = "SAMPLE DINING GROUP"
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
    sheet["A9"] = "Sample Painted"
    sheet["E9"] = "ITEM SB-8"
    sheet["E10"] = "TINTED"
    sheet["M10"] = float(D)
    sheet["A11"] = "Sample Only"
    sheet["E11"] = "UNFINISHED"
    sheet["M11"] = float(E)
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
    painted = next(row for row in _wide(result.rows) if row.cells[0] == "SB-8")
    assert painted.cells[2] == _money(D)
    assert "SB-1" not in painted.cells[1]
    assert _money(E) not in blob
    assert "unfinished" not in blob.casefold()


def test_sunrise_bedroom_publishes_visible_columns_only(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    sheet = wb.create_sheet("Sample Occasionals")
    sheet["A1"] = "Sample Occasionals"
    sheet["C2"] = "WxDxH"
    sheet["E2"] = "Sample Oak"
    sheet["J2"] = "Unfinished"
    sheet["A3"] = 1001
    sheet["B3"] = "Sample Nightstand"
    sheet["C3"] = "21 x 17 x 29"
    sheet["E3"] = float(A)
    sheet["J3"] = float(F)
    sheet["K3"] = float(B)
    sheet.column_dimensions["K"].hidden = True
    sheet["B4"] = "Sample drawer open"
    path = _save(wb, tmp_path / "SRW_Bedroom_Occasionals.xlsx")
    assert detect_basis(path, "SunRise Wood") == "wholesale"
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "Sample Nightstand, Sample drawer open" in blob
    assert _money(A) in blob
    assert _money(B) not in blob
    assert _money(F) not in blob
    assert "unfinished" not in blob.casefold()
    assert "21 x 17 x 29" in blob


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
    sheet["A2"] = "Sample wholesale list"
    sheet["A10"] = "Two tone add 15%"
    sheet["A11"] = "token net 45 token"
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
    assert "Two tone add 15%" in blob
    assert "net 30" not in blob.casefold()
    assert "#VALUE!" not in blob
    assert "unfinished" not in blob.casefold()


def test_superior_tilde_between_options_is_a_slash(tmp_path):
    """A tilde in an option pair must not read as an estimate."""
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Price List"
    sheet["A2"] = "Sample wholesale list"
    sheet["A22"] = "ITEM #"
    sheet["B22"] = "DESCRIPTION"
    sheet["C22"] = "WOOD SPECIES"
    sheet["D22"] = "UNFINISHED"
    sheet["E22"] = "FINISHED"
    sheet["A23"] = "S-2"
    sheet["B23"] = f"-${H}~Sample+${E}"
    sheet["C23"] = "Sample Oak"
    sheet["E23"] = float(A)
    path = _save(wb, tmp_path / "SWC_tilde.xlsx")
    result = merge_builder_files([path], builder_name="Superior Woodcrafts", multiplier=2.7)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "S-2")
    assert "~" not in row.cells[1]
    assert row.cells[1] == f"-{_money(H)}/Sample+{_money(E)}"
    assert row.cells[3] == _money(A)


def test_th_finished_source_and_cross_wood_cache(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    sheet = wb.create_sheet("Pricelist")
    sheet["A4"] = "Sample Swivel"
    sheet["A6"] = "Sample sheet heading"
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
    sheet["D10"] = "=ROUNDUP((Y10*Markup!$B$1),0)"
    sheet["Y10"] = float(A)
    sheet["F10"] = "=ROUNDUP((AC10*Markup!$B$1),0)"
    sheet["AC10"] = "=ROUND(U10*1.17,0)"
    sheet["U10"] = float(D)
    sheet["A11"] = "TH-2"
    sheet["B11"] = "30 inch Bar"
    sheet["D11"] = "=ROUNDUP((Y11*Markup!$B$1),0)"
    sheet["Y11"] = float(E)
    sheet["F11"] = "=ROUNDUP((AC11*Markup!$B$1),0)"
    sheet["AC11"] = "=ROUND(U11*1.17,0)"
    sheet["U11"] = float(D)
    sheet["I14"] = "Sample Cedar"
    sheet["K14"] = "Sample Pine"
    sheet["J15"] = "Finished"
    sheet["L15"] = "Finished"
    sheet["A16"] = "TH-9"
    sheet["B16"] = "Sample band"
    sheet["J16"] = "=ROUNDUP((Y16*Markup!$B$1),0)"
    sheet["Y16"] = float(F)
    sheet["L16"] = "=ROUNDUP((AA16*Markup!$B$1),0)"
    sheet["AA16"] = float(G)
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
    later = next(row for row in _wide(result.rows) if row.cells[0] == "TH-9")
    assert later.cells[2] == _money(F)
    assert later.cells[3] == _money(G)
    header = _header_before(result.rows, later)
    assert header[2:] == ["Sample Cedar", "Sample Pine"]
    assert _money(B) not in blob
    assert _money(D) not in blob
    assert "unfinished" not in blob.casefold()
    assert "Quality sample stools" in blob
    assert any(row.cells[0] == "Sample Swivel" for row in result.rows if row.kind == RowKind.SECTION)


def test_timberside_uses_stored_side_and_drops_dealer_notes(tmp_path):
    wb = Workbook()
    notes = wb.active
    notes.title = "Pricing Notes"
    notes["A1"] = "Birch add 15% on Sample Oak"
    notes["A2"] = "zz unfinished 12% qq"
    notes["A3"] = "token net 45 days token"
    notes["A4"] = "zz discount days zz"
    notes["A5"] = "zz Lead Times zz"
    notes["A6"] = "qx confirm back to you qx"
    notes["A7"] = "zz Rush Orders zz"
    notes["A8"] = "qx let us know qx"
    notes["A9"] = "zz Cancellations zz"
    notes["A10"] = "qx defects must be reported qx"
    notes["A11"] = "Sample stain add 4%"
    notes["A12"] = "Sample slides add $2"
    page = wb.create_sheet("Page 4")
    page["A1"] = "Sample Consoles"
    page["C1"] = "Sample Oak"
    page["D1"] = "Sample Cherry"
    page["I1"] = "Hidden Oak Label"
    page["J1"] = "Hidden Cherry Label"
    page["C2"] = "Wholesale Price"
    page["A3"] = "TV-1"
    page["B3"] = "Left sample console"
    page["C3"] = "=ROUND(I3*(MARKUP!$B$2),0)"
    page["D3"] = "=ROUND(J3*(MARKUP!$B$2),0)"
    page["G3"] = "RIGHT-1"
    page["H3"] = "Right side name that must not win"
    page["I3"] = float(A)
    page["J3"] = float(B)
    page["B4"] = "with sample doors"
    page["A6"] = "Sample Desks"
    page["C6"] = "Sample Oak"
    page["D6"] = "Sample Cherry"
    page["I6"] = "Hidden Oak Label"
    page["J6"] = "Hidden Cherry Label"
    page["A7"] = "SD-1"
    page["B7"] = "Sample desk"
    page["C7"] = "=ROUND(I7*(MARKUP!$B$2),0)"
    page["D7"] = "=ROUND(J7*(MARKUP!$B$2),0)"
    page["I7"] = float(C)
    page["J7"] = float(D)
    page["K7"] = "4-9 Sample"
    page["A8"] = "ST-1"
    page["B8"] = "Sample stray host"
    page["C8"] = "=ROUND(I8*(MARKUP!$B$2),0)"
    page["I8"] = float(E)
    page["J8"] = float(H)
    path = _save(wb, tmp_path / "TW_2026_Pricelist_0926.xlsx")
    assert detect_basis(path, "Timberside Woodworking") == "wholesale"
    result = merge_builder_files([path], builder_name="Timberside Woodworking", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    row = next(item for item in _wide(result.rows) if item.cells[0] == "TV-1")
    assert row.cells[1] == "Left sample console, with sample doors"
    assert row.cells[2] == _money(A)
    assert row.cells[3] == _money(B)
    assert _header_before(result.rows, row)[2:] == ["Sample Oak", "Sample Cherry"]
    assert "Right side name" not in blob
    assert "RIGHT-1" not in blob
    assert "Hidden Oak Label" not in blob
    assert "Hidden Cherry Label" not in blob
    assert "=ROUND" not in blob
    assert "Birch add 15% on Sample Oak" in blob
    assert "Sample stain add 4%" in blob
    assert "Sample slides add $6" in blob
    for banned in (
        "lead times",
        "confirm back",
        "rush orders",
        "let us know",
        "cancellations",
        "defects must",
        "discount",
    ):
        assert banned not in blob.casefold()
    stray = next(item for item in _wide(result.rows) if item.cells[0] == "ST-1")
    assert stray.cells[2] == _money(E)
    assert stray.cells[3] == ""
    assert _money(H) not in blob
    desk = next(item for item in _wide(result.rows) if item.cells[0] == "SD-1")
    assert "4-9 Sample" in desk.cells[1]
    assert desk.cells[2] == _money(C)
    assert any(
        item.kind == RowKind.SECTION and item.cells[0] == "Sample Desks" for item in result.rows
    )
    assert "unfinished" not in blob.casefold()
    assert "net 45" not in blob.casefold()
    assert "invoice" not in blob.casefold()
    assert "wholesale" not in blob.casefold()


def test_timberside_wrapped_phrase_joins_without_a_stray_comma(tmp_path):
    wb = Workbook()
    page = wb.active
    page.title = "Page 4"
    page["A1"] = "Sample Desks"
    page["C1"] = "Sample Oak"
    page["D1"] = "Sample Maple"
    page["I1"] = "Hidden Oak Label"
    page["J1"] = "Hidden Maple Label"
    page["A2"] = "SD-9"
    page["B2"] = "Sample top"
    page["C2"] = "=ROUND(I2*(MARKUP!$B$2),0)"
    page["D2"] = "=ROUND(J2*(MARKUP!$B$2),0)"
    page["I2"] = float(A)
    page["J2"] = float(B)
    page["B3"] = "Seat height. Adjustable."
    page["B4"] = "length. Powder frame."
    page["A5"] = "Wholesale Price"
    path = _save(wb, tmp_path / "TW_2026_Pricelist_0926.xlsx")
    result = merge_builder_files([path], builder_name="Timberside Woodworking", multiplier=2.7)
    assert result.warnings == []
    row = next(item for item in _wide(result.rows) if item.cells[0] == "SD-9")
    assert row.cells[1] == "Sample top, Seat height. Adjustable length. Powder frame"
    assert row.cells[2:] == [_money(A), _money(B)]
    assert "Adjustable.," not in row.cells[1]
    assert _header_before(result.rows, row)[2:] == ["Sample Oak", "Sample Maple"]
    assert "Hidden Oak Label" not in _blob(result.rows)


def test_sunrise_blank_item_line_does_not_borrow_the_previous_code(tmp_path):
    wb = Workbook()
    sheet = wb.active
    sheet.title = "Wholesale Price"
    sheet["A1"] = "Sample wholesale sheet"
    sheet["A5"] = "SAMPLE TOYS"
    sheet["A6"] = "Sample Pugs"
    sheet["E6"] = "ITEM ZX-1"
    sheet["M6"] = "Sample Oak"
    sheet["E7"] = "sample pcs"
    sheet["M7"] = float(A)
    sheet["A8"] = "Sample Bank"
    sheet["E8"] = "ITEM #"
    sheet["M8"] = "Sample Oak"
    sheet["E9"] = "ZX-DOG"
    sheet["M9"] = float(B)
    sheet["E10"] = "ZX-CAT"
    sheet["M10"] = float(C)
    path = _save(wb, tmp_path / "SRW_2026_Pricelist_0426.xlsx")
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert result.warnings == []
    pugs = next(row for row in _wide(result.rows) if row.cells[0] == "ZX-1")
    assert "Sample Pugs" in pugs.cells[1]
    assert pugs.cells[2] == _money(A)
    banks = [row for row in _wide(result.rows) if "Sample Bank" in row.cells[1]]
    assert [row.cells[0] for row in banks] == ["ZX-DOG", "ZX-CAT"]
    assert [row.cells[2] for row in banks] == [_money(B), _money(C)]
    assert all("ZX-DOG" not in row.cells[1] and "ZX-CAT" not in row.cells[1] for row in banks)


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
    sheet["C2"] = "=G2+G2*Markup!$B$3"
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


def test_sunrise_bedroom_blanks_only_the_typo_column(tmp_path):
    from scripts.viztech_day20261210 import _SUNRISE_QSWO_TYPOS, _letters

    codes = sorted({code for _sheet, code in _SUNRISE_QSWO_TYPOS})
    kept = "4401"
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["A1"] = 1
    typo = wb.create_sheet("U-Design")
    plain = wb.create_sheet("Plain Sample")
    for sheet in (typo, plain):
        sheet["D2"] = "Sample Oak"
        sheet["E2"] = "Sample Cherry"
        sheet["G2"] = "Q S W O"
    for sheet, oak, cherry, qswo in (
        (typo, A, B, C),
        (plain, D, E, F),
    ):
        for offset, code in enumerate(codes):
            row = 3 + offset
            sheet.cell(row, 1, int(code))
            sheet.cell(row, 2, "Sample chest")
            sheet.cell(row, 4, float(oak))
            sheet.cell(row, 5, float(cherry))
            sheet.cell(row, 7, float(qswo))
    typo.cell(5, 1, int(kept))
    typo.cell(5, 2, "Sample stand")
    typo.cell(5, 4, float(G))
    typo.cell(5, 7, float(H))
    path = _save(wb, tmp_path / "SRW_Bedroom_Occasionals.xlsx")
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert result.warnings == []
    header: list[str] = []
    section = ""
    seen: dict[tuple[str, str], tuple[list[str], list[str]]] = {}
    for row in result.rows:
        if row.kind == RowKind.SECTION:
            section = row.cells[0]
            continue
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            header = list(row.cells)
            continue
        if row.kind != RowKind.WIDE or not row.cells:
            continue
        seen[_letters(section), row.cells[0]] = (list(header), list(row.cells))

    def _qswo(sheet_key: str, code: str) -> tuple[list[str], int]:
        labels, cells = seen[sheet_key, code]
        index = next(i for i, label in enumerate(labels) if _letters(label) == "qswo")
        return cells, index

    for code in codes:
        typo_row, typo_at = _qswo("udesign", code)
        assert typo_row[typo_at] == ""
        assert any(cell.startswith("$") for cell in typo_row[2:typo_at])
        plain_row, plain_at = _qswo("plainsample", code)
        assert plain_row[plain_at] == _money(F)
    kept_row, kept_at = _qswo("udesign", kept)
    assert kept_row[kept_at] == _money(H)


def test_troy_visible_code_drops_discontinued_and_keeps_text_prices(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["B2"] = 0
    sheet = wb.create_sheet("Sheet1")
    for col, label in enumerate(("Item #", "Description", "Price"), start=1):
        sheet.cell(1, col, label)
        sheet.cell(1, col + 4, label)
    sheet.column_dimensions["E"].hidden = True
    sheet.column_dimensions["F"].hidden = True
    sheet.column_dimensions["G"].hidden = True
    sheet["A2"] = "TA-VIS"
    sheet["B2"] = "Sample rack (Not in Catalog) 1 way is wide"
    sheet["C2"] = "=G2+G2*Markup!$B$3"
    sheet["E2"] = "TA-HID"
    sheet["F2"] = "Short hidden"
    sheet["G2"] = float(A)
    sheet["A3"] = "TA-DROP"
    sheet["B3"] = "Sample piece DISCONTINUED"
    sheet["C3"] = "=G3+G3*Markup!$B$3"
    sheet["E3"] = "TA-OLD"
    sheet["G3"] = float(B)
    sheet["A4"] = "TA-BELL"
    sheet["B4"] = f"Sample bells ${H} or ${F}"
    sheet["G4"] = 0
    sheet["E4"] = "TA-BELL"
    sheet["A5"] = "TA-ROAD"
    sheet["B5"] = "100 N Sample Road"
    sheet["C5"] = "=G5+G5*Markup!$B$3"
    sheet["G5"] = float(C)
    path = _save(wb, tmp_path / "TA_2026_Pricelist_0226.xlsx")
    result = merge_builder_files([path], builder_name="Troy Acres", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    visible = next(row for row in _wide(result.rows) if row.cells[0] == "TA-VIS")
    assert visible.cells[2] == _money(A)
    assert "1 way" in visible.cells[1]
    assert "catalog" not in visible.cells[1].casefold()
    assert "TA-HID" not in blob
    assert "TA-DROP" not in blob
    assert "TA-OLD" not in blob
    assert "discontinued" not in blob.casefold()
    bell = next(row for row in _wide(result.rows) if row.cells[0] == "TA-BELL")
    assert bell.cells[2] == ""
    assert _money(H) in bell.cells[1]
    assert _money(F) in bell.cells[1]
    assert "100 N Sample Road" not in blob
    assert _money(B) not in blob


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


def _pack_or_skip() -> Path:
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    return root


def _source_item_hits(root: Path, codes: set[str]) -> dict[str, int]:
    """Rows whose item cell is this code. A repeated code in the source is real."""
    from scripts.viztech_day20261210 import _code_text

    wanted = {code.strip() for code in codes if code.strip()}
    counts = {code: 0 for code in wanted}
    lead = re.compile(r"^item\s*#?\s*(\S+)", re.I)

    def take(value: object, seen: set[str]) -> None:
        if value is None or isinstance(value, bool):
            return
        token = ""
        if isinstance(value, str):
            matched = lead.match(value.strip())
            if matched:
                token = matched.group(1).strip()
            elif value.strip() in wanted:
                token = value.strip()
        else:
            token = _code_text(value)
        if token in wanted and token not in seen:
            counts[token] += 1
            seen.add(token)

    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        if path.suffix.lower() == ".xls":
            import xlrd

            book = xlrd.open_workbook(str(path))
            for index in range(book.nsheets):
                sheet = book.sheet_by_index(index)
                for r in range(sheet.nrows):
                    seen: set[str] = set()
                    for c in range(sheet.ncols):
                        take(sheet.cell_value(r, c), seen)
            continue
        import openpyxl

        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                for row in book[name].iter_rows(values_only=True):
                    seen = set()
                    for value in row:
                        take(value, seen)
        finally:
            book.close()
    return counts


def test_pack_code_and_description_share_one_price():
    """One code cannot carry two prices, or a description the source never gave it."""
    root = _pack_or_skip()
    for name, filenames in PACK_FILES.items():
        result = merge_builder_files(
            [root / filename for filename in filenames],
            builder_name=name,
            multiplier=2.7,
        )
        section = ""
        seen: dict[tuple[str, str, str], set[tuple[str, ...]]] = {}
        described: dict[tuple[str, str], set[str]] = {}
        for row in result.rows:
            if row.kind == RowKind.SECTION:
                section = row.cells[0]
                continue
            if row.kind != RowKind.WIDE or not row.cells or row.cells[0] in {"Item", "Length"}:
                continue
            code = row.cells[0].strip()
            if not code:
                continue
            desc = row.cells[1].strip().casefold()
            seen.setdefault((section, code, desc), set()).add(tuple(row.cells[2:]))
            described.setdefault((section, code), set()).add(desc)
        assert [key for key, prices in seen.items() if len(prices) > 1] == []
        multi = {key: descs for key, descs in described.items() if len(descs) > 1}
        hits = _source_item_hits(root, {code for _section, code in multi})
        borrowed = [
            (section, code, sorted(descs))
            for (section, code), descs in sorted(multi.items())
            if len(descs) > hits.get(code, 0)
        ]
        assert borrowed == []


def test_pack_sunrise_skips_unfinished_source_rows():
    root = _pack_or_skip()
    import openpyxl

    from scripts.viztech_day20261210 import _letters, _positive

    path = root / PACK_FILES["SunRise Wood"][1]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        sheet = book["Wholesale Price"]
        finished = unfinished = 0
        for row in sheet.iter_rows(values_only=True):
            priced = any(_positive(row[col]) for col in (12, 13, 14) if col < len(row))
            if not priced:
                continue
            side = row[4] if len(row) > 4 else ""
            if _letters(side) == "unfinished":
                unfinished += 1
            else:
                finished += 1
    finally:
        book.close()
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    assert unfinished > 0
    assert len(_wide(result.rows)) == finished
    assert "unfinished" not in _blob(result.rows).casefold()


def test_pack_sunrise_bedroom_typo_column_stays_blank():
    root = _pack_or_skip()
    import xlrd

    from scripts.viztech_day20261210 import _SUNRISE_QSWO_TYPOS, _letters, _positive, _wood_label

    path = root / PACK_FILES["SunRise Wood"][0]
    book = xlrd.open_workbook(str(path), formatting_info=True)
    source_priced: dict[tuple[str, str], bool] = {}
    for index in range(book.nsheets):
        sheet = book.sheet_by_index(index)
        sheet_key = _letters(sheet.name)
        stacks: dict[int, list[str]] = {}
        header = True
        for r in range(sheet.nrows):
            item = sheet.cell_value(r, 0)
            if header and _positive(item):
                header = False
            if header:
                for c in range(sheet.ncols):
                    text = str(sheet.cell_value(r, c) or "").strip()
                    if text:
                        stacks.setdefault(c, []).append(text)
                continue
            if not _positive(item):
                continue
            code = str(int(item)) if float(item) == int(item) else str(item)
            for col, parts in stacks.items():
                label = _wood_label(", ".join(parts))
                if _letters(label) != "qswo":
                    continue
                source_priced[(sheet_key, code)] = _positive(sheet.cell_value(r, col))
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    header: list[str] = []
    section = ""
    published: dict[tuple[str, str], tuple[list[str], list[str]]] = {}
    sheet_keys = sorted({key for key, _code in source_priced}, key=len, reverse=True)
    for row in result.rows:
        if row.kind == RowKind.SECTION:
            section = row.cells[0]
            continue
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            header = list(row.cells)
            continue
        if row.kind != RowKind.WIDE or not row.cells or not row.cells[0]:
            continue
        token = _letters(section)
        sheet_key = next((key for key in sheet_keys if token.startswith(key)), "")
        if sheet_key:
            published[(sheet_key, row.cells[0])] = (list(header), list(row.cells))
    checked = 0
    for sheet_key, code in _SUNRISE_QSWO_TYPOS:
        labels, cells = published[(sheet_key, code)]
        column = next(i for i, label in enumerate(labels) if _letters(label) == "qswo")
        assert source_priced[(sheet_key, code)]
        assert cells[column] == ""
        assert any(cell.startswith("$") for cell in cells[2:column] + cells[column + 1 :])
        checked += 1
    for (sheet_key, code), priced in source_priced.items():
        if (sheet_key, code) in _SUNRISE_QSWO_TYPOS or not priced:
            continue
        if (sheet_key, code) not in published:
            continue
        labels, cells = published[(sheet_key, code)]
        column = next(i for i, label in enumerate(labels) if _letters(label) == "qswo")
        assert cells[column]
        checked += 1
        break
    assert checked >= len(_SUNRISE_QSWO_TYPOS) + 1


def test_pack_th_prices_follow_source_headers():
    root = _pack_or_skip()
    import openpyxl

    from scripts.viztech_day20261210 import (
        _ROUNDUP_SRC_RE,
        _code_text,
        _col_index,
        _decimal,
        _is_item_header,
        _letters,
        _positive,
        _wood_label,
    )

    path = root / PACK_FILES["TH Woodcraft"][0]
    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    try:
        sheet_f = formulas["Pricelist"]
        sheet_v = values[sheet_f.title]

        def _amount(row: int, col: int):
            formula = sheet_f.cell(row, col).value
            if isinstance(formula, str) and formula.startswith("="):
                match = _ROUNDUP_SRC_RE.match(formula.replace(" ", ""))
                if not match or int(match.group(2)) != row:
                    return None
                source_col = _col_index(match.group(1)) + 1
                cached = sheet_v.cell(row, source_col).value
                raw = sheet_f.cell(row, source_col).value
                source = cached if _positive(cached) else raw
                if isinstance(source, str) and source.startswith("="):
                    return None
                return _decimal(source) if _positive(source) else None
            return _decimal(formula) if _positive(formula) else None

        expected = []
        bands: list[list[str]] = []
        finished_cols: list[int] = []
        labels: list[str] = []
        for row in range(1, (sheet_f.max_row or 1) + 1):
            flag = [
                col
                for col in range(1, (sheet_f.max_column or 1) + 1)
                if _letters(sheet_f.cell(row, col).value) == "finished"
            ]
            if flag:
                finished_cols = flag
                labels = []
                for col in finished_cols:
                    label = ""
                    for look in range(col, 0, -1):
                        label = _wood_label(sheet_f.cell(row - 1, look).value)
                        if label:
                            break
                    labels.append(label or "Price")
                bands.append(list(labels))
                continue
            prices = [_amount(row, col) for col in finished_cols]
            if not any(amount is not None for amount in prices):
                continue
            item = _code_text(sheet_f.cell(row, 1).value)
            if not item or _is_item_header(item):
                continue
            expected.append(
                (
                    list(labels),
                    item,
                    customer_text(_code_text(sheet_f.cell(row, 2).value), 2.7),
                    ["" if amount is None else _money(amount) for amount in prices],
                )
            )
    finally:
        formulas.close()
        values.close()
    short = next(index for index, band in enumerate(bands) if len(band) < len(bands[0]))
    assert any(band[-1] != bands[0][-1] for band in bands[short + 1 :])
    result = merge_builder_files([path], builder_name="TH Woodcraft", multiplier=2.7)
    parsed = []
    header: list[str] = []
    for row in result.rows:
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
            header = list(row.cells)
            continue
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] not in {"Item", "Length"}:
            parsed.append((list(header[2:]), row.cells[0], row.cells[1], list(row.cells[2:])))
    assert parsed == expected


def test_pack_timberside_ignores_hidden_twin_strays():
    root = _pack_or_skip()
    import openpyxl

    from scripts.viztech_day20261210 import (
        _as_text,
        _blank_cell,
        _clean_heading,
        _decimal,
        _positive,
        _timber_labels,
        _timber_section_row,
    )

    path = root / PACK_FILES["Timberside Woodworking"][0]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    strays = []
    banners = []
    try:
        for name in book.sheetnames:
            if not name.casefold().startswith("page"):
                continue
            rows = [list(row) for row in book[name].iter_rows(values_only=True)]
            for row in rows[1:]:
                if _timber_section_row(row):
                    banners.append(customer_text(_as_text(row[0]), 1.0) or _clean_heading(_as_text(row[0])))
                for col in range(8, 12):
                    visible = row[col - 6] if col - 6 < len(row) else None
                    value = row[col] if col < len(row) else None
                    if _blank_cell(visible) and _positive(value) and not isinstance(value, str):
                        strays.append((_as_text(row[1] if len(row) > 1 else ""), _decimal(value)))
    finally:
        book.close()
    assert len(strays) == 1
    assert len(banners) >= 4
    result = merge_builder_files([path], builder_name="Timberside Woodworking", multiplier=2.7)
    shown = customer_text(strays[0][0], 2.7)
    assert shown
    assert not any(row.cells[1].strip() == shown for row in _wide(result.rows))
    retail = _money(strays[0][1])
    assert not any(
        [cell for cell in row.cells[2:] if cell] == [retail] and shown in row.cells[1]
        for row in _wide(result.rows)
    )
    sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    for title in banners:
        assert title in sections
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        notes = []
        for name in book.sheetnames:
            if not name.casefold().startswith("page"):
                continue
            rows = [list(row) for row in book[name].iter_rows(values_only=True)]
            active = 0
            for row in rows[1:]:
                if _timber_section_row(row):
                    active = len([label for label in _timber_labels(row) if label and label != "Price"])
                    continue
                if active != 2:
                    continue
                for col in range(8 + active, 12):
                    for source in (col, col - 6):
                        value = row[source] if source < len(row) else None
                        if isinstance(value, str) and any(ch.isdigit() for ch in value):
                            text = customer_text(value, 2.7)
                            if text:
                                notes.append(text)
    finally:
        book.close()
    assert notes
    descriptions = [row.cells[1] for row in _wide(result.rows)]
    assert all(any(note in desc for desc in descriptions) for note in notes)


def test_pack_timberside_headers_use_visible_columns():
    """Wood headers are the visible C:F labels, including where the hidden copy differs."""
    root = _pack_or_skip()
    import openpyxl

    from scripts.viztech_day20261210 import _positive, _wood_label

    def woods(row: list, start: int) -> tuple[str, ...]:
        labels: list[str] = []
        for col in range(start, start + 4):
            value = row[col] if col < len(row) else None
            labels.append(_wood_label(value) or "")
        while labels and not labels[-1]:
            labels.pop()
        if not any(labels):
            return tuple()
        return tuple(label or "Price" for label in labels)

    def visible_header(row: list) -> bool:
        found = 0
        for col in range(2, 6):
            value = row[col] if col < len(row) else None
            if isinstance(value, str) and value.startswith("="):
                return False
            if _positive(value) and not isinstance(value, str):
                return False
            if _wood_label(value):
                found += 1
        return found >= 2

    path = root / PACK_FILES["Timberside Woodworking"][0]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    visible: set[tuple[str, ...]] = set()
    twins: set[tuple[str, ...]] = set()
    try:
        for name in book.sheetnames:
            if not name.casefold().startswith("page"):
                continue
            for raw in book[name].iter_rows(values_only=True):
                row = list(raw)
                if not visible_header(row):
                    continue
                shown = woods(row, 2)
                hidden = woods(row, 8)
                if shown:
                    visible.add(shown)
                if hidden:
                    twins.add(hidden)
    finally:
        book.close()
    result = merge_builder_files([path], builder_name="Timberside Woodworking", multiplier=2.7)
    published = {
        tuple(row.cells[2:])
        for row in result.rows
        if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]
    }
    assert visible
    assert published == visible
    assert twins - visible
    assert not (published & (twins - visible))


def test_pack_sunrise_blank_item_keeps_its_own_code():
    """An empty ITEM # line does not keep the code of the item above it."""
    root = _pack_or_skip()
    import openpyxl

    from scripts.viztech_day20261210 import _ITEM_LEAD_RE, _as_text, _flat, _positive

    path = root / PACK_FILES["SunRise Wood"][1]
    book = openpyxl.load_workbook(path, data_only=False, read_only=True)
    try:
        rows = [list(row) for row in book["Wholesale Price"].iter_rows(values_only=True)]
    finally:
        book.close()
    groups = []
    previous = ""
    pending = None
    for row in rows:
        side = _as_text(row[4] if len(row) > 4 else "")
        title = _as_text(row[0] if row else "")
        lead = _ITEM_LEAD_RE.match(_flat(side))
        priced = _positive(row[12] if len(row) > 12 else None)
        if lead and not priced:
            code = lead.group(1).strip()
            if code:
                previous = code
                pending = None
            else:
                pending = {"name": title, "borrowed": previous, "codes": []}
                groups.append(pending)
            continue
        if pending is not None and priced:
            token = _flat(side)
            if token and " " not in token and lead is None:
                pending["codes"].append(token)
            else:
                pending = None
    assert groups
    assert all(group["codes"] and group["borrowed"] and group["name"] for group in groups)
    result = merge_builder_files([path], builder_name="SunRise Wood", multiplier=2.7)
    wide = _wide(result.rows)
    for group in groups:
        matched = [row for row in wide if group["name"].casefold() in row.cells[1].casefold()]
        assert [row.cells[0] for row in matched] == group["codes"]
        assert all(row.cells[0] != group["borrowed"] for row in matched)


def test_pack_timberside_notes_keep_price_lines_only():
    root = _pack_or_skip()
    result = merge_builder_files(
        [root / PACK_FILES["Timberside Woodworking"][0]],
        builder_name="Timberside Woodworking",
        multiplier=2.7,
    )
    blob = _blob(result.rows)
    for banned in (
        "lead times",
        "confirm back to you",
        "rush orders",
        "let us know",
        "cancellations",
        "defects must be reported",
    ):
        assert banned not in blob.casefold()
    assert "undermount slides" in blob.casefold()
    assert "2-tone stain" in blob.casefold()
    school = [row for row in _wide(result.rows) if "Adjustable length." in row.cells[1]]
    assert len(school) == 1
    assert "Adjustable.," not in school[0].cells[1]


def test_pack_troy_visible_code_and_dropped_rows():
    root = _pack_or_skip()
    import openpyxl

    from scripts.dealer_terms import STREET_LINE_RE
    from scripts.viztech_day20261210 import (
        _CATALOG_NOTE_RE,
        _DISCONTINUED_RE,
        _as_text,
        _code_text,
        _is_desc_header,
        _letters,
        _positive,
        _priced_cell,
        _real_street,
    )

    path = root / PACK_FILES["Troy Acres"][0]
    book = openpyxl.load_workbook(path, data_only=False)
    expected = []
    dropped = []
    text_prices = []
    way_rows = []
    try:
        for name in book.sheetnames:
            ws = book[name]
            if ws.sheet_state != "visible" or name.casefold() in {"markup", "cover", "master"}:
                continue
            rows = list(ws.iter_rows(values_only=True))
            header_at = None
            for index, row in enumerate(rows[:8]):
                labels = [_letters(cell) for cell in row]
                if labels.count("item") >= 1 and "price" in labels:
                    header_at = index
                    break
            if header_at is None:
                continue
            groups: list[dict] = []
            current: dict = {}
            for col, cell in enumerate(rows[header_at]):
                token = _letters(cell)
                if token.startswith("item"):
                    current = {"item": col}
                elif _is_desc_header(cell) and "item" in current:
                    current["desc"] = col
                elif token == "price" and "item" in current:
                    current["price"] = col
                    groups.append(current)
                    current = {}
            stored = []
            facing = []
            for group in groups:
                numbers = formulas = 0
                for row in rows[header_at + 1 : header_at + 12]:
                    value = row[group["price"]] if group["price"] < len(row) else None
                    if isinstance(value, str) and value.startswith("="):
                        formulas += 1
                    elif _positive(value):
                        numbers += 1
                if numbers >= formulas:
                    stored.append(group)
                if formulas > numbers:
                    facing.append(group)
            if not facing or not stored:
                continue
            visible = facing[0]
            hidden = stored[0]
            for row in rows[header_at + 1 :]:
                amount = row[hidden["price"]] if hidden["price"] < len(row) else None
                vis_item = _code_text(row[visible["item"]] if visible["item"] < len(row) else "")
                hid_item = _code_text(row[hidden["item"]] if hidden["item"] < len(row) else "")
                vis_desc = _as_text(row[visible["desc"]] if visible.get("desc", 99) < len(row) else "")
                hid_desc = _as_text(row[hidden.get("desc", hidden["item"])] if hidden.get("desc", 99) < len(row) else "")
                if _DISCONTINUED_RE.search(" ".join((vis_item, hid_item, vis_desc, hid_desc))):
                    dropped.append(customer_text(vis_desc, 2.7))
                    continue
                cleaned = re.sub(r"\s{2,}", " ", _CATALOG_NOTE_RE.sub(" ", vis_desc)).strip(" ,;")
                shown = customer_text(cleaned, 2.7)
                if _positive(amount) and not isinstance(amount, str) and vis_item != hid_item:
                    expected.append((vis_item, hid_item, shown, _money(_decimal_of(amount))))
                if vis_item and not _positive(amount) and _priced_cell(shown):
                    text_prices.append((vis_item, shown))
                if vis_desc and STREET_LINE_RE.search(vis_desc) and not _real_street(vis_desc) and _positive(amount):
                    way_rows.append((vis_item, shown))
    finally:
        book.close()
    assert expected
    assert dropped
    assert text_prices
    assert way_rows
    result = merge_builder_files([path], builder_name="Troy Acres", multiplier=2.7)
    blob = _blob(result.rows)
    assert _DISCONTINUED_RE.search(blob) is None
    assert _CATALOG_NOTE_RE.search(blob) is None
    wide = _wide(result.rows)
    for vis, hid, shown, price in expected:
        assert any(row.cells[0] == vis and row.cells[1] == shown and row.cells[2] == price for row in wide)
        assert not any(row.cells[0] == hid and row.cells[1] == shown and row.cells[2] == price for row in wide)
    for item, shown in text_prices:
        match = next(row for row in wide if row.cells[0] == item and row.cells[1] == shown)
        assert match.cells[2] == ""
    for item, shown in way_rows:
        assert shown
        assert any(row.cells[0] == item and row.cells[1] == shown for row in wide)
    for shown in dropped:
        if shown:
            assert not any(row.cells[1] == shown for row in wide)


def _decimal_of(value):
    from decimal import Decimal

    from scripts.viztech_day20261210 import _decimal

    if isinstance(value, Decimal):
        return value
    return _decimal(value)


def test_pack_dropped_note_cells_stay_out_of_the_book():
    root = _pack_or_skip()
    import openpyxl

    dropped: dict[str, str] = {}

    def _consider(value: object) -> None:
        if not isinstance(value, str):
            return
        text = value.strip()
        if len(text) < 28 or text.startswith("="):
            return
        if customer_text(text, 2.7):
            return
        dropped[hashlib.sha256(text.encode()).hexdigest()] = text

    for path in list(root.glob("*.xlsx")) + list(root.glob("*.xls")):
        if path.suffix.lower() == ".xls":
            import xlrd

            book = xlrd.open_workbook(str(path))
            for index in range(book.nsheets):
                sheet = book.sheet_by_index(index)
                for r in range(sheet.nrows):
                    for c in range(sheet.ncols):
                        _consider(sheet.cell_value(r, c))
            continue
        book = openpyxl.load_workbook(path, data_only=False, read_only=True)
        try:
            for name in book.sheetnames:
                for row in book[name].iter_rows(values_only=True):
                    for value in row:
                        _consider(value)
        finally:
            book.close()
    assert dropped
    for name, filenames in PACK_FILES.items():
        result = merge_builder_files(
            [root / filename for filename in filenames],
            builder_name=name,
            multiplier=2.7,
        )
        blob = _blob(result.rows)
        for digest, text in dropped.items():
            assert len(digest) == 64
            assert text not in blob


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
