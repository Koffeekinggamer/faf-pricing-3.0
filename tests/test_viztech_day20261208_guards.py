"""Guards for Viztech day20261208 extraction.

Sample costs are made-up look-alikes. They are not cells from the Siesta
Outdoors, Signature Designs, Signature Woodworks, Southedge Furniture, or
Spotts Road Woodworks LLC workbooks (hidden sheets included). Retail
expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders, slugify
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261208 import (
    DAY20261208_PROFILE_BUILDERS,
    _southedge_price_group_label,
    _stored_amount,
    customer_text,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned again for the day20261208 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "fc080a374b8ff80192a5cd4d33f056e53ab1f7e5c06c5e997361c9d3efe94e67"
IMPORT_VIZTECH_BATCH_SHA256 = "8b2448ddb2e42d2d17a43862e468d6c75c895b79b6e938327ffb81e88cc7b490"

# Look-alike amounts. None of these are vendor cells.
A = Decimal("47.13")
B = Decimal("19.87")
C = Decimal("28.41")
D = Decimal("62.09")
E = Decimal("8.73")
F = Decimal("13.57")
G = Decimal("31.19")
H = Decimal("54.83")
I = Decimal("6.29")
J = Decimal("4.67")
P = Decimal("3.53")
Q = Decimal("9.41")
R = Decimal("11.83")
S = Decimal("36.71")
T = Decimal("73.11")
U = Decimal("17.93")
V = Decimal("1.37")
W = Decimal("0.23")
X = Decimal("1.13")

BUILDERS = (
    "Siesta Outdoors",
    "Signature Designs",
    "Signature Woodworks",
    "Southedge Furniture",
    "Spotts Road Woodworks LLC",
)
DATES = {
    "Siesta Outdoors": "2026-11-01",
    "Signature Designs": "2025-10-01",
    "Signature Woodworks": None,
    "Southedge Furniture": "2026-03-01",
    "Spotts Road Woodworks LLC": "2026-02-01",
}
PACK_FILES = {
    "Siesta Outdoors": "siesta-outdoors__SO_2026_Pricelist_1126.xlsx",
    "Signature Designs": "signature-designs__SD_2025_Pricelist_1025.xlsx",
    "Signature Woodworks": "signature-woodworks__Signature-Woodworks-2026-Pricelist.xls",
    "Southedge Furniture": "southedge-furniture__SEF_2026_Pricelist_0326.xls",
    "Spotts Road Woodworks LLC": "spotts-road-woodworks-llc__SRWW_2026_Pricelist_0226.xlsx",
}
PACK_ITEMS = {
    "Siesta Outdoors": 99,
    "Signature Designs": 22,
    "Signature Woodworks": 91,
    "Southedge Furniture": 100 + 3,
    "Spotts Road Woodworks LLC": 41,
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _money(amount: Decimal, multiplier: float = 2.7) -> str:
    return f"${retail_from_amount(amount, multiplier):,}"


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells and row.cells[0] != "Item"]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _headers(rows):
    return [row.cells for row in rows if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Item"]


def _day_pack_dir() -> Path | None:
    for folder in (
        Path("/tmp/day20261208/day20261208"),
        Path("/tmp/viztech-day20261208/day20261208"),
    ):
        if (folder / "manifest.tsv").is_file():
            return folder
    return None


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261208_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert not is_day_pack_builder("Premier Woodcraft")
    assert normalize_builder_name("Sample\u2019s") == "Sample's"


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(A, 2.7) == int((A * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
    product = A * Decimal("2.7")
    assert product != product.to_integral_value()
    combined = retail_from_amount(A + P, 2.7)
    split = retail_from_amount(A, 2.7) + retail_from_amount(P, 2.7)
    assert combined != split


def test_formula_cache_is_not_evaluated():
    assert _stored_amount(D, "=E3*1.37") == D
    assert _stored_amount(None, "=E3*1.37") is None


def test_customer_text_strips_dealer_language():
    assert customer_text("Deduct $4.67 for no drawer", 2.7) == f"Deduct {_money(J)} for no drawer"
    assert customer_text("3% upcharge for mixed colors", 2.7) == "3% upcharge for mixed colors"
    assert customer_text("PH: (555) 555-0100", 2.7) == ""
    assert customer_text("9000 Sample Road, Sampletown", 2.7) == ""
    assert customer_text("2024 Wholesale Price List", 2.7) == ""
    assert customer_text("(sample figures without notice.)", 2.7) == ""
    assert customer_text("viztech portal password", 2.7) == ""


def test_filename_dates_ignore_a_bare_year():
    assert infer_for_viztech_files([Path("SO_2026_Pricelist_1126.xlsx")]).isoformat() == "2026-11-01"
    assert infer_for_viztech_files([Path("SD_2025_Pricelist_1025.xlsx")]).isoformat() == "2025-10-01"
    assert infer_for_viztech_files([Path("SEF_2026_Pricelist_0326.xls")]).isoformat() == "2026-03-01"
    assert infer_for_viztech_files([Path("SRWW_2026_Pricelist_0226.xlsx")]).isoformat() == "2026-02-01"
    assert infer_for_viztech_files([Path("Signature-Woodworks-2026-Pricelist.xls")]) is None
    assert infer_for_viztech_files([Path("sample_101926.xlsx")]).isoformat() == "2026-10-19"


def test_siesta_publishes_the_source_pane(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "2024 Price List"
    ws["A1"] = "2024 Wholesale Pricelist"
    ws["A2"] = "2028 PRICE LIST"
    ws["A3"] = datetime(2024, 3, 3)
    ws["A4"] = "PH: (555) 555-0100"
    ws["A8"] = "SKU"
    ws["B8"] = "Desc"
    ws["C8"] = "Base Color"
    ws["H8"] = "SKU"
    ws["I8"] = "Desc"
    ws["J8"] = "Base Color"
    ws["K8"] = "Group Shade"
    ws["L8"] = "Select Shade"
    ws["M8"] = "Size"
    ws["N8"] = "Folds Flat"
    ws["A9"] = "Q-7"
    ws["C9"] = float(H)
    ws["H9"] = "Q-7"
    ws["I9"] = "Sample Chair"
    ws["J9"] = float(A)
    ws["K9"] = float(B)
    ws["L9"] = float(C)
    ws["M9"] = "20 x 20"
    ws["N9"] = "closes to"
    ws["A12"] = "SAMPLE COLOR GROUP"
    ws["B12"] = "12% extra"
    markup = wb.create_sheet("Factors")
    markup["D10"] = float(X)
    path = tmp_path / "siesta-outdoors__SO_2026_Pricelist_1126.xlsx"
    wb.save(path)

    assert detect_basis(path, "Siesta Outdoors") == "wholesale"
    assert infer_for_viztech_files([path]).isoformat() == "2026-11-01"
    result = merge_builder_files([path], builder_name="Siesta Outdoors", multiplier=2.7)
    assert result.warnings == []
    item = _wide(result.rows)[0]
    assert item.cells[:5] == ["Q-7", "Sample Chair", _money(A), _money(B), _money(C)]
    assert item.cells[5:] == ["20 x 20", "closes to"]
    blob = _blob(result.rows)
    assert _money(H) not in blob
    assert _money(X) not in blob
    assert "12% extra" in blob
    assert "555" not in blob
    assert "wholesale" not in blob.casefold()
    assert viztech_forbidden(result.rows) == []


def test_siesta_retail_list_is_not_multiplied(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Catalog"
    ws["A1"] = "2024 Retail Price List"
    ws["A2"] = "SKU"
    ws["B2"] = "Desc"
    ws["C2"] = "Amount"
    ws["A3"] = "Q-9"
    ws["B3"] = "Sample already retail"
    ws["C3"] = float(D)
    path = tmp_path / "siesta_retail.xlsx"
    wb.save(path)
    assert detect_basis(path, "Siesta Outdoors") == "retail"
    result = merge_builder_files([path], builder_name="Siesta Outdoors", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[2] == _money(D, 1)
    assert _money(D) not in _blob(result.rows)


def test_signature_designs_adds_finish_once(tmp_path):
    wb = Workbook()
    retail = wb.active
    retail.title = "Showroom"
    retail["A1"] = "2024 Unfinished Retail Price List"
    retail["D10"] = float(T)
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A1"] = "Lee Sample"
    wholesale["A2"] = "2% discount if paid within 10 days. Net 30."
    wholesale["A3"] = "2024 Unfinished Wholesale Price List"
    wholesale["A8"] = "SKU"
    wholesale["B8"] = "Desc"
    wholesale["C8"] = "Sample Oak"
    wholesale["D8"] = "Sample Cherry"
    wholesale["E8"] = "Sample Qswo"
    wholesale["F8"] = "Sample Elm"
    wholesale["G8"] = "Finish Price"
    wholesale["A9"] = "8801"
    wholesale["B9"] = "Samplehurst"
    wholesale["C9"] = float(A)
    wholesale["D9"] = float(D)
    wholesale["E9"] = float(G)
    wholesale["F9"] = float(H)
    wholesale["G9"] = float(P)
    wholesale["B10"] = "Option: Slatted Doors, ADD"
    wholesale["C10"] = float(Q)
    wholesale["D10"] = float(Q)
    wholesale["E10"] = float(Q)
    wholesale["F10"] = float(Q)
    wholesale["A11"] = "881"
    wholesale["B11"] = "Bare Cabinet"
    wholesale["C11"] = float(U)
    wholesale["A12"] = "Lifetime warranty on the sample cabinet"
    path = tmp_path / "signature-designs__SD_2025_Pricelist_1025.xlsx"
    wb.save(path)

    assert detect_basis(path, "Signature Designs") == "wholesale"
    result = merge_builder_files([path], builder_name="Signature Designs", multiplier=2.7)
    items = _wide(result.rows)
    assert [row.cells[0] for row in items] == ["8801", ""]
    assert items[0].cells[2:] == [
        _money(A + P),
        _money(D + P),
        _money(G + P),
        _money(H + P),
    ]
    assert items[0].cells[3] != _money(A * V + P)
    assert items[1].cells[1:] == ["Option: Slatted Doors", _money(Q), _money(Q), _money(Q), _money(Q)]
    blob = _blob(result.rows)
    assert _money(T) not in blob
    assert _money(U) not in blob
    assert "Lee Sample" not in blob
    assert "net 30" not in blob.casefold()
    assert "warranty" in blob.casefold()
    assert viztech_forbidden(result.rows) == []


def test_signature_designs_retail_sheet_is_not_multiplied(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Wholesale"
    ws["A1"] = "2024 Retail Price List"
    ws["A2"] = "SKU"
    ws["B2"] = "Desc"
    ws["C2"] = "Sample Oak"
    ws["D2"] = "Finish Price"
    ws["A3"] = "8801"
    ws["B3"] = "Samplehurst"
    ws["C3"] = float(D)
    ws["D3"] = float(P)
    path = tmp_path / "signature_designs_retail.xlsx"
    wb.save(path)
    assert detect_basis(path, "Signature Designs") == "retail"
    result = merge_builder_files([path], builder_name="Signature Designs", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[2] == _money(D + P, 1)


def test_signature_woodworks_uses_the_base_sheet(tmp_path):
    wb = Workbook()
    price = wb.active
    price.title = "2024 Price List"
    price["A1"] = "2024 Bedroom Finished Price List"
    price["A2"] = "4% upcharge for sample tones"
    price["A3"] = "Sample Park**"
    price["D3"] = "Red Oak"
    price["E3"] = "Wide-planked Maple"
    price["F3"] = "Walnut Wood"
    price["A4"] = "8801"
    price["B4"] = "Sample Stand"
    price["D4"] = "=E4*1.37"
    price["E4"] = float(D)
    price["F4"] = float(G)
    price["B5"] = "*Deduct $4.67 for no drawer"
    price["B6"] = "3% upcharge for mixed colors"
    price["B7"] = "**Name the sample line**"
    price["A8"] = "PH: (555) 555-0100"
    markup = wb.create_sheet("2024 Price List with Markup")
    markup["A1"] = "Mark-up"
    markup["A2"] = 1
    markup["D4"] = float(T)
    path = tmp_path / "Signature-Woodworks-2026-Pricelist.xlsx"
    wb.save(path)

    assert detect_basis(path, "Signature Woodworks") == "wholesale"
    assert infer_for_viztech_files([path]) is None
    result = merge_builder_files([path], builder_name="Signature Woodworks", multiplier=2.7)
    item = _wide(result.rows)[0]
    assert item.cells[2:] == ["", _money(D), _money(G)]
    blob = _blob(result.rows)
    assert _money(T) not in blob
    assert _money(J) in blob
    assert "3%" in blob
    assert "555" not in blob
    assert "**" not in blob
    assert "Name the sample line" in blob
    sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    assert any(
        s.startswith("Sample Park") and "4% upcharge for sample tones" in s for s in sections
    )
    assert _headers(result.rows)[0][3] == "Wide- planked Maple"
    assert not any(
        row.kind in (RowKind.SUBHEAD, RowKind.PROSE) and "4%" in " ".join(row.cells)
        for row in result.rows
    )
    assert viztech_forbidden(result.rows) == []


def test_signature_woodworks_ignores_a_markup_factor(tmp_path):
    wb = Workbook()
    price = wb.active
    price.title = "2024 Price List"
    price["A2"] = "Rustic"
    price["D2"] = "Red Oak"
    price["E2"] = "Cherry Wood"
    price["F2"] = "Walnut Wood"
    price["A3"] = "8801"
    price["B3"] = "Sample Stand"
    price["D3"] = float(A)
    price["E3"] = float(D)
    price["F3"] = float(G)
    markup = wb.create_sheet("2024 Price List with Markup")
    markup["A1"] = "Mark-up"
    markup["A2"] = float(V)
    markup["D3"] = float(T)
    path = tmp_path / "woodworks_factor.xlsx"
    wb.save(path)
    assert detect_basis(path, "Signature Woodworks") == "wholesale"
    result = merge_builder_files([path], builder_name="Signature Woodworks", multiplier=2.7)
    assert _wide(result.rows)[0].cells[2:] == [_money(A), _money(D), _money(G)]
    assert _money(A * V) not in _blob(result.rows)
    assert _money(T) not in _blob(result.rows)


def test_signature_woodworks_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    price = wb.active
    price.title = "2024 Price List"
    price["A1"] = "2024 Retail Price List"
    price["D2"] = "Red Oak"
    price["E2"] = "Cherry Wood"
    price["F2"] = "Walnut Wood"
    price["A3"] = "8801"
    price["B3"] = "Sample Stand"
    price["D3"] = float(D)
    price["E3"] = float(D)
    price["F3"] = float(D)
    path = tmp_path / "woodworks_retail.xlsx"
    wb.save(path)
    assert detect_basis(path, "Signature Woodworks") == "retail"
    result = merge_builder_files([path], builder_name="Signature Woodworks", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[2] == _money(D, 1)


def _southedge_workbook_group_label_cells(path: Path) -> list[tuple[str, str]]:
    """Pair each pack cell that names a price group with the kind production expects."""
    import xlrd

    unfinished = re.compile(r"unfinished\s+prices", re.I)
    finished = re.compile(r"finished\s+prices", re.I)
    seen: set[str] = set()
    pairs: list[tuple[str, str]] = []
    book = xlrd.open_workbook(str(path))
    for sheet in book.sheets():
        for r in range(sheet.nrows):
            for c in range(sheet.ncols):
                value = sheet.cell_value(r, c)
                if not isinstance(value, str) or not value.strip():
                    continue
                text = value.strip()
                if text in seen:
                    continue
                if unfinished.search(text):
                    pairs.append((text, "unfinished"))
                    seen.add(text)
                elif finished.search(text):
                    pairs.append((text, "finished"))
                    seen.add(text)
    return pairs


def test_southedge_price_group_label_matches_pack_cells():
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    path = root / PACK_FILES["Southedge Furniture"]
    from_workbook = _southedge_workbook_group_label_cells(path)
    assert {kind for _, kind in from_workbook} == {"unfinished", "finished"}
    for text, expected in from_workbook:
        assert _southedge_price_group_label(text) == expected
    # Look-alikes used in synthetic Southedge fixtures must not match production.
    for text in ("bare rates", "done rates"):
        assert _southedge_price_group_label(text) is None


def test_southedge_publishes_finished_columns_only(tmp_path, monkeypatch):
    import scripts.viztech_day20261208 as day_pack

    def _look_alike_group_label(text: str) -> str | None:
        if re.search(r"unfinished\s+prices|bare\s+rates", text, re.I):
            return "unfinished"
        if re.search(r"finished\s+prices|done\s+rates", text, re.I):
            return "finished"
        return None

    monkeypatch.setattr(day_pack, "_southedge_price_group_label", _look_alike_group_label)
    wb = Workbook()
    markup = wb.active
    markup.title = "2024 with Markup"
    markup["H8"] = float(T)
    price = wb.create_sheet("2024 Price List")
    price["A1"] = "2024 Wholesale Price List"
    price["D5"] = "bare rates"
    price["H5"] = "done rates"
    price["A6"] = "Sampleton"
    price["H6"] = "Sample Oak"
    price["I6"] = "Sample Cherry"
    price["J6"] = "Sample Qswo"
    price["K6"] = "Sample Elm"
    price["A7"] = "Desc"
    price["B7"] = "Part Code"
    price["C7"] = "Size"
    price["A8"] = "Grand Bed"
    price["B8"] = "K-1"
    price["C8"] = "80 x 80"
    price["D8"] = float(B)
    price["E8"] = float(C)
    price["F8"] = float(E)
    price["G8"] = float(F)
    price["H8"] = float(A)
    price["I8"] = float(D)
    price["J8"] = float(G)
    price["K8"] = float(H)
    price["A9"] = "Glass Panel"
    price["B9"] = "M-1"
    price["A10"] = "Extra drawer bank for every frame"
    price["D10"] = float(I)
    price["H10"] = float(S)
    path = tmp_path / "southedge-furniture__SEF_2026_Pricelist_0326.xlsx"
    wb.save(path)

    assert detect_basis(path, "Southedge Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Southedge Furniture", multiplier=2.7)
    items = _wide(result.rows)
    assert [row.cells[1] for row in items] == ["Grand Bed", "Extra drawer bank for every frame"]
    assert any(row.kind == RowKind.SECTION and row.cells == ["Sampleton"] for row in result.rows)
    assert items[0].cells[3:] == [_money(A), _money(D), _money(G), _money(H)]
    assert items[1].cells[3:] == [_money(S), "", "", ""]
    blob = _blob(result.rows)
    assert _money(B) not in blob
    assert _money(I) not in blob
    assert _money(T) not in blob
    assert "Sampleton" in blob
    assert not re.search(r"\bunfinished\b", blob, re.I)
    assert viztech_forbidden(result.rows) == []


def test_spotts_drops_unfinished_and_relabels_poly(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Catalog"
    ws["A1"] = "Sample Works"
    ws["A2"] = "9000 Sample Road, Sampletown"
    ws["A3"] = "2024 Wholesale Price List"
    ws["A4"] = "(sample figures without notice.)"
    ws.append(
        [
            "SKU",
            "Desc",
            "Unfinished Sample",
            "Honey Stain",
            "Sealed",
            None,
            "SKU",
            "Desc",
            None,
            None,
            "Baked Finish",
        ]
    )
    ws.append(["B-1", "Tall Double", float(E), float(A), float(W), None, "B-2", "Coat", None, None, float(C)])
    ws.append(
        [
            "SKU",
            "Desc",
            "Unfinished Sample",
            "Honey Stain",
            "Sealed",
            None,
            "SKU",
            "Desc",
            "Unfinished Sample",
            "Honey Stain",
            "Color Coat",
        ]
    )
    ws.append(["", "", None, None, None, None, "B-9", "Tower", float(I), float(F), float(C)])
    ws.append(["", "", None, None, None, None, "", "", None, None, "Sealed"])
    ws.append(["", "", None, None, None, None, "88Q", "Sample Toy Chest", None, None, float(G)])
    path = tmp_path / "spotts-road-woodworks-llc__SRWW_2026_Pricelist_0226.xlsx"
    wb.save(path)

    assert detect_basis(path, "Spotts Road Woodworks LLC") == "wholesale"
    result = merge_builder_files([path], builder_name="Spotts Road Woodworks LLC", multiplier=2.7)
    assert result.warnings == []
    titles = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
    assert titles[0] == "Price list"
    assert "Honey Stain, Sealed" in titles
    assert "Baked Finish" in titles
    assert "Honey Stain, Color Coat" in titles
    rows = [(header, item.cells) for header, item in _paired(result.rows)]
    assert rows[0][1][:4] == ["B-1", "Tall Double", _money(A), "Add 23%"]
    assert rows[1][0][2:] == ["Baked Finish"]
    assert rows[1][1][2] == _money(C)
    tower = next(pair for pair in rows if pair[1][0] == "B-9")
    relabeled = next(pair for pair in rows if pair[1][0] == "88Q")
    assert tower[0][2:] == ["Honey Stain", "Color Coat"]
    assert tower[1][2:] == [_money(F), _money(C)]
    assert relabeled[0][2:] == ["Honey Stain", "Sealed"]
    assert relabeled[1][1:] == ["Sample Toy Chest", "", _money(G)]
    blob = _blob(result.rows)
    assert _money(E) not in blob
    assert _money(I) not in blob
    assert not re.search(r"\bunfinished\b", blob, re.I)
    assert "wholesale" not in blob.casefold()
    assert "Sample Road" not in blob
    assert "without notice" not in blob.casefold()
    assert viztech_forbidden(result.rows) == []


def test_spotts_retail_title_is_not_multiplied(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "2024 Retail Price List"
    ws["A2"] = "SKU"
    ws["B2"] = "Desc"
    ws["C2"] = "Honey Stain"
    ws["A3"] = "B-1"
    ws["B3"] = "Tall Double"
    ws["C3"] = float(A)
    path = tmp_path / "spotts_retail.xlsx"
    wb.save(path)
    assert detect_basis(path, "Spotts Road Woodworks LLC") == "retail"
    result = merge_builder_files([path], builder_name="Spotts Road Woodworks LLC", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[2] == _money(A, 1)


def test_builders_are_registered_with_dates_and_multiplier():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name, when in DATES.items():
        entry = builders[name]
        assert entry["pdf"] == f"sheets/{slugify(name)}.pdf"
        assert entry["updated"] == "2026-12-08"
        if when is None:
            assert "price_list_date" not in entry
        else:
            assert entry["price_list_date"] == when
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / entry["pdf"]).is_file()


def _paired(rows):
    header = None
    for row in rows:
        if row.kind == RowKind.WIDE and row.cells and row.cells[0] == "Item":
            header = row.cells
        elif row.kind == RowKind.WIDE:
            yield header, row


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

    for path in root.glob("*.xlsx"):
        for data_only in (True, False):
            wb = openpyxl.load_workbook(path, data_only=data_only)
            try:
                for name in wb.sheetnames:
                    for row in wb[name].iter_rows(values_only=True):
                        for value in row:
                            _add(value)
            finally:
                wb.close()
    import xlrd

    for path in root.glob("*.xls"):
        book = xlrd.open_workbook(str(path))
        for sheet in book.sheets():
            for r in range(sheet.nrows):
                for c in range(sheet.ncols):
                    _add(sheet.cell_value(r, c))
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
    for name, filename in PACK_FILES.items():
        path = root / filename
        assert detect_basis(path, name) == "wholesale"
        incoming = infer_for_viztech_files([path])
        if DATES[name] is None:
            assert incoming is None
        else:
            assert incoming.isoformat() == DATES[name]
        result = merge_builder_files([path], builder_name=name, multiplier=2.7)
        assert result.warnings == []
        sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
        assert sections[0] == "Price list"
        for index, row in enumerate(result.rows[:-1]):
            nxt = result.rows[index + 1]
            if (
                row.kind in (RowKind.SUBHEAD, RowKind.PROSE)
                and nxt.kind == RowKind.WIDE
                and nxt.cells[:1] == ["Item"]
            ):
                raise AssertionError(f"heading is not kept with its table: {row.cells!r}")
        if name == "Spotts Road Woodworks LLC":
            labels = [tuple(header[2:]) for header in _headers(result.rows)]
            assert len(labels) > len(set(labels))
            assert "without notice" not in _blob(result.rows).casefold()
            current = None
            titled = 0
            for row in result.rows:
                if row.kind == RowKind.SECTION:
                    current = row.cells[0]
                elif row.kind == RowKind.WIDE and row.cells[:1] == ["Item"]:
                    assert current == ", ".join(row.cells[2:])
                    assert current != "Price list"
                    titled += 1
            assert titled == len(labels)
        if name == "Signature Woodworks":
            assert "**" not in _blob(result.rows)
            assert not any(
                row.kind in (RowKind.SUBHEAD, RowKind.PROSE) for row in result.rows
            )
            from reportlab.pdfbase.pdfmetrics import stringWidth

            for header in _headers(result.rows):
                for cell in header[2:]:
                    for token in cell.split():
                        assert stringWidth(token, "Helvetica-Bold", 8) <= 36
        assert len(_wide(result.rows)) == PACK_ITEMS[name]
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows)
        assert not re.search(
            r"\b(?:wholesale|dealers?|unfinished|markup|viztech|costs?|fax)\b",
            blob,
            re.I,
        )


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    for name, filename in PACK_FILES.items():
        result = merge_builder_files([root / filename], builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / f"{slugify(name)}.pdf"
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-08",
            output_path=built,
            compact_first_page=False,
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / f"{slugify(name)}.pdf")
