"""Guards for Viztech day20261204 extraction (no upload dependency).

Sample costs are made-up look-alikes. They are not cells from the
Pasture Lane, PatioKraft, Pet Furniture USA, Pigeon River, or Pines
workbooks (hidden sheets included). Retail expectations go through
Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal, ROUND_CEILING
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders
from scripts.dealer_book import RowKind
from scripts.pdf_table_layout import _row_looks_like_header
from scripts.multipliers_data import load_multipliers
from scripts.viztech_day20261204 import (
    DAY20261204_PROFILE_BUILDERS,
    _eval_formula,
    customer_text,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    parse_pasture_rows,
    parse_patio_grid,
    parse_pigeon_rows,
    retail_from_amount,
    uses_compact_first_page,
)
from scripts.viztech_day20261204 import _parse_pet, _parse_pines, _parse_patio, _roundup_whole

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned again for the day20261206 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "fc080a374b8ff80192a5cd4d33f056e53ab1f7e5c06c5e997361c9d3efe94e67"
IMPORT_VIZTECH_BATCH_SHA256 = "8b2448ddb2e42d2d17a43862e468d6c75c895b79b6e938327ffb81e88cc7b490"

# Look-alike wholesale amounts. None of these are vendor cells.
A = Decimal("41.37")
B = Decimal("18.63")
C = Decimal("27.91")
D = Decimal("63.17")
E = Decimal("8.41")
F = Decimal("14.29")
G = Decimal("33.07")
H = Decimal("52.83")
I = Decimal("7.13")
J = Decimal("4.81")
K = Decimal("19.47")
L = Decimal("71.29")
M = Decimal("0.73")
N = Decimal("2.17")
P = Decimal("3.41")
Q = Decimal("9.57")
R = Decimal("6.07")

BUILDERS = (
    "Pasture Lane Woodworking",
    "PatioKraft",
    "Pet Furniture USA",
    "Pigeon River Designs",
    "Pines Wood Creations",
)
DATES = {
    "Pasture Lane Woodworking": "2026-05-01",
    "PatioKraft": "2026-11-15",
    "Pet Furniture USA": "2026-09-01",
    "Pigeon River Designs": "2026-04-01",
    "Pines Wood Creations": "2026-01-21",
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells and row.cells[0] not in {"Item", "Product"}]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _money(amount: Decimal) -> str:
    return f"${retail_from_amount(amount, 2.7):,}"


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261204_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert not is_day_pack_builder("Outdoor Retreat")
    assert normalize_builder_name("Pines Wood Creations\u2019s") == "Pines Wood Creations's"


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(A, 2.7) == int((A * Decimal("2.7")).to_integral_value(rounding=ROUND_CEILING))
    # A times the multiplier is not a whole number, so ceil and banker's rounding differ.
    product = A * Decimal("2.7")
    assert product != product.to_integral_value()
    assert retail_from_amount(B, 2.7) == int((B * Decimal("2.7")).to_integral_value(rounding=ROUND_CEILING))


def test_customer_text_strips_dealer_language():
    assert customer_text("add 4.81% to the cost", 2.7) == "+4.81%"
    assert customer_text("connector bolts", 2.7) == "connector bolts"
    assert customer_text("Swingout Phone Holder", 2.7) == "Swingout Phone Holder"
    assert customer_text("Lila Phone Stand", 2.7) == "Lila Phone Stand"
    cleaned = customer_text("Lose Approx. 4.81 inch", 2.7)
    assert "approx" not in cleaned.lower()
    assert "4.81" in cleaned
    assert customer_text("Unfinished deduct 4.81%", 2.7) == ""
    assert customer_text("9000 Sample Road, Sampletown", 2.7) == ""
    assert customer_text("contact the shop for a quote", 2.7) == ""


def test_cross_column_formula_is_not_a_price():
    def getter(letter, row):
        if (letter, row) == ("H", 7):
            return A
        return None

    assert _eval_formula("=H7", "I", getter) is None
    assert _eval_formula("=(H7+H7)", "H", getter) == A + A
    assert _eval_formula("=2.17+3.41", "C", getter) == N + P


def test_pasture_uses_source_columns_not_the_markup_column():
    rows = [
        ["", "", "", "Sample Cherry"],
        ["ITEM #", "Details", "", "Sample Oak", "", "Sample Maple", "", "Sample Hickory", "", "Sample Ash"],
        ["QX-4P", "Sample night stand with connector bolts", float(A), float(E), float(B), float(E), float(C), float(E), float(D), float(E)],
        ["QX-0", "Sample zero", None, "", None, "", None, "", None, ""],
        ["Unfinished deduct 4.81%"],
        ["add 4.81% to the cost"],
        ["Lose Approx. 4.81 inch"],
        ["HARDWARE OPTIONS"],
        ["Satin Nickel knobs"],
        ["Black knobs", None, None, None, None, "CUSTOMIZE DOORS TO SLIDING"],
        ["Antique knobs", None, None, None, None, "INSTEAD OF HINGES"],
        ["MISC ACCESSORIES"],
        ["Elm sample - Add 4.81% to Oak price", None, None, None, None, "Terms - Net 64"],
        ["Sap sample - Add 4.81%", None, None, None, None, "of $4.81 to $8.41 per piece depending on"],
    ]
    parsed = parse_pasture_rows(rows, 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    cells = items[0].cells
    assert cells[0] == "QX-4P"
    assert "connector bolts" in cells[1]
    assert "coupling" not in cells[1]
    assert cells[2:] == [_money(A), _money(B), _money(C), _money(D)]
    blob = _blob(parsed)
    assert _money(E) not in blob
    assert "unfinished" not in blob.casefold()
    assert "+4.81%" in blob
    assert "approx" not in blob.casefold()
    assert "cost" not in blob.casefold()
    assert any("Sample Cherry" in " ".join(row.cells) and "Sample Oak" in " ".join(row.cells) for row in parsed if row.kind == RowKind.WIDE)
    satin = blob.index("Satin Nickel knobs")
    black = blob.index("Black knobs")
    antique = blob.index("Antique knobs")
    custom = blob.index("CUSTOMIZE DOORS TO SLIDING")
    hinges = blob.index("INSTEAD OF HINGES")
    misc = blob.index("MISC ACCESSORIES")
    assert satin < black < antique < custom < hinges < misc
    assert "per piece" not in blob.casefold()
    assert "Net 64" not in blob


def test_patio_keeps_stored_finishes_and_same_column_formulas():
    texts = {
        (2, 1): "Sample Collection",
        (3, 1): "Item #",
        (3, 2): "Description",
        (3, 8): "Sample tone",
        (3, 9): "Bright",
        (3, 8 + 2): "Woodgrain",
        (4, 1): "QX-4P",
        (4, 2): "Sample glider",
        (5, 1): "QX-5P",
        (5, 2): "Sample set",
        (6, 1): "Product",
        (6, 10): "Price",
        (7, 1): "Dining Chair",
        (7, 2): "Seat cover",
        (8, 3): "Group A",
        (8, 4): "Group B",
        (8, 5): "Group C",
        (9, 1): "Sample cushion",
    }
    amounts = {
        ("H", 4): A,
        ("I", 4): B,
        ("J", 4): C,
        ("H", 5): A + A,
        ("J", 5): D,
        ("J", 7): F,
        ("C", 9): N + P,
        ("D", 9): J,
        ("E", 9): Q,
    }
    parsed = parse_patio_grid(texts, amounts, 9, 2.7)
    items = {row.cells[0]: row.cells for row in _wide(parsed)}
    assert items["QX-4P"][2:] == [_money(A), _money(B), _money(C)]
    assert items["QX-5P"][2:] == [_money(A + A), "", _money(D)]
    assert items["Sample cushion"][1:] == [_money(N + P), _money(J), _money(Q)]
    assert items["Dining Chair"][2:] == ["", "", _money(F)]
    cover_headers = [
        row.cells
        for row in parsed
        if row.kind == RowKind.WIDE and row.cells[:2] == ["Item", "Description"]
    ]
    assert ["Item", "Description", "", "", "Price"] in cover_headers
    assert ["Item", "Description", "Price", "Price", "Price"] not in cover_headers
    assert any(row.cells[0] == "Sample Collection" for row in parsed if row.kind == RowKind.SUBHEAD)


def test_patio_workbook_skips_retail_sheet_and_cross_finish(tmp_path):
    wb = Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["A1"] = "Sample Collection"
    retail["H2"] = float(L)
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A5"] = "Sample Collection"
    wholesale["A6"] = "Item #"
    wholesale["B6"] = "Description"
    wholesale["H6"] = "Sample tone"
    wholesale["I6"] = "Bright"
    wholesale["J6"] = "Woodgrain"
    wholesale["A7"] = "QX-4P"
    wholesale["B7"] = "Sample glider"
    wholesale["H7"] = float(A)
    wholesale["I7"] = "=H7"
    wholesale["J7"] = float(C)
    wholesale["A8"] = "QX-6P"
    wholesale["B8"] = "Sample planter"
    wholesale["H8"] = float(H)
    wholesale["I8"] = f"=ROUNDUP(H8*{N},0)"
    wholesale["J8"] = f"=ROUNDUP(H8*{N},0)"
    wholesale["A9"] = "4' Lounge"
    wholesale["B9"] = "Glider cover"
    wholesale["J9"] = float(F)
    wholesale["A10"] = "HSAP-C"
    wholesale["B10"] = "Custom size sample pergola"
    wholesale["J10"] = "Quote"
    wholesale["A12"] = "Sample cushion"
    wholesale["C11"] = "Group A"
    wholesale["D11"] = "Group B"
    wholesale["E11"] = "Group C"
    wholesale["C12"] = "=2.17+3.41"
    path = tmp_path / "patiokraft__sample.xlsx"
    wb.save(path)
    parsed = _parse_patio(path, 2.7)
    blob = _blob(parsed)
    assert _money(L) not in blob
    items = {row.cells[0]: row.cells for row in _wide(parsed)}
    assert items["QX-4P"][2:] == [_money(A), "", _money(C)]
    planter = _roundup_whole(H * N)
    assert items["QX-6P"][2:] == [_money(H), _money(planter), _money(planter)]
    assert items["4' Lounge"][2:] == ["", "", _money(F)]
    assert items["HSAP-C"][2:] == ["", "", "Quote"]
    assert not _row_looks_like_header(items["HSAP-C"])
    assert items["Sample cushion"][1] == _money(N + P)
    headers = [row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] == "Item"]
    assert headers
    assert headers[0][2:5] == ["Sample tone", "Bright", "Woodgrain"]
    assert all(row[2:5] != ["Price", "Price", "Quote"] for row in headers)


def test_pet_uses_finished_master_and_caster_adder(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Rates"
    master = wb.create_sheet("Master")
    master["A90"] = "QX-4P"
    master["B90"] = "Sample night stand"
    master["C90"] = float(A)
    master["D90"] = "34 x 46"
    master["E90"] = float(E)
    old = wb.create_sheet("Legacy Series old")
    old.append(["Item #", "Description", "Finished"])
    old.append(["QX-9Z", "Old crate", float(K)])
    elite = wb.create_sheet("Elite Sample")
    elite["B4"] = "Item #"
    elite["C4"] = "Description"
    elite["D4"] = "Finished"
    elite["E4"] = "Unfinished"
    elite["F4"] = "Outside overall dimensions"
    elite["B90"] = "QX-4P"
    elite["C90"] = '=VLOOKUP($B90,Master!$A:$K,2,FALSE)'
    elite["D90"] = '=VLOOKUP($B90,Master!$A:$K,3,FALSE)*markup'
    elite["E90"] = '=VLOOKUP($B90,Master!$A:$K,5,FALSE)*markup'
    elite["F90"] = '=VLOOKUP($B90,Master!$A:$K,4,FALSE)'
    elite["A8"] = "contact the shop for a quote"
    elite["G90"] = "Black backer font color sample"
    legacy = wb.create_sheet("Legacy Sample")
    legacy["B4"] = "Item #"
    legacy["C4"] = "Description"
    legacy["D4"] = "Stain Finish Bases"
    legacy["E4"] = "Stain Finish Casters"
    legacy["F4"] = "Outside overall dimensions"
    legacy["B90"] = "=Master!A90"
    legacy["C90"] = '=VLOOKUP($B90,Master!$A:$K,2,FALSE)'
    legacy["D90"] = '=VLOOKUP($B90,Master!$A:$K,3,FALSE)*markup'
    legacy["E90"] = "=D90+4.81"
    legacy["F90"] = '=VLOOKUP($B90,Master!$A:$K,4,FALSE)'
    legacy["F91"] = "Finish upcharges"
    legacy["B92"] = "For custom sizes:"
    legacy["F92"] = "Paint -"
    legacy["H92"] = "Add 64%"
    legacy["B93"] = "Any size changes greater then 64 inches contact Sample Shop for Quote"
    legacy["B94"] = "Any size changes from 64 inches taller"
    legacy["D94"] = "73% upcharge"
    path = tmp_path / "pet-furniture-usa__sample.xlsx"
    wb.save(path)
    parsed = _parse_pet(path, 2.7)
    blob = _blob(parsed)
    assert "QX-9Z" not in blob
    assert _money(K) not in blob
    assert _money(E) not in blob
    assert "contact" not in blob.casefold()
    assert "unfinished" not in blob.casefold()
    elite_item = next(row for row in _wide(parsed) if row.cells[0] == "QX-4P" and row.cells[-1] == _money(A))
    assert elite_item.cells[-1] == _money(A)
    caster = next(row for row in _wide(parsed) if "Caster" in " ".join(row.cells) or (row.cells[0] == "QX-4P" and _money(A + J) in row.cells))
    assert _money(A) in caster.cells
    assert _money(A + J) in caster.cells
    assert "Finish upcharges" in blob
    assert "Paint - Add 64%" in blob
    assert "taller 73% upcharge" in blob
    assert "64 inches Quote" in blob
    assert "Sample Shop" not in blob
    assert "font color" in blob


def test_pigeon_adds_each_woods_own_finish_cost():
    rows = [
        ["Sample group", "x 9.57", float(L)],
        ["Options"],
        ["Sample beds", None, None, None, None, "Sample sets"],
        ["Sample headboard", None, "Subtract", float(M)],
        [None, None, None, None, None, "Any hardware up to $4.81.", None, None, None, None, "Standard"],
        ["Sample rail", None, None, float(B)],
        ["Updates"],
        ["Sample night stand is new this season."],
        ["VizTech password: sample"],
        ["Sample Collection", None, None, None, None, "Sample Oak", "Sample Maple", "Estimated Finishing Cost"],
        ["Model #", "Description", None, "Dimensions"],
        ["QX-4P", "Sample night stand", None, None, "34 x 46", float(A), None, float(J)],
        ["Storage bed option sample"],
        ["Example: Ouray bed"],
    ]
    parsed = parse_pigeon_rows(rows, 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    cells = items[0].cells
    assert cells[0] == "QX-4P"
    assert "34 x 46" in cells
    assert _money(_roundup_whole(A) + _roundup_whole(J)) in cells
    assert cells[-1] == ""
    blob = _blob(parsed)
    assert _money(L) not in blob
    assert "9.57" not in blob
    assert "password" not in blob.casefold()
    assert "Sample headboard: deduct 73%" in blob
    assert f"Any hardware up to {_money(J)} - Standard" in blob
    assert f"Sample rail: {_money(B)}" in blob
    assert "Sample night stand is new this season" in blob
    assert "storage footboard" in blob.casefold()
    assert "cost" not in blob.casefold()


def test_pines_uses_finished_categories_not_the_adder_column(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Rates"
    master = wb.create_sheet("Master")
    header = [None] * 13
    header[0] = "Item #"
    master.append(header)
    cached = [None] * 13
    cached[0] = "QX-4P"
    cached[1] = "Sample night stand"
    cached[4] = float(E)
    cached[5] = float(F)
    cached[6] = float(G)
    cached[7] = float(H)
    cached[8 + 2] = float(I)
    master.append(cached)
    formula = [None] * 13
    formula[0] = "QX-5P"
    formula[1] = "Sample glider"
    formula[4] = float(B)
    formula[5] = float(C)
    formula[6] = float(D)
    formula[7] = "=E3+K3"
    formula[8] = "=F3+K3"
    formula[9] = "=G3+K3"
    formula[8 + 2] = float(J)
    master.append(formula)
    extra = [None] * 13
    extra[0] = "QX-9Z"
    extra[4] = float(K)
    extra[7] = float(L)
    master.append(extra)
    listed = wb.create_sheet("Pricelist")
    listed.append(["New Items sample", None, None, None, "UNFINISHED", None, None, "FINISHED"])
    listed.append(["Item #", "Description", "Style", "D x W x H", "Category 1", "Category 2", "Category 3", "Category 1", "Category 2", "Category 3"])
    listed.append(["QX-4P", "Sample night stand", "Sample shape", "34 x 46", float(R), float(R), float(R), None, None, None])
    listed.append(["QX-5P", "Sample glider", None, "34 x 46"])
    listed.append(["Samplewood +64%"])
    listed.append(["Sample wood add to category 1 price"])
    path = tmp_path / "pines__PWC_2026_Pricelist_012126.xlsx"
    wb.save(path)
    parsed = _parse_pines(path, 2.7)
    items = {row.cells[0]: row.cells for row in _wide(parsed)}
    assert "QX-9Z" not in items
    assert items["QX-4P"][4:] == [_money(H), _money(F + I), _money(G + I)]
    assert _money(E) not in items["QX-4P"]
    assert _money(R) not in _blob(parsed)
    assert items["QX-5P"][4:] == [_money(B + J), _money(C + J), _money(D + J)]
    blob = _blob(parsed)
    assert "Samplewood +64%" in blob
    assert "unfinished" not in blob.casefold()
    assert _money(L) not in blob
    assert _money(K) not in blob
    headers = [row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] == "Item"]
    assert headers
    assert "Category 1" in headers[0]
    assert len(headers[0]) == 7


def test_infer_dates_ignore_a_bare_catalog_year(tmp_path):
    def _book(name: str, phrase: str | None) -> Path:
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        if phrase:
            ws["A1"] = phrase
        path = tmp_path / name
        wb.save(path)
        return path

    may = _book("pasture__PLWW_2026_Pricelist_0426.xlsx", "Effective May 1, 2026")
    patio = _book("patiokraft__PKF_2027_Pricelist_110426.xlsx", "Effective November 15, 2026")
    pet = _book("pet__PFU_Pricelist_0926.xlsx", None)
    pigeon = _book("pigeon__PRD_2026_Pricelist_0226.xlsx", "Effective March 1, 2026")
    pines = _book("pines__PWC_2026_Pricelist_012126.xlsx", "Prices effective: 03 - 04 - 25")
    assert infer_for_viztech_files([may]).isoformat() == "2026-05-01"
    assert infer_for_viztech_files([patio]).isoformat() == "2026-11-15"
    assert infer_for_viztech_files([pet]).isoformat() == "2026-09-01"
    assert infer_for_viztech_files([pigeon]).isoformat() == "2026-03-01"
    assert infer_for_viztech_files([pines]).isoformat() == "2026-01-21"


def test_catalog_entries_and_pdfs():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name in BUILDERS:
        assert builders[name]["price_list_date"] == DATES[name]
        assert multipliers[name] == 2.7
        pdf = REPO_ROOT / builders[name]["pdf"]
        assert pdf.is_file()
        import pdfplumber

        with pdfplumber.open(pdf) as doc:
            text = "\n".join((page.extract_text() or "") for page in doc.pages)
        assert not re.search(r"\b(?:wholesale|dealers?|costs?|sources?|supplied|scans?|approx)\b", text, re.I)
        assert not re.search(r"contact|call for", text, re.I)


def _day_pack_dir() -> Path | None:
    folder = Path("/tmp/viztech-day20261204/day20261204")
    marker = folder / "manifest.tsv"
    return folder if marker.is_file() else None


def test_pack_literals_do_not_match_workbook_cells():
    """Decimal look-alikes in this file are not numeric cells, hidden sheets included."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import ast
    import openpyxl

    cells: set[str] = set()
    for path in root.glob("*.xlsx"):
        for data_only in (True, False):
            wb = openpyxl.load_workbook(path, data_only=data_only)
            try:
                for name in wb.sheetnames:
                    for row in wb[name].iter_rows(values_only=True):
                        for value in row:
                            if isinstance(value, bool) or value is None:
                                continue
                            if isinstance(value, (int, float)):
                                cells.add(format(Decimal(str(value)).normalize(), "f"))
                            elif isinstance(value, str):
                                cells.add(value.strip())
            finally:
                wb.close()
    tree = ast.parse(Path(__file__).read_text())
    decimals: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            decimals.update(re.findall(r"\d+\.\d+", node.value))
    leaked = sorted(token for token in decimals if token in cells or str(Decimal(token)) in cells)
    assert leaked == []


def test_committed_pdf_text_matches_parser_regen(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    import pdfplumber

    from scripts.pdf_builder import build_retail_pdf_processed

    books = {
        "Pasture Lane Woodworking": root / "pasture-lane-woodworking__PLWW_2026_Pricelist_0426.xlsx",
        "PatioKraft": root / "patiokraft__PKF_2027_Pricelist_110426.xlsx",
        "Pet Furniture USA": root / "pet-furniture-usa__PFU_Pricelist_0926.xlsx",
        "Pigeon River Designs": root / "pigeon-river-designs__PRD_2026_Pricelist_0426.xlsx",
        "Pines Wood Creations": root / "pines-wood-creations__PWC_2026_Pricelist_012126.xlsx",
    }
    slugs = {
        "Pasture Lane Woodworking": "Pasture_Lane_Woodworking.pdf",
        "PatioKraft": "PatioKraft.pdf",
        "Pet Furniture USA": "Pet_Furniture_USA.pdf",
        "Pigeon River Designs": "Pigeon_River_Designs.pdf",
        "Pines Wood Creations": "Pines_Wood_Creations.pdf",
    }

    def _text(path: Path) -> str:
        with pdfplumber.open(path) as pdf:
            return "\n".join((page.extract_text() or "") for page in pdf.pages)

    for name, path in books.items():
        result = merge_builder_files([path], builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / slugs[name]
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-04",
            output_path=built,
            compact_first_page=False,
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / slugs[name])
