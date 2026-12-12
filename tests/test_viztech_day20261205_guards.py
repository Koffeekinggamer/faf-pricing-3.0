"""Guards for Viztech day20261205 extraction (no upload dependency).

Sample costs are made-up look-alikes. They are not cells from the Playmor,
PolyFusion, PonVue, Preferred Furnishings, or Premier Woodcraft workbooks
(hidden sheets included). Retail expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal, ROUND_UP
from pathlib import Path

import pytest
from openpyxl import Workbook

from scripts.builders_data import load_builders
from scripts.dealer_book import RowKind
from scripts.dealer_terms import PHONE_LABEL_RE, is_builder_contact_text
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261205 import (
    DAY20261205_PROFILE_BUILDERS,
    customer_text,
    detect_basis,
    infer_for_viztech_files,
    is_day_pack_builder,
    merge_builder_files,
    normalize_builder_name,
    parse_playmor_rows,
    parse_polyfusion_rows,
    parse_ponvue_rows,
    parse_preferred_prices,
    retail_from_amount,
    uses_compact_first_page,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

PRICE_LIST_DATE_SHA256 = "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470"
# Re-pinned again for the day20261206 dispatch hook only.
# Re-pinned for the Hogback Pricing-sheet dispatch hook, then the
# day20261211 dispatch hook only.
# Re-pinned again for the day20261212 dispatch hook only.
VIZTECH_BOOK_SHA256 = "5c96041a8909381c886f4763c79f0b6ecc78085a98869368d25fb3eae6b4bf80"
IMPORT_VIZTECH_BATCH_SHA256 = "76deb490023b9caac810d2d03af425b2ac3c7cfe3ad59e74d1220a049f61f6f7"

# Look-alike wholesale amounts. None of these are vendor cells.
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
K = Decimal("17.93")
L = Decimal("73.11")
M = Decimal("0.61")
N = Decimal("2.29")
P = Decimal("3.53")
Q = Decimal("9.41")
R = Decimal("11.83")
SPECIES = Decimal("1.37")

BUILDERS = (
    "Playmor",
    "PolyFusion Designs LLC",
    "PonVue Creations",
    "Preferred Furnishings",
    "Premier Woodcraft",
)
DATES = {
    "Playmor": "2025-08-01",
    "PolyFusion Designs LLC": "2026-08-11",
    "PonVue Creations": "2026-02-17",
    "Preferred Furnishings": "2021-07-23",
    "Premier Woodcraft": "2026-10-19",
}
PDFS = {
    "Playmor": "Playmor.pdf",
    "PolyFusion Designs LLC": "PolyFusion_Designs_LLC.pdf",
    "PonVue Creations": "PonVue_Creations.pdf",
    "Preferred Furnishings": "Preferred_Furnishings.pdf",
    "Premier Woodcraft": "Premier_Woodcraft.pdf",
}
PACK_FILES = {
    "Playmor": "playmor__PM_2025_Pricelist_0825.xlsx",
    "PolyFusion Designs LLC": "polyfusion-designs-llc__PFD_2026_Pricelist_0826.xlsx",
    "PonVue Creations": "ponvue-creations__PVC_2026_Pricelist_0226.xlsx",
    "Preferred Furnishings": "preferred-furnishings__PF_2021 Master Pricelist_07232021.xlsx",
    "Premier Woodcraft": "premier-woodcraft__PWC_2026_Pricelist_101926.xlsx",
}
PACK_ITEMS = {
    "Playmor": 174,
    "PolyFusion Designs LLC": 16,
    "PonVue Creations": 898,
    "Preferred Furnishings": 34,
    "Premier Woodcraft": 342,
}
SECTIONS = {
    "Playmor": "Price list",
    "PolyFusion Designs LLC": "Price list",
    "PonVue Creations": "Price list",
    "Preferred Furnishings": "Price list",
    "Premier Woodcraft": "Price list",
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _wide(rows):
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells and row.cells[0] != "Item"]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _money(amount: Decimal, multiplier: float = 2.7) -> str:
    return f"${retail_from_amount(amount, multiplier):,}"


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261205_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert not is_day_pack_builder("Pines Wood Creations")
    assert normalize_builder_name("Premier Woodcraft\u2019s") == "Premier Woodcraft's"


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(A, 2.7) == int((A * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
    product = A * Decimal("2.7")
    assert product != product.to_integral_value()
    assert retail_from_amount(B, 2.7) == int((B * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))


def test_customer_text_strips_dealer_language():
    assert customer_text("add 4.67% to the cost", 2.7) == "+4.67%"
    assert customer_text("connector bolts", 2.7) == "connector bolts"
    assert customer_text("Swingout Phone Holder", 2.7) == "Swingout Phone Holder"
    assert customer_text("Lila Phone Stand", 2.7) == "Lila Phone Stand"
    assert customer_text("Unfinished deduct 4.67%", 2.7) == ""
    assert customer_text("(Chairs not available as unfinished)", 2.7) == ""
    assert "supplied" not in customer_text("Customer Supplied Upholstery", 2.7).casefold()
    assert "customer-provided" in customer_text("Customer Supplied Upholstery", 2.7)
    note = customer_text(
        "Sample products are priced in 2-tone - Use column price of whatever wood species is used on top",
        2.7,
    )
    assert "2-tone" in note
    assert "use column price of whatever wood species is used on top" in note.casefold()
    assert customer_text("Add $4.67 once", 2.7) == f"Add {_money(J)} once"
    assert customer_text("9000 Sample Road, Sampletown", 2.7) == ""
    assert customer_text("WHOLESALE/SUGGESTED RETAIL PRICING 2026-B 2/17/2026", 2.7) == ""
    assert customer_text("contact the shop for a quote", 2.7) == ""
    assert not is_builder_contact_text("TEL")
    assert PHONE_LABEL_RE.search("TEL Telephone") is None
    assert PHONE_LABEL_RE.search("–PH") is None
    assert not is_builder_contact_text("–PH")
    assert is_builder_contact_text("PH# (555) 555-0100")
    assert is_builder_contact_text("PH (555)555-0101")
    assert is_builder_contact_text("Tel: 330-555-0100")


def test_playmor_uses_wholesale_column_and_skips_the_old_sheet(tmp_path):
    rows = [
        ["Code", "Set#/Description", "Wholesale", "Retail", "Length", "Width"],
        ["QX-4P", "Sample cove with connector bolts", float(A), float(H), 18, 15],
        ["TEL", "Telephone", float(B), float(L), "", ""],
        ["Playsets: Poly"],
        ["priced without Swing Accessories"],
    ]
    parsed = parse_playmor_rows(rows, 2.7)
    items = _wide(parsed)
    assert [row.cells[0] for row in items] == ["QX-4P", "TEL"]
    assert items[0].cells[1:] == ["Sample cove with connector bolts", "18 x 15", _money(A)]
    assert items[1].cells[-1] == _money(B)
    blob = _blob(parsed)
    assert _money(H) not in blob
    assert _money(L) not in blob
    assert "Playsets: Poly" in blob
    assert viztech_forbidden(parsed) == []

    wb = Workbook()
    current = wb.active
    current.title = "To Print"
    current.append(["Code", "Description", "Wholesale", "Retail"])
    current.append(["QX-4P", "Sample cove", float(A), float(H)])
    old = wb.create_sheet("OLD To Print")
    old.append(["Code", "Description", "Wholesale", "Retail"])
    old.append(["QX-OLD", "Previous list", float(I), float(I)])
    path = tmp_path / "playmor__PM_2025_Pricelist_0825.xlsx"
    wb.save(path)
    assert detect_basis(path, "Playmor") == "wholesale"
    result = merge_builder_files([path], builder_name="Playmor", multiplier=2.7)
    assert result.warnings == []
    assert [row.cells[0] for row in result.rows if row.kind.name == "SECTION"] == ["Price list"]
    codes = [row.cells[0] for row in _wide(result.rows)]
    assert codes == ["QX-4P"]
    assert _money(I) not in _blob(result.rows)


def test_playmor_retail_list_is_not_multiplied(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "To Print"
    ws.append(["Code", "Description", "Retail", "Size"])
    ws.append(["QX-9", "Sample already retail", float(D), "4 ft"])
    path = tmp_path / "playmor__sample_retail.xlsx"
    wb.save(path)
    assert detect_basis(path, "Playmor") == "retail"
    result = merge_builder_files([path], builder_name="Playmor", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[-1] == _money(D, 1)
    assert _money(D, 2.7) not in _blob(result.rows)


def test_polyfusion_uses_the_wholesale_sheet_not_finish_costs(tmp_path):
    rows = [
        ["PLANTERS", "", "", "", "", "", "", "", "Standard Poly Colors"],
        ["Item #", "Name", "", "", "", "", "", "W x H x D", "Price"],
        ["B620", "Estate Series", "", "", "", "", "", '48"x30"x18"', float(G)],
        ["Finish table only", float(R)],
    ]
    parsed = parse_polyfusion_rows(rows[:3], 2.7)
    items = _wide(parsed)
    assert len(items) == 1
    assert items[0].cells == ["B620", "Estate Series", '48"x30"x18"', _money(G)]
    assert any(row.cells == ["Item", "Description", "Dimensions", "Standard Poly Colors"] for row in parsed)
    assert "PLANTERS" in _blob(parsed)

    wb = Workbook()
    retail = wb.active
    retail.title = "Retail"
    retail["A1"] = "2026 Retail Price List"
    retail["K7"] = 0
    retail["B10"] = float(L)
    wholesale = wb.create_sheet("Wholesale")
    wholesale["A1"] = "2026 Wholesale Price List"
    wholesale["A2"] = "PLANTERS"
    wholesale["I2"] = "Standard Poly Colors"
    wholesale["A3"] = "B620"
    wholesale["B3"] = "Estate Series"
    wholesale["H3"] = '48"x30"x18"'
    wholesale["I3"] = float(G)
    finishing = wb.create_sheet("Finishing")
    finishing["A1"] = "FINISHCOSTONLY"
    finishing["B1"] = float(R)
    path = tmp_path / "polyfusion-designs-llc__PFD_2026_Pricelist_0826.xlsx"
    path.write_bytes(b"")
    wb.save(path)
    assert detect_basis(path, "PolyFusion Designs LLC") == "wholesale"
    result = merge_builder_files([path], builder_name="PolyFusion Designs LLC", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert _money(G) in blob
    assert _money(L) not in blob
    assert _money(R) not in blob
    assert "FINISHCOSTONLY" not in blob


def test_polyfusion_retail_only_sheet_is_not_multiplied(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Retail"
    ws["A1"] = "2026 Retail Price List"
    ws["A3"] = "B620"
    ws["B3"] = "Estate Series"
    ws["C3"] = float(G)
    path = tmp_path / "polyfusion__retail_only.xlsx"
    wb.save(path)
    assert detect_basis(path, "PolyFusion Designs LLC") == "retail"
    result = merge_builder_files([path], builder_name="PolyFusion Designs LLC", multiplier=2.7)
    assert result.warnings == ["already retail; multiplier not applied"]
    assert _wide(result.rows)[0].cells[-1] == _money(G, 1)


def test_ponvue_keeps_both_wholesale_finishes():
    rows = [
        ["WHOLESALE/SUGGESTED RETAIL PRICING 2026-B 2/17/2026"],
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard", "Wholesale Prem.", "Retail Premium"],
        ["1122", "2ft sample swing", "No Console", float(F), float(H), float(K), float(L)],
        ["*Sold in Green $4.67 Upcharge"],
        ["^10% Premium is for any woodgrain poly"],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    items = _wide(parsed)
    assert items[0].cells == ["1122", "2ft sample swing No Console", _money(F), _money(K)]
    blob = _blob(parsed)
    assert _money(H) not in blob
    assert _money(L) not in blob
    assert "wholesale" not in blob.casefold()
    assert _money(J) in blob
    assert "10%" in blob
    assert any(row.cells[:2] == ["Item", "Description"] and row.cells[2:] == ["Standard", "Premium"] for row in parsed)


def test_ponvue_retail_header_is_not_multiplied():
    rows = [
        ["Item No.", "", "", "Retail Standard"],
        ["1122", "Sample swing", "", float(D)],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    assert _wide(parsed)[0].cells[-1] == _money(D, 1)
    assert _money(D, 2.7) not in _blob(parsed)


def test_preferred_uses_master_amounts_not_the_markup(tmp_path):
    master = {
        "qx-1": ("QX-1", "Sample wardrobe", "25D 36W 69H", float(A), 0),
        "qx-2": ("QX-2", "Sample hutch", "", float(B), float(C)),
    }
    prices = [
        ["5373 S. Kansas Road"],
        ["Apple Creek, OH 44606"],
        ["Sample Collection"],
        ["ITEM#", "Description", "Dimensions", "Oak\nBrown Maple", "Laminated Tops"],
        ["QX-1", "=VLOOKUP(A8,Master!A:E,2,FALSE)", "=VLOOKUP(A8,Master!A:E,3,FALSE)", "=VLOOKUP(A8,Master!A:E,4,FALSE)*markup"],
        ["QX-2", "=VLOOKUP(A9,Master!A:E,2,FALSE)", "=VLOOKUP(A9,Master!A:E,3,FALSE)", "=VLOOKUP(A9,Master!A:E,4,FALSE)*markup", "=VLOOKUP(A9,Master!A:E,5,FALSE)*markup"],
        ["QX-SKIP"],
        ["Water sealed $2.29 per drawer"],
    ]
    parsed = parse_preferred_prices(prices, master, 2.7)
    items = _wide(parsed)
    assert len(items) == 2
    assert items[0].cells == ["QX-1", "Sample wardrobe", "25D 36W 69H", _money(A), ""]
    assert items[1].cells == ["QX-2", "Sample hutch", "", _money(B), _money(C)]
    blob = _blob(parsed)
    assert "QX-SKIP" not in blob
    assert "Kansas" not in blob
    assert "44606" not in blob
    assert _money(N) in blob
    assert "$0" not in blob
    header = next(row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] == "Item")
    assert header[3] == "Oak\nBrown Maple"

    wb = Workbook()
    markup = wb.active
    markup.title = "MarkUp"
    markup["A1"] = "Markup"
    markup["B1"] = 1
    master_ws = wb.create_sheet("Master")
    master_ws.append(["ITEM#", "Description", "Dimensions", "Oak", "Laminated"])
    master_ws.append(["QX-1", "Sample wardrobe", "25D", float(A), 0])
    price_ws = wb.create_sheet("Prices")
    price_ws["A1"] = "ITEM#"
    price_ws["D1"] = "Oak"
    price_ws["A2"] = "QX-1"
    price_ws["D2"] = "=VLOOKUP(A2,Master!A:E,4,FALSE)*markup"
    path = tmp_path / "preferred-furnishings__PF_2021 Master Pricelist_07232021.xlsx"
    wb.save(path)
    assert detect_basis(path, "Preferred Furnishings") == "wholesale"
    result = merge_builder_files([path], builder_name="Preferred Furnishings", multiplier=2.7)
    assert result.warnings == []
    assert [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION] == ["Price list"]
    assert _wide(result.rows)[0].cells[-1] == _money(A)

    markup["B1"] = 2
    raised = tmp_path / "preferred_markup_raised.xlsx"
    wb.save(raised)
    assert detect_basis(raised, "Preferred Furnishings") == "unknown"


def test_premier_skips_a_derived_wood_and_dealer_markup(tmp_path):
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["B4"] = 1
    markup["AB3"] = 1
    markup["AB4"] = 1
    markup["AB5"] = float(SPECIES)
    instructions = wb.create_sheet("Instructions")
    instructions["A1"] = "SECRETTOKEN dealer markup"
    index = wb.create_sheet("Index")
    index["A1"] = "Prices Effective 10-19-2026"
    index["A2"] = "password premier721"
    index["A3"] = "Phone: 330-555-0100"
    options = wb.create_sheet("Product Options")
    options["A1"] = "Rough Sawn"
    options["C1"] = float(E)
    options["D1"] = "Per Drawer"
    options["A2"] = "Same Price As Listed In Price Sheet"
    options["A3"] = "Deduct 10% if unfinished"
    options["A4"] = "(Chairs not available as unfinished)"
    options["A5"] = "Customer Supplied Upholstery"
    options["A6"] = "Sample line is priced in 2-tone - Use column price of whatever wood species is used on top"
    options["A7"] = "Prime sample +30% to the other wood"
    options["A8"] = "Prime Walnut - Add 30% to R. Walnut price"
    options["A9"] = "Raised sample back"
    options["C9"] = float(M)
    options["D9"] = "Upcharge"
    chairs = wb.create_sheet("Desk Chairs")
    chairs["A1"] = "Phone: 330-555-0199"
    chairs["A6"] = "DESK CHAIR COLLECTION"
    chairs["A8"] = "ITEM #"
    chairs["B8"] = "DESCRIPTION"
    chairs["F8"] = "Standard Fabric Choice"
    chairs["I8"] = "Standard Leather Choice"
    chairs["J8"] = "Derived Choice"
    chairs["F9"] = "Finished"
    chairs["I9"] = "Finished"
    chairs["J9"] = "Finished"
    chairs["A10"] = "Chakra"
    chairs["A11"] = "PCE-744"
    chairs["B11"] = "Sample executive chair"
    chairs["D11"] = float(A)
    chairs["E11"] = "=$D11*Markup!$AB$3"
    chairs["F11"] = "=$E11*Markup!$B$4"
    chairs["G11"] = float(B)
    chairs["H11"] = "=$G11*Markup!$AB$4"
    chairs["I11"] = "=$H11*Markup!$B$4"
    chairs["J11"] = "=$D11*Markup!$AB$5"
    desks = wb.create_sheet("Flat Top Desks")
    desks["A8"] = "ITEM #"
    desks["B8"] = "DESCRIPTION"
    desks["F8"] = "Br. Maple           Red Oak"
    desks["H8"] = "Cherry"
    desks["F9"] = "Finished"
    desks["H9"] = "Finished"
    desks["A11"] = "3672EFTT"
    desks["B11"] = '72" sample desk'
    desks["C11"] = "30H x 60W x 18D"
    desks["A12"] = "Flat sample tops stay standard - See page 2 for available options and upgrades"
    desks["D11"] = float(C)
    desks["E11"] = "=$D11*Markup!$AB$4"
    desks["F11"] = "=$E11*Markup!$B$4"
    desks["G11"] = "=$D11*Markup!$AB$5"
    desks["H11"] = "=$G11*Markup!$B$4"
    path = tmp_path / "premier-woodcraft__PWC_2026_Pricelist_101926.xlsx"
    wb.save(path)
    assert detect_basis(path, "Premier Woodcraft") == "wholesale"
    result = merge_builder_files([path], builder_name="Premier Woodcraft", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    assert "SECRETTOKEN" not in blob
    assert "password" not in blob.casefold()
    assert "330-555" not in blob
    assert "Derived Choice" not in blob
    assert "Cherry" not in blob
    assert "unfinished" not in blob.casefold()
    assert "use column price of whatever wood species is used on top" in blob.casefold()
    assert "Prime Walnut - Add 30% to R. Walnut price" in blob
    assert "page 2" not in blob.casefold()
    assert "See Product Options" in blob
    assert "Product Options" in blob
    assert "Raised sample back: Add 61%" in blob
    assert "Raised sample back: $" not in blob
    assert "customer-provided" in blob
    assert "+30%" in blob
    assert _money(E) in blob
    assert "Per Drawer" in blob
    assert "Chakra" in blob
    assert "DESK CHAIR COLLECTION" not in blob
    chair = next(row.cells for row in _wide(result.rows) if row.cells[0] == "PCE-744")
    assert chair == ["PCE-744", "Sample executive chair", _money(A), _money(B)]
    desk = next(row.cells for row in _wide(result.rows) if row.cells[0] == "3672EFTT")
    assert desk[0:3] == ["3672EFTT", '72" sample desk', "30H x 60W x 18D"]
    assert desk[-1] == _money(C)
    derived = retail_from_amount(C * SPECIES, 2.7)
    assert f"${derived:,}" not in blob
    header = next(
        row.cells
        for row in result.rows
        if row.kind == RowKind.WIDE and "Br. Maple" in " ".join(row.cells)
    )
    assert "Br. Maple\nRed Oak" in header

    markup["B4"] = 2
    raised = tmp_path / "premier_markup_raised.xlsx"
    wb.save(raised)
    assert detect_basis(raised, "Premier Woodcraft") == "unknown"

    markup["B4"] = 1
    markup["AB3"] = 2
    species = tmp_path / "premier_species_box.xlsx"
    wb.save(species)
    assert detect_basis(species, "Premier Woodcraft") == "unknown"


def test_premier_cached_second_finished_column_is_not_computed_from_the_first():
    """A cached Finished column is its own price. A formula with no cache is omitted."""
    from scripts.viztech_day20261205 import _parse_premier_sheet

    def _grid() -> list[list]:
        rows = [[None] * 10 for _ in range(11)]
        rows[7][0] = "ITEM #"
        rows[7][1] = "DESCRIPTION"
        rows[7][5] = "Br. Maple"
        rows[7][7] = "Cherry"
        rows[8][5] = "Finished"
        rows[8][7] = "Finished"
        rows[10][0] = "DX-1"
        rows[10][1] = "Sample desk"
        rows[10][3] = float(A)
        rows[10][4] = "=$D11*Markup!$AB$4"
        rows[10][5] = "=$E11*Markup!$B$4"
        rows[10][6] = "=$D11*Markup!$AB$5"
        rows[10][7] = "=$G11*Markup!$B$4"
        return rows

    factors = {4: Decimal("1"), 5: SPECIES}
    omitted = _parse_premier_sheet("Flat Top Desks", _grid(), factors, 2.7, set())
    omitted_blob = _blob(omitted)
    assert "Cherry" not in omitted_blob
    assert _money(A * SPECIES) not in omitted_blob

    cached = _grid()
    cached[10][7] = float(B)
    parsed = _parse_premier_sheet("Flat Top Desks", _grid(), factors, 2.7, set(), cached)
    header = next(row.cells for row in parsed if row.kind == RowKind.WIDE and row.cells[0] == "Item")
    assert header[-2:] == ["Br. Maple", "Cherry"]
    item = next(row.cells for row in _wide(parsed) if row.cells[0] == "DX-1")
    assert item[-2:] == [_money(A), _money(B)]
    assert _money(A * SPECIES) not in item


def test_premier_values_only_markup_publishes_cached_h(tmp_path):
    """No Markup! formulas. B4, AB3, and AB4 at 1 still mean wholesale.

    Column H is its own cached amount. It is not column F times the species factor.
    """
    wb = Workbook()
    markup = wb.active
    markup.title = "Markup"
    markup["B4"] = 1
    markup["AB3"] = 1
    markup["AB4"] = 1
    markup["AB5"] = float(SPECIES)
    desks = wb.create_sheet("Flat Top Desks")
    desks["A8"] = "ITEM #"
    desks["B8"] = "DESCRIPTION"
    desks["F8"] = "Br. Maple"
    desks["H8"] = "Cherry QSWO Hickory Hard Maple R. Walnut"
    desks["F9"] = "Finished"
    desks["H9"] = "Finished"
    desks["A11"] = "DX-9"
    desks["B11"] = "Sample desk"
    desks["F11"] = float(A)
    desks["H11"] = float(B)
    path = tmp_path / "premier-values-only.xlsx"
    wb.save(path)
    assert detect_basis(path, "Premier Woodcraft") == "wholesale"
    result = merge_builder_files([path], builder_name="Premier Woodcraft", multiplier=2.7)
    assert result.warnings == []
    item = next(row.cells for row in _wide(result.rows) if row.cells[0] == "DX-9")
    assert item[-2:] == [_money(A), _money(B)]
    blob = _blob(result.rows)
    assert _money(A * SPECIES) not in blob
    assert "Cherry" in blob and "R. Walnut" in blob


def test_ponvue_keeps_a_numbered_way_product_name():
    assert customer_text("*4 Way Picnic Table", 2.7) == "*4 Way Picnic Table"
    assert customer_text("12 Oak Way", 2.7) == ""
    rows = [
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard", "Wholesale Prem.", "Retail Premium"],
        ["PT-4", "*4 Way Picnic Table", "", float(A), float(B), float(C), float(D)],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    assert _wide(parsed)[0].cells[1] == "*4 Way Picnic Table"
    assert "—" not in _wide(parsed)[0].cells[1]


def test_ponvue_prints_a_negative_adjustment_in_the_price_column():
    from scripts.pdf_table_layout import _row_looks_like_header

    rows = [
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard"],
        ["NB-1", "Discount For No Bowl", "", -P],
        ["UT-1", "Umbrella Tightener", "", float(E)],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    assert not any(
        row.kind == RowKind.SUBHEAD and "Discount" in row.cells[0] for row in parsed
    )
    disc = next(row.cells for row in _wide(parsed) if row.cells[0] == "NB-1")
    retail = retail_from_amount(-P, 2.7)
    signed = f"-${abs(retail):,}"
    assert disc[1] == "Discount For No Bowl"
    assert signed not in disc[1]
    assert disc[2] == signed
    assert not _row_looks_like_header(disc)
    tight = next(row.cells for row in _wide(parsed) if row.cells[0] == "UT-1")
    assert tight[1] == "Umbrella Tightener"


def test_ponvue_keeps_miscellaneous_and_strips_page_and_trucking():
    rows = [
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard"],
        ["AA", "Alpine A1", "Page 6", float(A)],
        ["AFP", "Alpine Fun Park", "Page 8", float(B)],
        ["SC", "Summit Climber", "Page 4", float(C)],
        ["S360", "*Summit 360", "Page 2", float(D)],
        ["KK", "Kings Kastle", "Page 12", float(E)],
        ["KC", "Kings Challenger", "Page 14", float(F)],
        ["9994", "Alpine Set-Up", "(TRUCKING NOT INCLUDED)", float(G)],
        ["9995", "KK or KC Set-Up", "(TRUCKING NOT INCLUDED)", float(H)],
        ["9997", "*Summit 360 Set-Up", "(TRUCKING NOT INCLUDED)", float(I)],
        ["KKINST", "KK border installed (TRUCKING NOT INCLUDED)", "", float(J)],
        ["KCINST", "KC border installed (TRUCKING NOT INCLUDED)", "", float(K)],
        ["9990", "Set-up Trucking One-Way", "Per Mile From Richmond, IN", float(L)],
        ["WHOLESALE/SUGGESTED RETAIL PRICING 2026-B 2/17/2026\nMiscellaneous"],
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard"],
        ["CF-1", "Sample coffee table", "", float(M)],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    blob = _blob(parsed)
    assert "Page " not in blob
    assert "TRUCKING" not in blob
    assert "9990" not in blob
    assert "Richmond" not in blob
    assert "wholesale" not in blob.casefold()
    names = [row.cells[1] for row in _wide(parsed)]
    assert names[:6] == [
        "Alpine A1",
        "Alpine Fun Park",
        "Summit Climber",
        "*Summit 360",
        "Kings Kastle",
        "Kings Challenger",
    ]
    assert "Alpine Set-Up" in names
    assert "KK border installed" in names
    assert "KC border installed" in names
    assert any(row.kind == RowKind.SUBHEAD and row.cells[0] == "Miscellaneous" for row in parsed)
    assert any(row.cells[0] == "CF-1" for row in _wide(parsed))


def test_ponvue_keeps_a_repeated_section_heading_and_dedupes_notes():
    note = "Sample finish note that is long enough to stay a note and not a heading"
    short = "Sample gems are standard with each burner"
    rows = [
        ["Miscellaneous"],
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard"],
        ["AA", "First sample", "", float(A)],
        [note],
        [note],
        [short],
        [short],
        ["WHOLESALE/SUGGESTED RETAIL PRICING 2026-B 2/17/2026\nMiscellaneous"],
        ["Item No.", "", "", "Wholesale Std.", "Retail Standard"],
        ["BB", "Later sample", "", float(B)],
    ]
    parsed = parse_ponvue_rows(rows, 2.7)
    headings = [
        i
        for i, row in enumerate(parsed)
        if row.kind == RowKind.SUBHEAD and row.cells == ["Miscellaneous"]
    ]
    assert len(headings) == 2
    later = next(i for i, row in enumerate(parsed) if row.kind == RowKind.WIDE and row.cells[0] == "BB")
    assert headings[1] < later
    assert sum(1 for row in parsed if row.kind == RowKind.PROSE and row.cells == [note]) == 1
    assert sum(1 for row in parsed if row.cells == [short]) == 1


def test_infer_dates_prefer_printed_days_over_filename_stamps(tmp_path):
    def _book(name: str, phrase: str | None) -> Path:
        wb = Workbook()
        ws = wb.active
        if phrase:
            ws["A1"] = phrase
        path = tmp_path / name
        wb.save(path)
        return path

    playmor = _book("playmor__PM_2025_Pricelist_0825.xlsx", "2025")
    poly = _book("polyfusion__PFD_2026_Pricelist_0826.xlsx", "Prices Effective August 11, 2026")
    ponvue = _book("ponvue__PVC_2026_Pricelist_0226.xlsx", "WHOLESALE/SUGGESTED RETAIL PRICING 2026-B 2/17/2026")
    preferred = _book("preferred__PF_2021 Master Pricelist_07232021.xlsx", None)
    premier = _book("premier__PWC_2026_Pricelist_101926.xlsx", "Prices Effective 10-19-2026")
    assert infer_for_viztech_files([playmor]).isoformat() == "2025-08-01"
    assert infer_for_viztech_files([poly]).isoformat() == "2026-08-11"
    assert infer_for_viztech_files([ponvue]).isoformat() == "2026-02-17"
    assert infer_for_viztech_files([preferred]).isoformat() == "2021-07-23"
    assert infer_for_viztech_files([premier]).isoformat() == "2026-10-19"


def test_catalog_entries_and_pdfs():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name in BUILDERS:
        assert builders[name]["price_list_date"] == DATES[name]
        assert multipliers[name] == 2.7
        pdf = REPO_ROOT / builders[name]["pdf"]
        assert pdf.name == PDFS[name]
        assert pdf.is_file()
        import pdfplumber

        with pdfplumber.open(pdf) as doc:
            text = "\n".join((page.extract_text() or "") for page in doc.pages)
        assert not re.search(r"\b(?:wholesale|dealers?|costs?|sources?|supplied|scans?|approx)\b", text, re.I)
        assert not re.search(r"contact|call for|viztech|password", text, re.I)


def _day_pack_dir() -> Path | None:
    folder = Path("/tmp/viztech-day20261205/day20261205")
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


def test_pack_confirms_wholesale_and_row_counts():
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    for name, filename in PACK_FILES.items():
        path = root / filename
        assert detect_basis(path, name) == "wholesale"
        assert infer_for_viztech_files([path]).isoformat() == DATES[name]
        result = merge_builder_files([path], builder_name=name, multiplier=2.7)
        assert result.warnings == []
        sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
        assert sections == [SECTIONS[name]]
        assert len(_wide(result.rows)) == PACK_ITEMS[name]
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows)
        assert not re.search(r"\b(?:wholesale|dealers?|costs?|viztech|password)\b", blob, re.I)
        if name == "Premier Woodcraft":
            headers = [
                " ".join(row.cells)
                for row in result.rows
                if row.kind == RowKind.WIDE and row.cells[0] == "Item"
            ]
            assert headers
            woods = ("Cherry", "QSWO", "Hickory", "Hard Maple", "R. Walnut")
            assert any(all(wood in header for wood in woods) for header in headers)
            desk = next(row.cells for row in _wide(result.rows) if row.cells[0] == "36725THAED")
            assert desk[-2:] == ["$7,150", "$10,152"]
            assert "Prime Walnut - Add 30% to R. Walnut price" in blob
            assert "edgewood products are priced in 2-tone" in blob.casefold()
            assert "use column price of whatever wood species is used on top" in blob.casefold()
            assert "page 2" not in blob.casefold()
            assert "See Product Options" in blob
            assert "Add 15%" in blob and "Add 12%" in blob and "Add 22%" in blob
        if name == "PonVue Creations":
            misc = [
                i
                for i, row in enumerate(result.rows)
                if row.kind == RowKind.SUBHEAD and row.cells == ["Miscellaneous"]
            ]
            assert len(misc) == 2
            later_items = [
                i
                for i, row in enumerate(result.rows)
                if row.kind == RowKind.WIDE and row.cells[0] in {"2631", "2632", "2592A", "2592B", "2593A", "2593B"}
            ]
            assert later_items
            assert misc[1] < min(later_items)
            way = next(row.cells for row in _wide(result.rows) if row.cells[0] == "5970")
            assert way[1] == "*4 Way Picnic Table"
            assert "Page " not in blob
            assert "TRUCKING" not in blob
            assert not any(row.cells[0] == "9990" for row in _wide(result.rows))
            disc = next(row.cells for row in _wide(result.rows) if row.cells[0] == "5029")
            assert disc[1] == "Discount For No Bowl"
            assert disc[2] == "-$108"
            assert "-$" not in disc[1]
            assert not any(
                row.kind == RowKind.SUBHEAD and row.cells[0] == "Discount For No Bowl"
                for row in result.rows
            )
        if name == "Preferred Furnishings":
            assert "Master" not in blob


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
        built = tmp_path / PDFS[name]
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-05",
            output_path=built,
            compact_first_page=False,
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / PDFS[name])
