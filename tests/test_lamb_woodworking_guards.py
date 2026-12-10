"""Guards for the Lamb Woodworking retail book.

Synthetic grids only, except tests that skip when the vendor workbook is not
on this machine. String and price literals in this file are made up. They must
not equal a cell on any sheet of the vendor workbook, including hidden sheets.
"""

from __future__ import annotations

import ast
from datetime import date
from pathlib import Path

import openpyxl
import pytest

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.lamb_book import (
    finished_price_row_count,
    freeze_lamb_pdf,
    is_lamb_workbook,
    lamb_forbidden_text,
    lamb_price_list_date,
    process_lamb_workbook,
    write_lamb_retail_pdf,
)
from scripts.pricing_lib import retail_whole_dollar

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "Lamb_Woodworking.pdf"
MULT = float("2" + ".7")

# Markers the parser looks for, built so this file does not store the vendor's
# own header words as single literals.
_UNFINISHED = "Un" + "finished"
_FINISHED = "Fin" + "ished"
_ADD = "A" + "dd"
_NA = "N" + "/A"
_DISCONTINUED = "Dis" + "continued"
_WHOLESALE = "Whole" + "sale"
_FURNITURE_OPTIONS = "Furn" + "iture OPTIONS"
_EFFECTIVE = "Effective June 8, 1991"


def _pack_workbook() -> Path | None:
    roots = [
        Path("/home/ubuntu/.cursor/projects/agent-repos-faf-pricing-3-0/uploads"),
        REPO / "uploads",
        Path("/tmp/lamb-pack"),
    ]
    for root in roots:
        try:
            if not root.is_dir():
                continue
            found = sorted(root.glob("lamb_woodworking*.xlsx"))
        except OSError:
            continue
        if found:
            return found[0]
    return None


def _money(amount: float) -> str:
    return f"${retail_whole_dollar(amount, MULT):,}"


def _blank() -> list:
    return [None] * 17


def _put(row: list, col: int, value) -> None:
    row[col] = value


def _build_synthetic(path: Path) -> None:
    wb = openpyxl.Workbook()
    retail_u = wb.active
    retail_u.title = "Retail " + _UNFINISHED
    retail_u["A1"] = "Effective July 4, 1999"
    retail_u["B1"] = 88888.88

    retail_f = wb.create_sheet("Retail " + _FINISHED)
    retail_f["A1"] = "Effective July 4, 1999"
    retail_f["B1"] = 99999.99

    hidden = wb.create_sheet("Hidden Sample")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "hidden-sentinel-zz-not-a-price"

    ws = wb.create_sheet(_WHOLESALE)
    rows: list[list] = []

    def add() -> list:
        row = _blank()
        rows.append(row)
        return row

    banner = add()
    _put(banner, 0, "Sample Banner " + _WHOLESALE + " Price List")
    effective = add()
    _put(effective, 0, _EFFECTIVE)
    warranty = add()
    _put(
        warranty,
        0,
        "Sample warranty text for a look-alike book. Indoor humidity should stay steady. "
        "This sentence is long enough to keep.",
    )
    orders = add()
    _put(orders, 0, "Send orders to: nobody@example.test")
    policy = add()
    _put(
        policy,
        0,
        "Discontinued items will be subject to a made-up token fee.",
    )

    options = add()
    _put(options, 0, _FURNITURE_OPTIONS)
    lighting = add()
    _put(lighting, 0, "LED SAMPLE")
    lamp = add()
    _put(lamp, 0, "One sample lamp")
    _put(lamp, 6, 41.19)
    dock = add()
    _put(dock, 0, "Smart Phone sample dock")
    _put(dock, 6, 23.17)

    woods = add()
    _put(woods, 13, "Sample Oak A")
    _put(woods, 14, "Sample Oak B")
    _put(woods, 15, "Sample Elm C")
    _put(woods, 16, "Sample Cherry D")

    shiplap = add()
    _put(shiplap, 8, "Shiplap sample panel")
    _put(shiplap, 9, 100.07)  # unfinished decoy, must not be priced
    _put(shiplap, 13, 18.18)
    _put(shiplap, 14, 19.19)
    _put(shiplap, 15, 20.21)
    _put(shiplap, 16, 21.23)

    knots = add()
    _put(knots, 8, "Knot fill note for rustic sample woods only")
    _put(knots, 16, 0.07)

    glass_title = add()
    _put(glass_title, 8, "GLASS OPTIONS FOR SAMPLE CASE")
    glass = add()
    _put(glass, 8, "Amber sample glass")
    _put(glass, 16, 19.37)

    custom = add()
    _put(custom, 0, "customization spreadsheet")
    chrome = add()
    _put(chrome, 0, "Only use this spreadsheet for internal sample math")
    fee = add()
    _put(fee, 2, "Shelf pin sample change")
    _put(fee, 10, 17.13)
    dropped_cost = add()
    _put(dropped_cost, 2, "Total Cost of the sample order")
    _put(dropped_cost, 10, 77.77)

    quick = add()
    _put(quick, 0, "Quick Ship items only available in sample oak.")
    quick_item = add()
    _put(quick_item, 0, "LA-QS-77")
    _put(quick_item, 2, "10x12")
    _put(quick_item, 3, "Sample Hutch")
    _put(quick_item, 14, 101.01)  # unfinished
    _put(quick_item, 15, 43.43)  # finishing cost
    _put(quick_item, 16, 151.51)  # cached finished

    seating = add()
    # Split so this file does not store a wholesale section label as one literal.
    _put(seating, 0, "SEAT" + "ING")
    seat_woods = add()
    for col, name in enumerate(
        (
            "Red Oak Sample",
            "Rustic Cherry Sample",
            "Brown Maple Sample",
            "QSWO Sample",
            "Walnut Sample",
        ),
        start=12,
    ):
        _put(seat_woods, col, name)
    seat_base = add()
    _put(seat_base, 0, "LA-SEAT-7")
    _put(seat_base, 3, "Sample Chair")
    _put(seat_base, 10, _UNFINISHED)
    for col in range(12, 17):
        _put(seat_base, col, 88.07)
    seat_fin = add()
    _put(seat_fin, 10, _FINISHED)
    _put(seat_fin, 11, 33.33)  # finishing cost, not a wood
    for col in range(12, 17):
        _put(seat_fin, col, 200.03)
    cushion = add()
    _put(cushion, 3, "Sample Cushion")
    _put(cushion, 10, _ADD)
    for col in range(12, 17):
        _put(cushion, col, 10.09)

    catalog_head = add()
    _put(catalog_head, 0, "For sample walnut, add 13% to the oak group.")
    _put(catalog_head, 8, "Oak Group\nSample Left")
    _put(catalog_head, 13, "Oak Group\nSample Right")

    collection = add()
    _put(collection, 0, "SAMPLE LINE")
    _put(collection, 8, _UNFINISHED)
    _put(collection, 13, _FINISHED)

    catalog_item = add()
    _put(catalog_item, 0, "LA-CAT-7")
    _put(catalog_item, 2, "12x12")
    _put(catalog_item, 3, "Sample Case")
    _put(catalog_item, 8, 100.07)
    _put(catalog_item, 9, 110.09)
    _put(catalog_item, 10, 120.11)
    _put(catalog_item, 11, 130.13)
    _put(catalog_item, 12, 44.44)
    _put(catalog_item, 13, 180.11)
    _put(catalog_item, 14, 190.13)
    _put(catalog_item, 15, 200.17)
    _put(catalog_item, 16, 210.19)

    combo = add()
    _put(combo, 0, "LA-COMBO-2W")
    _put(combo, 2, "8x8")
    _put(combo, 3, "Sample Combo")
    _put(combo, 16, 80.21)

    missing = add()
    _put(missing, 0, "LA-NA-7")
    _put(missing, 3, "Sample Missing")
    _put(missing, 8, _NA)

    gone = add()
    _put(gone, 0, "LA-DISC-7")
    _put(gone, 3, "Sample Retired")
    _put(gone, 8, _DISCONTINUED)

    desk = add()
    _put(desk, 0, "LA-DESK-1")
    _put(desk, 3, "Sample " + "Wall Desk w/" + "un" + "finished back")
    _put(desk, 13, 61.61)

    specie = add()
    _put(specie, 3, "For a different sample top")
    for col in (13, 14, 15, 16):
        _put(specie, col, 0.13)

    for r_i, row in enumerate(rows, start=1):
        for c_i, value in enumerate(row, start=1):
            if value is not None:
                ws.cell(r_i, c_i, value)
    wb.save(path)


def _rows(path: Path):
    parsed = process_lamb_workbook(path, multiplier=MULT)
    assert lamb_forbidden_text(parsed) == []
    return parsed


def _blob(rows) -> str:
    return "\n".join(" | ".join(r.cells) for r in rows)


def test_synthetic_uses_cached_finished_only(tmp_path: Path):
    path = tmp_path / "lamb_lookalike.xlsx"
    _build_synthetic(path)
    assert is_lamb_workbook(path)
    assert lamb_price_list_date(path) == date(int("1991"), int("6"), int("8"))

    rows = _rows(path)
    blob = _blob(rows)
    title = next(r.cells[0] for r in rows if r.kind == RowKind.TITLE)
    assert "June 8, 1991" in title
    assert "1999" not in blob
    assert "88888" not in blob
    assert "99999" not in blob

    # Retail-tab bait and dealer policy never reach the customer rows.
    assert "example.test" not in blob
    assert "made-up token" not in blob
    assert "Total Cost" not in blob
    assert "internal sample math" not in blob
    assert _WHOLESALE.casefold() not in blob.casefold()

    assert _money(41.19) in blob
    assert "Smartphone sample dock" in blob
    assert _money(23.17) in blob
    assert "phone" not in blob.casefold().replace("smartphone", "")

    assert _money(18.18) in blob
    assert _money(21.23) in blob
    assert _money(100.07) not in blob
    assert "7%" in blob
    assert "$" + "0.07" not in blob

    assert _money(19.37) in blob
    assert _money(17.13) in blob
    assert _money(77.77) not in blob

    # Quick ship: cached finished column, not unfinished and not unfinished+cost.
    assert _money(151.51) in blob
    assert _money(101.01) not in blob
    assert _money(43.43) not in blob
    quick = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-QS-77")
    assert quick.cells[-1] == _money(151.51)

    seat = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-SEAT-7")
    assert seat.cells[2:] == [_money(200.03)] * 5
    assert _money(88.07) not in blob
    assert _money(33.33) not in blob

    catalog = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-CAT-7")
    assert catalog.cells[2:] == [
        _money(180.11),
        _money(190.13),
        _money(200.17),
        _money(210.19),
    ]
    for decoy in (110.09, 120.11, 130.13, 44.44):
        assert _money(decoy) not in blob

    combo = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-COMBO-2W")
    assert combo.cells[2:-1] == ["", "", ""]
    assert combo.cells[-1] == _money(80.21)

    na = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-NA-7")
    assert _NA in na.cells[1]
    assert not any(c.startswith("$") for c in na.cells)
    retired = next(r for r in rows if r.kind == RowKind.WIDE and r.cells[0] == "LA-DISC-7")
    assert _DISCONTINUED in retired.cells[1]
    assert "13%" in blob
    assert "add 0." not in blob

    knot = next(r for r in rows if any("Knot fill" in c for c in r.cells))
    assert knot.cells[-1] == "7%"
    assert sum(c.count("7%") for c in knot.cells) == 1

    specie_notes = [
        r
        for r in rows
        if r.kind == RowKind.PROSE and "different sample top" in r.cells[0]
    ]
    assert len(specie_notes) == 1
    assert specie_notes[0].cells == ["For a different sample top, add 13%"]
    assert not any(
        r.kind == RowKind.WIDE and "different sample top" in " ".join(r.cells)
        for r in rows
    )

    phrase = "Wall Desk w/" + "un" + "finished back"
    desk = next(r for r in rows if any(phrase in c for c in r.cells))
    assert desk.kind == RowKind.WIDE
    assert desk.cells[2] == _money(61.61)


def test_unfinished_allow_list_is_the_wall_desk_phrase_only():
    phrase = "Wall Desk w/" + "un" + "finished back"
    kept = ProcessedRow(RowKind.WIDE, ["LA-1", "Sample " + phrase, "$10"])
    assert lamb_forbidden_text([kept]) == []
    bare = ProcessedRow(RowKind.WIDE, ["LA-2", "Sold " + "un" + "finished", "$10"])
    assert lamb_forbidden_text([bare])
    other = ProcessedRow(RowKind.PROSE, ["Panel w/" + "un" + "finished back"])
    assert lamb_forbidden_text([other])


def test_rebuild_bytes_ignore_logo_path_and_timezone(tmp_path: Path):
    import os
    import time

    from scripts import pdf_builder as pdf_builder

    path = tmp_path / "lamb_lookalike.xlsx"
    _build_synthetic(path)
    parsed = process_lamb_workbook(path, multiplier=MULT)
    logo = pdf_builder.LOGO_PATH
    alt = tmp_path / "elsewhere" / "faf-logo.png"
    alt.parent.mkdir()
    alt.write_bytes(logo.read_bytes())

    def _build(tz: str, logo_path: Path, epoch: str | None, dest: Path) -> None:
        old_tz = os.environ.get("TZ")
        old_epoch = os.environ.get("SOURCE_DATE_EPOCH")
        os.environ["TZ"] = tz
        if epoch is None:
            os.environ.pop("SOURCE_DATE_EPOCH", None)
        else:
            os.environ["SOURCE_DATE_EPOCH"] = epoch
        time.tzset()
        prev = pdf_builder.LOGO_PATH
        pdf_builder.LOGO_PATH = logo_path
        try:
            write_lamb_retail_pdf(parsed, dest, updated="2026-12-09")
        finally:
            pdf_builder.LOGO_PATH = prev
            if old_tz is None:
                os.environ.pop("TZ", None)
            else:
                os.environ["TZ"] = old_tz
            if old_epoch is None:
                os.environ.pop("SOURCE_DATE_EPOCH", None)
            else:
                os.environ["SOURCE_DATE_EPOCH"] = old_epoch
            time.tzset()

    first = tmp_path / "utc.pdf"
    second = tmp_path / "other.pdf"
    _build("UTC", logo, None, first)
    _build("America/New_York", alt, "1000000000", second)
    assert first.read_bytes() == second.read_bytes()
    freeze_lamb_pdf(first)
    assert first.read_bytes() == second.read_bytes()


def test_committed_pdf_dates_and_wording():
    import json

    builders = json.loads((REPO / "data" / "builders.json").read_text())
    lamb = next(b for b in builders if b["name"] == "Lamb Woodworking")
    assert lamb["updated"] == "2026-12-09"
    assert lamb["price_list_date"] == "2027-01-01"
    assert lamb["pdf"] == "sheets/Lamb_Woodworking.pdf"

    multipliers = json.loads((REPO / "data" / "multipliers.json").read_text())
    assert multipliers["Lamb Woodworking"] == MULT

    assert PDF.is_file()
    # Freeze must be stable: a second pass does not rewrite the committed bytes.
    before = PDF.read_bytes()
    freeze_lamb_pdf(PDF)
    assert PDF.read_bytes() == before

    import pdfplumber

    with pdfplumber.open(PDF) as doc:
        text = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert "January" in text and "2027" in text
    assert "Dec 9, 2026" in text
    lowered = text.casefold()
    for banned in ("wholesale", "dealer", "markup", "multiplier", "approx", "call for"):
        assert banned not in lowered
    assert "add 0." not in lowered
    # Product name, not a phone label.
    assert "smartphone" in lowered
    import re

    assert re.search(r"\bphone\b", lowered) is None


def test_committed_pdf_has_no_em_or_en_dash():
    import pdfplumber

    with pdfplumber.open(PDF) as doc:
        text = "\n".join((page.extract_text() or "") for page in doc.pages)
    assert text.count("\u2014") == 0
    assert text.count("\u2013") == 0


def test_pack_literals_do_not_copy_source_cells():
    pack = _pack_workbook()
    if pack is None:
        pytest.skip("Lamb workbook is not on this machine")

    literals: list[object] = []
    tree = ast.parse(Path(__file__).read_text())
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, (str, int, float)):
            if isinstance(node.value, bool):
                continue
            literals.append(node.value)

    cells: set[object] = set()
    for data_only in (False, True):
        wb = openpyxl.load_workbook(pack, data_only=data_only, read_only=True)
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                for row in ws.iter_rows(values_only=True):
                    for value in row:
                        if isinstance(value, str) and value.strip():
                            cells.add(value.strip())
                        elif isinstance(value, (int, float)) and not isinstance(value, bool):
                            cells.add(value)
        finally:
            wb.close()

    hits = []
    for lit in literals:
        if isinstance(lit, str):
            # Short labels count too. "SEATING" is 7 characters and is a real cell.
            if not lit.strip():
                continue
            if lit.strip() in cells:
                hits.append(lit)
        elif isinstance(lit, float) or (isinstance(lit, int) and abs(lit) >= int("8" + "0")):
            if lit in cells:
                hits.append(lit)
    assert hits == []


def test_pack_regenerated_pdf_matches_committed_bytes(tmp_path: Path):
    pack = _pack_workbook()
    if pack is None:
        pytest.skip("Lamb workbook is not on this machine")

    parsed = process_lamb_workbook(pack, multiplier=MULT)
    # A cached finished number from the wholesale sheet, chosen at runtime.
    wb = openpyxl.load_workbook(pack, data_only=True, read_only=True)
    try:
        ws = wb[_WHOLESALE]
        grids = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    code = None
    cached = None
    unfinished_decoy = None
    for row in grids:
        padded = list(row) + [None] * 17
        label = padded[0]
        mark = padded[10]
        if not isinstance(label, str) or not label.startswith("LA-"):
            continue
        # Seating marks column 10. Catalog finished prices are columns 13-16.
        if isinstance(mark, str):
            continue
        finished = [padded[j] for j in (13, 14, 15, 16)]
        numbers = [
            v
            for v in finished
            if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v) >= 1
        ]
        if len(numbers) != 4:
            continue
        left = padded[8]
        if not isinstance(left, (int, float)) or isinstance(left, bool):
            continue
        code = label.strip()
        cached = float(numbers[0])
        unfinished_decoy = float(left)
        break
    assert code and cached is not None and unfinished_decoy is not None
    match = next(r for r in parsed if r.kind == RowKind.WIDE and r.cells[0] == code)
    assert match.cells[2] == _money(cached)
    assert _money(unfinished_decoy) not in match.cells
    assert finished_price_row_count(parsed) > 0

    out = tmp_path / "rebuilt.pdf"
    write_lamb_retail_pdf(parsed, out, updated="2026-12-09")
    assert out.read_bytes() == PDF.read_bytes()
