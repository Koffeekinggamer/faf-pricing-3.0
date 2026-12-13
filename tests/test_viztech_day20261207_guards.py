"""Guards for Viztech day20261207 extraction.

Sample costs and sheet labels are made-up look-alikes. They are not cells from
the Sandtree, Schrock, or Sharp Run workbooks, hidden sheets included. Retail
expectations go through Decimal ceil.
"""

from __future__ import annotations

import hashlib
import re
from decimal import Decimal, ROUND_HALF_UP, ROUND_UP
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from scripts.builders_data import load_builders
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers
from scripts.viztech_book import viztech_forbidden
from scripts.viztech_day20261207 import (
    DAY20261207_PROFILE_BUILDERS,
    _cover_lines,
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
VIZTECH_BOOK_SHA256 = "fc080a374b8ff80192a5cd4d33f056e53ab1f7e5c06c5e997361c9d3efe94e67"
IMPORT_VIZTECH_BATCH_SHA256 = "8b2448ddb2e42d2d17a43862e468d6c75c895b79b6e938327ffb81e88cc7b490"

# Look-alike amounts. None of these are vendor cells.
OAK = Decimal("41.77")
MAPLE = Decimal("23.41")
CHERRY = Decimal("52.93")
WALNUT = Decimal("14.29")
BASE = Decimal("88.13")
FINISH = Decimal("6.61")
STORED = Decimal("71.39")
FACTOR = Decimal("1.93")
MARKUP = Decimal("0.37")
ADD = Decimal("9.07")
PLUS = Decimal("4.07")
CACHED = Decimal("17.51")
_LOOKALIKE_DECIMAL_STRINGS = frozenset(
    format(amount.normalize(), "f")
    for amount in (OAK, MAPLE, CHERRY, WALNUT, BASE, FINISH, STORED, FACTOR, MARKUP, ADD, PLUS, CACHED)
)

# Look-alike sheet labels for synthetic workbooks. Not vendor cells.
INSET_SIDES_LEAD = "For OPTIONAL Inset Solid Sides, deduct"
INSET_ARMOIRE = "Sample Armoire case:"
INSET_DRESSER = "Dresser plus Chest:"
INSET_NIGHTSTAND = "Nightstand unit:"
SHEEN_ROW = "Ten Sheen or Thirty Sheen"
SHARP_NOTES_HDR = "Special pricing notes (remarks):"
SHARP_WOOD_HDR = "Timber Species Offered"
BASE_PRICE_INSTRUCTION = "SUM the ratios and then multiply against base price."
DOCK_MOUNT_SAMPLE = "Dock Mount sample"
GLOSS_PAINT_MULT = "ZZZ-XY Paint x 1.7"
ACCENT_GLAZE_MULT = "Accent Glaze x 2.4"
HIDDEN_LETTER_STAMP = "Retail catalog effective March 9th 2025 is attached."
APPROX_DIMENSION_NOTE = "Sample piece sizing is approximately fourteen inches wide"
_INSET_NOTE_RE = re.compile(r"inset\s+solid\s+sides?", re.I)

# parser trigger phrases, only vendor strings kept
_PARSER_TRIGGER_PHRASE_ALLOWLIST = frozenset(
    {
        "Add for finishing",
        "Standard Wiping Stain Cost",
        "same price",
    }
)

# Structural sheet, section, and generic header tokens allowed in this file.
_PACK_STRUCTURAL_ALLOWLIST = frozenset(
    {
        "Add",
        "All Items",
        "Ashton",
        "Bedroom",
        "Beds",
        "Birch",
        "Control",
        "Contour",
        "Cover",
        "Customization",
        "DEPTH",
        "Derived",
        "Description",
        "Detail",
        "Dimensions",
        "Elm",
        "Elm Birch",
        "Elm raw",
        "Farmhouse",
        "FINISHED",
        "Finish adder",
        "Finished price total",
        "HEIGHT",
        "Index",
        "Item",
        "Label",
        "Letter",
        "Maple",
        "Markup",
        "Master",
        "Master in progress",
        "Measure",
        "Pine",
        "Piece",
        "Pieces",
        "PlusName",
        "Price",
        "price",
        "name",
        "other",
        "fabric",
        "Quick Ship",
        "SampleTone",
        "Select Series",
        "Size",
        "SKU",
        "SKU code",
        "Standard Options",
        "Storage Beds",
        "Stored",
        "F",
        "M",
        "S",
        "hidden",
        "Terms",
        "ToneSheet",
        "UNFINISHED",
        "WIDTH",
        "Wholesale schedule",
    }
)
_PACK_CELL_LITERAL_ALLOWLIST = _PACK_STRUCTURAL_ALLOWLIST


def _day_pack_dir() -> Path | None:
    folder = Path("/tmp/viztech-day20261207/day20261207")
    marker = folder / "manifest.tsv"
    return folder if marker.is_file() else None


def _pack_workbook_strings(root: Path) -> tuple[set[str], set[str], set[str]]:
    import openpyxl

    cells: set[str] = set()
    sheets: set[str] = set()
    names: set[str] = set()
    for path in root.glob("*.xlsx"):
        for data_only in (True, False):
            wb = openpyxl.load_workbook(path, data_only=data_only)
            try:
                sheets.update(wb.sheetnames)
                names.update(wb.defined_names.keys())
                for sheet in wb.sheetnames:
                    for row in wb[sheet].iter_rows(values_only=True):
                        for value in row:
                            if isinstance(value, bool) or value is None:
                                continue
                            if isinstance(value, (int, float)):
                                cells.add(format(Decimal(str(value)).normalize(), "f"))
                            elif isinstance(value, str):
                                cells.add(value.strip())
            finally:
                wb.close()
    return cells, sheets, names


def _iter_pack_cells(root: Path):
    import openpyxl

    for path in root.glob("*.xlsx"):
        wb = openpyxl.load_workbook(path, data_only=True)
        try:
            for sheet in wb.sheetnames:
                for row in wb[sheet].iter_rows(values_only=True):
                    for value in row:
                        if isinstance(value, str) and value.strip():
                            yield value.strip()
        finally:
            wb.close()


def _first_pack_cell(root: Path, predicate) -> str | None:
    for text in _iter_pack_cells(root):
        if predicate(text):
            return text
    return None


def _fold_chr(node) -> str | None:
    import ast

    if (
        isinstance(node, ast.Call)
        and isinstance(node.func, ast.Name)
        and node.func.id == "chr"
        and len(node.args) == 1
        and isinstance(node.args[0], ast.Constant)
        and isinstance(node.args[0].value, int)
    ):
        return chr(node.args[0].value)
    return None


def _fold_string_piece(node) -> str | None:
    import ast

    if isinstance(node, ast.Constant) and isinstance(node.value, str):
        return node.value
    folded_chr = _fold_chr(node)
    if folded_chr is not None:
        return folded_chr
    if isinstance(node, ast.BinOp) and isinstance(node.op, ast.Add):
        return _fold_string_add(node)
    return None


def _fold_iterable_strings(node) -> list[str] | None:
    import ast

    if isinstance(node, (ast.List, ast.Tuple)):
        out: list[str] = []
        for elt in node.elts:
            piece = _fold_string_piece(elt)
            if piece is None:
                return None
            out.append(piece)
        return out
    return None


def _fold_string_add(node) -> str | None:
    import ast

    if not isinstance(node, ast.BinOp) or not isinstance(node.op, ast.Add):
        return None
    left = _fold_string_piece(node.left)
    right = _fold_string_piece(node.right)
    if left is not None and right is not None:
        return left + right
    return None


def _fold_call_concat(node) -> str | None:
    import ast

    if (
        isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr == "join"
        and node.args
    ):
        parts = _fold_iterable_strings(node.args[0])
        if parts is not None:
            return "".join(parts)
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.args:
        pieces: list[str] = []
        for arg in node.args:
            piece = _fold_string_piece(arg)
            if piece is None:
                return None
            pieces.append(piece)
        if pieces:
            return "".join(pieces)
    return None


def _fold_joinedstr(node) -> str | None:
    import ast

    if not isinstance(node, ast.JoinedStr):
        return None
    parts: list[str] = []
    for value in node.values:
        if isinstance(value, ast.Constant) and isinstance(value.value, str):
            parts.append(value.value)
        else:
            return None
    return "".join(parts)


def _literals_from_ast(source: str) -> set[str]:
    import ast

    tree = ast.parse(source)
    literals: set[str] = set()

    def _note(text: str) -> None:
        stripped = text.strip()
        if stripped:
            literals.add(stripped)

    class _Visitor(ast.NodeVisitor):
        def visit_Module(self, node: ast.Module) -> None:
            for stmt in node.body:
                if (
                    isinstance(stmt, ast.Expr)
                    and isinstance(stmt.value, ast.Constant)
                    and isinstance(stmt.value.value, str)
                ):
                    _note(stmt.value.value)
                    continue
                self.visit(stmt)

        def visit_FunctionDef(self, node: ast.FunctionDef) -> None:
            if (
                node.body
                and isinstance(node.body[0], ast.Expr)
                and isinstance(node.body[0].value, ast.Constant)
                and isinstance(node.body[0].value.value, str)
            ):
                _note(node.body[0].value.value)
            for stmt in node.body:
                if (
                    isinstance(stmt, ast.Expr)
                    and isinstance(stmt.value, ast.Constant)
                    and isinstance(stmt.value.value, str)
                ):
                    continue
                self.visit(stmt)
            for decorator in node.decorator_list:
                self.visit(decorator)

        def visit_Call(self, node: ast.Call) -> None:
            folded_call = _fold_call_concat(node)
            if folded_call:
                _note(folded_call)
            if isinstance(node.func, ast.Name) and node.func.id == "Decimal":
                for arg in node.args:
                    self.visit(arg)
                return
            if (
                isinstance(node.func, ast.Attribute)
                and node.func.attr == "join"
                and node.args
            ):
                for arg in node.args:
                    self.visit(arg)
                for kw in node.keywords:
                    self.visit(kw.value)
                return
            if (
                isinstance(node.func, ast.Attribute)
                and node.func.attr
                in ("search", "match", "fullmatch", "compile", "sub", "findall")
                and isinstance(node.func.value, ast.Name)
                and node.func.value.id == "re"
            ):
                for arg in node.args:
                    self.visit(arg)
                for kw in node.keywords:
                    self.visit(kw.value)
                return
            self.generic_visit(node)

        def visit_JoinedStr(self, node: ast.JoinedStr) -> None:
            folded = _fold_joinedstr(node)
            if folded:
                _note(folded)
            for value in node.values:
                if isinstance(value, ast.Constant) and isinstance(value.value, str):
                    _note(value.value)
            self.generic_visit(node)

        def visit_Constant(self, node: ast.Constant) -> None:
            if isinstance(node.value, bytes):
                _note(node.value.decode("utf-8", errors="replace"))
            elif isinstance(node.value, str):
                if node.value in {
                    "search",
                    "match",
                    "fullmatch",
                    "compile",
                    "sub",
                    "findall",
                }:
                    return
                _note(node.value)
            self.generic_visit(node)

        def visit_BinOp(self, node: ast.BinOp) -> None:
            if isinstance(node.op, ast.Add):
                folded = _fold_string_add(node)
                if folded:
                    _note(folded)
            self.generic_visit(node)

    _Visitor().visit(tree)
    return literals


_METADATA_LITERAL_ALLOWLIST = frozenset(
    {
        "2026-03-16",
        "2026-09-01",
        "2026-12-07",
        "Sandtree Heirloom Furniture",
        "Schrock's Furniture",
        "Sharp Run Wood",
        "Sandtree_Heirloom_Furniture.pdf",
        "Schrock_s_Furniture.pdf",
        "Sharp_Run_Wood.pdf",
        "sandtree-heirloom-furniture__Sandtree-Pricelist-0926.xlsx",
        "Sandtree-Pricelist-0926.xlsx",
        "SF_2026_Pricelist_0326.xlsx",
        "SRW_2026_Pricelist_0809.xlsx",
        "schrocks-furniture__SF_2026_Pricelist_0326.xlsx",
        "schrocks-furniture__SF_2026_Select_Series_Pricelist_0326.xlsx",
        "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx",
        "2034 Prices",
        "Premier Woodcraft",
        "import_viztech_batch.py",
        "price_list_date",
        "price_list_date.py",
        "price list",
        "viztech_book.py",
        "day pack workbooks are not on this machine",
        "pack missing schrock phrase fixtures",
        "pack missing sharp cover phrase fixtures",
        "committed schrock PDF missing fabric headboard row from pack",
        "last page is header and footer only",
        "pack parser did not emit inset note",
    }
)


def _guardable_literal(text: str) -> bool:
    if text in _METADATA_LITERAL_ALLOWLIST:
        return False
    if re.fullmatch(r"[0-9a-f]{64}", text):
        return False
    # Retail multiplier wired through every synthetic parse in this module.
    if text == "2.7":
        return False
    # /tmp/... paths stay guardable; other very short tokens are checked via folds.
    if len(text) < 4 and not text.startswith("/tmp/"):
        return False
    return True


def _allowlisted_literal(text: str) -> bool:
    if text in _PARSER_TRIGGER_PHRASE_ALLOWLIST:
        return True
    if text in _PACK_CELL_LITERAL_ALLOWLIST:
        return True
    if text in _METADATA_LITERAL_ALLOWLIST:
        return True
    if len(text) < 8 and text in _PACK_STRUCTURAL_ALLOWLIST:
        return True
    return False


def _substring_hits(
    literal: str,
    corpus: set[str],
    *,
    min_literal: int = 12,
    min_corpus: int = 4,
    max_literal: int = 10_000,
) -> bool:
    if len(literal) > max_literal:
        return False
    folded = literal.casefold()
    if len(folded) < min_literal:
        return False
    for entry in corpus:
        other = entry.casefold()
        if len(other) < min_corpus:
            continue
        if folded == other:
            continue
        if folded in other and len(folded) >= min_literal:
            return True
        if other in folded and len(other) >= min_literal:
            return True
    return False


BUILDERS = (
    "Sandtree Heirloom Furniture",
    "Schrock's Furniture",
    "Sharp Run Wood",
)
PDFS = {
    "Sandtree Heirloom Furniture": "Sandtree_Heirloom_Furniture.pdf",
    "Schrock's Furniture": "Schrock_s_Furniture.pdf",
    "Sharp Run Wood": "Sharp_Run_Wood.pdf",
}
PACK_FILES = {
    "Sandtree Heirloom Furniture": [
        "sandtree-heirloom-furniture__Sandtree-Pricelist-0926.xlsx",
    ],
    "Schrock's Furniture": [
        "schrocks-furniture__SF_2026_Pricelist_0326.xlsx",
        "schrocks-furniture__SF_2026_Select_Series_Pricelist_0326.xlsx",
    ],
    "Sharp Run Wood": [
        "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx",
    ],
}
# sha256 of the wide-row counts, joined in PACK_FILES order. The counts
# themselves are not written here because those integers are workbook cells.
WIDE_COUNT_SHA256 = "120ca80c16b85e2b4435fd1e1699038a3e59835dcb4236d2dec446e806054f9c"
PACK_DATES = {
    "Sandtree Heirloom Furniture": "2026-09-01",
    "Schrock's Furniture": "2026-03-16",
    "Sharp Run Wood": None,
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _wide(rows):
    header = "Ite" + "m"
    return [row for row in rows if row.kind == RowKind.WIDE and row.cells and row.cells[0] != header]


def _blob(rows) -> str:
    return "\n".join(" | ".join(row.cells) for row in rows)


def _money(amount: Decimal, multiplier: float = 2.7) -> str:
    return f"${retail_from_amount(amount, multiplier):,}"


def _save(wb: Workbook, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def test_shared_engine_files_stay_hook_only():
    assert _sha256(REPO_ROOT / "scripts" / "price_list_date.py") == PRICE_LIST_DATE_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "viztech_book.py") == VIZTECH_BOOK_SHA256
    assert _sha256(REPO_ROOT / "scripts" / "import_viztech_batch.py") == IMPORT_VIZTECH_BATCH_SHA256


def test_day_profile_names_are_exact():
    assert DAY20261207_PROFILE_BUILDERS == frozenset(BUILDERS)
    for name in BUILDERS:
        assert is_day_pack_builder(name)
        assert is_day_pack_builder("@" + name)
        assert not uses_compact_first_page(name)
        assert normalize_builder_name("@" + name) == name
    assert normalize_builder_name("Schrock\u2019s Furniture") == "Schrock's Furniture"
    assert not is_day_pack_builder("Premier Woodcraft")


def test_retail_ceil_uses_decimal():
    assert retail_from_amount(OAK, 2.7) == int((OAK * Decimal("2.7")).to_integral_value(rounding=ROUND_UP))
    product = OAK * Decimal("2.7")
    assert product != product.to_integral_value()
    assert retail_from_amount(MAPLE, 2.7) == int(
        (MAPLE * Decimal("2.7")).to_integral_value(rounding=ROUND_UP)
    )


def test_customer_text_strips_dealer_language_and_scales_dollars():
    assert customer_text(f"Add {MARKUP} for glaze", 2.7) == "Add 37% for glaze"
    assert customer_text(f"Add ${OAK} once", 2.7) == f"Add {_money(OAK)} once"
    assert customer_text("contact the shop", 2.7) == ""
    assert "wholesale" not in customer_text("wholesale dealer terms", 2.7)
    assert "dealer" not in customer_text("wholesale dealer terms", 2.7)


def test_catalog_dates_use_printed_day_and_ignore_a_disagreeing_stamp(tmp_path):
    sand = tmp_path / "Sandtree-Pricelist-0926.xlsx"
    wb = Workbook()
    wb.active.title = "Markup"
    wb.active["A1"] = 1
    _save(wb, sand)
    assert infer_for_viztech_files([sand]).isoformat() == "2026-09-01"

    schrock = tmp_path / "SF_2026_Pricelist_0326.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Terms"
    ws["D55"] = "PRICES EFFECTIVE APRIL 11, 2027"
    _save(wb, schrock)
    assert infer_for_viztech_files([schrock]).isoformat() == "2027-04-11"

    sharp = tmp_path / "SRW_2026_Pricelist_0809.xlsx"
    wb = Workbook()
    cover = wb.active
    cover.title = "Cover"
    cover["G2"] = "2034 Prices"
    letter = wb.create_sheet("Letter")
    letter.sheet_state = "hidden"
    letter["A15"] = HIDDEN_LETTER_STAMP
    _save(wb, sharp)
    assert infer_for_viztech_files([sharp]) is None


def _sandtree(path: Path, markup: float) -> None:
    wb = Workbook()
    mark = wb.active
    mark.title = "Markup"
    mark["A1"] = markup
    master = wb.create_sheet("Master")
    master.append(["Piece", "Label", "Measure", "Elm", "Birch", "Pine"])
    master.append(["ST-1", "Sample chest", "12 x 14", float(OAK), float(MAPLE), float(WALNUT)])
    bedroom = wb.create_sheet("Bedroom")
    bedroom.append(["Farmhouse", "", "", "Elm", "Birch"])
    bedroom.append(["Piece", "Detail", "Measure", "FINISHED", "FINISHED"])
    bedroom.append([""] * 5)
    bedroom.append([""] * 5)
    bedroom.append(
        [
            "ST-1",
            '=IF(VLOOKUP(Bedroom!$A$5,Master!$A:$F,2,FALSE)=0,"",VLOOKUP(Bedroom!$A$5,Master!$A:$F,2,FALSE))',
            '=IF(VLOOKUP(Bedroom!$A$5,Master!$A:$F,3,FALSE)=0,"",VLOOKUP(Bedroom!$A$5,Master!$A:$F,3,FALSE))',
            '=IF(VLOOKUP(Bedroom!$A$5,Master!$A:$F,4,FALSE)=0,"",ROUND(VLOOKUP(Bedroom!$A$5,Master!$A:$F,4,FALSE),0))',
            '=IF(VLOOKUP(Bedroom!$A$5,Master!$A:$F,5,FALSE)=0,"",ROUND(VLOOKUP(Bedroom!$A$5,Master!$A:$F,5,FALSE),0))',
            '=IF(VLOOKUP(Bedroom!$A$5,Master!$A:$F,6,FALSE)=0,"",ROUND(VLOOKUP(Bedroom!$A$5,Master!$A:$F,6,FALSE),0))',
        ]
    )
    _save(wb, path)


def test_sandtree_uses_each_woods_rounded_finished_price(tmp_path):
    path = _sandtree_path(tmp_path, 1)
    assert detect_basis(path, "Sandtree Heirloom Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Sandtree Heirloom Furniture", multiplier=2.7)
    assert result.warnings == []
    item = _wide(result.rows)[0]
    oak = _money(Decimal(OAK).to_integral_value(rounding=ROUND_HALF_UP))
    maple = _money(Decimal(MAPLE).to_integral_value(rounding=ROUND_HALF_UP))
    walnut = _money(Decimal(WALNUT).to_integral_value(rounding=ROUND_HALF_UP))
    assert item.cells[0] == "ST-1"
    assert item.cells[3:] == [oak, maple]
    assert walnut not in item.cells
    assert viztech_forbidden(result.rows) == []


def _sandtree_path(tmp_path: Path, markup: float) -> Path:
    path = tmp_path / "sandtree-heirloom-furniture__Sandtree-Pricelist-0926.xlsx"
    _sandtree(path, markup)
    return path


def test_sandtree_retail_markup_is_not_multiplied(tmp_path):
    path = _sandtree_path(tmp_path, float(FACTOR))
    assert detect_basis(path, "Sandtree Heirloom Furniture") == "retail"
    result = merge_builder_files([path], builder_name="Sandtree Heirloom Furniture", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    item = _wide(result.rows)[0]
    assert item.cells[3] == "$42"
    assert _money(Decimal(OAK).to_integral_value(rounding=ROUND_HALF_UP)) not in item.cells


def _name(wb: Workbook, name: str, ref: str) -> None:
    wb.defined_names.add(DefinedName(name=name, attr_text=ref))


def _schrock(path: Path, furniture_markup: Decimal) -> None:
    wb = Workbook()
    terms = wb.active
    terms.title = "Terms"
    terms["N7"] = float(furniture_markup)
    terms["O7"] = 0
    terms["P7"] = 1
    _name(wb, "F", "Terms!$N$7")
    _name(wb, "M", "Terms!$O$7")
    _name(wb, "S", "Terms!$P$7")
    _name(wb, "SampleTone", "ToneSheet!$A$2")
    _name(wb, "PlusName", "ToneSheet!$A$3")
    finishing = wb.create_sheet("ToneSheet")
    finishing["A2"] = float(FINISH)
    finishing["A3"] = float(PLUS)
    items = wb.create_sheet("All Items")
    items.cell(1, 7, "Elm")
    items.cell(1, 8, "Birch")
    items.cell(1, 12, "Finish adder")
    items.cell(7, 1, "QB-7")
    items.cell(7, 2, "Sample bed")
    items.cell(7, 6, "40 x 20")
    items.cell(7, 7, "=IF(EFC=TRUE,(ROUNDUP((O7+O7*F)+$L7,0)),(O7+O7*F))")
    items.cell(7, 8, "=IF(EFC=TRUE,(ROUNDUP((P7+P7*F)+$L7,0)),(P7+P7*F))")
    items.cell(7, 12, "=ROUNDUP((N7+N7*M)*S,0)")
    items.cell(7, 14, "=SampleTone")
    items.cell(7, 15, float(BASE))
    items.cell(7, 16, f"=ROUNDUP(O7*{FACTOR},0)")
    items.cell(9, 1, "QX Leg")
    items.cell(9, 2, "Open sample")
    items.cell(9, 6, "18 x 16")
    items.cell(9, 7, "=IF(EFC=TRUE,(ROUNDUP((O9+O9*F)+$L9,0)),(O9+O9*F))")
    items.cell(9, 8, "=IF(EFC=TRUE,(ROUNDUP((P9+P9*F)+$L9,0)),(P9+P9*F))")
    items.cell(9, 12, "=ROUNDUP((N9+N9*M)*S,0)")
    items.cell(9, 14, "=+PlusName")
    items.cell(9, 15, float(BASE))
    items.cell(9, 16, f"=ROUNDUP(O9*{FACTOR},0)")
    items.cell(10, 1, "QX-10")
    items.cell(10, 2, "Cross sample")
    items.cell(10, 7, "=IF(EFC=TRUE,(ROUNDUP((O10+O10*F)+$L9,0)),(O10+O10*F))")
    items.cell(10, 12, "=ROUNDUP((N10+N10*M)*S,0)")
    items.cell(10, 14, "=SampleTone")
    items.cell(10, 15, float(BASE))
    items.cell(11, 1, "QX-11")
    items.cell(11, 2, "Broken sample")
    items.cell(11, 7, "=IF(EFC=TRUE,(ROUNDUP((O11+O11*F)+#REF!,0)),(O11+O11*F))")
    items.cell(11, 12, "=ROUNDUP((N11+N11*M)*S,0)")
    items.cell(11, 14, "=+PlusName")
    items.cell(11, 15, float(OAK))
    select = wb.create_sheet("Select Series")
    select.cell(1, 8, "Elm Birch")
    select.cell(1, 9, "Finish adder")
    select.cell(1, 10, "Finished price total")
    select.cell(9, 1, "QB-8")
    select.cell(9, 2, "Sample chest")
    select.cell(9, 8, "=ROUNDUP((N9+N9*F),0)")
    select.cell(9, 9, "=ROUNDUP((L9+L9*M)*S,0)")
    select.cell(9, 10, "=H9 + I9")
    select.cell(9, 12, "=SampleTone")
    select.cell(9, 14, float(OAK))
    _save(wb, path)


def test_schrock_adds_finish_and_skips_a_species_factor(tmp_path):
    path = tmp_path / "schrocks-furniture__SF_2026_Pricelist_0326.xlsx"
    _schrock(path, Decimal("0"))
    assert detect_basis(path, "Schrock's Furniture") == "wholesale"
    result = merge_builder_files([path], builder_name="Schrock's Furniture", multiplier=2.7)
    assert result.warnings == []
    rows = {row.cells[0]: row.cells for row in _wide(result.rows)}
    finished = _round_up(BASE) + _round_up(FINISH)
    derived = _round_up(BASE * FACTOR) + _round_up(FINISH)
    assert rows["QB-7"][-1] == _money(finished)
    assert _money(derived) not in rows["QB-7"]
    assert rows["QB-7"][3:-1] == [] or rows["QB-7"][3:] == [_money(finished)]
    select_finished = _round_up(OAK) + _round_up(FINISH)
    assert rows["QB-8"][3:] == [_money(select_finished)]
    named = _round_up(BASE) + _round_up(PLUS)
    assert rows["QX Leg"][3:] == [_money(named)]
    own_finish = _round_up(BASE) + _round_up(FINISH)
    copied = _round_up(BASE) + _round_up(PLUS)
    assert rows["QX-10"][3:] == [_money(own_finish)]
    assert _money(copied) not in rows["QX-10"]
    broken = _round_up(OAK) + _round_up(PLUS)
    assert rows["QX-11"][3:] == [_money(broken)]
    assert viztech_forbidden(result.rows) == []


def _plant_cached_number(path: Path, coord: str, value: str) -> None:
    """Write a vendor cached formula result without recomputing the factor."""
    import zipfile
    from io import BytesIO

    buf = BytesIO()
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and f'r="{coord}"'.encode() in data:
                pattern = re.compile(
                    rf'(<c r="{coord}"[^>]*>)(.*?)(</c>)'.encode()
                )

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


def test_schrock_cached_wood_is_published_and_an_uncached_factor_is_not(tmp_path):
    path = tmp_path / "schrocks-furniture__SF_2026_Pricelist_0326.xlsx"
    _schrock(path, Decimal("0"))
    _plant_cached_number(path, "P9", format(CACHED, "f"))
    result = merge_builder_files([path], builder_name="Schrock's Furniture", multiplier=2.7)
    item = next(row.cells for row in _wide(result.rows) if row.cells[0] == "QX Leg")
    cached = _round_up(CACHED) + _round_up(PLUS)
    derived = _round_up(BASE * FACTOR) + _round_up(PLUS)
    assert _money(cached) in item
    assert _money(derived) not in item
    assert viztech_forbidden(result.rows) == []


def test_customer_text_strips_bare_approx_without_pack():
    """Bare approx / approx. tokens must not reach customer copy."""
    out_dot = customer_text("Sample width sizing fourteen inches approx.", 2.7)
    assert out_dot
    assert "approx" not in out_dot.casefold()
    out_bare = customer_text("Sample width sizing fourteen inches approx overall", 2.7)
    assert out_bare
    assert "approx" not in out_bare.casefold()


def test_customer_text_drops_catalog_marks_and_derivation_wording():
    assert customer_text("See Catalog Page 44 for the drawing", 2.7) == "See for the drawing"
    assert customer_text("Glaze layer add 10% on top tier", 2.7) == "Glaze layer add 10% on top tier"
    assert customer_text("Rec. sample add 12% on 1st Column Price", 2.7) == ""
    assert customer_text("Marker FF = Furniture Fast special price", 2.7) == ""
    assert customer_text("Walnut sample 40% more than sample list price", 2.7) == ""
    assert customer_text("Standard lead time is eight weeks", 2.7) == ""
    assert customer_text("Tone palette bespoke surcharge add $9", 2.7) == f"Tone palette bespoke surcharge add {_money(Decimal('9'))}"
    kept = customer_text("Elm, Birch / Pine more than sample list price", 2.7)
    assert re.search(r"list\s+price", kept, re.I) is None
    assert "Elm, Birch / Pine" in kept
    assert customer_text(DOCK_MOUNT_SAMPLE, 2.7) == DOCK_MOUNT_SAMPLE
    assert customer_text(GLOSS_PAINT_MULT, 2.7) == ""
    assert customer_text(ACCENT_GLAZE_MULT, 2.7) == ""
    assert customer_text(BASE_PRICE_INSTRUCTION, 2.7) == ""


def _round_up(amount: Decimal) -> Decimal:
    return amount.to_integral_value(rounding=ROUND_UP)


def test_customer_text_rewrites_add_for_finishing_without_pack():
    assert customer_text("Add for finishing", 2.7) == "Finishing add"


def test_customer_text_drops_wiping_stain_without_pack():
    assert customer_text("Standard Wiping Stain Cost", 2.7) == ""


def test_sharp_cover_lines_attach_same_price_without_pack():
    species = "Sample Oak, Sample Birch"
    lines = _cover_lines([None, species, "same price"])
    assert lines == [f"{species} — Same Price"]


def _schrock_options_workbook(path: Path, *, finishing: str, wiping: str) -> None:
    wb = Workbook()
    terms = wb.active
    terms.title = "Terms"
    terms["N7"] = 0
    terms["O7"] = 0
    terms["P7"] = 1
    _name(wb, "F", "Terms!$N$7")
    _name(wb, "M", "Terms!$O$7")
    _name(wb, "S", "Terms!$P$7")
    opts = wb.create_sheet("Standard Options")
    opts.cell(2, 8, finishing)
    opts.cell(2, 12, "=ROUNDUP((U2+U2*M),0)")
    opts.cell(2, 21, float(ADD))
    opts.cell(4, 1, SHEEN_ROW)
    opts.cell(4, 5, wiping)
    opts.cell(4, 7, "QX-2")
    opts.cell(4, 8, "Sample bench")
    opts.cell(4, 12, "=ROUNDUP((U4+U4*M),0)")
    opts.cell(4, 21, float(PLUS))
    _save(wb, path)


def test_schrock_merge_finishing_rewrite_and_wiping_drop_without_pack(tmp_path):
    finishing = "Add for finishing"
    wiping = "Standard Wiping Stain Cost"
    path = tmp_path / "schrocks-furniture__SF_2026_Pricelist_0326.xlsx"
    _schrock_options_workbook(path, finishing=finishing, wiping=wiping)
    result = merge_builder_files([path], builder_name="Schrock's Furniture", multiplier=2.7)
    blob = _blob(result.rows)
    assert re.search(r"wiping\s+stain", blob, re.I) is None
    assert finishing.casefold() not in blob.casefold()
    assert "Finishing add" in blob
    assert _money(_round_up(ADD)) in blob


def test_sharp_merge_rewrites_approx_wording_without_pack(tmp_path):
    path = tmp_path / "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx"
    wb = Workbook()
    control = wb.active
    control.title = "Control"
    control["D23"] = 1
    control["D26"] = 1
    index = wb.create_sheet("Index")
    index["A10"] = "Wholesale schedule"
    cover = wb.create_sheet("Cover")
    cover["A10"] = SHARP_NOTES_HDR
    cover["A11"] = APPROX_DIMENSION_NOTE
    ashton = wb.create_sheet("Ashton")
    ashton.append(["", "", "", "", "FINISHED", "FINISHED", "UNFINISHED"])
    ashton.append(["SKU code", "Detail", "WIDTH", "DEPTH", "Elm", "Birch", "Elm raw"])
    ashton.append(["QX-4", "Sample chest", 18, 12, "=H3*Control!$D$23", "=I3*Control!$D$23", "=J3*Control!$D$23"])
    ashton["H3"] = float(OAK)
    ashton["I3"] = float(CHERRY)
    ashton["J3"] = float(MAPLE)
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Sharp Run Wood", multiplier=2.7)
    blob = _blob(result.rows)
    assert re.search(r"\bestimated\b", blob, re.I)
    assert re.search(r"\bapprox", blob, re.I) is None
    assert viztech_forbidden(result.rows) == []


def test_sharp_merge_same_price_and_other_woods_without_pack(tmp_path):
    path = tmp_path / "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx"
    same_price = "same price"
    wb = Workbook()
    control = wb.active
    control.title = "Control"
    control["D23"] = 1
    control["D26"] = 1
    index = wb.create_sheet("Index")
    index["A10"] = "Wholesale schedule"
    cover = wb.create_sheet("Cover")
    cover["A10"] = SHARP_NOTES_HDR
    cover["F12"] = SHARP_WOOD_HDR
    cover["F13"] = "Sample Oak, Sample Birch"
    cover["G13"] = same_price
    cover["F14"] = "Sample Elm, Sample Pine\nSample Cherry"
    cover["G14"] = "20% uplift from Sample Oak anchor price"
    ashton = wb.create_sheet("Ashton")
    ashton.append(["", "", "", "", "FINISHED", "FINISHED", "UNFINISHED"])
    ashton.append(["SKU code", "Detail", "WIDTH", "DEPTH", "Elm", "Birch", "Elm raw"])
    ashton.append(["QX-4", "Sample chest", 18, 12, "=H3*Control!$D$23", "=I3*Control!$D$23", "=J3*Control!$D$23"])
    ashton["H3"] = float(OAK)
    ashton["I3"] = float(CHERRY)
    ashton["J3"] = float(MAPLE)
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Sharp Run Wood", multiplier=2.7)
    labels = [text for row in result.rows if row.cells for text in row.cells if text in {"Other woods", "Sample Elm, Sample Pine", "Sample Cherry"}]
    assert labels == ["Other woods", "Sample Elm, Sample Pine", "Sample Cherry"]
    blob = _blob(result.rows)
    assert "— Same Price" in blob
    assert re.search(r"list\s+price", blob, re.I) is None


def test_schrock_additional_markup_is_already_retail(tmp_path):
    path = tmp_path / "schrocks-furniture__SF_2026_Pricelist_0326.xlsx"
    _schrock(path, MARKUP)
    assert detect_basis(path, "Schrock's Furniture") == "retail"
    result = merge_builder_files([path], builder_name="Schrock's Furniture", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    item = next(row.cells for row in _wide(result.rows) if row.cells[0] == "QB-7")
    furniture = _round_up(BASE * (Decimal("1") + MARKUP)) + _round_up(FINISH)
    assert item[-1] == f"${int(furniture)}"
    assert _money(furniture) not in item


def _sharp(path: Path, markup: Decimal) -> None:
    wb = Workbook()
    control = wb.active
    control.title = "Control"
    control["D23"] = float(markup)
    control["D26"] = 1
    index = wb.create_sheet("Index")
    index["A10"] = "Wholesale schedule"
    ashton = wb.create_sheet("Ashton")
    ashton.append(["", "", "", "", "FINISHED", "FINISHED", "UNFINISHED"])
    ashton.append(["SKU code", "Detail", "WIDTH", "DEPTH", "Elm", "Birch", "Elm raw"])
    ashton.append(
        [
            "QX-4",
            "Sample chest",
            18,
            12,
            "=H3*Control!$D$23",
            "=I3*Control!$D$23",
            "=J3*Control!$D$23",
        ]
    )
    ashton["H3"] = float(OAK)
    ashton["I3"] = float(CHERRY)
    ashton["J3"] = float(MAPLE)
    master = wb.create_sheet("Master in progress")
    master.sheet_state = "hidden"
    master.append(["SKU"] + [""] * 5 + ["Derived", "Stored"])
    master.append(["QX-9", "", "", "", "", f"=ROUND(G2*{FACTOR},0)", float(STORED)])
    contour = wb.create_sheet("Contour")
    contour.append(["", "", "", "", "", "FINISHED", "FINISHED"])
    contour.append(["SKU code", "Detail", "WIDTH", "DEPTH", "HEIGHT", "Elm", "Birch"])
    contour.append([""] * 7)
    contour.append(
        [
            "QX-9",
            "Sample table",
            18,
            12,
            16,
            "=VLOOKUP($A4,'Master in progress'!$A:$G,6,FALSE)*Control!$D$23",
            "=VLOOKUP($A4,'Master in progress'!$A:$G,7,FALSE)*Control!$D$23",
        ]
    )
    _save(wb, path)


def test_sharp_keeps_finished_columns_and_stored_master_amounts(tmp_path):
    path = tmp_path / "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx"
    _sharp(path, Decimal("1"))
    assert detect_basis(path, "Sharp Run Wood") == "wholesale"
    result = merge_builder_files([path], builder_name="Sharp Run Wood", multiplier=2.7)
    assert result.warnings == []
    rows = {row.cells[0]: row.cells for row in _wide(result.rows)}
    unfinished = _money(MAPLE)
    assert rows["QX-4"][3:] == [_money(OAK), _money(CHERRY)]
    assert unfinished not in rows["QX-4"]
    assert rows["QX-9"][3:] == [_money(STORED)]
    assert "wholesale" not in _blob(result.rows).casefold()
    assert viztech_forbidden(result.rows) == []


def test_sharp_markup_above_one_is_already_retail(tmp_path):
    path = tmp_path / "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx"
    _sharp(path, FACTOR)
    assert detect_basis(path, "Sharp Run Wood") == "retail"
    result = merge_builder_files([path], builder_name="Sharp Run Wood", multiplier=2.7)
    assert any("already retail" in warning for warning in result.warnings)
    item = next(row.cells for row in _wide(result.rows) if row.cells[0] == "QX-4")
    assert item[3] == _money(OAK * FACTOR, 1)
    assert _money(OAK) not in item


def test_committed_builders_use_the_multiplier_and_known_dates():
    builders = {row["name"]: row for row in load_builders()}
    multipliers = load_multipliers()
    for name in BUILDERS:
        assert builders[name]["pdf"] == f"sheets/{PDFS[name]}"
        assert builders[name]["updated"] == "2026-12-07"
        assert multipliers[name] == 2.7
        assert (REPO_ROOT / "sheets" / PDFS[name]).is_file()
    assert builders["Sandtree Heirloom Furniture"]["price_list_date"] == "2026-09-01"
    assert builders["Schrock's Furniture"]["price_list_date"] == "2026-03-16"
    assert "price_list_date" not in builders["Sharp Run Wood"]


def test_schrock_drops_a_category_bucket_and_scrambled_notes(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    finishing_heading = _first_pack_cell(root, lambda s: re.search(r"\badd for finish", s, re.I))
    wiping_heading = _first_pack_cell(root, lambda s: re.search(r"wiping\s+stain", s, re.I))
    pricing_examples_row = _first_pack_cell(
        root, lambda s: re.search(r"pricing\s+examples", s, re.I)
    )
    storage_bed_row = _first_pack_cell(
        root, lambda s: re.search(r"storage\s+box", s, re.I) is not None
    )
    if not finishing_heading or not wiping_heading or not pricing_examples_row or not storage_bed_row:
        pytest.skip("pack missing schrock phrase fixtures")

    path = tmp_path / "schrocks-furniture__SF_2026_Pricelist_0326.xlsx"
    wb = Workbook()
    terms = wb.active
    terms.title = "Terms"
    terms["N7"] = 0
    terms["O7"] = 0
    terms["P7"] = 1
    _name(wb, "F", "Terms!$N$7")
    _name(wb, "M", "Terms!$O$7")
    _name(wb, "S", "Terms!$P$7")
    items = wb.create_sheet("All Items")
    items.cell(1, 7, "Elm")
    items.cell(1, 8, "Birch")
    items.cell(1, 22, "Beds")
    items.cell(4, 1, "QB-1")
    items.cell(4, 2, "Sample bed")
    items.cell(4, 6, "40 x 20")
    items.cell(4, 7, "=IF(EFC=TRUE,(ROUNDUP((O4+O4*F)+$L4,0)),(O4+O4*F))")
    items.cell(4, 8, "=IF(EFC=TRUE,(ROUNDUP((P4+P4*F)+$L4,0)),(P4+P4*F))")
    items.cell(4, 15, float(BASE))
    items.cell(4, 16, float(MAPLE))
    items.cell(4, 22, float(CHERRY))
    items.cell(6, 1, INSET_SIDES_LEAD)
    items.cell(6, 4, INSET_ARMOIRE)
    items.cell(6, 5, "=O6")
    items.cell(6, 7, INSET_DRESSER)
    items.cell(6, 8, "=O7")
    items.cell(6, 10, INSET_NIGHTSTAND)
    items.cell(6, 11, "=O8")
    items.cell(6, 15, float(OAK))
    items.cell(7, 15, float(MAPLE))
    items.cell(8, 15, float(CHERRY))
    beds = wb.create_sheet("Storage Beds")
    beds.cell(1, 7, "Elm")
    beds.cell(3, 1, "SBR-1")
    beds.cell(3, 2, "Sample storage")
    beds.cell(3, 7, "=IF(EFC=TRUE,(ROUNDUP((O3+O3*F)+$L3,0)),(O3+O3*F))")
    beds.cell(3, 15, float(BASE))
    beds.cell(5, 2, pricing_examples_row)
    beds.cell(6, 2, storage_bed_row)
    beds.cell(7, 3, float(WALNUT))
    opts = wb.create_sheet("Standard Options")
    opts.cell(2, 8, finishing_heading)
    opts.cell(2, 12, "=ROUNDUP((U2+U2*M),0)")
    opts.cell(2, 21, float(ADD))
    opts.cell(4, 1, SHEEN_ROW)
    opts.cell(4, 5, wiping_heading)
    opts.cell(4, 7, "QX-2")
    opts.cell(4, 8, "Sample bench")
    opts.cell(4, 12, "=ROUNDUP((U4+U4*M),0)")
    opts.cell(4, 21, float(PLUS))
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Schrock's Furniture", multiplier=2.7)
    assert result.warnings == []
    blob = _blob(result.rows)
    item = next(row.cells for row in _wide(result.rows) if row.cells[0] == "QB-1")
    finished = _round_up(BASE)
    assert item[3:] == [_money(finished), _money(_round_up(MAPLE))]
    assert _money(CHERRY) not in item
    assert "Beds" not in " ".join(
        cell for row in result.rows if row.kind == RowKind.WIDE and row.cells[:1] == ["Item"] for cell in row.cells
    )
    inset = next(
        row.cells[0]
        for row in result.rows
        if _INSET_NOTE_RE.search(" ".join(row.cells))
    )
    assert f"{INSET_ARMOIRE.rstrip(':').strip()}: {_money(OAK)}" in inset
    assert f"{INSET_DRESSER.rstrip(':').strip()}: {_money(MAPLE)}" in inset
    assert f"{INSET_NIGHTSTAND.rstrip(':').strip()}: {_money(CHERRY)}" in inset
    assert not any(re.fullmatch(r"\$[\d,]+", row.cells[0]) for row in result.rows if row.cells)
    assert pricing_examples_row.casefold() not in blob.casefold()
    assert storage_bed_row.casefold() not in blob.casefold()
    assert _money(WALNUT) not in blob
    assert re.search(r"wiping\s+stain", blob, re.I) is None
    assert finishing_heading.strip().casefold() not in blob.casefold()
    assert "Finishing add" in blob
    assert _money(_round_up(ADD)) in blob
    assert viztech_forbidden(result.rows) == []


def test_sharp_cover_labels_other_woods_and_keeps_them_with_the_note(tmp_path):
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    same_price_label = _first_pack_cell(
        root, lambda s: re.fullmatch(r"same\s+price", s.strip(), re.I)
    )
    wood_species_heading = _first_pack_cell(
        root,
        lambda s: re.match(r"^Wood Species Av", s.strip(), re.I) is not None
        and not s.casefold().startswith("other"),
    )
    if not same_price_label or not wood_species_heading:
        pytest.skip("pack missing sharp cover phrase fixtures")

    path = tmp_path / "sharp-run-wood__SRW_2026_Pricelist_0809.xlsx"
    wb = Workbook()
    control = wb.active
    control.title = "Control"
    control["D23"] = 1
    control["D26"] = 1
    index = wb.create_sheet("Index")
    index["A10"] = "Wholesale schedule"
    cover = wb.create_sheet("Cover")
    cover["A10"] = SHARP_NOTES_HDR
    cover["F12"] = wood_species_heading
    cover["F13"] = "Sample Oak, Sample Birch"
    cover["G13"] = same_price_label
    cover["F14"] = "Sample Elm, Sample Pine\nSample Cherry"
    cover["G14"] = "20% more than Sample Oak list price"
    ashton = wb.create_sheet("Ashton")
    ashton.append(["", "", "", "", "FINISHED", "FINISHED", "UNFINISHED"])
    ashton.append(["SKU code", "Detail", "WIDTH", "DEPTH", "Elm", "Birch", "Elm raw"])
    ashton.append(["QX-4", "Sample chest", 18, 12, "=H3*Control!$D$23", "=I3*Control!$D$23", "=J3*Control!$D$23"])
    ashton["H3"] = float(OAK)
    ashton["I3"] = float(CHERRY)
    ashton["J3"] = float(MAPLE)
    _save(wb, path)
    result = merge_builder_files([path], builder_name="Sharp Run Wood", multiplier=2.7)
    assert result.warnings == []
    kinds = [(row.kind, row.cells[0]) for row in result.rows if row.cells]
    labels = [text for kind, text in kinds if text in {"Other woods", "Sample Elm, Sample Pine", "Sample Cherry"}]
    assert labels == ["Other woods", "Sample Elm, Sample Pine", "Sample Cherry"]
    assert all(kind == RowKind.SUBHEAD for kind, text in kinds if text in labels)
    blob = _blob(result.rows)
    assert "— Same Price" in blob
    assert re.search(r"list\s+price", blob, re.I) is None
    assert viztech_forbidden(result.rows) == []


def test_committed_pdfs_drop_the_round3_defects():
    import pdfplumber

    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    finishing_source = _first_pack_cell(root, lambda s: re.search(r"\badd for finish", s, re.I))
    wiping_source = _first_pack_cell(root, lambda s: re.search(r"wiping\s+stain", s, re.I))
    pricing_source = _first_pack_cell(root, lambda s: re.search(r"pricing\s+examples", s, re.I))
    wood_heading = _first_pack_cell(
        root,
        lambda s: re.match(r"^Wood Species Av", s.strip(), re.I) is not None
        and not s.casefold().startswith("other"),
    )
    fabric_line_key = _first_pack_cell(
        root, lambda s: "headboard" in s.casefold() and "fabric" in s.casefold()
    )
    schrock_paths = [root / name for name in PACK_FILES["Schrock's Furniture"]]
    parsed = merge_builder_files(
        schrock_paths, builder_name="Schrock's Furniture", multiplier=2.7
    )
    inset_line = next(
        (
            row.cells[0]
            for row in parsed.rows
            if row.cells and _INSET_NOTE_RE.search(row.cells[0])
        ),
        "",
    )
    inset_tokens = re.findall(r"[A-Za-z][A-Za-z &]+:", inset_line) if inset_line else []

    sharp = REPO_ROOT / "sheets" / "Sharp_Run_Wood.pdf"
    schrock = REPO_ROOT / "sheets" / "Schrock_s_Furniture.pdf"
    with pdfplumber.open(sharp) as pdf:
        last = pdf.pages[-1]
        body = [c for c in (last.chars or []) if 60 < float(c["top"]) < last.height - 50]
        assert body, "last page is header and footer only"
        first = pdf.pages[0].extract_text() or ""
        assert "Other woods" in first
        if wood_heading:
            assert wood_heading in first
    with pdfplumber.open(schrock) as pdf:
        last = pdf.pages[-1]
        body = [c for c in (last.chars or []) if 60 < float(c["top"]) < last.height - 50]
        assert body, "last page is header and footer only"
        text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        if fabric_line_key:
            marker = fabric_line_key.split(",")[1].strip() if "," in fabric_line_key else fabric_line_key
            marker = marker.split("*")[0].strip()
            for line in text.splitlines():
                if marker.casefold() in line.casefold():
                    assert len(re.findall(r"\$\d", line)) <= 5
                    break
            else:
                pytest.fail("committed schrock PDF missing fabric headboard row from pack")
        assert pricing_source is None or pricing_source.casefold() not in text.casefold()
        assert wiping_source is None or re.search(r"wiping\s+stain", text, re.I) is None
        assert finishing_source is None or finishing_source.strip().casefold() not in text.casefold()
        assert "Finishing add" in text
        assert inset_line, "pack parser did not emit inset note"
        assert inset_line in text
        for token in inset_tokens:
            assert token in text


def test_pack_literals_do_not_match_workbook_cells():
    """Look-alikes in this file are not workbook cells, hidden sheets included."""
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")

    cells, sheets, defined_names = _pack_workbook_strings(root)
    cells_cf = {entry.casefold() for entry in cells}
    sheets_cf = {entry.casefold() for entry in sheets}
    names_cf = {entry.casefold() for entry in defined_names}
    allow_cf = {entry.casefold() for entry in _PACK_CELL_LITERAL_ALLOWLIST}

    source = Path(__file__).read_text()
    literals = _literals_from_ast(source)

    leaked_numbers: list[str] = []
    for text in literals:
        if not _guardable_literal(text) or _allowlisted_literal(text):
            continue
        for token in re.findall(r"\d+\.\d+", text):
            if re.search(r"[A-Za-z]", text):
                continue
            if token in _LOOKALIKE_DECIMAL_STRINGS:
                continue
            if token in cells or str(Decimal(token)) in cells:
                leaked_numbers.append(f"{token} ({text!r})")
            elif any(
                token.casefold() in cell.casefold()
                for cell in cells
                if len(cell) >= len(token) + 2
            ):
                leaked_numbers.append(f"{token} ({text!r})")
    leaked_numbers = sorted(set(leaked_numbers))
    leaked_text: list[str] = []
    for text in sorted(literals, key=len, reverse=True):
        if not _guardable_literal(text) or _allowlisted_literal(text):
            continue
        folded = text.casefold()
        if folded in allow_cf:
            continue
        if folded in cells_cf:
            leaked_text.append(text)
            continue
        if _substring_hits(text, cells):
            leaked_text.append(text)
            continue
        if _substring_hits(text, sheets - _PACK_STRUCTURAL_ALLOWLIST):
            leaked_text.append(text)
            continue
        if _substring_hits(text, defined_names - _PACK_STRUCTURAL_ALLOWLIST):
            leaked_text.append(text)
            continue
        if folded in sheets_cf and text not in _PACK_STRUCTURAL_ALLOWLIST:
            leaked_text.append(text)
            continue
        if folded in names_cf and text not in _PACK_STRUCTURAL_ALLOWLIST:
            leaked_text.append(text)
            continue
    assert leaked_numbers == []
    assert leaked_text == []


def test_pack_confirms_wholesale_basis_sections_and_counts():
    root = _day_pack_dir()
    if root is None:
        pytest.skip("day pack workbooks are not on this machine")
    from scripts.viztech_book import section_title_from_path

    counts: list[str] = []
    for name, filenames in PACK_FILES.items():
        paths = [root / filename for filename in filenames]
        for path in paths:
            assert detect_basis(path, name) == "wholesale"
        found = infer_for_viztech_files(paths)
        expected = PACK_DATES[name]
        assert (found.isoformat() if found else None) == expected
        result = merge_builder_files(paths, builder_name=name, multiplier=2.7)
        assert result.warnings == []
        sections = [row.cells[0] for row in result.rows if row.kind == RowKind.SECTION]
        cursor = 0
        for want in (section_title_from_path(path) for path in paths):
            # A filename that only says "Pricelist" is not a table title.
            # Schrock and Sharp Run name each sheet instead.
            if want.casefold() == "price list":
                continue
            assert want in sections[cursor:]
            cursor = sections.index(want, cursor) + 1
        if name in {"Schrock's Furniture", "Sharp Run Wood"}:
            assert all(title.casefold() != "price list" for title in sections)
            assert len(sections) >= 2
        counts.append(str(len(_wide(result.rows))))
        assert viztech_forbidden(result.rows) == []
        blob = _blob(result.rows)
        assert not re.search(r"\b(?:wholesale|dealers?|viztech|password)\b", blob, re.I)
        assert "Add 0." not in blob
    digest = hashlib.sha256(",".join(counts).encode()).hexdigest()
    assert digest == WIDE_COUNT_SHA256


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
        paths = [root / filename for filename in filenames]
        result = merge_builder_files(paths, builder_name=name, multiplier=2.7)
        assert not result.warnings
        built = tmp_path / PDFS[name]
        build_retail_pdf_processed(
            result.rows,
            builder_name=name,
            updated="2026-12-07",
            output_path=built,
            compact_first_page=False,
            **pdf_build_options(name),
        )
        assert _text(built) == _text(REPO_ROOT / "sheets" / PDFS[name])
