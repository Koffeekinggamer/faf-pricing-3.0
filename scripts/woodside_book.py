"""Woodside Woodworks workbook → retail PDF (finished columns only).

Reads .xlsx (openpyxl) and legacy .xls (xlrd), including a zip that contains
either. Unfinished wholesale columns, hidden columns, and the hidden mirror
from column AA onward are never printed. Finished prices are
``ceil(wholesale × multiplier)`` in Decimal whole dollars. The custom-size
table is a percentage add (``0.3`` prints as ``30%``), not a per-inch rate.
"""

from __future__ import annotations

import hashlib
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, ROUND_UP
from pathlib import Path
from typing import Any

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.price_list_date import parse_price_list_phrase
from scripts.pricing_lib import retail_whole_dollar
from scripts.retail_text import excel_percent_to_display, sanitize_retail_text

BUILDER = "Woodside Woodworks"
DOC_TITLE = "Woodside Woodworks Retail Price List"
PRICE_SHEET = "2026 price list"

# 0-based. D–H unfinished wholesale. I–M finished. N–P self-store. AA onward mirror.
UNFINISHED_COLS = frozenset(range(3, 8))
FINISHED_COLS = (8, 9, 10, 11, 12)
STORAGE_COLS = (13, 14, 15)
MIRROR_START = 26  # column AA
# Spec adds are usually L/M. A few pedestal tables put that same add in N.
# Self-store counts in N start at the width header, so they are not specs.
_SPEC_PRICE_COLS = (11, 12, 13)

# Options butterfly grid: E–I unfinished, J–N finished.
OPT_UNFINISHED = frozenset(range(4, 9))
OPT_FINISHED = (9, 10, 11, 12, 13)

ERROR_VALS = frozenset({"#REF!", "#N/A", "#VALUE!", "#DIV/0!", "NA", "N/A"})
_MONTH_RE = re.compile(
    r"\b(?:january|february|march|april|may|june|july|august|september|"
    r"october|november|december|effective)\b",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"wholesale|dealer|markup|multiplier|approx|call\s+for|\bcosts?\b|unfinished|"
    r"\brulename\b|\broundup\b",
    re.I,
)
_DASH_CHARS = ("\u2014", "\u2013", "\u2012", "\u2015")
_BULLET_RE = re.compile(r"^[\s*\-•·]+")
_ADD_RE = re.compile(r"\badd\b", re.I)
_PERCENT_RE = re.compile(r"\d+(?:\.\d+)?\s*%")
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)

_PDF_STAMP_RE = re.compile(rb"D:\d{14}[+-]\d{2}'\d{2}'")
_PDF_ID_RE = re.compile(rb"/ID\s*\[<([0-9A-Fa-f]+)><([0-9A-Fa-f]+)>\]")
_FROZEN_STAMP = b"D:20260317000000+00'00'"
_PINNED_LOGO_PATH = Path("/tmp/faf-woodside-logo.png")

_STORAGE_HEADER = {
    "magnetic": "Magnetic skirts",
    "with skirts": "Skirts",
    "without skirts": "No skirts",
    "storage box": "Leaf storage",
}


@dataclass
class SheetGrid:
    name: str
    rows: list[list[Any]]
    hidden_cols: set[int] = field(default_factory=set)
    hidden_rows: set[int] = field(default_factory=set)

    def visible_rows(self) -> list[list[Any]]:
        out: list[list[Any]] = []
        for i, row in enumerate(self.rows):
            if i in self.hidden_rows:
                continue
            cleaned = []
            for j, cell in enumerate(row):
                if j in self.hidden_cols or j >= MIRROR_START:
                    cleaned.append(None)
                else:
                    cleaned.append(cell)
            out.append(cleaned)
        return out


def is_woodside_workbook(path: Path) -> bool:
    try:
        book = _load_workbook(path)
    except Exception:
        return False
    return book is not None and PRICE_SHEET in book


def woodside_price_list_date(path: Path) -> date | None:
    """Catalog date from a same-cell phrase such as ``Effective March 17, 2026``."""
    book = _load_workbook(path)
    if not book:
        return None
    return _scan_effective_date(book)


def process_woodside_workbook(
    path: Path,
    *,
    multiplier: float,
    catalog_date: date | None = None,
) -> list[ProcessedRow]:
    book = _load_workbook(path)
    if not book or PRICE_SHEET not in book:
        raise FileNotFoundError(f"Woodside workbook not found in {path}")
    found = _scan_effective_date(book)
    title = _title_for(found or catalog_date)
    out: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    out.extend(_process_price_list(book[PRICE_SHEET], multiplier))
    if "Options" in book:
        out.extend(_process_options(book["Options"], multiplier))
    if "PCL Color List" in book:
        out.extend(_process_pcl(book["PCL Color List"], multiplier))
    return collapse_blank_rows(out)


def woodside_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for c in pr.cells:
            s = str(c)
            if "\u2014" in s or "\u2013" in s:
                bad.append(s)
            if _FORBIDDEN_RE.search(s):
                bad.append(s)
    return bad


def write_woodside_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = BUILDER,
) -> int:
    """Build a retail PDF whose bytes repeat on a second run."""
    from reportlab import rl_config

    import scripts.pdf_builder as pdf_builder

    output_path = Path(output_path)
    bad = woodside_forbidden_text(rows)
    if bad:
        raise ValueError("Retail text has dealer-only wording: " + "; ".join(bad[:5]))
    prev_logo = pdf_builder.LOGO_PATH
    prev_invariant = rl_config.invariant
    if pdf_builder.LOGO_PATH.is_file():
        _PINNED_LOGO_PATH.write_bytes(pdf_builder.LOGO_PATH.read_bytes())
        pdf_builder.LOGO_PATH = _PINNED_LOGO_PATH
    rl_config.invariant = 1
    try:
        with _woodside_page_fit():
            pages = pdf_builder.build_retail_pdf_processed(
                rows,
                builder_name=builder_name,
                updated=updated,
                output_path=output_path,
                empty_table_cells_as_dash=False,
                trailing_spacer=False,
                # These three switches are off for every other builder. They keep
                # Woodside's stacked wood headers from clipping, and they keep a
                # percentage row in the same table as its header.
                size_by_longest_line=True,
                description_min_only=True,
                percent_cells_are_values=True,
            )
    finally:
        pdf_builder.LOGO_PATH = prev_logo
        rl_config.invariant = prev_invariant
    _freeze_pdf(output_path)
    return pages


class _woodside_page_fit:
    """Woodside-only spacing so a table's last notes stay on its page.

    Does not edit the shared builder. While a Woodside PDF is built:
    - spec text uses 9pt leading and no extra gap, which gives back the lines
      a tall wood header used to push onto a stub page
    - every table gets 4pt of spaceAfter and the shared trailing spacer is
      dropped, so the gap stays with the table instead of opening a stub page
    - an option table stays with the notes that follow it, so those notes
      cannot land alone on the next page
    """

    def __enter__(self):
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.platypus import Spacer, Table, TableStyle

        import scripts.pdf_builder as pdf_builder

        self._pdf_builder = pdf_builder
        self._style_init = ParagraphStyle.__init__
        self._prose = pdf_builder._prose_flowables
        # pdf_builder binds the name at import, so patch that binding.
        self._wide = pdf_builder.wide_table_flowables
        style_init = self._style_init
        prose = self._prose
        wide = self._wide

        def _init(style_self, name, parent=None, **kw):
            if name == "fafBody":
                kw["leading"] = 9
            style_init(style_self, name, parent, **kw)

        def _prose_tight(cells, body):
            # The shared 3pt spacer after each spec line is what shoves the
            # last line of a full landscape page onto a stub. 9pt leading
            # already separates the lines.
            return [el for el in prose(cells, body) if not isinstance(el, Spacer)]

        def _wide_with_gap(*args, **kwargs):
            flow = list(wide(*args, **kwargs))
            # The shared portrait path always appends a 6pt spacer. On a full
            # landscape page that spacer is what shoves the last note onto a
            # stub page. A 4pt spaceAfter stays with the table.
            flow = [el for el in flow if not isinstance(el, Spacer)]
            tables = [el for el in flow if isinstance(el, Table)]
            # 1pt of cell padding, instead of the shared 2pt, is what lets a
            # full table's last notes stay on that page.
            tighter = TableStyle(
                [
                    ("TOPPADDING", (0, 0), (-1, -1), 1),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                ]
            )
            for el in tables:
                el.setStyle(tighter)
            if tables:
                tables[-1].spaceAfter = 4
            return flow

        def _cell_text(cell) -> str:
            return cell.getPlainText() if hasattr(cell, "getPlainText") else ""

        def _is_option_table(el) -> bool:
            rows = getattr(el, "_cellvalues", None)
            if not rows:
                return False
            blob = " ".join(_cell_text(cell) for row in rows[:3] for cell in row)
            return "Option" in blob and "Retail" in blob

        def _glue_option_notes(flowables):
            from reportlab.platypus import KeepTogether, Paragraph

            out = []
            i = 0
            while i < len(flowables):
                el = flowables[i]
                if isinstance(el, Table) and _is_option_table(el):
                    group = [el]
                    j = i + 1
                    while j < len(flowables) and isinstance(flowables[j], Paragraph):
                        group.append(flowables[j])
                        j += 1
                    if len(group) > 1:
                        out.append(KeepTogether(group))
                        i = j
                        continue
                out.append(el)
                i += 1
            return out

        from reportlab.platypus.doctemplate import BaseDocTemplate

        orig_build = BaseDocTemplate.build
        self._orig_build = orig_build

        def _build(doc, flowables, *args, **kwargs):
            return orig_build(doc, _glue_option_notes(list(flowables)), *args, **kwargs)

        ParagraphStyle.__init__ = _init
        pdf_builder._prose_flowables = _prose_tight
        pdf_builder.wide_table_flowables = _wide_with_gap
        BaseDocTemplate.build = _build
        return self

    def __exit__(self, *_exc):
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.platypus.doctemplate import BaseDocTemplate

        ParagraphStyle.__init__ = self._style_init
        self._pdf_builder._prose_flowables = self._prose
        self._pdf_builder.wide_table_flowables = self._wide
        BaseDocTemplate.build = self._orig_build
        return False


def _freeze_pdf(path: Path) -> None:
    raw = path.read_bytes()

    def _stamp(match: re.Match[bytes]) -> bytes:
        found = match.group(0)
        if len(found) != len(_FROZEN_STAMP):
            return found
        return _FROZEN_STAMP

    data = _PDF_STAMP_RE.sub(_stamp, raw)
    match = _PDF_ID_RE.search(data)
    if match is None:
        path.write_bytes(data)
        return
    width = len(match.group(1))
    zeros = b"0" * width
    blank = _PDF_ID_RE.sub(b"/ID [<" + zeros + b"><" + zeros + b">]", data, count=1)
    digest = hashlib.md5(blank, usedforsecurity=False).hexdigest().encode()[:width]
    frozen = _PDF_ID_RE.sub(
        b"/ID [<" + digest + b"><" + digest + b">]", data, count=1
    )
    path.write_bytes(frozen)


def _title_for(when: date | None) -> str:
    if when is None:
        return DOC_TITLE
    return f"{DOC_TITLE} · Effective {when.strftime('%B')} {when.day}, {when.year}"


def _scan_effective_date(book: dict[str, SheetGrid]) -> date | None:
    """Prefer a same-cell ``Effective ...`` phrase, then the cell to its right."""
    fallback: date | None = None
    for grid in book.values():
        for row in grid.rows:
            cells = list(row)
            for i, cell in enumerate(cells):
                if isinstance(cell, str) and "effective" in cell.lower():
                    found = _date_from_value(cell)
                    if found is None and i + 1 < len(cells):
                        found = _date_from_value(cells[i + 1])
                    if found:
                        return found
                if fallback is None:
                    fallback = _date_from_value(cell)
    return fallback


def _date_from_value(value: Any) -> date | None:
    if isinstance(value, date):
        return value if not hasattr(value, "hour") else value.date()
    if not isinstance(value, str) or not _MONTH_RE.search(value):
        return None
    return parse_price_list_phrase(value)


# --- loading -----------------------------------------------------------------


def _resolve_source(path: Path) -> Path | None:
    if not path.is_file():
        return None
    suf = path.suffix.lower()
    if suf in {".xls", ".xlsx", ".xlsm"}:
        return path
    if suf != ".zip":
        return None
    base = path.parent / f"{path.stem}_ws_extract"
    base.mkdir(exist_ok=True)
    with zipfile.ZipFile(path, "r") as zf:
        zf.extractall(base)
    found = [
        p
        for p in base.rglob("*")
        if p.suffix.lower() in {".xlsx", ".xlsm", ".xls"} and p.is_file()
    ]
    found.sort(key=lambda p: (p.suffix.lower() == ".xls", str(p)))
    return found[0] if found else None


def _load_workbook(path: Path) -> dict[str, SheetGrid] | None:
    src = _resolve_source(path)
    if src is None:
        return None
    suf = src.suffix.lower()
    if suf in {".xlsx", ".xlsm"}:
        return _load_xlsx(src)
    if suf == ".xls":
        return _load_xls(src)
    return None


def _load_xlsx(path: Path) -> dict[str, SheetGrid]:
    import openpyxl
    from openpyxl.utils import column_index_from_string

    wb = openpyxl.load_workbook(path, data_only=True)
    out: dict[str, SheetGrid] = {}
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            hidden_cols: set[int] = set()
            for letter, dim in ws.column_dimensions.items():
                if not dim.hidden:
                    continue
                try:
                    idx = column_index_from_string(str(letter)) - 1
                except ValueError:
                    idx = None
                start = (dim.min or 0) - 1
                end = (dim.max or 0) - 1
                if idx is not None and start < 0:
                    hidden_cols.add(idx)
                if start >= 0 and end >= start:
                    hidden_cols.update(range(start, end + 1))
            hidden_rows = {
                r - 1
                for r, dim in ws.row_dimensions.items()
                if dim.hidden and r >= 1
            }
            rows = [list(row) for row in ws.iter_rows(values_only=True)]
            out[name] = SheetGrid(name, rows, hidden_cols, hidden_rows)
    finally:
        wb.close()
    return out


def _load_xls(path: Path) -> dict[str, SheetGrid]:
    import xlrd

    try:
        book = xlrd.open_workbook(str(path), formatting_info=True)
    except Exception:
        book = xlrd.open_workbook(str(path))
    out: dict[str, SheetGrid] = {}
    for name in book.sheet_names():
        sh = book.sheet_by_name(name)
        hidden_cols: set[int] = set()
        colinfo = getattr(sh, "colinfo_map", None) or {}
        for idx, info in colinfo.items():
            if getattr(info, "hidden", 0):
                hidden_cols.add(int(idx))
        hidden_rows: set[int] = set()
        rowinfo = getattr(sh, "rowinfo_map", None) or {}
        for idx, info in rowinfo.items():
            if getattr(info, "hidden", 0):
                hidden_rows.add(int(idx))
        rows = [list(sh.row_values(r)) for r in range(sh.nrows)]
        out[name] = SheetGrid(name, rows, hidden_cols, hidden_rows)
    return out


# --- text --------------------------------------------------------------------


def _raw(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float):
        if value != value:  # NaN
            return ""
        if value.is_integer():
            return str(int(value))
        return str(value)
    if isinstance(value, int):
        return str(value)
    text = str(value).strip()
    if text in ERROR_VALS:
        return ""
    return text


def _scrub(text: str) -> str:
    """Customer-facing prose: no dashes, no dealer words, no raw wholesale."""
    if not text:
        return ""
    t = text
    for ch in _DASH_CHARS:
        t = t.replace(ch, "-")
    t = t.replace("\u00a0", " ").replace("\r", " ").replace("\n", " ")
    t = _BULLET_RE.sub("", t)
    t = re.sub(r"\btopand\b", "top and", t, flags=re.I)
    # A continuation cell that began with a dash bullet was glued on as "add -…".
    t = re.sub(r"(\badd)\s+-\s*", r"\1 ", t, flags=re.I)
    t = re.sub(r"[\s*]+$", "", t).strip()
    t = re.sub(r"\bcosts\b", "prices", t, flags=re.I)
    t = re.sub(r"\bcost\b", "price", t, flags=re.I)
    t = re.sub(r"\bwholesales?\b", "", t, flags=re.I)
    t = re.sub(r"\bdealers?\b", "", t, flags=re.I)
    t = re.sub(r"\bmarkups?\b", "", t, flags=re.I)
    t = re.sub(r"\bmultipliers?\b", "", t, flags=re.I)
    t = re.sub(r"\bapproximately\b", "", t, flags=re.I)
    t = re.sub(r"\bapproximate\b", "", t, flags=re.I)
    t = re.sub(r"\bapprox\.?\b", "", t, flags=re.I)
    t = re.sub(r"\bcall\s+for\b[^.]{0,48}", "", t, flags=re.I)
    t = re.sub(r"\bunfinished\b", "", t, flags=re.I)
    t = re.sub(r"\s{2,}", " ", t).strip(" -;,")
    if not t or _PHONE_RE.search(t) or _EMAIL_RE.search(t):
        return ""
    if _FORBIDDEN_RE.search(t):
        return ""
    cleaned = sanitize_retail_text(t, 1.0)
    if not cleaned:
        return ""
    for ch in _DASH_CHARS:
        cleaned = cleaned.replace(ch, "-")
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip()
    if _FORBIDDEN_RE.search(cleaned) or "\u2014" in cleaned or "\u2013" in cleaned:
        return ""
    return cleaned


def _is_number(value: Any) -> bool:
    if isinstance(value, bool) or value is None:
        return False
    if isinstance(value, (int, float)):
        return value == value and value > 0
    text = _raw(value).replace(",", "").replace("$", "")
    if not text or text.upper() in ERROR_VALS:
        return False
    try:
        return float(text) > 0
    except ValueError:
        return False


def _number(value: Any) -> float | None:
    if not _is_number(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    return float(_raw(value).replace(",", "").replace("$", ""))


def _whole_retail(value: Any, multiplier: float) -> str:
    num = _number(value)
    if num is None:
        return ""
    return f"${retail_whole_dollar(num, multiplier):,}"


def _percent_add(value: Any) -> str:
    """Excel percent fraction (0.3) as ``30%``. The multiplier does not apply."""
    num = _number(value)
    if num is None:
        return ""
    return excel_percent_to_display(num)


def _cent_retail(value: Any, multiplier: float) -> str:
    num = _number(value)
    if num is None:
        return ""
    product = Decimal(str(num)) * Decimal(str(multiplier))
    cents = product.quantize(Decimal("0.01"), rounding=ROUND_UP)
    return f"${cents:,.2f}"


def _money(value: Any, multiplier: float) -> str:
    """Whole-dollar retail, except fractional or sub-$2 rates which ceil to the cent."""
    num = _number(value)
    if num is None:
        return ""
    if abs(num - round(num)) > 1e-6 or num < 2:
        return _cent_retail(num, multiplier)
    return _whole_retail(num, multiplier)


def _fmt_dim(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, float):
        if value != value:
            return ""
        if value.is_integer():
            return str(int(value))
        text = str(value)
    elif isinstance(value, int):
        return str(value)
    else:
        text = _raw(value)
    if re.fullmatch(r"\d+\.0+", text):
        return str(int(float(text)))
    return _scrub(text)


def _fmt_storage(value: Any) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value != value:
            return ""
        if float(value).is_integer():
            return str(int(value))
        return str(value)
    text = _raw(value)
    if not text or text.upper() in ERROR_VALS:
        return ""
    if re.fullmatch(r"\d+\.0+", text):
        return str(int(float(text)))
    low = text.lower()
    if low == "yes":
        return "Yes"
    if low == "no":
        return "No"
    return _scrub(text)


def _storage_header(text: str) -> str:
    """Keep leaf context in the column name.

    The sheet header is a long sentence ("Total Number of Leaves able to
    Self Store Without Skirts"). A one-word label reads like a yes/no.
    Newlines stop the shared layout from stacking every word.
    """
    low = text.lower()
    if "storage box" in low:
        return "Leaf storage\nbox"
    self_store = any(
        needle in low
        for needle in ("self store", "self-store", "self storing", "self-storing")
    )
    if self_store or "skirt" in low:
        # "magnetic skirts" wraps to an extra header line and pushes the
        # last note onto its own page. "magnetic" still names the column.
        if "magnetic" in low:
            detail = "magnetic"
        elif "without" in low:
            detail = "no skirts"
        elif "skirt" in low:
            detail = "skirts"
        else:
            detail = ""
        if self_store or detail:
            if detail:
                return f"Self-storing\nleaves,\n{detail}"
            return "Self-storing\nleaves"
    for needle, label in _STORAGE_HEADER.items():
        if needle in low:
            return label
    cleaned = _scrub(text)
    return cleaned or "Self-storing\nleaves"


def _wrap_wood_header(text: str) -> str:
    """Break a wood list at commas so the header is a few lines, not one word per line."""
    text = (text or "").strip()
    if not text:
        return text
    if "," in text:
        parts = [part.strip() for part in text.split(",") if part.strip()]
        if len(parts) >= 2:
            return "\n".join(parts)
    words = text.split()
    if len(words) >= 4 and "\n" not in text:
        mid = (len(words) + 1) // 2
        return " ".join(words[:mid]) + "\n" + " ".join(words[mid:])
    return text


_GLUED_SHAPE_RE = re.compile(
    r"^(\d+(?:\s+\d+/\d+)?(?:\.\d+)?[\"”]?)\s+(Round|Oval)\s*$",
    re.I,
)


def _split_glued_shape(width: str, length: str) -> tuple[str, str]:
    """Split a width cell of ``60" Round`` when length was left blank."""
    if (length or "").strip():
        return width, length
    match = _GLUED_SHAPE_RE.match((width or "").strip())
    if not match:
        return width, length
    shape = match.group(2)
    shape = "Round" if shape.lower() == "round" else "Oval"
    return match.group(1), shape


def _unglue_shape_row(row: list[Any]) -> None:
    width = _fmt_dim(_at(row, 1))
    length = _fmt_dim(_at(row, 2))
    new_width, new_length = _split_glued_shape(width, length)
    if new_width == width and new_length == length:
        return
    while len(row) < 3:
        row.append(None)
    row[1] = new_width
    row[2] = new_length


def _at(row: list[Any], idx: int) -> Any:
    if idx < 0 or idx >= len(row):
        return None
    return row[idx]


def _text_at(row: list[Any], idx: int) -> str:
    return _raw(_at(row, idx))


def _is_title_text(text: str) -> bool:
    letters = [c for c in text if c.isalpha()]
    if len(letters) < 4:
        return False
    upper = sum(1 for c in letters if c.isupper())
    return upper / len(letters) >= 0.7


def _is_note(text: str) -> bool:
    t = text.lstrip()
    return t.startswith("*") or t.lower().startswith("note:")


def _leaf_token(value: Any) -> str | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, float):
        if value != value or not value.is_integer():
            return None
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    text = _raw(value)
    if not text or text in {"-", "•"}:
        return None
    if re.fullmatch(r"\d+\.0+", text):
        return str(int(float(text)))
    return text


def _phrase_for_pair(start: str) -> str | None:
    if start.lower() == "solid":
        return "Solid Top"
    if re.fullmatch(r"\d+", start):
        return f"{int(start)} Leaf"
    return None


def _pair_end(start: str, nxt: str) -> bool:
    if start.lower() == "solid":
        return nxt.lower() == "top"
    if re.fullmatch(r"\d+", start):
        return nxt.lower() == "leaf"
    return False


def _normalize_leaf(token: str) -> str:
    low = token.lower().strip()
    if low == "solid top":
        return "Solid Top"
    match = re.fullmatch(r"(\d+)\s+leaf", token.strip(), re.I)
    if match:
        return f"{int(match.group(1))} Leaf"
    return _scrub(token) or token.strip()


def assign_leaf_labels(rows: list[list[Any]]) -> list[str]:
    """Join split leaf labels and carry each one across its size group."""
    labels = [""] * len(rows)
    if not rows:
        return labels
    start = 0
    for i, row in enumerate(rows + [None]):
        if row is None or _family(row) != _family(rows[start]):
            _label_span(rows[start:i], labels, start)
            start = i
    return labels


def _family(row: list[Any]) -> str:
    blob = f"{_fmt_dim(_at(row, 1))} {_fmt_dim(_at(row, 2))}".lower()
    if "round" in blob or "oval" in blob:
        return "round"
    return "rect"


def _label_span(rows: list[list[Any]], labels: list[str], offset: int) -> None:
    anchors = _anchors(rows)
    if not anchors:
        return
    keys = [(_fmt_dim(_at(r, 1)), _fmt_dim(_at(r, 2))) for r in rows]
    first = keys[0]
    restarts = [i for i, key in enumerate(keys) if key == first and key != ("", "")]
    if not restarts or restarts[0] != 0:
        restarts = [0] + [i for i in restarts if i != 0]
    prev_end = 0
    for n, (idx, phrase) in enumerate(anchors):
        starts = [r for r in restarts if r <= idx]
        start = starts[-1] if starts else 0
        if start < prev_end:
            start = idx
        if n + 1 < len(anchors):
            next_idx = anchors[n + 1][0]
            next_starts = [r for r in restarts if start < r <= next_idx]
            end = next_starts[-1] if next_starts else next_idx
        else:
            end = len(rows)
        if end < start:
            end = start
        for j in range(start, end):
            labels[offset + j] = phrase
        prev_end = end


def _anchors(rows: list[list[Any]]) -> list[tuple[int, str]]:
    anchors: list[tuple[int, str]] = []
    i = 0
    while i < len(rows):
        token = _leaf_token(_at(rows[i], 0))
        if not token:
            i += 1
            continue
        phrase = _phrase_for_pair(token)
        if phrase:
            found = None
            for j in range(i + 1, min(len(rows), i + 5)):
                nxt = _leaf_token(_at(rows[j], 0))
                if not nxt:
                    continue
                if _pair_end(token, nxt):
                    found = j
                break
            if found is not None:
                anchors.append((i, phrase))
                i = found + 1
                continue
        low = token.lower()
        if low in {"top", "leaf"}:
            i += 1
            continue
        anchors.append((i, _normalize_leaf(token)))
        i += 1
    return anchors


# --- price list --------------------------------------------------------------


def _process_price_list(grid: SheetGrid, multiplier: float) -> list[ProcessedRow]:
    rows = grid.visible_rows()
    titles = [i for i, row in enumerate(rows) if _is_product_title(row)]
    out: list[ProcessedRow] = []
    for n, start in enumerate(titles):
        end = titles[n + 1] if n + 1 < len(titles) else len(rows)
        out.extend(_process_product(rows[start:end], multiplier))
    return out


def _is_product_title(row: list[Any]) -> bool:
    text = _text_at(row, 0)
    if not text or text.startswith(("-", "*", "•")) or _is_note(text):
        return False
    if _leaf_token(text) and (
        text.lower() in {"solid", "top", "leaf", "solid top"}
        or re.fullmatch(r"\d+", _leaf_token(text) or "")
        or re.fullmatch(r"\d+\s+leaf", text, re.I)
    ):
        return False
    if _text_at(row, 1):
        return False
    if any(_is_number(_at(row, j)) for j in FINISHED_COLS):
        return False
    return _is_title_text(text)


def _process_product(rows: list[list[Any]], multiplier: float) -> list[ProcessedRow]:
    title = _scrub(_text_at(rows[0], 0))
    if not title:
        return []
    header_at = next((i for i, row in enumerate(rows) if _is_width_header(row)), None)
    band_at = next((i for i, row in enumerate(rows) if _is_band_row(row)), None)
    spec_end = min(x for x in (header_at, band_at, len(rows)) if x is not None)
    spec_rows = rows[1:spec_end]
    data_rows = []
    if header_at is not None:
        for row in rows[header_at + 1 :]:
            if _is_note(_text_at(row, 0)) or _is_width_header(row) or _is_band_row(row):
                continue
            if _is_data_row(row):
                data_rows.append(row)
    notes = []
    seen: set[str] = set()
    for row in rows[1:]:
        text = _text_at(row, 0)
        if not _is_note(text):
            continue
        cleaned = _scrub(text)
        if cleaned and cleaned.casefold() not in seen:
            seen.add(cleaned.casefold())
            notes.append(cleaned)

    specs = _spec_rows_to_output(
        spec_rows,
        multiplier,
        left_bullet=0,
        left_text=1,
        right_bullet=8,
        right_text=9,
        price_cols=_SPEC_PRICE_COLS,
    )
    # Price grid first so the product name is the table title. Specs and
    # priced adds follow the grid; putting them first parks the name under
    # a page of construction notes.
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SECTION, [title])]
    if header_at is not None and data_rows:
        out.extend(_price_tables(rows[header_at], data_rows, multiplier))
    out.extend(specs)
    for note in notes:
        out.append(ProcessedRow(RowKind.PROSE, [note]))
    return out


def _is_width_header(row: list[Any]) -> bool:
    return _text_at(row, 1).lower() == "width"


def _is_band_row(row: list[Any]) -> bool:
    blob = " ".join(_text_at(row, j) for j in (3, 8, 13)).lower()
    return "standard finished" in blob or blob.strip() == "unfinished"


def _is_data_row(row: list[Any]) -> bool:
    if _fmt_dim(_at(row, 1)) or _fmt_dim(_at(row, 2)):
        return True
    if any(_is_number(_at(row, j)) for j in FINISHED_COLS):
        return True
    return _leaf_token(_at(row, 0)) is not None


def _price_tables(
    header: list[Any], data_rows: list[list[Any]], multiplier: float
) -> list[ProcessedRow]:
    price_cols = [
        j
        for j in FINISHED_COLS
        if _text_at(header, j)
        or any(_is_number(_at(row, j)) for row in data_rows)
    ]
    store_cols = [
        j
        for j in STORAGE_COLS
        if _text_at(header, j)
        or any(_fmt_storage(_at(row, j)) for row in data_rows)
    ]
    for row in data_rows:
        _unglue_shape_row(row)
    labels = assign_leaf_labels(data_rows)
    groups: list[list[int]] = []
    current: list[int] = []
    current_family = ""
    for i, row in enumerate(data_rows):
        fam = _family(row)
        if current and fam != current_family:
            groups.append(current)
            current = []
        current.append(i)
        current_family = fam
    if current:
        groups.append(current)

    out: list[ProcessedRow] = []
    header_cells = _table_header(header, price_cols, store_cols)
    for group in groups:
        block = [header_cells]
        for i in group:
            row = data_rows[i]
            price_cells = [_whole_retail(_at(row, j), multiplier) for j in price_cols]
            # A size with no finished price is not a retail row. Emitting
            # "2 Leaf | 60\" | Round" makes the layout treat it as a dark
            # header with no body (Liam and West Newton pedestal tables).
            if not any(price_cells):
                continue
            width, length = _split_glued_shape(
                _fmt_dim(_at(row, 1)), _fmt_dim(_at(row, 2))
            )
            cells = [
                labels[i],
                width,
                length,
                *price_cells,
            ]
            cells.extend(_fmt_storage(_at(row, j)) for j in store_cols)
            if any(cells):
                block.append(cells)
        if len(block) > 1:
            out.extend(ProcessedRow(RowKind.WIDE, cells) for cells in block)
    return out


def _table_header(header: list[Any], price_cols: list[int], store_cols: list[int]) -> list[str]:
    woods = []
    for j in price_cols:
        label = _wrap_wood_header(_scrub(_text_at(header, j)) or "Wood")
        woods.append(label)
    stores = [_storage_header(_text_at(header, j)) for j in store_cols]
    return ["Leaf", "Width", "Length", *woods, *stores]


def _spec_rows_to_output(
    rows: list[list[Any]],
    multiplier: float,
    *,
    left_bullet: int,
    left_text: int,
    right_bullet: int,
    right_text: int,
    price_cols: tuple[int, ...],
) -> list[ProcessedRow]:
    left = _side_paragraphs(rows, left_bullet, (left_text,), ())
    # Most tables bullet the right column and put the label in the next one.
    # A few put the bullet one column left and the label in the usual bullet
    # column. Read both, or that row's amount is thrown away with an empty label.
    right = _side_paragraphs(
        rows,
        (right_bullet - 1, right_bullet),
        (right_bullet, right_text),
        price_cols,
    )
    prose: list[str] = []
    options: list[tuple[str, str, str]] = []
    seen: set[str] = set()
    for text, price in left + right:
        cleaned = _scrub(text)
        if not cleaned:
            continue
        key = cleaned.casefold()
        if price is None:
            if key not in seen:
                seen.add(key)
                prose.append(cleaned)
            continue
        label = cleaned
        amount = _money(price, multiplier)
        if not amount:
            if key not in seen:
                seen.add(key)
                prose.append(label)
            continue
        unit = "leaf" if re.search(r"\bleaf\b", label, re.I) else "table"
        options.append((label, amount, unit))
    out: list[ProcessedRow] = [ProcessedRow(RowKind.PROSE, [line]) for line in prose]
    if options:
        out.append(ProcessedRow(RowKind.WIDE, ["Option", "Retail", "Per", "Note"]))
        for label, amount, unit in options:
            scope = "per leaf" if unit == "leaf" else "per table"
            out.append(ProcessedRow(RowKind.WIDE, [label, amount, unit, scope]))
    return out


def _side_paragraphs(
    rows: list[list[Any]],
    bullet_idx: int | tuple[int, ...],
    text_idxs: tuple[int, ...],
    price_idxs: tuple[int, ...],
) -> list[tuple[str, float | None]]:
    bullet_idxs = (bullet_idx,) if isinstance(bullet_idx, int) else tuple(bullet_idx)
    paras: list[tuple[str, float | None]] = []
    buf: list[str] = []
    price: float | None = None

    def flush() -> None:
        nonlocal buf, price
        text = " ".join(part for part in buf if part).strip()
        if text or price is not None:
            paras.append((text, price))
        buf = []
        price = None

    for row in rows:
        bullets = [_text_at(row, idx) for idx in bullet_idxs]
        parts = []
        for idx in text_idxs:
            if _is_number(_at(row, idx)):
                continue
            piece = _text_at(row, idx)
            if piece and piece not in {"-", "•"}:
                # A wrapped line sometimes keeps its own leading dash.
                piece = re.sub(r"^[\s]*[-•·]+\s*", "", piece).strip()
                if piece:
                    parts.append(piece)
        row_price = None
        for idx in price_idxs:
            num = _number(_at(row, idx))
            if num is not None:
                row_price = num
                break
        new_para = any(bullet in {"-", "•", "*"} for bullet in bullets)
        if new_para and (buf or price is not None):
            flush()
        if parts:
            buf.extend(parts)
        if row_price is not None:
            price = row_price
    flush()
    return paras


# --- options -----------------------------------------------------------------


def _process_options(grid: SheetGrid, multiplier: float) -> list[ProcessedRow]:
    rows = grid.visible_rows()
    out: list[ProcessedRow] = []
    notes_at = _find_row(rows, "notes")
    custom_at = _find_row(rows, "custom sized")
    butterfly_end = notes_at if notes_at is not None else (
        custom_at if custom_at is not None else len(rows)
    )
    butterfly = _butterfly_table(rows[:butterfly_end], multiplier)
    if butterfly:
        # Section is the table title and is kept with the grid. "Options"
        # was labeling both this grid and the notes grid.
        out.append(ProcessedRow(RowKind.SECTION, ["Butterfly leaf pricing"]))
        out.extend(_butterfly_catalog_notes(rows[:butterfly_end]))
        out.extend(butterfly)
    if notes_at is not None:
        note_end = custom_at if custom_at is not None else len(rows)
        notes = _options_notes(rows[notes_at:note_end], multiplier)
        if notes:
            out.append(ProcessedRow(RowKind.SECTION, ["Notes and options"]))
            out.extend(notes)
    if custom_at is not None:
        custom = _custom_size(rows[custom_at:], multiplier)
        if custom:
            # Kept with the guide body. A bare subhead was landing alone at
            # the bottom of the previous page.
            out.append(ProcessedRow(RowKind.SECTION, ["Custom sized tables"]))
            out.extend(custom)
    return out


def _butterfly_catalog_notes(rows: list[list[Any]]) -> list[ProcessedRow]:
    """The pre-header catalog warning is not a price row, so the grid skipped it."""
    out: list[ProcessedRow] = []
    seen: set[str] = set()
    for row in rows:
        raw = _text_at(row, 0)
        if "be sure" not in raw.lower():
            continue
        cleaned = _scrub(raw)
        if not cleaned or cleaned.casefold() in seen:
            continue
        seen.add(cleaned.casefold())
        out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
    return out


def _find_row(rows: list[list[Any]], needle: str) -> int | None:
    for i, row in enumerate(rows):
        blob = " ".join(_text_at(row, j) for j in range(min(len(row), 12))).lower()
        if needle in blob:
            return i
    return None


def _butterfly_table(rows: list[list[Any]], multiplier: float) -> list[ProcessedRow]:
    header_idx = None
    for i, row in enumerate(rows):
        labels = [_text_at(row, j) for j in OPT_FINISHED]
        if sum(1 for label in labels if label and not _is_number(label)) >= 3:
            header_idx = i
            break
    if header_idx is None:
        return []
    woods = [
        _wrap_wood_header(_scrub(_text_at(rows[header_idx], j)) or "Wood")
        for j in OPT_FINISHED
    ]
    add_header = _scrub(_text_at(rows[header_idx], 14)) or "Add to"
    subtitle = ""
    body: list[list[str]] = []
    pending_label = ""
    pending_add = ""
    pending_note = ""
    for row in rows[header_idx + 1 :]:
        prices = [_number(_at(row, j)) for j in OPT_FINISHED]
        if sum(1 for price in prices if price is not None) >= 3:
            label = pending_label or _scrub(_text_at(row, 0))
            if not label:
                continue
            cells = [label]
            cells.extend(_whole_retail(price, multiplier) if price is not None else "" for price in prices)
            cells.append(pending_add)
            body.append(cells)
            if pending_note and not subtitle:
                subtitle = pending_note
            pending_label = pending_add = pending_note = ""
            continue
        label = _scrub(_text_at(row, 0))
        note = _scrub(_text_at(row, 2))
        add_to = _scrub(_text_at(row, 14))
        if label and _is_title_text(_text_at(row, 0)):
            continue
        if label:
            pending_label = label
        if note:
            pending_note = note
        if add_to:
            pending_add = add_to
    if not body:
        return []
    out: list[ProcessedRow] = []
    if subtitle:
        out.append(ProcessedRow(RowKind.SUBHEAD, [subtitle]))
    header = ["Leaf", *woods, add_header]
    out.append(ProcessedRow(RowKind.WIDE, header))
    out.extend(ProcessedRow(RowKind.WIDE, cells) for cells in body)
    return out


def _options_notes(rows: list[list[Any]], multiplier: float) -> list[ProcessedRow]:
    # Left notes use column B, with a single add amount in E.
    # Right notes use column I (and a trailing "per leaf"), with the amount in J/L/M.
    left = _side_paragraphs(rows, 0, (1, 2), (4,))
    right = _side_paragraphs(rows, 7, (8, 10, 12), (9, 11, 12))
    return _paragraphs_to_rows(_prefer_priced(left + right), multiplier)


def _add_clause(text: str) -> tuple[str, str]:
    """Keep the priced add clause as the option label and return any other prose."""
    # Do not split on "except". That word is the exception to a no-charge note
    # ("no charge to change the radius … except clipped corner"), and dropping
    # it makes the note read as unconditional.
    parts = [p.strip(" ,") for p in re.split(r"(?<=\.)\s+", text) if p.strip(" ,")]
    if len(parts) < 2:
        return text, ""
    adds = [p for p in parts if _ADD_RE.search(p) or re.search(r"\bper\s+leaf\b", p, re.I)]
    if not adds:
        return text, ""
    rest = [p for p in parts if p not in adds]
    label = " ".join(adds)
    other = ". ".join(rest)
    if other and not other.endswith("."):
        other += "."
    return label, other


def _prefer_priced(paras: list[tuple[str, float | None]]) -> list[tuple[str, float | None]]:
    """Drop an unpriced duplicate of a paragraph that also carries a price."""
    priced_keys = {text.casefold() for text, price in paras if price is not None and text}
    out: list[tuple[str, float | None]] = []
    seen: set[tuple[str, str]] = set()
    for text, price in paras:
        key = (text.casefold(), "" if price is None else f"{price:.4f}")
        if not text or key in seen:
            continue
        if price is None and text.casefold() in priced_keys:
            continue
        seen.add(key)
        out.append((text, price))
    return out


def _paragraphs_to_rows(
    paras: list[tuple[str, float | None]], multiplier: float
) -> list[ProcessedRow]:
    prose: list[str] = []
    options: list[tuple[str, str, str]] = []
    seen: set[str] = set()
    for text, price in paras:
        if "$" in text:
            continue
        cleaned = _scrub(text)
        if not cleaned:
            continue
        if price is not None:
            amount = _money(price, multiplier)
            if amount:
                label, rest = _add_clause(cleaned)
                if rest and rest.casefold() not in seen:
                    seen.add(rest.casefold())
                    prose.append(rest)
                unit = "leaf" if re.search(r"\bleaf\b", label, re.I) else "table"
                options.append((label, amount, unit))
                continue
        if cleaned.casefold() in seen:
            continue
        seen.add(cleaned.casefold())
        prose.append(cleaned)
    out = [ProcessedRow(RowKind.PROSE, [line]) for line in prose]
    if options:
        out.append(ProcessedRow(RowKind.WIDE, ["Option", "Retail", "Per", "Note"]))
        for label, amount, unit in options:
            scope = "per leaf" if unit == "leaf" else "per table"
            out.append(ProcessedRow(RowKind.WIDE, [label, amount, unit, scope]))
    return out


def _guide_lines(pieces: list[tuple[str, str]]) -> list[str]:
    """Number dashed formula steps and join a sentence that was split across cells."""
    merged: list[tuple[str, str]] = []
    for kind, text in pieces:
        if (
            kind == "prose"
            and merged
            and merged[-1][0] == "prose"
            and not merged[-1][1].endswith((".", ":", "!", "?"))
            and text[:1].islower()
        ):
            merged[-1] = ("prose", f"{merged[-1][1]} {text}")
            continue
        merged.append((kind, text))
    out: list[str] = []
    step = 0
    for kind, text in merged:
        if kind == "step":
            step += 1
            out.append(f"{step}. {text}")
        else:
            out.append(text)
    return out


def _custom_size(rows: list[list[Any]], multiplier: float) -> list[ProcessedRow]:
    del multiplier  # K61:O61 are percentages, not dollar rates
    woods: list[str] | None = None
    wood_cols: list[int] | None = None
    rate_row: list[Any] | None = None
    seen: set[str] = set()
    pieces: list[tuple[str, str]] = []
    for row in rows:
        # Stop at column S. Column T onward is the hidden mirror on this sheet,
        # and xlrd 2 cannot report hidden columns on a legacy .xls file.
        rate_cols = [
            j
            for j in range(10, min(len(row), 19))
            if (_number(_at(row, j)) or 0) < 2 and _is_number(_at(row, j))
        ]
        is_rate = len(rate_cols) >= 3 and all(
            (_number(_at(row, j)) or 0) < 2 for j in rate_cols
        )
        if is_rate:
            rate_row = row
            if wood_cols is None:
                wood_cols = rate_cols
        else:
            headerish = [
                j
                for j in range(10, min(len(row), 19))
                if _text_at(row, j)
                and not _is_number(_at(row, j))
                and len(_text_at(row, j)) > 3
            ]
            if len(headerish) >= 3 and woods is None:
                woods = [
                    _wrap_wood_header(_scrub(_text_at(row, j)) or "Wood")
                    for j in headerish
                ]
                wood_cols = headerish
        # The rate row also carries an instruction in column B. Keep it.
        # The worked example in later columns is wholesale dollars, so any
        # cell with a "$" is skipped above.
        for idx in (0, 1, 4):
            raw = _text_at(row, idx)
            if not raw or "$" in raw:
                continue
            if _is_title_text(raw):
                continue
            stripped = raw.strip()
            kind = "step" if stripped.startswith("-") else "prose"
            body = stripped[1:].strip() if kind == "step" else raw
            cleaned = _scrub(body)
            if not cleaned or cleaned.casefold() in seen:
                continue
            seen.add(cleaned.casefold())
            pieces.append((kind, cleaned))
    out = [ProcessedRow(RowKind.PROSE, [line]) for line in _guide_lines(pieces)]
    if woods and wood_cols and rate_row is not None:
        header = ["Add for custom size", *woods[: len(wood_cols)]]
        values = [""]
        values.extend(_percent_add(_at(rate_row, j)) for j in wood_cols)
        out.append(ProcessedRow(RowKind.WIDE, header))
        out.append(ProcessedRow(RowKind.WIDE, values))
    return out


# --- PCL ---------------------------------------------------------------------


def _process_pcl(grid: SheetGrid, multiplier: float) -> list[ProcessedRow]:
    rows = grid.visible_rows()
    out: list[ProcessedRow] = [ProcessedRow(RowKind.SECTION, ["PCL Color List"])]
    finish_at = _find_row(rows, "category 1")
    color_rows = rows if finish_at is None else rows[:finish_at]
    out.extend(_color_tables(color_rows))
    if finish_at is not None:
        out.extend(_finishing_table(rows[finish_at:], multiplier))
    return out


def _is_color_header(text: str) -> bool:
    if not text or _is_number(text):
        return False
    if "cat" in text.lower():
        return False
    return _is_title_text(text)


def _color_bucket(name: str) -> str:
    low = name.casefold()
    if "weather" in low:
        return "Weathered colors"
    if "paint" in low:
        return "Paint colors"
    if "stain" in low or not low:
        return "Stain colors"
    return _scrub(name) or name


def _color_tables(rows: list[list[Any]]) -> list[ProcessedRow]:
    buckets: dict[str, list[str]] = {}
    order: list[str] = []
    left_name = "Stain colors"
    right_name = "Stain colors"

    def add(bucket: str, text: str) -> None:
        cleaned = _scrub(text)
        if not cleaned:
            return
        if bucket not in buckets:
            buckets[bucket] = []
            order.append(bucket)
        if cleaned.casefold() not in {c.casefold() for c in buckets[bucket]}:
            buckets[bucket].append(cleaned)

    for row in rows:
        left = _text_at(row, 0)
        right = _text_at(row, 6)
        if _is_color_header(left):
            left_name = _color_bucket(left)
        elif left:
            add(left_name, left)
        if _is_color_header(right):
            right_name = _color_bucket(right)
        elif right:
            add(right_name, right)

    out: list[ProcessedRow] = []
    for name in order:
        colors = buckets.get(name) or []
        if not colors:
            continue
        out.append(ProcessedRow(RowKind.SUBHEAD, [name]))
        # SKU, not WIDE: a color name has no price token, so the wide-table
        # flusher would treat every row as a new header and crush the columns.
        header = ["Color", "Color 2", "Color 3"]
        out.append(ProcessedRow(RowKind.SKU, header))
        for i in range(0, len(colors), 3):
            chunk = colors[i : i + 3]
            chunk.extend([""] * (3 - len(chunk)))
            out.append(ProcessedRow(RowKind.SKU, chunk))
    return out


def _finishing_table(rows: list[list[Any]], multiplier: float) -> list[ProcessedRow]:
    # A section becomes the table title and is kept on the same page as the
    # grid. The old subhead was painted on the previous page, and the grid
    # inherited the color-list section name.
    header = [
        "Size",
        "Finishing price\nCat 1",
        "Finishing price\nCat 2",
        "Finishing price\nCat 3",
        "With 2-tone\nCat 1",
        "With 2-tone\nCat 2",
        "With 2-tone\nCat 3",
        "Commercial or\n0/60 sheen add",
    ]
    body: list[list[str]] = []
    i = 0
    while i < len(rows):
        row = rows[i]
        size = _scrub(_text_at(row, 0))
        if not size or _is_color_header(_text_at(row, 0)):
            i += 1
            continue
        if not any(_is_number(_at(row, j)) for j in (5, 7, 8, 10, 11)):
            i += 1
            continue
        nxt = rows[i + 1] if i + 1 < len(rows) else []
        cat2 = _cat_amount(row, "2")
        cat3 = _cat_amount(nxt, "3") if nxt else None
        cells = [
            size,
            _whole_retail(_at(row, 5), multiplier),  # F finishing price, not hidden base
            _whole_retail(cat2, multiplier) if cat2 is not None else "",
            _whole_retail(cat3, multiplier) if cat3 is not None else "",
            _whole_retail(_at(row, 8), multiplier),
            _whole_retail(_tone_amount(row, "2"), multiplier),
            _whole_retail(_tone_amount(nxt, "3"), multiplier) if nxt else "",
            _whole_retail(_at(row, 11), multiplier),
        ]
        if any(cells[1:]):
            body.append(cells)
        i += 2 if nxt and not _text_at(nxt, 0) else 1
    if not body:
        return []
    out: list[ProcessedRow] = [
        ProcessedRow(RowKind.SECTION, ["Category 1, 2 and 3 finishing prices"]),
        ProcessedRow(RowKind.WIDE, header),
    ]
    out.extend(ProcessedRow(RowKind.WIDE, cells) for cells in body)
    return out


def _cat_amount(row: list[Any], cat: str) -> float | None:
    """Column H amount when column G names this category."""
    label = _text_at(row, 6).lower().replace(".", "")
    if f"cat {cat}" in label or f"cat{cat}" in label:
        return _number(_at(row, 7))
    return None


def _tone_amount(row: list[Any], cat: str) -> float | None:
    label = _text_at(row, 9).lower().replace(".", "")
    if f"cat {cat}" in label or f"cat{cat}" in label:
        return _number(_at(row, 10))
    return None
