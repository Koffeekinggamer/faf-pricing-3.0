"""Retail transform for wide wholesale books (e.g. Artisan Chairs)."""

from __future__ import annotations

import re
from typing import Any

from scripts.finished_only import drop_unfinished_note_text
from scripts.dealer_book import (
    FOB_RE,
    PREFERRED_RE,
    WHOLESALE_RE,
    ProcessedRow,
    RowKind,
    _format_retail_price,
    _sanitize_text,
    row_is_blank,
)
from scripts.dealer_terms import is_builder_contact_text, is_dealer_terms_text

EFFECTIVE_RE = re.compile(
    r"prices\s+effective\s+starting\s+"
    r"(January|February|March|April|May|June|July|August|September|October|November|December)"
    r"\s+(\d{1,2}),\s*(\d{4})",
    re.I,
)
LOGIN_RE = re.compile(r"username\s*:|password\s*:", re.I)
ADD_LABEL_RE = re.compile(r"^add\b", re.I)
EXCEL_ERROR_RE = re.compile(r"^#(REF|VALUE|N/A|DIV/0!|NAME\?|NULL!|NUM!|GETTING_DATA)", re.I)
DASH_RE = re.compile(r"[\u2010-\u2015\u2212]|--+")
COST_WORD_RE = re.compile(r"\bcosts?\b", re.I)
POLICY_RE = re.compile(
    r"minimum\s+price\s+policy|marvin\s+mullet|unilaterally\s+adopted|"
    r"internet\s+policy",
    re.I,
)
STALE_NOTICE_RE = re.compile(
    r"plain\s+sawn\s+white\s+oak|effective\s+march\s+4,\s*2024",
    re.I,
)
PAGE1_LABELS = {
    "options",
    "seats",
    "miscellaneous",
}
HEARTLAND_COLLECTIONS = {"asher", "lenova", "martin"}
STYLE_HEADER = "Style"
FORBIDDEN_RE = re.compile(
    r"wholesale|dealer|\bcosts?\b|markup|multiplier|net\s*30|net\s*price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s*ship",
    re.I,
)

# Artisan's printed grid: unfinished prices/headers sit in D-K, finished in L-S.
UNFINISHED_COL_START = 3  # D
UNFINISHED_COL_END = 10  # K
FINISHED_COL_START = 11  # L
ADD_PRICE_COL = 14  # O
ROUGH_SAWN_UNFINISHED_HEADER_COL = 2  # C


def is_artisan_style_grid(grid: list[list]) -> bool:
    for row in grid[:40]:
        for c in row:
            if isinstance(c, str) and "finished and unfinished" in c.lower():
                return True
    return False


def extract_effective_label(grid: list[list]) -> str | None:
    for row in grid:
        for c in row:
            if not isinstance(c, str):
                continue
            m = EFFECTIVE_RE.search(c)
            if m:
                return f"Effective {m.group(1)} {int(m.group(2))}, {m.group(3)}"
    return None


def retail_title(builder_name: str, effective: str | None) -> str:
    if effective:
        return f"{builder_name} Retail Price List · {effective}"
    return f"{builder_name} Retail Price List"


def _cell_str(c: Any) -> str:
    if c is None:
        return ""
    return str(c).strip()


def _joined(row: list) -> str:
    return " ".join(_cell_str(c) for c in row if _cell_str(c))


def _max_used_col(grid: list[list]) -> int:
    m = 0
    for row in grid:
        for j, c in enumerate(row):
            if _cell_str(c):
                m = max(m, j)
    return m


def _add_label_text(row: list) -> str:
    for c in row:
        s = _cell_str(c)
        if ADD_LABEL_RE.match(s):
            return s
    return ""


def _is_add_row(row: list) -> bool:
    return bool(_add_label_text(row))


def _is_number(c: Any) -> bool:
    return isinstance(c, (int, float)) and not isinstance(c, bool)


def _finished_price_indices(row: list) -> list[int]:
    indices = [
        j
        for j, c in enumerate(row)
        if j >= FINISHED_COL_START
        and _is_number(c)
        and float(c) >= 15
    ]
    if indices:
        return indices
    # Compact look-alike grids may not use the L-S finished block.
    legacy = [
        j
        for j, c in enumerate(row)
        if j >= 3 and _is_number(c) and float(c) >= 15
    ]
    if len(legacy) >= 16:
        return legacy[8:]
    if len(legacy) == 2:
        return legacy[1:]
    return []


def _is_price_product_row(row: list) -> bool:
    if not _cell_str(row[0] if row else ""):
        return False
    return len(_finished_price_indices(row)) >= 1


def _rewrite_add_label(text: str) -> str:
    t = text.strip()
    if not t:
        return t
    t = COST_WORD_RE.sub("", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+\)", ")", t)
    t = re.sub(r"\(\s+", "(", t)
    t = t.replace("( ", "(").strip(" -")
    if ADD_LABEL_RE.match(t) and "fabric or leather" in t.lower() and "(" not in t:
        return "ADD (to fabric or leather)"
    if t.upper().startswith("ADD") and "fabric or leather" in t.lower():
        return "ADD (to fabric or leather)"
    return t


def _clean_text(text: str, multiplier: float) -> str:
    t = _sanitize_text(text, multiplier)
    if not t:
        return ""
    if EXCEL_ERROR_RE.match(t):
        return ""
    t = DASH_RE.sub(" ", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;•")
    if t.lower() == "unfinished":
        return ""
    if COST_WORD_RE.search(t) and ADD_LABEL_RE.match(t):
        t = _rewrite_add_label(t)
    return t.strip()


def _row_has_finished_headers(row: list) -> bool:
    for j, c in enumerate(row):
        if j < FINISHED_COL_START:
            continue
        s = _cell_str(c)
        if s and not _is_number(c):
            return True
    return False


def _row_has_unfinished_headers(row: list) -> bool:
    for j, c in enumerate(row):
        if j == ROUGH_SAWN_UNFINISHED_HEADER_COL or (
            UNFINISHED_COL_START <= j <= UNFINISHED_COL_END
        ):
            s = _cell_str(c)
            if s and not _is_number(c):
                return True
    return False


def _drop_unfinished_header_cells(row: list, cells: list[str]) -> list[str]:
    if not (_row_has_finished_headers(row) and _row_has_unfinished_headers(row)):
        return cells
    out = list(cells)
    for j in range(len(out)):
        if j == ROUGH_SAWN_UNFINISHED_HEADER_COL or (
            UNFINISHED_COL_START <= j <= UNFINISHED_COL_END
        ):
            # Keep non-header notes that are not duplicated finished labels.
            src = _cell_str(row[j] if j < len(row) else "")
            finished_labels = {
                _cell_str(row[k]).lower()
                for k in range(FINISHED_COL_START, len(row))
                if _cell_str(row[k])
            }
            if src.lower() in finished_labels or (
                UNFINISHED_COL_START <= j <= UNFINISHED_COL_END
            ):
                out[j] = ""
    return out


def _compact_cells(cells: list[str]) -> list[str]:
    return [c for c in cells if str(c).strip()]


def _slice_finished_grid(cells: list[str]) -> list[str]:
    name = cells[0] if cells else ""
    finished = list(cells[FINISHED_COL_START : FINISHED_COL_START + 8])
    while len(finished) < 8:
        finished.append("")
    return [name, *finished]


def _is_name_and_note_row(row: list) -> bool:
    name = _cell_str(row[0] if row else "")
    if not name:
        return False
    if _row_has_finished_headers(row):
        return False
    others = [
        _cell_str(c)
        for j, c in enumerate(row)
        if j > 0 and _cell_str(c) and not _is_number(c)
    ]
    return len(others) == 1 and not any(_is_number(c) for c in row)


def _add_price_cell(row: list) -> Any:
    if ADD_PRICE_COL < len(row) and row[ADD_PRICE_COL] not in (None, ""):
        return row[ADD_PRICE_COL]
    for j, c in enumerate(row):
        if j == 0:
            continue
        if _is_number(c) and float(c) > 0:
            return c
        s = _cell_str(c)
        if s.startswith("$"):
            return c
    return None


def _add_name_cell(row: list) -> str:
    for c in row:
        s = _cell_str(c)
        if not s:
            continue
        if ADD_LABEL_RE.match(s):
            continue
        if _is_number(c):
            continue
        if s.startswith("$"):
            continue
        return s
    return ""


def _transform_add_row(row: list, multiplier: float) -> list[str]:
    name = _clean_text(_add_name_cell(row), multiplier)
    label = _rewrite_add_label(_clean_text(_add_label_text(row), multiplier) or "ADD")
    if not label.upper().startswith("ADD"):
        label = "ADD"
    price_raw = _add_price_cell(row)
    price = _format_retail_price(price_raw, multiplier) if price_raw not in (None, "") else ""
    value = " ".join(part for part in (label, price) if part)
    return _compact_cells([name, value])


def _transform_wide_cells(
    row: list, multiplier: float, *, is_add: bool, is_price: bool, width: int
) -> list[str]:
    if is_add:
        return _transform_add_row(row, multiplier)

    out: list[str] = []
    finished_idx = set(_finished_price_indices(row)) if is_price else set()
    for j in range(width + 1):
        c = row[j] if j < len(row) else None
        if c is None or c == "":
            out.append("")
            continue
        if _is_number(c):
            if is_price and j in finished_idx:
                out.append(_format_retail_price(c, multiplier))
            else:
                # Drop unfinished prices and any other numeric leftovers.
                out.append("")
            continue
        t = _clean_text(_cell_str(c), multiplier)
        if t.upper() == "ADD" or ADD_LABEL_RE.match(t):
            out.append(_rewrite_add_label(t) if COST_WORD_RE.search(t) else t)
        elif t:
            out.append(t)
        else:
            out.append("")
    if not is_price:
        out = _drop_unfinished_header_cells(row, out)
    return out


def artisan_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for c in pr.cells:
            s = str(c)
            low = s.lower()
            if FORBIDDEN_RE.search(s):
                bad.append(s)
            if "preferred dealer" in low:
                bad.append(s)
            if FOB_RE.search(low):
                bad.append(s)
            if LOGIN_RE.search(s):
                bad.append(s)
            if DASH_RE.search(s):
                bad.append(s)
            if EXCEL_ERROR_RE.search(s):
                bad.append(s)
            if POLICY_RE.search(s):
                bad.append(s)
            if STALE_NOTICE_RE.search(s):
                bad.append(s)
            if is_builder_contact_text(s):
                bad.append(s)
    return bad


def _skip_source_row(joined: str) -> bool:
    if FOB_RE.search(joined) or LOGIN_RE.search(joined):
        return True
    if POLICY_RE.search(joined):
        return True
    if STALE_NOTICE_RE.search(joined):
        return True
    if is_builder_contact_text(joined) or is_dealer_terms_text(joined):
        return True
    low = joined.lower()
    if "username" in low or "password" in low:
        return True
    if "www." in low or "http://" in low or "https://" in low:
        return True
    return False


def process_artisan_book(
    grid: list[list],
    *,
    builder_name: str,
    multiplier: float,
) -> tuple[list[ProcessedRow], str]:
    effective = extract_effective_label(grid)
    doc_title = retail_title(builder_name, effective)
    width = _max_used_col(grid)

    out: list[ProcessedRow] = []
    title_written = False
    in_price_grid = False
    current_chair = ""
    last_finished_header: list[str] = []
    nail_heads_labeled = False
    standard_flow = False

    def style_header() -> list[str]:
        woods = last_finished_header[1:] if last_finished_header else [""] * 8
        return [STYLE_HEADER, *woods]

    def clear_sticky_section() -> None:
        # pdf_builder keeps the last SECTION as the next table banner.
        # An empty section clears a rough-sawn or Heartland name so a
        # multi-collection table is not labeled with another collection.
        out.append(ProcessedRow(RowKind.SECTION, [""]))

    def open_standard_flow() -> None:
        nonlocal standard_flow
        if standard_flow or not last_finished_header:
            return
        clear_sticky_section()
        out.append(ProcessedRow(RowKind.WIDE, style_header()))
        standard_flow = True

    def close_standard_flow() -> None:
        nonlocal standard_flow
        standard_flow = False

    def begin_heartland(name: str, note: str) -> None:
        nonlocal current_chair
        close_standard_flow()
        current_chair = name
        out.append(ProcessedRow(RowKind.SECTION, [name]))
        if note:
            out.append(ProcessedRow(RowKind.PROSE, [note]))
        if last_finished_header:
            out.append(ProcessedRow(RowKind.WIDE, style_header()))

    for idx, row in enumerate(grid):
        if row_is_blank(row):
            if title_written:
                out.append(ProcessedRow(RowKind.BLANK, []))
            continue

        joined = _joined(row)
        if _skip_source_row(joined):
            continue

        if WHOLESALE_RE.search(joined) and "price list" in joined.lower():
            if not title_written:
                out.append(ProcessedRow(RowKind.TITLE, [doc_title]))
                title_written = True
            continue

        if EFFECTIVE_RE.search(joined):
            continue

        labels = {_cell_str(c).lower() for c in row if _cell_str(c)}
        if labels == {"unfinished", "finished"}:
            in_price_grid = True
            continue
        if labels == {"unfinished"}:
            continue

        if "finished and unfinished" in joined.lower():
            continue

        if _is_add_row(row):
            cells = _transform_add_row(row, multiplier)
            if cells:
                if cells[0].lower() == "nail heads" and not nail_heads_labeled:
                    out.append(ProcessedRow(RowKind.PROSE, ["Nail Heads"]))
                    nail_heads_labeled = True
                out.append(ProcessedRow(RowKind.WIDE, cells))
            continue

        if _is_price_product_row(row):
            cells = _transform_wide_cells(
                row, multiplier, is_add=False, is_price=True, width=width
            )
            # Compact rough-sawn price rows so unfinished columns disappear.
            if len(_finished_price_indices(row)) == 1:
                price = next((c for c in cells if str(c).startswith("$")), "")
                name = cells[0] if cells else _clean_text(_cell_str(row[0]), multiplier)
                if current_chair:
                    name = f"{current_chair} {name}"
                out.append(ProcessedRow(RowKind.WIDE, _compact_cells([name, price])))
            else:
                if current_chair.lower() not in HEARTLAND_COLLECTIONS:
                    open_standard_flow()
                sliced = _slice_finished_grid(cells)
                if current_chair and sliced:
                    sliced[0] = f"{current_chair} {sliced[0]}"
                out.append(ProcessedRow(RowKind.WIDE, sliced))
            continue

        if _is_name_and_note_row(row):
            name = _clean_text(_cell_str(row[0]), multiplier)
            note = ""
            for j, c in enumerate(row):
                if j == 0:
                    continue
                t = _clean_text(_cell_str(c), multiplier)
                if t:
                    note = t
                    break
            if name.lower() in HEARTLAND_COLLECTIONS:
                begin_heartland(name, note)
            else:
                current_chair = name
                open_standard_flow()
            continue

        filled = [(j, c) for j, c in enumerate(row) if _cell_str(c)]
        if len(filled) == 1 and filled[0][0] == 0:
            text = _clean_text(_cell_str(filled[0][1]), multiplier)
            if text and len(text) < 60:
                if in_price_grid and "!" not in text and not text.lower().startswith("effective"):
                    if text.lower() in HEARTLAND_COLLECTIONS:
                        begin_heartland(text, "")
                    else:
                        current_chair = text
                        open_standard_flow()
                elif text.lower() in {"options", "seats"}:
                    # PROSE before the first table page-breaks while the title
                    # is pending and leaves a blank cover. Seat rows start
                    # directly under the title.
                    continue
                elif text.lower() in PAGE1_LABELS:
                    out.append(ProcessedRow(RowKind.PROSE, [text]))
                else:
                    out.append(ProcessedRow(RowKind.SECTION, [text]))
                continue

        has_num = any(_is_number(c) and float(c) >= 10 for c in row)
        if not has_num and len(filled) >= 2:
            # "No upcharge" option rows have a name plus a note, no ADD label.
            texts = [_clean_text(_cell_str(c), multiplier) for _, c in filled]
            texts = [t for t in texts if t]
            if len(texts) == 2 and texts[1].lower() == "no upcharge":
                out.append(ProcessedRow(RowKind.WIDE, texts))
                continue
            cells = _transform_wide_cells(
                row, multiplier, is_add=False, is_price=False, width=width
            )
            if any(cells):
                # Compact rough-sawn headers to finished label only.
                nonempty = [c for c in cells if str(c).strip()]
                if (
                    len(nonempty) == 2
                    and nonempty[0]
                    and "rough sawn" in nonempty[1].lower()
                ):
                    notes: list[str] = []
                    for later in grid[idx + 1 :]:
                        if row_is_blank(later):
                            break
                        if not _is_price_product_row(later):
                            break
                        for j, c in enumerate(later):
                            if j == 0 or _is_number(c):
                                continue
                            t = _clean_text(_cell_str(c), multiplier)
                            if t and t not in notes:
                                notes.append(t)
                    current_chair = nonempty[0]
                    close_standard_flow()
                    out.append(ProcessedRow(RowKind.SECTION, [nonempty[0]]))
                    out.append(ProcessedRow(RowKind.SUBHEAD, [nonempty[1]]))
                    if notes:
                        out.append(ProcessedRow(RowKind.PROSE, [" ".join(notes)]))
                elif _row_has_finished_headers(row):
                    sliced = _slice_finished_grid(cells)
                    if sliced and sliced[0]:
                        current_chair = sliced[0]
                        last_finished_header = list(sliced)
                        if current_chair.lower() in HEARTLAND_COLLECTIONS:
                            begin_heartland(current_chair, "")
                        else:
                            open_standard_flow()
                else:
                    label = _clean_text(_cell_str(filled[0][1]), multiplier)
                    if label.lower() in PAGE1_LABELS or label.lower().startswith(
                        "asher, lenova, martin"
                    ):
                        out.append(ProcessedRow(RowKind.PROSE, [label]))
                    else:
                        out.append(ProcessedRow(RowKind.WIDE, cells))
            continue

        if "unfinished" in joined.lower() and drop_unfinished_note_text(joined) == "":
            continue

        cells = []
        for c in row:
            if c is None or _is_number(c):
                continue
            t = _clean_text(_cell_str(c), multiplier)
            if t:
                cells.append(t)
        if cells:
            label = cells[0]
            if label.lower() in {"options", "seats"}:
                continue
            if label.lower() in PAGE1_LABELS or label.lower().startswith(
                "asher, lenova, martin"
            ):
                out.append(ProcessedRow(RowKind.PROSE, [label]))
            else:
                out.append(ProcessedRow(RowKind.PROSE, cells))

    return out, doc_title
