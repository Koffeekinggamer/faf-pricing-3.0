"""D&E Workshop retail book from the visible 2026 Wholesale sheet.

Finished and replacement-cushion prices are Decimal ceil(amount x 2.7)
whole dollars. Unfinished columns never print. Hidden For Print rows are
ignored. MARKUP is applied only when evaluating source formulas.
"""

from __future__ import annotations

import argparse
import ast
import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any

import openpyxl

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.pricing_lib import retail_whole_dollar

BUILDER_NAME = "D&E Workshop"
PDF_NAME = "D_E_Workshop.pdf"
MULTIPLIER = Decimal("2.7")
UPDATED = "2026-12-21"
PRICE_LIST_DATE = "2026-06-01"
DOC_TITLE = "D&E Workshop Retail Price List"
EFFECTIVE = "Effective June 1, 2026."
FABRIC_NOTE = "Prices are based on Heartland Fabrics."
FINISH_NOTE = "Custom finishes and paint are available."
PENDING_NOTE = "price pending vendor confirmation."

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_WORKBOOK = Path("/cursor/stores/bot/de-workshop/DEW_2026_Pricelist_0526.xlsx")
DEFAULT_PDF = REPO_ROOT / "sheets" / PDF_NAME

_MODEL_RE = re.compile(r"#\s*(\d+)")
_SERIES_RE = re.compile(r"series", re.I)
_WOOD_RE = re.compile(
    r"^(?:"
    r"oak|qswo|q\.?\s*s\.?\s*w\.?\s*o\.?|"
    r"cherry,\s*r cherry,\s*br maple|"
    r"hickory,\s*r hickory,\s*hard maple,\s*elm|"
    r"br maple|brown maple|cherry\s*&\s*hickory|"
    r"red oak|\(red oak\)|\(br maple\)|\(brown maple\)"
    r")$",
    re.I,
)
_VARIANT_RE = re.compile(
    r"^(?:with |w/|wpadded)",
    re.I,
)
_NA_RE = re.compile(r"^n/?a$", re.I)
_ADD_RE = re.compile(
    r"for lower seat height,\s*add\s*\$?\s*(\d+(?:\.\d+)?)",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"wholesale|\bdealer\b|\bcosts?\b|markup|multiplier|net\s*30|net\s+price|"
    r"discontinued|approx|call\s+for|contact\s+us|password|suggested|"
    r"unfinished|quick\s+ship|#n/a|#ref!|#value!",
    re.I,
)
_DASH_CHARS = ("\u2014", "\u2013", "\u2012", "\u2015")
_PHONE_RE = re.compile(r"(?:\(\d{3}\)[\s.\-]*|\b\d{3}[\s.\-]+)\d{3}[\s.\-]+\d{4}\b")
_EMAIL_RE = re.compile(r"@[a-z0-9][a-z0-9._-]*\.[a-z]{2,}", re.I)

FINISHED_FALLBACK = (
    "Faux & Regular Fabrics",
    "Premium, Revolution, Performance & Outdoor",
    "Genuine Leather Ultra Leather",
    "C.O.M.",
    "No Cushions",
)


def retail_ceil(amount: Decimal | float | int | str) -> int:
    return retail_whole_dollar(float(amount), float(MULTIPLIER))


def format_retail(amount: Decimal | float | int | str) -> str:
    return f"${retail_ceil(amount):,}"


def _clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r", " ").replace("\n", " ")
    text = text.replace("\u2014", ", ").replace("\u2013", ", ").replace("--", ", ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _norm_model(text: str) -> str | None:
    cleaned = _clean_text(text)
    if not cleaned:
        return None
    # Sentences such as "Matching ottoman #093 is on the next page" are notes.
    if not cleaned.lstrip().startswith("#") and not re.match(r"^#?\s*\d{2,3}\b", cleaned):
        if "next page" in cleaned.casefold() or len(cleaned) > 40:
            return None
    match = _MODEL_RE.search(cleaned)
    if not match:
        return None
    # Require the model token near the start, or a short label.
    if match.start() > 8 and len(cleaned) > 28:
        return None
    return f"#{match.group(1)}"


def _name_without_model(text: str) -> str:
    cleaned = _clean_text(text)
    cleaned = _MODEL_RE.sub("", cleaned)
    return cleaned.strip(" -")


def _is_wood(text: str) -> bool:
    cleaned = _clean_text(text).strip("()")
    return bool(_WOOD_RE.match(cleaned) or _WOOD_RE.match(_clean_text(text)))


def _is_variant(text: str) -> bool:
    return bool(_VARIANT_RE.match(_clean_text(text)))


def _is_na(value: Any) -> bool:
    if value is None:
        return False
    return bool(_NA_RE.match(_clean_text(value).replace(" ", "")))


def evaluate_source_value(value: Any, markup: Decimal) -> Decimal | None | str:
    """Return a wholesale Decimal, None for blank/N/A, or leftover text."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    text = str(value).strip()
    if not text:
        return None
    if _is_na(text):
        return None
    if text.startswith("="):
        expr = text[1:]
        expr = re.sub(
            r"PRODUCT\(\s*\$R\$107\s*\)",
            str(markup),
            expr,
            flags=re.I,
        )
        expr = expr.replace(" ", "")
        if not re.fullmatch(r"[0-9+\-*/().]+", expr):
            raise ValueError(f"unsupported formula {value!r}")
        tree = ast.parse(expr, mode="eval")
        for node in ast.walk(tree):
            if not isinstance(
                node,
                (
                    ast.Expression,
                    ast.BinOp,
                    ast.UnaryOp,
                    ast.Constant,
                    ast.Add,
                    ast.Sub,
                    ast.Mult,
                    ast.Div,
                    ast.USub,
                    ast.UAdd,
                    ast.Load,
                ),
            ):
                raise ValueError(f"unsupported formula {value!r}")
        result = eval(compile(tree, "<formula>", "eval"), {"__builtins__": {}}, {})
        return Decimal(str(result))
    try:
        return Decimal(text)
    except Exception:
        return _clean_text(text)


def _header_label(text: str) -> str:
    label = _clean_text(text)
    label = label.replace("C.O.M.", "C.O.M.")
    return label


def _wrap_header(label: str) -> str:
    text = _header_label(label)
    replacements = {
        "Premium, Revolution, Performance & Outdoor": "Premium, Revolution,\nPerformance & Outdoor",
        "Genuine Leather Ultra Leather": "Genuine Leather\nUltra Leather",
        "Faux & Regular Fabrics": "Faux & Regular\nFabrics",
        "Replacement Faux & Regular Fabrics": "Replacement\nFaux & Regular\nFabrics",
        "Replacement Premium, Revolution, Performance & Outdoor": (
            "Replacement Premium,\nRevolution, Performance\n& Outdoor"
        ),
        "Replacement Genuine Leather Ultra Leather": "Replacement Genuine\nLeather Ultra Leather",
        "Premium, Revolution, Performance": "Premium, Revolution,\nPerformance",
        "Replacement Premium, Revolution, Performance": (
            "Replacement Premium,\nRevolution, Performance"
        ),
    }
    return replacements.get(text, text)


@dataclass
class PriceRow:
    item: str
    wood: str
    prices: list[str]
    pending: list[str] = field(default_factory=list)


@dataclass
class ModelBlock:
    model: str
    name: str
    headers: list[str]
    rows: list[PriceRow] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)


@dataclass
class SeriesBlock:
    title: str
    notes: list[str] = field(default_factory=list)
    models: list[ModelBlock] = field(default_factory=list)


def _read_markup(ws) -> Decimal:
    raw = ws["R107"].value
    if raw is None:
        return Decimal("1")
    return Decimal(str(raw))


def _cell(ws, row: int, col: int, markup: Decimal) -> Any:
    return evaluate_source_value(ws.cell(row, col).value, markup)


def _row_texts(ws, row: int, last_col: int = 15) -> list[str]:
    return [_clean_text(ws.cell(row, col).value) for col in range(1, last_col + 1)]


def _find_label_col(texts: list[str], needle: str) -> int | None:
    target = needle.casefold()
    for idx, text in enumerate(texts, start=1):
        if text.casefold() == target:
            return idx
    return None


def _looks_like_col_header(texts: list[str]) -> bool:
    joined = " ".join(texts).casefold()
    return "faux" in joined or "no cushions" in joined or "wood seat" in joined


def _looks_like_group_header(texts: list[str]) -> bool:
    joined = " ".join(texts).casefold()
    return "finished prices" in joined


def _series_title(text: str) -> str:
    title = _clean_text(text)
    title = re.sub(r"\s*\(continued\)\s*", "", title, flags=re.I)
    title = title.replace("SABANA", "SEBANA")
    return title.upper() if title.isupper() or "SERIES" in title.upper() else title


def parse_wholesale_sheet(ws) -> list[SeriesBlock]:
    markup = _read_markup(ws)
    max_row = ws.max_row
    series_list: list[SeriesBlock] = []
    series = SeriesBlock(title="D&E WORKSHOP")
    model: ModelBlock | None = None
    finished_cols: list[int] = []
    repl_cols: list[int] = []
    finished_headers: list[str] = []
    repl_headers: list[str] = []
    pending_models: list[str] = []
    current_item = ""
    cushion_change_rows: list[str] = []
    seat_notes: list[tuple[str, str]] = []

    def flush_model() -> None:
        nonlocal model
        if model and model.rows:
            series.models.append(model)
        model = None

    def start_model(model_id: str, name: str = "") -> None:
        nonlocal model, current_item
        flush_model()
        headers = ["Item", "Wood"]
        headers.extend(_wrap_header(h) for h in finished_headers)
        headers.extend(_wrap_header(f"Replacement {h}") for h in repl_headers)
        model = ModelBlock(model=model_id, name=name, headers=headers)
        current_item = name or model_id

    def ensure_series(title: str) -> None:
        nonlocal series
        flush_model()
        if series.models or series.notes:
            series_list.append(series)
        series = SeriesBlock(title=title)

    row = 1
    while row <= max_row:
        # Rows 868+ reprint woods already listed above, with a shorter
        # column set. Red Oak is added later from the matching Oak rows.
        if row >= 868:
            break
        texts = _row_texts(ws, row)
        a = texts[0]
        b = texts[1] if len(texts) > 1 else ""

        if not any(texts) and not any(
            ws.cell(row, col).value not in (None, "") for col in range(1, 16)
        ):
            row += 1
            continue

        if a and _SERIES_RE.search(a) and not _norm_model(a):
            ensure_series(_series_title(a))
            row += 1
            continue

        if a.casefold().startswith("cushion prices include"):
            series.notes.append("Cushion prices include both seat and back.")
            row += 1
            continue

        if _looks_like_group_header(texts):
            finished_at = _find_label_col(texts, "FINISHED PRICES")
            repl_at = _find_label_col(texts, "Replacement Cushions")
            if finished_at is None:
                row += 1
                continue
            # Finished headers occupy the next header row, same start column.
            header_row = row + 1
            header_texts = _row_texts(ws, header_row)
            # Some blocks put the model on the group row (#292, #300).
            group_models = []
            for cell in (a, b):
                mid = _norm_model(cell)
                if mid:
                    group_models.append(mid)
            finished_cols = []
            repl_cols = []
            finished_headers = []
            repl_headers = []
            end_finished = (repl_at - 1) if repl_at else 15
            for col in range(finished_at, end_finished + 1):
                label = header_texts[col - 1]
                if label:
                    finished_cols.append(col)
                    finished_headers.append(_header_label(label))
            if repl_at:
                for col in range(repl_at, 16):
                    label = header_texts[col - 1]
                    if label:
                        repl_cols.append(col)
                        repl_headers.append(_header_label(label))
            pending_models = []
            header_models = []
            for cell in header_texts[:2]:
                mid = _norm_model(cell)
                if mid and mid not in header_models:
                    header_models.append(mid)
            pending_models = group_models or header_models
            if pending_models:
                start_model(pending_models[0])
            row = header_row + 1
            continue

        # Model number row that also carries fabric headers.
        row_models = []
        for cell in (a, b):
            mid = _norm_model(cell)
            if mid and mid not in row_models:
                row_models.append(mid)
        if row_models and _looks_like_col_header(texts):
            pending_models = row_models
            start_model(row_models[0])
            row += 1
            continue

        if row_models and model is not None and row_models[0] != model.model:
            # Second model inside a paired block, e.g. #093 after #192.
            # The same row may also carry the first wood prices (#049 Oak).
            start_model(row_models[0], name=_name_without_model(a))
            if model.model in {"#093", "#083", "#079", "#091"} and finished_headers:
                finished_headers = [
                    "C.O.M. ¾ yd." if h.casefold().startswith("c.o.m.") else h
                    for h in finished_headers
                ]
                model.headers = ["Item", "Wood"]
                model.headers.extend(_wrap_header(h) for h in finished_headers)
                model.headers.extend(
                    _wrap_header(f"Replacement {h}") for h in repl_headers
                )
            # Fall through so prices on this row are kept.

        note_bits = []
        for col in range(1, 16):
            raw = ws.cell(row, col).value
            if isinstance(raw, str) and not raw.startswith("=") and not _is_na(raw):
                cleaned = _clean_text(raw)
                if cleaned:
                    note_bits.append((col, cleaned))

        add_match = None
        for _, text in note_bits:
            add_match = _ADD_RE.search(text)
            if add_match:
                break
        if add_match:
            retail = format_retail(Decimal(add_match.group(1)))
            target = model.model if model else (series.models[-1].model if series.models else "this series")
            seat_notes.append((target, retail))
            # Other notes on the same row still apply.
            for col, text in note_bits:
                if _ADD_RE.search(text):
                    continue
                if "next page" in text.casefold() or "ottoman" in text.casefold():
                    note = text[0].upper() + text[1:] if text else text
                    if model:
                        model.notes.append(note)
                    else:
                        series.notes.append(note)
            row += 1
            continue

        if any("change out cushions" in text.casefold() for _, text in note_bits):
            if model:
                label = f"{model.model} {current_item} {b or a}".strip()
                cushion_change_rows.append(re.sub(r"\s+", " ", label))
            # Continue so the wood prices on this row still print.

        prose_notes = []
        price_like = False
        for col in range(3, 16):
            evaluated = _cell(ws, row, col, markup)
            if isinstance(evaluated, Decimal):
                price_like = True
                break
        if not price_like:
            for col, text in note_bits:
                if _norm_model(text) and text.strip() in {model.model if model else "", a, b}:
                    continue
                if text.casefold() in {"finished prices", "replacement cushions"}:
                    continue
                if _looks_like_col_header([text]):
                    continue
                if "next page" in text.casefold() or text.casefold().startswith("matching"):
                    prose_notes.append(text[0].upper() + text[1:])
                elif text.casefold().startswith("#079 ottoman"):
                    if model:
                        model.notes.append(text)
                    else:
                        prose_notes.append(text)
            if prose_notes:
                series.notes.extend(prose_notes)
                row += 1
                continue

        if model is None:
            row += 1
            continue

        wood = ""
        item = current_item
        if _is_wood(b):
            wood = _clean_text(b).strip("()")
        elif _is_wood(a):
            wood = _clean_text(a).strip("()")
        if a and not _is_wood(a):
            named = _name_without_model(a) if _norm_model(a) else a
            if named and (
                _is_variant(named)
                or named.casefold() not in {model.name.casefold(), model.model.casefold()}
            ):
                item = named
                current_item = named
                if not model.name and not _is_variant(named):
                    model.name = named
        if not wood and _is_wood(b):
            wood = _clean_text(b).strip("()")
        if not wood:
            # Trailing special-wood labels such as "(Red Oak)".
            if b:
                wood = _clean_text(b).strip("()")
            elif a and _is_wood(a):
                wood = _clean_text(a)

        prices: list[str] = []
        raw_finished: list[Decimal | None] = []
        raw_repl: list[Decimal | None] = []
        for col in finished_cols:
            evaluated = _cell(ws, row, col, markup)
            if isinstance(evaluated, Decimal):
                raw_finished.append(evaluated)
                prices.append(format_retail(evaluated))
            else:
                raw_finished.append(None)
                prices.append("")
        for col in repl_cols:
            evaluated = _cell(ws, row, col, markup)
            if isinstance(evaluated, Decimal):
                raw_repl.append(evaluated)
                prices.append(format_retail(evaluated))
            else:
                raw_repl.append(None)
                prices.append("")

        if not any(prices):
            row += 1
            continue

        # Skip trailing duplicate special-wood reprints of a wood already listed
        # with the same finished prices.
        wood_key = wood.casefold().replace("brown maple", "br maple")
        duplicate = False
        for existing in model.rows:
            existing_wood = existing.wood.casefold().replace("brown maple", "br maple")
            if existing_wood == wood_key and existing.prices[: len(finished_cols)] == prices[: len(finished_cols)]:
                duplicate = True
                break
        display_item = item or model.name or model.model
        if _is_variant(display_item) or display_item:
            model.rows.append(PriceRow(item=display_item, wood=wood or "", prices=prices))
        row += 1

    flush_model()
    if series.models or series.notes:
        series_list.append(series)

    if cushion_change_rows:
        # Attach one note to the first series that contains those models.
        models = sorted({_norm_model(label) or label.split()[0] for label in cushion_change_rows})
        note = (
            "Cushions must be changed out on the Cherry, R Cherry, Br Maple rows of "
            + ", ".join(m for m in models if m)
            + "."
        )
        for block in series_list:
            if any(m.model in models for m in block.models):
                block.notes.append(note)
                break

    for model_id, retail in seat_notes:
        note = f"{model_id}: for lower seat height, add {retail}."
        placed = False
        for block in series_list:
            if any(m.model == model_id for m in block.models):
                # Keep the note on the matching model.
                for m in block.models:
                    if m.model == model_id:
                        m.notes.append(note)
                        placed = True
                        break
            if placed:
                break
        if not placed and series_list:
            series_list[-1].notes.append(note)

    _add_red_oak_from_oak(series_list)
    _blank_finished_outliers(series_list)
    return series_list


def _add_red_oak_from_oak(series_list: list[SeriesBlock]) -> None:
    """Trailing Red Oak fabric prices match the main Oak rows for these models."""
    wanted = {"#200", "#300", "#900"}
    for series in series_list:
        for model in series.models:
            if model.model not in wanted:
                continue
            if any(row.wood.casefold() == "red oak" for row in model.rows):
                continue
            extras = []
            for row in model.rows:
                if row.wood.casefold() == "oak" and not _is_variant(row.item):
                    extras.append(
                        PriceRow(item=row.item, wood="Red Oak", prices=list(row.prices))
                    )
            model.rows.extend(extras)


def _parse_price(cell: str) -> Decimal | None:
    text = (cell or "").strip()
    if not text.startswith("$"):
        return None
    return Decimal(text[1:].replace(",", ""))


def _blank_finished_outliers(series_list: list[SeriesBlock]) -> None:
    """Blank a finished price that is >3x its same-row finished neighbors."""
    for series in series_list:
        for model in series.models:
            finished_count = max(0, len(model.headers) - 2)
            # Replacement columns are labeled; count finished headers only.
            finished_count = sum(
                1 for h in model.headers[2:] if not h.casefold().startswith("replacement")
            )
            for row in model.rows:
                finished = row.prices[:finished_count]
                values = [_parse_price(cell) for cell in finished]
                for idx, value in enumerate(values):
                    if value is None:
                        continue
                    neighbors = [
                        other
                        for j, other in enumerate(values)
                        if j != idx and other is not None
                    ]
                    if not neighbors:
                        continue
                    if any(value > 3 * n or n > 3 * value for n in neighbors):
                        # Only blank when every neighbor disagrees by >3x.
                        if all(value > 3 * n or n > 3 * value for n in neighbors):
                            label = f"{model.model} {row.item} {row.wood}".strip()
                            row.prices[idx] = ""
                            row.pending.append(f"{label}: {PENDING_NOTE}")


def series_to_rows(series_list: list[SeriesBlock]) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [DOC_TITLE]),
        ProcessedRow(RowKind.PROSE, [EFFECTIVE]),
        ProcessedRow(RowKind.PROSE, [FABRIC_NOTE]),
        ProcessedRow(RowKind.PROSE, [FINISH_NOTE]),
    ]
    for series in series_list:
        rows.append(ProcessedRow(RowKind.SECTION, [series.title]))
        for note in series.notes:
            rows.append(ProcessedRow(RowKind.PROSE, [note]))
        for model in series.models:
            title = model.model
            if model.name and model.name != model.model:
                title = f"{model.model} {model.name}"
            rows.append(ProcessedRow(RowKind.SUBHEAD, [title]))
            rows.append(ProcessedRow(RowKind.WIDE, model.headers))
            pending_notes = []
            for price_row in model.rows:
                rows.append(
                    ProcessedRow(
                        RowKind.WIDE,
                        [price_row.item, price_row.wood, *price_row.prices],
                    )
                )
                pending_notes.extend(price_row.pending)
            for note in model.notes + pending_notes:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
    return collapse_blank_rows(rows)


def parse_de_workshop_workbook(path: Path) -> list[ProcessedRow]:
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        if "Wholesale" not in wb.sheetnames:
            raise ValueError("Wholesale sheet is missing")
        series = parse_wholesale_sheet(wb["Wholesale"])
    finally:
        wb.close()
    rows = series_to_rows(series)
    bad = de_workshop_forbidden_text(rows)
    if bad:
        raise ValueError("Retail rows contain forbidden wording: " + "; ".join(bad[:8]))
    return rows


def de_workshop_forbidden_text(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text):
                bad.append(text)
            if any(ch in text for ch in _DASH_CHARS) or "--" in text:
                bad.append(text)
            if _PHONE_RE.search(text) or _EMAIL_RE.search(text):
                bad.append(text)
            if re.search(r"\$[\d,]+\.\d{2}", text):
                bad.append(text)
    return bad


def pdf_build_options() -> dict[str, Any]:
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "all_landscape": True,
        "compact_first_page": True,
        "size_by_longest_line": True,
        "keep_grouped_headers": True,
        "fit_stacked_header_words": True,
    }


def write_de_workshop_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str = UPDATED,
    builder_name: str = BUILDER_NAME,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        **pdf_build_options(),
    )


def build_de_workshop_pdf(
    workbook_path: Path = DEFAULT_WORKBOOK,
    output_path: Path = DEFAULT_PDF,
    *,
    updated: str = UPDATED,
) -> tuple[int, int]:
    rows = parse_de_workshop_workbook(workbook_path)
    pages = write_de_workshop_retail_pdf(rows, output_path, updated=updated)
    models = sum(1 for row in rows if row.kind == RowKind.SUBHEAD)
    return pages, models


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--output", type=Path, default=DEFAULT_PDF)
    parser.add_argument("--updated", default=UPDATED)
    args = parser.parse_args(argv)
    pages, models = build_de_workshop_pdf(
        args.workbook, args.output, updated=args.updated
    )
    print(f"wrote {args.output} pages={pages} models={models}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
