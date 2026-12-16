"""West Point Woodworking dealer price list → retail rows (finished × 2.7).

The source is a VizTech landscape PDF of dealer prices, same shape as the
other 2.7 builders. Retail is Decimal ceil(source price × 2.7), whole dollars,
applied once. Only finished wood columns are kept. Unfinished columns and
unfinished-only notes are omitted. Option and add-on charges use the same
retail rule. Ordering instructions, contact lines, and the change log are not.

Leaf codes such as 9-12" mean nine 12 in. leaves and stay hyphenated
("9-12 in. leaves"). A size written with inch marks on both numbers
(16"-20") is a range and is written "16 to 20 in."
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pdfplumber

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pricing_lib import retail_whole_dollar, transform_text_prices

BUILDER = "West Point Woodworking"
MULTIPLIER = 2.7
PRICE_LIST_DATE = "2026-04-01"
DOC_TITLE = "West Point Woodworking Retail Price List"

_WOOD_TOKENS = frozenset(
    {
        "OAK",
        "CHERRY",
        "QSWO",
        "BM",
        "HICK",
        "ELM",
        "SAP",
        "CH",
        "HICKORY",
        "PSWO",
        "CHER",
        "WAL",
        "ROUGH",
        "SAWN",
        "WORMY",
        "MAPLE",
        "R.",
        "R.PSWO",
        "HM,",
    }
)
_PHRASE_NAMES = {
    "OAK": "Oak",
    "CHERRY": "Cherry",
    "QSWO": "QSWO",
    "BM": "Brown Maple",
    "R. HICK": "Rustic Hickory",
    "HM, ELM": "Hard Maple\nElm",
    "SAP CH": "Sap Cherry",
    "HICKORY": "Hickory",
    "PSWO": "PSWO",
    "R. CHER": "Rustic Cherry",
    "R.PSWO": "Rustic PSWO",
    "R. WAL": "Rustic Walnut",
    "ROUGH SAWN": "Rough Sawn",
    "WORMY MAPLE": "Wormy Maple",
}
_LABEL_SKIP = frozenset(
    {
        "TABLE",
        "SIZE",
        "BENCH",
        "UNFINISHED",
        "FINISHED",
        "CAT.",
        "SELF-STORE",
        "BASE",
        "SPECS",
        "NOTES",
        "TOTAL",
        "OF",
    }
)
_CONTINUATION = frozenset(
    {"TOP", "LEAF", "LEAVES", "LEAVE", "S", "LF", "BF", "ONLY"}
)
_STARTER_RE = re.compile(r"^\d{1,2}-\d{1,2}\"?$")
_PRICE_RE = re.compile(r"^\d{3,5}$")
_DROP_NOTE_RE = re.compile(
    r"wholesale|dealers?|\bcosts?\b|mark-?ups?|multipliers?|net\s*30|"
    r"discontinued|approx|call\s+for|contact|"
    r"password|website|\bfax\b|\bphones?\b|e-?mail|shipshewana|"
    r"bold box|when using a computer|enter the price|"
    r"orders@|sales@|pricelist password|dealership|"
    r"please call|call or fax|\bplease\b|"
    r"must specify|if self[\s-]?store is not specified|"
    r"see pages?\s+\d|see pg\.?\s*\d|"
    r"internet policy|minimum advertised|"
    r"\busb\b|your website|ordering",
    re.I,
)
_FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|mark-?ups?|multipliers?|discontinued|"
    r"approx\w*)\b|net\s*30|call\s+for|contact\s+us|"
    r"[\w.+-]+@[\w.-]+\.\w+|"
    r"\b(?:phone|fax|e-?mail)\s*:|"
    r"\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b|"
    r"shipshewana",
    re.I,
)
_FRACTIONS = (
    ("\u00bc", "1/4"),
    ("\u00bd", "1/2"),
    ("\u00be", "3/4"),
    ("\u215b", "7/8"),
    ("\u215c", "3/8"),
    ("\u215d", "5/8"),
    ("\u215e", "7/8"),
)
_DASHES = (
    ("\u2014", ", "),
    ("\u2010", "-"),
    ("\u2011", "-"),
    ("\u2212", "-"),
)


@dataclass
class Word:
    text: str
    x0: float
    x1: float
    top: float
    size: float = 9.0


@dataclass
class WoodColumn:
    x0: float
    band: str
    lines: list[str] = field(default_factory=list)

    def header(self) -> str:
        prefix = "Unfinished" if self.band == "unfinished" else "Finished"
        body = [line for line in self.lines if line]
        return "\n".join([prefix, *body])


def pdf_build_options(builder_name: str | None = None) -> dict[str, Any]:
    del builder_name
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "document_title": DOC_TITLE,
        "invariant": True,
        "description_min_only": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "trailing_spacer": False,
        "percent_cells_are_values": True,
        "keep_grouped_headers": True,
    }


def clean_customer_text(text: str) -> str:
    """Fractions without dash characters, ranges as 'to', no em or en dashes."""
    if not text:
        return ""
    t = str(text).replace("\u00a0", " ")
    t = (
        t.replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2033", '"')
        .replace("\u02ba", '"')
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u2026", ". ")
        .replace("\u00b7", " ")
        .replace("\u2022", " ")
        .replace("\u220e", " ")
        .replace("\u00bb", " ")
    )
    for src, dst in _DASHES:
        t = t.replace(src, dst)
    t = re.sub(r"(\d)\s*\u2013\s*(\d)", r"\1 to \2", t)
    t = t.replace("\u2013", ", ")
    for src, dst in _FRACTIONS:
        t = t.replace(src, dst)
    t = re.sub(r"(\d)(1/4|1/2|3/4|3/8|5/8|7/8)\b", r"\1 \2", t)
    t = re.sub(r"\b(\d)\s*-\s*(1/4|1/2|3/4|3/8|5/8|7/8)\b", r"\1 \2", t)
    t = re.sub(
        r"(\d+(?:\s+\d/\d+)?)\s*\"\s*-\s*(\d+(?:\s+\d/\d+)?)\s*\"",
        r"\1 to \2 in.",
        t,
    )
    t = re.sub(r"\b(\d+)\s*-\s*(\d+)\s+leaves\b", r"\1 to \2 leaves", t, flags=re.I)
    t = re.sub(r'(\d+(?:\s+\d/\d+)?)\s*"', r"\1 in.", t)
    t = re.sub(r"\s*-\s*see\s+pg\.?\s*\d+", "", t, flags=re.I)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+([,.;])", r"\1", t)
    return t.strip(" \t-;,")


def format_dollars(amount: int) -> str:
    if amount < 0:
        return f"-${abs(amount):,}"
    return f"${amount:,}"


def format_retail(amount: int) -> str:
    """One retail step: ceil(source dollars × 2.7), whole dollars."""
    return format_dollars(retail_whole_dollar(amount, MULTIPLIER))


def _retail_prose(text: str) -> str:
    """Mark option dollars up once, and drop unfinished-only sentences."""
    if not text:
        return ""
    if re.search(r"unfinished", text, re.I):
        pieces = re.split(r"(?<=[.])\s+", text.strip())
        kept = [
            piece.strip()
            for piece in pieces
            if piece.strip() and not re.search(r"unfinished", piece, re.I)
        ]
        text = " ".join(kept).strip()
    if not text or re.search(r"unfinished", text, re.I):
        return ""
    if "$" in text:
        text = transform_text_prices(text, MULTIPLIER)
    return text


def format_config(raw_tokens: list[str]) -> str:
    parts = [clean_customer_text(t).upper() for t in raw_tokens if t.strip()]
    text = " ".join(parts)
    text = text.replace("LEAVE S", "LEAVES").replace("LEAVES S", "LEAVES")
    text = re.sub(r"\bBF\s+LF\b", "BUTTERFLY LEAF", text)
    text = re.sub(r"\bBF\b", "BUTTERFLY", text)
    match = re.match(r"^(\d{1,2})-(\d{1,2})(?:\s+IN\.)?\s*(.*)$", text.strip())
    if match:
        kind = match.group(3).strip()
        kind_map = {
            "LEAF": "leaf",
            "LEAVES": "leaves",
            "BUTTERFLY LEAF": "butterfly leaf",
            "BUTTERFLY": "butterfly leaf",
            "": "leaves",
        }
        label = kind_map.get(kind, kind.lower())
        return f"{match.group(1)}-{match.group(2)} in. {label}".strip()
    lowered = text.lower()
    if lowered in {"solid top", "solid top only"}:
        return "Solid top only" if "only" in lowered else "Solid top"
    if not text:
        return ""
    return clean_customer_text(" ".join(raw_tokens))


def format_size(raw: str) -> str:
    t = clean_customer_text(raw)
    if not t:
        return ""
    range_match = re.match(
        r"^(\d+(?:\s+\d/\d+)?)\s+to\s+(\d+(?:\s+\d/\d+)?)(?:\s+in\.)?$",
        t,
        re.I,
    )
    if range_match:
        return f"{range_match.group(1)} to {range_match.group(2)} in."
    dim = re.match(
        r"^(\d+(?:\s+\d/\d+)?)\s*[xX]\s*(\d+(?:\s+\d/\d+)?)(?:\s+in\.)?$",
        t,
    )
    if dim:
        return f"{dim.group(1)} x {dim.group(2)} in."
    one = re.match(r"^(\d+(?:\s+\d/\d+)?)(?:\s+in\.)?$", t)
    if one:
        return f"{one.group(1)} in."
    if not t.endswith("in."):
        return t
    return t


def format_measure(raw: str) -> str:
    t = clean_customer_text(raw)
    if not t:
        return ""
    t = re.sub(r"(\d+(?:\s+\d/\d+)?)\s+in\.\s*[xX]\s*(\d+)", r"\1 x \2", t)
    if re.search(r"\d", t) and "in." not in t and not re.search(r"[A-Za-z]", t):
        return f"{t} in."
    return t


def west_point_forbidden(rows: list[ProcessedRow]) -> list[str]:
    bad: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_RE.search(text) or re.search(r"unfinished", text, re.I):
                bad.append(text)
            if "\u2014" in text or "\u2013" in text:
                bad.append(text)
            if re.search(r"\$\d[\d,]*\.\d", text):
                bad.append(text)
            if re.search(r"\bcosts?\b", text, re.I):
                bad.append(text)
    return bad


def is_west_point_pdf(path: Path) -> bool:
    path = Path(path)
    if path.suffix.lower() != ".pdf" or not path.is_file():
        return False
    with pdfplumber.open(path) as pdf:
        if not pdf.pages:
            return False
        text = (pdf.pages[0].extract_text() or "") + "\n"
        if len(pdf.pages) > 1:
            text += pdf.pages[1].extract_text() or ""
    folded = text.casefold()
    return "west point" in folded and "price list" in folded


def load_pages(path: Path) -> list[list[Word]]:
    pages: list[list[Word]] = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            words = page.extract_words(extra_attrs=["size"]) or []
            pages.append(
                [
                    Word(
                        text=w["text"],
                        x0=float(w["x0"]),
                        x1=float(w["x1"]),
                        top=float(w["top"]),
                        size=float(w.get("size") or 9),
                    )
                    for w in words
                    if w.get("text")
                ]
            )
    return pages


def process_west_point_pdf(path: Path) -> tuple[list[ProcessedRow], dict[str, Any]]:
    pages = load_pages(Path(path))
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.TITLE, [DOC_TITLE]),
        ProcessedRow(RowKind.PROSE, ["Prices effective April 1, 2026."]),
    ]
    stats: dict[str, Any] = {
        "source_pages": len(pages),
        "products": 0,
        "priced_rows": 0,
        "unfinished_columns": 0,
        "finished_columns": 0,
        "warnings": [],
    }
    for page in pages:
        if _is_customizing_page(page):
            rows.extend(_customizing_rows())
            continue
        if _is_fabric_page(page):
            rows.extend(_fabric_rows())
            rows.extend(_wood_note_rows())
            continue
        if not _has_unfinished_header(page):
            continue
        parsed, notes = _parse_product_page(page)
        stats["warnings"].extend(notes)
        for block in parsed:
            rows.extend(_block_rows(block))
            stats["products"] += 1
            stats["priced_rows"] += len(block["items"])
            stats["unfinished_columns"] += block["unfinished"]
            stats["finished_columns"] += block["finished"]
    return rows, stats


def write_west_point_retail_pdf(
    rows: list[ProcessedRow],
    output_path: Path,
    *,
    updated: str,
    builder_name: str = BUILDER,
) -> int:
    from scripts.pdf_builder import build_retail_pdf_processed

    return build_retail_pdf_processed(
        rows,
        builder_name=builder_name,
        updated=updated,
        output_path=output_path,
        all_landscape=True,
        **pdf_build_options(builder_name),
    )


def _customizing_rows() -> list[ProcessedRow]:
    rules = [
        "There is a $75 minimum charge for a customization.",
        "Custom sizes are available in 2 in. increments from the standard size. Round tables are not available larger than the largest listed size.",
        "Solid top tables 96 in. or longer are made with the grain lengthwise.",
        "A bench length fitted between table legs has no upcharge. Use the price for the next larger size.",
        "Butterfly leaf table sizes and thickness cannot be customized.",
        "For a 1 1/4 in. top, add 30%. Butterfly leaves are not available on 1 1/4 in. tops.",
        "For a 1 1/2 in. top, add 60%. Butterfly leaves are not available on 1 1/2 in. tops.",
        "For an optional rough sawn wormy maple top with smooth brown maple skirts and base, add 10% to the brown maple price. Rough sawn wormy maple is the top only, and only with a Mission edge.",
        "Solid tops are grain side to side. For grain lengthwise on a solid top, add 12% (minimum $75). A 96 in. solid top is grain lengthwise.",
        "36 in. pub height is available only on tables that list it.",
        "Custom heights are available only on tables that have the 36 in. option. Add $75 plus the standard pub charge. Metal bases are not available in custom heights.",
        "Changing a top shape or edge is not a customization, except an Ogee edge adds $35 and a shape or edge that is not shown adds $75 per shape and per edge.",
        "A special wood request (tight or small knots, more or less sap, or more or less rustic character) adds 15%, subject to availability.",
        "Leaf locks are not standard. Add $12 per leaf. That add is not subject to the $75 minimum.",
        "Downsizing in 6 in. increments has no upcharge. Downsizing in 2 in. increments adds 15%.",
        "Larger sizes can affect stability.",
        # Leaf-only Oak/BM/Cherry/Hickory ($150) and QSWO/Hard Maple ($200) are
        # unfinished source prices. The sheet has no finished leaf-only price,
        # so those charges are omitted. The fit note does not depend on them.
        "Leaf fit and color are not guaranteed unless the table is returned and the whole top is resanded.",
    ]
    out = [ProcessedRow(RowKind.SECTION, ["Customizing"])]
    for rule in rules:
        cleaned = _retail_prose(rule)
        if cleaned:
            out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
    out.append(ProcessedRow(RowKind.SECTION, ["Upsizing"]))
    out.append(
        ProcessedRow(
            RowKind.PROSE,
            ["Wider and longer increases use the chart. Some steps are priced on request."],
        )
    )
    out.append(ProcessedRow(RowKind.WIDE, ["Increase", "Wider", "Longer"]))
    out.append(ProcessedRow(RowKind.WIDE, ["2 to 6 in.", "15%", "15%"]))
    out.append(ProcessedRow(RowKind.WIDE, ["8 to 12 in.", "priced on request", "20%"]))
    out.append(ProcessedRow(RowKind.WIDE, ["14 to 18 in.", "", "25%"]))
    out.append(ProcessedRow(RowKind.WIDE, ["20 to 24 in.", "", "priced on request"]))
    return out


def _fabric_rows() -> list[ProcessedRow]:
    headers = [
        "Size",
        "Standard fabric,\nfaux leather, COM",
        "Genuine and\nultra leather",
        "Revolution, Crypton,\noutdoor and premium",
    ]
    body = [
        ("12 1/2 x 48 in.", 227, 454, 284),
        ("12 1/2 x 60 in.", 322, 643, 403),
        ("12 1/2 x 72 in.", 360, 716, 451),
    ]
    out = [
        ProcessedRow(RowKind.SECTION, ["Fabric and leather bench tops"]),
        ProcessedRow(
            RowKind.PROSE,
            [
                _retail_prose(
                    "Add the upcharge to the solid top bench price. Not available with leaves. Solid top only."
                )
            ],
        ),
        ProcessedRow(RowKind.WIDE, headers),
    ]
    for size, *prices in body:
        out.append(
            ProcessedRow(RowKind.WIDE, [size, *[format_retail(p) for p in prices]])
        )
    out.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                "Available on Arts and Crafts, Berkley, Bridgeport, Broadway, Cambridge, Canterbury, Chesapeake, Cheyenne, Colby, Colebrook, Columbus, Denver, Galena, Hampton, Harvest, Heidi, Lexington, Logan, McCoy, Mission, Nashville, Newbury, Newark, Olde Century, Reno, Santa Fe, and Sheridan benches."
            ],
        )
    )
    out.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                "Not available on Durango Double, Durango Triple, El Paso, Laporte, Live Edge, Live Edge Rough Sawn, Livingston, or Mankato benches."
            ],
        )
    )
    out.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                _retail_prose(
                    "Example: a 12 1/2 x 48 in. Denver bench in brown maple with Revolution fabric is $905 plus a $284 upcharge, $1,189."
                )
            ],
        )
    )
    return out


def _wood_note_rows() -> list[ProcessedRow]:
    return [
        ProcessedRow(RowKind.SECTION, ["Wood species"]),
        ProcessedRow(
            RowKind.PROSE,
            ["Rustic Oak and Wormy Maple are the same price as Oak."],
        ),
        ProcessedRow(RowKind.PROSE, ["Rustic QSWO is the same price as QSWO."]),
        ProcessedRow(RowKind.PROSE, ["Walnut is 30% added to the QSWO price."]),
        ProcessedRow(
            RowKind.PROSE,
            [
                "QSWO is quarter sawn white oak. PSWO is plain sawn white oak. Rustic PSWO is rustic plain sawn white oak. BM on the source list is brown maple. Sap Ch is sap cherry. R. Cher is rustic cherry. R. Hick is rustic hickory. HM is hard maple."
            ],
        ),
        ProcessedRow(
            RowKind.PROSE,
            [
                "Live edge, live edge rough sawn, and Livingston tops on metal bases are priced on those tables."
            ],
        ),
        ProcessedRow(
            RowKind.PROSE,
            [
                _retail_prose(
                    "Two different species on one table are priced as the premium species. Skirts match the base. Rustic species have the top knots filled with black epoxy unless noted. Knots in skirts and bases are not filled. Unfilled top knots have no extra charge. Filling knots on the base adds $30."
                )
            ],
        ),
    ]


def _block_rows(block: dict[str, Any]) -> list[ProcessedRow]:
    out = [ProcessedRow(RowKind.SECTION, [block["title"]])]
    for note in block["notes"]:
        cleaned = _retail_prose(note)
        if cleaned:
            out.append(ProcessedRow(RowKind.PROSE, [cleaned]))
    out.append(ProcessedRow(RowKind.WIDE, block["headers"]))
    for item in block["items"]:
        out.append(ProcessedRow(RowKind.WIDE, item))
    return out


def _is_customizing_page(page: list[Word]) -> bool:
    text = " ".join(w.text for w in page if w.top < 80)
    return "CUSTOMIZING" in text.upper() and "CHART" in text.upper()


def _is_fabric_page(page: list[Word]) -> bool:
    folded = " ".join(w.text.upper() for w in page)
    return "FABRIC" in folded and "LEATHER" in folded and "HEARTLAND" in folded


def _has_unfinished_header(page: list[Word]) -> bool:
    return any(w.text == "UNFINISHED" and w.x0 < 220 and w.top < 140 for w in page)


def _parse_product_page(page: list[Word]) -> tuple[list[dict[str, Any]], list[str]]:
    warnings: list[str] = []
    body = [w for w in page if 30 < w.top < 560]
    titles = _title_lines(body)
    if not titles:
        return [], ["page had unfinished prices but no section title"]
    blocks: list[dict[str, Any]] = []
    for index, (top, title) in enumerate(titles):
        end = titles[index + 1][0] if index + 1 < len(titles) else 560
        # Notes for a table start a few points above its title, and the next
        # table's notes start a few points above the next title.
        chunk = [w for w in body if top - 8 <= w.top < end - 6]
        block = _parse_block(title, chunk)
        if block is None:
            warnings.append(f"no price rows for {title}")
            continue
        blocks.append(block)
    return blocks, warnings


def _title_lines(words: list[Word]) -> list[tuple[float, str]]:
    big = [
        w
        for w in words
        if w.size >= 16
        and w.top < 520
        and not (w.text.upper() in {"TABLE", "BENCH", "SIZE", "UNFINISHED", "FINISHED"} and w.x0 < 110)
    ]
    if not big:
        return []
    lines = _cluster_lines(big, 3)
    titles: list[tuple[float, str]] = []
    for line in lines:
        line = sorted(line, key=lambda w: w.x0)
        if line[0].x0 >= 360:
            continue
        text = clean_customer_text(" ".join(w.text for w in line)).replace("*", "").strip()
        folded = text.casefold()
        if not text or "cannot" in folded or "west point" in folded:
            continue
        if folded.startswith("2026"):
            continue
        titles.append((min(w.top for w in line), text))
    return titles


def _parse_block(title: str, words: list[Word]) -> dict[str, Any] | None:
    unfinished_x = _anchor_x(words, "UNFINISHED")
    finished_x = _anchor_x(words, "FINISHED")
    if finished_x is None:
        finished_x = _anchor_x(words, "CAT.")
    header_bottom = _first_price_top(words)
    if unfinished_x is None or header_bottom is None:
        return None
    wood_words = [
        w
        for w in words
        if w.top < header_bottom - 2 and w.x0 < 320 and _is_wood_token(w.text)
    ]
    columns = _wood_columns(wood_words, unfinished_x, finished_x)
    unfinished_cols = [col for col in columns if col.band == "unfinished"]
    columns = [col for col in columns if col.band == "finished"]
    if not columns:
        return None
    # Prices sit on the header's x. The midpoint keeps a finished price and
    # leaves the unfinished group on the other side of the cut.
    if unfinished_cols:
        min_price_x = (unfinished_cols[-1].x0 + columns[0].x0) / 2
    else:
        min_price_x = columns[0].x0 - 24
    price_lines = _price_lines(words)
    if not price_lines:
        return None
    groups = _row_groups(words, price_lines)
    # Extension charts put ordering instructions where a product page puts
    # self-store and base. Those columns are not part of the chart.
    chart = "price chart" in title.casefold()
    items: list[list[str]] = []
    for group in groups:
        for line_top, line_words in group["lines"]:
            prices = _prices_for_line(line_words, columns, min_price_x)
            if not any(prices):
                continue
            size = format_size(_join_size(line_words))
            if chart:
                row = [group["label"], size, *prices]
            else:
                store = _wrap(_clean_store(_join_band(line_words, 312, 430)))
                base = _repair_lexington_solid_base(
                    title,
                    group["label"],
                    size,
                    _format_base(_join_base(line_words)),
                )
                note = _retail_prose(_row_note(words, line_top))
                row = [group["label"], size, *prices, store, base]
                if note:
                    row.append(note)
            items.append(row)
    if not items:
        return None
    note_col = (not chart) and any(len(item) > len(columns) + 4 for item in items)
    headers = ["Item", "Size", *[col.header() for col in columns]]
    if not chart:
        headers.extend(["Self-store", "Base"])
    width = len(headers) + (1 if note_col else 0)
    if note_col:
        headers.append("Also")
    normalized: list[list[str]] = []
    for item in items:
        padded = item[:width] + [""] * (width - len(item))
        padded = padded[:width]
        if normalized and padded == normalized[-1]:
            continue
        normalized.append(padded)
    notes = _section_notes(words, title)
    if any(col.band == "finished" for col in columns) and _sheen(words):
        notes.insert(0, "Finished prices are category 1, 10 sheen.")
    elif any(col.band == "finished" for col in columns):
        notes.insert(0, "Finished prices are category 1.")
    return {
        "title": title,
        "headers": headers,
        "items": normalized,
        "notes": notes,
        "unfinished": sum(1 for col in columns if col.band == "unfinished"),
        "finished": sum(1 for col in columns if col.band == "finished"),
    }


def _is_wood_token(text: str) -> bool:
    token = text.upper()
    return token in _WOOD_TOKENS or token.rstrip(".") in {"R", "HM,"}


def _anchor_x(words: list[Word], label: str) -> float | None:
    hits = [w for w in words if w.text.upper() == label and w.x0 < 420]
    if not hits:
        return None
    return min(hits, key=lambda w: w.top).x0


def _sheen(words: list[Word]) -> bool:
    tokens = {w.text.upper() for w in words if w.top < 160 and w.x0 < 360}
    return "SHEEN" in tokens


def _first_price_top(words: list[Word]) -> float | None:
    tops = [w.top for w in words if _is_price_word(w)]
    return min(tops) if tops else None


def _is_price_word(word: Word) -> bool:
    if not _PRICE_RE.match(word.text):
        return False
    if not (115 <= word.x0 < 315):
        return False
    return int(word.text) >= 100


def _wood_columns(
    words: list[Word], unfinished_x: float, finished_x: float | None
) -> list[WoodColumn]:
    if not words:
        return []
    phrases: list[tuple[float, float, str]] = []
    for line in _cluster_lines(words, 2.5):
        ordered = sorted(line, key=lambda w: w.x0)
        buf = [ordered[0]]
        for word in ordered[1:]:
            # Column gaps are about 8pt. Words inside one species name sit closer.
            if word.x0 - buf[-1].x1 > 4.5:
                phrases.append(_phrase_of(buf))
                buf = [word]
            else:
                buf.append(word)
        phrases.append(_phrase_of(buf))
    phrases.sort(key=lambda item: item[0])
    clusters: list[list[tuple[float, float, str]]] = []
    for phrase in phrases:
        if clusters and abs(phrase[0] - clusters[-1][0][0]) <= 14:
            clusters[-1].append(phrase)
        else:
            clusters.append([phrase])
    columns: list[WoodColumn] = []
    for cluster in clusters:
        x0 = min(item[0] for item in cluster)
        ordered = sorted(cluster, key=lambda item: item[1])
        lines: list[str] = []
        for _x, _top, phrase in ordered:
            name = _PHRASE_NAMES.get(phrase, "")
            if not name:
                continue
            for part in name.split("\n"):
                if part and part not in lines:
                    lines.append(part)
        if lines:
            columns.append(WoodColumn(x0=x0, band="unfinished", lines=lines))
    columns.sort(key=lambda col: col.x0)
    # The sheet places unfinished woods on the left and finished woods on the right.
    if finished_x is not None and len(columns) >= 2:
        mid = len(columns) // 2
        for index, column in enumerate(columns):
            column.band = "unfinished" if index < mid else "finished"
    del unfinished_x
    return columns


def _phrase_of(words: list[Word]) -> tuple[float, float, str]:
    text = re.sub(r"\s+", " ", " ".join(w.text.upper() for w in words)).strip()
    return (words[0].x0, min(w.top for w in words), text)


def _price_lines(words: list[Word]) -> list[tuple[float, list[Word]]]:
    priced = [w for w in words if _is_price_word(w)]
    lines = _cluster_lines(priced, 2.5)
    out: list[tuple[float, list[Word]]] = []
    for line in lines:
        top = sum(w.top for w in line) / len(line)
        same = [w for w in words if abs(w.top - top) <= 3.0]
        out.append((top, same))
    out.sort(key=lambda item: item[0])
    return out


def _row_groups(
    words: list[Word], price_lines: list[tuple[float, list[Word]]]
) -> list[dict[str, Any]]:
    labels = [
        w
        for w in words
        if w.x0 < 74 and w.size < 14 and w.text.upper() not in _LABEL_SKIP and w.top < 545
    ]
    starters = [w for w in labels if _is_starter(w.text)]
    starters.sort(key=lambda w: w.top)
    if not starters:
        return [
            {
                "label": "Item",
                "lines": price_lines,
                "top": price_lines[0][0] if price_lines else 0,
                "end": 9999,
            }
        ]
    # A stacked label such as SOLID / TOP sits on the first rows of the group.
    # The next group starts at its own label, so the cut is one row above that label.
    margin = 12.0
    groups: list[dict[str, Any]] = []
    for index, starter in enumerate(starters):
        # The first label often sits on the second or third size, so keep
        # the price rows above it in that first group.
        start = 0.0 if index == 0 else starter.top - margin
        end = (
            starters[index + 1].top - margin
            if index + 1 < len(starters)
            else 9999
        )
        lines = [(top, line) for top, line in price_lines if start <= top < end]
        if not lines:
            continue
        label_end = starters[index + 1].top - 1 if index + 1 < len(starters) else 9999
        tokens = [
            w.text
            for w in sorted(labels, key=lambda w: (w.top, w.x0))
            if starter.top - 2 <= w.top < label_end
        ]
        label = format_config(tokens) or format_config([starter.text])
        groups.append({"label": label, "lines": lines, "top": start, "end": end})
    return groups


def _is_starter(text: str) -> bool:
    token = text.upper()
    if token in _CONTINUATION:
        return False
    if token == "SOLID":
        return True
    return bool(_STARTER_RE.match(token))


def _prices_for_line(
    line: list[Word], columns: list[WoodColumn], min_price_x: float
) -> list[str]:
    amounts = [""] * len(columns)
    best: list[tuple[int, float]] = [(-1, 99)] * len(columns)
    for word in line:
        if not _is_price_word(word) or word.x0 < min_price_x:
            continue
        nearest = min(range(len(columns)), key=lambda i: abs(word.x0 - columns[i].x0))
        distance = abs(word.x0 - columns[nearest].x0)
        if distance > 24:
            continue
        if best[nearest][0] < 0 or distance < best[nearest][1]:
            best[nearest] = (int(word.text), distance)
    for index, (amount, _distance) in enumerate(best):
        if amount >= 0:
            amounts[index] = format_retail(amount)
    return amounts


def _join_size(line: list[Word]) -> str:
    parts = [w.text for w in sorted(line, key=lambda w: w.x0) if 74 <= w.x0 < 116]
    return " ".join(parts)


def _join_band(line: list[Word], x0: float, x1: float) -> str:
    parts = [w.text for w in sorted(line, key=lambda w: w.x0) if x0 <= w.x0 < x1]
    return " ".join(parts)


def _join_base(line: list[Word]) -> str:
    """Base band is x 430-515, except the wrapped note word ``chart``.

    On Lexington Leg, ``chart`` from "see customizing chart" starts at
    x=509.6 on the 48 x 72 solid row, inside the base band and after ``59½``.
    Other note words in that gutter stay where they were so base text does
    not shift.
    """
    parts = [
        w.text
        for w in sorted(line, key=lambda w: w.x0)
        if 430 <= w.x0 < 515 and w.text.casefold() != "chart"
    ]
    return " ".join(parts)


def _clean_store(text: str) -> str:
    t = clean_customer_text(text)
    t = re.sub(r"-?\s*see\s+pg\.?(?:\s*\d+)?", "", t, flags=re.I)
    t = re.sub(r"\s{2,}", " ", t).strip(" -")
    if re.fullmatch(r"[Xx]+", t.replace(" ", "")):
        return ""
    return t


def _row_note(words: list[Word], top: float) -> str:
    parts = [
        w.text
        for w in sorted(words, key=lambda w: w.x0)
        if w.x0 >= 515 and abs(w.top - top) <= 4 and w.text not in {"•", "●"}
    ]
    if not parts:
        return ""
    if any(w.text in {"•", "●"} and w.x0 >= 500 and abs(w.top - top) <= 4 for w in words):
        return ""
    text = clean_customer_text(" ".join(parts))
    if not text or _DROP_NOTE_RE.search(text):
        return ""
    if not re.search(r"add\s+\$\s*\d+|pub height", text, re.I):
        return ""
    if len(text) > 60:
        return ""
    return text


_KEEP_NOTE_RE = re.compile(
    r"edge|slides?|levelers?|grain|available|add\s+\$|chair|skirt|standard|"
    r"height|knot|mission|waterfall|equalizer|drawer|shelf|pub|overhang|"
    r"swivel|rough sawn|dovetail|butterfly|not built|rail|top with|"
    r"base is|panel|finger pull|use the \d+|same price|length|"
    r"self-stor|bow end|waterfall|quickship|\blegs?\b|\$\s*\d+",
    re.I,
)


def _section_notes(words: list[Word], title: str) -> list[str]:
    if "price chart" in title.casefold():
        return _extension_notes(words)
    notes: list[str] = []
    seen: set[str] = set()
    for text in _bullet_notes(words):
        if not _keep_note(text, title):
            continue
        key = text.casefold()
        if key in seen:
            continue
        seen.add(key)
        notes.append(text)
    for note in _quickship_note(words):
        if note.casefold() not in seen:
            notes.append(note)
            seen.add(note.casefold())
    for note in _extension_notes(words):
        if note.casefold() not in seen:
            notes.append(note)
            seen.add(note.casefold())
    if any("84" in w.text and w.x0 >= 500 for w in words) and "customizing" in " ".join(
        w.text.casefold() for w in words if w.x0 >= 500
    ):
        rewritten = "For an 84 in. length, use the customizing chart."
        if rewritten.casefold() not in seen:
            notes.append(rewritten)
    return notes


def _bullet_notes(words: list[Word]) -> list[str]:
    """Join each right-column bullet with its wrapped continuation."""
    right = [w for w in words if w.x0 >= 490 and w.top < 545 and w.size < 16]
    notes: list[str] = []
    current: list[Word] = []

    def flush() -> None:
        nonlocal current
        if not current:
            return
        text = clean_customer_text(
            " ".join(w.text for w in current if w.text not in {"•", "●", "∎"})
        )
        text = re.sub(r"\b(?:to|with|and|or|the|of|for|in|a|on)\s*$", "", text).strip(" ,;")
        current = []
        if text:
            notes.append(text)

    for line in _cluster_lines(right, 1.2):
        ordered = sorted(line, key=lambda w: w.x0)
        starts = ordered[0].text in {"•", "●", "∎"} and ordered[0].x0 < 530
        if starts:
            flush()
            current = ordered
        elif current and ordered[0].x0 < 560:
            current.extend(ordered)
        else:
            flush()
    flush()
    return notes


def _keep_note(text: str, title: str) -> bool:
    if not text or len(text) < 12 or text.casefold() == title.casefold():
        return False
    if _DROP_NOTE_RE.search(text) or _FORBIDDEN_RE.search(text):
        return False
    if re.search(
        r"\bpage\s+\d|\bcomputer\b|\$ sign|display all|whichever|\bspecify\b|\bLF\b",
        text,
        re.I,
    ):
        return False
    if re.search(r"\b(?:to|with|and|or|the|of|for|in|a)\s*$", text, re.I):
        return False
    return bool(_KEEP_NOTE_RE.search(text))


def _quickship_note(words: list[Word]) -> list[str]:
    anchors = [w for w in words if w.text == "Quickship" and w.x0 >= 560 and w.top < 520]
    notes: list[str] = []
    for anchor in anchors:
        region = [
            w
            for w in words
            if anchor.top < w.top < anchor.top + 110 and w.x0 >= anchor.x0 - 6
        ]
        details: list[str] = []
        for line in _cluster_lines(region, 3):
            if min(w.x0 for w in line) > anchor.x0 + 18:
                continue
            texts = [
                w.text
                for w in sorted(line, key=lambda w: w.x0)
                if w.text not in {"•", "●", "Specs:"}
            ]
            text = clean_customer_text(" ".join(texts))
            if not text or _DROP_NOTE_RE.search(text):
                continue
            if re.search(r"specify|order|quickship", text, re.I):
                continue
            text = text.replace("S/S", "self-storing")
            sized = format_size(text)
            details.append(sized if sized != text else text)
        if details:
            notes.append("Quickship: " + "; ".join(details) + ".")
    return notes


def _repair_lexington_solid_base(title: str, label: str, size: str, base: str) -> str:
    """Put the missing inch mark back on one Lexington Leg base.

    The source prints that solid 48 x 72 base as 37½" 59½, with no quote
    on the second measure, so formatting stops at "37 1/2 in. 59 1/2".
    The 42 x 72 neighbor on the same table is "31 1/2 in. by 59 1/2 in."
    Other rows that share the dropped quote stay as they were.
    """
    if (
        title == "LEXINGTON LEG TABLE"
        and label == "Solid top"
        and size == "48 x 72 in."
        and base == "37 1/2 in. 59 1/2"
    ):
        return "37 1/2 in. by 59 1/2 in."
    return base


def _format_base(raw: str) -> str:
    t = clean_customer_text(raw)
    # A wrapped note word ("chart" from "see customizing chart") can sit in
    # the base band. Base cells are sizes, not chart captions.
    t = re.sub(r"(?i)\bchart\b", "", t)
    t = re.sub(r"\s{2,}", " ", t).strip(" ,;")
    if not t or re.fullmatch(r"(?:[Xx]\s*)+", t):
        return ""
    if re.fullmatch(r"\d[\d\s/]*in\.\s+\d[\d\s/]*in\.", t):
        t = re.sub(r"in\.\s+", "in. by ", t, count=1)
        return t
    if re.match(r"^[A-Za-z]+\s+\d", t):
        return re.sub(r"^([A-Za-z]+)\s+", r"\1 / ", t, count=1)
    return t


def _extension_notes(words: list[Word]) -> list[str]:
    blob = " ".join(w.text for w in words)
    folded = blob.casefold()
    notes: list[str] = []
    if "trestles" in folded and "leg" in folded:
        if "double" in folded:
            notes.append("For trestles, double pedestals, or leg tables.")
        else:
            notes.append("For trestles or leg tables.")
    if "gee" in folded and "edge" in folded and "100" in blob:
        notes.append("An Ogee edge on an extension table adds $100.")
    if "1/4" in clean_customer_text(blob) and "add 30%" in folded:
        notes.append("For a 1 1/4 in. top, add 30% to the leaf price.")
    if "cannot self-store" in folded or "self-store any" in folded:
        notes.append("Extension tables cannot self-store leaves.")
    if "drop legs" in folded:
        notes.append(
            "Trestle and double pedestal extension tables have drop legs on the ends for support. They fold up when they are not in use."
        )
    if "5-7" in blob or "5 to 7" in folded:
        notes.append("Leg tables with 5 to 7 leaves have 2 center legs.")
    if ("8-12" in blob or "8 to 12" in folded) and "center" in folded:
        notes.append("Leg tables with 8 to 12 leaves have 4 center legs.")
    if "gear slides" in folded:
        notes.append("Extension tables cannot have gear slides or ball bearing slides.")
    if "not available in pub" in folded:
        notes.append("Not available in pub height, a boat shape top, or a 42 x 60 in. oval top.")
    if "minimum width" in folded:
        notes.append("Minimum width is 42 in.")
    if "skirts" in folded and "unless" in folded:
        notes.append("Leaves have skirts unless otherwise shown.")
    if "1 lf" in folded and "same price" in folded:
        notes.append("1 leaf is the same price as 2 leaves, and 3 leaves are the same price as 4 leaves.")
    if "start with the 4" in folded or "4 leaf price" in folded or "4-12" in blob and "manually" in folded:
        notes.append("Extra leaves are priced from the 4 leaf row in this chart. Add that price to the table.")
    return notes


def _wrap(text: str, width: int = 18) -> str:
    text = text.strip()
    if not text:
        return ""
    lines: list[str] = []
    current = ""
    for word in text.split():
        trial = f"{current} {word}".strip()
        if current and len(trial) > width:
            lines.append(current)
            current = word
        else:
            current = trial
    if current:
        lines.append(current)
    return "\n".join(lines)


def _cluster_lines(words: list[Word], tolerance: float) -> list[list[Word]]:
    if not words:
        return []
    ordered = sorted(words, key=lambda w: (w.top, w.x0))
    lines: list[list[Word]] = [[ordered[0]]]
    for word in ordered[1:]:
        if abs(word.top - lines[-1][0].top) <= tolerance:
            lines[-1].append(word)
        else:
            lines.append([word])
    return lines
