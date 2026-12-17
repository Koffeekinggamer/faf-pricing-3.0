"""Archive batch 3 sheets → customer ProcessedRows.

A&J Woodworking, Creative Wood Design, Schwartz Creations, and Schwartz
Woodworking are already retail. Those prices pass through at 1.0×. Creative
Wood Design prints cents; each amount is rounded up to the next whole
dollar, and only the single-unit price is kept. Weavers Custom Finishing
is below comparable retail, so each printed dollar is multiplied by 2.7
and rounded up once. Percent add-ons stay percentages.

Floor sheets show finished prices only. Unfinished columns, unfinished-only
rows, and unfinished-only notes are dropped. Sources are read at import time
and are not committed.
"""

from __future__ import annotations

import re
import statistics
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_CEILING
from pathlib import Path

import pdfplumber

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.pricing_lib import retail_whole_dollar, transform_text_prices

BUILDERS: tuple[dict[str, str | float | bool], ...] = (
    {
        "key": "aj",
        "name": "A&J Woodworking",
        "title": "A&J Woodworking Retail Price List",
        "price_list_date": "2025-03-01",
        "multiplier": 1.0,
        "passthrough": True,
        "layout": "landscape",
    },
    {
        "key": "creative",
        "name": "Creative Wood Design",
        "title": "Creative Wood Design Retail Price List",
        "price_list_date": "2026-01-01",
        "multiplier": 1.0,
        "passthrough": True,
        "layout": "landscape",
    },
    {
        "key": "creations",
        "name": "Schwartz Creations",
        "title": "Schwartz Creations Retail Price List, Effective April 1, 2025",
        "price_list_date": "2025-04-01",
        "multiplier": 1.0,
        "passthrough": True,
        "layout": "landscape",
    },
    {
        "key": "schwartz_wood",
        "name": "Schwartz Woodworking",
        "title": "Schwartz Woodworking Retail Price List",
        "price_list_date": "2026-03-18",
        "multiplier": 1.0,
        "passthrough": True,
        "layout": "landscape",
    },
    {
        "key": "weavers",
        "name": "Weavers Custom Finishing",
        "title": "Weavers Custom Finishing Retail Price List",
        "price_list_date": "2026-04-06",
        "multiplier": 2.7,
        "passthrough": False,
        "layout": "landscape",
    },
)

_BUILDER_BY_KEY = {str(b["key"]): b for b in BUILDERS}

_FRACTIONS = {
    "½": "1/2",
    "¼": "1/4",
    "¾": "3/4",
    "⅛": "1/8",
    "⅜": "3/8",
    "⅝": "5/8",
    "⅞": "7/8",
    "⅓": "1/3",
    "⅔": "2/3",
}
_MONEY_RE = re.compile(r"^\$?\d{1,3}(?:,\d{3})*(?:\.\d{2})?$")
_FORBIDDEN_OUT_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|"
    r"approx\w*|passwords?|unfinished|suggested)\b"
    r"|net\s*30"
    r"|net\s*price"
    r"|call\s+for"
    r"|contact\s+us"
    r"|[\u2013\u2014]"
    r"|\$\d[\d,]*\.\d",
    re.I,
)
_CONTACT_OUT_RE = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bphone\b(?!\s+(?:holder|stand)s?\b)",
    re.I,
)
_HARD_DROP_RE = re.compile(
    r"(?:"
    r"\b(?:wholesale|dealers?|discontinued|passwords?|markups?|multipliers?|suggested)\b"
    r"|contact\s+us"
    r"|net\s*30"
    r"|net\s*price"
    r"|\bcall\s+for\b"
    r"|\bfax\b"
    r"|@"
    r"|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|cost-effective"
    r"|tax\s+exempt"
    r"|credit\s+application"
    r"|new\s+customers"
    r"|subject\s+to\s+change"
    r"|www\."
    r"|\bgoshen\b"
    r"|\bshipshewana\b"
    r"|\bfredericksburg\b"
    r"|apple\s+creek"
    r"|county\s+road"
    r"|\bCR\s*\d"
    r"|pricelist\s+password"
    r"|excel\s+pricelist"
    r")",
    re.I,
)
_TYPOS = {
    "hickroy": "Hickory",
    "featuers": "Features",
    "bard": "barn",
    "lamiante": "Laminate",
    "availabel": "available",
    "miniture": "Miniature",
    "farmhosue": "Farmhouse",
    "upholstry": "Upholstery",
    "softclose": "soft-close",
}


class CentsPriceError(ValueError):
    """A price still shows cents after rounding."""


@dataclass
class Tok:
    text: str
    x0: float
    x1: float
    top: float

    @property
    def mid(self) -> float:
        return (self.x0 + self.x1) / 2.0


@dataclass
class Stats:
    source_pages: int = 0
    price_rows: int = 0
    dropped_unfinished: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    sections: list[tuple[str, int]] = field(default_factory=list)

    def drop(self, label: str) -> None:
        text = " ".join(label.split())
        if text and text not in self.dropped_unfinished:
            self.dropped_unfinished.append(text)


def builder_by_key(key: str) -> dict:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown archive batch 3 builder {key!r} ({known})") from exc


def ceil_whole_dollars(amount: Decimal) -> int:
    """Next whole dollar at or above ``amount`` (Decimal ceiling)."""
    return int(amount.to_integral_value(rounding=ROUND_CEILING))


def format_dollars(amount: int) -> str:
    sign = "-" if amount < 0 else ""
    return f"{sign}${abs(amount):,}"


def money_amount(token: str) -> Decimal | None:
    text = (token or "").strip()
    if not text or not _MONEY_RE.match(text):
        return None
    if not (text.startswith("$") or "," in text or "." in text):
        return None
    body = text[1:] if text.startswith("$") else text
    if "." in body:
        whole, frac = body.split(".", 1)
        if len(frac) == 1:
            frac = frac + "0"
        if not frac.isdigit():
            return None
        return Decimal(f"{whole.replace(',', '')}.{frac}")
    digits = body.replace(",", "")
    if not digits.isdigit():
        return None
    return Decimal(digits)


def price_cell(amount: Decimal) -> str:
    if amount == 0:
        return ""
    return format_dollars(ceil_whole_dollars(amount))


def polish(text: str) -> str:
    """Customer wording: whole words, inch marks, no dashes or cents."""
    if not text:
        return ""
    t = str(text)
    t = (
        t.replace("\u2019", "'")
        .replace("\u2018", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2033", '"')
        .replace("\u2032", "'")
        .replace("\u00a0", " ")
        .replace("\u2022", " ")
        .replace("\u00b7", ", ")
        .replace("\u00d7", "x")
        .replace("*", " ")
    )
    for uni, ascii_frac in _FRACTIONS.items():
        t = re.sub(rf"(\d)\s*{uni}", rf"\1 {ascii_frac}", t)
        t = t.replace(uni, ascii_frac)
    t = re.sub(r"(\d)\s*[\u2013\u2014]\s*(\d)", r"\1 to \2", t)
    t = re.sub(r"[\u2013\u2014]", ", ", t)
    t = re.sub(r"(\d+(?:\s+\d/\d+)?)\s*\"", r"\1 in.", t)
    t = re.sub(r"(\d+(?:\s+\d/\d+)?)'{2}", r"\1 in.", t)
    t = re.sub(r"\bapprox(?:imate)?\.?", "", t, flags=re.I)
    t = re.sub(r"\bcost-effective\b", "", t, flags=re.I)
    t = re.sub(r"\bcosts?\b", "price", t, flags=re.I)
    t = re.sub(r"\bsoftclose\b", "soft-close", t, flags=re.I)

    def _typo(match: re.Match[str]) -> str:
        return _TYPOS.get(match.group(0).casefold(), match.group(0))

    t = re.sub(r"[A-Za-z]+", _typo, t)
    t = re.sub(r"(\d)\s+-\s+(\d)", r"\1 to \2", t)
    t = unicodedata.normalize("NFKD", t)
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    t = re.sub(r"\s+,", ",", t)
    t = re.sub(r",(?:\s*,)+", ", ", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+([;,])", r"\1", t)
    t = re.sub(r"\(\s*\)", "", t)
    return t.strip(" ,;/-")


def ceil_money_text(text: str) -> str:
    def repl(match: re.Match[str]) -> str:
        amount = money_amount(match.group(0))
        if amount is None:
            return match.group(0)
        return format_dollars(ceil_whole_dollars(amount))

    return re.sub(r"\$\d{1,3}(?:,\d{3})*(?:\.\d{2})?", repl, text)


def should_drop_text(text: str) -> bool:
    raw = " ".join((text or "").split())
    if not raw:
        return True
    if re.fullmatch(r"(?i)(?:page\s+)?\d{1,3}(?:\s+of\s+\d{1,3})?", raw):
        return True
    if _HARD_DROP_RE.search(raw):
        return True
    if re.search(r"\bunfinished\b", raw, re.I) and not re.search(r"\$\d", raw):
        return True
    return False


def _scrub_cells(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Drop call-for / fax sentences that a wrapped note left on a price row."""
    out: list[ProcessedRow] = []
    for pr in rows:
        cells: list[str] = []
        blank = True
        for cell in pr.cells:
            text = str(cell)
            text = re.sub(
                r"(?i)[^.|\n]*\b(?:call or fax|please call|contact us|\bfax\b)\b[^.|\n]*[.]?",
                "",
                text,
            )
            text = re.sub(r"\s{2,}", " ", text).strip(" ,;")
            if text:
                blank = False
            cells.append(text)
        if pr.kind == RowKind.WIDE and (blank or not cells[0]):
            continue
        if pr.kind != RowKind.WIDE and blank:
            continue
        out.append(ProcessedRow(pr.kind, cells))
    return out


def forbidden_hits(rows: list[ProcessedRow]) -> list[str]:
    hits: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_OUT_RE.search(text) or _CONTACT_OUT_RE.search(text):
                hits.append(text)
    return hits


def _words_to_lines(words: list[dict], ytol: float = 2.6) -> list[list[Tok]]:
    ordered = sorted(words, key=lambda w: (float(w["top"]), float(w["x0"])))
    lines: list[list[Tok]] = []
    for word in ordered:
        tok = Tok(str(word["text"]), float(word["x0"]), float(word["x1"]), float(word["top"]))
        if not lines or abs(tok.top - lines[-1][0].top) > ytol:
            lines.append([tok])
        else:
            lines[-1].append(tok)
    for line in lines:
        line.sort(key=lambda tok: tok.x0)
    return [_glue_money(line) for line in lines]


def _glue_money(line: list[Tok]) -> list[Tok]:
    out: list[Tok] = []
    index = 0
    while index < len(line):
        tok = line[index]
        if tok.text.startswith("$") and index + 1 < len(line):
            parts = [tok]
            nxt = index + 1
            while (
                nxt < len(line)
                and line[nxt].x0 - parts[-1].x1 <= 8
                and re.fullmatch(r"[\d.,]+", line[nxt].text)
            ):
                parts.append(line[nxt])
                nxt += 1
            if len(parts) > 1:
                out.append(
                    Tok(
                        "".join(part.text for part in parts),
                        parts[0].x0,
                        parts[-1].x1,
                        parts[0].top,
                    )
                )
                index = nxt
                continue
        out.append(tok)
        index += 1
    return out


def _glue_letters(line: list[Tok]) -> str:
    """Join letter-spaced fragments such as a features line drawn one glyph at a time."""
    if not line:
        return ""
    parts: list[str] = []
    buf = line[0].text
    end = line[0].x1
    for tok in line[1:]:
        gap = tok.x0 - end
        # Glue single glyphs onto a word. Do not glue a real word such as
        # "in" onto the previous word ("laminate" + "in").
        glue = (
            gap <= 3.2
            and tok.text.isalpha()
            and buf[-1:].isalpha()
            and (len(tok.text) == 1 or (len(buf) <= 2 and len(tok.text) <= 2))
        )
        if glue:
            buf += tok.text
        else:
            parts.append(buf)
            buf = tok.text
        end = tok.x1
    parts.append(buf)
    return polish(" ".join(parts))


def _pdf_lines(path: Path) -> list[tuple[int, list[list[Tok]]]]:
    pages: list[tuple[int, list[list[Tok]]]] = []
    with pdfplumber.open(path) as pdf:
        for index, page in enumerate(pdf.pages, start=1):
            pages.append((index, _words_to_lines(page.extract_words() or [])))
    return pages


def _line_text(line: list[Tok]) -> str:
    return " ".join(tok.text for tok in line)


def _cluster_centers(xs: list[float], gap: float = 18.0) -> list[float]:
    if not xs:
        return []
    ordered = sorted(xs)
    groups: list[list[float]] = [[ordered[0]]]
    for value in ordered[1:]:
        if value - groups[-1][-1] <= gap:
            groups[-1].append(value)
        else:
            groups.append([value])
    return [sum(group) / len(group) for group in groups]


def _nearest(x: float, centers: list[float]) -> int:
    return min(range(len(centers)), key=lambda i: abs(centers[i] - x))


def _title_heading(text: str) -> str:
    """Title-case ordinary words. SKUs stay as printed (``AJW1LWB``)."""
    parts: list[str] = []
    for word in polish(text).split():
        if any(ch.isdigit() for ch in word):
            parts.append(word)
        elif word.isupper() and len(word) > 3 and word not in {"QSWO"}:
            parts.append(word.capitalize())
        else:
            parts.append(word)
    return " ".join(parts)


def _header_label(text: str) -> str:
    cleaned = polish(text)
    bits: list[str] = []
    for word in cleaned.split():
        if word.isupper() and len(word) > 2 and word not in {"QSWO", "PSWO"}:
            bits.append(word.capitalize())
        else:
            bits.append(word)
    return " ".join(bits)


def _unique_headers(headers: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for index, header in enumerate(headers):
        label = (header or "").strip() or ("Item" if index == 0 else "Price")
        key = " ".join(label.split()).casefold()
        count = seen.get(key, 0) + 1
        seen[key] = count
        if count > 1 and index > 0:
            label = f"{label} {count}"
        out.append(label)
    return out


def _emit_table(
    rows: list[ProcessedRow],
    stats: Stats,
    section: str,
    headers: list[str],
    body: list[list[str]],
    notes: list[str] | None = None,
) -> None:
    body = [cells for cells in body if any(cell.strip() for cell in cells)]
    if not body and not notes:
        return
    if section:
        rows.append(ProcessedRow(RowKind.SECTION, [section]))
        stats.sections.append((section, len(body)))
    for note in notes or []:
        if note:
            rows.append(ProcessedRow(RowKind.PROSE, [note]))
    if not body:
        return
    width = max(len(headers), max(len(cells) for cells in body))
    headers = list(headers) + ["Price"] * (width - len(headers))
    headers = _unique_headers(headers[:width])
    padded = [cells + [""] * (width - len(cells)) for cells in body]
    rows.append(ProcessedRow(RowKind.WIDE, headers))
    for cells in padded:
        rows.append(ProcessedRow(RowKind.WIDE, cells))
        if any(str(cell).startswith("$") or str(cell).startswith("-$") for cell in cells[1:]):
            stats.price_rows += 1


def _safe_note(text: str) -> str:
    cleaned = ceil_money_text(polish(text))
    cleaned = re.sub(r"(?i)\s*see\s+pages?\s+\d+(?:\s*(?:to|-)\s*\d+)?", "", cleaned)
    cleaned = re.sub(r"(?i)\bpage\s+\d+\s+of\s+\d+\b", "", cleaned)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;")
    if not cleaned or should_drop_text(cleaned):
        return ""
    if re.search(r"\bunfinished\b", cleaned, re.I):
        return ""
    if _FORBIDDEN_OUT_RE.search(cleaned) or _CONTACT_OUT_RE.search(cleaned):
        return ""
    return cleaned


def _dedupe_prose(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    seen: set[str] = set()
    out: list[ProcessedRow] = []
    for pr in rows:
        if pr.kind == RowKind.PROSE:
            key = " ".join(str(pr.cells[0]).split()).casefold()
            # The same availability sentence can apply to more than one group.
            if ": available in " in key:
                out.append(pr)
                continue
            if not key or key in seen:
                continue
            seen.add(key)
        out.append(pr)
    return out


# ---------------------------------------------------------------------------
# A&J Woodworking
# ---------------------------------------------------------------------------

_AJ_WOODS = [
    "Oak\nBrown Maple",
    "Hard Maple\nHickory",
    "Cherry",
    "QSWO",
]


def _aj_is_wood_header(line: list[Tok]) -> bool:
    words = [tok.text for tok in line]
    if not words:
        return False
    hits = 0
    for word in words:
        if re.search(
            r"(?i)^(oak|maple|cherry|qswo|hickory|br\.?|h\.?|item|#|dimension|"
            r"unfinished|finished|price|with|category|stain|1)$",
            word.strip(" ."),
        ):
            hits += 1
    return hits >= max(1, len(words) - 1)


def _aj_finished_prices(line: list[Tok]) -> list[Decimal]:
    amounts = [
        (tok.x0, money_amount(tok.text))
        for tok in line
        if tok.x0 > 385 and money_amount(tok.text) is not None
    ]
    amounts.sort(key=lambda pair: pair[0])
    if len(amounts) != 4:
        return []
    return [amount for _x, amount in amounts if amount is not None]


def _aj_is_title(line: list[Tok]) -> bool:
    if not line or min(tok.x0 for tok in line) < 160:
        return False
    if any(money_amount(tok.text) is not None for tok in line):
        return False
    text = _line_text(line)
    if re.search(r"(?i)standard\s+features|unfinished|finished price|a j woodworking", text):
        return False
    if _aj_is_wood_header(line):
        return False
    if re.fullmatch(r"(?i)20\d\d", text.strip()):
        return False
    return len(line) >= 2 or bool(re.search(r"AJW", text))


_AJ_INTRO = [
    "Finished prices use a category 1 stain. Dimensions are width x depth x height.",
    "Heartland premium or Crypton fabric, add $15 per cushion. Ultra leather, add $25 per cushion.",
    "A loose cushion sits on the lid and is removable. An upholstery seat is fabric pressed and stapled to the lid.",
    "Paint adds 75% to the finished price.",
    "Walnut is 75% above oak. Elm is the same price as cherry. Rustic cherry and rustic hickory are the same price as oak. Rustic QSWO is the same price as cherry. Rough sawn brown maple is the same price as hard maple.",
    "Manufacturing defects are covered for 1 year.",
]


def _parse_aj(path: Path, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = [
        ProcessedRow(RowKind.PROSE, [note]) for note in _AJ_INTRO
    ]
    stats.drop("Cover address, phones, and email")
    stats.drop("Table of contents")
    stats.drop("Trucking and purchase-order hardware note")
    for _index, lines in _pdf_lines(path):
        blob = "\n".join(_line_text(line) for line in lines)
        if "UNFINISHED" not in blob.upper():
            continue
        category = ""
        index = 0
        while index < len(lines):
            line = lines[index]
            text = _line_text(line)
            if re.search(r"(?i)^a j woodworking|^20\d\d$", text.strip()):
                index += 1
                continue
            if (
                not any(money_amount(tok.text) is not None for tok in line)
                and len(line) <= 3
                and line
                and line[0].x0 > 140
                and "AJW" not in text
                and not _aj_is_wood_header(line)
                and not re.search(r"(?i)standard|unfinished|finished", text)
            ):
                category = _title_heading(text)
                index += 1
                continue
            if not any(tok.text.upper() == "UNFINISHED" for tok in line):
                index += 1
                continue
            title = ""
            features: list[str] = []
            cursor = index - 1
            while cursor >= 0:
                previous = lines[cursor]
                prev_text = _line_text(previous)
                if any(tok.text.upper() == "UNFINISHED" for tok in previous):
                    break
                if _aj_is_title(previous):
                    title = polish(prev_text)
                    break
                if re.search(r"(?i)standard|feature|hardware|basket|drawer|cushion|seat", prev_text):
                    note = _safe_note(prev_text)
                    if note:
                        features.append(note)
                cursor -= 1
            features.reverse()
            data: list[list[str]] = []
            extras: list[str] = []
            index += 1
            while index < len(lines):
                current = lines[index]
                if _aj_is_title(current):
                    break
                if any(tok.text.upper() == "UNFINISHED" for tok in current):
                    break
                prices = _aj_finished_prices(current)
                if prices:
                    left = [tok.text for tok in current if tok.x0 < 145]
                    size = [tok.text for tok in current if 145 <= tok.x0 < 230]
                    label = polish(" ".join(left))
                    dim = polish(" ".join(size))
                    if not label:
                        label = dim
                        dim = ""
                    if label:
                        data.append([label, dim, *[price_cell(amount) for amount in prices]])
                else:
                    raw = _line_text(current)
                    if re.search(r"\bunfinished\b", raw, re.I):
                        stats.drop(_line_text(current))
                    else:
                        note = _safe_note(raw)
                        if note and not _aj_is_wood_header(current):
                            extras.append(note)
                index += 1
            section = title or category or "Furniture"
            if category and title and not section.lower().startswith(category.lower()):
                section = f"{category}, {title}" if title else category
            _emit_table(
                rows,
                stats,
                _title_heading(section),
                ["Item", "Size", *_AJ_WOODS],
                data,
                features,
            )
            for extra in extras:
                rows.append(ProcessedRow(RowKind.PROSE, [extra]))
            continue
        # loop continues via index
    return rows


# ---------------------------------------------------------------------------
# Creative Wood Design
# ---------------------------------------------------------------------------

_CREATIVE_SKIP_HEADER = re.compile(
    r"(?i)^(item|#|for|deduct|unfinished|price|or|regular|and|the|a)$"
)
# Dealer fixtures, not floor goods. Quilt racks and coat racks are products.
_DEALER_DISPLAY_RE = re.compile(
    r"(?i)\bdisplay(?:\s+kits?)?\b|\bdisplay\s+racks?\b|\bdrying\s+racks?\b|\bstocking[-\s]?only\b"
)
# Quantity breaks (12+, 24+, 120+, case). The 1+ column is the single-unit price.
_VOLUME_TIER_RE = re.compile(r"(?i)\bper\s+case\b|\bcases?\b|(?<!\d)(?:12|24|120)\s*\+")


def _creative_value_tokens(line: list[Tok]) -> list[Tok]:
    values: list[Tok] = []
    index = 0
    while index < len(line):
        tok = line[index]
        amount = money_amount(tok.text)
        if amount is not None and tok.x0 > 200:
            values.append(tok)
            index += 1
            continue
        if re.fullmatch(r"(?i)n/?a", tok.text) and tok.x0 > 200:
            values.append(tok)
            index += 1
            continue
        if tok.text == "*" and tok.x0 > 200:
            start = index
            while index < len(line) and line[index].text == "*":
                index += 1
            group = line[start:index]
            values.append(Tok("*", group[0].x0, group[-1].x1, group[0].top))
            continue
        index += 1
    return values


def _creative_is_data(line: list[Tok]) -> bool:
    return bool(_creative_value_tokens(line))


def _parse_creative(path: Path, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    for index, lines in _pdf_lines(path):
        blob = "\n".join(_line_text(line) for line in lines)
        if re.search(r"OTHER SPECIES PRICING|Net 30", blob, re.I):
            _creative_policy(rows, stats, blob)
            continue
        pending_disc = False
        pending_header: list[list[Tok]] = []
        section: dict | None = None
        sections: list[dict] = []

        def start(disc: bool, title_line: list[Tok]) -> None:
            nonlocal section, pending_header
            title_bits = [
                tok.text
                for tok in title_line
                if tok.text.lower() not in {"item", "#"} and tok.x0 < 270
            ]
            section = {
                "title": _title_heading(" ".join(title_bits)) or "Items",
                "header": [*pending_header, title_line],
                "data": [],
                "notes": [],
                "disc": disc,
            }
            sections.append(section)
            pending_header = []

        def looks_like_header(line: list[Tok]) -> bool:
            if _creative_is_data(line):
                return False
            text = _line_text(line)
            if re.search(r"(?i)case|per case|\d\s*\+", text):
                return True
            right = [tok for tok in line if tok.x0 > 250]
            return len(right) >= 2 and len(right) >= len(line) - 1

        for line in lines:
            text = _line_text(line)
            if re.search(r"(?i)subject to change|creative wood|2026 retail price list", text):
                continue
            if re.fullmatch(r"\d{1,2}", text.strip()):
                continue
            if re.search(r"\bDISCONTINUED\b", text, re.I):
                pending_disc = True
                continue
            if re.match(r"(?i)item\s*#", text):
                start(pending_disc, line)
                pending_disc = False
                continue
            if section is None:
                note = _safe_note(text)
                if note:
                    rows.append(ProcessedRow(RowKind.PROSE, [note]))
                continue
            if _creative_is_data(line):
                section["data"].append(line)
            elif section["data"] and looks_like_header(line):
                pending_header.append(line)
            elif section["data"]:
                section["notes"].append(text)
            else:
                section["header"].append(line)
        for block in sections:
            _creative_emit(rows, stats, block)
    return rows


def _creative_policy(rows: list[ProcessedRow], stats: Stats, blob: str) -> None:
    stats.drop("Net 30 terms, new-customer minimum, and unfinished stocking note")
    flat = polish(blob)
    flat = re.sub(r"(?i)add to (?:the )?oak price", " ", flat)
    parts = re.split(r"(\d+)\s*%", flat)
    body: list[list[str]] = []
    for index in range(0, len(parts) - 1, 2):
        names = re.sub(r"(?i)other species pricing|hickory elm cherry.*", " ", parts[index])
        names = re.sub(r"[^A-Za-z,&/ ]+", " ", names)
        species = [
            _header_label(piece)
            for piece in re.split(r",| and ", names)
            if piece.strip() and piece.strip().lower() not in {"add", "to", "oak", "price"}
        ]
        # The source lists several species before one shared percent.
        percent = f"{parts[index + 1]}%"
        for name in species:
            if len(name) < 3:
                continue
            if name.lower() in {"standard", "other", "species", "rustic"} and " " not in name:
                continue
            body.append([name, percent])
    # The splitter above can miss the first names. Parse the known sentence directly.
    sentence = ""
    for line in blob.splitlines():
        if re.search(r"Add to Oak Price|Rustic QSWO|Walnut", line, re.I):
            sentence += " " + line
    sentence = polish(sentence)
    parsed: list[list[str]] = []
    chunks = re.split(r"(\d+)\s*%", sentence)
    for index in range(0, len(chunks) - 1, 2):
        raw_names = chunks[index]
        raw_names = re.sub(r"(?i).*add to oak price", " ", raw_names)
        raw_names = re.sub(r"(?i)other species pricing", " ", raw_names)
        bits = [bit.strip(" ,/-") for bit in re.split(r",|/| and ", raw_names)]
        for bit in bits:
            label = _header_label(bit)
            if len(label) < 3:
                continue
            if label.lower() in {"add", "to", "oak", "price", "standard", "other", "species"}:
                continue
            parsed.append([label, f"{chunks[index + 1]}%"])
    if parsed:
        _emit_table(
            rows,
            stats,
            "Other species, add to the oak price",
            ["Wood", "Add to oak"],
            parsed,
            [
                "Not every item is available in these species.",
                "N/A means that species is not available.",
                "Other species can take longer because they are not stocked.",
                "Painted price on most items, add 15% to the finished price.",
            ],
        )


def _creative_emit(rows: list[ProcessedRow], stats: Stats, block: dict) -> None:
    if block["disc"]:
        for line in block["data"]:
            stats.drop("discontinued " + polish(_line_text(line)[:80]))
        return
    value_xs: list[float] = []
    for line in block["data"]:
        for tok in _creative_value_tokens(line):
            value_xs.append(tok.x0)
    centers = _cluster_centers(value_xs, gap=22)
    if not centers:
        return
    unfinished: set[int] = set()
    header_words: list[Tok] = []
    for line in block["header"]:
        for tok in line:
            if tok.x0 > 220 and tok.text.lower() not in {"item", "#"}:
                header_words.append(tok)
    for tok in header_words:
        if re.search(r"(?i)unfinish|^deduct$", tok.text):
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) <= 34:
                unfinished.add(slot)
    keep = [i for i in range(len(centers)) if i not in unfinished]
    if not keep:
        stats.drop(block["title"] + " (unfinished column only)")
        return
    buckets: list[list[str]] = [[] for _ in centers]
    # Adjacent header words are one species ("BROWN" + "MAPLE"), assigned by
    # the phrase midpoint so a word sitting between two price columns is not
    # split onto the wrong wood.
    grouped: list[list[Tok]] = []
    for line in block["header"]:
        collapsed: list[Tok] = []
        buf: Tok | None = None
        for tok in line:
            if len(tok.text) == 1 and tok.text.isalpha() and buf is not None and tok.x0 - buf.x1 < 4:
                buf = Tok(buf.text + tok.text, buf.x0, tok.x1, buf.top)
                continue
            if buf is not None:
                collapsed.append(buf)
                buf = None
            if len(tok.text) == 1 and tok.text.isalpha():
                buf = tok
            else:
                collapsed.append(tok)
        if buf is not None:
            collapsed.append(buf)
        words = [
            tok
            for tok in collapsed
            if tok.x0 > 220 and tok.text.lower() not in {"item", "#"}
        ]
        for tok in words:
            if grouped and grouped[-1][-1].top == tok.top and tok.x0 - grouped[-1][-1].x1 < 14:
                grouped[-1].append(tok)
            else:
                grouped.append([tok])
    for group in grouped:
        text = " ".join(tok.text for tok in group).strip(" :")
        if not text or re.search(r"(?i)unfinish|deduct|^item$|^#$", text):
            continue
        if _CREATIVE_SKIP_HEADER.match(text):
            continue
        mid = (group[0].x0 + group[-1].x1) / 2
        slot = _nearest(mid, centers)
        if slot in unfinished or abs(mid - centers[slot]) > 48:
            continue
        if text not in buckets[slot]:
            buckets[slot].append(text)
    headers = []
    for slot in keep:
        label = _header_label(" ".join(buckets[slot]))
        label = re.sub(r"(?i)\b(item|regular)\b", "", label)
        label = re.sub(r"(?i)\bor\b", "", label)
        label = re.sub(r"(?i).*\b(?:quote|call|fax|pricing)\b", "", label)
        label = re.sub(r"\s{2,}", " ", label).strip(" ,.;")
        if re.fullmatch(r"(?i)price", label):
            label = ""
        headers.append(label or "Price")
    body: list[list[str]] = []
    for line in block["data"]:
        raw = _line_text(line)
        if re.search(r"\bunfinished\b", raw, re.I):
            stats.drop(polish(raw)[:90])
            continue
        values = [""] * len(centers)
        first_x = min((tok.x0 for tok in _creative_value_tokens(line)), default=400)
        item_bits = [tok.text for tok in line if tok.x0 < first_x - 8]
        extra_bits: list[str] = []
        for tok in line:
            if tok.x0 >= first_x - 8 and tok.text not in {"*"} and money_amount(tok.text) is None:
                if re.fullmatch(r"(?i)n/?a", tok.text):
                    continue
                slot = _nearest(tok.mid, centers)
                if slot in unfinished:
                    continue
                if abs(tok.mid - centers[slot]) > 40:
                    extra_bits.append(tok.text)
        for tok in _creative_value_tokens(line):
            slot = _nearest(tok.x0, centers)
            if abs(tok.x0 - centers[slot]) > 26:
                continue
            if tok.text == "*":
                values[slot] = values[slot] or ""
            elif re.fullmatch(r"(?i)n/?a", tok.text):
                values[slot] = "n/a"
            else:
                amount = money_amount(tok.text)
                if amount is not None:
                    values[slot] = price_cell(amount)
        item = polish(_VOLUME_TIER_RE.sub(" ", " ".join(item_bits + extra_bits)))
        kept_values = [values[i] for i in keep]
        if not item or not any(kept_values):
            continue
        if _DEALER_DISPLAY_RE.search(item):
            stats.drop(item[:110])
            continue
        body.append([item, *kept_values])
    notes = []
    for text in block["notes"]:
        if re.search(r"\bunfinished\b", text, re.I):
            stats.drop(polish(text)[:90])
            continue
        note = _safe_note(text)
        if note and not _VOLUME_TIER_RE.search(note):
            notes.append(note)
    if any(_VOLUME_TIER_RE.search(header) for header in headers):
        if _VOLUME_TIER_RE.search(headers[0]):
            stats.drop(block["title"] + " (volume pricing only)")
            return
        kept_body: list[list[str]] = []
        for row in body:
            if len(row) > 1 and row[1].strip():
                kept_body.append([row[0], row[1]])
            else:
                stats.drop((row[0] or block["title"])[:90] + " (volume price only)")
        headers = ["Price"]
        body = kept_body
    if not body:
        return
    _emit_table(rows, stats, block["title"], ["Item", *headers], body, notes)


# ---------------------------------------------------------------------------
# Schwartz Creations (finished section only)
# ---------------------------------------------------------------------------

_SC_WOODS = [
    "Oak",
    "Brown Maple\nRustic Hickory\nRustic Cherry",
    "Cherry\nHickory\nQSWO\nElm\nHard Maple",
    "Rustic QSWO\nSap Cherry",
]
_SC_CENTERS = [324.0, 392.0, 458.0, 522.0]
_AVAIL_START_RE = re.compile(r"(?i)^only avalible\b|^only available\b")
# "&" is not a word character, so it cannot sit in front of a word boundary.
_AVAIL_CONT_RE = re.compile(
    r"(?i)^(?:&\s*)?(?:and|hickory|brown|rustic|oak|maple|cherry|qswo|elm|walnut|rough)\b"
)


def _expand_wood_words(text: str) -> str:
    cleaned = polish(text)
    cleaned = re.sub(r"(?i)\bavalible\b", "available", cleaned)
    cleaned = re.sub(r"(?i)\brst\b", "Rustic", cleaned)
    cleaned = re.sub(r"(?i)\brus\b", "Rustic", cleaned)
    cleaned = re.sub(r"(?i)\bbr\b", "Brown", cleaned)
    return re.sub(r"\s{2,}", " ", cleaned).strip(" ,.;")


def _is_availability_phrase(text: str) -> bool:
    cleaned = _expand_wood_words(text)
    if not cleaned or re.search(r"\$\d", cleaned):
        return False
    if _AVAIL_START_RE.match(cleaned):
        return True
    if len(cleaned.split()) > 6:
        return False
    if re.search(r"(?i)\b(?:catalog|page #|wormy|sap|qswo)\b", cleaned):
        return False
    return bool(_AVAIL_CONT_RE.match(cleaned))


def _joins_pending_note(fragment: str, pending: str) -> bool:
    """A spilled wood list, not a repeated column header."""
    fragment = _expand_wood_words(fragment)
    if not pending or not fragment or _AVAIL_START_RE.match(fragment):
        return False
    if len(fragment.split()) > 6:
        return False
    if re.search(r"(?i)\b(?:catalog|wormy|qswo|elm)\b", fragment):
        return False
    if not _AVAIL_CONT_RE.match(fragment):
        return False
    if fragment.startswith("&"):
        return True
    if re.search(r"(?i)rustic$", pending.rstrip(" ,.&")):
        return True
    return len(fragment.split()) >= 2


def _availability_woods(phrase: str) -> str:
    phrase = _expand_wood_words(phrase)
    match = re.match(r"(?i)^only available in\s+(.+)$", phrase)
    woods = match.group(1) if match else phrase
    woods = woods.replace("&", " and ")
    woods = re.sub(r"\s{2,}", " ", woods).strip(" ,.")
    parts = [part.strip(" ,.") for part in re.split(r",|\band\b", woods) if part.strip(" ,.")]
    if len(parts) >= 2:
        woods = ", ".join(parts[:-1]) + " and " + parts[-1]
    return woods


def _limited_price_row(row: list[str]) -> bool:
    prices = [str(cell) for cell in row[2:]]
    return any(prices) and any(not cell for cell in prices)


def _finished_banner(text: str) -> str | None:
    """'WALL UNITS --FINISHED--' becomes 'Wall Units'. Bare markers are dropped."""
    raw = " ".join((text or "").split())
    if "--" not in raw or not re.search(r"(?i)finished", raw):
        return None
    cleaned = re.sub(r"(?i)-+\s*finished\s*-*", " ", raw)
    cleaned = cleaned.replace("--", " ")
    cleaned = re.sub(r"(?i)\bfinished\b", "", cleaned)
    cleaned = polish(cleaned)
    if not cleaned or re.fullmatch(r"(?i)prices?", cleaned):
        return ""
    if re.search(r"(?i)unfinished|suggested|password", cleaned):
        return ""
    return _title_heading(cleaned)


def _item_sku(item: str) -> str:
    match = re.match(r"^(SC[A-Z0-9-]*)", item.strip(), re.I)
    return match.group(1) if match else item.split()[0]


def _availability_subject(items: list[str], section: str) -> str:
    """Name the rows a note covers so two notes in one table do not contradict."""
    cleaned = [item.strip() for item in items if item.strip()]
    if not cleaned:
        return section or "These items"
    if all(re.search(r"(?i)corner", item) for item in cleaned):
        skus: list[str] = []
        for item in cleaned:
            sku = _item_sku(item)
            if sku not in skus:
                skus.append(sku)
        return "Corner units (" + ", ".join(skus) + ")"
    skus = []
    tails: list[str] = []
    for item in cleaned:
        sku = _item_sku(item)
        if sku not in skus:
            skus.append(sku)
        rest = re.sub(r"^SC[A-Z0-9-]*\s*", "", item, count=1, flags=re.I)
        rest = re.sub(r"\([^)]*\)", "", rest)
        tails.append(rest.strip())
    common: set[str] | None = None
    for tail in tails:
        words = set(tail.split())
        common = words if common is None else common & words
    shared = ""
    if tails and common:
        shared = " ".join(word for word in tails[0].split() if word in common)
        if shared.casefold() in {"table", "unit", "stand", "tv"}:
            shared = ""
    if len(skus) == 1:
        sku_text = skus[0]
    elif len(skus) == 2:
        sku_text = f"{skus[0]} and {skus[1]}"
    else:
        sku_text = ", ".join(skus[:-1]) + ", and " + skus[-1]
    return f"{sku_text} {shared}".strip()


def _availability_note(section: str, phrase: str, items: list[str] | None = None) -> str:
    """One sentence under the rows the source limits, in that sheet's wood order."""
    woods = _availability_woods(phrase)
    title = _availability_subject(items or [], section)
    return f"{title}: available in {woods} only."


_PRICE_CELL_RE = re.compile(r"^\$([\d,]+)$")


def find_row_price_outliers(table: list[list[str]]) -> list[tuple[int, int, int]]:
    """Prices more than 3x the median of the other woods on the row and the
    same column on the adjacent rows. A row with only one price is skipped.
    """

    def amounts(row: list[str]) -> list[tuple[int, int]]:
        found: list[tuple[int, int]] = []
        for index, cell in enumerate(row):
            match = _PRICE_CELL_RE.match((cell or "").strip())
            if match:
                found.append((index, int(match.group(1).replace(",", ""))))
        return found

    priced = [index for index, row in enumerate(table) if amounts(row)]
    hits: list[tuple[int, int, int]] = []
    for slot, row_index in enumerate(priced):
        values = amounts(table[row_index])
        if len(values) < 2:
            continue
        for col, value in values:
            neighbors = [other for other_col, other in values if other_col != col]
            for adj in (slot - 1, slot + 1):
                if not 0 <= adj < len(priced):
                    continue
                for other_col, other in amounts(table[priced[adj]]):
                    if other_col == col:
                        neighbors.append(other)
            if not neighbors:
                continue
            middle = statistics.median(neighbors)
            if middle > 0 and value > 3 * middle:
                hits.append((row_index, col, value))
    return hits


def _blank_price_outliers(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Blank a price the sheet prints that is more than 3x its wood neighbors."""
    out: list[ProcessedRow] = []
    index = 0
    while index < len(rows):
        current = rows[index]
        if current.kind != RowKind.WIDE or not current.cells:
            out.append(current)
            index += 1
            continue
        header = [str(cell) for cell in current.cells]
        if any(_PRICE_CELL_RE.match(cell.strip()) for cell in header):
            out.append(current)
            index += 1
            continue
        out.append(current)
        index += 1
        block: list[list[str]] = []
        while index < len(rows) and rows[index].kind == RowKind.WIDE:
            block.append([str(cell) for cell in rows[index].cells])
            index += 1
        table = [header, *block]
        notes: list[str] = []
        for row_index, col, _amount in find_row_price_outliers(table):
            data_index = row_index - 1
            if not 0 <= data_index < len(block) or col >= len(block[data_index]):
                continue
            woods = header[col].replace("\n", " or ") if col < len(header) else "this wood"
            woods = re.sub(r"\s{2,}", " ", woods).strip()
            item = block[data_index][0].strip()
            block[data_index][col] = ""
            note = f"{item} in {woods}: price pending vendor confirmation."
            if note not in notes:
                notes.append(note)
        for cells in block:
            out.append(ProcessedRow(RowKind.WIDE, cells))
        for note in notes:
            out.append(ProcessedRow(RowKind.PROSE, [note]))
    return out


def _parse_creations(path: Path, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    rows.append(
        ProcessedRow(
            RowKind.TITLE,
            ["Schwartz Creations Retail Price List, Effective April 1, 2025"],
        )
    )
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            ["Custom hardware is $5 for each piece."],
        )
    )
    stats.price_rows += 0
    started = False
    carried = ""
    for index, lines in _pdf_lines(path):
        blob = "\n".join(_line_text(line) for line in lines)
        if re.search(r"(?i)password|excel pricelist", blob):
            stats.drop("Cover password and dealer letter")
        if not started:
            # "UNFINISHED PRICES" contains the letters "FINISHED PRICES".
            if re.search(r"(?i)(?<!UN)FINISHED PRICES", blob):
                started = True
            else:
                continue
        if re.search(r"(?i)suggested", blob):
            stats.drop("Finished prices herein are suggested")
        carried = _creations_page(rows, stats, lines, carried)
    return rows


def _creations_page(
    rows: list[ProcessedRow],
    stats: Stats,
    lines: list[list[Tok]],
    carried: str,
) -> str:
    section = carried
    saw_heading = False
    body: list[list[str]] = []
    notes: list[str] = []
    pending = ""
    pending_top = -1000.0
    pending_items: list[str] = []
    covered_items: set[str] = set()

    def remember_item(item: str) -> None:
        cleaned = item.strip()
        if cleaned and cleaned not in pending_items:
            pending_items.append(cleaned)

    def attach_preceding_limited() -> None:
        extra: list[str] = []
        for prev in reversed(body[:-1]):
            if not _limited_price_row(prev):
                break
            name = str(prev[0]).strip()
            if not name or name in covered_items:
                break
            if name in pending_items or name in extra:
                continue
            extra.append(name)
        for name in reversed(extra):
            pending_items.insert(0, name)

    def commit() -> None:
        nonlocal pending, pending_items
        if not pending:
            pending_items = []
            return
        note = _availability_note(section, pending, pending_items)
        if note and note not in notes:
            notes.append(note)
        covered_items.update(item for item in pending_items if item)
        pending = ""
        pending_items = []

    def take_availability(fragment: str, top: float) -> None:
        nonlocal pending, pending_top
        fragment = _expand_wood_words(fragment)
        if not fragment:
            return
        close = abs(top - pending_top) <= 24
        if close and _joins_pending_note(fragment, pending):
            if fragment.startswith("&") or re.search(r"(?i)rustic$", pending.rstrip(" ,.&")):
                pending = polish(pending.rstrip(" ,") + " " + fragment)
            else:
                pending = polish(pending.rstrip(" ,") + ", " + fragment)
            pending_top = top
            return
        if not _AVAIL_START_RE.match(fragment):
            return
        commit()
        pending = fragment
        pending_top = top

    def flush() -> None:
        nonlocal body, notes
        commit()
        avail = [note for note in notes if ": available in " in note]
        other = [note for note in notes if note not in avail]
        # A page that continues a section does not repeat the heading.
        title = section if saw_heading else ""
        if body or other:
            _emit_table(
                rows,
                stats,
                title,
                ["Item", "Catalog page", *_SC_WOODS],
                body,
                other,
            )
        elif title and avail:
            rows.append(ProcessedRow(RowKind.SECTION, [title]))
        for note in avail:
            rows.append(ProcessedRow(RowKind.PROSE, [note]))
        body = []
        notes = []

    for line in lines:
        text = _line_text(line)
        if re.search(r"(?i)suggested|password|effective april|schwartz creations family", text):
            continue
        if re.fullmatch(r"(?i)finished prices|--\s*finished\s*--", polish(text)):
            continue
        monies = [tok for tok in line if money_amount(tok.text) is not None and tok.x0 > 250]
        if not monies:
            cleaned = polish(text)
            if not cleaned or should_drop_text(cleaned):
                continue
            if re.fullmatch(r"(?:19|20)\d{2}", cleaned):
                continue
            banner = _finished_banner(text)
            if banner is not None:
                flush()
                if banner:
                    rows.append(ProcessedRow(RowKind.SECTION, [banner]))
                continue
            top = line[0].top
            close = abs(top - pending_top) <= 24
            if _AVAIL_START_RE.match(cleaned) or (close and _joins_pending_note(cleaned, pending)):
                take_availability(cleaned, top)
                if pending and not pending_items and body and _limited_price_row(body[-1]):
                    remember_item(str(body[-1][0]))
                    attach_preceding_limited()
                continue
            if re.search(r"(?i)catalog|page #|brown maple|rustic|oak$", cleaned):
                continue
            if len(line) <= 6 and line[0].x0 < 160 and cleaned.upper() == text.strip().upper():
                flush()
                section = _title_heading(cleaned)
                saw_heading = True
                continue
            note = _safe_note(text)
            if note:
                notes.append(note)
            continue
        if len(monies) == 1 and not re.search(r"SC-", text):
            label_bits = [tok.text for tok in line if money_amount(tok.text) is None]
            label = polish(" ".join(label_bits))
            label = re.sub(r"(?i)\s*/?\s*ea\.?$", " each", label)
            label = re.sub(r"(?i)\s*/?\s*per\s+", " per ", label)
            amount = money_amount(monies[0].text)
            if label and amount is not None:
                flush()
                rows.append(ProcessedRow(RowKind.PROSE, [f"{label}: {price_cell(amount)}."]))
            continue
        cells = [""] * 4
        for tok in line:
            amount = money_amount(tok.text)
            if amount is None or tok.x0 <= 250:
                continue
            slot = _nearest(tok.x0, _SC_CENTERS)
            if abs(tok.x0 - _SC_CENTERS[slot]) <= 36:
                cells[slot] = price_cell(amount)
        page_no = ""
        name_bits: list[str] = []
        for tok in line:
            if tok.x0 > 250:
                break
            if re.fullmatch(r"\d{1,3}", tok.text) and tok.x0 < 85:
                page_no = tok.text
                continue
            name_bits.append(tok.text)
        extra = [
            tok.text
            for tok in line
            if tok.x0 > 280 and money_amount(tok.text) is None and not re.fullmatch(r"[\d$,.]+", tok.text)
        ]
        item = polish(" ".join(name_bits))
        aside = polish(" ".join(extra))
        top = line[0].top
        close = abs(top - pending_top) <= 24
        fresh_phrase = False
        if aside and (
            _AVAIL_START_RE.match(aside) or (close and _joins_pending_note(aside, pending))
        ):
            fresh_phrase = bool(_AVAIL_START_RE.match(aside)) and not (
                close and _joins_pending_note(aside, pending)
            )
            take_availability(aside, top)
            fresh_phrase = fresh_phrase and bool(pending) and not pending_items
        elif aside and not _is_availability_phrase(aside):
            item = polish(f"{item} {aside}")
        if not item or not any(cells):
            continue
        body.append([item, page_no, *cells])
        if pending and (fresh_phrase or _limited_price_row(body[-1])):
            remember_item(item)
            if fresh_phrase:
                attach_preceding_limited()
    flush()
    return section


# ---------------------------------------------------------------------------
# Schwartz Woodworking
# ---------------------------------------------------------------------------

_SW_CANON = [
    (300.0, "Brown Maple"),
    (343.0, "Oak\nRustic Hickory\nRustic Cherry\nSap Cherry"),
    (392.0, "Rustic QSWO\nRustic White Oak\nCherry"),
    (439.0, "Hard Maple\nQSWO\nRustic Walnut\nPS White Oak\nHickory"),
    (481.0, "Walnut"),
    (520.0, "Finishing charge"),
    (555.0, "Barnwood texture"),
]


def _sw_money(line: list[Tok]) -> list[Tok]:
    return [
        tok
        for tok in line
        if tok.x0 > 275 and money_amount(tok.text) is not None and (money_amount(tok.text) or 0) >= 10
    ]


def _parse_schwartz_wood(path: Path, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    for _index, lines in _pdf_lines(path):
        rows.extend(_sw_page(lines, stats))
    return rows


def _sw_page(lines: list[list[Tok]], stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    kept: list[list[Tok]] = []
    for line in lines:
        text = _line_text(line)
        if re.search(r"\bunfinished\b", text, re.I):
            stats.drop(polish(text)[:110])
            continue
        if re.search(r"(?i)^2026 finished prices$|page \d+ of \d+|effective march", text):
            continue
        if re.search(r"(?i)\btotal cost\b", text):
            rows.append(
                ProcessedRow(
                    RowKind.PROSE,
                    [
                        "Headboard only is 60% of the bed price. "
                        "Twin is the same price as full. California king is the same price as king."
                    ],
                )
            )
            continue
        if re.search(r"(?i)\bcost is\b", text):
            note = _safe_note(re.sub(r"(?i)\bcost is\b", "The charge is", text))
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            continue
        kept.append(line)
    if not kept:
        return rows
    blob = " ".join(_line_text(line) for line in kept[:30])
    standard = bool(re.search(r"Sap\s+Cherry|R\s+Hickory", blob))
    price_lines = [line for line in kept if _sw_money(line)]
    if not price_lines:
        for line in kept:
            note = _safe_note(_line_text(line))
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
        return rows
    first_top = min(line[0].top for line in price_lines)
    header_lines = [
        line
        for line in kept
        if line[0].top < first_top - 1 and any(tok.x0 > 270 for tok in line)
    ]
    centers = _cluster_centers([tok.x0 for line in price_lines for tok in _sw_money(line)], gap=20)
    # Drop a stray center that is really a description number.
    centers = [center for center in centers if center > 280]
    headers = _sw_headers(standard, centers, header_lines, blob)
    # "Included finishing charge" is already inside the species price. The
    # barnwood texture column is a real optional add and stays.
    keep_slots = [
        index
        for index, label in enumerate(headers)
        if not re.search(r"(?i)\bfinishing\b|\bcharge\b", label)
    ]
    if keep_slots and len(keep_slots) < len(headers):
        headers = [headers[index] for index in keep_slots]
    else:
        keep_slots = list(range(len(headers)))
    section = ""
    body: list[list[str]] = []
    notes: list[str] = []
    carried = ""
    style = ""
    fabric = bool(re.search(r"FABRIC BEDS", blob, re.I))
    in_options = False
    options: list[list[str]] = []

    def flush_body() -> None:
        nonlocal body, notes
        if body:
            _emit_table(rows, stats, section, ["Item", *headers], body)
        for note in notes:
            rows.append(ProcessedRow(RowKind.PROSE, [note]))
        body = []
        notes = []

    def flush_options() -> None:
        nonlocal options
        if options:
            _emit_table(rows, stats, "Options", ["Item", "Add"], options)
        options = []

    for line in kept:
        if line[0].top < first_top - 1 and not _sw_money(line):
            text = _line_text(line)
            if re.search(r"(?i)^fabric beds\b", text):
                section = "Fabric Beds"
                continue
            if re.search(r"(?i)\bw\s*x\s*d\s*x\s*h\b|included|finishing|charge|maple|oak|cherry|walnut|hickory|qswo|texture", text):
                continue
            note = _safe_note(text)
            if note and note not in notes:
                notes.append(note)
            continue
        text = _line_text(line)
        if re.search(r"(?i)^options\b|order code", text) and not _sw_money(line):
            flush_body()
            in_options = True
            continue
        monies = _sw_money(line)
        if in_options:
            if not monies:
                note = _safe_note(text)
                if note and options:
                    options[-1][0] = polish(options[-1][0] + " " + note)
                elif note:
                    notes.append(note)
                continue
            amount = money_amount(monies[-1].text)
            label = polish(" ".join(tok.text for tok in line if tok.x0 < monies[-1].x0 - 6))
            label = re.sub(r"\s*--\s*", ", ", label)
            if label and amount is not None:
                options.append([label, price_cell(amount)])
            continue
        if not monies:
            cleaned = polish(text)
            if not cleaned:
                continue
            if fabric and re.fullmatch(r"[A-Za-z][A-Za-z' ]{1,22}", cleaned) and line[0].x0 < 90:
                if body and style:
                    body[-1][0] = re.sub(rf"(?i)^{re.escape(style)}\s+", "", body[-1][0])
                if body:
                    body[-1][0] = polish(f"{cleaned} {body[-1][0]}")
                style = cleaned
                continue
            if re.search(r"(?i)standard with full access|add \$", cleaned):
                note = _safe_note(cleaned)
                if note:
                    notes.append(note)
                continue
            if len(line) <= 8 and line[0].x0 < 140:
                flush_body()
                section = _title_heading(cleaned)
                carried = ""
                style = ""
                continue
            note = _safe_note(cleaned)
            if note:
                notes.append(note)
            continue
        if fabric and re.search(
            r"(?i)underbed|add wings|standard fabrics|ultra leather|storage rails",
            text,
        ):
            note = _safe_note(text)
            if note:
                notes.append(note)
            continue
        first = monies[0]
        item_tokens = [tok for tok in line if tok.x0 < first.x0 - 8 and money_amount(tok.text) is None]
        between = [
            tok.text
            for tok in line
            if tok.x0 > first.x0 and money_amount(tok.text) is None and tok.x0 < monies[-1].x0
        ]
        left = [tok for tok in item_tokens if tok.x0 < 185]
        right = [tok for tok in item_tokens if tok.x0 >= 185]
        left_text = polish(" ".join(tok.text for tok in left))
        right_text = polish(" ".join(tok.text for tok in right))
        if re.match(r"(?i)(subtract|total|standard|additional|note)\b", left_text):
            carried = ""
            item = polish(" ".join(tok.text for tok in item_tokens))
        elif left_text and right_text and not re.match(r"[A-Z]{1,6}\d", left[0].text):
            carried = left_text
            item = polish(f"{left_text} {right_text}")
        elif not left_text and carried:
            item = polish(f"{carried} {right_text or polish(' '.join(tok.text for tok in item_tokens))}")
        else:
            item = polish(" ".join(tok.text for tok in item_tokens))
            carried = ""
        if between:
            item = polish(item + " " + " ".join(between))
        if fabric and style and not item.lower().startswith(style.lower()):
            item = polish(f"{style} {item}")
        values = [""] * len(centers)
        for tok in monies:
            amount = money_amount(tok.text)
            if amount is None:
                continue
            slot = _nearest(tok.x0, centers)
            if abs(tok.x0 - centers[slot]) <= 22:
                values[slot] = price_cell(amount)
        values = [values[index] for index in keep_slots]
        if item and any(values):
            body.append([item, *values])
    flush_body()
    flush_options()
    return rows


def _sw_headers(standard: bool, centers: list[float], header_lines: list[list[Tok]], blob: str) -> list[str]:
    if not centers:
        return []
    if standard:
        labels = []
        for center in centers:
            label = "Price"
            best = 99.0
            for canon_x, canon_label in _SW_CANON:
                dist = abs(center - canon_x)
                if dist < best and dist <= 18:
                    best = dist
                    label = canon_label
            labels.append(label)
        return labels
    if re.search(r"Headboard only", blob, re.I) and len(centers) == 2:
        return ["Bed", "Headboard only"]
    buckets: list[list[str]] = [[] for _ in centers]
    for line in header_lines:
        for tok in line:
            if tok.x0 < 250:
                continue
            if not re.search(
                r"(?i)oak|maple|cherry|hickory|walnut|qswo|alder|elm|knotty|brown|rustic|white|hard|sap|finishing|charge|texture|bed|headboard|paint",
                tok.text,
            ):
                continue
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) > 40:
                continue
            word = tok.text.strip(" ,")
            if word and word not in buckets[slot]:
                buckets[slot].append(word)
    labels = []
    for slot, words in enumerate(buckets):
        label = _header_label(" ".join(words))
        label = re.sub(r"(?i)\bincluded\b", "", label)
        label = re.sub(r"\s{2,}", " ", label).strip()
        if re.search(r"(?i)\bfinishing\b|\bcharge\b", label):
            label = "Finishing charge"
        if not label:
            label = "Price"
        labels.append(label)
    return labels


# ---------------------------------------------------------------------------
# Weavers Custom Finishing
# ---------------------------------------------------------------------------

_WEAVERS_FOUR = [
    "Oak\nRustic Oak",
    "Rustic Cherry\nRustic Hickory\nSap Cherry\nBrown Maple\nWormy Maple\nRustic Brown Maple",
    "Cherry\nHickory",
    "QSWO\nWhite Oak\nHard Maple\nElm\nRustic QSWO\nRustic White Oak",
]
_WEAVERS_THREE = [
    "Oak",
    "Wormy Maple\nRustic Cherry\nHickory\nRustic Hickory\nBrown Maple\nSap Cherry",
    "Cherry\nQSWO\nRustic QSWO\nWhite Oak\nRustic White Oak\nHard Maple\nElm",
]


def _weavers_prices(line: list[Tok]) -> list[Tok]:
    found: list[Tok] = []
    for tok in line:
        text = tok.text.replace(",", "")
        if "," in tok.text and re.fullmatch(r"\d{1,3}(?:,\d{3})+", tok.text) and tok.x0 > 250:
            found.append(tok)
            continue
        if re.fullmatch(r"(?i)n/?a", tok.text) and tok.x0 > 280:
            found.append(tok)
            continue
        if re.fullmatch(r"\d{3,5}", text) and tok.x0 >= 270 and int(text) >= 300:
            found.append(tok)
    if found:
        return found
    # Single-price showcase rows sit further left.
    ints = [
        tok
        for tok in line
        if re.fullmatch(r"\d{3,5}", tok.text.replace(",", "")) and tok.x0 >= 265 and int(tok.text.replace(",", "")) >= 300
    ]
    if ints:
        return [max(ints, key=lambda tok: tok.x0)]
    return []


def _weavers_title(line: list[Tok]) -> str:
    if _weavers_prices(line):
        return ""
    text = _glue_letters(line)
    if not text or line[0].x0 > 200:
        return ""
    if re.search(r"(?i)standard features|subject to change|price list -|apple creek|wholesale", text):
        return ""
    match = re.match(
        r"(?i)^(.{0,48}?\b(?:style|chairs|tables|benches|bedroom)\b)",
        text,
    )
    if match and len(match.group(1).split()) <= 6:
        return _title_heading(match.group(1))
    return ""


def _weavers_note(text: str) -> str:
    """Dollar add-ons follow the 2.7 floor. Percentages stay percentages."""
    multiplier = float(builder_by_key("weavers")["multiplier"])
    return _safe_note(transform_text_prices(polish(text), multiplier))


def _parse_weavers(path: Path, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    for _index, lines in _pdf_lines(path):
        if not lines:
            continue
        blob = " ".join(_line_text(line) for line in lines[:8])
        if re.search(r"\bwholesale\b", blob, re.I):
            stats.drop("Cover name Finishing & Wholesale, address, and unfinished deduct 10%")
        section = ""
        features: list[str] = []
        header_lines: list[list[Tok]] = []
        body: list[tuple[list[Tok], str, str]] = []
        trailing: list[str] = []
        started = False

        def flush() -> None:
            nonlocal section, features, header_lines, body, trailing, started
            if body:
                centers = _cluster_centers(
                    [tok.x0 for price_toks, _item, _size in body for tok in price_toks],
                    gap=16,
                )
                headers = _weavers_headers(centers, header_lines)
                table = []
                for price_toks, item, size in body:
                    prices = [""] * len(centers)
                    for tok in price_toks:
                        slot = _nearest(tok.x0, centers)
                        if centers and abs(tok.x0 - centers[slot]) <= 18:
                            if re.fullmatch(r"(?i)n/?a", tok.text):
                                prices[slot] = "n/a"
                            else:
                                number = int(tok.text.replace(",", ""))
                                prices[slot] = format_dollars(
                                    retail_whole_dollar(
                                        number,
                                        float(builder_by_key("weavers")["multiplier"]),
                                    )
                                )
                    if any(prices):
                        table.append([item, size, *prices])
                _emit_table(rows, stats, section, ["Item", "Size", *headers], table, features)
            elif features and section:
                rows.append(ProcessedRow(RowKind.SECTION, [section]))
                for feature in features:
                    rows.append(ProcessedRow(RowKind.PROSE, [feature]))
            for note in trailing:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            section = ""
            features = []
            header_lines = []
            body = []
            trailing = []
            started = False

        for line in lines:
            text = _line_text(line)
            if re.search(
                r"(?i)wholesale|unfinished|fredericksburg|apple creek|subject to change|"
                r"price list - effective|weavers custom|weaver",
                text,
            ):
                if re.search(r"\bunfinished\b|\bwholesale\b", text, re.I):
                    stats.drop(polish(text)[:100])
                continue
            title = _weavers_title(line)
            if title:
                flush()
                section = title
                continue
            prices = _weavers_prices(line)
            if prices:
                started = True
                first = prices[0].x0
                left = [tok for tok in line if tok.x0 < first - 8 and tok not in prices]
                code = []
                size = []
                name = []
                for tok in left:
                    if not code and re.match(r"^[A-Z0-9]", tok.text) and tok.x0 < 180 and len(code) < 4:
                        # Keep a short code, then the name, then the size.
                        if re.search(r"\d", tok.text) and len(code) < 3 and tok.x0 < 175:
                            code.append(tok.text)
                            continue
                    if re.search(r"\d", tok.text) or tok.text.lower() in {"x", "rd", "h"} or "½" in tok.text:
                        size.append(tok.text)
                    else:
                        name.append(tok.text)
                item = polish(" ".join(code + name))
                dim = _weavers_dim(" ".join(size))
                if not item:
                    item = dim
                    dim = ""
                body.append((prices, item, dim))
                continue
            cleaned = _glue_letters(line)
            if not cleaned:
                continue
            if not started and any(tok.x0 > 300 and len(tok.text) > 2 for tok in line):
                header_lines.append(line)
                continue
            note = _weavers_note(cleaned)
            if not note:
                continue
            if started:
                trailing.append(note)
            else:
                features.append(note)
        flush()
    return rows


def _weavers_dim(text: str) -> str:
    t = polish(text)
    t = re.sub(r"(\d/\d)H\b", r"\1 in. high", t)
    t = re.sub(r"(\d)\s*H\b", r"\1 in. high", t)
    t = re.sub(r"(\d)\s*W\b", r"\1 in. wide", t)
    t = re.sub(r"(\d)\s*L\b", r"\1 in. long", t)
    t = re.sub(r"(?i)(\d)\s*Rd\b", r"\1 in. round", t)
    return t


def _weavers_headers(centers: list[float], header_lines: list[list[Tok]]) -> list[str]:
    if not centers:
        return []
    if len(centers) == 1:
        return ["Price"]
    buckets: list[list[str]] = [[] for _ in centers]
    fragmented = False
    for line in header_lines:
        for tok in line:
            if tok.x0 < 290 or re.fullmatch(r"\d[\d,]*", tok.text):
                continue
            if len(tok.text) <= 2 and tok.text.lower() not in {"elm", "oak"}:
                fragmented = True
                continue
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) > 22:
                continue
            word = _header_label(tok.text)
            if word.lower() == "hickroy":
                word = "Hickory"
            if word.lower() == "br":
                word = "Brown"
            if word and word not in buckets[slot]:
                buckets[slot].append(word)
    labels = ["\n".join(bucket) if bucket else "" for bucket in buckets]
    if fragmented or any(not label for label in labels):
        canon = _WEAVERS_FOUR if len(centers) >= 4 else _WEAVERS_THREE
        if len(canon) == len(centers):
            return canon
    if len(centers) == 4 and all(labels):
        return labels
    if len(centers) == 3 and all(labels):
        return labels
    canon = _WEAVERS_FOUR if len(centers) >= 4 else _WEAVERS_THREE if len(centers) == 3 else []
    if len(canon) == len(centers):
        return canon
    return [label or "Price" for label in labels]


# ---------------------------------------------------------------------------
# Entry points
# ---------------------------------------------------------------------------

def detect_builder_key(path: Path) -> str:
    name = path.name.lower()
    if "aj_wood" in name or "a&j" in name or "a_j_wood" in name:
        return "aj"
    if "creative" in name:
        return "creative"
    if "schwartz_creation" in name or "creations" in name:
        return "creations"
    if "schwartz_wood" in name:
        return "schwartz_wood"
    if "weaver" in name:
        return "weavers"
    raise ValueError(f"Could not tell which archive-batch 3 builder this PDF is: {path}")


_NON_PRICE_COL_RE = re.compile(
    r"(?i)^(item|size|catalog page|wood|description|sku|code|page)$"
)
_PLAIN_PRICE_RE = re.compile(r"^(?:\$[\d,]+|n/a|\d+(?:\.\d+)?%)$", re.I)


def _pull_notes_from_price_cells(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """Move note sentences out of species and price cells, under that table."""
    out: list[ProcessedRow] = []
    index = 0
    section = ""
    while index < len(rows):
        current = rows[index]
        if current.kind == RowKind.SECTION and current.cells:
            section = str(current.cells[0])
        if current.kind != RowKind.WIDE or not current.cells:
            out.append(current)
            index += 1
            continue
        headers = [str(cell) for cell in current.cells]
        out.append(current)
        index += 1
        pulled_notes: list[str] = []
        while index < len(rows) and rows[index].kind == RowKind.WIDE:
            data = rows[index]
            index += 1
            cells = [str(cell) for cell in data.cells]
            pulled: list[str] = []
            rewritten: list[str] = []
            for col, cell in enumerate(cells):
                header = headers[col] if col < len(headers) else ""
                first = header.split("\n", 1)[0].strip()
                text = cell.strip()
                if (
                    text
                    and re.search(r"[A-Za-z]", text)
                    and not _NON_PRICE_COL_RE.match(first)
                    and not _PLAIN_PRICE_RE.match(text)
                    and not re.fullmatch(
                        r"[\d\s/xX.,]+(?:in\.|high|wide|long|round)?",
                        text,
                    )
                ):
                    pulled.append(text)
                    rewritten.append("")
                else:
                    rewritten.append(cell)
            out.append(ProcessedRow(RowKind.WIDE, rewritten))
            if not pulled:
                continue
            phrase = polish(" ".join(pulled))
            if not phrase:
                continue
            if _is_availability_phrase(phrase) or re.search(r"(?i)\bavailable\b", phrase):
                note = _availability_note(section, phrase)
            else:
                note = f"{section}: {phrase}." if section else phrase
            if note not in pulled_notes:
                pulled_notes.append(note)
        for note in pulled_notes:
            out.append(ProcessedRow(RowKind.PROSE, [note]))
    return out


def process_builder_pdf(path: Path, builder_key: str) -> tuple[list[ProcessedRow], dict]:
    spec = builder_by_key(builder_key)
    stats = Stats()
    with pdfplumber.open(path) as pdf:
        stats.source_pages = len(pdf.pages)
    if builder_key == "aj":
        rows = _parse_aj(path, stats)
    elif builder_key == "creative":
        rows = _parse_creative(path, stats)
    elif builder_key == "creations":
        rows = _parse_creations(path, stats)
    elif builder_key == "schwartz_wood":
        rows = _parse_schwartz_wood(path, stats)
    elif builder_key == "weavers":
        rows = _parse_weavers(path, stats)
    else:
        raise KeyError(builder_key)
    rows = _blank_price_outliers(_pull_notes_from_price_cells(rows))
    rows = _scrub_cells(_dedupe_prose(collapse_blank_rows(rows)))
    hits = forbidden_hits(rows)
    if hits:
        raise ValueError(f"{spec['name']} output still has customer-forbidden wording: {hits[:8]}")
    return rows, {
        "builder": spec["name"],
        "key": builder_key,
        "price_list_date": spec["price_list_date"],
        "multiplier": float(spec["multiplier"]),
        "passthrough": bool(spec["passthrough"]),
        "source_pages": stats.source_pages,
        "price_rows": stats.price_rows,
        "dropped_unfinished": stats.dropped_unfinished,
        "notes": stats.notes[:12],
        "sections": stats.sections[:40],
    }


def process_path(path: Path) -> tuple[list[ProcessedRow], dict]:
    return process_builder_pdf(path, detect_builder_key(path))


def pdf_build_kwargs(builder_name: str) -> dict:
    spec = next(b for b in BUILDERS if b["name"] == builder_name)
    return {
        "empty_table_cells_as_dash": False,
        "fresh_narrow_page": False,
        "trailing_spacer": False,
        "document_title": spec["title"],
        "invariant": True,
        "description_min_only": True,
        "fit_stacked_header_words": True,
        "size_by_longest_line": True,
        "keep_grouped_headers": True,
        "all_landscape": spec["layout"] == "landscape",
    }
