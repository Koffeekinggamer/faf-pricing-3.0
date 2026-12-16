"""Archive batch 2 sheets → customer ProcessedRows.

Hickory Lane, Hobby Hill, Glenmont, and Pioneer are finished retail at 2.7×,
rounded up to the next whole dollar once. Gable Valley already prices at
retail, so those figures pass through at 1.0×.

Floor sheets show finished prices only. Unfinished columns, unfinished-only
tables, and unfinished-only notes are dropped. Pioneer prints an unfinished
price plus a "For Finished Products, Add" amount; the finished wholesale is
the sum, then 2.7× is applied once. Splendor is already finished.

Sources are read at import time and are not committed.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_UP
from pathlib import Path

import pdfplumber

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows
from scripts.pricing_lib import retail_whole_dollar, transform_text_prices

MULTIPLIER = 2.7

BUILDERS: tuple[dict[str, str | float | bool], ...] = (
    {
        "key": "gable",
        "name": "Gable Valley",
        "title": "Gable Valley Retail Price List",
        "price_list_date": "2026-01-21",
        "multiplier": 1.0,
        "passthrough": True,
        "layout": "portrait",
    },
    {
        "key": "glenmont",
        "name": "Glenmont Furniture Company",
        "title": "Glenmont Furniture Company Retail Price List",
        "price_list_date": "2026-01-01",
        "multiplier": MULTIPLIER,
        "passthrough": False,
        "layout": "landscape",
    },
    {
        "key": "hickory",
        "name": "Hickory Lane Woodworking",
        "title": "Hickory Lane Woodworking Retail Price List",
        "price_list_date": "2026-04-01",
        "multiplier": MULTIPLIER,
        "passthrough": False,
        "layout": "landscape",
    },
    {
        "key": "hobby",
        "name": "Hobby Hill Woodworking",
        "title": "Hobby Hill Woodworking Retail Price List",
        "price_list_date": "2026-04-01",
        "multiplier": MULTIPLIER,
        "passthrough": False,
        "layout": "portrait",
    },
    {
        "key": "pioneer",
        "name": "Pioneer Woodworking",
        "title": "Pioneer Woodworking Retail Price List",
        "price_list_date": "2025-04-01",
        "multiplier": MULTIPLIER,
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
    r"approx\w*|passwords?|unfinished)\b"
    r"|net\s*30"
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
    r"\b(?:wholesale|dealers?|discontinued|passwords?|markups?|multipliers?)\b"
    r"|contact\s+us"
    r"|net\s*30"
    r"|please\s+specify"
    r"|please\s+contact"
    r"|\bcall\s+for\b"
    r"|\bfax\b"
    r"|@"
    r"|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|township\s+road"
    r"|state\s+route"
    r"|\bsubject\s+to\s+change\b"
    r"|holmes\s+printing"
    r"|confidential"
    r"|last\s+updated"
    r"|upon\s+request"
    r"|finance\s+charge"
    r"|\bdeposit\b"
    r"|established\s+accounts"
    r"|new\s+customers"
    r"|your\s+cost"
    r"|percent\s+markup"
    r"|for\s+retail\s+pricing"
    r"|excel\s+file"
    r"|status\s+of\s+an\s+order"
    r"|www\."
    r"|hpsfiles"
    r"|local\s+finish"
    r"|out[- ]of[- ]the[- ]area"
    r"|following\s+finishers"
    r"|\bsuppliers?\b"
    r"|\bask\b"
    r"|\bdelivery\b"
    r"|\b(?:ohio|fredericksburg|millersburg|brinkhaven)\b"
    r"|\b44\d{3}\b"
    r"|\beffective\b"
    r"|custom\s+si[zs]"
    r"|pieces\s+gets"
    r"|max(?:imum)?\s+discount"
    r"|volume\s+discount"
    r"|quantity\s+discount"
    r"|sherwin"
    r"|benjiman"
    r")",
    re.I,
)
_SPECIES_WORD = re.compile(
    r"(?i)^(oak|maple|cherry|hickory|elm|walnut|qswo|wo|hm|rustic|wormy|"
    r"sap|white|brown|br\.?|r\.?|rus\.?|circular|rough|sawn|quartersawn|"
    r"quarter|red|hard|genuine|premium|faux|leather|fabric|seats?|plain|"
    r"beveled|pie|add|finished|products?|with|w/|ultra-?|hickory,|cherry,|"
    r"oak,|maple,|elm,|walnut,|qswo,)$"
)


class CentsPriceError(ValueError):
    """A pass-through price has a non-zero cent amount."""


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

    def drop_unfinished(self, label: str) -> None:
        text = " ".join(label.split())
        if text and text not in self.dropped_unfinished:
            self.dropped_unfinished.append(text)


def builder_by_key(key: str) -> dict:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown archive batch 2 builder {key!r} ({known})") from exc


def ceil_retail(amount: Decimal, multiplier: float) -> int:
    """Wholesale dollars × multiplier, rounded up to the next whole dollar."""
    product = amount * Decimal(str(multiplier))
    return int(product.to_integral_value(rounding=ROUND_UP))


def finished_plus_add_retail(unfinished: int, add: int, multiplier: float = MULTIPLIER) -> int:
    """Unfinished dollars plus the finish add, then one retail round-up."""
    return retail_whole_dollar(unfinished + add, multiplier)


def format_dollars(amount: int) -> str:
    sign = "-" if amount < 0 else ""
    return f"{sign}${abs(amount):,}"


def money_amount(token: str) -> Decimal | None:
    """Dollar amount for a price token, or None when it is not a price.

    ``$49.00`` and ``$2,254`` are prices. A bare ``24`` is not. Non-zero
    cents are returned as a Decimal so a 2.7× sheet can still round up.
    """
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


def bare_int(token: str) -> int | None:
    text = (token or "").replace(",", "").strip()
    if re.fullmatch(r"\d{1,5}", text):
        return int(text)
    return None


def polish(text: str) -> str:
    """Customer wording: no approx, no em/en dashes, no cost, ASCII only."""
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
        .replace("→", " ")
        .replace("*", " ")
    )
    t = t.replace("°", " degree")
    t = t.replace("speciedrawer", "species drawer")
    for uni, ascii_frac in _FRACTIONS.items():
        t = re.sub(rf"(\d)\s*{uni}", rf"\1 {ascii_frac}", t)
        t = t.replace(uni, ascii_frac)
    t = re.sub(r"(\d)\s*[\u2013\u2014]\s*(\d)", r"\1 to \2", t)
    t = re.sub(r"[\u2013\u2014]", " / ", t)
    t = re.sub(r"\s+-(?=[A-Za-z])", ", ", t)
    t = re.sub(r"\bapprox(?:imate)?\.?", "", t, flags=re.I)
    t = re.sub(r"\bcosts?\b", "price", t, flags=re.I)
    t = re.sub(r"([a-z])([A-Z])", r"\1 \2", t)
    t = re.sub(r"\b([A-Z])\.([A-Za-z])", r"\1. \2", t)
    t = re.sub(r'(\d)"([A-Za-z])', r'\1" \2', t)
    t = unicodedata.normalize("NFKD", t)
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    t = re.sub(r"\s+,", ",", t)
    t = re.sub(r",(?:\s*,)+", ", ", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+([;,])", r"\1", t)
    t = re.sub(r"\(\s*\)", "", t)
    return t.strip(" ,;/-")


def apply_money(text: str, multiplier: float) -> str:
    """Mark up dollar amounts. Percents and a 1.0× sheet stay as printed."""
    if not text or "$" not in text:
        return text
    if multiplier == 1:
        def strip_cents(match: re.Match[str]) -> str:
            amount = money_amount(match.group(0))
            if amount is None:
                return match.group(0)
            if amount != amount.to_integral_value():
                raise CentsPriceError(match.group(0))
            return format_dollars(int(amount))

        return re.sub(r"\$\d{1,3}(?:,\d{3})*(?:\.\d{2})?", strip_cents, text)
    return transform_text_prices(text, multiplier)


def should_drop_text(text: str) -> bool:
    raw = " ".join((text or "").split())
    if not raw:
        return True
    if re.fullmatch(r"(?i)(?:page\s+)?\d{1,3}", raw):
        return True
    if re.fullmatch(r"(?i)introduction\.?", raw):
        return True
    if re.fullmatch(r"(?i)[\s\-]*finished[\s\-]*", raw):
        return True
    if re.fullmatch(r"(?i)[\s\-]*unfinished[\s\-]*", raw):
        return True
    if _HARD_DROP_RE.search(raw):
        return True
    return False


def forbidden_hits(rows: list[ProcessedRow]) -> list[str]:
    hits: list[str] = []
    for pr in rows:
        for cell in pr.cells:
            text = str(cell)
            if _FORBIDDEN_OUT_RE.search(text) or _CONTACT_OUT_RE.search(text):
                hits.append(text)
    return hits


def _words_to_lines(words: list[dict], ytol: float = 2.8) -> list[list[Tok]]:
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
    return [_glue_line(line) for line in lines]


def _glue_line(line: list[Tok]) -> list[Tok]:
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
        if re.fullmatch(r"[A-Za-z]", tok.text) and index + 1 < len(line):
            nxt_tok = line[index + 1]
            if nxt_tok.x0 - tok.x1 <= 8 and re.fullmatch(r"[A-Za-z]\.?", nxt_tok.text):
                out.append(Tok(tok.text + nxt_tok.text, tok.x0, nxt_tok.x1, tok.top))
                index += 2
                continue
        out.append(tok)
        index += 1
    return out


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
    parts: list[str] = []
    for word in polish(text).split():
        if word.isupper() and len(word) > 3 and word not in {"QSWO"}:
            parts.append(word.capitalize())
        else:
            parts.append(word)
    return " ".join(parts)


def _unique_headers(headers: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out: list[str] = []
    for index, header in enumerate(headers):
        label = (header or "").strip() or ("Item" if index == 0 else "Price")
        key = " ".join(label.split()).casefold()
        count = seen.get(key, 0) + 1
        seen[key] = count
        if count > 1 and index > 0:
            if key == "price":
                label = f"Price {count}"
            elif key == "arm width":
                label = "Arm width, second"
            else:
                label = f"{label} ({count})"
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
        if any(cell.startswith("$") or cell.startswith("-$") for cell in cells[1:]):
            stats.price_rows += 1


def _note(text: str, multiplier: float) -> str:
    cleaned = polish(text)
    if not cleaned or should_drop_text(cleaned):
        return ""
    if re.search(r"\bunfinished\b", cleaned, re.I):
        return ""
    cleaned = apply_money(cleaned, multiplier)
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" ,;")
    if not cleaned or should_drop_text(cleaned):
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
            if not key or key in seen:
                continue
            seen.add(key)
        out.append(pr)
    return out


def _price_cell(amount: Decimal, multiplier: float) -> str:
    if amount == 0:
        return ""
    return format_dollars(ceil_retail(amount, multiplier))


# ---------------------------------------------------------------------------
# Hickory Lane
# ---------------------------------------------------------------------------

def _is_species_token(text: str) -> bool:
    token = text.strip(" ,:;")
    if not token:
        return False
    if _SPECIES_WORD.match(token):
        return True
    return bool(
        re.search(
            r"(?i)\b(oak|maple|cherry|hickory|elm|walnut|qswo|wormy|rustic)\b",
            token,
        )
    )


def _hickory_headers(header_lines: list[list[Tok]], centers: list[float]) -> list[str]:
    if not centers:
        return []
    buckets: list[list[str]] = [[] for _ in centers]
    if len(centers) == 1:
        words: list[str] = []
        for line in header_lines:
            for tok in line:
                if re.search(r"unfinished", tok.text, re.I):
                    continue
                if _is_species_token(tok.text) or tok.text.lower() in {"circular", "rough", "sawn"}:
                    words.append(tok.text.strip(" ,"))
        label = polish(" ".join(words))
        return [label or "Price"]
    for line in header_lines:
        parts: list[list[str]] = [[] for _ in centers]
        pending_prefix = ""
        for tok in line:
            raw = tok.text.strip()
            if re.search(r"unfinished|available", raw, re.I):
                continue
            if not _is_species_token(raw) and raw.lower() not in {"wo", "hm", "r.", "br.", "rus."}:
                continue
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) > 42:
                continue
            word = raw.strip(" ,")
            if word.lower().rstrip(".") in {"r", "br", "rus"} or word.lower() in {"r.", "br.", "rus."}:
                pending_prefix = word if word.endswith(".") else word + "."
                continue
            if pending_prefix:
                word = f"{pending_prefix} {word}"
                pending_prefix = ""
            if word:
                parts[slot].append(word)
        for slot, words in enumerate(parts):
            phrase = polish(" ".join(words))
            if phrase and phrase not in buckets[slot]:
                buckets[slot].append(phrase)
    headers = []
    for bucket in buckets:
        headers.append("\n".join(bucket) or "Price")
    return headers


def _parse_hickory(path: Path, multiplier: float, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    footers: list[str] = []
    carried_headers: list[list[Tok]] = []
    for index, lines in _pdf_lines(path):
        product = False
        for line in lines:
            amounts = [money_amount(tok.text) for tok in line]
            if any(amount is not None and amount >= 100 for amount in amounts):
                product = True
                break
        if not product:
            for line in lines:
                text = _line_text(line)
                if re.search(r"discontinued|weaver|marvin|weavers fabrics|collin|brady", text, re.I):
                    continue
                note = _note(text, multiplier)
                if note and not re.fullmatch(r"(?i)new for 2026", note):
                    rows.append(ProcessedRow(RowKind.PROSE, [note]))
            # Join the caster sentence if it survived as pieces.
            continue
        header_lines: list[list[Tok]] = []
        prev_header = False
        section = ""
        table_lines: list[list[Tok]] = []
        table_notes: list[str] = []

        def flush() -> None:
            nonlocal table_lines, table_notes, section
            if not table_lines:
                table_notes = []
                return
            xs = [
                tok.x0
                for line in table_lines
                for tok in line
                if (amount := money_amount(tok.text)) is not None and amount > 0 and tok.x0 > 160
            ]
            centers = _cluster_centers(xs, gap=28)
            headers = _hickory_headers(header_lines or carried_headers, centers)
            body: list[list[str]] = []
            for line in table_lines:
                prices = [""] * len(centers)
                left: list[str] = []
                for tok in line:
                    amount = money_amount(tok.text)
                    if amount is not None and amount > 0 and tok.x0 > 160 and centers:
                        slot = _nearest(tok.x0, centers)
                        if abs(tok.x0 - centers[slot]) <= 30:
                            prices[slot] = _price_cell(amount, multiplier)
                            continue
                    if amount is not None and amount == 0:
                        continue
                    if tok.x0 < (centers[0] - 18 if centers else 200):
                        left.append(tok.text)
                label = polish(" ".join(left))
                if not label or not any(prices):
                    continue
                body.append([label, *prices])
            _emit_table(rows, stats, _title_heading(section), ["Item", *headers], body, table_notes)
            table_lines = []
            table_notes = []

        for line in lines:
            text = _line_text(line)
            if re.fullmatch(r"[\s\-–—]*Finished[\s\-–—]*", text, re.I):
                continue
            if re.search(r"weaver|marvin|ltd\.?$|collin|brady", text, re.I):
                continue
            if should_drop_text(text):
                continue
            if len(line) == 1 and bare_int(line[0].text) is not None:
                continue
            known = [amount for tok in line if (amount := money_amount(tok.text)) is not None]
            positives = [amount for amount in known if amount > 0]
            if known and not positives:
                continue
            optionish = bool(re.search(r"\b(?:add|deduct|options?)\b", text, re.I)) or text.strip().startswith("*")
            if text.strip().startswith("*") or (optionish and (not positives or max(positives) < 250)):
                note = _note(text, multiplier)
                if note:
                    if note.startswith("*") or "finished price" in note.lower() or note.lower().startswith("for "):
                        footers.append(note)
                    elif table_lines:
                        table_notes.append(note)
                    else:
                        rows.append(ProcessedRow(RowKind.PROSE, [note]))
                continue
            species_right = [tok for tok in line if tok.x0 > 160 and _is_species_token(tok.text)]
            left_tokens = [tok for tok in line if tok.x0 < 140]
            if positives and any(amount >= 80 for amount in positives):
                prev_header = False
                table_lines.append(line)
                continue
            if species_right or (
                _is_species_token(text)
                and line[0].x0 > 140
                and "available" not in text.lower()
            ):
                if table_lines:
                    flush()
                full_header = line[0].x0 > 150 and len(species_right) >= 2
                if full_header and not prev_header:
                    header_lines = []
                keep = [
                    tok
                    for tok in line
                    if not re.search(r"unfinished|available|not", tok.text, re.I)
                ]
                if keep:
                    header_lines.append(keep)
                prev_header = True
                if left_tokens and line[0].x0 < 100:
                    section = polish(" ".join(tok.text for tok in left_tokens if tok.x0 < 140))
                continue
            if line[0].x0 < 110 and not positives and len(line) <= 8:
                prev_header = False
                flush()
                section = polish(text)
                continue
            note = _note(text, multiplier)
            if note:
                if "unfinished" in text.lower():
                    stats.drop_unfinished(text)
                    continue
                table_notes.append(note) if table_lines else rows.append(ProcessedRow(RowKind.PROSE, [note]))
        flush()
        if header_lines:
            carried_headers = header_lines
    if footers:
        # Seat and finish options repeat on every page. Show them once.
        unique = []
        for footer in footers:
            if footer not in unique:
                unique.append(footer)
        for footer in unique:
            rows.insert(0, ProcessedRow(RowKind.PROSE, [footer.lstrip("* ").strip()]))
    # The caster lines on the cover are three fragments. Join them if present.
    joined: list[ProcessedRow] = []
    buffer: list[str] = []

    def flush_join() -> None:
        nonlocal buffer
        if buffer:
            text = " ".join(buffer)
            if re.search(r"office chairs", text, re.I):
                text = "New for 2026. All office chairs have premium round casters."
            joined.append(ProcessedRow(RowKind.PROSE, [text]))
            buffer = []

    for pr in rows:
        if pr.kind == RowKind.PROSE and re.search(
            r"new for 2026|office chairs have|premium round casters",
            str(pr.cells[0]),
            re.I,
        ):
            buffer.append(str(pr.cells[0]))
            continue
        flush_join()
        joined.append(pr)
    flush_join()
    return joined


# ---------------------------------------------------------------------------
# Hobby Hill
# ---------------------------------------------------------------------------

def _parse_hobby(path: Path, multiplier: float, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    section = ""
    skip_section = False
    header: list[Tok] = []
    body: list[list[str]] = []
    headers_out: list[str] = []

    def flush() -> None:
        nonlocal body, headers_out, section
        if body:
            _emit_table(rows, stats, section, headers_out or ["Item", "Price"], body)
        body = []
        headers_out = []

    for index, lines in _pdf_lines(path):
        wholesale_top = None
        for line in lines:
            if any(tok.text.upper() == "WHOLESALE" for tok in line):
                wholesale_top = line[0].top
                break
        for line in lines:
            kept = line
            if index == 1 and wholesale_top is not None and line[0].top < wholesale_top:
                kept = [tok for tok in line if tok.x0 >= 270]
            text = _line_text(kept)
            if not text.strip():
                continue
            if re.search(r"\bunfinished\b", text, re.I):
                stats.drop_unfinished(polish(text) or text)
                if re.search(r"pie\s+safes", text, re.I):
                    flush()
                    skip_section = True
                    section = ""
                continue
            if should_drop_text(text):
                continue
            if re.fullmatch(r"(?i)effective.*", polish(text)):
                continue
            monies = [
                tok
                for tok in kept
                if money_amount(tok.text) is not None and tok.x0 > 250
            ]
            headerish = bool(
                re.search(r"(?i)\b(unf|fin|plain|beveled|fabric|leather|pie)\b", text)
                and not monies
                and "$" not in text
                and "%" not in text
            )
            if headerish:
                flush()
                header = kept
                if not re.search(r"\bunfinished\b", text, re.I):
                    skip_section = False
                    title_bits = [
                        tok.text
                        for tok in kept
                        if tok.x0 < 220
                        and not re.fullmatch(r"(?i)(unf|fin|\d+)", tok.text.strip(" ."))
                    ]
                    title = apply_money(polish(" ".join(title_bits)), multiplier)
                    if title and len(title) > 3:
                        section = title
                continue
            if monies:
                if skip_section:
                    stats.drop_unfinished(polish(_line_text([tok for tok in kept if tok.x0 < 250])) or text)
                    continue
                label_tokens = [tok for tok in kept if tok.x0 < monies[0].x0 - 12]
                label = polish(" ".join(tok.text for tok in label_tokens))
                centers = _cluster_centers([tok.x0 for tok in monies], gap=24)
                # Header labels from the current header line, else "Price".
                col_labels = _hobby_col_labels(header, centers)
                keep_slots = [i for i in _hobby_keep_slots(header, centers) if i < len(centers)]
                if not keep_slots:
                    keep_slots = [len(centers) - 1]
                code, desc = _split_code(label)
                values = [""] * len(centers)
                for tok in monies:
                    amount = money_amount(tok.text)
                    if amount is None:
                        continue
                    slot = _nearest(tok.x0, centers)
                    if slot < len(values):
                        values[slot] = _price_cell(amount, multiplier)
                kept_values = [values[i] for i in keep_slots]
                kept_headers = [col_labels[i] if i < len(col_labels) else "Price" for i in keep_slots]
                if kept_headers == ["Price"]:
                    header_text = " ".join(tok.text for tok in header)
                    if re.search(r"(?i)\bfin", header_text):
                        kept_headers = ["Finished"]
                    else:
                        kept_headers = ["Oak"]
                if headers_out[2:] != kept_headers:
                    # A new column set starts a new table.
                    if any(cell for row in body for cell in row):
                        flush()
                    headers_out = ["Code", "Description", *kept_headers]
                if not any(kept_values):
                    continue
                body.append([code, desc, *kept_values])
                continue
            # Section or note.
            if re.search(r"(?i)\b(add|deduct|upcharge|each|priced in|unless specified)\b", text) or "$" in text or "%" in text:
                flush()
                note = _note(text, multiplier)
                if note:
                    if re.fullmatch(r"(?i)[a-z .]+ \d+%", note):
                        _emit_percent_row(rows, stats, note)
                    else:
                        rows.append(ProcessedRow(RowKind.PROSE, [note]))
                continue
            flush()
            section = _title_heading(text)
            skip_section = False
            header = []
    flush()
    return rows


def _split_code(label: str) -> tuple[str, str]:
    parts = label.split()
    if parts and re.fullmatch(r"[A-Z0-9][A-Z0-9\-]{1,14}", parts[0]) and len(parts) > 1:
        return parts[0], " ".join(parts[1:])
    return "", label


def _hobby_col_labels(header: list[Tok], centers: list[float]) -> list[str]:
    if not centers:
        return []
    if not header:
        return ["Price"] * len(centers)
    buckets: list[list[str]] = [[] for _ in centers]
    for tok in header:
        if re.search(r"(?i)^unf\.?$", tok.text):
            continue
        slot = _nearest(tok.mid, centers)
        if abs(tok.mid - centers[slot]) > 55:
            continue
        word = tok.text.strip(" .")
        if re.search(r"(?i)^fin$", word):
            continue
        if word.isupper() and len(word) > 3:
            word = word.title()
        if word and word not in buckets[slot]:
            buckets[slot].append(word)
    labels = []
    for bucket in buckets:
        label = polish(" ".join(bucket))
        labels.append(label or "Price")
    return labels


def _hobby_keep_slots(header: list[Tok], centers: list[float]) -> list[int]:
    if not header:
        return list(range(len(centers)))
    text = " ".join(tok.text for tok in header)
    if not re.search(r"(?i)\bunf", text):
        return list(range(len(centers)))
    fin = [tok for tok in header if re.search(r"(?i)^fin\.?$", tok.text)]
    if not fin:
        return list(range(len(centers)))
    slot = _nearest(fin[0].mid, centers)
    return [slot]


def _emit_percent_row(rows: list[ProcessedRow], stats: Stats, note: str) -> None:
    match = re.match(r"(?i)(.+?)\s+(\d+\s*%)\s*$", note)
    if not match:
        rows.append(ProcessedRow(RowKind.PROSE, [note]))
        return
    wood, pct = match.group(1).strip(), match.group(2).replace(" ", "")

    def in_table(pr: ProcessedRow) -> bool:
        if pr.kind != RowKind.WIDE or len(pr.cells) != 2:
            return False
        return pr.cells[0] == "Wood" or str(pr.cells[1]).endswith("%")

    if not rows or not in_table(rows[-1]):
        rows.append(ProcessedRow(RowKind.SECTION, ["Wood upcharge on oak"]))
        rows.append(ProcessedRow(RowKind.WIDE, ["Wood", "Upcharge on oak"]))
    rows.append(ProcessedRow(RowKind.WIDE, [wood, pct]))


# ---------------------------------------------------------------------------
# Gable Valley (retail pass-through)
# ---------------------------------------------------------------------------

def _parse_gable(path: Path, multiplier: float, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    section = ""
    body: list[list[str]] = []

    def flush() -> None:
        nonlocal body, section
        if body:
            _emit_table(
                rows,
                stats,
                section,
                ["Item", "Description", "Price"],
                body,
            )
        body = []

    for _index, lines in _pdf_lines(path):
        for line in lines:
            kept = [tok for tok in line if tok.x0 < 450]
            text = _line_text(kept)
            if not text.strip():
                continue
            if re.search(r"(?i)retailpricing|version date|january\s+21", text):
                continue
            if re.fullmatch(r"(?i)item(\s+name)?(\s+descr\.?)?(\s+price)?", polish(text)):
                continue
            if should_drop_text(text):
                continue
            monies = [tok for tok in kept if money_amount(tok.text) is not None]
            if not monies and text.isupper() and len(text.split()) <= 6:
                flush()
                section = _title_heading(text)
                continue
            if not monies:
                note = _note(text, multiplier)
                if note:
                    flush()
                    if re.search(r"(?i)formerly", note):
                        note = "Formerly " + re.sub(r"(?i)^formerly\s+", "", note).strip()
                    rows.append(ProcessedRow(RowKind.PROSE, [note]))
                continue
            price_tok = monies[-1]
            amount = money_amount(price_tok.text)
            if amount is None:
                continue
            item_bits = []
            desc_bits = [tok.text for tok in kept if 250 <= tok.x0 < price_tok.x0 - 8]
            for tok in kept:
                if tok.x0 >= price_tok.x0 - 8:
                    continue
                if tok.x0 >= 230 or re.fullmatch(
                    r"(?i)(pair|single|base|each|set|square|foot|leg|tool)",
                    tok.text.strip(" ,"),
                ):
                    if tok.x0 >= 200:
                        desc_bits.append(tok.text)
                        continue
                if tok.x0 < 250:
                    item_bits.append(tok.text)
            item = polish(" ".join(item_bits))
            desc = polish(" ".join(dict.fromkeys(desc_bits)))
            if re.search(r"(?i)formerly", _line_text(kept)):
                raw = polish(_line_text([tok for tok in kept if tok.x0 < price_tok.x0 - 8]))
                head, tail = re.split(r"(?i)\bformerly\b", raw, maxsplit=1)
                item = polish(head)
                tail = re.sub(r"(?i)\bcuyahoga\b", "Cuyahoga", tail)
                tail = re.sub(r"(?i)\bbench\b", "bench", tail)
                tail = re.sub(r"(?i)\bpair\b", "pair", tail)
                desc = polish("Formerly " + tail)
            elif re.fullmatch(r"(?i)pair", desc) and re.search(r"(?i)\bpair$", item):
                item = re.sub(r"(?i)\s+pair$", "", item).strip()
            if not item:
                continue
            body.append([item, desc, _price_cell(amount, multiplier)])
    flush()
    return rows


# ---------------------------------------------------------------------------
# Pioneer
# ---------------------------------------------------------------------------

_SCOOP_WORD = re.compile(r"(?i)^(deep|scoop|standard|regular|benton|reg\.?)$")


def _pioneer_kind(header: str) -> str:
    low = header.lower()
    if "add" in low or "finished" in low:
        return "add"
    if "leather" in low or "fabric" in low:
        return "option"
    return "wood"


def _row_add_kind(name: str) -> str:
    low = name.lower()
    if "bar" in low or "stool" in low:
        return "bar"
    return "chair"


def _parse_pioneer(path: Path, multiplier: float, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    for index, lines in _pdf_lines(path):
        if index == 1:
            for line in lines:
                text = _line_text(line)
                if should_drop_text(text):
                    continue
                if "$" in text or "%" in text:
                    note = _note(text, multiplier)
                    if note:
                        rows.append(ProcessedRow(RowKind.PROSE, [note]))
            continue
        classified = _classify_pioneer(lines)
        blocks = _pioneer_blocks(classified)
        # Learn finish adds by chair vs bar from rows that print one.
        adds_by_kind: dict[str, set[int]] = {"chair": set(), "bar": set()}
        raw_blocks = []
        for block in blocks:
            raw_rows = []
            for entry in block["rows"]:
                add_value = entry.get("add")
                if add_value is not None and not block["finished"]:
                    adds_by_kind[_row_add_kind(entry["name"])].add(int(add_value))
                raw_rows.append(entry)
            last_prices = [
                entry["prices"][-1]
                for entry in raw_rows
                if entry["prices"] and entry["prices"][-1] is not None
            ]
            header_says_add = bool(block["headers"]) and _pioneer_kind(block["headers"][-1]) == "add"
            if (
                not block["finished"]
                and last_prices
                and not header_says_add
                and max(last_prices) <= 160
            ):
                block["headers"][-1] = "Add"
                for entry in raw_rows:
                    last = entry["prices"][-1] if entry["prices"] else None
                    if entry["add"] is None and last is not None:
                        entry["add"] = last
                        entry["prices"][-1] = None
                        adds_by_kind[_row_add_kind(entry["name"])].add(int(last))
            raw_blocks.append((block, raw_rows))
        inherited = {
            kind: next(iter(values)) if len(values) == 1 else None
            for kind, values in adds_by_kind.items()
        }
        for block, raw_rows in raw_blocks:
            body: list[list[str]] = []
            show_headers = ["Item"]
            kinds = [_pioneer_kind(header) for header in block["headers"]]
            display = [i for i, kind in enumerate(kinds) if kind != "add"]
            show_headers.extend(block["headers"][i] for i in display)
            for entry in raw_rows:
                name = entry["name"]
                kind_name = _row_add_kind(name)
                add_value = entry.get("add")
                used_inherited = False
                if add_value is None and not block["finished"]:
                    add_value = inherited.get(kind_name)
                    used_inherited = add_value is not None
                    if add_value is None and any(kinds[i] == "wood" for i in range(len(kinds)) if entry["prices"][i]):
                        stats.drop_unfinished(f"{block['section']}: {name} (no finish add on this row)")
                        continue
                values: list[str] = []
                for i in display:
                    raw_price = entry["prices"][i]
                    if raw_price is None:
                        values.append("")
                        continue
                    if block["finished"] or kinds[i] == "option":
                        retail = ceil_retail(Decimal(raw_price), multiplier)
                    else:
                        retail = finished_plus_add_retail(int(raw_price), int(add_value or 0), multiplier)
                    values.append(format_dollars(retail))
                if not any(values):
                    continue
                if used_inherited:
                    note_key = (
                        f"Page {index}: {kind_name} rows with no finish-add column use "
                        f"${add_value}, the add printed on the other {kind_name} rows on that page."
                    )
                    if note_key not in stats.notes:
                        stats.notes.append(note_key)
                body.append([name, *values])
            notes = []
            if any("oak only" in (entry.get("note") or "") for entry in raw_rows):
                notes.append("Available in oak only.")
            for note in block["notes"]:
                cleaned = _note(note, multiplier)
                if cleaned:
                    notes.append(cleaned)
            _emit_table(rows, stats, _title_heading(block["section"]), show_headers, body, notes)
    return rows


def _classify_pioneer(lines: list[list[Tok]]) -> list[tuple[str, list[Tok]]]:
    out: list[tuple[str, list[Tok]]] = []
    for raw_line in lines:
        line = [
            tok
            for tok in raw_line
            if not (tok.x0 > 505 and _SCOOP_WORD.match(tok.text.strip(" .")))
        ]
        if not line:
            continue
        text = _line_text(line)
        if re.fullmatch(r"[\s\-–—]*Unfinished[\s\-–—]*", text, re.I):
            continue
        if should_drop_text(text):
            continue
        if len(line) == 1 and bare_int(line[0].text) is not None:
            continue
        if all(tok.x0 > 500 and _SCOOP_WORD.match(tok.text.strip(" .")) for tok in line):
            continue
        monies = [tok for tok in line if (amount := money_amount(tok.text)) is not None and amount > 0]
        if monies and re.search(r"\badd\b", text, re.I) and len(monies) <= 2:
            out.append(("note", line))
            continue
        letters = [tok.text for tok in line if re.fullmatch(r"[A-Za-z]+", tok.text)]
        mostly_upper = bool(letters) and sum(tok.isupper() for tok in letters) >= max(1, len(letters) - 1)
        style_heading = any(tok.upper() == "STYLE" for tok in letters) or (
            mostly_upper and len([tok for tok in letters if len(tok) > 3 and tok.isupper()]) >= 2
        )
        if not monies and line and line[0].x0 < 140 and style_heading:
            left = [tok for tok in line if tok.x0 < 200]
            right = [tok for tok in line if tok.x0 >= 200]
            out.append(("heading", left or line))
            if right:
                out.append(("header", right))
            continue
        if not monies and any(_is_species_token(tok.text) or tok.text.lower() in {"add:", "add", "finished", "products,", "products"} for tok in line):
            if line[0].x0 > 120 or any(tok.x0 > 160 for tok in line):
                out.append(("header", line))
                continue
        if monies and any(tok.x0 > 120 for tok in monies):
            out.append(("price", line))
            continue
        if line and line[0].x0 < 160:
            out.append(("frag", line))
            continue
        out.append(("note", line))
    return out


def _pioneer_blocks(classified: list[tuple[str, list[Tok]]]) -> list[dict]:
    blocks: list[dict] = []
    section = ""
    finished = False
    header_lines: list[list[Tok]] = []
    pending = ""
    current: dict | None = None

    def ensure(signature: tuple[int, ...]) -> dict:
        nonlocal current
        if current is None or current["signature"] != signature:
            headers = _pioneer_headers(header_lines, [float(x) for x in signature])
            current = {
                "section": section or "Chairs",
                "finished": finished,
                "signature": signature,
                "headers": headers,
                "rows": [],
                "notes": [],
            }
            blocks.append(current)
        return current

    index = 0
    while index < len(classified):
        kind, line = classified[index]
        if kind == "heading":
            text = polish(_line_text(line))
            section = re.sub(r"(?i)\s*finished prices\s*", " ", text).strip()
            finished = "finished price" in _line_text(line).lower()
            pending = ""
            current = None
            index += 1
            continue
        if kind == "header":
            previous = classified[index - 1][0] if index else ""
            # A style name sits on the last line of the wood header. Keep the
            # species lines above it instead of replacing them with that tail.
            if previous in {"header", "heading"} and header_lines:
                header_lines.append(line)
            else:
                header_lines = [line]
            current = None
            index += 1
            continue
        if kind == "note":
            if current is not None:
                current["notes"].append(_line_text(line))
            index += 1
            continue
        if kind == "frag":
            pending = polish((pending + " " + _line_text(line)).strip())
            index += 1
            continue
        # price
        monies = sorted(
            (
                tok
                for tok in line
                if (amount := money_amount(tok.text)) is not None and amount > 0 and tok.x0 > 120
            ),
            key=lambda tok: tok.x0,
        )
        signature = tuple(int(round(tok.x0 / 16.0) * 16) for tok in monies)
        block = ensure(signature)
        centers = [float(x) for x in signature]
        left = [
            tok.text
            for tok in line
            if tok.x0 < monies[0].x0 - 10 and money_amount(tok.text) is None
        ]
        name = polish(" ".join(part for part in (pending, " ".join(left)) if part))
        pending = ""
        if index + 1 < len(classified) and classified[index + 1][0] == "frag":
            name = polish(name + " " + _line_text(classified[index + 1][1]))
            index += 1
        prices: list[int | None] = [None] * len(centers)
        add_value: int | None = None
        oak_only = False
        mid_words = [
            tok.text
            for tok in line
            if monies and tok.x0 > monies[0].x0 and money_amount(tok.text) is None and tok.x0 < 520
        ]
        if re.search(r"(?i)oak only", " ".join(mid_words)):
            oak_only = True
        headers = block["headers"]
        for tok in monies:
            amount = money_amount(tok.text)
            if amount is None:
                continue
            slot = _nearest(tok.x0, centers)
            whole = int(amount.to_integral_value(rounding=ROUND_UP))
            if slot < len(headers) and _pioneer_kind(headers[slot]) == "add":
                add_value = whole
            else:
                prices[slot] = whole
        if name:
            block["rows"].append(
                {"name": name, "prices": prices, "add": add_value, "note": "oak only" if oak_only else ""}
            )
        index += 1
    return blocks


def _pioneer_headers(header_lines: list[list[Tok]], centers: list[float]) -> list[str]:
    if not centers:
        return []
    buckets: list[list[str]] = [[] for _ in centers]
    carried = [""] * len(centers)
    color_prefix = {"brown", "rustic", "wormy", "white", "red", "sap", "hard"}
    for line in header_lines:
        parts: list[list[str]] = [[] for _ in centers]
        prefix = ""
        for tok in line:
            raw = tok.text.strip(" ,:")
            if raw.lower() in {"for", "&", "style", "seats"} or not raw:
                if raw.lower() == "seats":
                    slot = _nearest(tok.mid, centers)
                    if abs(tok.mid - centers[slot]) <= 36:
                        parts[slot].append("Seats")
                continue
            if not (
                _is_species_token(raw)
                or raw.lower() in {"add", "finished", "products", "leather", "fabric", "with", "w/"}
            ):
                continue
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) > 40:
                continue
            if raw.lower().rstrip(".") in {"r", "br", "rus"}:
                prefix = raw if raw.endswith(".") else raw + "."
                continue
            word = f"{prefix} {raw}".strip() if prefix else raw
            prefix = ""
            parts[slot].append(word)
        for slot, words in enumerate(parts):
            phrase = polish(" ".join(words))
            if not phrase:
                continue
            if carried[slot]:
                phrase = polish(f"{carried[slot]} {phrase}")
                carried[slot] = ""
            if phrase.lower() in color_prefix:
                carried[slot] = phrase
                continue
            if phrase not in buckets[slot]:
                buckets[slot].append(phrase)
    for slot, leftover in enumerate(carried):
        if leftover and leftover not in buckets[slot]:
            buckets[slot].append(leftover)
    headers = []
    for bucket in buckets:
        # Drop a trailing Seats marker when the column already names a wood,
        # unless the column is leather/fabric.
        words = [polish(word) for word in bucket if word]
        label = "\n".join(dict.fromkeys(words))
        headers.append(label or "Price")
    return headers


# ---------------------------------------------------------------------------
# Glenmont
# ---------------------------------------------------------------------------

_GLEN_CASE = (
    ("1", "Standard stain finishes", "No extra"),
    ("2", "Painting", "10%"),
    ("2", "Two tone staining", "5%"),
    ("2", "Light distress and glaze", "10%"),
    ("3", "Heavy distress and glaze", "15%"),
    ("3", "Two tone painting", "15%"),
)
_GLEN_CHAIR = (
    ("1", "Standard stain finishes", None),
    ("2", "Painting", 16),
    ("2", "Two tone staining", 12),
    ("2", "Light distress and glaze", 16),
    ("3", "Heavy distress and glaze", 22),
    ("3", "Two tone painting", 22),
)


def _glen_intro(rows: list[ProcessedRow], stats: Stats, multiplier: float) -> None:
    rows.append(ProcessedRow(RowKind.SECTION, ["Finish options"]))
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                "All bedroom furniture is tested and compliant with the STURDY Act tip-over regulations."
            ],
        )
    )
    rows.append(ProcessedRow(RowKind.PROSE, ["Case goods"]))
    rows.append(ProcessedRow(RowKind.WIDE, ["Finish", "Upcharge"]))
    for level, procedure, upcharge in _GLEN_CASE:
        rows.append(ProcessedRow(RowKind.WIDE, [f"{level}. {procedure}", upcharge]))
    rows.append(ProcessedRow(RowKind.PROSE, ["Chairs"]))
    rows.append(ProcessedRow(RowKind.WIDE, ["Finish", "Upcharge"]))
    for level, procedure, dollars in _GLEN_CHAIR:
        price = "No extra" if dollars is None else format_dollars(retail_whole_dollar(dollars, multiplier))
        rows.append(ProcessedRow(RowKind.WIDE, [f"{level}. {procedure}", price]))
    soft = format_dollars(retail_whole_dollar(18, multiplier))
    power = format_dollars(retail_whole_dollar(50, multiplier))
    sides = format_dollars(retail_whole_dollar(10, multiplier))
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                "Drawer slides, bedroom: full extension side mount ball bearing is standard. "
                f"Full extension soft close undermount, add {soft}."
            ],
        )
    )
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            [
                f"Power station, 3 AC outlets and 2 USB charging ports, add {power} "
                "on a night stand or dresser."
            ],
        )
    )
    rows.append(
        ProcessedRow(
            RowKind.PROSE,
            [f"Same species drawer sides, add {sides} per drawer."],
        )
    )
    stats.drop_unfinished("Unfinished case goods and beds, deduct 10%")
    stats.drop_unfinished("Chairs deduct $32")
    stats.price_rows += len(_GLEN_CHAIR) - 1


def _parse_glenmont(path: Path, multiplier: float, stats: Stats) -> list[ProcessedRow]:
    rows: list[ProcessedRow] = []
    _glen_intro(rows, stats, multiplier)
    for index, lines in _pdf_lines(path):
        text = "\n".join(_line_text(line) for line in lines)
        if index == 1 or "270.00%" in text or re.search(r"wholesale dealer", text, re.I):
            continue
        if re.search(r"chair dimensions|bar chair dimensions", text, re.I):
            _glen_dimensions(rows, stats, lines)
            continue
        if re.search(r"discontinued beds", text, re.I) and not re.search(r"\d{3,}", text):
            stats.drop_unfinished("Discontinued beds page")
            continue
        _glen_grid_page(rows, stats, lines, multiplier)
    return rows


def _glen_dimensions(rows: list[ProcessedRow], stats: Stats, lines: list[list[Tok]]) -> None:
    title = "Chair dimensions"
    for line in lines:
        text = _line_text(line)
        if re.search(r"dimensions", text, re.I):
            title = _title_heading(text)
            break
    headers = [
        "Chair",
        "Outside seat height",
        "Inside seat width",
        "Overall height",
        "Overall depth",
        "Seat depth",
        "Back height",
        "Arm height",
        "Arm width",
        "Arm width, second",
    ]
    # Measure columns from the first data row's number x positions, learned below.
    body: list[list[str]] = []
    centers: list[float] = []
    for line in lines:
        text = _line_text(line)
        if re.search(r"dimensions|outside|inside|overall|seat height", text, re.I) and not re.search(
            r"\d", text
        ):
            continue
        numbers = [tok for tok in line if bare_int(tok.text) is not None or re.fullmatch(r"\d/\d", tok.text)]
        if len(numbers) < 4:
            continue
        name_tokens = []
        measure: list[Tok] = []
        started = False
        for tok in line:
            if not started and (bare_int(tok.text) is None or (bare_int(tok.text) or 0) > 50):
                name_tokens.append(tok.text)
                if bare_int(tok.text) is not None and bare_int(tok.text) > 50:
                    continue
                continue
            if re.fullmatch(r"(?i)arm|chair|not|available", tok.text) or (
                started and bare_int(tok.text) is None and not re.fullmatch(r"\d/\d", tok.text)
            ):
                if started and not re.fullmatch(r"\d/\d", tok.text):
                    name_tokens.append(tok.text)
                    continue
            started = True
            measure.append(tok)
        if not centers:
            ints = [tok for tok in measure if bare_int(tok.text) is not None]
            centers = _cluster_centers([tok.x0 for tok in ints], gap=14)
        values = [""] * max(len(centers), 1)
        previous = -1
        for tok in measure:
            if re.fullmatch(r"\d/\d", tok.text) and previous >= 0:
                values[previous] = (values[previous] + " " + tok.text).strip()
                continue
            number = bare_int(tok.text)
            if number is None or not centers:
                continue
            slot = _nearest(tok.x0, centers)
            previous = slot
            values[slot] = str(number)
        name = polish(" ".join(name_tokens))
        if name:
            body.append([name, *values[:9]])
    if body:
        width = max(len(cells) for cells in body)
        headers = headers[:width]
        _emit_table(rows, stats, title, headers, body)
        # Dimension rows are not prices.
        stats.price_rows -= len(body)


def _glen_grid_page(
    rows: list[ProcessedRow],
    stats: Stats,
    lines: list[list[Tok]],
    multiplier: float,
) -> None:
    section = ""
    header_lines: list[list[Tok]] = []
    pending_rows: list[list[Tok]] = []
    notes: list[str] = []

    def is_anchor(tok: Tok) -> bool:
        number = bare_int(tok.text)
        return number is not None and number >= 100 and tok.x0 >= 110

    def flush() -> None:
        nonlocal pending_rows, notes
        if not pending_rows:
            notes = []
            return
        _emit_glen_table(rows, stats, section, header_lines, pending_rows, notes, multiplier)
        pending_rows = []
        notes = []

    for line in lines:
        text = _line_text(line)
        if should_drop_text(text) or re.search(r"\bdiscontinued\b", text, re.I):
            continue
        if re.search(r"\bunfinished\b", text, re.I):
            stats.drop_unfinished(polish(text) or text)
            continue
        anchors = [tok for tok in line if is_anchor(tok)]
        option = bool(re.search(r"(?i)\b(?:add|deduct|upcharge|custom|premium|painted|shelves|per pull|cut out)\b", text))
        if re.fullmatch(r"(?i)(?:add\s*)+", polish(text)):
            if pending_rows:
                flush()
            header_lines.append(line)
            continue
        if option and len(anchors) <= 1:
            flush()
            note = _markup_option(text, multiplier)
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            continue
        if len(anchors) >= 1 and not option:
            pending_rows.append(line)
            continue
        if re.search(r"(?i)not available", text):
            flush()
            note = _note(text, multiplier)
            if note:
                rows.append(ProcessedRow(RowKind.PROSE, [note]))
            continue
        if re.search(r"(?i)base price with series", text):
            flush()
            if not any(
                pr.kind == RowKind.PROSE and "Series #1 doors" in str(pr.cells[0]) for pr in rows
            ):
                rows.append(ProcessedRow(RowKind.PROSE, ["Base price includes Series #1 doors."]))
            kept_header = [tok for tok in line if tok.x0 >= 450]
            if kept_header:
                header_lines.append(kept_header)
            continue
        speciesish = sum(1 for tok in line if _is_species_token(tok.text)) >= 2
        seriesish = bool(re.search(r"(?i)(?:\bseries\b|#2|#3|\bdoors\b)", text))
        if (speciesish or seriesish) and not anchors:
            if pending_rows:
                flush()
            header_lines.append(line)
            continue
        if (
            not anchors
            and line
            and line[0].x0 < 80
            and len(line) <= 8
            and not re.search(r"(?i)^item#?$", line[0].text)
        ):
            flush()
            cleaned = polish(text)
            if cleaned and not re.fullmatch(r"(?i)(item#?|description|size|options)", cleaned):
                if cleaned.lower() in {"options"}:
                    section = "Options"
                elif any(word.isupper() and len(word) > 3 for word in text.split()):
                    section = _title_heading(text)
                else:
                    note = _note(text, multiplier)
                    if note:
                        notes.append(note)
            continue
        note = _note(text, multiplier)
        if note and not re.fullmatch(r"(?i)(item#?|description|size).*", note):
            notes.append(note)
    flush()


def _markup_option(text: str, multiplier: float) -> str:
    cleaned = polish(text)
    if not cleaned or should_drop_text(cleaned):
        return ""

    def repl(match: re.Match[str]) -> str:
        number = int(match.group(1).replace(",", ""))
        if number < 5 or number > 20000:
            return match.group(0)
        return format_dollars(retail_whole_dollar(number, multiplier))

    cleaned = re.sub(
        r"(?i)\b(?:add|deduct|upcharge)\s+\$?(\d{1,5}(?:,\d{3})*)(?!\s*%)",
        repl,
        cleaned,
    )
    cleaned = re.sub(r"(?i)(?<![\d.$/])(\d{2,5})(?!\s*%)(?!\s*/)\s*$", repl, cleaned)
    cleaned = apply_money(cleaned, multiplier)
    if _FORBIDDEN_OUT_RE.search(cleaned):
        return ""
    return cleaned


def _emit_glen_table(
    rows: list[ProcessedRow],
    stats: Stats,
    section: str,
    header_lines: list[list[Tok]],
    data: list[list[Tok]],
    notes: list[str],
    multiplier: float,
) -> None:
    xs: list[float] = []
    for line in data:
        for tok in line:
            number = bare_int(tok.text)
            if number is not None and number >= 16 and tok.x0 >= 110:
                xs.append(tok.x0)
            elif re.fullmatch(r"(?i)n/?a|standard|none", tok.text) and tok.x0 >= 110:
                xs.append(tok.x0)
    centers = _cluster_centers(xs, gap=16)
    if not centers:
        return
    # Classify columns from the values that land on them.
    samples: list[list[int]] = [[] for _ in centers]
    words: list[set[str]] = [set() for _ in centers]
    for line in data:
        for tok in line:
            if tok.x0 < 110:
                continue
            slot = _nearest(tok.x0, centers)
            if abs(tok.x0 - centers[slot]) > 14:
                continue
            number = bare_int(tok.text)
            if number is not None:
                samples[slot].append(number)
            elif re.fullmatch(r"(?i)n/?a|standard|none", tok.text):
                words[slot].add(tok.text.lower())
    kinds: list[str] = []
    for slot, values in enumerate(samples):
        if values and max(values) <= 15 and "n/a" not in words[slot] and "standard" not in words[slot]:
            kinds.append("count")
        else:
            kinds.append("price")
    headers = _glen_headers(header_lines, centers, kinds)
    body: list[list[str]] = []
    for line in data:
        price_x = min((tok.x0 for tok in line if bare_int(tok.text) is not None and bare_int(tok.text) >= 100 and tok.x0 >= 110), default=400)
        left = [tok for tok in line if tok.x0 < price_x - 8]
        sku = ""
        desc: list[str] = []
        size: list[str] = []
        for tok in left:
            if not sku and re.fullmatch(r"[A-Z]{1,4}\d[\w\-]*", tok.text):
                sku = tok.text
                continue
            if re.fullmatch(r"\d+[whdWHD]", tok.text) or tok.text.lower() in {"dia.", "dia", "solid", "leaf", "x", "glass", "top"} or (
                bare_int(tok.text) is not None and bare_int(tok.text) < 100
            ):
                size.append(tok.text)
            else:
                desc.append(tok.text)
        item = polish(" ".join(part for part in (sku, " ".join(desc)) if part))
        size_text = polish(" ".join(size))
        size_text = re.sub(r"(\d+[whd])\s+(?=\d+[whd])", r"\1 x ", size_text, flags=re.I)
        values = [""] * len(centers)
        for tok in line:
            if tok.x0 < price_x - 8:
                continue
            slot = _nearest(tok.x0, centers)
            if abs(tok.x0 - centers[slot]) > 16:
                continue
            if re.fullmatch(r"(?i)n/?a", tok.text):
                values[slot] = "n/a"
            elif re.fullmatch(r"(?i)standard", tok.text):
                values[slot] = "Standard"
            elif re.fullmatch(r"(?i)none", tok.text):
                values[slot] = "None"
            else:
                number = bare_int(tok.text)
                if number is None:
                    continue
                if kinds[slot] == "count":
                    values[slot] = str(number)
                elif number > 0:
                    values[slot] = format_dollars(retail_whole_dollar(number, multiplier))
        if not item or not any(values):
            continue
        body.append([item, size_text, *values])
    lead = ["Item", "Size", *headers]
    _emit_table(rows, stats, section, lead, body, [note for note in notes if note])


def _glen_headers(header_lines: list[list[Tok]], centers: list[float], kinds: list[str]) -> list[str]:
    buckets: list[list[str]] = [[] for _ in centers]
    carried = [""] * len(centers)
    color_prefix = {"white", "red", "brown", "wormy", "rustic", "sap", "hard"}
    for line in header_lines:
        if re.search(r"(?i)base price|series #1", _line_text(line)):
            line = [tok for tok in line if tok.x0 >= 450]
        parts: list[list[str]] = [[] for _ in centers]
        prefix = ""
        for tok in line:
            raw = tok.text.strip(" ,")
            if raw.lower() in {"item", "item#", "description", "size", "base", "price", "with", "the", "and", "&", "#1"}:
                continue
            slot = _nearest(tok.mid, centers)
            if abs(tok.mid - centers[slot]) > 28:
                continue
            if raw.lower().rstrip(".") in {"r", "br", "rus"}:
                prefix = raw if raw.endswith(".") else raw + "."
                continue
            word = f"{prefix} {raw}".strip() if prefix else raw
            prefix = ""
            if word.lower() in {"eat", "s"}:
                continue
            parts[slot].append(word.replace("LeatherS", "Leather"))
        for slot, words in enumerate(parts):
            phrase = polish(" ".join(words))
            if not phrase:
                continue
            if carried[slot]:
                phrase = polish(f"{carried[slot]} {phrase}")
                carried[slot] = ""
            if phrase.lower().rstrip(".") in color_prefix or phrase.lower() in {"rus.", "br.", "r."}:
                carried[slot] = phrase if phrase.endswith(".") else phrase
                continue
            if phrase not in buckets[slot]:
                buckets[slot].append(phrase)
    for slot, leftover in enumerate(carried):
        if leftover and leftover not in buckets[slot]:
            buckets[slot].append(leftover)
    headers: list[str] = []
    count_seen = 0
    for slot, bucket in enumerate(buckets):
        if kinds[slot] == "count":
            count_seen += 1
            label = "Max self-store" if count_seen == 1 else "Self-store"
            joined = " ".join(bucket).lower()
            if "max" in joined:
                label = "Max self-store"
            elif "self" in joined:
                label = "Self-store"
            headers.append(label)
            continue
        label = "\n".join(polish(word) for word in bucket if polish(word))
        if re.search(r"#2|#3|\badd\b|\bdoors\b|\bseries\b", label, re.I):
            flat = polish(label.replace("\n", " "))
            if re.search(r"#2", flat):
                label = "Series #2 doors"
            elif re.search(r"#3", flat):
                label = "Series #3 doors"
            else:
                label = flat
        headers.append(label or "Price")
    series_cols = [i for i, label in enumerate(headers) if label.lower().startswith("series")]
    if len(series_cols) == 2 and headers[series_cols[0]] == headers[series_cols[1]]:
        headers[series_cols[0]] = "Series #2 doors"
        headers[series_cols[1]] = "Series #3 doors"
    return headers


# ---------------------------------------------------------------------------
# Entry points
# ---------------------------------------------------------------------------

def detect_builder_key(path: Path) -> str:
    name = path.name.lower()
    if "hickory" in name:
        return "hickory"
    if "hobby" in name:
        return "hobby"
    if "glenmont" in name:
        return "glenmont"
    if "pioneer" in name:
        return "pioneer"
    if "gable" in name:
        return "gable"
    with pdfplumber.open(path) as pdf:
        text = "\n".join((page.extract_text() or "") for page in pdf.pages[:2]).lower()
    if "hickory lane" in text:
        return "hickory"
    if "hobby hill" in text:
        return "hobby"
    if "glenmont" in text:
        return "glenmont"
    if "pioneer woodworking" in text or "pw9210" in text:
        return "pioneer"
    if "gable valley" in text or "gvwi" in text:
        return "gable"
    raise ValueError(f"Could not tell which archive-batch 2 builder this PDF is: {path}")


def process_builder_pdf(path: Path, builder_key: str) -> tuple[list[ProcessedRow], dict]:
    spec = builder_by_key(builder_key)
    stats = Stats(source_pages=0)
    with pdfplumber.open(path) as pdf:
        stats.source_pages = len(pdf.pages)
    multiplier = float(spec["multiplier"])
    if builder_key == "hickory":
        rows = _parse_hickory(path, multiplier, stats)
    elif builder_key == "hobby":
        rows = _parse_hobby(path, multiplier, stats)
    elif builder_key == "glenmont":
        rows = _parse_glenmont(path, multiplier, stats)
    elif builder_key == "pioneer":
        rows = _parse_pioneer(path, multiplier, stats)
    elif builder_key == "gable":
        rows = _parse_gable(path, multiplier, stats)
    else:
        raise KeyError(builder_key)
    rows = _dedupe_prose(collapse_blank_rows(rows))
    hits = forbidden_hits(rows)
    if hits:
        raise ValueError(f"{spec['name']} output still has customer-forbidden wording: {hits[:8]}")
    return rows, {
        "builder": spec["name"],
        "key": builder_key,
        "price_list_date": spec["price_list_date"],
        "multiplier": multiplier,
        "passthrough": bool(spec["passthrough"]),
        "source_pages": stats.source_pages,
        "price_rows": stats.price_rows,
        "dropped_unfinished": stats.dropped_unfinished,
        "notes": stats.notes[:12],
        "sections": stats.sections[:40],
    }


def process_path(path: Path) -> tuple[list[ProcessedRow], dict]:
    key = detect_builder_key(path)
    return process_builder_pdf(path, key)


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
