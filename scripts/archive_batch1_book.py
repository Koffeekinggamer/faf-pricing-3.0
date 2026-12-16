"""Archive batch 1 retail sheets → customer ProcessedRows (1.0× pass-through).

All five builders already publish retail prices. Cells pass through as whole
dollars. A non-zero cent amount raises CentsPriceError instead of rounding.

Floor sheets show finished prices only. An unfinished price column is
dropped, and a row or table with no finished price is dropped with it.
Notes that only describe unfinished pricing are dropped. Percent adds stay
percents, and dollar option charges stay as printed.

Meadow Rock inner pages are headed "Wholesale Price List"; those headings are
dropped and the figures are still retail (a finished dresser near $4,984).
Millers Woodshop prints one finished price per wood and a "subtract 10% for
unfinished" note. That note is dropped. Ridgeview and Meadow Rock print
Unfinished and Finished side by side; only the Finished column is kept.

Sources are read at import time and are not committed.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import pdfplumber

from scripts.dealer_book import ProcessedRow, RowKind, collapse_blank_rows

MULTIPLIER = 1.0
PRICE_LIST_DATE = "2026-01-01"

# Distinct from Miller's Furniture, Meadow Lane, Meadow Wood, and Meadowview.
BUILDERS: tuple[dict[str, str], ...] = (
    {
        "key": "barnwood",
        "name": "Barnwood Furniture",
        "layout": "sku",
        "title": "Barnwood Furniture Retail Price List",
    },
    {
        "key": "levis",
        "name": "Levi's Outdoor Furniture",
        "layout": "sku",
        "title": "Levi's Outdoor Furniture Retail Price List",
    },
    {
        "key": "millers",
        "name": "Millers Woodshop",
        "layout": "grid",
        "title": "Millers Woodshop Retail Price List",
    },
    {
        "key": "ridgeview",
        "name": "Ridgeview Woodcraft",
        "layout": "grid",
        "title": "Ridgeview Woodcraft Retail Price List",
    },
    {
        "key": "meadow",
        "name": "Meadow Rock Furniture",
        "layout": "grid",
        "title": "Meadow Rock Furniture Retail Price List",
    },
)

_BUILDER_BY_KEY = {b["key"]: b for b in BUILDERS}

_DASHES = ("\u2013", "\u2014", "\u2012", "\u2015")
_MONEY_RE = re.compile(r"^\$?\d{1,3}(?:,\d{3})*(?:\.\d{2})?$")
_DOLLAR_RE = re.compile(r"\$\d{1,3}(?:,\d{3})*(?:\.\d{2})?")
_NA_RE = re.compile(r"^n/?a$", re.I)
_SKU_RE = re.compile(r"^[A-Z][A-Z0-9]{1,14}(?:-[A-Z0-9]+)*$")
_HARD_DROP_RE = re.compile(
    r"(?:"
    r"\b(?:wholesale|dealers?|discontinued|passwords?|markups?|multipliers?)\b"
    r"|contact\s+us"
    r"|net\s*30"
    r"|days\s+net"
    r"|\bterms\s*:"
    r"|\bfax\b"
    r"|\b(?:phones?|tel|e-?mail)\s*:"
    r"|@"
    r"|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|township\s+road"
    r"|lincolnway"
    r"|swinehart"
    r"|harrison\s+road"
    r"|apple\s+creek"
    r"|\bOH\s+44\d{3}\b"
    r"|holmes\s+printing"
    r"|willis"
    r"|miriam"
    r"|subject\s+to\s+change"
    r"|subtract\s+\d+\s*%\s+for\s+unfinished"
    r"|quality\s+woodworking"
    r"|woodshop\s+llc"
    r"|prices?\s+effective"
    r"|retail\s+price\s+list"
    r"|effective\s+(?:january|20\d\d)"
    r"|electronic\s+file"
    r")",
    re.I,
)
_FORBIDDEN_OUT_RE = re.compile(
    r"\b(?:wholesale|dealers?|costs?|markups?|multipliers?|discontinued|approx\w*|passwords?)\b"
    r"|net\s*30"
    r"|call\s+for"
    r"|contact\s+us"
    r"|[\u2013\u2014]"
    r"|\$\d[\d,]*\.\d"
    r"|\bunfinished\b",
    re.I,
)
_CONTACT_OUT_RE = re.compile(
    r"\b(?:fax|e-?mail)\b|@[a-z0-9.-]+\.[a-z]{2,}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b"
    r"|\bphone\b(?!\s+(?:holder|stand)s?\b)",
    re.I,
)
_HEADER_NOISE = frozenset(
    {
        "item",
        "description",
        "dimensions",
        "dimension",
        "size",
        "inches",
        "inch",
        "in",
        "price",
        "#",
        "no",
        "page",
    }
)
_ADD_RE = re.compile(r"\b(?:adds?|deducts?)\b", re.I)


class CentsPriceError(ValueError):
    """A source price has a non-zero cent amount. Do not round it."""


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
class PricedItem:
    page: int
    section: str
    item: str
    pairs: list[tuple[str, str]] = field(default_factory=list)


def builder_by_key(key: str) -> dict[str, str]:
    try:
        return _BUILDER_BY_KEY[key]
    except KeyError as exc:
        known = ", ".join(_BUILDER_BY_KEY)
        raise KeyError(f"Unknown archive batch builder {key!r} ({known})") from exc


def money_whole_dollars(token: str) -> int | None:
    """Whole dollars for a price token. None when the token is not a price.

    ``$10.00`` and ``1,261.00`` are whole dollars. A fractional cent other
    than ``.00`` raises CentsPriceError.
    """
    text = (token or "").strip()
    if not text or not _MONEY_RE.match(text):
        return None
    if not (text.startswith("$") or "," in text or text.endswith(".00")):
        return None
    body = text[1:] if text.startswith("$") else text
    if "." in body:
        whole, frac = body.split(".", 1)
        if frac != "00":
            raise CentsPriceError(text)
        body = whole
    digits = body.replace(",", "")
    if not digits.isdigit():
        return None
    return int(digits)


def format_dollars(amount: int) -> str:
    return f"${amount:,}"


def format_dollars_in_text(text: str) -> str:
    def repl(match: re.Match[str]) -> str:
        amount = money_whole_dollars(match.group(0))
        if amount is None:
            return match.group(0)
        return format_dollars(amount)

    return _DOLLAR_RE.sub(repl, text)


def polish(text: str) -> str:
    """Customer wording: no approx, no cents, no em/en dashes, no cost."""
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
        .replace("\u2022", "; ")
        .replace("\u00b7", ", ")
        .replace("\u00a0", " ")
    )
    t = re.sub(r"(\d)\s*[\u2013\u2014]\s*(?=\$?\d)", r"\1 to ", t)
    for dash in _DASHES:
        t = t.replace(dash, ", ")
    t = re.sub(r"\bapprox(?:imate)?\.?", "", t, flags=re.I)
    t = re.sub(r"\*\s*approximate\b", "", t, flags=re.I)
    t = re.sub(r"\bcosts?\b", "price", t, flags=re.I)
    t = re.sub(
        r"(?i)(?:^|[;,])\s*[^;,]*\b(?:call(?:\s+for)?|contact\s+us)\b[^;,]*",
        "",
        t,
    )
    t = format_dollars_in_text(t)
    t = re.sub(r"\s+,", ",", t)
    t = re.sub(r",(?:\s*,)+", ", ", t)
    t = re.sub(r"\s{2,}", " ", t)
    t = re.sub(r"\s+([;,])", r"\1", t)
    t = re.sub(r"\(\s*\)", "", t)
    return t.strip(" ,;-")


def should_drop_text(text: str) -> bool:
    raw = (text or "").strip()
    if not raw:
        return True
    if re.fullmatch(r"(?i)meadow rock furniture", raw):
        return True
    if re.fullmatch(r"(?i)(?:retail|january,?|effective|price list)\.?", raw):
        return True
    if re.fullmatch(r"(?i)size in inches\.?", raw):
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


def is_price_token(text: str) -> bool:
    return money_whole_dollars(text) is not None


def is_price_like(text: str) -> bool:
    token = (text or "").strip()
    if is_price_token(token):
        return True
    return bool(_NA_RE.match(token))


def price_cell(text: str) -> str:
    token = (text or "").strip()
    amount = money_whole_dollars(token)
    if amount is not None:
        return format_dollars(amount)
    if _NA_RE.match(token):
        return "n/a"
    return ""


def _bare(text: str) -> str:
    return text.replace(",", "").replace(".", "").strip()


def _join_spaced(toks: list[Tok]) -> list[Tok]:
    """Glue tracking-spaced letters (H i c k o r y, FI NI SH) without gluing words."""
    short_alpha = sum(
        1
        for tok in toks
        if (bare := _bare(tok.text)).isalpha() and 1 <= len(bare) <= 2
    )
    pair_mode = short_alpha >= 6
    alpha = [_bare(tok.text) for tok in toks if _bare(tok.text).isalpha()]
    frag_mode = (
        len(alpha) >= 4
        and len(alpha) == len(toks)
        and all(word.isupper() and 1 <= len(word) <= 8 for word in alpha)
    )
    out: list[Tok] = []
    for tok in toks:
        if out:
            prev = out[-1]
            gap = tok.x0 - prev.x1
            prev_bare = _bare(prev.text)
            this_bare = _bare(tok.text)
            # Glyph boxes overlap the next letter, so a negative x1-gap is normal
            # between real words. Only glue tracked single letters, or a line that
            # is nothing but short letter pairs (FI NI SH IN G).
            dx = tok.x0 - prev.x0
            gap = tok.x0 - prev.x1
            # Fragments of one letterspaced word nearly touch. Real words either
            # overlap by a few points or sit about 2pt apart, so this band
            # does not glue them.
            short_letter = (len(prev_bare) == 1 and prev_bare.isalpha()) or (
                len(this_bare) == 1 and this_bare.isalpha()
            )
            # Two real words of 3+ letters ("and" / "USB") must stay split.
            # Letterspaced scraps are a short piece plus a longer fragment.
            both_frags = (
                prev_bare.isalpha()
                and this_bare.isalpha()
                and len(prev_bare) <= 4
                and len(this_bare) <= 4
                and min(len(prev_bare), len(this_bare)) <= 2
            )
            touching = -0.6 <= gap <= 0.55 and (short_letter or both_frags)
            tracked = (
                0 < dx <= 8
                and len(prev_bare) == 1
                and len(this_bare) == 1
                and prev_bare.isalpha()
                and this_bare.isalpha()
            )
            # BO/OK sit 5pt apart; BOOKCASE/OPTIONS sits ~17pt apart.
            pairs = (
                (pair_mode or frag_mode)
                and 0 <= gap <= 8
                and prev_bare.isalpha()
                and this_bare.isalpha()
                and 1 <= len(prev_bare) <= 8
                and 1 <= len(this_bare) <= 8
                and (not frag_mode or (prev_bare.isupper() and this_bare.isupper()))
            )
            if (touching or tracked or pairs) and not is_price_like(prev.text) and not is_price_like(tok.text):
                out[-1] = Tok(prev.text + tok.text, prev.x0, tok.x1, prev.top)
                continue
        out.append(tok)
    return out


def _words_from_page(page) -> list[dict]:
    """Split on real space characters.

    Several of these sheets draw a space whose box overlaps the letters, so
    pdfplumber's gap-based word grouping glues ``For Dimmer`` into one token.
    Letterspaced headings still come out as single letters and ``_join_spaced``
    puts them back together.
    """
    chars = list(page.chars or [])
    if not chars:
        return page.extract_words(use_text_flow=False, keep_blank_chars=False) or []
    chars.sort(key=lambda c: (float(c["top"]), float(c["x0"]), c["text"] == " "))
    lines: list[list[dict]] = []
    for char in chars:
        if lines and abs(float(char["top"]) - float(lines[-1][0]["top"])) <= 2.0:
            lines[-1].append(char)
        else:
            lines.append([char])
    words: list[dict] = []
    for line in lines:
        line.sort(key=lambda c: (float(c["x0"]), c["text"] == " "))
        buf: list[dict] = []

        def flush() -> None:
            if not buf:
                return
            text = "".join(c["text"] for c in buf).strip()
            if text:
                words.append(
                    {
                        "text": text,
                        "x0": min(float(c["x0"]) for c in buf),
                        "x1": max(float(c["x1"]) for c in buf),
                        "top": min(float(c["top"]) for c in buf),
                    }
                )
            buf.clear()

        for char in line:
            if char["text"] == " " or char["text"] == "\n":
                flush()
                continue
            if not str(char["text"]).strip():
                continue
            # A real word break is a positive gap. These fonts' letter boxes
            # overlap, so an intra-word step has a negative gap. 2pt is wider
            # than that overlap and narrower than the smallest word space.
            if buf and float(char["x0"]) - float(buf[-1]["x1"]) > 2.0:
                flush()
            buf.append(char)
        flush()
    return words


def _cluster_lines(words: list[dict], y_tol: float = 2.6) -> list[list[Tok]]:
    ordered = sorted(words, key=lambda w: (float(w["top"]), float(w["x0"])))
    lines: list[list[Tok]] = []
    anchors: list[float] = []
    for word in ordered:
        text = str(word.get("text") or "").strip()
        if not text:
            continue
        top = float(word["top"])
        tok = Tok(text, float(word["x0"]), float(word["x1"]), top)
        if lines and top - anchors[-1] <= y_tol:
            lines[-1].append(tok)
        else:
            lines.append([tok])
            anchors.append(top)
    cleaned: list[list[Tok]] = []
    for line in lines:
        line.sort(key=lambda t: t.x0)
        joined = _repair_wood_tokens(_join_spaced(line))
        if _is_garbage(joined):
            continue
        cleaned.append(joined)
    return cleaned


def _finish_role(text: str) -> str:
    """``unfinished``, ``finished``, or ``""``.

    ``Unf`` / ``Unfinish.`` and ``Fin`` are the short labels these sheets
    print over a price. ``Finishing`` is not a price-column label.
    """
    low = re.sub(r"[^a-z]", "", (text or "").lower())
    if low in {"unf", "unfin", "unfinish", "unfinished"}:
        return "unfinished"
    if low in {"fin", "finished"}:
        return "finished"
    return ""


def _is_garbage(toks: list[Tok]) -> bool:
    if not toks:
        return True
    if any(is_price_like(t.text) for t in toks):
        return False
    # ``Unf Fin`` is only three letters, which the scrap filter would drop.
    # The price under ``Fin`` is the finished price, so the band has to stay.
    if any(_finish_role(t.text) for t in toks):
        return False
    singles = sum(1 for t in toks if len(t.text.strip(".,")) <= 1)
    if singles >= 8 and singles / len(toks) > 0.55:
        return True
    # Rotated margin text (address, "Pricing") lands as overlapping scraps
    # such as "Ro ad d" and "cu ri ci". A real wood or H/W/D line does not.
    cores = [re.sub(r"[^A-Za-z0-9]", "", t.text) for t in toks]
    cores = [core for core in cores if core]
    if not cores or any(len(core) > 3 for core in cores):
        return False
    letters = {core.lower() for core in cores}
    if letters <= {"h", "w", "d"}:
        return False
    if letters & (_WOOD_WORD_SET | {"add", "rail", "rails", "flat", "mpl", "elm"}):
        return False
    return True


def _line_text(toks: list[Tok]) -> str:
    return " ".join(t.text for t in toks)


def _line_top(toks: list[Tok]) -> float:
    return min(t.top for t in toks)


def _pdf_lines(path: Path) -> list[tuple[int, list[list[Tok]]]]:
    pages: list[tuple[int, list[list[Tok]]]] = []
    with pdfplumber.open(path) as pdf:
        for index, page in enumerate(pdf.pages, start=1):
            pages.append((index, _cluster_lines(_words_from_page(page))))
    return pages


def detect_builder_key(path: Path) -> str:
    with pdfplumber.open(path) as pdf:
        chunks: list[str] = []
        for page in pdf.pages[:2]:
            chunks.append(page.extract_text() or "")
    text = "\n".join(chunks)
    low = text.lower()
    if "lincolnway" in low or "hat-3854" in low:
        return "barnwood"
    if "swinehart" in low or "ahbc2400" in low:
        return "levis"
    if "township road 661" in low or ("miller" in low and "lazy susan" in low):
        return "millers"
    if "ridge view" in low or "6464 harrison" in low:
        return "ridgeview"
    if "meadow rock" in low or "apple creek" in low:
        return "meadow"
    raise ValueError(f"Could not tell which archive-batch builder this PDF is: {path}")


def _is_add_line(text: str) -> bool:
    return bool(_ADD_RE.search(text))


def _is_addon_note(text: str) -> bool:
    """``add $11`` or ``deduct 10%``. A column headed ``Add`` is not a note."""
    if not _is_add_line(text):
        return False
    return bool(
        re.search(
            r"(?i)\b(?:adds?|deducts?)\b\s*[$%]?\s*\d"
            r"|\d[^A-Za-z]{0,8}\b(?:adds?|deducts?)\b",
            text,
        )
    )


# Whole species words. Longer names are listed first so "hickory" wins over "hi".
_WOOD_WORDS: tuple[str, ...] = (
    "unfinished",
    "finished",
    "hickory",
    "cherry",
    "walnut",
    "wormy",
    "rustic",
    "maple",
    "qswo",
    "brown",
    "white",
    "hard",
    "pine",
    "ash",
    "elm",
    "oak",
    "sap",
)
_WOOD_WORD_SET = frozenset(_WOOD_WORDS)


def _is_one_wood(text: str) -> bool:
    """A species word, optionally with trailing punctuation. Digits stay separate."""
    if not re.fullmatch(r"[A-Za-z]+[,.;:]*", text or ""):
        return False
    core = re.sub(r"[^A-Za-z]", "", text)
    return core.lower() in _WOOD_WORD_SET


def _segment_woods(text: str) -> list[str] | None:
    """Split RusticCherry into Rustic + Cherry. A single species stays whole."""
    match = re.match(r"^([A-Za-z]+)([^A-Za-z]*)$", text or "")
    if not match:
        return None
    core, punct = match.group(1), match.group(2)
    low = core.lower()
    parts: list[str] = []
    index = 0
    words = sorted(_WOOD_WORDS, key=len, reverse=True)
    while index < len(low):
        found = next((word for word in words if low.startswith(word, index)), None)
        if not found:
            return None
        parts.append(core[index : index + len(found)])
        index += len(found)
    if len(parts) < 2:
        return None
    if punct:
        parts[-1] = parts[-1] + punct
    return parts


def _split_runon_wood(text: str) -> str:
    """Put spaces back into run-together species names."""
    if not text or not re.search(r"[A-Za-z]", text) or is_price_like(text):
        return text
    spaced = re.sub(
        r"\.(?=(?:Maple|Cherry|Oak|Hickory|Walnut|Elm|Ash|QSWO|Pine))",
        ". ",
        text or "",
        flags=re.I,
    )

    def piece(bit: str) -> str:
        parts = _segment_woods(bit)
        return " ".join(parts) if parts else bit

    if "," in spaced:
        chunks = re.split(r"(,)", spaced)
        built: list[str] = []
        for chunk in chunks:
            built.append(", " if chunk == "," else piece(chunk))
        joined = "".join(built)
        joined = re.sub(r"\s+,", ",", joined)
        joined = re.sub(r",(?=\S)", ", ", joined)
        return re.sub(r"\s{2,}", " ", joined).strip()
    return piece(spaced)


def _repair_wood_tokens(toks: list[Tok]) -> list[Tok]:
    """Rejoin Rus/tic and split RusticCherry. Real word spaces stay put."""
    merged: list[Tok] = []
    for tok in toks:
        if (
            merged
            and not is_price_like(tok.text)
            and not is_price_like(merged[-1].text)
        ):
            prev = merged[-1]
            gap = tok.x0 - prev.x1
            concat = prev.text + tok.text
            one = _is_one_wood(concat)
            multi = _segment_woods(concat) is not None
            if one and -1.0 <= gap <= 4.0:
                merged[-1] = Tok(concat, prev.x0, tok.x1, prev.top)
                continue
            # Touching letters of two species (HickoryElm), not a real gap.
            if multi and -1.0 <= gap <= 0.8:
                merged[-1] = Tok(concat, prev.x0, tok.x1, prev.top)
                continue
        merged.append(tok)
    repaired: list[Tok] = []
    for tok in merged:
        if is_price_like(tok.text) or not re.search(r"[A-Za-z]", tok.text):
            repaired.append(tok)
            continue
        text = _split_runon_wood(tok.text)
        repaired.append(tok if text == tok.text else Tok(text, tok.x0, tok.x1, tok.top))
    return repaired


def _is_option_price(tok: Tok, line: list[Tok]) -> bool:
    """The amount in ``add $11`` or ``deduct $30``, not a column price."""
    ordered = sorted(line, key=lambda t: t.x0)
    index = next(i for i, item in enumerate(ordered) if item is tok)
    if index == 0:
        return False
    prev = ordered[index - 1].text.lower().strip(".,:;")
    return prev in {"add", "adds", "deduct", "deducts"}


def _bare_right_price(tok: Tok, line: list[Tok]) -> bool:
    """``362`` sitting to the right of ``2,438.00`` is a price. A size on the left is not."""
    if not re.fullmatch(r"\d{2,4}", tok.text or ""):
        return False
    if int(tok.text) < 40:
        return False
    moneys = [t for t in line if is_price_token(t.text) and t is not tok]
    if len(moneys) < 2:
        return False
    return tok.x0 >= max(t.x0 for t in moneys)


def _column_price_tokens(line: list[Tok]) -> list[Tok]:
    return [
        t
        for t in line
        if (is_price_like(t.text) and not _is_option_price(t, line)) or _bare_right_price(t, line)
    ]


def _split_band_tail(line: list[Tok]) -> tuple[list[Tok], str]:
    """``Flat w/Rail • 10\" to 24\" flats...`` keeps the band and detaches the sentence."""
    ordered = sorted(line, key=lambda t: t.x0)
    if len(ordered) < 6:
        return line, ""
    bandish = _line_text(ordered[:6]).lower()
    if bandish.count("flat") + bandish.count("w/rail") < 2 and not any(
        tok.text.lower().strip(".:") in {"unf", "unfinished", "fin", "finished"} for tok in ordered[:8]
    ):
        return line, ""
    cut: int | None = None
    for index, tok in enumerate(ordered):
        if index < 3:
            continue
        gap = tok.x0 - ordered[index - 1].x1
        if tok.text in {"•", "·"}:
            cut = index
            break
        if gap > 24 and not re.match(r"(?i)(?:flats?|w/rail|unf\w*|fin\w*)$", tok.text):
            tail_text = _line_text(ordered[index:])
            if re.search(r"\b(?:price|flats|box|larger|includes|required)\b", tail_text, re.I):
                cut = index
                break
    if cut is None:
        return line, ""
    head = [tok for tok in ordered[:cut] if tok.text not in {"•", "·"}]
    tail = [tok for tok in ordered[cut:] if tok.text not in {"•", "·"}]
    note = polish(_line_text(tail))
    if not head or not note:
        return line, ""
    return head, note


def _split_trailing_note(line: list[Tok]) -> tuple[list[Tok], str]:
    """Pull ``1-per box, add $2`` off the right of a real price row."""
    prices = _column_price_tokens(line)
    if len(prices) < 2:
        return line, ""
    last_x = max(t.x1 for t in prices)
    tail = [t for t in line if t.x0 > last_x + 12]
    if not tail:
        return line, ""
    note = polish(_line_text(tail))
    tail_ids = {id(t) for t in tail}
    kept = [t for t in line if id(t) not in tail_ids]
    return kept, note


def _is_item_wrap(text: str) -> bool:
    """A size line that continues on the next row (``30\" Barstool w/``)."""
    cleaned = polish(text).strip()
    if not cleaned or len(cleaned) > 48 or _is_add_line(cleaned):
        return False
    return bool(re.search(r"(?i)(?:w/|with|&)$", cleaned))


def _over_prices(line: list[Tok], centers: list[float]) -> bool:
    if not centers or not line:
        return False
    return all(tok.mid >= centers[0] - 20 for tok in line)


def _generic_headers(headers: list[str]) -> bool:
    return bool(headers) and all(re.fullmatch(r"Price(?: \(\d+\))?", header) for header in headers)


def _looks_like_sku(token: str) -> bool:
    text = token.strip().strip("*")
    if not _SKU_RE.match(text):
        return False
    if text in {"ITEM", "PRICE", "NOTE", "NOTES", "ADD", "TABLE", "CHAIR"}:
        return False
    return any(ch.isdigit() for ch in text) or len(text) <= 12


def _section_from_header(text: str) -> str:
    cleaned = polish(text)
    cleaned = cleaned.replace("#", " ")
    cleaned = re.sub(r"(?i)\bitem\b", "", cleaned)
    cleaned = re.sub(r"(?i)\bprices?\b", "", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -/,;:")
    if cleaned.lower() in {"note", "notes", "options", "option"}:
        return cleaned.title()
    return cleaned


def _column_split(lines: list[list[Tok]], page_width: float) -> list[list[list[Tok]]]:
    """Split a side-by-side price list at the vertical gutter.

    Price centers are a poor guide: the left column's price sits only a few
    points left of the right column's SKU. A real gutter is an x that almost
    no glyph crosses, with plenty of text on both sides.
    """
    if page_width <= 0 or len(lines) < 8:
        return [lines]
    price_mids = sorted(
        tok.mid for line in lines for tok in line if is_price_token(tok.text)
    )
    if len(price_mids) < 8:
        return [lines]

    # The right column begins at a second band of SKUs. Splitting just left of
    # that band keeps each column's price with its own item. A gap inside a
    # column (between the SKU and its description) is not a column break.
    sku_x = sorted(
        tok.x0
        for line in lines
        for tok in line
        if _looks_like_sku(tok.text.strip("*")) and any(ch.isdigit() for ch in tok.text)
    )
    split: float | None = None
    if len(sku_x) >= 6:
        gap_at = max(
            ((b - a, b) for a, b in zip(sku_x, sku_x[1:])),
            default=None,
        )
        if gap_at and gap_at[0] >= 70:
            candidate = gap_at[1] - 4.0
            left_prices = sum(1 for mid in price_mids if mid < candidate)
            right_prices = len(price_mids) - left_prices
            if left_prices >= 6 and right_prices >= 6:
                split = candidate
    if split is None:
        return [lines]
    left_lines: list[list[Tok]] = []
    right_lines: list[list[Tok]] = []
    for line in lines:
        left = [t for t in line if t.mid < split]
        right = [t for t in line if t.mid >= split]
        if left:
            left_lines.append(left)
        if right:
            right_lines.append(right)
    if len(left_lines) < 4 or len(right_lines) < 4:
        return [lines]
    return [left_lines, right_lines]


_SKU_HEADER = ["Item", "Description", "Price"]


def _parse_sku_column(
    lines: list[list[Tok]],
    *,
    page: int,
    section: str,
    items: list[PricedItem],
    rows: list[ProcessedRow],
    header_open: list[bool],
) -> str:
    """Walk one column. Returns the section still open at the bottom."""
    pending_section = ""
    last_item_index: int | None = None

    def emit_section(name: str) -> None:
        nonlocal pending_section
        title = _section_from_header(name)
        if not title or should_drop_text(title):
            pending_section = ""
            return
        if title == section or title == pending_section:
            return
        pending_section = title

    def ensure_header() -> None:
        nonlocal section, pending_section
        if pending_section:
            section = pending_section
            rows.append(ProcessedRow(RowKind.SECTION, [section]))
            pending_section = ""
            header_open[0] = False
        if not header_open[0]:
            rows.append(ProcessedRow(RowKind.WIDE, list(_SKU_HEADER)))
            header_open[0] = True

    for line in lines:
        raw = _line_text(line)
        if should_drop_text(raw):
            continue
        prices = [t for t in line if is_price_token(t.text)]
        text = polish(raw)
        if not text:
            continue
        if prices and (_is_add_line(raw) or not _looks_like_sku(line[0].text.strip("*"))):
            # An add-on note is not a new table. Opening a header here leaves
            # an empty Item/Description/Price band above the note.
            header_open[0] = False
            last_item_index = None
            prose = polish(raw)
            if prose:
                rows.append(ProcessedRow(RowKind.PROSE, [prose]))
            continue
        if prices:
            ensure_header()
            amount = money_whole_dollars(prices[-1].text)
            assert amount is not None
            middle = [
                t.text
                for t in line[1:]
                if t is not prices[-1] and not is_price_token(t.text)
            ]
            desc = polish(" ".join(middle))
            sku = line[0].text.strip().strip("*")
            rows.append(ProcessedRow(RowKind.WIDE, [sku, desc, format_dollars(amount)]))
            items.append(
                PricedItem(
                    page=page,
                    section=section,
                    item=f"{sku} {desc}".strip(),
                    pairs=[("Price", format_dollars(amount))],
                )
            )
            last_item_index = len(rows) - 1
            continue
        first_word = text.split()[0].strip("*-.,") if text.split() else ""
        starts_section = first_word.isupper() and len(first_word) >= 4
        if last_item_index is not None and len(text) < 90 and not text.isupper() and not starts_section:
            prev = rows[last_item_index]
            prev.cells[1] = polish(f"{prev.cells[1]} {text}")
            if items:
                items[-1].item = polish(f"{items[-1].item} {text}")
            continue
        if _is_add_line(text) or text.lower().startswith("priced "):
            rows.append(ProcessedRow(RowKind.PROSE, [text]))
            header_open[0] = False
            last_item_index = None
            continue
        if len(text) <= 64:
            emit_section(raw)
            last_item_index = None
            continue
        ensure_header()
        rows.append(ProcessedRow(RowKind.PROSE, [text]))
        header_open[0] = False
        last_item_index = None
    return section


def _parse_sku_pages(path: Path, title: str) -> tuple[list[ProcessedRow], dict]:
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    items: list[PricedItem] = []
    section = ""
    header_open = [False]
    source_pages = 0
    with pdfplumber.open(path) as pdf:
        source_pages = len(pdf.pages)
        for index, page in enumerate(pdf.pages, start=1):
            lines = _cluster_lines(_words_from_page(page))
            for column in _column_split(lines, float(page.width)):
                section = _parse_sku_column(
                    column,
                    page=index,
                    section=section,
                    items=items,
                    rows=rows,
                    header_open=header_open,
                )
    stats = {
        "source_pages": source_pages,
        "items": items,
        "price_rows": len(items),
        "price_rows_before": len(items),
        "dropped_unfinished": [],
    }
    return _scrub_customer_rows(collapse_blank_rows(rows)), stats


def _noise_header(text: str, line_has_size_labels: bool) -> bool:
    token = text.strip(" .:;#").lower()
    if token in _HEADER_NOISE:
        return True
    if line_has_size_labels and token in {"w", "d", "h"}:
        return True
    return False


_SPECIES_RE = re.compile(
    r"(?i)\b(?:oaks?|maples?|cherr(?:y|ies)|hickory|walnuts?|elms?|ash|pines?"
    r"|unfin(?:ished)?|finish(?:ed)?|qswo|rustic|wormy|sap)(?-i:(?![a-z]))"
)


def _is_species_line(line: list[Tok]) -> bool:
    return bool(_SPECIES_RE.search(_line_text(line)))


def _spans_price_columns(line: list[Tok], centers: list[float]) -> bool:
    """A species band spread across the price columns, not a short title."""
    if not centers:
        return False
    over = [tok for tok in line if tok.mid >= centers[0] - 30]
    return len(over) >= 3


def _is_wood_header_line(line: list[Tok]) -> bool:
    """Species stacked over the price columns, not a sentence that mentions a wood."""
    text = _line_text(line)
    if _is_add_line(text) or not _is_species_line(line):
        return False
    words = re.findall(r"[A-Za-z0-9/]+", text)
    if not words or len(words) > 16:
        return False
    hits = sum(1 for word in words if _SPECIES_RE.search(word))
    return hits >= 1 and hits * 2 >= len(words)


def _is_unf_fin_band(line: list[Tok]) -> bool:
    hits = 0
    for tok in line:
        low = tok.text.lower().strip(".:")
        if low in {"unf", "unfinish", "unfinished", "fin", "finished"}:
            hits += 1
    return hits >= 2


def _unique_headers(headers: list[str]) -> list[str]:
    used: dict[str, int] = {}
    unique: list[str] = []
    for header in headers:
        text = header or "Price"
        count = used.get(text, 0) + 1
        used[text] = count
        unique.append(text if count == 1 else f"{text} ({count})")
    return unique


def _roles_from_finish_marks(
    marks: list[tuple[float, str]], centers: list[float]
) -> list[str]:
    """Match price centers to an Unf/Fin band that sat above an earlier table.

    Drawer-unit grids reuse the collection's finish labels, which the first
    table on the page already consumed.
    """
    roles: list[str] = []
    for center in centers:
        if not marks:
            roles.append("")
            continue
        x0, role = min(marks, key=lambda pair: abs(pair[0] - center))
        roles.append(role if abs(x0 - center) <= 46 else "")
    return roles


def _finish_roles_for_centers(
    header_lines: list[list[Tok]], centers: list[float]
) -> list[str]:
    """Finish role of each price center, from the Unf/Fin band above it.

    A wide ``Finished`` word is assigned by its left edge so it does not
    claim the next pair's unfinished column.
    """
    tokens: list[tuple[float, str]] = []
    for line in header_lines:
        for tok in line:
            role = _finish_role(tok.text)
            if role:
                tokens.append((tok.x0, role))
    return _roles_from_finish_marks(tokens, centers)


def _role_from_header(header: str) -> str:
    """Finish role written into a stacked header. Both words is mixed."""
    found: list[str] = []
    for line in (header or "").split("\n"):
        role = _finish_role(line)
        if role:
            found.append(role)
            continue
        for word in re.findall(r"[A-Za-z.]+", line):
            role = _finish_role(word)
            if role:
                found.append(role)
    if not found:
        return ""
    if "unfinished" in found and "finished" in found:
        return "mixed"
    return found[-1]


def _finished_column_indexes(centers: list[float], roles: list[str]) -> list[int]:
    """Price columns to keep. Unfinished columns drop.

    A blank column sitting immediately left of a finished column is that
    column's unfinished twin (the short ``Unf`` label was not on this
    header). A column already marked finished stays.
    """
    roles = list(roles) + [""] * max(0, len(centers) - len(roles))
    for fin_i, role in enumerate(roles):
        if role != "finished":
            continue
        left = [i for i in range(fin_i) if centers[i] < centers[fin_i]]
        if not left:
            continue
        left_i = max(left, key=lambda i: centers[i])
        gap = centers[fin_i] - centers[left_i]
        if not roles[left_i] and 16 <= gap <= 80:
            roles[left_i] = "unfinished"
    return [i for i, role in enumerate(roles) if role != "unfinished"]


def _header_without_unfinished(header: str) -> str:
    """Wood and Finished labels stay. The word unfinished does not."""
    base = re.sub(r" \(\d+\)$", "", header or "")
    kept: list[str] = []
    for line in base.split("\n"):
        if _finish_role(line) == "unfinished":
            continue
        line = re.sub(r"(?i)\bunfinished\b", "", line)
        line = re.sub(r"\s{2,}", " ", line).strip(" ,;/")
        if line:
            kept.append(line)
    return "\n".join(kept)


_FINISH_BANNER_WORD = frozenset(
    {
        "w",
        "d",
        "h",
        "unf",
        "fin",
        "unfinish",
        "unfinished",
        "finished",
        "size",
        "in",
        "inches",
    }
)


def _is_finish_banner_text(text: str) -> bool:
    words = re.findall(r"[A-Za-z]+", text or "")
    return bool(words) and all(word.lower() in _FINISH_BANNER_WORD for word in words)


def _prose_without_unfinished(text: str) -> str:
    """Drop a note that is only about unfinished pricing. Percent and dollar adds stay."""
    if not text:
        return ""
    if not re.search(r"(?i)\bunfinished\b", text):
        return text
    if re.search(
        r"(?i)(?:subtract|deduct|less)\s+\d+\s*%.*\bunfinished\b"
        r"|\bunfinished\b.*\d+\s*%"
        r"|\bfor\s+unfinished\b",
        text,
    ):
        # A discount that exists only to name unfinished pricing.
        other = re.sub(
            r"(?i)\b(?:subtract|deduct|less|for|unfinished|unfinish|prices?|using|oak)\b",
            " ",
            text,
        )
        other = re.sub(r"\d+\s*%", " ", other)
        if not re.search(r"[A-Za-z]{4,}", other):
            return ""
    cleaned = re.sub(r"(?i)\bunfinished\b", "", text)
    cleaned = re.sub(r"\s{2,}", " ", cleaned)
    cleaned = re.sub(r"\s+([,;])", r"\1", cleaned)
    return cleaned.strip(" ,;/-")


def _scrub_customer_rows(rows: list[ProcessedRow]) -> list[ProcessedRow]:
    """The floor sheet must not contain the word unfinished."""
    cleaned: list[ProcessedRow] = []
    for pr in rows:
        if pr.kind == RowKind.PROSE:
            text = _prose_without_unfinished(str(pr.cells[0]) if pr.cells else "")
            if not text or _is_finish_banner_text(text):
                continue
            cleaned.append(ProcessedRow(RowKind.PROSE, [text]))
            continue
        cells: list[str] = []
        for cell in pr.cells:
            text = str(cell)
            if re.search(r"(?i)\bunfinished\b", text):
                text = _header_without_unfinished(text)
            cells.append(text)
        if pr.kind == RowKind.WIDE and cells and cells[0] == "Item":
            cells = [cell if cell else "Price" for cell in cells]
        if pr.kind == RowKind.SECTION and cells and not cells[0].strip():
            continue
        cleaned.append(ProcessedRow(pr.kind, cells))
    return cleaned


def _is_note_line(line: list[Tok]) -> bool:
    """A sentence under the wood names, not a compact wood or Flat/Unfinished band."""
    if _is_wood_header_line(line) or _is_unf_fin_band(line):
        return False
    text = _line_text(line)
    if len(text) <= 60 and len(text.split()) <= 10:
        return False
    return bool(
        re.search(
            r"\b(?:with|per|for|and|the|high|under|required|includes|beneath|available|clearance)\b",
            text,
            re.I,
        )
    ) or len(text) > 90


def _is_wood_list(text: str) -> bool:
    """``Rustic Hickory, Rustic QSWO`` is a column band, not a section title."""
    return _mostly_species(text) and ("," in text or len(text.split()) >= 4)


def _mostly_species(text: str) -> bool:
    words = re.findall(r"[A-Za-z]{2,}", text)
    if len(words) < 2:
        return False
    hits = sum(1 for word in words if _SPECIES_RE.search(word))
    return hits >= 2 and hits >= len(words) - 1


def _header_lines_near(pending: list[list[Tok]], price_top: float) -> list[list[Tok]]:
    kept: list[list[Tok]] = []
    for line in pending:
        if _is_note_line(line):
            continue
        gap = price_top - _line_top(line)
        if gap < 0:
            continue
        # Wood names sit above a size note. 80pt misses that stack.
        if (_is_wood_header_line(line) or _is_unf_fin_band(line) or _is_size_banner(line)) and gap <= 180:
            kept.append(line)
        elif gap <= 80:
            kept.append(line)
    return kept


def _column_centers(lines: list[list[Tok]]) -> list[float]:
    xs: list[float] = []
    for line in lines:
        for tok in _column_price_tokens(line):
            xs.append(tok.mid)
    xs.sort()
    bands: list[list[float]] = []
    for x in xs:
        if not bands or x - bands[-1][-1] > 16:
            bands.append([x])
        else:
            bands[-1].append(x)
    return [sum(b) / len(b) for b in bands]


def _is_grid_line(line: list[Tok]) -> bool:
    """A price row. ``add $11`` notes are not rows; a row may still end with one."""
    raw = _line_text(line)
    if should_drop_text(raw):
        return False
    prices = _column_price_tokens(line)
    if len(prices) >= 2:
        return True
    if _is_add_line(raw) or len(prices) != 1:
        return False
    last = prices[0]
    trailing = [t for t in line if t.x0 > last.x1 + 2 and not is_price_like(t.text)]
    return not trailing


def _coverage(tok: Tok, siblings: list[Tok], cap: float = 58.0) -> tuple[float, float]:
    ordered = sorted(siblings, key=lambda t: t.x0)
    index = ordered.index(tok)
    left = tok.x0 - cap
    right = tok.x1 + cap
    if index > 0:
        prev = ordered[index - 1]
        left = max(left, (prev.x1 + tok.x0) / 2.0)
    if index + 1 < len(ordered):
        nxt = ordered[index + 1]
        right = min(right, (tok.x1 + nxt.x0) / 2.0)
    return left, right


def _size_word(text: str) -> bool:
    return text.strip(" .:;#").lower() in {"size", "in", "inches", "inch"}


def _strip_size_words(line: list[Tok]) -> list[Tok]:
    return [tok for tok in line if not _size_word(tok.text)]


def _is_size_banner(line: list[Tok]) -> bool:
    """``Size in Inches`` plus, sometimes, the wood that shares that row."""
    if not any(_size_word(tok.text) for tok in line):
        return False
    rest = _strip_size_words(line)
    if not rest:
        return True
    if len(rest) > 6:
        return False
    return (
        _is_wood_header_line(rest)
        or _mostly_species(_line_text(rest))
        or _is_species_line(rest)
    )


def _phrase_columns(x0: float, x1: float, centers: list[float]) -> list[int]:
    """Columns this label belongs on.

    A species between an Unfinished/Finished pair (or Flat and w/Rail) is close
    to both prices, so it labels both. A label that sits on one price, even if
    its box nearly touches the next price, stays on that one column. A banner
    that covers three or more prices is a title, not a column name.
    """

    def dist(center: float) -> float:
        if x0 <= center <= x1:
            return 0.0
        if center < x0:
            return x0 - center
        return center - x1

    scored = [(dist(center), index) for index, center in enumerate(centers)]
    hits = [(gap, index) for gap, index in scored if gap <= 22.0]
    if not hits:
        return []
    inside = [index for gap, index in hits if gap == 0.0]
    if len(inside) > 2:
        return []
    if len(hits) == 1:
        return [hits[0][1]]
    nearest = min(gap for gap, _index in hits)
    close = [index for gap, index in hits if gap - nearest <= 16.0]
    close.sort()
    if len(close) == 2 and close[1] == close[0] + 1:
        return close
    if len(close) == 1:
        return close
    best = min(hits, key=lambda pair: (pair[0], pair[1]))
    return [best[1]]


def _stack_header(labels: list[str]) -> str:
    """One species per line. ``on Glass`` stays with the line above it."""
    merged: list[str] = []
    for label in labels:
        if merged and re.match(r"(?i)on\b", label):
            merged[-1] = f"{merged[-1]} {label}"
        elif merged and re.fullmatch(r"(?i)maple,?", label) and re.search(r"(?i)\bbrown,?\s*$", merged[-1]):
            # "Brown" on one row and "Maple" on the next are one species.
            merged[-1] = re.sub(r",?\s*$", "", merged[-1]) + " Maple"
        else:
            merged.append(label)
    return "\n".join(merged).strip()


def _headers_for_centers(
    header_lines: list[list[Tok]], centers: list[float]
) -> list[str]:
    buckets: list[list[tuple[float, str]]] = [[] for _ in centers]
    for line in header_lines:
        raw = _line_text(line)
        if should_drop_text(raw) or _is_grid_line(line) or _is_addon_note(raw):
            continue
        if (
            _looks_like_heading(polish(raw))
            and not _is_species_line(line)
            and not _is_unf_fin_band(line)
        ):
            continue
        has_size = any(t.text.strip(".:") in {"W", "D", "H"} for t in line) and any(
            t.text.lower().startswith("unf") or t.text.lower().startswith("fin") for t in line
        )
        useful = [
            t
            for t in line
            if not is_price_like(t.text) and not _noise_header(t.text, has_size) and not _size_word(t.text)
        ]
        if not useful:
            continue
        # "Br." and "Maple" are one wood name. Join tokens that sit together
        # before deciding which price columns they cover.
        def _unf_fin_word(text: str) -> bool:
            low = text.lower().strip(".:")
            return low in {"unf", "unfinish", "unfinished", "fin", "finished"}

        phrases: list[list[Tok]] = []
        for tok in useful:
            # "Unfinished" is wide enough to touch the next pair's "Finished".
            # Keep each of those words in its own column.
            glued = (
                phrases
                and not _unf_fin_word(tok.text)
                and not _unf_fin_word(phrases[-1][-1].text)
                and tok.x0 - phrases[-1][-1].x1 <= 10
            )
            if glued:
                phrases[-1].append(tok)
            else:
                phrases.append([tok])
        for phrase in phrases:
            label = polish(" ".join(t.text for t in phrase)).strip(" ,;")
            if not label or _noise_header(label, False) or _size_word(label):
                continue
            if len(label) > 64 and not _mostly_species(label):
                continue
            if _is_addon_note(label):
                continue
            if re.fullmatch(r"(?i)adds?", label):
                label = "Add"
            low = label.lower().rstrip(".")
            if low in {"unf", "unfinish", "unfinished"}:
                label = "Unfinished"
            elif low in {"fin", "finished"}:
                label = "Finished"
            x0 = phrase[0].x0
            x1 = phrase[-1].x1
            top = phrase[0].top
            # "Finished" is a wide word. A pad from its right edge lands on the
            # next pair's Unfinished column, so these two words use the left edge.
            if label in {"Unfinished", "Finished"}:
                nearest = min(range(len(centers)), key=lambda i: abs(centers[i] - x0))
                if abs(centers[nearest] - x0) <= 24:
                    buckets[nearest].append((top, label))
                continue
            for index in _phrase_columns(x0, x1, centers):
                buckets[index].append((top, label))
    headers: list[str] = []
    for bucket in buckets:
        seen: list[str] = []
        for _top, label in sorted(bucket, key=lambda pair: pair[0]):
            if label not in seen:
                seen.append(label)
        # Species first, Unfinished/Finished last.
        tail = [s for s in seen if s in {"Unfinished", "Finished"}]
        head = [s for s in seen if s not in {"Unfinished", "Finished"}]
        text = _stack_header(head + tail)
        headers.append(text or "Price")
    used: dict[str, int] = {}
    unique: list[str] = []
    for header in headers:
        count = used.get(header, 0) + 1
        used[header] = count
        unique.append(header if count == 1 else f"{header} ({count})")
    return unique


def _left_label(line: list[Tok], first_center: float, skip: set[int] | None = None) -> str:
    skipped = skip or set()
    parts = [
        t.text
        for t in line
        if id(t) not in skipped and t.mid < first_center - 12 and not is_price_like(t.text)
    ]
    return polish(" ".join(parts))


def _dimension_token(text: str) -> bool:
    return bool(re.fullmatch(r"\d{1,3}(?:/\d+)?\"?", (text or "").strip()))


def _size_anchors(header_lines: list[list[Tok]], first_center: float) -> list[float]:
    """X centers of the W / D / H labels that sit left of the prices."""
    mids: list[float] = []
    for line in header_lines:
        for tok in line:
            if tok.text.strip(".:") in {"W", "D", "H"} and tok.x1 < first_center - 4:
                mids.append(tok.mid)
    mids.sort()
    anchors: list[float] = []
    for mid in mids:
        if not anchors or mid - anchors[-1] > 8:
            anchors.append(mid)
        else:
            anchors[-1] = (anchors[-1] + mid) / 2.0
    return anchors


def _row_size(line: list[Tok], anchors: list[float]) -> tuple[str, set[int]]:
    if not anchors:
        return "", set()
    groups: dict[int, list[Tok]] = {}
    used: set[int] = set()
    for tok in line:
        if is_price_like(tok.text) or not _dimension_token(tok.text):
            continue
        nearest = min(range(len(anchors)), key=lambda i: abs(anchors[i] - tok.mid))
        if abs(anchors[nearest] - tok.mid) > 16:
            continue
        groups.setdefault(nearest, []).append(tok)
        used.add(id(tok))
    parts: list[str] = []
    for index in sorted(groups):
        bits = [
            tok.text.replace('"', "")
            for tok in sorted(groups[index], key=lambda item: item.x0)
        ]
        parts.append(" ".join(bits))
    return " x ".join(parts), used


def _looks_like_heading(text: str) -> bool:
    """A collection title, not a sentence, a size, or a wood header."""
    if not _is_section_label(text):
        return False
    if any(ch.isdigit() for ch in text):
        return text.upper() == text and len(text.split()) <= 6
    words = text.replace("/", " ").split()
    if text.upper() == text:
        return len(words) <= 8
    return len(words) <= 4 and not text.endswith(".")


def _is_section_label(label: str) -> bool:
    text = label.strip()
    if len(text) < 3 or len(text) > 72:
        return False
    low = text.lower().strip(" .:")
    if low in {
        "w d h",
        "size in inches",
        "item #",
        "item",
        "description",
        "dimensions",
        "notes",
        "note",
        "options",
        "price",
        "furniture",
        "barnwood",
    }:
        return False
    if "description" in low or "dimension" in low:
        return False
    if re.fullmatch(r"[wdh\s.#]+", low):
        return False
    if re.fullmatch(r"#?\s*descriptions?(?:\s+dimensions?)?", low):
        return False
    if "width" in low and "height" in low:
        return False
    if low in {"notes", "note", "n o t e s", "oak", "elm", "walnut", "cherry", "hickory", "maple", "qswo", "ash", "pine"}:
        return False
    words = re.findall(r"[A-Za-z]+", text)
    long = [word for word in words if len(word) >= 4]
    # Drop page numbers and letterspacing scraps ("usi", "cu t", "4").
    if not long and not (len(words) >= 2 and min(len(word) for word in words) >= 3):
        return False
    return True


def _row_values(line: list[Tok], centers: list[float]) -> list[str]:
    cells = [""] * len(centers)
    for tok in line:
        bare = _bare_right_price(tok, line)
        if (not is_price_like(tok.text) or _is_option_price(tok, line)) and not bare:
            continue
        nearest = min(range(len(centers)), key=lambda i: abs(centers[i] - tok.mid))
        if abs(centers[nearest] - tok.mid) > 18:
            continue
        if bare:
            cells[nearest] = format_dollars(int(tok.text))
        else:
            cells[nearest] = price_cell(tok.text)
    return cells


def _parse_grid_pages(path: Path, title: str) -> tuple[list[ProcessedRow], dict]:
    rows: list[ProcessedRow] = [ProcessedRow(RowKind.TITLE, [title])]
    items: list[PricedItem] = []
    section = ""
    source_pages = 0
    priced_before = 0
    dropped_unfinished: list[dict] = []
    # Latest Unf/Fin x positions. A later table on the page reuses them.
    last_finish_marks: list[tuple[float, str]] = []
    # Wood names printed once above a collection. Later blocks on the same
    # column grid (Large Desk, Arden beds) reuse the columns that still line up.
    saved_columns: list[tuple[float, str]] = []

    def emit_section(name: str) -> None:
        nonlocal section
        title_text = _section_from_header(name)
        if not title_text or title_text == section:
            return
        if title_text.lower() in {"notes", "note"}:
            return
        section = title_text
        rows.append(ProcessedRow(RowKind.SECTION, [section]))

    with pdfplumber.open(path) as pdf:
        source_pages = len(pdf.pages)
        for index, page in enumerate(pdf.pages, start=1):
            lines = _cluster_lines(_words_from_page(page))
            pending: list[list[Tok]] = []
            table_lines: list[list[Tok]] = []
            table_notes: list[str] = []
            table_centers: list[float] = []
            wrap_hold: list[str] = []

            def flush_table() -> None:
                nonlocal table_lines, table_notes, table_centers, pending
                nonlocal saved_columns, priced_before, last_finish_marks
                if wrap_hold:
                    held = polish(" ".join(wrap_hold))
                    wrap_hold.clear()
                    if held:
                        rows.append(ProcessedRow(RowKind.PROSE, [held]))
                if not table_lines:
                    table_centers = []
                    table_notes = []
                    return
                centers = _column_centers(table_lines)
                if not centers:
                    table_lines = []
                    table_notes = []
                    table_centers = []
                    return
                header_src = _header_lines_near(pending, _line_top(table_lines[0]))
                for header_line in header_src:
                    if _is_species_line(header_line) or _is_add_line(_line_text(header_line)):
                        continue
                    label = _left_label(header_line, centers[0])
                    if _is_section_label(label) and not _is_add_line(label):
                        emit_section(label)
                headers = _headers_for_centers(header_src, centers)
                anchors = _size_anchors(header_src, centers[0])
                sized = [_row_size(data_line, anchors) for data_line in table_lines]
                use_size = bool(anchors) and any(size for size, _used in sized)
                inherited = False
                if _generic_headers(headers) and saved_columns:
                    mapped = []
                    hits = 0
                    for center in centers:
                        nearest = min(saved_columns, key=lambda pair: abs(pair[0] - center))
                        if abs(nearest[0] - center) <= 30:
                            mapped.append(nearest[1])
                            hits += 1
                        else:
                            mapped.append("Price")
                    if hits >= max(1, (len(centers) + 1) // 2):
                        headers = _unique_headers(mapped)
                        inherited = True
                roles = _finish_roles_for_centers(header_src, centers)
                if not any(roles) and last_finish_marks:
                    roles = _roles_from_finish_marks(last_finish_marks, centers)
                if not any(roles):
                    roles = [_role_from_header(header) for header in headers]
                else:
                    # A header can name the finish when the band's x is just
                    # outside the match window. Do not override a geometric hit.
                    for role_index, header in enumerate(headers):
                        if roles[role_index]:
                            continue
                        header_role = _role_from_header(header)
                        if header_role == "mixed":
                            roles[role_index] = "finished"
                        elif header_role:
                            roles[role_index] = header_role
                roles = [
                    "finished" if role == "mixed" else role for role in roles
                ]
                keep = _finished_column_indexes(centers, roles)
                if keep != list(range(len(headers))):
                    kept_headers = [
                        _header_without_unfinished(headers[i]) or "Price" for i in keep
                    ]
                    headers = _unique_headers(kept_headers)
                kept_centers = [centers[i] for i in keep]
                if not inherited:
                    for center, header in zip(kept_centers, headers):
                        if header.startswith("Price"):
                            continue
                        plain = re.sub(r" \(\d+\)$", "", header)
                        for saved_index, (old_center, _old_header) in enumerate(saved_columns):
                            if abs(old_center - center) <= 18:
                                saved_columns[saved_index] = (center, plain)
                                break
                        else:
                            saved_columns.append((center, plain))
                keep_set = set(keep)

                def _row_record(label: str, values: list[str]) -> None:
                    unfinished_prices = [
                        values[i]
                        for i in range(len(values))
                        if values[i] and i not in keep_set
                    ]
                    if not unfinished_prices and not any(values):
                        return
                    if any(values[i] for i in keep_set):
                        return
                    dropped_unfinished.append(
                        {
                            "section": section,
                            "item": label or "(no item)",
                            "prices": unfinished_prices or [v for v in values if v],
                        }
                    )

                if not keep:
                    for data_line, note in zip(table_lines, table_notes):
                        label = _left_label(data_line, centers[0])
                        if note:
                            label = f"{label}; {note}".strip("; ")
                        values = _row_values(data_line, centers)
                        if label and any(values):
                            priced_before += 1
                        _row_record(label, values)
                    consumed = {id(header_line) for header_line in header_src}
                    pending = [held for held in pending if id(held) not in consumed]
                    table_lines = []
                    table_notes = []
                    table_centers = []
                    return

                body_rows: list[ProcessedRow] = []
                for (data_line, note), (size, used) in zip(zip(table_lines, table_notes), sized):
                    label = _left_label(data_line, centers[0], used if use_size else None)
                    if note:
                        label = f"{label}; {note}".strip("; ")
                    values = _row_values(data_line, centers)
                    if label and any(values):
                        priced_before += 1
                    kept_values = [values[i] for i in keep]
                    if any(values) and not any(kept_values):
                        _row_record(label, values)
                        continue
                    if not label and not any(kept_values) and not size:
                        continue
                    body = [size] if use_size else []
                    body_rows.append(ProcessedRow(RowKind.WIDE, [label, *body, *kept_values]))
                    pairs = [
                        (headers[pos].replace("\n", " "), kept_values[pos])
                        for pos in range(len(headers))
                        if kept_values[pos]
                    ]
                    if label and pairs:
                        items.append(
                            PricedItem(
                                page=index,
                                section=section,
                                item=label,
                                pairs=pairs,
                            )
                        )
                if body_rows:
                    lead = ["Item", "Size"] if use_size else ["Item"]
                    rows.append(ProcessedRow(RowKind.WIDE, [*lead, *headers]))
                    rows.extend(body_rows)
                consumed = {id(header_line) for header_line in header_src}
                pending = [held for held in pending if id(held) not in consumed]
                table_lines = []
                table_notes = []
                table_centers = []

            def push_row(line: list[Tok]) -> None:
                if wrap_hold:
                    prefix = polish(" ".join(wrap_hold))
                    wrap_hold.clear()
                    if prefix:
                        anchor = line[0]
                        line = [Tok(prefix, 0.0, 8.0, anchor.top), *line]
                kept, note = _split_trailing_note(line)
                table_lines.append(kept)
                table_notes.append(note)

            for line in lines:
                raw = _line_text(line)
                marks = [
                    (tok.x0, role)
                    for tok in line
                    if (role := _finish_role(tok.text))
                ]
                if len(marks) >= 2:
                    last_finish_marks = marks
                if should_drop_text(raw):
                    continue
                line, band_note = _split_band_tail(line)
                if band_note:
                    if table_lines:
                        flush_table()
                    rows.append(ProcessedRow(RowKind.PROSE, [band_note]))
                    raw = _line_text(line)
                if _is_addon_note(raw) and not _is_grid_line(line):
                    if table_lines:
                        flush_table()
                    prose = polish(raw)
                    if prose:
                        rows.append(ProcessedRow(RowKind.PROSE, [prose]))
                    continue
                if _is_grid_line(line):
                    if not table_lines:
                        far: list[list[Tok]] = []
                        near: list[list[Tok]] = []
                        centers_now = _column_centers([line])
                        for earlier in pending:
                            earlier_raw = _line_text(earlier)
                            if _is_size_banner(earlier):
                                near.append(earlier)
                                continue
                            if _is_addon_note(earlier_raw) or (
                                _is_add_line(earlier_raw) and not _is_species_line(earlier)
                            ):
                                far.append(earlier)
                                continue
                            if _is_note_line(earlier):
                                far.append(earlier)
                                continue
                            earlier_text = polish(earlier_raw)
                            if (
                                _looks_like_heading(earlier_text)
                                and not _is_species_line(earlier)
                                and not _is_unf_fin_band(earlier)
                            ):
                                far.append(earlier)
                                continue
                            gap = _line_top(line) - _line_top(earlier)
                            wood_band = (
                                _is_wood_header_line(earlier)
                                or _is_unf_fin_band(earlier)
                                or _spans_price_columns(earlier, centers_now)
                            )
                            if ((_is_wood_header_line(earlier) or _is_unf_fin_band(earlier)) and gap <= 180) or (
                                gap <= 80 and (wood_band or gap <= 42)
                            ):
                                near.append(earlier)
                            else:
                                far.append(earlier)
                        for earlier in far:
                            earlier_raw = _line_text(earlier)
                            visible = _strip_size_words(earlier)
                            earlier_text = polish(_line_text(visible))
                            if not earlier_text or should_drop_text(earlier_raw) or _is_size_banner(earlier):
                                continue
                            if _is_wood_list(earlier_text) or (
                                _is_species_line(earlier) and _over_prices(earlier, centers_now)
                            ):
                                continue
                            if _looks_like_heading(earlier_text) and not _is_addon_note(earlier_raw):
                                emit_section(earlier_text)
                            else:
                                rows.append(ProcessedRow(RowKind.PROSE, [earlier_text]))
                        pending = near
                    table_centers = _column_centers([*table_lines, line])
                    first_center = table_centers[0] if table_centers else 9999.0
                    wraps = []
                    kept_pending = []
                    for earlier in pending:
                        earlier_label = _left_label(earlier, first_center) or polish(_line_text(earlier))
                        if (
                            not _is_grid_line(earlier)
                            and earlier_label
                            and 0 < _line_top(line) - _line_top(earlier) <= 8
                        ):
                            wraps.append(earlier_label)
                        else:
                            kept_pending.append(earlier)
                    if wraps:
                        anchor = line[0]
                        line = [Tok(polish(" ".join(wraps)), 0.0, 8.0, anchor.top), *line]
                    pending = kept_pending
                    push_row(line)
                    table_centers = _column_centers(table_lines)
                    continue

                # A repeated Unfinished/Finished (or Flat/w/Rail) band starts a new grid.
                low = raw.lower()
                repeated_band = low.count("unf") + low.count("fin") >= 2 or low.count("flat") >= 2
                if table_lines and repeated_band:
                    flush_table()
                    pending = [line]
                    continue

                if table_lines and _is_item_wrap(raw):
                    wrap_hold.append(polish(raw))
                    continue

                if table_lines and _is_species_line(line) and _over_prices(line, table_centers):
                    flush_table()
                    pending = [line]
                    continue

                if table_lines and _is_size_banner(line):
                    flush_table()
                    pending = [line]
                    continue

                if table_lines:
                    centers = table_centers or [9999]
                    label = _left_label(line, centers[0])
                    close = abs(_line_top(line) - _line_top(table_lines[-1])) <= 8
                    if close and label and not _is_add_line(raw):
                        anchor = table_lines[-1][-1]
                        table_lines[-1].append(Tok(label, max(0.0, centers[0] - 20), centers[0] - 14, anchor.top))
                        continue
                    if (
                        label
                        and _is_section_label(label)
                        and not _is_add_line(raw)
                        and not _is_wood_list(label)
                    ):
                        # In-table group label (Large Desk, Arden Beds).
                        flush_table()
                        emit_section(label)
                        pending = []
                        continue
                    flush_table()
                    prose = polish(raw)
                    if prose and not re.fullmatch(r"\d{1,2}", prose):
                        rows.append(ProcessedRow(RowKind.PROSE, [prose]))
                    pending = []
                    continue

                pending.append(line)

            flush_table()
            for line in pending:
                raw = _line_text(line)
                if should_drop_text(raw) or _is_size_banner(line):
                    continue
                prose = polish(_line_text(_strip_size_words(line)))
                if not prose or prose.lower() in {"notes", "note"} or re.fullmatch(r"\d{1,2}", prose):
                    continue
                if _is_species_line(line) and table_centers and _over_prices(line, table_centers):
                    continue
                if (
                    len(prose) <= 48
                    and not _is_add_line(raw)
                    and prose.upper() == prose
                    and _is_section_label(prose)
                ):
                    emit_section(prose)
                else:
                    rows.append(ProcessedRow(RowKind.PROSE, [prose]))

    stats = {
        "source_pages": source_pages,
        "items": items,
        "price_rows": len(items),
        "price_rows_before": priced_before,
        "dropped_unfinished": dropped_unfinished,
    }
    return _scrub_customer_rows(collapse_blank_rows(rows)), stats


def process_builder_pdf(path: Path, builder_key: str) -> tuple[list[ProcessedRow], dict]:
    spec = builder_by_key(builder_key)
    if spec["layout"] == "sku":
        rows, stats = _parse_sku_pages(path, spec["title"])
    else:
        rows, stats = _parse_grid_pages(path, spec["title"])
    hits = forbidden_hits(rows)
    if hits:
        raise ValueError(
            f"{spec['name']} output still has customer-forbidden wording: {hits[:8]}"
        )
    stats["builder"] = spec["name"]
    stats["price_list_date"] = PRICE_LIST_DATE
    return rows, stats


def process_path(path: Path) -> tuple[list[ProcessedRow], dict]:
    key = detect_builder_key(path)
    rows, stats = process_builder_pdf(path, key)
    stats["key"] = key
    return rows, stats


def pdf_build_kwargs(builder_name: str) -> dict:
    """Flags passed to build_retail_pdf_processed. Empty cells stay blank."""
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
        # Wide wood grids are landscape. Otherwise each table page-breaks
        # back to portrait and a short table sits alone on a page.
        "all_landscape": spec["layout"] == "grid",
    }
