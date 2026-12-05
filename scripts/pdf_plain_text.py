"""Plain text cleanup and ReportLab Paragraph escaping."""

from __future__ import annotations

import re
import unicodedata
from pathlib import Path

_CONTROL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ufffd]")
_X000D_RE = re.compile(r"_x000D_", re.I)
_LITERAL_BR_RE = re.compile(r"<br\s*/?>", re.I)
_STRIP_TAG_RE = re.compile(r"</?\s*br\s*/?\s*>", re.I)

# Helvetica (WinAnsi) has ¼½¾ but not the other vulgar fractions. Those, and
# ligatures such as ﬀ, are drawn as a ZapfDingbats black box unless we embed
# a font that actually contains the glyph.
_VULGAR_ASCII = {
    "\u2150": "1/7",
    "\u2151": "1/9",
    "\u2152": "1/10",
    "\u2153": "1/3",
    "\u2154": "2/3",
    "\u2155": "1/5",
    "\u2156": "2/5",
    "\u2157": "3/5",
    "\u2158": "4/5",
    "\u2159": "1/6",
    "\u215a": "5/6",
    "\u215b": "1/8",
    "\u215c": "3/8",
    "\u215d": "5/8",
    "\u215e": "7/8",
    "\u215f": "1/",
    "\u2189": "0/3",
}
_ASCII_FALLBACK = {
    "\u2032": "'",
    "\u2033": '"',
    "\u2010": "-",
    "\u2011": "-",
    "\u2044": "/",
    "\u2212": "-",
    "\u2192": "->",
    "\u2260": "!=",
    "\u2264": "<=",
    "\u2265": ">=",
    "\u221a": "v",
}

_FONT_DIR = Path(__file__).resolve().parent.parent / "assets" / "fonts"
_FONTS_READY = False
_FONTS_OK = False
_WINANSI_ENC: str | None = None
_WINANSI_OK: dict[str, bool] = {}


def clean_pdf_plain_text(text: str) -> str:
    if not text:
        return ""
    if not isinstance(text, str):
        text = str(text)
    text = _X000D_RE.sub("\n", text)
    text = _LITERAL_BR_RE.sub("\n", text)
    text = _STRIP_TAG_RE.sub("\n", text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u00a0", " ")
    text = text.replace("&nbsp;", " ")
    text = _CONTROL_RE.sub("", text)
    return re.sub(r"[ \t]+\n", "\n", text).strip()


def _winansi_encoding() -> str:
    global _WINANSI_ENC
    if _WINANSI_ENC is None:
        from reportlab.pdfbase.pdfmetrics import getFont

        _WINANSI_ENC = getFont("Helvetica").encName
    return _WINANSI_ENC


def _winansi_ok(ch: str) -> bool:
    cached = _WINANSI_OK.get(ch)
    if cached is not None:
        return cached
    if ord(ch) < 128:
        _WINANSI_OK[ch] = True
        return True
    try:
        ch.encode(_winansi_encoding())
        ok = True
    except UnicodeEncodeError:
        ok = False
    _WINANSI_OK[ch] = ok
    return ok


def _ensure_glyph_fonts() -> bool:
    """Register the embedded DejaVu faces once. False when the files are absent."""
    global _FONTS_READY, _FONTS_OK
    if _FONTS_READY:
        return _FONTS_OK
    _FONTS_READY = True
    regular = _FONT_DIR / "DejaVuSans.ttf"
    bold = _FONT_DIR / "DejaVuSans-Bold.ttf"
    if not regular.is_file():
        _FONTS_OK = False
        return False
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    pdfmetrics.registerFont(TTFont("DejaVuSans", str(regular)))
    if bold.is_file():
        pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", str(bold)))
    _FONTS_OK = True
    return True


def _ascii_fallback(ch: str) -> str:
    if ch in _VULGAR_ASCII:
        return _VULGAR_ASCII[ch]
    if ch in _ASCII_FALLBACK:
        return _ASCII_FALLBACK[ch]
    decomposed = unicodedata.normalize("NFKD", ch).replace("\u2044", "/")
    if decomposed and decomposed != ch and all(_winansi_ok(c) for c in decomposed):
        return decomposed
    return ""


def glyphs_need_fallback(text: str) -> bool:
    return any(ord(ch) > 127 and not _winansi_ok(ch) for ch in text)


def normalize_pdf_glyphs(text: str) -> str:
    """Map glyphs Helvetica cannot draw to ASCII. Used when no fallback font is available.

    A digit immediately before a vulgar fraction gains a space, so 35⅛ reads
    as 35 1/8 rather than 351/8. WinAnsi fractions (¼½¾) stay as glyphs.
    """
    if not text or not glyphs_need_fallback(text):
        return text
    out: list[str] = []
    for ch in text:
        if _winansi_ok(ch):
            out.append(ch)
            continue
        repl = _ascii_fallback(ch)
        if not repl:
            continue
        if out and out[-1].isdigit() and repl[0].isdigit():
            out.append(" ")
        out.append(repl)
    return "".join(out)


def _wrap_missing_glyphs(text: str, *, bold: bool) -> str:
    font = "DejaVuSans-Bold" if bold else "DejaVuSans"
    out: list[str] = []
    run: list[str] = []

    def flush() -> None:
        if not run:
            return
        out.append(f'<font name="{font}">{"".join(run)}</font>')
        run.clear()

    for ch in text:
        if _winansi_ok(ch):
            flush()
            out.append(ch)
        else:
            run.append(ch)
    flush()
    return "".join(out)


def escape_for_paragraph_markup(text: str, *, bold: bool = False) -> str:
    """Escape user text; real newlines become ReportLab line breaks.

    Glyphs outside WinAnsi are drawn from the embedded DejaVu face so vulgar
    fractions and ligatures are not black boxes. Without that face they become
    an ASCII fallback such as 1/8.
    """
    text = clean_pdf_plain_text(text)
    if glyphs_need_fallback(text):
        if _ensure_glyph_fonts():
            text = (
                text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            text = _wrap_missing_glyphs(text, bold=bold and _bold_font_ready())
        else:
            text = normalize_pdf_glyphs(text)
            text = (
                text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
    else:
        text = (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )
    return text.replace("\n", "<br/>")


def _bold_font_ready() -> bool:
    return (_FONT_DIR / "DejaVuSans-Bold.ttf").is_file()


def pdf_string_width(text: str, font_name: str, font_size: float) -> float:
    """Width of text as the PDF paragraph will draw it."""
    from reportlab.pdfbase.pdfmetrics import stringWidth

    text = clean_pdf_plain_text(text)
    if not text:
        return 0.0
    if not glyphs_need_fallback(text) or not _ensure_glyph_fonts():
        shown = normalize_pdf_glyphs(text) if glyphs_need_fallback(text) else text
        return stringWidth(shown, font_name, font_size)
    bold = "Bold" in (font_name or "") and _bold_font_ready()
    fallback = "DejaVuSans-Bold" if bold else "DejaVuSans"
    base = font_name or "Helvetica"
    total = 0.0
    buf: list[str] = []
    current: str | None = None

    def flush() -> None:
        nonlocal total
        if buf and current:
            total += stringWidth("".join(buf), current, font_size)
        buf.clear()

    for ch in text:
        font = fallback if not _winansi_ok(ch) else base
        if font != current:
            flush()
            current = font
        buf.append(ch)
    flush()
    return total
