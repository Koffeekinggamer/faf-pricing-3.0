from pathlib import Path

from reportlab.pdfbase.pdfmetrics import getFont

from scripts.dealer_book import ProcessedRow, RowKind
from scripts.pdf_builder import build_retail_pdf_processed
from scripts.pdf_plain_text import (
    clean_pdf_plain_text,
    escape_for_paragraph_markup,
    normalize_pdf_glyphs,
    pdf_string_width,
)


def test_strips_x000d_and_literal_br():
    raw = "Line one_x000D_Line two<br/>Line three"
    assert clean_pdf_plain_text(raw) == "Line one\nLine two\nLine three"
    esc = escape_for_paragraph_markup(raw)
    assert "<br/>" in esc
    assert "&lt;br" not in esc
    assert "_x000D_" not in esc


def test_escape_shows_no_literal_angle_brackets():
    esc = escape_for_paragraph_markup("A < B and C > D")
    assert esc == "A &lt; B and C &gt; D"


def test_winansi_fractions_stay_glyphs_and_eighths_are_embedded():
    quarter = escape_for_paragraph_markup('32\u00bc"')
    assert quarter == '32\u00bc"'
    assert "<font" not in quarter
    eighth = escape_for_paragraph_markup("45\u215bW")
    assert "\u215b" in eighth
    assert '<font name="DejaVuSans">' in eighth
    assert "1/8" not in eighth
    ligature = escape_for_paragraph_markup("Co\uFB00ee Table")
    assert "\uFB00" in ligature
    assert '<font name="DejaVuSans">' in ligature


def test_ascii_fraction_fallback_spaces_a_leading_digit():
    assert normalize_pdf_glyphs("35\u215e\"") == '35 7/8"'
    assert normalize_pdf_glyphs("\u215b cup") == "1/8 cup"
    assert normalize_pdf_glyphs('87\u00be"') == '87\u00be"'
    assert normalize_pdf_glyphs("Co\ufb00ee") == "Coffee"
    assert normalize_pdf_glyphs("a \u2013 b") == "a \u2013 b"


def test_fallback_glyph_is_at_least_as_wide_as_the_embedded_face():
    plain = pdf_string_width("45W", "Helvetica", 8)
    with_eighth = pdf_string_width("45\u215bW", "Helvetica", 8)
    assert with_eighth > plain


def _cmap_glyph_ids(font_name: str) -> dict:
    escape_for_paragraph_markup("\u215b")
    mapping = getattr(getFont(font_name).face, "charToGlyph", None) or {}
    return {cp: gid for cp, gid in mapping.items() if gid}


def test_cmap_miss_becomes_a_space_not_a_box():
    """A character the embedded face does not map is a space.

    The sample is the Wingdings private-use mark in Hillside "622…Acorn".
    The decision reads the font cmap: every unmapped private-use character in
    this range becomes a space, and a mapped fraction stays on DejaVu.
    """
    regular = _cmap_glyph_ids("DejaVuSans")
    bold = _cmap_glyph_ids("DejaVuSans-Bold")
    missing = [
        chr(cp)
        for cp in range(0xF020, 0xF0A0)
        if cp not in regular and cp not in bold
    ]
    assert "\uf074" in missing
    for ch in missing:
        assert escape_for_paragraph_markup(f"622{ch}Acorn") == "622 Acorn"
        assert escape_for_paragraph_markup(f"622{ch}Acorn", bold=True) == "622 Acorn"
    assert 0x215B in regular
    eighth = escape_for_paragraph_markup("45\u215bW")
    assert "\u215b" in eighth
    assert '<font name="DejaVuSans">' in eighth
    assert pdf_string_width("622\uf074Acorn", "Helvetica", 8) == pdf_string_width(
        "622 Acorn", "Helvetica", 8
    )


def test_built_pdf_draws_eighths_and_leaves_prices(tmp_path: Path):
    import pdfplumber

    out = tmp_path / "glyphs.pdf"
    build_retail_pdf_processed(
        [
            ProcessedRow(RowKind.TITLE, ["Glyph Sample"]),
            ProcessedRow(RowKind.WIDE, ["Item", "Description", "Price"]),
            ProcessedRow(
                RowKind.WIDE,
                ["ZZ-9Q", "13\u215bW x 9\u215eH x 4\u215cd", "$97,531"],
            ),
            ProcessedRow(RowKind.PROSE, ["Co\ufb00ee Table 23\u215b\""]),
            ProcessedRow(RowKind.PROSE, ["622\uf074Acorn"]),
        ],
        builder_name="Glyph Sample",
        updated="2026-12-05",
        output_path=out,
    )
    with pdfplumber.open(out) as pdf:
        text = "\n".join((page.extract_text() or "") for page in pdf.pages)
        dingbats = [
            ch
            for page in pdf.pages
            for ch in page.chars
            if "Dingbat" in (ch.get("fontname") or "")
        ]
    assert not dingbats
    assert "$97,531" in text
    assert "9\u215eH" in text
    assert "13\u215bW" in text
    assert "4\u215cd" in text
    assert "23\u215b" in text
    assert "622 Acorn" in text
    assert "\uf074" not in text
    assert "Coffee" in text or "Co\ufb00ee" in text


def test_squeezed_price_column_keeps_the_full_amount(tmp_path: Path):
    """A wide grid may shrink, but a price is never wrapped after the comma."""
    import pdfplumber

    price = "$12,346"
    body = ["ZZ-GRID", "Sample case"] + [price] * 16
    out = tmp_path / "wide-prices.pdf"
    build_retail_pdf_processed(
        [
            ProcessedRow(RowKind.TITLE, ["Wide prices"]),
            ProcessedRow(RowKind.WIDE, body),
        ],
        builder_name="Wide prices",
        updated="2026-12-06",
        output_path=out,
    )
    with pdfplumber.open(out) as pdf:
        words = [
            w["text"]
            for page in pdf.pages
            for w in (page.extract_words() or [])
        ]
    assert words.count(price) == 16
    assert "$12,34" not in words
