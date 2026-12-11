from reportlab.pdfbase.pdfmetrics import stringWidth

from scripts.pdf_table_layout import (
    PRICE_RE,
    _natural_col_widths,
    _row_looks_like_header,
    _stack_multiword_wood_header,
    assert_split_headers_unique,
    chunks_for_split,
    non_key_headers_in_chunks,
)


def test_chunks_are_disjoint_not_cumulative():
    widths = [0.5] * 2 + [0.4] * 12
    chunks = chunks_for_split(widths, prefix=2, usable=2.5)
    assert chunks[0][0] >= 2
    for a, b in zip(chunks, chunks[1:]):
        assert a[1] == b[0], "chunks must meet end-to-end without overlap"
    assert chunks[-1][1] == len(widths)


def test_split_headers_must_not_repeat():
    rows = [
        ["Item", "Cat", "Oak", "Maple", "Cherry", "Walnut", "Hickory"],
        ["Chair", "Cat. 1", "$1", "$2", "$3", "$4", "$5"],
    ]
    chunks = [(2, 4), (4, 6), (6, 7)]
    per = non_key_headers_in_chunks(rows, prefix=2, chunks=chunks, header_rows=1)
    assert per[0] == ["Oak", "Maple"]
    assert per[1] == ["Cherry", "Walnut"]
    assert per[2] == ["Hickory"]
    assert_split_headers_unique(rows, prefix=2, chunks=chunks, header_rows=1)

    bad = [(2, 5), (4, 7)]
    try:
        assert_split_headers_unique(rows, prefix=2, chunks=bad, header_rows=1)
    except ValueError as exc:
        assert "repeats column header" in str(exc)
    else:
        raise AssertionError("expected duplicate header failure")


def test_cent_prices_and_grouped_headers_are_opt_in():
    """Default layout matches main. Cents and grouped headings are opt-in."""
    assert PRICE_RE.match("$12")
    assert PRICE_RE.match("-$4")
    assert PRICE_RE.match("$12.50") is None
    cents = ["Width", "Bench", "$1.11", "$1.25", "$1.54"]
    assert _row_looks_like_header(cents) is True
    assert _row_looks_like_header(cents, match_cent_prices=True) is False
    stone = "Caledonia (leathered and polished)"
    assert _stack_multiword_wood_header(stone) == "Caledonia\n(leathered\nand\npolished)"
    assert _stack_multiword_wood_header(stone, keep_grouped_headers=True) == stone
    listed = "Sturdy, Act, Oak, BSM, R Cherry"
    assert "\n" in _stack_multiword_wood_header(listed)
    assert _stack_multiword_wood_header(listed, keep_grouped_headers=True) == listed
    # A slash already keeps the heading on one label, with or without the flag.
    slashed = "Red Oak / Sap Cherry"
    assert _stack_multiword_wood_header(slashed) == slashed


def test_stacked_header_word_width_is_opt_in():
    rows = [
        ["Item", "Description", "WHITE\nGALAXY\nPOLISHED"],
        ['26"', "", "$1,801"],
    ]
    off = _natural_col_widths(rows, "Helvetica", 8)
    on = _natural_col_widths(rows, "Helvetica", 8, fit_stacked_header_words=True)
    need = stringWidth("POLISHED", "Helvetica-Bold", 8) + 10
    assert on[2] + 0.01 >= need
    assert off[2] < need
