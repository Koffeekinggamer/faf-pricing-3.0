from scripts.artisan_book import artisan_forbidden_text, process_artisan_book
from scripts.pricing_lib import retail_whole_dollar


def test_artisan_add_row_multiplies_flat_dollar():
    grid = [
        [None] * 15,
        [None, "2026 Wholesale Price List"],
        [None, "• Finished and Unfinished •"],
        [None, "Prices Effective Starting March 1, 2026"],
        [
            None,
            "Fabric Seat",
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            "ADD",
            None,
            28,
        ],
        [None, "Side Chair", None, 108, 114, 142, 147, 157, 162, 182],
    ]
    processed, title = process_artisan_book(
        grid, builder_name="Artisan Chairs", multiplier=2.7
    )
    assert "Retail Price List" in title
    assert "Wholesale" not in title
    assert artisan_forbidden_text(processed) == []
    wide = [r for r in processed if r.kind.value == "wide"]
    add_row = next(r for r in wide if "Fabric Seat" in str(r.cells))
    assert any("$76" in str(c) for c in add_row.cells)
    assert retail_whole_dollar(108, 2.7) == 292


def test_retail_rounding_28():
    assert retail_whole_dollar(28, 2.7) == 76


def test_rough_sawn_row_keeps_finished_price_only():
    row = [None] * 15
    row[0] = "Side Chair"
    row[4] = 80
    row[12] = 100
    grid = [
        [None, "2026 Wholesale Price List"],
        [None, "• Finished and Unfinished •"],
        [None, "Prices Effective Starting March 1, 2026"],
        ["Unfinished", None, None, None, None, None, None, None, None, None, None, "Finished"],
        ["Lookalike", None, "Wormy Maple Rough Sawn", None, None, None, None, None, None, None, None, "Wormy Maple Rough Sawn"],
        row,
    ]
    processed, _title = process_artisan_book(
        grid, builder_name="Artisan Chairs", multiplier=2.7
    )
    assert artisan_forbidden_text(processed) == []
    priced = [
        r
        for r in processed
        if r.kind.value == "wide" and any(str(c).startswith("$") for c in r.cells)
    ]
    assert len(priced) == 1
    blob = " ".join(str(c) for c in priced[0].cells)
    assert f"${retail_whole_dollar(100, 2.7)}" in blob
    assert f"${retail_whole_dollar(80, 2.7)}" not in blob
    assert "unfinished" not in blob.lower()


def test_nail_heads_add_row_drops_cost_word():
    row = [None] * 15
    row[1] = "Nail Heads"
    row[13] = "ADD (to fabric or leather cost)"
    row[14] = 20
    grid = [
        [None, "2026 Wholesale Price List"],
        [None, "• Finished and Unfinished •"],
        [None, "Prices Effective Starting March 1, 2026"],
        row,
        [None, "Faux Leather Seat", None, None, None, None, None, None, None, None, None, None, "ADD", None, 34],
        [None, "Ultra Leather Seat", None, None, None, None, None, None, None, None, None, None, "ADD", None, 48],
    ]
    processed, _title = process_artisan_book(
        grid, builder_name="Artisan Chairs", multiplier=2.7
    )
    assert artisan_forbidden_text(processed) == []
    blob = " ".join(str(c) for r in processed for c in r.cells)
    assert "Nail Heads" in blob
    assert f"${retail_whole_dollar(20, 2.7)}" in blob
    assert "cost" not in blob.lower()
    assert "fabric or leather" in blob.lower()
    assert f"${retail_whole_dollar(34, 2.7)}" in blob
    assert f"${retail_whole_dollar(48, 2.7)}" in blob
