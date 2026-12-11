from pathlib import Path

import pytest

from scripts.pricing_lib import retail_whole_dollar
from scripts.smith_brothers_book import MULTIPLIER, pdf_contains_prices

CATALOG = Path(__file__).resolve().parents[1] / "sheets" / "Smith_Brothers.pdf"

# Vendor contact that the Fall 2026 source cover prints and the Foothills cover must not.
_COVER_CONTACT = (
    "Berne",
    "(260) 589-2131",
    "(888) 859-5426",
    "www.smithbrothers.net",
)


def test_passthrough_multiplier_identity():
    assert retail_whole_dollar(3943, MULTIPLIER) == 3943
    assert retail_whole_dollar(2325.01, MULTIPLIER) == 2326


@pytest.mark.skipif(not CATALOG.is_file(), reason="Smith Brothers catalog PDF not built")
def test_smith_brothers_spot_prices():
    needles = [
        "$4,878",
        "4,815",
        "2,907",
        "$375",
    ]
    found = pdf_contains_prices(CATALOG, needles)
    assert found["$4,878"], "253-13 Large Sofa Grade 10"
    assert found["4,815"], "253-20 Loveseat Grade 11"
    assert found["2,907"], "253-30 Chair Grade 23"
    assert found["$375"], "253 Foam Back Option"


@pytest.mark.skipif(not CATALOG.is_file(), reason="Smith Brothers catalog PDF not built")
def test_smith_brothers_page_count():
    import pdfplumber

    with pdfplumber.open(CATALOG) as pdf:
        assert len(pdf.pages) == 174


@pytest.mark.skipif(not CATALOG.is_file(), reason="Smith Brothers catalog PDF not built")
def test_smith_brothers_cover_is_foothills_without_vendor_contact():
    import pdfplumber

    with pdfplumber.open(CATALOG) as pdf:
        text = pdf.pages[0].extract_text() or ""
    assert "Foothills Amish Furniture" in text
    assert "CUSTOMER PRICE LIST" in text
    assert "FALL 2026" in text
    for banned in _COVER_CONTACT:
        assert banned not in text, banned


@pytest.mark.skipif(not CATALOG.is_file(), reason="Smith Brothers catalog PDF not built")
def test_smith_brothers_pages_are_upright_letter_landscape():
    """Letter landscape, upright. A missing /Rotate is the PDF default of 0.

    The vendor file omits /Rotate on its last page. That page dictionary stays
    untouched, and the effective rotation is still 0.
    """
    import pdfplumber

    with pdfplumber.open(CATALOG) as pdf:
        assert len(pdf.pages) == 174
        for index, page in enumerate(pdf.pages, start=1):
            assert page.width == 792.0 and page.height == 612.0, (
                index,
                page.width,
                page.height,
            )
            rotate = page.page_obj.attrs.get("Rotate", 0)
            assert int(rotate) == 0, (index, rotate)
            assert page.rotation == 0
