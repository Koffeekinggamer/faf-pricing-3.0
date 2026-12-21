from pathlib import Path

import pytest

from scripts.pricing_lib import retail_whole_dollar
from scripts.smith_brothers_book import MULTIPLIER, pdf_contains_prices

CATALOG = Path(__file__).resolve().parents[1] / "sheets" / "Smith_Brothers.pdf"

# Vendor contact that a Smith Brothers source cover can print and the Foothills cover must not.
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
        "$84",
        "$96",
        "$72",
        "$240",
        "$3,902",
        "3,852",
        "2,326",
        "12-14-2026",
        "$105",
        "$4,878",
        "09-16-2026",
    ]
    found = pdf_contains_prices(CATALOG, needles)
    assert found["$84"], "cushion tie-downs $84 per frame"
    assert found["$96"], "increased seat foam sofa $96"
    assert found["$72"], "increased seat foam chair $72"
    assert found["$240"], "recliner battery pack $240"
    assert found["$3,902"], "253-13 Large Sofa Grade 10"
    assert found["3,852"], "253-20 Loveseat Grade 11"
    assert found["2,326"], "253-30 Chair Grade 23"
    assert found["12-14-2026"], "Dec 14, 2026 printed footer date"
    assert not found["$105"], "Sep 16 cushion tie-down price must be gone"
    assert not found["$4,878"], "Sep 16 253-13 Grade 10 price must be gone"
    assert not found["09-16-2026"], "Sep 16 footer date must be gone"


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

    The vendor file omits /Rotate on its first and last pages. Those page
    dictionaries stay untouched, and the effective rotation is still 0.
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


@pytest.mark.skipif(not CATALOG.is_file(), reason="Smith Brothers catalog PDF not built")
def test_smith_brothers_option_pages_keep_dec14_retail_amounts():
    import pdfplumber

    with pdfplumber.open(CATALOG) as pdf:
        options = pdf.pages[2].extract_text() or ""
        battery = pdf.pages[3].extract_text() or ""
        frame = pdf.pages[63].extract_text() or ""
    assert "purchased for $84 per FRAME" in options
    assert "Sofa $96" in options
    assert "Chair $72" in options
    assert "Loveseat, Wedge, Chaise, Chair 1/2 $84" in options
    assert "optional battery pack for $240 per motorized reclining seat" in battery
    assert "253-13" in frame
    assert "$3,902" in frame
    assert "3,852" in frame
    assert "2,326" in frame
