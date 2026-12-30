"""Isolation guards + made-up look-alike data tests for the Rainbow Bedding builder.

These tests never load the real uploaded workbook or any real wholesale
number — only synthetic, look-alike grids built in-line. The real workbook
(never committed to this repo) is only used manually, outside of tests, to
validate the 565-unique-SKU extraction count against the actual upload.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

from scripts.builders_data import load_builders, save_builders, sort_key
from scripts.dealer_book import RowKind
from scripts.multipliers_data import load_multipliers, save_multipliers
from scripts.pricing_lib import retail_whole_dollar
from scripts.rainbow_bedding import (
    BUILDER_NAME,
    MULTIPLIER_DEFAULT,
    is_rainbow_bedding_workbook,
    parse_rainbow_bedding_sheet,
    process_rainbow_bedding_workbook,
    rainbow_bedding_forbidden_text,
)

REPO_ROOT = Path(__file__).resolve().parents[1]

# Hashes of the shared files/entries as they existed on `main` *before* this
# builder was added — computed once, hardcoded here, and never derived from
# a git ref at test time (CI's checkout is shallow/single-ref, so there is
# no local `origin/main` to diff against).
SHARED_SCRIPT_SHA256 = {
    # Re-pinned for Hogback: optional document_title / invariant kwargs.
    # Defaults stay unset, so other builders keep the previous PDF bytes.
    # Re-pinned: body paragraphs pass bold into the shared glyph fallback so a
    # fraction in a bold style is drawn from DejaVu Sans Bold.
    # Re-pinned again: SKU tables honor empty_table_cells_as_dash so a color
    # grid can leave a short last row blank.
    # Re-pinned: Woodside opts into stacked-header widths and percent values.
    # Both default off, so every other builder's story is unchanged.
    # Re-pinned again once Hogback's document_title / invariant kwargs were
    # on main. Those default off too, so other builders keep their PDF bytes.
    # Re-pinned for day20261211: build_retail_pdf_processed also forwards the
    # opt-in cent, grouped-header, and stacked-word flags. Defaults stay off.
    "pdf_builder.py": "368beafa492ffc6f71b0dc7fb057437ad25566e68a43c4f67017ba9f84c88269",
    "price_list_date.py": "0b35c32a3e80e84a4de03f02f4b799b127c17697bedfde0f469aa5fd25cfe470",
    "dealer_book.py": "60c3c11c2c999a6e24a5907c35a9fdad03e795a2e1ea70f8ea9e76b471316b00",
    "builders_data.py": "561323cd4477d103d8f60932b3331d002077f030904ffa5882201d42895effa0",
    "multipliers_data.py": "2ac9f9720368049fb243f4a3fb3c63862278869a5b689a8d92fd468d803a9bf5",
    "read_dealer_file.py": "b71c37e00fc892045260bfb0438bf79c99b62e9f3602938e2b66ed4acac1409d",
    # Re-pinned for day20261204: a cell that is only "quote" counts as a
    # price, so a quote column is not treated as a repeated header row.
    # Re-pinned for day20261205: a leading minus on a dollar amount is still
    # a price, so a discount row stays in its price column.
    # Re-pinned: column widths use the embedded fallback face for glyphs
    # Helvetica cannot draw, so those cells are not measured as a black box.
    # Re-pinned: Woodside column-width and percent-row switches default off,
    # and PRICE_RE is whole dollars again. Default layout matches main.
    # Re-pinned for day20261211: cent prices and grouped headings are
    # opt-in and default off, so a rebuild of an older builder matches main.
    # Woodside's percent switch and longest-line widths stay intact.
    "pdf_table_layout.py": "b030cb3967acdd466bda0bb8b636487bbe11d2227feccc0fc560669c6102a3f1",
    "pricing_lib.py": "efb713ec76faf102e88edbfb2b867f4ddacd3b26c58637a9f051ffd3cd3de454",
    # Updated when main merged the Viztech day20261202 builder (Nisley
    # Cabinet LLC), which legitimately touched viztech_book.py upstream of
    # this branch with one more additive, no-op-for-other-builders dispatch
    # hook (same pattern as the day20261201 update noted above).
    # Re-pinned again for the day20261203 dispatch hook only.
    # Re-pinned again for the day20261204 dispatch hook only.
    # Re-pinned again for the day20261206 dispatch hook only.
    # Re-pinned again for the day20261207, day20261208, day20261209, and
    # day20261210 dispatch hooks only.
    # Re-pinned for Hogback: Pricing-sheet dispatch only. Other builders
    # still take the existing Viztech path.
    # Re-pinned again for the day20261211 dispatch hook on top of Hogback.
    # Re-pinned again for the day20261212 dispatch hook only.
    # Re-pinned again for the day20261213 and day20261214 dispatch hooks only.
    "viztech_book.py": "efb087caf1ecc1bcabaccd052a6d41e3a96d75cb71999231fed43b63c023410f",
}

# Builders added after Rainbow Bedding. Stripped alongside Rainbow so the
# pinned hashes below still prove every older entry and PDF is unchanged.
DAY20261203_BUILDERS = (
    "Northpole Furniture",
    "Oakland Wood",
    "Oakwood Designs",
    "Old Town Oak",
    "Outdoor Retreat",
)
DAY20261203_PDFS = (
    "Northpole_Furniture.pdf",
    "Oakland_Wood.pdf",
    "Oakwood_Designs.pdf",
    "Old_Town_Oak.pdf",
    "Outdoor_Retreat.pdf",
)
DAY20261204_BUILDERS = (
    "Pasture Lane Woodworking",
    "PatioKraft",
    "Pet Furniture USA",
    "Pigeon River Designs",
    "Pines Wood Creations",
)
DAY20261204_PDFS = (
    "Pasture_Lane_Woodworking.pdf",
    "PatioKraft.pdf",
    "Pet_Furniture_USA.pdf",
    "Pigeon_River_Designs.pdf",
    "Pines_Wood_Creations.pdf",
)
DAY20261205_BUILDERS = (
    "Playmor",
    "PolyFusion Designs LLC",
    "PonVue Creations",
    "Preferred Furnishings",
    "Premier Woodcraft",
)
DAY20261205_PDFS = (
    "Playmor.pdf",
    "PolyFusion_Designs_LLC.pdf",
    "PonVue_Creations.pdf",
    "Preferred_Furnishings.pdf",
    "Premier_Woodcraft.pdf",
)
DAY20261206_BUILDERS = (
    "Prestige Furniture",
    "Quad M Rustics",
    "Quality Fabrications",
    "Rock Country Furniture",
)
DAY20261206_PDFS = (
    "Prestige_Furniture.pdf",
    "Quad_M_Rustics.pdf",
    "Quality_Fabrications.pdf",
    "Rock_Country_Furniture.pdf",
)
DAY20261207_BUILDERS = (
    "Sandtree Heirloom Furniture",
    "Schrock's Furniture",
    "Sharp Run Wood",
)
DAY20261207_PDFS = (
    "Sandtree_Heirloom_Furniture.pdf",
    "Schrock_s_Furniture.pdf",
    "Sharp_Run_Wood.pdf",
)
DAY20261208_BUILDERS = (
    "Siesta Outdoors",
    "Signature Designs",
    "Signature Woodworks",
    "Southedge Furniture",
    "Spotts Road Woodworks LLC",
)
DAY20261208_PDFS = (
    "Siesta_Outdoors.pdf",
    "Signature_Designs.pdf",
    "Signature_Woodworks.pdf",
    "Southedge_Furniture.pdf",
    "Spotts_Road_Woodworks_LLC.pdf",
)
DAY20261209_BUILDERS = (
    "Spring Valley Woodshop",
    "Star Tech Poly",
    "Stone River Furniture",
    "Stoney Acres Furniture",
    "Sunrise Cabinets",
)
DAY20261209_PDFS = (
    "Spring_Valley_Woodshop.pdf",
    "Star_Tech_Poly.pdf",
    "Stone_River_Furniture.pdf",
    "Stoney_Acres_Furniture.pdf",
    "Sunrise_Cabinets.pdf",
)
DAY20261210_BUILDERS = (
    "SunRise Wood",
    "Superior Woodcrafts",
    "TH Woodcraft",
    "Timberside Woodworking",
    "Troy Acres",
)
DAY20261210_PDFS = (
    "SunRise_Wood.pdf",
    "Superior_Woodcrafts.pdf",
    "TH_Woodcraft.pdf",
    "Timberside_Woodworking.pdf",
    "Troy_Acres.pdf",
)
DAY20261211_BUILDERS = (
    "Troyer Design Company",
    "Troyer Ridge Furniture",
    "True Wood Furniture",
    "TrueHaven Outdoors LLC",
    "Trusty Wood",
)
DAY20261211_PDFS = (
    "Troyer_Design_Company.pdf",
    "Troyer_Ridge_Furniture.pdf",
    "True_Wood_Furniture.pdf",
    "TrueHaven_Outdoors_LLC.pdf",
    "Trusty_Wood.pdf",
)
# LuxCraft landed after the day packs. Strip it with the other post-Rainbow
# builders so the pinned pre-Rainbow hashes stay valid.
LUXCRAFT_BUILDERS = ("LuxCraft",)
LUXCRAFT_PDFS = ("LuxCraft.pdf",)
DAY20261212_BUILDERS = (
    "Unique Creations",
    "Veraluxe",
    "Walnut Lane Poly",
    "Wengerd Wood Products",
)
DAY20261212_PDFS = (
    "Unique_Creations.pdf",
    "Veraluxe.pdf",
    "Walnut_Lane_Poly.pdf",
    "Wengerd_Wood_Products.pdf",
)
DAY20261213_BUILDERS = (
    "Wildwood Rustic Creations",
    "Windy Acres",
    "Wood Grains and Resin",
    "Woodland Woodworking",
    "Y&M Chair",
)
DAY20261213_PDFS = (
    "Wildwood_Rustic_Creations.pdf",
    "Windy_Acres.pdf",
    "Wood_Grains_and_Resin.pdf",
    "Woodland_Woodworking.pdf",
    "Y_M_Chair.pdf",
)
DAY20261214_BUILDERS = (
    "Y&T Woodcraft",
    "Yoder's Rocker Shop",
    "Yoder's Woodworking",
)
DAY20261214_PDFS = (
    "Y_T_Woodcraft.pdf",
    "Yoder_s_Rocker_Shop.pdf",
    "Yoder_s_Woodworking.pdf",
)
# Sara Allen Furniture landed after the day packs. Strip it with the other
# post-Rainbow builders so the pinned pre-Rainbow hashes stay valid.
SARA_ALLEN_BUILDERS = ("Sara Allen Furniture",)
SARA_ALLEN_PDFS = ("Sara_Allen_Furniture.pdf",)
# Country Hill, West Point, and archive batch 1 landed after the day packs.
# Strip them so the pinned pre-Rainbow hashes stay valid. Archive batch 1
# is retail pass-through (multiplier 1.0).
COUNTRY_HILL_BUILDERS = ("Country Hill Rocker Shop",)
COUNTRY_HILL_PDFS = ("Country_Hill_Rocker_Shop.pdf",)
WEST_POINT_BUILDERS = ("West Point Woodworking",)
WEST_POINT_PDFS = ("West_Point_Woodworking.pdf",)
ARCHIVE_BATCH1_BUILDERS = (
    "Barnwood Furniture",
    "Levi's Outdoor Furniture",
    "Meadow Rock Furniture",
    "Millers Woodshop",
    "Ridgeview Woodcraft",
)
ARCHIVE_BATCH1_PDFS = (
    "Barnwood_Furniture.pdf",
    "Levi_s_Outdoor_Furniture.pdf",
    "Meadow_Rock_Furniture.pdf",
    "Millers_Woodshop.pdf",
    "Ridgeview_Woodcraft.pdf",
)
# Archive batch 2 landed after batch 1. Strip these so the pinned
# pre-Rainbow hashes stay valid. Gable Valley is retail pass-through (1.0).
ARCHIVE_BATCH2_BUILDERS = (
    "Gable Valley",
    "Glenmont Furniture Company",
    "Hickory Lane Woodworking",
    "Hobby Hill Woodworking",
    "Pioneer Woodworking",
)
ARCHIVE_BATCH2_PDFS = (
    "Gable_Valley.pdf",
    "Glenmont_Furniture_Company.pdf",
    "Hickory_Lane_Woodworking.pdf",
    "Hobby_Hill_Woodworking.pdf",
    "Pioneer_Woodworking.pdf",
)
# Spectrum Finishing landed after archive batch 2. Strip it so the pinned
# pre-Rainbow hashes stay valid. Multiplier is 2.7, not pass-through.
SPECTRUM_BUILDERS = ("Spectrum Finishing",)
SPECTRUM_PDFS = ("Spectrum_Finishing.pdf",)
# Archive batch 3 landed after Spectrum. Strip these so the pinned
# pre-Rainbow hashes stay valid. Weavers Custom Finishing is 2.7.
# The other four are retail pass-through (1.0).
ARCHIVE_BATCH3_BUILDERS = (
    "A&J Woodworking",
    "Creative Wood Design",
    "Schwartz Creations",
    "Schwartz Woodworking",
    "Weavers Custom Finishing",
)
ARCHIVE_BATCH3_PDFS = (
    "A_J_Woodworking.pdf",
    "Creative_Wood_Design.pdf",
    "Schwartz_Creations.pdf",
    "Schwartz_Woodworking.pdf",
    "Weavers_Custom_Finishing.pdf",
)
ARCHIVE_BATCH4_BUILDERS = (
    "Beaverdam Outdoor",
    "Genuine Oak Designs",
    "Rustic Barrel Designs",
    "Salt Creek Tables",
)
ARCHIVE_BATCH4_PDFS = (
    "Beaverdam_Outdoor.pdf",
    "Genuine_Oak_Designs.pdf",
    "Rustic_Barrel_Designs.pdf",
    "Salt_Creek_Tables.pdf",
)

# data/builders.json and data/multipliers.json with the Rainbow Bedding
# entry removed, re-serialized via the shared save_* helpers — i.e. `main`
# as of the Viztech day20261202 merge (Nisley Cabinet LLC added upstream of
# this branch), before Rainbow Bedding existed.
# Re-pinned when Lamb Woodworking's stored dates moved to the 2027 list.
# Re-pinned when Smith Brothers' stored dates moved to the Fall 2026 list
# (price_list_date 2026-09-16, updated 2026-12-11).
# Re-pinned when Woodside Woodworks gained price_list_date 2026-03-17.
# Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Hogback Design And Finishing price_list_date moved to
# 2026-04-01. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Hogback Design And Finishing updated moved to 2026-12-11.
# Re-pinned when Woodside Woodworks updated moved to 2026-12-12.
# price_list_date stays 2026-03-17. Every other pre-Rainbow entry is still
# in this hash.
# Re-pinned when 200 Woodcraft gained price_list_date 2026-04-06 and
# updated 2026-12-12. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Barkman Furniture gained price_list_date 2026-06-01 and
# updated moved to 2026-12-12, on top of the 200 Woodcraft pin. Every other
# pre-Rainbow entry is still in this hash.
# Re-pinned when Five Star Tables updated moved to 2026-12-12, on top of
# the Barkman Furniture pin. price_list_date stays 2026-05-01. Every other
# pre-Rainbow entry is still in this hash.
# Re-pinned when Bluestone Poly was removed from the catalog, on top of the
# Five Star Tables pin. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Dutch Creek Design updated moved to 2026-12-18. Every other
# pre-Rainbow entry is still in this hash.
# Re-pinned when FN Chairs updated moved to 2026-12-18 after the upholstery
# rebuild, on top of the Dutch Creek pin. price_list_date stays 2026-09-01.
# Every other pre-Rainbow entry is still in this hash.
# Re-pinned when the seven Savannah Batch A builders moved updated to
# 2026-12-18, on top of the FN Chairs pin. Every other pre-Rainbow entry is
# still in this hash.
# Re-pinned when the six Savannah Batch B builders moved updated to
# 2026-12-19, on top of the Batch A pin. Every other pre-Rainbow entry is
# still in this hash.
# Re-pinned when Five Star Tables moved updated to 2026-12-19 for the
# Savannah Batch C rebuild. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when the five Savannah Batch D builders moved updated to
# 2026-12-20. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Smith Brothers' stored dates moved to the Dec 14, 2026 list
# (price_list_date 2026-12-14, updated 2026-12-21).
# Re-pinned when D&E Workshop updated moved to 2026-12-21 and gained
# price_list_date 2026-06-01, on top of the Smith Brothers pin. Every other
# pre-Rainbow entry is still in this hash.
# Re-pinned when Hershy Way LTD and Hoosier Poly moved updated to
# 2026-12-21 for the Savannah Batch E rebuild, on top of the D&E Workshop
# pin. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Dutch Boy Poly, Ashery Oak, Black Horse Furniture, and
# Brookside Home Furnishings moved updated to 2026-12-24 and gained
# price_list_date values for Missing-Price Batch 1. Every other
# pre-Rainbow entry is still in this hash.
# Re-pinned when Country Cupola, Dry Creek Furniture, D&N Wood Design, and
# Arista Wood moved updated to 2026-12-24 and gained price_list_date values
# for Missing-Price Batch 2. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Hilltop Hickory Furniture, Fireside Log, Nisley Cabinet LLC,
# and J&M Woodworking moved updated to 2026-12-25 for Missing-Price Batch 3,
# and Hilltop gained price_list_date 2026-03-01. Every other pre-Rainbow
# entry is still in this hash.
# Re-pinned when Smith Brothers updated moved to 2026-12-28 after re-importing
# the Dec 28 source. The compressed PDF bytes match main, so price_list_date
# stays 2026-12-14. Every other pre-Rainbow entry is still in this hash.
# Re-pinned when Artisan Chairs moved to the 2027 price list
# (price_list_date 2027-01-01, updated 2026-12-30). Multiplier stays 2.7.
# Every other pre-Rainbow entry is still in this hash.
BUILDERS_JSON_WITHOUT_RAINBOW_SHA256 = (
    "3f8a7b20c2ce4f33f22332f237b045d9126f55d8a1a50c38a040500e0596bd93"
)
MULTIPLIERS_JSON_WITHOUT_RAINBOW_SHA256 = (
    "8d7e55a3707cf3c46b22ea6cd8ec23e071484be218100e0a8cfecba79e85427c"
)

# Every other builder's sheets/*.pdf (now 101, after Bluestone Poly was
# removed; previously 102 after the Viztech day20261202 builder
# (Nisley Cabinet LLC) merged in from main), sorted by
# filename, filename+bytes concatenated then hashed — before
# Rainbow_Bedding.pdf.
# Re-pinned after Maple Lane Woodshop was regenerated so eighths fractions
# are drawn from DejaVu instead of a ZapfDingbats box. Later day-pack PDFs
# stay outside this hash.
# Re-pinned when sheets/Hogback_Design_And_Finishing.pdf was rebuilt from
# the visible Pricing sheet, and again when that PDF was regenerated so the
# page banner reads Updated Dec 11, 2026. Every other pre-Rainbow PDF is
# still in this hash.
# Re-pinned when sheets/Lamb_Woodworking.pdf was replaced from the 2027 list,
# again when that PDF was regenerated (shared option pages, pinned logo name),
# and again when em dashes and en dashes were removed from its text.
# Re-pinned when sheets/Smith_Brothers.pdf was replaced with the Fall 2026
# retail book (Foothills cover only; pricing pages unchanged).
# Re-pinned when sheets/Woodside_Woodworks.pdf was regenerated as a readable
# finished-only retail book, and again when the custom-size add prints as a
# percentage (30% / 20% / 15%) instead of a per-inch dollar rate.
# Re-pinned when pedestal height adds that sit in column N print as retail.
# Re-pinned when sheets/Woodside_Woodworks.pdf was rebuilt so the banner
# reads Updated Dec 12, 2026 and unpriced size rows are not emitted.
# Re-pinned when that book was rebuilt again so leaf headers name
# self-storing leaves, the finishing table is not titled PCL Color List,
# the corner-radius note keeps "except", and note-only pages are gone.
# Hogback and Smith Brothers PDFs are the copies from main.
# Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/200_Woodcraft.pdf was rebuilt from the April 6, 2026
# list. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Barkman_Furniture.pdf was rebuilt from the June 2026
# master, August 2026 Ellison Office, and June 2026 Quick Ship lists, on top
# of the 200 Woodcraft PDF. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Five_Star_Tables.pdf was rebuilt from the dining and
# saw-marked workbooks, on top of the Barkman Furniture PDF. Every other
# pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Woodside_Woodworks.pdf was rebuilt again for the
# clarity fixes above, on top of the Five Star Tables PDF. Every other
# pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Bluestone_Poly.pdf was removed, on top of the
# Woodside Woodworks PDF. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Dutch_Creek_Design.pdf was rebuilt from the 2026
# bookcase and furniture lists. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/FN_Chairs.pdf was rebuilt with finished upholstery
# add-ons, repeating wood and fabric headers, and no dealer wording, on top
# of the Dutch Creek PDF. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when the seven Savannah Batch A PDFs were rebuilt with repeating
# wood headers and finished retail prices, on top of the FN Chairs PDF.
# Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Buckeye_Rockers.pdf dropped quantity discount tiers
# and sample tools. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when the six Savannah Batch B PDFs were rebuilt with repeating
# wood headers and finished retail prices, on top of the Buckeye pin. Every
# other pre-Rainbow PDF is still in this hash.
# Re-pinned when Townline option tables kept N/C rows as data and Hoosier
# Home blanked the Charleston low outlier, on top of the Batch B pin. Every
# other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Five_Star_Tables.pdf was rebuilt for Savannah Batch C
# with repeating Oak and Wormy Maple headers. Every other pre-Rainbow PDF is
# still in this hash.
# Re-pinned when the five Savannah Batch D PDFs were rebuilt. Every other
# pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Smith_Brothers.pdf was replaced with the Dec 14, 2026
# retail book (Foothills cover already on the source; pricing pages unchanged).
# Re-pinned when sheets/D_E_Workshop.pdf was rebuilt from the June 1, 2026
# Wholesale list with finished retail prices, on top of the Smith Brothers
# PDF. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Hershy_Way_LTD.pdf and sheets/Hoosier_Poly.pdf were
# rebuilt for Savannah Batch E, on top of the D&E Workshop PDF. Every other
# pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Dutch_Boy_Poly.pdf, sheets/Ashery_Oak.pdf,
# sheets/Black_Horse_Furniture.pdf, and sheets/Brookside_Home_Furnishings.pdf
# were rebuilt with finished retail prices, on top of the Savannah Batch E
# PDFs. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Country_Cupola.pdf, sheets/Dry_Creek_Furniture.pdf,
# sheets/D_N_Wood_Design.pdf, and sheets/Arista_Wood.pdf were rebuilt with
# finished retail prices, on top of the Missing-Price Batch 1 PDFs. Every
# other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Hilltop_Hickory_Furniture.pdf, sheets/Fireside_Log.pdf,
# sheets/Nisley_Cabinet_LLC.pdf, and sheets/J_M_Woodworking.pdf were rebuilt
# with finished retail prices, on top of the Missing-Price Batch 2 PDFs.
# Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Artisan_Chairs.pdf was rebuilt from the 2027
# Wholesale list with finished retail prices, including rough-sawn finished
# prices and the Nail Heads add-on. Every other pre-Rainbow PDF is still in
# this hash.
# Re-pinned when sheets/Artisan_Chairs.pdf was rebuilt again for the 2027
# layout review: per-collection wood headers, Page 1 add-on labels, and
# removal of the stale 2024 notice and Internet Policy line. Prices are
# unchanged. Every other pre-Rainbow PDF is still in this hash.
# Re-pinned when sheets/Artisan_Chairs.pdf was packed back into flowing
# Style tables so standard collections no longer page-break one per page.
# Prices are unchanged. Every other pre-Rainbow PDF is still in this hash.
OTHER_PDFS_SHA256 = "df08792944887e34f73f0862da6c84965dd59786bb3ebea1d8b5ea7cb5b97ed3"


def test_shared_scripts_byte_identical_to_pre_change_baseline():
    """pdf_builder.py / price_list_date.py / viztech_book.py / etc. are untouched."""
    for name, expected in SHARED_SCRIPT_SHA256.items():
        path = REPO_ROOT / "scripts" / name
        got = hashlib.sha256(path.read_bytes()).hexdigest()
        assert got == expected, f"scripts/{name} changed from its pre-Rainbow-Bedding content"


def test_builders_json_adds_only_rainbow_bedding():
    builders = load_builders(REPO_ROOT / "data" / "builders.json")
    names = [b["name"] for b in builders]
    assert names.count(BUILDER_NAME) == 1
    for name in DAY20261203_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261204_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261205_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261206_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261207_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261208_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261209_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261210_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261211_BUILDERS:
        assert names.count(name) == 1
    for name in LUXCRAFT_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261212_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261213_BUILDERS:
        assert names.count(name) == 1
    for name in DAY20261214_BUILDERS:
        assert names.count(name) == 1
    for name in SARA_ALLEN_BUILDERS:
        assert names.count(name) == 1
    for name in COUNTRY_HILL_BUILDERS:
        assert names.count(name) == 1
    for name in WEST_POINT_BUILDERS:
        assert names.count(name) == 1
    for name in ARCHIVE_BATCH1_BUILDERS:
        assert names.count(name) == 1
    for name in ARCHIVE_BATCH2_BUILDERS:
        assert names.count(name) == 1
    for name in SPECTRUM_BUILDERS:
        assert names.count(name) == 1
    for name in ARCHIVE_BATCH3_BUILDERS:
        assert names.count(name) == 1
    for name in ARCHIVE_BATCH4_BUILDERS:
        assert names.count(name) == 1
    added = {
        BUILDER_NAME,
        *DAY20261203_BUILDERS,
        *DAY20261204_BUILDERS,
        *DAY20261205_BUILDERS,
        *DAY20261206_BUILDERS,
        *DAY20261207_BUILDERS,
        *DAY20261208_BUILDERS,
        *DAY20261209_BUILDERS,
        *DAY20261210_BUILDERS,
        *DAY20261211_BUILDERS,
        *LUXCRAFT_BUILDERS,
        *DAY20261212_BUILDERS,
        *DAY20261213_BUILDERS,
        *DAY20261214_BUILDERS,
        *SARA_ALLEN_BUILDERS,
        *COUNTRY_HILL_BUILDERS,
        *WEST_POINT_BUILDERS,
        *ARCHIVE_BATCH1_BUILDERS,
        *ARCHIVE_BATCH2_BUILDERS,
        *SPECTRUM_BUILDERS,
        *ARCHIVE_BATCH3_BUILDERS,
        *ARCHIVE_BATCH4_BUILDERS,
    }
    without = [b for b in builders if b["name"] not in added]

    import tempfile

    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "builders.json"
        save_builders(without, path=out)
        got = hashlib.sha256(out.read_bytes()).hexdigest()
    assert got == BUILDERS_JSON_WITHOUT_RAINBOW_SHA256, (
        "data/builders.json changed an entry other than Rainbow Bedding or the later day-pack builders"
    )


def test_multipliers_json_adds_only_rainbow_bedding():
    multipliers = load_multipliers(REPO_ROOT / "data" / "multipliers.json")
    assert multipliers.get(BUILDER_NAME) == MULTIPLIER_DEFAULT
    for name in DAY20261203_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261204_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261205_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261206_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261207_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261208_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261209_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261210_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261211_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in LUXCRAFT_BUILDERS:
        assert multipliers.get(name) == 2.5
    for name in DAY20261212_BUILDERS:
        if name == "Walnut Lane Poly":
            assert multipliers.get(name) == 3.0
        else:
            assert multipliers.get(name) == 2.7
    for name in DAY20261213_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in DAY20261214_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in SARA_ALLEN_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in COUNTRY_HILL_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in WEST_POINT_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in ARCHIVE_BATCH1_BUILDERS:
        assert multipliers.get(name) == 1.0
    for name in ARCHIVE_BATCH2_BUILDERS:
        if name == "Gable Valley":
            assert multipliers.get(name) == 1.0
        else:
            assert multipliers.get(name) == 2.7
    for name in SPECTRUM_BUILDERS:
        assert multipliers.get(name) == 2.7
    for name in ARCHIVE_BATCH3_BUILDERS:
        if name == "Weavers Custom Finishing":
            assert multipliers.get(name) == 2.7
        else:
            assert multipliers.get(name) == 1.0
    for name in ARCHIVE_BATCH4_BUILDERS:
        if name in {"Beaverdam Outdoor", "Rustic Barrel Designs"}:
            assert multipliers.get(name) == 2.7
        else:
            assert multipliers.get(name) == 1.0
    added = {
        BUILDER_NAME,
        *DAY20261203_BUILDERS,
        *DAY20261204_BUILDERS,
        *DAY20261205_BUILDERS,
        *DAY20261206_BUILDERS,
        *DAY20261207_BUILDERS,
        *DAY20261208_BUILDERS,
        *DAY20261209_BUILDERS,
        *DAY20261210_BUILDERS,
        *DAY20261211_BUILDERS,
        *LUXCRAFT_BUILDERS,
        *DAY20261212_BUILDERS,
        *DAY20261213_BUILDERS,
        *DAY20261214_BUILDERS,
        *SARA_ALLEN_BUILDERS,
        *COUNTRY_HILL_BUILDERS,
        *WEST_POINT_BUILDERS,
        *ARCHIVE_BATCH1_BUILDERS,
        *ARCHIVE_BATCH2_BUILDERS,
        *SPECTRUM_BUILDERS,
        *ARCHIVE_BATCH3_BUILDERS,
        *ARCHIVE_BATCH4_BUILDERS,
    }
    without = {k: v for k, v in multipliers.items() if k not in added}

    import tempfile

    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "multipliers.json"
        save_multipliers(without, path=out)
        got = hashlib.sha256(out.read_bytes()).hexdigest()
    assert got == MULTIPLIERS_JSON_WITHOUT_RAINBOW_SHA256, (
        "data/multipliers.json changed an entry other than Rainbow Bedding or the later day-pack builders"
    )


def test_only_one_new_pdf_and_other_builders_pdfs_are_byte_identical():
    sheets_dir = REPO_ROOT / "sheets"
    rainbow_pdf = sheets_dir / "Rainbow_Bedding.pdf"
    if not rainbow_pdf.is_file():
        pytest.skip("sheets/Rainbow_Bedding.pdf not built in this workspace")

    for name in DAY20261203_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261204_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261205_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261206_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261207_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261208_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261209_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261210_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261211_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in LUXCRAFT_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261212_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261213_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in DAY20261214_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in SARA_ALLEN_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in COUNTRY_HILL_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in WEST_POINT_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in ARCHIVE_BATCH1_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in ARCHIVE_BATCH2_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in SPECTRUM_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in ARCHIVE_BATCH3_PDFS:
        assert (sheets_dir / name).is_file(), name
    for name in ARCHIVE_BATCH4_PDFS:
        assert (sheets_dir / name).is_file(), name
    excluded = {
        "Rainbow_Bedding.pdf",
        *DAY20261203_PDFS,
        *DAY20261204_PDFS,
        *DAY20261205_PDFS,
        *DAY20261206_PDFS,
        *DAY20261207_PDFS,
        *DAY20261208_PDFS,
        *DAY20261209_PDFS,
        *DAY20261210_PDFS,
        *DAY20261211_PDFS,
        *LUXCRAFT_PDFS,
        *DAY20261212_PDFS,
        *DAY20261213_PDFS,
        *DAY20261214_PDFS,
        *SARA_ALLEN_PDFS,
        *COUNTRY_HILL_PDFS,
        *WEST_POINT_PDFS,
        *ARCHIVE_BATCH1_PDFS,
        *ARCHIVE_BATCH2_PDFS,
        *SPECTRUM_PDFS,
        *ARCHIVE_BATCH3_PDFS,
        *ARCHIVE_BATCH4_PDFS,
    }
    others = sorted(p for p in sheets_dir.glob("*.pdf") if p.name not in excluded)
    h = hashlib.sha256()
    for p in others:
        h.update(p.name.encode())
        h.update(p.read_bytes())
    assert h.hexdigest() == OTHER_PDFS_SHA256, (
        "an existing builder's PDF changed; only Rainbow Bedding and later day-pack PDFs should be new"
    )


def test_multiplier_is_2_82_not_2_7():
    assert MULTIPLIER_DEFAULT == 2.82


def test_retail_ceil_decimal_no_float_no_banker_rounding_look_alike():
    # 417.0 is an invented, deliberately non-round look-alike cost (not a
    # real Rainbow value on any sheet, visible or hidden): ceil(417 x 2.82)
    # = ceil(1175.94) = 1176, never truncated/floored.
    assert retail_whole_dollar(417.0, 2.82) == 1176
    # 100.01 * 2.82 = 282.0282 -> ceil to 283, never truncated/floored.
    assert retail_whole_dollar(100.01, 2.82) == 283
    # 313.0 is likewise an invented, non-round look-alike cost: ceil(313 x
    # 2.82) = ceil(882.66) = 883. Non-round values are used throughout this
    # file (rather than round multiples of 5, which is how every real
    # Rainbow Bedding wholesale cost is expressed) to avoid any coincidental
    # collision with a real value on a sheet this test can't inspect.
    assert retail_whole_dollar(313.0, 2.82) == 883
    # Banker's rounding would round 0.5 to even; ceil must always round up
    # regardless of parity.
    assert retail_whole_dollar(100.5, 2.82) == 284  # 283.41 -> 284
    assert retail_whole_dollar(101.5, 2.82) == 287  # 286.23 -> 287


def test_is_rainbow_bedding_workbook_signature(tmp_path: Path):
    import openpyxl

    wb = openpyxl.Workbook()
    wb.active.title = "Quiet Night"
    for extra in ("Elite", "Chrysalis", "frames & protectors"):
        wb.create_sheet(extra)
    p = tmp_path / "rainbow-bedding__look_alike.xlsx"
    wb.save(p)
    wb.close()
    assert is_rainbow_bedding_workbook(p) is True

    not_rainbow = tmp_path / "other__look_alike.xlsx"
    wb2 = openpyxl.Workbook()
    wb2.active.title = "Sheet1"
    wb2.save(not_rainbow)
    wb2.close()
    assert is_rainbow_bedding_workbook(not_rainbow) is False


def _sku_rows(result):
    return [pr for pr in result.rows if pr.kind == RowKind.SKU]


# Real sheets place each size's (item-number, price) pair 3 columns apart,
# starting at column 1 (column 0 holds the row's description) — see
# ``SIZE_COLUMNS`` in scripts/rainbow_bedding.py. These helpers build
# look-alike rows with that exact spacing so the column-position checks
# (``_is_size_header_row``, ``_is_item_number_subheader_row``) fire the
# same way they do against the real workbook.
def _grid_header_row(labels: list[str]) -> list:
    row: list = [None] * (1 + 3 * len(labels))
    for i, label in enumerate(labels):
        row[1 + 3 * i] = label
    return row


def _grid_subheader_row(n: int) -> list:
    row: list = [None] * (1 + 3 * n)
    for i in range(n):
        row[1 + 3 * i] = "Item number"
        row[2 + 3 * i] = "PRICE"
    return row


def _grid_data_row(desc: str, entries: list[tuple]) -> list:
    row: list = [None] * (1 + 3 * len(entries))
    row[0] = desc
    for i, (sku, price) in enumerate(entries):
        row[1 + 3 * i] = sku
        row[2 + 3 * i] = price
    return row


def test_grid_sheet_look_alike_prints_every_priced_sku_by_size():
    """Six-size grid with made-up SKUs/prices; one made-up 'Not available' cell.

    117.0/143.0/163.0/102.0/211.0 are invented, deliberately non-round
    look-alike costs, not real Rainbow Bedding wholesale values (real
    costs are always round multiples of 5).
    """
    labels = ["Twin", "TwinXL", "Full", "Queen", "King", "California King"]
    rows = [
        _grid_header_row(labels),
        _grid_subheader_row(len(labels)),
        _grid_data_row(
            "Sample Firm",
            [
                ("ZZ-FF-33", 117.0),
                ("ZZ-FF-3X", 102.0),
                ("ZZ-FF-46", 143.0),
                ("ZZ-FF-50", 163.0),
                ("Not available", None),
                ("ZZ-FF-60", 211.0),
            ],
        ),
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    skus = _sku_rows(result)
    # King column was "Not available" -> omitted entirely, never printed.
    assert {s.cells[2] for s in skus} == {"ZZ-FF-33", "ZZ-FF-3X", "ZZ-FF-46", "ZZ-FF-50", "ZZ-FF-60"}
    assert len(skus) == 5
    assert result.sku_retail["ZZ-FF-33"] == retail_whole_dollar(117.0, 2.82)
    assert result.sku_retail["ZZ-FF-60"] == retail_whole_dollar(211.0, 2.82)
    assert not any("Not available" in str(c) for pr in result.rows for c in pr.cells)


def test_header_never_orphaned_from_first_data_row_look_alike():
    """A bare category label sits between a grid header and its first data
    row (mirrors the real Trundle sheet's "Foam mattress with..." labels).
    The first TABLE_HEADER row must always be immediately followed by a
    SKU row, never left dangling before a SUBHEAD."""
    # ``_is_size_header_row`` requires >= 3 size-word hits at the fixed
    # SIZE_COLUMNS positions, so every grid look-alike below needs >= 3
    # size labels even when only testing a subset of the real six.
    # 53.0/73.0/83.0 are invented look-alike costs, not real Rainbow
    # Bedding wholesale values.
    labels = ["Twin", "Full", "Queen"]
    rows = [
        _grid_header_row(labels),
        _grid_subheader_row(len(labels)),
        ["Category label with no price"],
        _grid_data_row("Sample item", [("YY-33", 53.0), ("YY-46", 73.0), ("YY-50", 83.0)]),
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    kinds = [pr.kind for pr in result.rows]
    header_idx = kinds.index(RowKind.TABLE_HEADER)
    assert kinds[header_idx + 1] == RowKind.SKU


def test_isolated_one_size_accessory_in_grid_gets_no_size_label_look_alike():
    """An accessory that happens to land in one of the grid's size columns
    (mirrors the real 'Leggett & Platt headboard bracket' SKU 4B9630,
    which sat under the TwinXL column of a Motion bases grid) must get a
    blank/"—" Size — not the grid's size label — because it is a
    standalone one-size item, not a size-specific product variant. It is
    recognizable because, unlike every real per-size grid row, it sits
    alone after a sheet gap (a blank row) with data in only one slot."""
    labels = ["Twin", "TwinXL (x2 for split king)", "Full"]
    rows = [
        _grid_header_row(labels),
        _grid_subheader_row(len(labels)),
        # A real per-size motion-base-style row: genuinely available in
        # only one size, but *not* isolated — immediately follows the
        # header/subheader with no blank-row gap. Must keep its size label.
        _grid_data_row("Motion base model", [(None, None), ("MB-3X", 419.0), (None, None)]),
        [None, None, None, None, None, None],  # sheet gap
        # The accessory: also only one populated slot, but isolated by the
        # blank row above with no new header/mode trigger in between.
        # 37.0 is an invented look-alike cost, not any real Rainbow
        # Bedding wholesale value.
        _grid_data_row("Headboard bracket accessory", [(None, None), ("HB-9999", 37.0), (None, None)]),
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    skus = _sku_rows(result)

    motion_row = next(s for s in skus if s.cells[2] == "MB-3X")
    assert motion_row.cells[1] == "TwinXL (x2 for split king)"

    bracket_row = next(s for s in skus if s.cells[2] == "HB-9999")
    assert bracket_row.cells[1] == "—"
    assert bracket_row.cells[3] == f"${retail_whole_dollar(37.0, 2.82):,}"


def test_split_queen_look_alike():
    # 33.0/43.0/53.0/47.0 are invented look-alike costs, not real Rainbow
    # Bedding wholesale values.
    labels = ["Twin", "Full", "Queen"]
    rows = [
        _grid_header_row(labels),
        _grid_subheader_row(len(labels)),
        _grid_data_row("Sample base", [("YB-33", 33.0), ("YB-46", 43.0), ("YB-50", 53.0)]),
        [None, None, None, None, None, "Split Queen"],
        ["Sample base", None, None, None, None, "YB-50S", 47.0],
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    skus = _sku_rows(result)
    split_queen_rows = [s for s in skus if s.cells[1] == "Split Queen"]
    assert len(split_queen_rows) == 1
    assert split_queen_rows[0].cells[2] == "YB-50S"
    assert split_queen_rows[0].cells[3] == f"${retail_whole_dollar(47.0, 2.82):,}"


def test_onesize_items_look_alike_including_no_digit_sku():
    """A one-size table with a no-digit SKU (mirrors the real 'adj-leg').

    11.0/13.0 are invented look-alike costs, not real Rainbow Bedding
    wholesale values.
    """
    rows = [
        ["Accessories"],
        # "Item Number" header column has a description column before it,
        # just like the real one-size tables (e.g. Frames & Accessories).
        [None, "Item Number", "Price"],
        ["Widget stand", "WS-1", 11.0],
        # A real-world look-alike: an accessory code with no digits at all.
        ["Leg extender", "leg-ext", 13.0],
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    skus = {s.cells[2] for s in _sku_rows(result)}
    assert skus == {"WS-1", "leg-ext"}


def test_cool_touch_upcharge_table_look_alike_no_invented_skus():
    # 117.0/143.0/163.0/23.0/41.0/49.0 are invented, deliberately
    # non-round look-alike costs, not real Rainbow Bedding wholesale
    # values.
    labels = ["Twin", "Full", "Queen"]
    rows = [
        _grid_header_row(labels),
        _grid_subheader_row(len(labels)),
        _grid_data_row(
            "Sample Firm", [("QQ-FF-33", 117.0), ("QQ-FF-46", 143.0), ("QQ-FF-50", 163.0)]
        ),
        ["Cool touch cover options"],
        ["Upcharge", "Twin", "Full", "Queen"],
        # Upcharge price sits at the same (pos + 1) column as the grid's
        # price column for each size; the item-number column is unused.
        ["one side – C1 suffix (e.g. QQ-FF-46-C1)", None, 23.0, None, None, 41.0, None, None, 49.0],
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    skus = _sku_rows(result)
    upcharge_rows = [s for s in skus if s.cells[2] == "—"]
    assert len(upcharge_rows) == 3
    assert {s.cells[1] for s in upcharge_rows} == {"Twin", "Full", "Queen"}
    assert any(s.cells[3] == f"${retail_whole_dollar(23.0, 2.82):,}" for s in upcharge_rows)
    # The upcharge table never invents a concrete SKU for the cover itself.
    assert not any(s.cells[2].startswith("QQ-FF") and "C1" in s.cells[2] for s in skus)


def test_mark_up_sheet_text_never_reaches_output():
    from scripts.rainbow_bedding import SKIP_SHEET_RE

    assert SKIP_SHEET_RE.match("mark-up")
    assert SKIP_SHEET_RE.match("markup")
    assert not SKIP_SHEET_RE.match("Quiet Night")


def test_forbidden_wording_absent_from_look_alike_sheets():
    # 93.0 is an invented look-alike cost, not a real Rainbow Bedding
    # wholesale value.
    rows = [
        ["Item", "Twin", None],
        [None, "Item number", "PRICE"],
        ["Sample item", "AA-11", 93.0],
        ["Call for pricing on special orders"],
        ["Dealer cost sheet — wholesale only, contact rep@example.com 555-123-4567"],
    ]
    result = parse_rainbow_bedding_sheet("Look-alike", rows, multiplier=2.82)
    bad = rainbow_bedding_forbidden_text(result.rows)
    assert not bad, bad


def test_process_workbook_look_alike_end_to_end(tmp_path: Path):
    """Build a tiny synthetic workbook (not the real upload) end to end."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Quiet Night"
    labels = ["Twin", "Full", "Queen"]
    ws.append(_grid_header_row(labels))
    ws.append(_grid_subheader_row(len(labels)))
    # 117.0/143.0/163.0 are invented, deliberately non-round look-alike
    # costs, not real Rainbow Bedding wholesale values.
    ws.append(
        _grid_data_row(
            "Sample Firm", [("LA-FF-33", 117.0), ("LA-FF-46", 143.0), ("LA-FF-50", 163.0)]
        )
    )

    wb.create_sheet("Elite")
    wb.create_sheet("Chrysalis")
    wb.create_sheet("frames & protectors")
    markup = wb.create_sheet("mark-up")
    markup.append(["Dealer wholesale margin calculator — call for quote"])

    p = tmp_path / "rainbow-bedding__look_alike.xlsx"
    wb.save(p)
    wb.close()

    assert is_rainbow_bedding_workbook(p)
    result = process_rainbow_bedding_workbook(p, multiplier=2.82)
    assert result.sku_retail == {
        "LA-FF-33": retail_whole_dollar(117.0, 2.82),
        "LA-FF-46": retail_whole_dollar(143.0, 2.82),
        "LA-FF-50": retail_whole_dollar(163.0, 2.82),
    }
    assert not rainbow_bedding_forbidden_text(result.rows)
    joined = " ".join(str(c) for pr in result.rows for c in pr.cells)
    assert "mark-up" not in joined.lower()
    assert "margin calculator" not in joined.lower()
