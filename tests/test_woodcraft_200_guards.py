"""Guards for the 200 Woodcraft retail price list.

Item rows below are the retail book identity (SKU, description, dimensions).
They do not include wholesale amounts. The staged workbooks stay outside git;
the regen test skips when those files are not on the machine.
"""

from __future__ import annotations

import re
from pathlib import Path

import pdfplumber
import pytest

from scripts.builders_data import load_builders
from scripts.multipliers_data import load_multipliers
from scripts.woodcraft_200_book import (
    BENNING_SKU,
    BUILDER_NAME,
    DOC_TITLE,
    PAGE_SUBTITLE,
    PAGE_TITLE,
    PRICE_LIST_DATE,
    UPDATED,
    pdf_build_options,
)

REPO = Path(__file__).resolve().parents[1]
PDF = REPO / "sheets" / "200_Woodcraft.pdf"
STAGED_PRICELIST = Path(
    "/cursor/stores/bot/200_Woodcraft_2026_Pricelist_0526_clean.xlsx"
)
STAGED_BENNING = Path(
    "/cursor/stores/bot/200_Woodcraft_Benning_Bookcase_0626_clean.xlsx"
)

# 291 main rows x 8 wood prices, plus 39 Colwood finish prices, plus 7 Benning
# prices, plus 6 scaled option amounts.
RETAIL_DOLLAR_COUNT = 2380

FORBIDDEN_RE = re.compile(
    r"\b(?:wholesale|dealer|cost|markup|multiplier)\b|"
    r"call\s+for|contact\s+us|net\s+30|first\s+time\s+floor\s+model|"
    r"\bsheet1\b|"
    r"[\w.+-]+@[\w.-]+\.\w+|"
    r"\b\d{3}[-. ]\d{3}[-. ]\d{4}\b|"
    r"https?://|\bwww\.|"
    r"\bfax\b|\bfredericksburg\b",
    re.I,
)

SECTION_MARKERS = (
    "#019 Breezeway",
    "#045 Display",
    "#00 Drawer Units",
    "#09 Round Top",
    "Colwood",
    "Shaker",
    "Parkview",
    "Century",
    "Dutch",
    "Roseberry",
    "Vienna",
)

WOOD_MARKERS = (
    "Red Oak",
    "Sap Cherry",
    "Wormy Maple",
    "Brown Maple",
    "Rustic Cherry",
    "Rustic Red Oak",
    "Rustic Brown Maple",
    "Flat Sawn Rustic White Oak",
    "Rustic QSWO",
    "Rustic Hickory",
    "Cherry",
    "Rustic Walnut",
    "Elm",
    "Hickory",
    "Wormy Maple Combo",
    "Curly Tiger Maple",
    "Hard Maple",
    "QSWO",
    "Flat Sawn White Oak",
    "Walnut Prime",
    "Walnut",
    "(Burnt)",
    "(Stained)",
)

SPOT_LINES = {
    "060-148-V2D": ("$1,287", "$1,352", "$2,445"),
    "040-2060 B": ("$2,384", "$2,551"),
    "3676BC": ("$2,957",),
    "015-57 H32FK": ("$2,354",),
}


EXPECTED_SECTIONS = ['#060 Austin Style TV Stands',
 '#029 Brantly Style TV Stands',
 '#029 Brantly Style Servers',
 '#09 Round Top Bookcases',
 '#019 Breezeway Style TV Stands',
 '#014 Carlisle Shaker Style TV Stands',
 '#013 Century Style TV Stands',
 '#045 Display Bookcase',
 '#00 Drawer Units',
 '#040 Colwood Buffet',
 '#040 Colwood Set',
 '#040 Colwood Bedroom Set',
 '#015 Dutch Style TV Stands',
 '#015 Dutch Style Servers',
 '#015 Dutch Style Bedroom Sets',
 '#015 Dutch Style Desk',
 '#015 Dutch Style Bookcases',
 '#015 Dutch Style File Cabinets',
 '#023 Franklin Style TV Stands',
 '#023 Franklin Style Bedroom Set',
 '#023 Franklin Style Servers',
 '#023 Franklin Style Desk',
 '#023 Franklin Style File Cabinets',
 '#052 Fulton Style TV Stands',
 '#052 Fulton Style Coffee Tables',
 '#052 Fulton Style End Tables',
 '#052 Fulton Style Sofa Tables',
 '#052 Fulton Style Bookcases',
 "#018 Jerry's Bookcases TV Stands",
 '#056 Liberty Style TV Stands',
 '#056 Liberty Style Bookcases Solid wood shelves & sides',
 '#056 Liberty Style Desk',
 '#056 Liberty Style File Cabinets',
 '#051 Millport Style TV Stands',
 '#051 Millport Style Bedroom Sets',
 '#020 Milltown Style TV Stands w/Doors',
 '#020 Milltown Style TV Stands Open',
 '#011 Parkview Style TV Stands w/Doors',
 '#011 Parkview Style Bedroom Sets',
 '#011 Parkview Style TV Stands Open',
 '#011 Parkview Style Bookcase',
 '#011 Parkview Style Servers',
 '#04 Prairie Mission Style TV Stands Open',
 '#022 Roseberry Style TV Stands',
 '#08 Shaker Style TV Stands',
 '#08 Shaker Style Bedroom Sets',
 '#08 Shaker Style Desk',
 '#024 & #025 Silverton Style TV Stands',
 '#053 Vienna Style TV Stands',
 '#053 Vienna Style Bedroom Sets',
 'Benning Bookcase (New for Summer 2026)']

EXPECTED_ITEMS = [('', '2 drawers, 2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('060-148-V2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('060-152-V2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('060-156 V2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('060-160 V2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('060-172 V2D', '2 drawers, 3 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('060-172 V3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('029-1848 BT', '4 doors, 3 adj shelves', '48"W x 18"D x 32"H'),
 ('029-1860 BT', '4 doors, 3 adj shelves', '60"W x 18"D x 32"H'),
 ('029-1872 BT', '4 doors, 3 adj shelves', '72"W x 18"D x 32"H'),
 ('029-1884 BT', '4 doors, 3 adj shelves', '84"W x 18"D x 32"H'),
 ('029-2048 BRSV', '2 - 5" high drawers, 2 wood doors, 4 adj shelves', '48"W x 20"D x 42"H'),
 ('029-2060 BRSV', '2 - 5" high drawers, 4 doors, 4 adj shelves', '60"W x 20"D x 42"H'),
 ('029-2072 BRSV', '2 - 5" high drawers, 4 doors, 4 adj shelves', '72"W x 20"D x 42"H'),
 ('029-2084 BRSV', '2 - 5" high drawers, 4 doors, 4 adj shelves', '84"W x 20"D x 42"H'),
 ('09-3680RT', '4 doors, 3 adj shelves', '36"W x 16"D x 80"H'),
 ('019-148 BTV', '2 drawers, 1 door, 2 adj shelves', '48"W x 20"D x 30"H'),
 ('019-152 BTV', '2 drawers, 1 door, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('019-156 BTV', '2 drawers, 2 doors, 4 adj shelves', '56"W x 20"D x 30"H'),
 ('019-160 BTV', '2 drawers, 2 doors, 4 adj shelves', '60"W x 20"D x 30"H'),
 ('019-172 BTV', '2 drawers, 2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('014-144 C2D', '2 drawers, 2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('014-148 C2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('014-152 C2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('014-156 C2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('014-160 C2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('014-172 C2D', '3 drawers, 2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('014-172 C3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('013-145 C2D', '2 drawers, 2 doors, 1 adj shelf', '45"W x 16"D x 30"H'),
 ('013-149 C2D', '2 drawers, 2 doors, 2 adj shelves', '49"W x 16"D x 30"H'),
 ('013-153 C2D', '2 drawers, 2 doors, 2 adj shelves', '53"W x 16"D x 30"H'),
 ('013-157 C2D', '2 drawers, 2 doors, 2 adj shelves', '57"W x 16"D x 30"H'),
 ('013-169 C2D', '3 drawers, 2 doors, 4 adj shelves', '69"W x 16"D x 30"H'),
 ('013-169 C3D', '3 drawers, 3 doors, 3 adj shelves', '69"W x 16"D x 30"H'),
 ('013-175 C2D', '3 drawers, 2 doors, 4 adj shelves', '75"W x 16"D x 30"H'),
 ('013-175 C3D', '3 drawers, 3 doors, 3 adj shelves', '75"W x 16"D x 30"H'),
 ('045-1260', '', '32"H x 60"W x 12"D'),
 ('001', '3 drawer both sides', '17"H x 81"W x 31"D'),
 ('002', '3 drawer 1 side', '17"H x 81"W x 31"D'),
 ('003', '2 drawer both sides', '17"H x 81"W x 31"D'),
 ('004', '2 drawer 1 side', '17"H x 81"W x 31"D'),
 ('040-2060 B', '4 drawer, 2 doors, 2 adj shelves', '60"W x 20"D x 42 1/2"H'),
 ('040-2072 B', '4 drawer, 2 doors, 2 adj shelves', '72"W x 20"D x 42 1/2"H'),
 ('040-2084 B', '4 drawer, 2 doors, 2 adj shelves', '84"W x 20"D x 42 1/2"H'),
 ('040-1842', 'Coffee table', '42"W x 18"D x 19 1/2"H'),
 ('040-2242', 'Coffee table', '42"W x 22"D x 19 1/2"H'),
 ('040-2448', 'Coffee table', '48"W x 24"D x 19 1/2"H'),
 ('040-2222', 'End table', '22"W x 22"D x 23 1/2"H'),
 ('040-2614', 'End table', '14"W x 26"D x 23 1/2"H'),
 ('040-2218', 'End table', '18"W x 22"D x 23 1/2"H'),
 ('040-2622', 'End table', '22"W x 26"D x 23 1/2"H'),
 ('040-1436', 'Sofa table', '36"W x 14"D x 27 1/2"H'),
 ('040-1642', 'Sofa table', '42"W x 16"D x 27 1/2"H'),
 ('040-1848', 'Sofa table', '48"W x 18"D x 27 1/2"H'),
 ('040-2060 TV', 'TV stand w/ 2 doors, 1 drawer, 3 adj shelves', '60"W x 20"D x 30 1/2"H'),
 ('040-2072 TV', 'TV stand w/ 2 doors, 1 drawer, 3 adj shelves', '72"W x 20"D x 30 1/2"H'),
 ('040-2084 TV', 'TV stand w/ 2 doors, 1 drawer, 3 adj shelves', '84"W x 20"D x 30 1/2"H'),
 ('040-1436', 'Bookcase w/ 2 adj shelves', '36"W x 14"D x 36 1/2"H'),
 ('040-1448', 'Bookcase w/ 3 adj shelves', '36"W x 14"D x 48 1/2"H'),
 ('040-1460', 'Bookcase w/ 4 adj shelves', '36"W x 14"D x 60 1/2"H'),
 ('040-1472', 'Bookcase w/ 5 adj shelves', '36"W x 14"D x 72 1/2"H'),
 ('040-1484', 'Bookcase w/ 6 adj shelves', '36"W x 14"D x 84 1/2"H'),
 ('040-1460 WD', 'Bookcase w/ 2 24" doors', '36"W x 14"D x 60 1/2"H'),
 ('040-1472 WD', 'Bookcase w/ 2 24" doors', '36"W x 14"D x 72 1/2"H'),
 ('040-1484 WD', 'Bookcase w/ 2 24" doors', '36"W x 14"D x 84 1/2"H'),
 ('040-2448 DSK', 'Desk w/ 4 drawers, finished back', '48"W x 24"D x 30 1/2"H'),
 ('040-5732 K', 'King Bed w/high foot board opt 3 or 4 panel', '57"H HB x 32"H FB'),
 ('040-5719 K', 'King Bed w/low foot board opt 3 or 4 panel', '57"H HB x 19"H FB'),
 ('040-5732 Q', 'Queen Bed w/high foot board opt 3 or 4 panel', '57"H HB x 32"H FB'),
 ('040-5719 Q', 'Queen Bed w/low foot board opt 3 or 4 panel', '57"H HB x 19"H FB'),
 ('040-5732 F', 'Full Bed w/high foot board opt 3 or 4 panel', '57"H HB x 32"H FB'),
 ('040-5719 F', 'Full Bed w/low foot board opt 3 or 4 panel', '57"H HB x 19"H FB'),
 ('040-5732 T', 'Twin Bed w/high foot board opt 3 or 4 panel', '57"H HB x 32"H FB'),
 ('040-5719 T', 'Twin Bed w/low foot board opt 3 or 4 panel', '57"H HB x 19"H FB'),
 ('040-6443 DR', 'Dresser w/ 9 drawers', '64"W x 21"D x 43 1/2"H'),
 ('040-6436 DR', 'Dresser w/ 7 drawers', '64"W x 21"D x 36 1/2"H'),
 ('040-3452 CD', 'Chest w/ 5 drawers', '34"W x 21"D x 52 1/2"H'),
 ('040-2824 NS', 'Night Stand w/ 3 drawers', '24"W x 28 1/2"D x 21"H'),
 ('040-4530 MR', 'Mirror', '45"W x 30 1/2"H'),
 ('040-4536 MR', 'Mirror', '45"W x 36 1/2"H'),
 ('015-148 D2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('015-152 D2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('015-156 D2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('015-160 D2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('015-172 D2D', '3 drawers, 2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('015-172 D3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('015-148 SRV', '2 drawers, 2 doors, 2 adj shelves', '48"W x 18"D x 36"H'),
 ('015-160 SRV', '3 drawers, 3 doors, 2 adj shelves', '60"W x 18"D x 36"H'),
 ('015-172 SRV', '3 drawers, 3 doors, 3 adj shelves', '72"W x 18"D x 36"H'),
 ('015-184 SRV', '3 drawers, 4 doors, 3 adj shelves', '84"W x 18"D x 36"H'),
 ('015-57 H32FQ', 'Queen bed w/high foot board', '57"H HB x 32"H FB'),
 ('015-57 H19FQ', 'Queen bed w/low foot board', '57"H HB x 19"H FB'),
 ('015-57 H32FK', 'King bed w/high foot board', '57"H HB x 32"H FB'),
 ('015-57 H19FK', 'King bed w/low foot board', '57"H HB x 19"H FB'),
 ('015-136 CD', 'Chest of Drawers w/7 drawers', '36"W x 21"D x 58"H'),
 ('015-124 NS', 'Night Stand w/3 drawers', '24"W x 19"D x 28"H'),
 ('015-143 DR', 'Dresser w/9 drawers', '60"W x 21"D x 43"H'),
 ('015-136 DR', 'Dresser w/7 drawers', '60"W x 21"D x 36"H'),
 ('015-130 MR', 'Mirror', '44"W x 30"H'),
 ('015-136 MR', 'Mirror', '44"W x 36"H'),
 ('015-156 HH', 'Armoire 8 dr, 2 door 2 adj shelves', '56"W x 18"D x 54"H'),
 ('015-160 DSK', 'Kneehole w/7 drawers, 2 pull out shelves', '60"W x 24"D x 30"H'),
 ('015-36 BC', '2 adj shelves', '36"W x 36"H x 15"D'),
 ('015-48 BC', '3 adj shelves', '36"W x 48"H x 15"D'),
 ('015-60 BC', '4 adj shelves', '36"W x 60"H x 15"D'),
 ('015-72 BC', '5 adj shelves', '36"W x 72"H x 15"D'),
 ('015-84 BC', '6 adj shelves', '36"W x 84"H x 15"D'),
 ('015-2454F', '4 Drawer file cabinet, letter files', '24"W x 54"H x 24"D'),
 ('015-2442F', '3 Drawer file cabinet, letter files', '24"W x 42"H x 24"D'),
 ('015-2430F', '2 Drawer file cabinet, letter files', '24"W x 30"H x 24"D'),
 ('023-148 D2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 30"H x 20"D'),
 ('023-152 D2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 30"H x 20"D'),
 ('023-156 D2D', '2 drawers, 2 doors, 2 adj shelves', '62"W x 30"H x 20"D'),
 ('023-160 D2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 30"H x 20"D'),
 ('023-172 D2D', '3 drawers, 2 doors, 4 adj shelves', '72"W x 30"H x 20"D'),
 ('023-172 D3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 30"H x 20"D'),
 ('023-King', 'King bed', '60"HB 28"FB'),
 ('023-Queen', 'Queen bed', '60"HB 28"FB'),
 ('023-42DR', 'Dresser w/ 8 drawers', '60"W x 42"H x 22¼"D'),
 ('023-54CD', 'Chest of Drawers w/ 10 drawers', '48"W x 54½"H x 22¼"D'),
 ('023-24NS', 'Night Stand w/ 3 drawers', '24"W x 28"H x 20"D'),
 ('023-44MR', 'Mirror', '44"W x 30"H'),
 ('023-48 SRV', '2 drawers, 2 doors, 4 adj shelf', '48"W x 42 1/4"H x 20"D'),
 ('023-60 SRV', '3 drawers, 3 doors, 6 adj shelves', '60"W x 42 1/4"H x 20"D'),
 ('023-72 SRV', '3 drawers, 3 doors, 6 adj shelves', '72"W x 42 1/4"H x 20"D'),
 ('023-84 SRV', '3 drawers, 3 doors, 6 adj shelves', '84"W x 42 1/4"H x 20"D'),
 ('023-2464 DSK', 'Knee hole desk, 7 drawers, 23 1/2" knee space', '64"W x 30"H x 24"D'),
 ('023-2455F', '4 Drawer file cabinet, letter files', '23 1/2"W x 55"H x 24"D'),
 ('023-2443F', '3 Drawer file cabinet, letter files', '23 1/2"W x 43"H x 24"D'),
 ('023-2431F', '2 Drawer file cabinet, letter files', '23 1/2"W x 31"H x 24"D'),
 ('052-148 F', '1 drawer', '48"W x 24"H x 18"D'),
 ('052-152 F', '1 drawer', '52"W x 24"H x 18"D'),
 ('052-156 F', '1 drawer', '56"W x 24"H x 18"D'),
 ('052-160 F', '1 drawer', '60"W x 24"H x 18"D'),
 ('052-172 F', '1 drawer', '72"W x 24"H x 18"D'),
 ('052-2248C', '', '48"W x 19"H x 22"D'),
 ('052-2220 E', '', '22"W x 23"H x 20"D'),
 ('052-1848 S', '', '48"W x 27"H x 18"D'),
 ('052-72 BC', '', '34"W x 14"D x 72"H'),
 ('018-4236 JB', 'stationary shelves', '42"W x 9½"D x 36"H'),
 ('018-4260 JB', 'stationary shelves', '42"W x 9½"D x 60"H'),
 ('056-4418 TV', '2 doors w/ 1 adj shelf', '44"W x 18"D x 30"H'),
 ('056-4818 TV', '2 doors w/ 1 adj shelf', '48"W x 18"D x 30"H'),
 ('056-5218 TV', '2 doors w/ 2 adj shelves', '52"W x 18"D x 30"H'),
 ('056-5618 TV', '2 doors w/ 2 adj shelves', '56"W x 18"D x 30"H'),
 ('056-6018 TV', '2 doors w/ 2 adj shelves', '60"W x 18"D x 30"H'),
 ('056-7218 TV', '2 doors, 21"W center opening,', '72"W x 18"D x 30"H'),
 ('056-3036', 'Single pedestal w/2 adj shelves', '30"W x 13"D x 36"H'),
 ('056-3048', 'Single pedestal w/3 adj shelves', '30"W x 13"D x 48"H'),
 ('056-3060', 'Single pedestal w/4 adj shelves', '30"W x 13"D x 60"H'),
 ('056-3072', 'Single pedestal w/5 adj shelves', '30"W x 13"D x 72"H'),
 ('056-3084', 'Single pedestal w/6 adj shelves', '30"W x 13"D x 84"H'),
 ('056-6036', 'Double pedestal w/4 adj shelves', '60"W x 13"D x 36"H'),
 ('056-6048', 'Double pedestal w/6 adj shelves', '60"W x 13"D x 48"H'),
 ('056-6060', 'Double pedestal w/8 adj shelves', '60"W x 13"D x 60"H'),
 ('056-6072', 'Double pedestal w/10 adj shelves', '60"W x 13"D x 72"H'),
 ('056-6084', 'Double pedestal w/12 adj shelves', '60"W x 13"D x 84"H'),
 ('056-2462', 'Knee hole desk, 7 drawers, 24" knee space', '62"W x 30"H x 24"D'),
 ('056-2454F', '4 Drawer file cabinet, letter files', '20"W x 54"H x 24"D'),
 ('056-2443F', '3 Drawer file cabinet, letter files', '20"W x 42"H x 24"D'),
 ('056-2431F', '2 Drawer file cabinet, letter files', '20"W x 30"H x 24"D'),
 ('051-144 V2D', '2 drawers, 2 doors, 1 adj shelf', '44"W x 30"H x 20"D'),
 ('051-148 V2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 30"H x 20"D'),
 ('051-152 V2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 30"H x 20"D'),
 ('051-156 V2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 30"H x 20"D'),
 ('051-160 V2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 30"H x 20"D'),
 ('051-172 V2D', '3 drawers, 2 door, 4 adj shelves', '72"W x 30"H x 20"D'),
 ('051-172 V3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 30"H x 20"D'),
 ('051-King', 'King Bed', '57"HB 19"FB'),
 ('051-Queen', 'Queen Bed', '57"HB 19"FB'),
 ('051-43 DR', 'Dresser, 9 drawers', '60"W x 21"D x 43"H'),
 ('051-56 GC', 'Gentleman Chest, 1 door, 5 drawers, 2 pullouts, 1 ADJ', '56"W x 21"D x 42"H'),
 ('051-52 CD', 'Chest of Drawers, 5 drawers', '37"W x 21"D x 44"H'),
 ('051-17 NSWS', 'Night Stand, 1 drawer, bottom shelf', '17"W x 19"D x 28"H'),
 ('051-17 NSAO', 'Night Stand, 1 drawer, no shelf', '17"W x 19"D x 28"H'),
 ('051-24 NS', 'Night Stand, 3 drawers', '24"W x 19"D x 28"H'),
 ('051-17 NS', 'Night Stand, 3 drawers', '17"W x 19"D x 28"H'),
 ('051-47 MR', 'Mirror', '47"W x 30"H'),
 ('051-43 DRBD', 'Dresser, 6 equal size drawers', '60"W x 21"D x 43"H'),
 ('051-Queen WSK', 'Queen Bed, 2 drawers, storage, rails each side', '57"HB 19"FB'),
 ('051-King WSR', 'King Bed, 2 drawers, storage, rails each side', '57"HB 19"FB'),
 ('051-Full', 'Full Bed, 2 drawers, storage, rails each side', '57"HB 19"FB'),
 ('051-Twin', 'Twin Bed, 2 drawers, storage, rails each side', '57"HB 19"FB'),
 ('051-36 DR', 'Dresser w/ 7 drawers', '60"W x 21"D x 36"H'),
 ('020-144 V2D', '2 drawers, 2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('020-148 V2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('020-152 V2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('020-156 V2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('020-160 V2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('020-172 V2D', '3 drawers, 2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('020-172 V3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('020-144', '1 drawer', '44"W x 20"D x 30"H'),
 ('020-148', '2 drawers', '48"W x 20"D x 30"H'),
 ('020-152', '2 drawers', '52"W x 20"D x 30"H'),
 ('020-156', '2 drawers', '56"W x 20"D x 30"H'),
 ('020-160', '2 drawers', '60"W x 20"D x 30"H'),
 ('020-172', '3 drawers', '72"W x 20"D x 30"H'),
 ('011-144 V2D', '2 drawers, 2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('011-148 V2D', '2 drawers, 2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('011-152 V2D', '2 drawers, 2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('011-156 V2D', '2 drawers, 2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('011-160 V2D', '2 drawers, 2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('011-172 V2D', '3 drawers, 2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('011-172 V3D', '3 drawers, 3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('011-57" 19FQ', 'Queen bed with low footboard', '57"HB 19"FB'),
 ('011-57" 32FQ', 'Queen bed with high footboard', '57"HB 32"FB'),
 ('011-57" 19FK', 'King bed with low footboard', '57"HB 19"FB'),
 ('011-57" 32FK', 'King bed with high footboard', '57"HB 32"FB'),
 ('011-5719 F', 'Full bed with low footboard', '57"HB 19"FB'),
 ('011-5732 F', 'Full bed with high footboard', '57"HB 32"FB'),
 ('011-5719 T', 'Twin bed with low footboard', '57"HB 19"FB'),
 ('011-5732 T', 'Twin bed with high footboard', '57"HB 32"FB'),
 ('011-18 NS', 'Night stand with 3 drawers', '18"W x 20"D x 28"H'),
 ('011-36 DR', 'Dresser with 7 drawers', '60"W x 21"D x 36"H'),
 ('011-60 DR', 'Dresser with 9 drawers', '60"W x 21"D x 43"H'),
 ('011-47 MR', 'Mirror', '47"W x 32"H'),
 ('011-24 NS', 'Night stand with 3 drawers', '24"W x 20"D x 28"H'),
 ('011-36 CD', 'Chest of drawers with 5 drawers', '36"W x 21"D x 52"H'),
 ('011-37 TV', 'TV chest with 4 drawers', '37"W x 21"D x 44"H'),
 ('011-44 AR', 'Armoire w/2 doors, 2 drawers, 1 hanging rod, 2 adj. shelves', '44"W x 21"D x 72"H'),
 ('011-144', '1 drawer', '44"W x 20"D x 30"H'),
 ('011-148', '2 drawers', '48"W x 20"D x 30"H'),
 ('011-152', '2 drawers', '52"W x 20"D x 30"H'),
 ('011-156', '2 drawers', '56"W x 20"D x 30"H'),
 ('011-160', '2 drawers', '60"W x 20"D x 30"H'),
 ('011-172', '3 drawers', '72"W x 20"D x 30"H'),
 ('011-36 BC', '2 adj shelves', '36"W x 15"D x 36"H'),
 ('011-48 BC', '3 adj shelves', '36"W x 15"D x 48"H'),
 ('011-60 BC', '4 adj shelves', '36"W x 15"D x 60"H'),
 ('011-72 BC', '5 adj shelves', '36"W x 15"D x 72"H'),
 ('011-54 BC', '6 adj shelves', '36"W x 15"D x 84"H'),
 ('011-148 SRV', '2 drawers, 2 doors, 4 adj shelves', '48"W x 20"D x 42"H'),
 ('011-160 SRV', '3 drawers, 2 doors, 6 adj shelves', '60"W x 20"D x 42"H'),
 ('011-172 SRV', '3 drawers, 3 doors, 6 adj shelves', '72"W x 20"D x 42"H'),
 ('011-184 SRV', '3 drawers, 3 doors, 6 adj shelves', '84"W x 20"D x 42"H'),
 ('04-144', '1 drawer', '44"W x 20"D x 30"H'),
 ('04-148', '2 drawers', '48"W x 20"D x 30"H'),
 ('04-152', '2 drawers', '52"W x 20"D x 30"H'),
 ('04-156', '2 drawers', '56"W x 20"D x 30"H'),
 ('04-160', '2 drawers', '60"W x 20"D x 30"H'),
 ('04-172', '3 drawers', '72"W x 20"D x 30"H'),
 ('022-144', '2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('022-148', '2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('022-152', '2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('022-156', '2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('022-160', '2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('022-172', '4 doors, 2 adj shelves', '72"W x 20"D x 30"H'),
 ('022-184', '4 doors, 2 adj shelves', '84"W x 20"D x 30"H'),
 ('08-144V2D', '2 doors, 1 adj shelf', '44"W x 20"D x 30"H'),
 ('08-148V2D', '2 doors, 1 adj shelf', '48"W x 20"D x 30"H'),
 ('08-152V2D', '2 doors, 2 adj shelves', '52"W x 20"D x 30"H'),
 ('08-156V2D', '2 doors, 2 adj shelves', '56"W x 20"D x 30"H'),
 ('08-160V2D', '2 doors, 2 adj shelves', '60"W x 20"D x 30"H'),
 ('08-172V2D', '2 doors, 4 adj shelves', '72"W x 20"D x 30"H'),
 ('08-172V3D', '3 doors, 3 adj shelves', '72"W x 20"D x 30"H'),
 ('08-184V2D', '2 doors, 4 adj shelves', '84"W x 20"D x 30"H'),
 ('08-184V3D', '3 doors, 4 adj shelves', '84"W x 20"D x 30"H'),
 ('08-King', 'King bed, opt 3 or 4 panel', '52"HB 22"FB'),
 ('08-Queen', 'Queen bed', '52"HB 22"FB'),
 ('08-Full', 'Full bed', '52"HB 22"FB'),
 ('08-Twin', 'Twin bed', '52"HB 22"FB'),
 ('08-1828', '1-drawer night stand', '18"W x 20"D x 28"H'),
 ('08-2228', '1-drawer night stand', '22"W x 20"D x 28"H'),
 ('08-2628', '1-drawer night stand', '26"W x 20"D x 28"H'),
 ('08-6243', '9-drawer dresser', '62"W x 21"D x 43"H'),
 ('08-6236', '7-drawer dresser', '62"W x 21"D x 36"H'),
 ('08-3353', '6-drawer chest', '33"W x 21"D x 53"H'),
 ('08-3248', 'Mirror', '48"W x 32"H'),
 ('08-3848', 'Mirror', '48"W x 38"H'),
 ('08-64 DSK', '6 drawers, 1 file, 24" knee space, finished back side', '64"W x 30"H x 24"D'),
 ('024-154 BD', 'sliding doors, 4 adj shelves', '54"W x 18"D x 32"H'),
 ('024-160 BD', 'sliding doors, 4 adj shelves', '60"W x 18"D x 32"H'),
 ('024-172 BD', 'sliding doors, 4 adj shelves', '72"W x 18"D x 32"H'),
 ('025-154 SH', '2 doors, 3 adj shelves', '54"W x 18"D x 28"H'),
 ('025-160 SH', '2 doors, 3 adj shelves', '60"W x 18"D x 28"H'),
 ('025-172 SH', '2 doors, 3 adj shelves', '72"W x 18"D x 28"H'),
 ('053-148', '2 doors, 1 adj shelf', '48"W x 18"D x 24"H'),
 ('053-152', '2 doors, 2 adj shelves', '52"W x 18"D x 24"H'),
 ('053-156', '2 doors, 3 adj shelves, open center', '56"W x 18"D x 24"H'),
 ('053-160', '2 doors, 3 adj shelves, open center', '60"W x 18"D x 24"H'),
 ('053-172', '2 doors, 3 adj shelves, open center', '72"W x 18"D x 24"H'),
 ('053-King', 'King bed', '46"HB 15"FB'),
 ('053-Queen', 'Queen bed', '46"HB 15"FB'),
 ('053-Full', 'Full bed', '46"HB 15"FB'),
 ('053-Twin', 'Twin bed', '46"HB 15"FB'),
 ('053-118', '2-drawer night stand', '18"W x 18"D x 28"H'),
 ('053-122', '2-drawer night stand', '22"W x 18"D x 28"H'),
 ('053-130', '2-drawer night stand', '30"W x 18"D x 28"H'),
 ('053-132', '5-drawer chest', '32"W x 20"D x 52 1/2"H'),
 ('053-160', '6-drawer dresser', '60"W x 20"D x 37"H'),
 ('053-3236', 'Mirror', '32"W x 36"H'),
 ('3676BC', 'Bookcase', '36"W x 13 3/4"D x 76"H')]

def _pdf_parts() -> tuple[str, list[str], str]:
    with pdfplumber.open(PDF) as pdf:
        title = str((pdf.metadata or {}).get("Title") or "")
        pages = [(page.extract_text() or "") for page in pdf.pages]
    return title, pages, "\n".join(pages)


def _line_with(text: str, sku: str) -> str:
    for line in text.splitlines():
        if sku in line:
            return line
    raise AssertionError(f"{sku} is missing from the price list")


def _description_present(pages: list[str], sku: str, description: str, dimensions: str) -> bool:
    if not description:
        return True
    if sku:
        blob = "\n".join(page for page in pages if sku in page)
    else:
        blob = "\n".join(page for page in pages if dimensions in page)
    flat = re.sub(r"\s+", " ", blob)
    if description in flat:
        return True
    gap = r".{0,220}"
    pattern = gap.join(re.escape(token) for token in description.split())
    return re.search(pattern, blob, re.S) is not None


def test_builder_dates_and_multiplier() -> None:
    entry = next(row for row in load_builders() if row["name"] == BUILDER_NAME)
    assert entry["updated"] == UPDATED == "2026-12-12"
    assert entry["price_list_date"] == PRICE_LIST_DATE == "2026-04-06"
    assert entry["pdf"] == "sheets/200_Woodcraft.pdf"
    assert load_multipliers()[BUILDER_NAME] == 2.7
    opts = pdf_build_options()
    assert opts["empty_table_cells_as_dash"] is False
    assert "\u2014" not in opts["document_title"]
    assert "\u2013" not in opts["document_title"]
    assert opts["document_title"] == DOC_TITLE


def test_pdf_lists_every_item_with_description_and_dimensions() -> None:
    _title, pages, text = _pdf_parts()
    flat = re.sub(r"\s+", " ", text)
    assert len(EXPECTED_ITEMS) == 292
    assert sum(1 for sku, _desc, _dims in EXPECTED_ITEMS if sku != BENNING_SKU) == 291
    assert EXPECTED_ITEMS[-1][0] == BENNING_SKU
    assert len(EXPECTED_SECTIONS) == 51
    assert text.count("$") == RETAIL_DOLLAR_COUNT
    assert text.count("040-1436") == 2
    assert text.count("053-160") == 2
    for section in EXPECTED_SECTIONS:
        assert section in flat, section
    for marker in SECTION_MARKERS:
        assert marker in flat, marker
    for wood in WOOD_MARKERS:
        assert wood in flat, wood
    assert PAGE_TITLE in text
    assert PAGE_SUBTITLE in text
    assert "Item" in text and "Description" in text and "Dimensions" in text
    for sku, description, dimensions in EXPECTED_ITEMS:
        if sku:
            assert sku in text, sku
        if dimensions:
            assert dimensions in flat, (sku, dimensions)
        assert _description_present(pages, sku, description, dimensions), (sku, description)
    austin = _line_with(text, '44"W x 20"D x 30"H')
    assert "$1,168" in austin
    assert "2 drawers, 2 doors, 1 adj shelf" in austin


def test_spot_prices_options_and_clean_text() -> None:
    title, _pages, text = _pdf_parts()
    for sku, prices in SPOT_LINES.items():
        line = _line_with(text, sku)
        for price in prices:
            assert price in line, (sku, price, line)
    assert "No top doors: deduct $270" in text
    assert "add $135" in text
    assert "add $324" in text
    assert "add $108" in text
    assert "add $95" in text
    assert 'Add $162 per door for 24" doors at bottom' in text
    assert "%" not in text
    assert "\u2014" not in text
    assert "\u2013" not in text
    assert "\u2014" not in title
    assert "\u2013" not in title
    assert title == DOC_TITLE
    forbidden = FORBIDDEN_RE.search(text)
    assert forbidden is None, forbidden.group(0) if forbidden else ""
    assert FORBIDDEN_RE.search(title) is None
    benning = _line_with(text, BENNING_SKU)
    assert benning.count("$") == 7
    assert "Walnut Prime" not in benning


@pytest.mark.skipif(
    not (STAGED_PRICELIST.is_file() and STAGED_BENNING.is_file()),
    reason="staged Woodcraft workbooks are not present",
)
def test_local_workbook_regen_is_byte_identical(tmp_path: Path) -> None:
    from scripts.woodcraft_200_book import build_woodcraft_pdf, item_prices

    first = tmp_path / "a.pdf"
    second = tmp_path / "b.pdf"
    catalog = build_woodcraft_pdf(
        STAGED_PRICELIST, STAGED_BENNING, first, update_catalog=False
    )
    build_woodcraft_pdf(STAGED_PRICELIST, STAGED_BENNING, second, update_catalog=False)
    assert first.read_bytes() == second.read_bytes()
    assert first.read_bytes() == PDF.read_bytes()
    assert catalog.priced_count == 292
    assert [section.title for section in catalog.sections] == EXPECTED_SECTIONS
    parsed = [
        (item.sku, item.description, item.dimensions) for item in catalog.items
    ]
    assert parsed == EXPECTED_ITEMS
    priced = {
        item.sku: item_prices(item, section.columns)
        for section in catalog.sections
        for item in section.items
    }
    assert priced["060-148-V2D"][0] == 1287
    assert priced["060-148-V2D"][1] == 1352
    assert priced["060-148-V2D"][-1] == 2445
    assert priced["040-2060 B"][0] == 2384
    assert priced["040-2060 B"][1] == 2551
    assert priced["015-57 H32FK"][0] == 2354
    assert priced[BENNING_SKU][0] == 2957
    assert len(priced[BENNING_SKU]) == 7
    notes = "\n".join(note for section in catalog.sections for note in section.notes)
    assert "deduct $270" in notes
    assert "floor model" not in notes.casefold()
