"""
ricochet_sync.py
Daily job: scrape Ricochet payout data → merge/deduplicate → write to Google Sheet.
Runs via GitHub Actions at 11 pm PDT every day.

Date logic:
  1. Read the last populated cell in column F of the Fog City Sales tab.
  2. Parse the end date from that label (e.g. "5/1 - 5/17 ricochet export" → May 17).
  3. Set the upload window to: (that date + 1 day) through yesterday.
  4. If column F is empty or unparseable, fall back to the 1st of the current month.
  5. If the sheet is already current (last end date == yesterday), exit with no changes.

Required environment variables (stored as GitHub Secrets):
  RICOCHET_EMAIL      artbyaleisha@gmail.com
  RICOCHET_PASSWORD   (Ricochet password)
  GOOGLE_SA_JSON      Full JSON of a Google service-account key with Sheets editor access
  SPREADSHEET_ID      1S-gUNDVezLyAA30yUk1_u22vzNb5YYV0cCeDMOh_nBY
"""

import os, json, re, logging
from datetime import datetime, timedelta, date, timezone
from collections import defaultdict

from playwright.sync_api import sync_playwright
from google.oauth2 import service_account
from googleapiclient.discovery import build

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.StreamHandler(), logging.FileHandler("sync.log")],
)
log = logging.getLogger(__name__)

# ── Config ────────────────────────────────────────────────────────────────────
RICOCHET_URL   = "https://tradingpost.ricoconsign.com"
EMAIL          = os.environ["RICOCHET_EMAIL"]
PASSWORD       = os.environ["RICOCHET_PASSWORD"]
import base64 as _b64
_sa_raw        = os.environ["GOOGLE_SA_JSON"].strip()
# Secret is stored as base64 to avoid newline escaping issues in GitHub Actions.
try:
    SA_JSON = json.loads(_b64.b64decode(_sa_raw).decode())
except Exception:
    SA_JSON = json.loads(_sa_raw)
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
FOG_CITY_TAB   = "Fog City Sales"
FOG_CITY_SHEET_ID = 1018380031  # Fog City Sales gid
SOURCE_LABEL   = "ricochet export"

PDT       = timezone(timedelta(hours=-7))
TODAY     = datetime.now(PDT).date()
YESTERDAY = TODAY - timedelta(days=1)


# ── Step 1: Connect to Sheets ─────────────────────────────────────────────────

def get_sheets_service():
    creds = service_account.Credentials.from_service_account_info(
        SA_JSON,
        scopes=["https://www.googleapis.com/auth/spreadsheets"],
    )
    return build("sheets", "v4", credentials=creds).spreadsheets()


# ── Step 1.5: Build SKU lookup from Inventory Summary tab ────────────────────

# Map keywords in item names → the Inventory Summary categories to search first.
# If an item name contains one of these keywords, we only match against rows
# from the corresponding category before falling back to a broader search.
CATEGORY_HINTS = {
    "sticker":      {"Stickers", "Sticker", "Sticker deal", "Sticker Sheet", "Sticker Book"},
    "magnet":       {"Magnets"},
    "tote":         {"Totes"},
    "tea towel":    {"Tea Towel"},
    "towel":        {"Tea Towel"},
    "postcard":     {"Postcards", "Postcard deal"},
    "keychain":     {"Keychains", "Keychain"},
    "card":         {"Greeting Card", "Card Pack"},
    "print":        {"City Print", "School Prints", "Film Print", "Landmark"},
    "pencil pouch": {"Pencil Pouch"},
    "tote bag":     {"Totes"},
    # "poster" intentionally omitted — too ambiguous (magnets, stickers, prints all say poster)
}


def build_sku_lookup(sheets) -> dict:
    """
    Read Inventory Summary tab cols A (category), B (item name), E (SKU).
    Returns:
      lookup["all"]         → {lowercase_name: sku}  (every entry)
      lookup["by_category"] → {category: {lowercase_name: sku}}
    """
    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range="'Inventory Summary'!A:E",
    ).execute()

    rows = result.get("values", [])
    all_lookup = {}
    by_category = {}

    for row in rows[1:]:   # skip header
        if len(row) < 5:
            continue
        category  = str(row[0]).strip()
        item_name = str(row[1]).strip()
        sku       = str(row[4]).strip() if len(row) > 4 else ""
        if not item_name or not sku:
            continue
        key = item_name.lower()
        all_lookup[key] = sku
        if category:
            by_category.setdefault(category, {})[key] = sku

    log.info(f"SKU lookup loaded: {len(all_lookup)} entries across "
             f"{len(by_category)} categories from Inventory Summary")
    return {"all": all_lookup, "by_category": by_category}


def build_recent_sales_sku_lookup(sheets, sku_lookup: dict, days: int = 10) -> dict:
    """
    Build a supplementary {item_name_lower: sku} lookup from the last `days`
    days of Fog City Sales history, to act as a safety net for item names
    that aren't in OVERRIDES and don't match anything in a live Inventory
    Summary search (e.g. Ricochet phrases a name slightly differently than
    the Inventory Summary item name, but the exact same phrasing has sold
    and resolved correctly before).

    Critically, this does NOT blindly trust history: an entry is only kept
    if its SKU is CURRENTLY present in Inventory Summary (sku_lookup). This
    is what prevents "learning" a stale SKU from before an Inventory Summary
    reorg — the exact failure mode that caused the OVERRIDES dict to drift
    out of date between roughly 6/18 and 8/23/2026. A recent sale with a SKU
    that no longer exists in Inventory Summary is simply skipped, not
    learned.

    Rows are walked oldest-to-newest so the most recent sale of a given item
    name wins if the SKU for that name changed partway through the window.

    Added 2026-08-28 per user request: "make the automation learn from the
    last week-ish of sales to get the correct SKUs for items."
    """
    valid_skus = {sku.strip() for sku in sku_lookup.get("all", {}).values() if sku} \
        if isinstance(sku_lookup, dict) else set()

    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{FOG_CITY_TAB}'!A:G",
    ).execute()
    rows = result.get("values", [])
    if len(rows) <= 1:
        return {}

    cutoff = YESTERDAY - timedelta(days=days)
    lookup: dict = {}
    skipped_stale = 0

    for row in rows[1:]:
        if len(row) < 6:
            continue
        name   = str(row[2]).strip() if len(row) > 2 and row[2] else ""
        sku    = str(row[3]).strip() if len(row) > 3 and row[3] else ""
        source = str(row[5]).strip() if len(row) > 5 and row[5] else ""
        if not name or not sku or not source:
            continue

        date_tokens = re.findall(r'\b(\d{1,2})/(\d{1,2})\b', source)
        if not date_tokens:
            continue
        try:
            month, day = int(date_tokens[-1][0]), int(date_tokens[-1][1])
            row_date = date(YESTERDAY.year, month, day)
            if row_date > YESTERDAY:
                row_date = date(YESTERDAY.year - 1, month, day)
        except ValueError:
            continue
        if row_date < cutoff:
            continue

        if sku not in valid_skus:
            skipped_stale += 1
            continue  # never learn a SKU that isn't currently valid

        lookup[name.lower()] = sku  # later (more recent) rows overwrite earlier ones

    log.info(f"Recent-sales SKU lookup: learned {len(lookup)} name(s) from the last "
             f"{days} days of Fog City Sales (skipped {skipped_stale} row(s) whose "
             f"SKU is no longer current).")
    return lookup


_SIZE_TOKEN_RE = re.compile(r'\b(8x8|8x10|10x10|9x12|11x14|12x16)\b')


def _sku_is_valid_for_item(item_name: str, sku: str) -> bool:
    """
    Guard against a systematic misassignment pattern seen repeatedly in
    Fog City Sales: a school/city/state/landmark map PRINT resolving to a
    Tea Towel SKU, a Hand-Painted ("HP") SKU, or the wrong size.

    Rule 1: if the item name contains an explicit size token (8x8, 8x10,
    10x10, 9x12, 11x14, 12x16), the resolved SKU must contain that SAME
    size token, and must never be a Tea Towel SKU. Items with a size in
    the title are always prints (school, city, state, landmark, or film
    prints) and will NEVER have a "TT" (Tea Towel) SKU - their SKU size
    must always match the size in the item name.

    Rule 2: a plain "<City> Map Print" with NO size token must never
    resolve to a Hand-Painted ("HP") SKU (a different, pricier product
    line) unless the item name itself says "hand painted" - unsized map
    prints are disambiguated by price instead (see
    resolve_ambiguous_map_print), never by a leaked HP substring match.

    Added 2026-09-08 after repeated Cal Poly SLO / Berkeley / Santa
    Barbara / Chicago / Boston / Lake Tahoe map prints landed on stale
    Tea Towel or Hand-Painted SKUs instead of the correct sized print SKU.
    """
    if not sku:
        return True
    name_lower = item_name.lower()
    sku_upper = sku.upper()

    m = _SIZE_TOKEN_RE.search(name_lower)
    if m:
        size = m.group(1).upper()
        if size not in sku_upper:
            return False
        if re.search(r'(^|[_-])TT([_-]|$)', sku_upper):
            return False

    # Rule 2 (extended 2026-12-03): map prints AND non-print items such as
    # ornaments/mugs/notepads must never resolve to a Hand-Painted SKU.
    if ("map print" in name_lower or any(w in name_lower for w in
            ("ornament", "mug", "notepad", "notebook", "sticker", "magnet", "card", "postcard"))) \
            and "hand painted" not in name_lower:
        if re.search(r'(^|[_-])HP([_-]|$)', sku_upper):
            return False

    return True


def find_sku(item_name: str, lookup: dict) -> str:
    """
    Find the correct SKU for an item name.

    Strategy:
    1. Category-filtered search against the live Inventory Summary tab
    2. Broad search across all categories in Inventory Summary
    3. Recent-sales-history lookup (exact name match, last ~10 days of Fog
       City Sales, validated against the CURRENT Inventory Summary — see
       build_recent_sales_sku_lookup)
    4. Hardcoded overrides (fallback only, if not found above)

    Every candidate found in steps 1-4 is checked against
    _sku_is_valid_for_item() before being returned; a candidate that
    fails (wrong size, or a Tea Towel/Hand-Painted SKU leaking into a
    sized/plain map print) is discarded and the search continues to the
    next step, rather than being returned as-is.
    """
    key = item_name.strip().lower()
    all_lookup = lookup.get("all", lookup) if isinstance(lookup, dict) else lookup
    by_category = lookup.get("by_category", {}) if isinstance(lookup, dict) else {}
    recent_lookup = lookup.get("recent", {}) if isinstance(lookup, dict) else {}

    def _match(d: dict, k: str) -> str:
        """Exact then partial match within a given sub-dict."""
        if k in d:
            return d[k]
        for lookup_name, sku in d.items():
            if k in lookup_name or lookup_name in k:
                return sku
        return ""

    # Hardcoded overrides - checked only as a fallback, AFTER the live
    # Inventory Summary tab lookup (Inventory Summary is the
    # source of truth for SKUs; overrides only apply if the item
    # isn't found there).

    OVERRIDES = {
        # Postcards
        "alcatraz island postcard":                      "ALCATRAZ_RETRO_PC",
        "alcatraz island retro postcard":                "ALCATRAZ_RETRO_PC",
        "fishermans wharf sf postcard":                  "FISHERMANSWHARF_RETRO_PC",
        "fisherman's wharf retro postcard":              "FISHERMANSWHARF_RETRO_PC",
        "ferry building retro postcard":                 "FERRYBUILDING_RETRO_PC",
        "lombard street retro postcard":                 "LOMBARDST_RETRO_PC",
        "painted ladies retro postcard":                 "PAINTEDLADIES_RETRO_PC",
        "pink icons postcard":                           "SFICONS_POSTCARD_PINK",
        "art by aleisha postcards - pink":               "SFICONS_POSTCARD_PINK",
        "sf blue icons postcard":                        "SFICONS_BLUE_4x6",
        "blue icons postcard":                           "SFICONS_BLUE_4x6",
        "golden gate bridge retro postcard":             "SFGGBRIDGE_RETRO_PC",
        "san francisco golden gate bridge retro postcard": "SFGGBRIDGE_RETRO_PC",
        "postcards 3 for $11":                           "postcards3for11",
        "postcards- 3 for $11":                          "postcards3for11",
        # Magnets
        # ACRYLIC die-cut magnets — separate product line from flat magnets
        # canonical names match what normalize() returns
        "fishermans wharf acrylic die cut magnet":       "AC_SF_FW_MAG",
        "acrylic fishermans wharf":                      "AC_SF_FW_MAG",
        "acrylic fisherman's wharf magnet":              "AC_SF_FW_MAG",
        "acrylic fishermans wharf magnet":               "AC_SF_FW_MAG",
        "ferry building acrylic die cut magnet":         "AC_SF_FB_MAG",
        "acrylic ferry building magnet":                 "AC_SF_FB_MAG",
        "acrylic ferry building":                        "AC_SF_FB_MAG",
        "golden gate acrylic die cut magnet":            "AC_SF_GGB_MAG",
        "acrylic golden gate bridge magnet":             "AC_SF_GGB_MAG",
        "acrylic golden gate magnet":                    "AC_SF_GGB_MAG",
        "acrylic gg magnet":                             "AC_SF_GGB_MAG",
        "golden gate bridge acrylic die cut magnet":     "AC_SF_GGB_MAG",
        "gg acrylic die cut magnet":                     "AC_SF_GGB_MAG",
        "golden gate bridge acrylic":                    "AC_SF_GGB_MAG",  # NOT a print
        "acrylic painted ladies magnet":                 "AC_SF_PLADIES_MAG",
        "acrylic painted ladies":                        "AC_SF_PLADIES_MAG",
        "sf houses acrylic die cut magnet":              "MAG-AC-SF-HOUSES",
        "acrylic sf houses magnet":                      "MAG-AC-SF-HOUSES",
        "sf house acrylic magnet":                       "MAG-AC-SF-HOUSES",
        "sfo luggage tag acrylic magnet":                "AC_SF_SFO_MAG",
        "acrylic sfo luggage tag":                       "AC_SF_SFO_MAG",
        "home sweet sf magnet":                          "HOMESWEETSF_MAG",
        "home sweet home magnet":                        "HOMESWEETSF_MAG",
        "retro gg travel poster magnet":                 "SF_RETRO_GGB_MAG",
        "retrogg bridge travel poster magent":           "SF_RETRO_GGB_MAG",
        "retro golden gate bridge poster magnet":        "SF_RETRO_GGB_MAG",
        "retro golden gate poster magnet":               "SF_RETRO_GGB_MAG",
        "retro ferry building poster magnet":            "SF_RETRO_FB_MAG",
        "retro painted ladies poster magnet":            "SF_RETRO_PL_MAG",
        "ferry building travel poster magnet":           "FERRYBUILDINGTP_MAG",
        "ferry building":                                "FERRYBUILDINGTP_MAG",
        "sf illustrated landmarks magnet":               "LDMKS_SF_MAG",
        "sf landmark magnet":                            "LDMKS_SF_MAG",
        "sf illustrated landmark":                       "LDMKS_SF_MAG",
        "sf pink icons magnet":                          "SF_PINKICONS_MAG",
        "sf block font magnet":                          "SF_BLOCKFONT_MAG",
        "cable car magnet":                              "SF_CABLECAR_MAG",
        "yellow cable car magnet":                       "SF_CABLECAR_MAG",
        "take the scenic route magnet":                  "SCENICROUTE_49MILE_MAG",
        "sfo luggage tag magnet":                        "SFO_LUGGAGETAG_MAGNET",
        "vintage sfo luggage tag magnet":                "SFO_LUGGAGETAG_MAGNET",
        "pink city by the bay circle magnet":            "MAGNET_SFCITYBYTHEBAY_PINK",
        "city by the bay local notion magnet":           "MAGNET_SFCITYBYTHEBAY_LOCALNOTION",
        # Stickers
        "stickers 3 for $11":                           "stickers3for11",
        "stickers- 3 for $11":                          "stickers3for11",
        "3 for 11":                                     "stickers3for11",
        "golden gate bridge sticker (pink)":             "GGBRIDGE_PINK_STICKER",
        "golden gate sticker (pink)":                    "GGBRIDGE_PINK_STICKER",
        "gg bridge sticker (pink)":                      "GGBRIDGE_PINK_STICKER",

        "retro golden gate bridge poster sticker":       "RETRO_GGB_STICKER",
        "retro golden gate poster sticker":              "RETRO_GGB_STICKER",
        "retro gg poster sticker":                       "RETRO_GGB_STICKER",
        "retro sf ferry building poster sticker":        "RETRO_SF_FB_STICKER",
        "illustrated fisherman's wharf sticker":         "FW_ILLUSTRATED_STICKER",
        "fisherman's wharf sticker":                     "FW_ILLUSTRATED_STICKER",
        "illustrated golden gate bridge sticker":        "GGB_ILLUSTRATED_STICKER",
        "illustrated golden gate sticker":               "GGB_ILLUSTRATED_STICKER",
        "illustrated gg sticker":                        "GGB_ILLUSTRATED_STICKER",
        "illustrated ferry building sticker":            "FB_ILLUSTRATED_STICKER",
        "sf landmark sticker sheet":                     "SS-SF-LDMKS",
        "san francisco landmark sticker sheet":          "SS-SF-LDMKS",
        "sf map sticker":                                "SFMAP_STICKER",
        "sf city name sticker":                          "SFCITYNAME_STICKER",
        "sf pennant sticker":                            "SFPENNANT_STICKER",
        "home sweet home sticker":                       "HOMESWEETSF_STICKER",
        "west coast best coast sticker":                 "WESTCOASTBESTCOAST_STICKER",
        "proud tourist sticker":                         "PROUDTOURIST_STICKER",
        "bon voyage sticker":                            "BONVOYAGE_STICKER",
        "i come with baggage sticker":                   "ICOMEWITHBAGGAGE_STICKER",
        "pink sf city by the bay circle sticker":        "SFCITYBYTHEBAY_PINK_STICKER",
        # Totes
        "sf icons tote":                                 "SFICONS_TOTE",
        "sf icon tote":                                  "SFICONS_TOTE",
        "san francisco icons tote":                      "SFICONS_TOTE",
        "sf city name tote":                             "SF_BLOCKFONT_TOTE",
        "home sweet home tote":                          "TOTE_HOMESWEETSF",
        "sf map tote":                                   "SF_MAP_TOTE",
        # Keychains
        "sfo luggage tag keychain":                      "KC-SFO-LUGGAGETAG",
        "acrylic keychain":                              "KC-SFO-LUGGAGETAG",
        # Cards
        "sunny and 75 in sf card":                       "SUNNYAND75SF_GC",
        "sunny and 75 sf card":                          "SUNNYAND75SF_GC",
        "i love you more than a":                        "SUNNYAND75SF_GC",
        "twist and turn card":                           "TWISTSANDTURNS_GCARD",
        "thru twists and turns card":                    "TWISTSANDTURNS_GCARD",
        "twists and turns greeting card":                "TWISTSANDTURNS_GCARD",
        "window seat card":                              "WINDOWSEAT_GC",
        "art by aleisha cards":                          "WINDOWSEAT_GC",  # flag
        # Pencil Pouches
        "sf icons pencil pouch - natural":               "pp-sf-cn-02",
        "sf icons pencil pouch - blue":                  "PP-SF-CB-01",
        "pencil pouches - sf icons pencil pouch - blue": "PP-SF-CB-01",
        # Tea Towels
        "uc berkeley tea towels":                        "TT-CAMPUS-BERKELEY",
        "uc berkeley tea towel":                         "TT-CAMPUS-BERKELEY",
        "uc santa barbara tea towel":                    "TT-CAMPUS-SANTABARBARA",
        "ucla tea towels":                               "TT-CAMPUS-UCLA",
        "lake tahoe tea towel":                          "TT-LAKETAHOE",
        "cal poly slo tea towel":                        "TT-CAMPUS-CALPOLYSLO",
        "san francisco map tea towel":                   "SANFRANCISCO_MAP_TT",
        "bay area tea towel":                            "BAYAREA_MAP_TT",
        "state of california tea towel":                 "STATEOFCALIFORNIA_MAP_TT",
        "santa clara university tea towel":              "TT-CAMPUS-SANTACLARA",
        # Prints (common mismatches seen in Fog City Sales)
        "home sweet san francisco art print 8x8":        "HOMESWEETSF_8x8",
        "home sweet home 8x8":                           "HOMESWEETSF_8x8",
        "home sweet sf art print 8x8":                   "HOMESWEETSF_8x8",
        "home sweet san francisco art print 8x10":       "HOMESWEETSF_8x10",
        "home sweet home 8x10":                          "HOMESWEETSF_8x10",
        "home sweet sf art print 8x10":                  "HOMESWEETSF_8x10",
        "home sweet san francisco art print 11x15":      "HOMESWEETSF_11x15",
        "home sweet home 11x15":                         "HOMESWEETSF_11x15",
        "home sweet sf art print 11x15":                 "HOMESWEETSF_11x15",
        "home sweet sf magnet":                          "HOMESWEETSF_MAG",
        "home sweet home magnet":                        "HOMESWEETSF_MAG",
        "home sweet sf sticker":                         "HOMESWEETSF_STICKER",
        "home sweet home sticker":                       "HOMESWEETSF_STICKER",
        "home sweet sf tote":                            "TOTE_HOMESWEETSF",
        "home sweet home tote":                          "TOTE_HOMESWEETSF",
        # GG Travel Poster PRINTS (Landmark category, GOLDENGATE_TRAVELPOSTER_*)
        "golden gate travel poster 8x10":                "GOLDENGATE_TP_8x10",
        "golden gate travel poster (new version) 8x10":  "GOLDENGATE_TP_8x10",
        "golden gate travel poster - 8x10":              "GOLDENGATE_TP_8x10",
        "golden gate bridge travel poster 8x10":         "GOLDENGATE_TP_8x10",
        "golden gate bridge travel poster - 8x10":       "GOLDENGATE_TP_8x10",
        "8x10 golden gate travel poster":                "GOLDENGATE_TP_8x10",
        "gg travel poster 8x10":                         "GOLDENGATE_TP_8x10",
        "gg travel poster - 8x10":                       "GOLDENGATE_TP_8x10",
        "golden gate travel poster 11x14":               "GOLDENGATE_TP_11x14",
        "golden gate travel poster - 11x14":             "GOLDENGATE_TP_11x14",
        "golden gate bridge travel poster 11x14":        "GOLDENGATE_TP_11x14",
        "golden gate bridge travel poster - 11x14":      "GOLDENGATE_TP_11x14",
        "gg travel poster 11x14":                        "GOLDENGATE_TP_11x14",
        "gg travel poster - 11x14":                      "GOLDENGATE_TP_11x14",
        "golden gate travel poster 12x16":               "GOLDENGATE_TP_12x16",
        "golden gate travel poster - 12x16":             "GOLDENGATE_TP_12x16",
        # GG Travel Poster MAGNET (separate SKU)
        "golden gate travel poster magnet":              "GOLDENGATETP_MAG",
        "golden gate bridge travel poster magnet":       "GOLDENGATETP_MAG",
        "gg travel poster magnet":                       "GOLDENGATETP_MAG",
        "golden gate travel (new version)":              "GOLDENGATETP_MAG",
        # GG Travel Poster STICKER (separate SKU)
        "golden gate travel sticker":                    "GGTRAVELPOSTER_STICKER",
        "golden gate bridge travel sticker":             "GGTRAVELPOSTER_STICKER",
        "golden gate travel":                            "GGTRAVELPOSTER_STICKER",
        "gg travel sticker":                             "GGTRAVELPOSTER_STICKER",
        # GG Travel Poster CARD (separate SKU — flag if not found)
        "golden gate travel poster card":                "GOLDENGATETRAVELPOSTER_GC",
        "golden gate travel card":                       "GOLDENGATETRAVELPOSTER_GC",
        "gg travel poster card":                         "GOLDENGATETRAVELPOSTER_GC",
        "ferry building travel poster - 8x10":           "FERRYBUILDING_TP_8x10",
        "ferry building travel poster - 11x14":          "FERRYBUILDING_TP_11x14",
        "santa clara university campus map print 8x10":  "SCU_BW_8x10_CURSIVE",
        "stanford campus map print 8x10":               "STANFORD_BW_8x10",
        # California products (partial match misses "State of California" prefix)
        "california tea towel":                          "STATEOFCALIFORNIA_MAP_TT",
        "califonia tea towel":                           "STATEOFCALIFORNIA_MAP_TT",  # typo variant
        "califonia sticker":                             "SFCITYNAME_STICKER",             # typo variant
        # Cards that need exact routing
        "i'd escape alcatraz card":                      "IDESCAPEALCATRAZFORYOU_GC",
        "id escape alcatraz card":                       "IDESCAPEALCATRAZFORYOU_GC",
        "home sweet home greeting card":                 "HOMESWEETSF_GC",
        "home sweet sf greeting card":                   "HOMESWEETSF_GC",
        # Normalized-form overrides — keys match what normalize() returns
        "golden gate travel poster card":                "GOLDENGATETRAVELPOSTER_GC",
        "golden gate travel poster magnet":              "GOLDENGATETP_MAG",
        "city by the bay local notion magnet":           "MAGNET_SFCITYBYTHEBAY_LOCALNOTION",
        "ferry building acrylic die cut magnet":         "AC_SF_FB_MAG",
        "california map tea towel":                      "STATEOFCALIFORNIA_MAP_TT",
        "california tea towel":                          "STATEOFCALIFORNIA_MAP_TT",
        # Stickers
        "california state sticker (black and white)":    "CA_BLOCKFONT_BW_STICKER",
        "california state sticker black and white":      "CA_BLOCKFONT_BW_STICKER",
        "ca state sticker black and white":              "CA_BLOCKFONT_BW_STICKER",
        # Magnets — discontinued/renamed products
        "city by the bay local notion magnet":           "MAG-CITYBYTHEBAY-LOCALNOTION",  # discontinued → Pink
        "city by the bay magnet":                        "MAG-CITYBYTHEBAY-LOCALNOTION",
        "local notion magnet":                           "MAG-CITYBYTHEBAY-LOCALNOTION",
        "sf magnet set":                                 "SANFRANCISCOICONS_MAGNETSET",
        "san francisco magnet set":                      "SANFRANCISCOICONS_MAGNETSET",
        "magnet set san francisco":                      "SANFRANCISCOICONS_MAGNETSET",
        # Keychains
        "painted lady keychain - pink":                  "KC-PAINTEDLADY-PINK",
        "painted lady keychain pink":                    "KC-PAINTEDLADY-PINK",
        "painted lady keychain - blue":                  "KC-PAINTEDLADY-BLUE",
        "painted lady keychain blue":                    "KC-PAINTEDLADY-BLUE",
        "painted lady keychain - green":                 "KC-PAINTEDLADY-GREEN",
        "painted lady keychain green":                   "KC-PAINTEDLADY-GREEN",
        # Retro Ferry Building Sticker — NOT a magnet
        "retro ferry building sticker":                  "RETRO_SF_FB_STICKER",
        "retro sf ferry building sticker":               "RETRO_SF_FB_STICKER",
        "retro ferry building poster sticker":           "RETRO_SF_FB_STICKER",
        # Stickers — override Ricochet numeric SKUs
        "california state sticker (blue)":               "CA_BLOCKFONT_BLUE_STICKER",
        "california state sticker blue":                 "CA_BLOCKFONT_BLUE_STICKER",
        "ca state sticker blue":                         "CA_BLOCKFONT_BLUE_STICKER",
        "golden gate sticker pink":                      "GGBRIDGE_PINK_STICKER",
        "golden gate bridge sticker pink":               "GGBRIDGE_PINK_STICKER",
        "golden gate bridge sticker (pink)":             "GGBRIDGE_PINK_STICKER",
        "illustrated fisherman's wharf landmark sticker": "FW_ILLUSTRATED_STICKER",
        "illustrated fishermans wharf landmark sticker": "FW_ILLUSTRATED_STICKER",
        # Totes — do NOT use SF_HP_* for totes
        "home sweet san francisco tote":                 "TOTE_HOMESWEETSF",
        "home sweet sf tote":                            "TOTE_HOMESWEETSF",
        "home sweet home tote":                          "TOTE_HOMESWEETSF",
        # Keychains
        "painted lady keychain - yellow":                "KC-PAINTEDLADY-YELLOW",
        "painted lady keychain yellow":                  "KC-PAINTEDLADY-YELLOW",
        # Bay Area prints
        "bay area map print 8x10":                       "BAYAREA_BW_8x10",
        "bay area map print 9x12":                       "BAYAREA_BW_9x12",
        "bay area map print 11x14":                      "BAYAREA_BW_11x14",
        "bay area map print 12x16":                      "BAYAREA_BW_12x16",
        # SF Map Prints — prevent partial match to SFMAP_STICKER
        "san francisco map print 8x10":                  "SF_BW_8x10",
        "san francisco map print 9x12":                  "SF_BW_9x12",
        "san francisco map print 11x14":                 "SF_BW_11x14",
        "san francisco map print 12x16":                 "SF_BW_12x16",
        # Chicago Map Print — NOT CHICAGO_HP_* (HP = hand painted, different product)
        "chicago map print 8x10":                        "CHICAGO_BW_8x10",
        "chicago map print 9x12":                        "CHICAGO_BW_9x12",
        "chicago map print 11x14":                       "CHICAGO_BW_11x14",
        # USA Map Print
        "usa map print 8x10":                            "USA_BW_8x10",
        "usa map print 9x12":                            "USA_BW_9x12",
        # UC Campus Map Prints — TT-CAMPUS-* are TEA TOWELS, not prints
        "uc berkeley campus map print 8x10":             "BERKELEY_CAMPUS_BW_8x10",
        "uc berkeley campus map print":                  "BERKELEY_CAMPUS_BW_8x10",
        "uc santa barbara campus map print 8x10":        "UCSANTABARBARA_BW_8x10",
        "uc santa barbara campus map print":             "UCSANTABARBARA_BW_8x10",
        # Ferry Building PRINT (size in name = print, NOT the travel poster magnet)
        "ferry building print 8x10":                     "FERRYBUILDING_TP_8x10",
        "ferry building print 11x14":                    "FERRYBUILDING_TP_11x14",
        "8x10 ferry building print":                     "FERRYBUILDING_TP_8x10",
        "ferry building travel poster print 8x10":       "FERRYBUILDING_TP_8x10",
        "ferry building travel poster print 11x14":      "FERRYBUILDING_TP_11x14",
        "ferry building travel poster print":            "FERRYBUILDING_TP_8x10",  # normalized form
        # Stickers — prevent HP SKU misassignment (HP = hand painted print)
        "red san francisco pill sticker":                "PILL_SF_RED_STICKER",
        "red sf pill sticker":                           "PILL_SF_RED_STICKER",
        "travel poster golden gate sticker":             "GGTRAVELPOSTER_STICKER",
        "golden gate bridge sticker":                    "GGBRIDGE_PINK_STICKER",
        # City by the Bay stickers — white/black version is STICKER-2
        "white sf city by the bay circle sticker":       "SFCITYBYTHEBAY_CIRCLE_STICKER-2",
        "city by the bay black/white sticker":           "SFCITYBYTHEBAY_CIRCLE_STICKER-2",
        "city by the bay black and white sticker":       "SFCITYBYTHEBAY_CIRCLE_STICKER-2",
        "the city by the bay black/white":               "SFCITYBYTHEBAY_CIRCLE_STICKER-2",
        # Tea Towels — prevent HP SKU misassignment
        "san francisco tea towel":                       "SANFRANCISCO_MAP_TT",
        "sf tea towel":                                  "SANFRANCISCO_MAP_TT",
        # Pencil Pouches — prevent numeric Ricochet SKU misassignment
        "pencil case natural":                           "pp-sf-cn-02",
        "sf icons pencil pouch natural":                 "pp-sf-cn-02",
        "sf blue pouch":                                 "PP-SF-CB-01",
        "sf icons pencil pouch blue":                    "PP-SF-CB-01",
        "pencil case blue":                              "PP-SF-CB-01",
        # Totes
        "block print tote":                              "SF_BLOCKFONT_TOTE",
        "sf block print tote":                           "SF_BLOCKFONT_TOTE",
      # SF City Name Tote — NOT SF_HP_11x15 (HP = hand painted print)
        "san francisco city tote":                       "SF_BLOCKFONT_TOTE",
        "sf city tote":                                  "SF_BLOCKFONT_TOTE",
        "san francisco city name tote":                  "SF_BLOCKFONT_TOTE",
        # Hats
        "sf fog dad hat - light blue":                   "DH-004-LB",
        "sf fog dad hat light blue":                     "DH-004-LB",
        "fog dad hat light blue":                        "DH-004-LB",
        "fog dad hat - light blue":                      "DH-004-LB",
        # Magnets
        "magnets set":                                   "SANFRANCISCOICONS_MAGNETSET",
        "magnet set":                                    "SANFRANCISCOICONS_MAGNETSET",
        # Cards
        "wishing you a sweet birthday cake card":        "SWEETBDAY_GC",
        "sweet birthday cake card":                      "SWEETBDAY_GC",
        # ── 6/18/2026 fix: items that fell back to raw Ricochet numeric SKUs ──
        # These were correctly named but find_sku() missed them; adding explicit
        # lowercase keys ensures they always resolve to the right inventory SKU.
        "acrylic painted ladies magnet":                     "AC_SF_PLADIES_MAG",
        "acrylic painted ladies magnet (acrylic)":           "AC_SF_PLADIES_MAG",
        "bay area map print 8x10":                           "BAYAREA_BW_8x10",
        "bay area map print 9x12":                           "BAYAREA_BW_9x12",
        "bay area map print 11x14":                          "BAYAREA_BW_11x14",
        "bay area map print 12x16":                          "BAYAREA_BW_12x16",
        "california state sticker (black and white)":        "CA_BLOCKFONT_BW_STICKER",
        "california state sticker black and white":          "CA_BLOCKFONT_BW_STICKER",
        "chicago map print 8x10":                            "CHICAGO_BW_8x10",
        "chicago map print 9x12":                            "CHICAGO_BW_9x12",
        "chicago map print 11x14":                           "CHICAGO_BW_11x14",
        "ferry building acrylic die cut magnet":             "AC_SF_FB_MAG",
        "ferry building retro postcard":                     "FERRYBUILDING_RETRO_PC",
        "golden gate acrylic die cut magnet":                "AC_SF_GGB_MAG",
        "golden gate bridge sticker (pink)":                 "GGBRIDGE_PINK_STICKER",
        "golden gate travel poster magnet":                  "GOLDENGATETP_MAG",
        "home sweet home sticker":                           "HOMESWEETSF_STICKER",
        "magnet set san francisco":                          "SANFRANCISCOICONS_MAGNETSET",
        "postcards 3 for $11":                               "postcards3for11",
        "retro ferry building poster magnet":                "SF_RETRO_FB_MAG",
        "retro golden gate bridge poster sticker":           "RETRO_GGB_STICKER",
        "retro painted ladies poster magnet":                "SF_RETRO_PL_MAG",
        "san francisco golden gate bridge retro postcard":   "SFGGBRIDGE_RETRO_PC",
        "santa clara university campus map print 8x10":      "SCU_BW_8x10_CURSIVE",
        "santa clara university campus map print":           "SCU_BW_8x10_CURSIVE",
        "sf city by the bay dad hat - cream":                "DH-002-CR",
        "sf city by the bay dad hat":                        "DH-002-CR",
        "sf city name with golden gate sticker":             "SFCITYNAME_STICKER",
        # ── 6/28/2026 fix: new Ricochet item name variants ────────────────────────
        # Revenue fix applied above: changed aged_price → agreed (Agreed = actual sale price).
        # These entries cover new/changed item names in the Ricochet export format.
        "blue pencil pouches":                    "PP-SF-CB-01",
        "natural pencil pouches":                 "pp-sf-cn-02",
        "home sweet magnet":                      "HOMESWEETSF_MAG",
        "golden gate retro postcard":             "SFGGBRIDGE_RETRO_PC",
        "retro golden gate postcard":             "SFGGBRIDGE_RETRO_PC",
        "vntage sfo luggage tag sticker":         "LUGGAGETAG_SFO_STICKER",
        "twists and turns card":                  "TWISTSANDTURNS_GCARD",
        "home sweet san francisco card":          "HOMESWEETSF_GC",
        "fog city dad hat - light blue":          "DH-004-LB",
        "fog city dad hat":                       "DH-004-LB",
        "retro painted ladies travel poster":     "SF_RETRO_PL_MAG",
        "san francisco pill sticker":             "PILL_SF_RED_STICKER",
        "san francisco. pencil case":             "pp-sf-cn-02",
        "sweetest birthday greeting card":        "SWEETBDAY_GC",
        "retrogg bridge travel poster magent":    "SF_RETRO_GGB_MAG",
        "retro gg bridge travel poster magent":   "SF_RETRO_GGB_MAG",
        "sf icons magnet set":                    "SANFRANCISCOICONS_MAGNETSET",
        "sf city name tote":                      "SF_BLOCKFONT_TOTE",
        "blue ca sticker":                        "CA_BLOCKFONT_BLUE_STICKER",
        "i'd climb any hill card":                "IDCLIMBANYHILL_A2CARD",
        "i'd climb greeting card":                "IDCLIMBANYHILL_A2CARD",
        "blue painted lady":                      "KC-PAINTEDLADY-BLUE",
        "blue painted lady keychain":             "KC-PAINTEDLADY-BLUE",
        "pink painted lady keychain":             "KC-PAINTEDLADY-PINK",
        "painted lady blue keychain":             "KC-PAINTEDLADY-BLUE",
        "luggage tag keychain":                   "KC-SFO-LUGGAGETAG",
        "sfo luggage tag":                        "SFO_LUGGAGETAG_MAGNET",
        "window seat greeting card":              "WINDOWSEAT_GC",
        "pencil case blue sf":                    "PP-SF-CB-01",
        "sf felt lettered dad hat":               "DH-003-NB",
        "sf bridge dad hat - navy":               "DH-001-NB",
        "sf icons greeting card":                 "SFICONS_BLUE_GC",
        "sf blue icons postcard":                 "SFBLUEICONS_POSTCARD",
        "illustrated ferry building landmark sticker": "FB_ILLUSTRATED_STICKER",
        "8x10 bay area map":                      "BAYAREA_BW_8x10",
        "8x10 golden gate travel print":          "GOLDENGATE_TP_8x10",
        "8x10 sf map print":                      "SF_BW_8x10",
        "blue icons postcard":                    "SFBLUEICONS_POSTCARD",
        "cape cod map print 8x10":                "CAPECOD_BW_8x10",
        "austin map print 8x10":                  "AUSTIN_BW_8x10",
        "ohio state university campus map print 8x10": "OHIOSTATE_BW_8x10",
        "purdue university campus map print 8x10": "PURDUE_BW_8x10",
        "jersey city map print 8x10":             "JERSEYCITY_BW_8x10",
        "los angeles map print 8x10":             "LA_BW_8x10",
        "napa valley map print 8x10":             "NAPAVALLEY_BW_8x10",
        "minneapolis map print 8x10":             "MPLS_BW_8x10",
        "pittsburgh map print 8x10":              "PITTSBURGH_BW_8x10",
        "paris map print 8x10":                   "PARIS_BW_8x10",
        "stanford campus map print 8x10":         "STANFORD_BW_8x10",
        "uc berkeley campus map print 8x10":      "BERKELEY_CAMPUS_BW_8x10",
        "ucla campus map print 8x10":             "UCLA_BW_8x10",
        "retro golden gate bridge poster magnet":  "SF_RETRO_GGB_MAG",
        "home sweet san francisco art print 11x11": "HOMESWEETSF_11x15",
        "sf tote block letters":                  "SF_BLOCKFONT_TOTE",
        "postcards 3 for $10":                    "postcards3for11",
        # ── 8/24/2026 fix: items resolving to raw Ricochet codes (manual-paste
        # incident review). Inventory Summary confirmed current as of this date.
        "stanford tea towel":                     "TT-CAMPUS-STANFORD",
        "sf magnetic bookmarks":                  "BOOKMARK-MAGNETIC-SET",
        "san diego map print 8x10":                "SANDIEGO_BW_8x10",
        "san diego map print 8x10 - aleisha":       "SANDIEGO_BW_8x10",
        "san diego map print 11x14":                "SANDIEGO_BW_11x14",
        "san diego map print 9x12":                 "SANDIEGO_BW_9x12",
        "san diego map print 12x16":                "SANDIEGO_BW_12x16",
        # 9/8/2026 fix: campus/state/city map PRINTS resolving to the wrong
        # product (Tea Towel SKU, a Hand-Painted SKU, or a raw Ricochet code)
        # because the "- Aleisha" suffix (or an unusual size) meant these
        # never exact-matched and fell through to a bad broad/substring match.
        "sf landmark mug - aleisha":                 "MUG-SF-LDMKS",
        "sf landmark mug":                           "MUG-SF-LDMKS",
        "uc berkeley campus map print 8x10 - aleisha": "BERKELEY_CAMPUS_BW_8x10",
        "uc santa barbara campus map print 8x10 - aleisha": "UCSANTABARBARA_BW_8x10",
        "ucla campus map print 11x14 - aleisha":     "UCLA_BW_11x14",
        "ucla campus map print 11x14":               "UCLA_BW_11x14",
        "university of washington campus map print 11x14": "UofWASHINGTON_BW_11x14",
        "california map print 11x14 - aleisha":      "STATEOFCALIFORNIA_BW_11x14",
        "california map print 11x14":                "STATEOFCALIFORNIA_BW_11x14",
        "detroit map print 8x10 - aleisha":          "DETROIT_BW_8x10",
        "detroit map print 8x10":                    "DETROIT_BW_8x10",
        "lake tahoe map print - aleisha":            "LAKETAHOE_BW_11x14",
        "lake tahoe map print 8x10 cursive":         "LAKETAHOE_BW_8x10",
        # 9/8/2026 fix, round 2 - more sized map prints that leaked into a
        # Tea Towel SKU, a Hand-Painted ("HP") SKU, or a raw Ricochet code.
        "colored pencil kit - aleisha":              "COLOREDPENCILKIT_BLUE",
        "colored pencil kit":                        "COLOREDPENCILKIT_BLUE",
        "cal poly slo campus map print 8x10 - aleisha": "CALPOLYSLO_BW_8x10",
        "chicago map print 9x12 - aleisha":          "CHICAGO_BW_9x12",
        "san francisco map print 8x10 - aleisha":    "SF_BW_8x10",
        "california map print 8x10 - aleisha":       "STATEOFCALIFORNIA_BW_8x10",
        "boston map print 8x10 - aleisha":           "BOSTON_BW_8x10",
        "bay area map print 8x10 - aleisha":         "BAYAREA_BW_8x10",
        "uc santa barbara campus map print 9x12":    "UCSANTABARBARA_BW_9x12",
        "usc campus map print 11x14":                "USC_BW_11x14",
        "ohio state university map print 8x10 - aleisha": "OHIOSTATEU_BW_8x10",
        "uc davis campus map print 8x10 - aleisha":  "UCDAVIS_BW_8x10",
        # 12/3/2026: ornament was resolving to SF_HP_11x15 (Hand-Painted print)
        "san francisco landmarks ornament - aleisha": "ORNAMENT-SF-LDMK",
        "san francisco landmarks ornament":           "ORNAMENT-SF-LDMK",
        "sf landmarks ornament - aleisha":            "ORNAMENT-SF-LDMK",
        "sf landmarks ornament":                      "ORNAMENT-SF-LDMK",
        # 11/10/2026: Inventory Summary's acrylic magnet SKUs changed back to
        # MAG-AC-SF-* (later keys win over the earlier AC_SF_* entries above).
        "ferry building acrylic die cut magnet":     "MAG-AC-SF-FERRYB",
        "acrylic ferry building magnet":             "MAG-AC-SF-FERRYB",
        "acrylic ferry building":                    "MAG-AC-SF-FERRYB",
        "golden gate acrylic die cut magnet":        "MAG-AC-SF-GGB",
        "acrylic golden gate bridge magnet":         "MAG-AC-SF-GGB",
        "acrylic golden gate magnet":                "MAG-AC-SF-GGB",
        "acrylic gg magnet":                         "MAG-AC-SF-GGB",
        "golden gate bridge acrylic die cut magnet": "MAG-AC-SF-GGB",
        "gg acrylic die cut magnet":                 "MAG-AC-SF-GGB",
        "golden gate bridge acrylic":                "MAG-AC-SF-GGB",
        "fishermans wharf acrylic die cut magnet":   "MAG-AC-SF-FWHARF",
        "acrylic fishermans wharf":                  "MAG-AC-SF-FWHARF",
        "acrylic fisherman's wharf magnet":          "MAG-AC-SF-FWHARF",
        "acrylic fishermans wharf magnet":           "MAG-AC-SF-FWHARF",
        "acrylic painted ladies magnet":             "MAG-AC-SF-PLADIES",
        "acrylic painted ladies":                    "MAG-AC-SF-PLADIES",
        # NOTE: a bare, size-less "Boston Map Print" (no "- Aleisha", no
        # size token) is intentionally NOT hardcoded here - its size varies
        # by price ($20->8x10, $32->9x12, $38->11x14; see
        # resolve_ambiguous_map_print). The 9/8 case at $32 is 9x12.
    }
    # 0. Exact-match override - curated fixes always take priority over fuzzy matching
    # The Inventory Summary is the source of truth: if it has since been
    # reorganized so the override's SKU no longer exists there, don't trust the
    # stale override -- try the live lookup first and only fall back to the
    # override at the very end. (Fixes recurring OVERRIDES drift, e.g.
    # AC_SF_FB_MAG vs the Inventory's current MAG-AC-SF-FERRYB, 2026-11-10.)
    _valid_skus = {s for s in (all_lookup.values() if isinstance(all_lookup, dict) else []) if s}
    _stale_override = ""
    if key in OVERRIDES:
        if not _valid_skus or OVERRIDES[key] in _valid_skus:
            return OVERRIDES[key]
        _stale_override = OVERRIDES[key]

    # Categories where a category-hint match must NEVER fall through to the
    # broad, cross-category search in step 2 below. Without this guard, an
    # item name (e.g. "Stanford Tea Towel") that doesn't exact/partial-match
    # anything within its own category could still get grabbed by the broad
    # search against an unrelated "Hand Painted" (HP) print SKU, since HP
    # print names often share the same city-name substring as the Tea Towel
    # item (e.g. a "California ... Hand Painted" print vs "California Tea
    # Towel"). HP is a completely different product line and must never be
    # assigned to a Tea Towel sale.
    # Fixed 2026-08-24 after a Tea Towel row was found mis-mapped to an HP SKU.
    LOCKED_CATEGORIES = {"Tea Towel"}

    # 1. Category-filtered search - only look in the right product type
    skip_broad_search = False
    for keyword, categories in CATEGORY_HINTS.items():
        if keyword in key:
            cat_pool = {}
            for cat in categories:
                cat_pool.update(by_category.get(cat, {}))
            if cat_pool:
                result = _match(cat_pool, key)
                if result and _sku_is_valid_for_item(item_name, result):
                    return result
            if categories & LOCKED_CATEGORIES:
                skip_broad_search = True
            break   # keyword matched - don't try other keywords

    # 2. Broad search across all categories (skipped for locked categories —
    # see LOCKED_CATEGORIES above)
    if not skip_broad_search:
        result = _match(all_lookup, key)
        if result and _sku_is_valid_for_item(item_name, result):
            return result

    # 3. Recent-sales-history lookup - exact name match only (no fuzzy
    # substring matching here, unlike step 4 below), and every entry in
    # recent_lookup was already validated against the CURRENT Inventory
    # Summary when it was built, so this can't reintroduce a stale SKU.
    if key in recent_lookup and _sku_is_valid_for_item(item_name, recent_lookup[key]):
        return recent_lookup[key]

    # 4. Hardcoded overrides - fallback only, checked last (substring match).
    # For locked categories (e.g. Tea Towel), never return a SKU containing
    # "_HP_"/"HP" (Hand Painted prints) even via this substring fallback.
    for override_name, sku in OVERRIDES.items():
        if key in override_name or override_name in key:
            if skip_broad_search and "HP" in sku.upper():
                continue
            if not _sku_is_valid_for_item(item_name, sku):
                continue
            return sku
    return _stale_override


def resolve_ambiguous_map_print(item_name: str, unit_price: float, lookup: dict) -> str:
    """
    Handle "<City> Map Print" item names that arrive from Ricochet with no
    size in the name at all (unlike "<City> Map Print 8x10", which resolves
    normally via OVERRIDES/category search). We disambiguate using price:
        $20/unit  -> 8x10
        $32/unit  -> 9x12
        $38/unit  -> 11x14
    Only fires when:
      - the name matches "... map print" with NO existing size token, and
      - unit_price is a confident match (within $2) for one of the known
        price points.
    Returns "" if it can't confidently resolve (falls back to normal flow).
    Added 2026-08-24 after "San Diego Map Print" (no size, $ blank/unclear)
    landed in Fog City Sales with a raw Ricochet code instead of a SKU.
    $32/9x12 price point added 2026-08-24 after user confirmed a real
    San Diego Map Print sale at $32 was actually the 9x12 size.
    """
    key = item_name.strip().lower()
    if re.search(r'\b(8x10|9x12|11x14|12x16)\b', key):
        return ""  # size already present — let the normal path handle it
    if not re.search(r'\bmap print\b', key):
        return ""
    if unit_price is None:
        return ""
    if abs(unit_price - 20) <= 2:
        size = "8x10"
    elif abs(unit_price - 32) <= 2:
        size = "9x12"
    elif abs(unit_price - 38) <= 2:
        size = "11x14"
    else:
        return ""

    # Strip trailing "- Aleisha"/"map print" to isolate the city name
    city_key = re.sub(r'\s*-\s*aleisha\s*$', '', key)
    city_key = re.sub(r'\s*map print\s*$', '', city_key).strip()
    if not city_key:
        return ""

    all_lookup  = lookup.get("all", lookup) if isinstance(lookup, dict) else lookup
    by_category = lookup.get("by_category", {}) if isinstance(lookup, dict) else {}
    cat_pool = {}
    for cat in ("City Print", "School Prints"):
        cat_pool.update(by_category.get(cat, {}))
    pool = cat_pool or all_lookup

    candidates = {name: sku for name, sku in pool.items()
                  if city_key in name and size in name}
    if len(candidates) == 1:
        return next(iter(candidates.values()))
    return ""


# ── Step 2: Determine upload window from last column F entry ──────────────────

def get_window_start(sheets) -> date:
    """
    Read all values in column F of Fog City Sales.
    Walk backwards to find the last non-empty cell.
    Parse the END date from its label, e.g.:
        "5/1 - 5/17 ricochet export"  →  May 17  →  window starts May 18
        "5/17 ricochet export"         →  May 17  →  window starts May 18
        "5/1-5/17 ricochet export"     →  May 17  →  window starts May 18

    Falls back to the 1st of YESTERDAY's month if column F is empty or unparseable.
    """
    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{FOG_CITY_TAB}'!F:F",
    ).execute()

    col_f = result.get("values", [])

    # Find the last non-empty cell walking backwards
    last_label = None
    for row in reversed(col_f):
        if row and str(row[0]).strip():
            last_label = str(row[0]).strip()
            break

    if not last_label:
        fallback = YESTERDAY.replace(day=1)
        log.warning(f"Column F is empty — falling back to start of month: {fallback}")
        return fallback

    log.info(f"Last column F value: '{last_label}'")

    # Extract all date tokens of the form M/D or M/D/YYYY
    date_tokens = re.findall(r'\b(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?\b', last_label)

    if not date_tokens:
        fallback = YESTERDAY.replace(day=1)
        log.warning(f"No date found in '{last_label}' — falling back to {fallback}")
        return fallback

    # The LAST date token is the end of the range
    month_s, day_s, year_s = date_tokens[-1]
    month = int(month_s)
    day   = int(day_s)

    if year_s:
        year = int(year_s)
        if year < 100:
            year += 2000
    else:
        # Infer year: use current year; if candidate is in the future, step back one year
        year      = YESTERDAY.year
        candidate = date(year, month, day)
        if candidate > YESTERDAY:
            year -= 1

    last_upload_end = date(year, month, day)
    window_start    = last_upload_end + timedelta(days=1)

    log.info(f"Last upload ended {last_upload_end} → new window starts {window_start}")
    return window_start


# ── Step 3: Scrape Ricochet payout table ──────────────────────────────────────

def scrape_ricochet() -> list[dict]:
    """Log in to Ricochet and return all payout rows as a list of dicts."""
    log.info("Launching headless browser to scrape Ricochet…")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page    = browser.new_page()

        # Login
        page.goto(f"{RICOCHET_URL}/login", wait_until="networkidle")
        page.fill('input[type="text"], input[name="username"], input[placeholder*="sername"]', EMAIL)
        page.fill('input[type="password"]', PASSWORD)
        page.click('button[type="submit"], button:has-text("Login")')
        page.wait_for_url(f"{RICOCHET_URL}/dashboard", timeout=15_000)
        log.info("Logged in successfully.")

        # Go to Payout tab
        page.click('text=Payout')
        page.wait_for_selector('table tr', timeout=10_000)
        page.wait_for_load_state("networkidle")

        rows = page.evaluate("""
            () => {
                const rows = document.querySelectorAll('table tr');
                const data = [];
                rows.forEach(row => {
                    const cells = row.querySelectorAll('td, th');
                    const r = Array.from(cells).map(c => c.innerText.trim());
                    if (r.length > 0) data.push(r);
                });
                return data;
            }
        """)
        browser.close()

    if not rows:
        raise RuntimeError("No rows returned from Ricochet payout table.")

    # Header: Item, SKU, Sale, Agreed, Cost/Split, Aged Price, Discounts, Sold, Amount
    headers = [h.lower().replace("/", "_").replace(" ", "_") for h in rows[0]]
    log.info(f"Headers: {headers}  |  Total rows (incl. header): {len(rows)}")

    records = [dict(zip(headers, row)) for row in rows[1:] if len(row) == len(headers)]
    log.info(f"Raw records: {len(records)}")
    return records


# ── Step 4: Filter to the computed date window ────────────────────────────────

def filter_by_date(records: list[dict], window_start: date, window_end: date) -> list[dict]:
    """Keep only rows where 'sold' date is within [window_start, window_end]."""
    filtered = []
    for r in records:
        try:
            d = datetime.strptime(r.get("sold", ""), "%m-%d-%Y").date()
        except ValueError:
            continue
        if window_start <= d <= window_end:
            r["_date"] = d
            filtered.append(r)
    log.info(f"After date filter ({window_start} – {window_end}): {len(filtered)} rows")
    return filtered


# ── Step 5: Normalize item names ──────────────────────────────────────────────

def normalize(name: str) -> str:
    nl = name.strip().lower()

    # 3-for-$11 bundles
    if re.search(r'sticker.{0,15}11|11.{0,15}sticker|3.{0,5}for.{0,5}\$?11.{0,10}sticker|sticker.{0,10}3.{0,5}for', nl):
        return 'Stickers- 3 for $11'
    if re.search(r'postcard.{0,15}11|11.{0,15}postcard|3.{0,5}for.{0,5}\$?11.{0,10}postcard|postcard.{0,10}3.{0,5}for', nl):
        return 'Postcards 3 for $11'

    # GG Travel Poster PRINTS — must fire before magnet/sticker/card checks
    if re.search(r'(gg|golden.?gate).{0,20}travel.{0,20}poster.{0,5}8x10|8x10.{0,20}(gg|golden.?gate).{0,20}travel', nl):
        return 'Golden Gate Travel Poster 8x10'
    if re.search(r'(gg|golden.?gate).{0,20}travel.{0,20}poster.{0,5}11x14|11x14.{0,20}(gg|golden.?gate).{0,20}travel', nl):
        return 'Golden Gate Travel Poster 11x14'
    if re.search(r'(gg|golden.?gate).{0,20}travel.{0,20}poster.{0,5}12x16', nl):
        return 'Golden Gate Travel Poster 12x16'

    # GG Travel Poster CARD
    if re.search(r'(gg|golden.?gate).{0,15}travel.{0,5}(poster.{0,5})?card', nl):
        return 'Golden Gate Travel Poster Card'

    # Retro GG / GG Travel Poster magnets
    if re.search(r'retro.{0,8}(gg|golden.?gate).{0,20}(magnet|magent)', nl):
        return 'Retro GG Travel Poster magnet'
    if re.search(r'(gg|golden.?gate).{0,10}travel.{0,10}(poster.{0,5})?magnet', nl):
        return 'Golden Gate Travel Poster Magnet'

    # Retro GG / GG Travel Poster stickers
    if re.search(r'retro.{0,8}(gg|golden.?gate).{0,20}(poster.{0,5})?sticker', nl):
        return 'Retro Golden Gate Bridge Poster Sticker'
    if re.search(r'(gg|golden.?gate).{0,10}travel.{0,10}(poster.{0,5})?sticker', nl):
        return 'Golden Gate Travel Poster Sticker'

    # Ferry Building magnets / sticker — sticker and travel poster checks before retro magnet
    # Size in name (8x10 etc.) = it's a print, not a magnet
    if re.search(r'ferry building.{0,30}(8x10|9x12|11x14|12x16)', nl):
        return 'Ferry Building Travel Poster Print'
    # Illustrated landmark sticker is a DISTINCT product from the retro poster sticker --
    # must be checked before the broader retro/poster regex below. Fixed 2026-08-11
    # (previously misclassified into 'Retro Ferry Building Poster Sticker', which then
    # resolved to the wrong/stale SKU via OVERRIDES).
    if re.search(r'illustrated.{0,20}ferry building.{0,20}(landmark.{0,5})?sticker', nl):
        return 'Illustrated Ferry Building Landmark Sticker'
    if re.search(r'(retro.{0,10})?ferry building.{0,20}(poster.{0,5})?sticker', nl):
        return 'Retro Ferry Building Poster Sticker'
    if re.search(r'ferry building.{0,20}travel.{0,10}(poster.{0,5})?magnet', nl):
        return 'Ferry Building Travel Poster Magnet'
    if re.search(r'(retro.{0,8})?ferry building.{0,20}(poster|retro).{0,10}magnet', nl):
        return 'Retro Ferry Building Poster Magnet'

    # Retro Painted Ladies magnet
    if re.search(r'retro.{0,10}painted lad.{0,20}(poster.{0,5})?magnet', nl):
        return 'Retro Painted Ladies Poster Magnet'

    # ACRYLIC die-cut magnets
    if re.search(r'(acrylic|die.?cut).{0,20}(golden gate|gg).{0,20}magnet|(golden gate|gg).{0,20}(acrylic|die.?cut).{0,20}magnet|golden gate acrylic magnet', nl):
        return 'Golden Gate Acrylic Die Cut Magnet'
    if re.search(r'(acrylic|die.?cut).{0,20}ferry building.{0,20}magnet|ferry building.{0,20}(acrylic|die.?cut).{0,20}magnet|acrylic ferry building', nl):
        return 'Ferry Building Acrylic Die Cut Magnet'
    if re.search(r'(acrylic|die.?cut).{0,20}fisherm|fisherm.{0,20}(acrylic|die.?cut)', nl):
        return 'Fishermans Wharf Acrylic Die Cut Magnet'
    if re.search(r'(acrylic|die.?cut).{0,20}painted lad|painted lad.{0,15}(acrylic|die.?cut)|die cut painted ladies magnet|painted ladies acrylic magnet', nl):
        return 'ACRYLIC Painted Ladies Magnet'
    if re.search(r'(sf|san francisco).{0,10}house.{0,10}(acrylic|die.?cut|magnet)|acrylic.{0,15}(sf|san francisco).{0,10}house|sf houses acrylic', nl):
        return 'SF Houses Acrylic Die Cut Magnet'
    if re.search(r'(acrylic|die.?cut).{0,20}sfo|sfo.{0,20}(acrylic|die.?cut)|sfo luggage tag (acrylic|die)', nl):
        return 'SFO Luggage Tag Acrylic Magnet'

    # GG Acrylic print (not magnet)
    if re.search(r'golden gate.{0,10}(bridge.{0,5})?acrylic(?!.{0,15}magnet)', nl):
        return 'Golden Gate Bridge acrylic'

    # SF Illustrated Landmark Magnet
    if re.search(r'sf (illustrated|aleisha).{0,10}(landmark.{0,5})?magnet|aleisha magnet', nl):
        return 'SF Illustrated Landmarks Magnet'

    # Magnet sets
    if re.search(r'(sf|san francisco).{0,10}(icons?.{0,5})?magnet set|magnet set.{0,10}(sf|san francisco)|magnet set$', nl):
        return 'Magnet set San Francisco'

    # Hats
    if re.search(r'sf fog dad hat', nl): return 'SF Fog Dad Hat - Light Blue'
    if re.search(r'sf felt.{0,10}(lettered.{0,5})?dad hat', nl): return 'SF Felt Lettered Dad Hat - Navy'
    if re.search(r'sf bridge (rope hat|hat).{0,10}red', nl): return 'SF Bridge Rope Hat - Red'
    if re.search(r'sf bridge (rope hat|hat).{0,10}white', nl): return 'SF Bridge Rope Hat - White'
    if re.search(r'sf bridge (rope hat|hat).{0,10}green', nl): return 'SF Bridge Rope Hat - Green'
    if re.search(r'sf bridge (rope hat|hat).{0,10}navy', nl): return 'SF Bridge Rope Hat - Navy'
    if re.search(r'sf bridge.{0,5}(rope|dad) hat|sf bridge dad hat|sf bridge hat', nl): return 'Sf Bridge Dad hat'
    if re.search(r'(sf |san francisco )?city by the bay.{0,10}(dad )?hat|city by the bay hat', nl): return 'SF City By The Bay Dad Hat - Cream'
    if re.search(r'(sf |san francisco )?(fuzzy patch.{0,5})?trucker hat|sf trucker', nl): return 'SF Fuzzy Patch Trucker Hat - Navy'
    if re.search(r'sf.{0,5}(fog|felt|bridge|trucker|rope|dad).{0,10}hat', nl): return 'SF Fog Dad Hat - Light Blue'

    # Cards
    if re.search(r"i'?d escape alcatraz", nl): return "I'd Escape Alcatraz Card"
    if re.search(r"i'?d climb.{0,15}(hill|any)", nl) or 'id climb' in nl: return "I'd Climb Any Hill For You greeting card"
    if re.search(r'window seat', nl): return "I'd Give Up My Window Seat card"
    if re.search(r'twi?st.{0,8}turn', nl): return 'Thru twists and turns greeting card'
    if re.search(r'sunny.{0,10}75', nl): return 'Sunny and 75 in SF Card'
    if re.search(r'sweet.{0,15}(birthday|bday)|wishing.{0,10}sweet|sweetbday', nl): return 'Wishing You A Sweet Birthday Cake Card'
    if re.search(r'golden gate.{0,15}(travel.{0,5})?card|gg.{0,5}travel.{0,5}card|ggtravel card', nl): return 'Golden Gate Travel Poster Card'
    if re.search(r'ferry building.{0,10}(travel.{0,5})?card', nl): return 'Art By Aleisha Cards'
    if re.search(r'(sf|san francisco).{0,10}map.{0,10}(greeting.{0,5})?card', nl): return 'San Francisco Map Greeting Card'
    if re.search(r'bay area.{0,10}map.{0,10}(greeting.{0,5})?card', nl): return 'Bay Area Map Greeting card'

    # Postcards (single)
    if re.search(r'san francisco.{0,10}(golden gate.{0,10})?retro postcard|sfgg|sf golden gate.{0,10}retro', nl):
        return 'San Francisco Golden Gate Bridge Retro Postcard'
    if re.search(r'blue.{0,10}icons? postcard|blue sf icons? postcard|sf icon postcard blue|sf icons blue postcard|sf blue icons postcard', nl):
        return 'SF Blue Icons Postcard'
    if re.search(r'pink.{0,10}icons? postcard|sf icons postcard$|sf icons postcard.{0,5}pink', nl):
        return 'Pink Icons Postcard'
    if re.search(r'ferry building retro postcard', nl): return 'Ferry Building Retro Postcard'
    if re.search(r'fisherm.{0,10}(wharf.{0,5})?retro postcard', nl): return "Fisherman's Wharf Retro Postcard"
    if re.search(r'lombard.{0,10}(street.{0,5})?retro postcard|retro lombard', nl): return 'Lombard Street Retro Postcard'
    if re.search(r'painted ladies retro postcard|the painted ladies postcard', nl): return 'Painted Ladies Retro Postcard'
    if re.search(r'alcatraz.{0,10}retro postcard|alcatraz island retro postcard', nl): return 'Alcatraz Island Retro Postcard'

    # Sticker sheets
    if re.search(r'(sf|san francisco).{0,10}(landmark.{0,5})?sticker sheet|landmark sticker sheet|sf (vinyl|landmarks) sticker', nl):
        return 'San Francisco Landmark Sticker Sheet'

    # Totes
    if re.search(r'sf.{0,5}(map|icons?|city name).{0,5}tote|(san francisco|sf).{0,10}tote', nl):
        if 'map' in nl:        return 'SF Map tote'
        if 'icon' in nl:       return 'SF Icons Tote Bag'
        if 'city' in nl or 'blockfont' in nl: return 'San Francisco city tote'
        if 'home sweet' in nl: return 'Home Sweet San Francisco Tote'
        return 'SF Icons Tote Bag'

    # Tea towels
    if re.search(r'bay area.{0,10}(map.{0,5})?tea towel|the bay area tea towel', nl): return 'The Bay Area tea towel'
    if re.search(r'(san francisco|sf).{0,10}(map.{0,5})?tea towel|tea towel san francisco', nl): return 'San Francisco Tea Towel'
    if re.search(r'california (state|map).{0,10}tea towel|state of california tea towel|california tea towel|california map tea towel', nl): return 'California Map tea towel'
    if re.search(r'pacific coast.{0,10}tea towel', nl): return 'Pacific Coast Highway Tea Towel'
    if re.search(r'(sf|san francisco).{0,10}snowglobe.{0,10}tea towel', nl): return 'SF Snowglobe Tea Towel'
    if re.search(r'uc (berkeley|santa barbara).{0,10}tea towel|uc berkeley tea', nl): return 'UC Berkeley Tea Towels'
    if re.search(r'ucla.{0,10}tea towel', nl): return 'UCLA Tea Towels'
    if re.search(r'lake tahoe.{0,10}tea towel', nl): return 'Lake Tahoe Tea Towel'

    # Pencil pouches
    if re.search(r'(blue.{0,5})?(sf|san francisco).{0,10}(blue.{0,5})?pou?ch|sf blue pou?ch|blue pencil pou?ch|sf (icons?|pencil) pouch.{0,5}blue|pencil pou?ch', nl):
        return 'SF blue pouch'
    if re.search(r'(natural.{0,5})?pencil pou?ch|natural pou?ch', nl): return 'Natural Pencil Pouches'

    # Keychains
    if re.search(r'green painted lad.{0,10}keychain|painted lad.{0,10}green.{0,10}keychain|painted lady keychain.{0,5}green', nl): return 'Painted Lady Keychain - Green'
    if re.search(r'yellow painted lad.{0,10}keychain|painted lad.{0,10}yellow.{0,10}keychain|painted lady keychain.{0,5}yellow', nl): return 'Painted Lady Keychain - Yellow'
    if re.search(r'pink painted lad.{0,10}keychain|painted lad.{0,10}pink.{0,10}keychain|painted lady keychain.{0,5}pink', nl): return 'Painted Lady Keychain - Pink'
    if re.search(r'blue painted lad.{0,10}keychain|painted lad.{0,10}blue.{0,10}keychain|painted lady keychain.{0,5}blue', nl): return 'Painted Lady Keychain - Blue'
    if re.search(r'sfo.{0,10}(luggage.{0,5})?keychain|sfo keychain', nl): return 'SFO Luggage Tag Keychain'
    if re.search(r'acrylic keychain|sf.{0,5}(icon.{0,5})?keychain|california (icon.{0,5})?keychain|golden gate icon keychain|blue victorian house', nl): return 'Acrylic keychain'

    # SFO luggage tag magnet / sticker
    if re.search(r'sfo luggage (die cut|tag acrylic magnet|tag magnet|sticker)|vntage sfo|vintage sfo', nl): return 'SFO Luggage Tag Acrylic Magnet'

    # Home Sweet SF / Home Sweet Home
    if re.search(r'home sweet (sf|san francisco|home)', nl):
        if 'magnet' in nl: return 'Home Sweet SF Magnet'
        if 'sticker' in nl: return 'Home Sweet Home Sticker'
        if 'tote' in nl:   return 'Home Sweet San Francisco Tote'
        if 'card' in nl:   return 'Home Sweet SF Greeting Card'
        return 'Home Sweet San Francisco Art Print 8x8'

    # Stickers
    if re.search(r'(sf|san francisco).{0,10}city name.{0,10}(with golden gate.{0,5})?sticker|sfcityname', nl): return 'SF City Name With Golden Gate Sticker'
    if re.search(r'(sf|san francisco).{0,10}map sticker|sfmap sticker', nl): return 'SF Map Sticker'
    if re.search(r'bay area map sticker', nl): return 'Bay Area Map Sticker'
    if re.search(r'west coast best coast sticker', nl): return 'West Coast Best Coast sticker'
    if re.search(r'vintage.{0,5}sfo luggage tag sticker|luggagetag sfo sticker', nl): return 'Vintage SFO Luggage Tag Sticker'
    if re.search(r'(ca|california) state sticker.{0,10}(black|b.?w)|b.?w california sticker|california state.{0,10}(black|b.?w)', nl): return 'California State Sticker (Black and White)'
    if re.search(r'(ca|california) state sticker.{0,10}blue|california state.{0,10}blue|blue (ca|california) sticker', nl): return 'California State Sticker (Blue)'
    if re.search(r'(red.{0,5})?(sf|san francisco).{0,5}pill sticker|pill.{0,5}sf|san francisco pill|red pill sticker|california pill', nl): return 'Red San Francisco Pill Sticker'
    if re.search(r'proud tourist sticker', nl): return 'Proud Tourist sticker'
    if re.search(r'i come with baggage', nl): return 'I Come With Baggage Sticker'
    if re.search(r'bon voyage sticker', nl): return 'Bon Voyage Sticker'
    if re.search(r'b.?w city by the bay sticker|white sf city by the bay|sfcitybythebay.{0,5}circle.{0,5}sticker', nl): return 'White SF City By The Bay Circle Sticker'
    if re.search(r'pink sf city by the bay.{0,10}circle sticker|pink city by the bay.{0,10}sticker|pink city sticker', nl): return 'Pink SF City By The Bay Circle Sticker'
    if re.search(r'(sf|san francisco).{0,10}(national park|pennant).{0,5}sticker', nl): return 'San Francisco Pennant Sticker'
    if re.search(r'golden gate bridge sticker', nl): return 'Golden Gate Bridge Sticker (pink)'
    if re.search(r'illustrated.{0,20}(golden gate|gg).{0,20}(landmark.{0,5})?sticker', nl): return 'Illustrated Golden Gate Bridge Landmark Sticker'
    if re.search(r'illustrated.{0,20}fisherm.{0,20}(landmark.{0,5})?sticker', nl): return "Illustrated Fisherman's Wharf Landmark sticker"
    if re.search(r'retro golden gate bridge poster sticker|retro gg.{0,5}(bridge.{0,5})?sticker', nl): return 'Retro Golden Gate Bridge Poster Sticker'

    # Magnets (non-acrylic)
    if re.search(r'(sf|san francisco).{0,10}(pink.{0,5})?icons? magnet|sf pink icons? magnet', nl): return 'SF Pink Icons Magnet'
    if re.search(r'(sf|san francisco).{0,10}block font magnet', nl): return 'SF Block Font Magnet'
    if re.search(r'city by the bay.{0,10}(local notion.{0,5})?magnet|local notion.{0,10}city by the bay', nl): return 'City by the Bay Local Notion Magnet'
    if re.search(r'red greetings from sf.{0,10}(local notion.{0,5})?magnet', nl): return 'Red Greetings From SF Magnet'
    if re.search(r'cable car.{0,10}(fridgedoor.{0,5})?magnet|yellow.{0,5}cable.?car.{0,5}magnet|retro cablecar.{0,5}(poster.{0,5})?magnet|cablecar.{0,10}magnet|cable car magnet', nl): return 'Yellow Cable Car Magnet'
    if re.search(r'pink city by the bay.{0,10}(circle.{0,5})?magnet|pink city.{0,5}(by the bay.{0,5})?magnet|sf pink city circle magnet|magnet.{0,10}sfcitybythebay', nl): return 'Pink City By The Bay Circle Magnet'
    if re.search(r'home sweet sf magnet|home sweet (san francisco|home).{0,5}magnet', nl): return 'Home Sweet SF Magnet'
    if re.search(r'take the scenic route magnet|scenic route magnet', nl): return 'Take The Scenic Route Magnet'
    if re.search(r'california.{0,10}(palm tree.{0,5})?magnet.{0,10}(fridgedoor)?|fridgedoor.{0,5}california', nl): return 'California Palm Tree Magnet'
    if re.search(r'red golden gate bridge.{0,5}square magnet', nl): return 'Red Golden Gate Bridge Square Magnet'
    if re.search(r'(blue.{0,5})?sf.{0,5}waves?.{0,5}magnet|sfwave magnet', nl): return 'Blue SF Waves Magnet'

    return name.strip()


# ── Step 6: Merge by canonical name ───────────────────────────────────────────

def merge_rows(records: list[dict]) -> list[dict]:
    """Group by canonical item name, sum unit counts and revenue, keep first-seen SKU."""
    groups: dict[str, dict] = defaultdict(lambda: {"item": "", "sku": "", "qty": 0, "revenue": 0.0})
    for r in records:
        raw_name  = r.get("item", "").strip()
        canonical = normalize(raw_name)
        key       = canonical.lower()
        g         = groups[key]
        g["item"] = canonical
        g["qty"]  += 1      # each raw row = 1 unit sold
        if not g["sku"]:
            g["sku"] = r.get("sku", "").strip()
        # Sum aged price (revenue)
        try:
            price_str = r.get("agreed", "0").replace("$", "").replace(",", "").strip()
            g["revenue"] += float(price_str) if price_str else 0.0
        except (ValueError, AttributeError):
            pass

    merged = sorted(groups.values(), key=lambda x: x["item"].lower())
    total_rev = sum(m["revenue"] for m in merged)
    log.info(f"After merge: {len(merged)} unique items, {sum(m['qty'] for m in merged)} units, ${total_rev:.2f} revenue")
    return merged


# ── Step 7: Find any existing rows for this exact date range ──────────────────

def find_existing_block(sheets, date_range_label: str):
    """
    Scan column F for rows that exactly match date_range_label.
    Returns (first_row, last_row) 1-indexed, or (None, None) if not present.
    """
    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{FOG_CITY_TAB}'!F:F",
    ).execute()

    col_f     = result.get("values", [])
    first_row = last_row = None

    for i, row in enumerate(col_f):
        sheet_row = i + 1
        cell_val  = str(row[0]).strip() if row else ""
        if cell_val == date_range_label:
            if first_row is None:
                first_row = sheet_row
            last_row = sheet_row

    log.info(f"Existing block for '{date_range_label}': rows {first_row}–{last_row}")
    return first_row, last_row


# ── Step 8: Write to Google Sheet ─────────────────────────────────────────────

def ensure_sheet_has_rows(sheets, sheet_id: int, min_rows: int) -> None:
    """
    Make sure the target sheet's grid has at least `min_rows` rows before we
    try to write to a range that reaches that far. Google Sheets grids have
    a fixed row count (the "grid limit") separate from how much data is in
    them — writing to a range beyond that limit fails with a 400 error
    ("Range ... exceeds grid limits"), even if valueInputOption is set.
    Added 2026-08-28 after run #204 failed appending rows 12788-12811 into
    a grid capped at 12787 rows.
    """
    meta = sheets.get(
        spreadsheetId=SPREADSHEET_ID,
        fields="sheets.properties",
    ).execute()
    current_rows = None
    for s in meta.get("sheets", []):
        props = s.get("properties", {})
        if props.get("sheetId") == sheet_id:
            current_rows = props.get("gridProperties", {}).get("rowCount")
            break
    if current_rows is None:
        log.warning(f"Could not find sheetId {sheet_id} in spreadsheet metadata — "
                    f"skipping grid-size check.")
        return
    if min_rows > current_rows:
        add_rows = (min_rows - current_rows) + 500  # pad extra so this doesn't recur every run
        log.info(f"Grid has {current_rows} rows but we need {min_rows} — "
                 f"growing by {add_rows} rows.")
        sheets.batchUpdate(
            spreadsheetId=SPREADSHEET_ID,
            body={"requests": [{
                "appendDimension": {
                    "sheetId": sheet_id,
                    "dimension": "ROWS",
                    "length": add_rows,
                }
            }]},
        ).execute()


def write_to_sheet(sheets, merged: list[dict], date_range_label: str,
                   first_row, last_row, sku_lookup: dict = None):
    month_name = YESTERDAY.strftime("%B")
    year       = YESTERDAY.year

    def resolve_sku(item_name: str, ricochet_sku: str, unit_price: float = None) -> tuple[str, bool]:
        """Return (sku, needs_review). needs_review=True means no match found."""
        if sku_lookup:
            sheet_sku = find_sku(item_name, sku_lookup)
            if sheet_sku:
                return sheet_sku, False
            # Ambiguous "<City> Map Print" with no size in the name — try
            # price-based disambiguation ($20 -> 8x10, $38 -> 11x14) before
            # giving up and flagging for review.
            price_sku = resolve_ambiguous_map_print(item_name, unit_price, sku_lookup)
            if price_sku:
                return price_sku, False
        return ricochet_sku, True  # fell back to Ricochet SKU — flag for review

    rows_needing_review = []
    new_values = []
    for i, m in enumerate(merged):
        qty = m.get("qty") or 0
        unit_price = (m.get("revenue", 0.0) / qty) if qty else None
        sku, needs_review = resolve_sku(m["item"], m["sku"], unit_price)
        new_values.append([month_name, year, m["item"], sku, m["qty"], date_range_label, round(m.get("revenue", 0.0), 2)])
        if needs_review:
            rows_needing_review.append(i)

    if first_row is not None:
        # Replace the existing block in place, padding with blanks if needed
        existing_count = last_row - first_row + 1
        blanks_needed  = max(0, existing_count - len(new_values))
        padded         = new_values + [["", "", "", "", "", "", ""]] * blanks_needed
        range_str      = f"'{FOG_CITY_TAB}'!A{first_row}:G{first_row + len(padded) - 1}"
        log.info(f"Replacing existing {existing_count} rows at {range_str} "
                 f"with {len(new_values)} data rows + {blanks_needed} blanks")
    else:
        # Append after the last occupied row in column A
        result     = sheets.values().get(
            spreadsheetId=SPREADSHEET_ID,
            range=f"'{FOG_CITY_TAB}'!A:A",
        ).execute()
        last_occ   = len(result.get("values", []))
        append_row = last_occ + 1
        padded     = new_values
        range_str  = f"'{FOG_CITY_TAB}'!A{append_row}:G{append_row + len(padded) - 1}"
        log.info(f"Appending {len(new_values)} rows starting at row {append_row}")

    # Grow the sheet's grid first if this write would exceed its current row limit
    target_last_row = first_row + len(padded) - 1 if first_row is not None else append_row + len(padded) - 1
    ensure_sheet_has_rows(sheets, FOG_CITY_SHEET_ID, target_last_row)

    sheets.values().update(
        spreadsheetId=SPREADSHEET_ID,
        range=range_str,
        valueInputOption="USER_ENTERED",
        body={"values": padded},
    ).execute()

    log.info(f"✅ Sheet updated — {len(merged)} items, "
             f"{sum(m['qty'] for m in merged)} total units written.")

    # Yellow-highlight any rows where SKU couldn't be matched (needs manual review)
    if rows_needing_review:
        start_row = first_row if first_row else append_row
        yellow = {"red": 1.0, "green": 0.95, "blue": 0.0}
        requests = []
        for i in rows_needing_review:
            row_idx = start_row + i - 1  # 0-indexed for batchUpdate
            requests.append({
                "repeatCell": {
                    "range": {
                        "sheetId": FOG_CITY_SHEET_ID,
                        "startRowIndex": row_idx,
                        "endRowIndex":   row_idx + 1,
                        "startColumnIndex": 0,
                        "endColumnIndex":   7,
                    },
                    "cell": {
                        "userEnteredFormat": {
                            "backgroundColor": yellow
                        }
                    },
                    "fields": "userEnteredFormat.backgroundColor",
                }
            })
        sheets.batchUpdate(
            spreadsheetId=SPREADSHEET_ID,
            body={"requests": requests},
        ).execute()
        log.warning(f"⚠️  {len(rows_needing_review)} rows highlighted yellow — SKU not matched, needs review.")


# ── Dashboard JSON export ─────────────────────────────────────────────────────

def _build_category_trends(cat_recent: dict, cat_prev: dict) -> list:
    """
    Compare category sales last 10 days vs prior 20 days (normalised to daily rate).
    Return up to 3 categories with the most drastic change (up or down),
    minimum threshold to filter noise.
    """
    from collections import defaultdict as _dd2
    all_cats = set(list(cat_recent.keys()) + list(cat_prev.keys()))
    results = []
    for cat in all_cats:
        r = cat_recent.get(cat, 0)
        p = cat_prev.get(cat, 0)
        # Normalise to daily rate
        r_daily = r / 10
        p_daily = p / 20
        # Require at least some minimum activity to avoid noise
        if r < 3 and p < 3:
            continue
        if p_daily > 0.01:
            pct = (r_daily - p_daily) / p_daily * 100
        elif r_daily > 0:
            pct = 150  # new activity
        else:
            pct = -100  # dropped to zero
        results.append({
            "category":   cat,
            "qty_recent": round(r),
            "qty_prev":   round(p),
            "pct":        round(pct),
        })

    # Sort by absolute % change, pick top 3 most dramatic
    results.sort(key=lambda x: -abs(x["pct"]))
    return results[:3]


def build_dashboard_json(sheets):
    """
    Read the last 30 days of Fog City Sales data from the sheet,
    compute top 10 items and hot/cold trends, write data.json.
    Aggregates by SKU (source of truth) and maps to display names
    from the Inventory Summary tab so naming is always consistent.
    """
    log.info("Building dashboard JSON…")

    # Display-friendly category groupings (Inventory Summary category → display label)
    CATEGORY_GROUPS = {
        # Stickers — all sticker types in one bucket
        "Stickers":     "Stickers",
        "Sticker":      "Stickers",
        "Sticker Sheet":"Stickers",
        "Sticker Book": "Stickers",
        "Sticker deal": "Stickers",
        # Magnets
        "Magnets":      "Magnets",
        # Postcards — all postcard types in one bucket
        "Postcards":    "Postcards",
        "Postcard deal":"Postcards",
        # Cards — greeting cards and card packs together
        "Greeting Card":"Cards",
        "Card Pack":    "Cards",
        # Map Prints — city maps and campus maps together
        "City Print":   "Map Prints",
        "School Prints":"Map Prints",
        # Other prints kept separate
        "Film Print":   "Film Prints",
        "Landmark":     "Landmark Prints",
        # Other
        "Totes":        "Totes",
        "Tea Towel":    "Tea Towels",
        "Pencil Pouch": "Pencil Pouches",
        "Keychains":    "Keychains",
        "Keychain":     "Keychains",
    }

    # ── Load Inventory Summary: SKU → display name + category ─────────────────
    inv_result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range="'Inventory Summary'!A:E",
    ).execute()
    sku_to_name = {}      # SKU → clean display name
    sku_to_category = {}  # SKU → display category label
    for row in inv_result.get("values", [])[1:]:
        if len(row) >= 5:
            raw_cat   = str(row[0]).strip()
            item_name = str(row[1]).strip()
            sku       = str(row[4]).strip()
            if sku and item_name:
                sku_to_name[sku.upper()] = item_name
            if sku and raw_cat in CATEGORY_GROUPS:
                sku_to_category[sku.upper()] = CATEGORY_GROUPS[raw_cat]

    # ── Load Fog City Sales ───────────────────────────────────────────────────
    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{FOG_CITY_TAB}'!A:G",            # open-ended so sheet growth never cuts off data
    ).execute()
    all_rows = result.get("values", [])

    import re as _re
    from collections import defaultdict as _dd

    def parse_source_dates(source, year):
        tokens = _re.findall(r'\b(\d{1,2})/(\d{1,2})\b', str(source))
        if not tokens:
            return None, None
        try:
            s = date(year, int(tokens[0][0]),  int(tokens[0][1]))
            e = date(year, int(tokens[-1][0]), int(tokens[-1][1]))
            if e < s:
                e = date(year + 1, int(tokens[-1][0]), int(tokens[-1][1]))
            return s, e
        except Exception:
            return None, None

    # Group rows by source label, keyed by SKU
    source_groups = {}
    for row in all_rows[1:]:
        if len(row) < 6:
            continue
        try:
            year_val = int(float(row[1])) if row[1] else 0
        except Exception:
            year_val = 0
        if year_val < 2025:
            continue
        item_name = str(row[2]).strip() if row[2] else ''
        sku_raw   = str(row[3]).strip() if len(row) > 3 and row[3] else ''
        try:
            qty = int(float(row[4])) if row[4] else 0
        except Exception:
            qty = 0
        source = str(row[5]).strip() if row[5] else ''
        if not source or qty <= 0:
            continue

        # Resolve SKU: use what's in the sheet, fall back to normalizing the name
        sku = sku_raw.upper() if sku_raw else find_sku(item_name, {}).upper()
        if not sku:
            sku = normalize(item_name).upper()  # last resort key

        key = f"{year_val}|{source}"
        if key not in source_groups:
            s, e = parse_source_dates(source, year_val)
            source_groups[key] = {'start': s, 'end': e, 'skus': _dd(int), 'rev': _dd(float)}
        source_groups[key]['skus'][sku] += qty
        # Revenue from col G
        try:
            rev_str = str(row[6]).replace("$", "").replace(",", "").strip() if len(row) > 6 else "0"
            source_groups[key]['rev'][sku] += float(rev_str) if rev_str else 0.0
        except (ValueError, AttributeError):
            pass

    # ── Historical revenue baselines (pre-automation) ────────────────────────
    # Covers all revenue earned before nightly col G scraping began (May 20+).
    # The nightly scraper adds to these each night going forward.
    # Last updated: May 20, 2026
    BASELINE_YTD     = 85344.94   # Jan 1 – May 19, 2026
    BASELINE_MONTHLY =  4098.18   # May 1 – May 19, 2026
    BASELINE_WEEKLY  =  2372.68   # May 13 – May 19, 2026
    valid = [(k, g) for k, g in source_groups.items() if g['end']]
    if not valid:
        log.warning("No dated source groups found — skipping dashboard JSON.")
        return
    ref_date = max(g['end'] for _, g in valid)

    # Windows
    window_10_start = ref_date - timedelta(days=9)
    prev_start      = ref_date - timedelta(days=30)
    week_start      = ref_date - timedelta(days=6)   # last 7 days
    month_start     = ref_date.replace(day=1)         # current month
    ytd_start       = ref_date.replace(month=1, day=1) # year to date

    recent_10  = _dd(float)
    prev_20    = _dd(float)
    rev_10     = _dd(float)   # revenue last 10 days
    rev_week   = _dd(float)   # revenue last 7 days
    rev_month  = _dd(float)   # revenue current month
    rev_ytd    = _dd(float)   # revenue year to date
    rev_yesterday = _dd(float)   # revenue for the most recent day (ref_date)
    cat_recent = _dd(float)   # category label → qty last 10 days
    cat_prev   = _dd(float)   # category label → qty prior 20 days

    for _, g in valid:
        s, e = g['start'], g['end']
        span = max((e - s).days + 1, 1)

        def add_window(bucket_qty, bucket_rev, win_s, win_e):
            if e >= win_s and s <= win_e:
                ol_s = max(s, win_s)
                ol_e = min(e, win_e)
                ratio = ((ol_e - ol_s).days + 1) / span
                for sku, qty in g['skus'].items():
                    bucket_qty[sku] += qty * ratio
                for sku, rev in g['rev'].items():
                    bucket_rev[sku] += rev * ratio

        add_window(recent_10, rev_10,    window_10_start, ref_date)
        add_window(_dd(float), rev_week,  week_start,       ref_date)
        add_window(_dd(float), rev_month, month_start,      ref_date)
        add_window(_dd(float), rev_ytd,   ytd_start,        ref_date)
        add_window(_dd(float), rev_yesterday, ref_date, ref_date)

        # Prev 20 days for trend comparison
        if e >= prev_start and s < window_10_start:
            ol_s = max(s, prev_start)
            ol_e = min(e, window_10_start - timedelta(days=1))
            if ol_e >= ol_s:
                ratio = ((ol_e - ol_s).days + 1) / span
                for sku, qty in g['skus'].items():
                    prev_20[sku] += qty * ratio

        # Category aggregation (last 10 days vs prior 20 days)
        if e >= window_10_start and s <= ref_date:
            ol_s = max(s, window_10_start)
            ol_e = min(e, ref_date)
            ratio = ((ol_e - ol_s).days + 1) / span
            for sku, qty in g['skus'].items():
                cat = sku_to_category.get(sku.upper())
                if cat:
                    cat_recent[cat] += qty * ratio

        if e >= prev_start and s < window_10_start:
            ol_s = max(s, prev_start)
            ol_e = min(e, window_10_start - timedelta(days=1))
            if ol_e >= ol_s:
                ratio = ((ol_e - ol_s).days + 1) / span
                for sku, qty in g['skus'].items():
                    cat = sku_to_category.get(sku.upper())
                    if cat:
                        cat_prev[cat] += qty * ratio

    def daily(d, days):
        return {k: v / days for k, v in d.items()}

    rt10 = daily(recent_10, 10)
    rt20 = daily(prev_20,   20)

    def display_name(sku):
        """Return the clean product name for a SKU from Inventory Summary."""
        return sku_to_name.get(sku.upper(), sku)  # fall back to SKU itself if not found

    # Top 10 by recent 10-day qty
    top10 = sorted(recent_10.items(), key=lambda x: -x[1])[:10]

    # Trends
    all_skus = set(list(rt10.keys()) + list(rt20.keys()))
    trends = {}
    for sku in all_skus:
        rr = rt10.get(sku, 0)
        rp = rt20.get(sku, 0)
        qr = recent_10.get(sku, 0)
        qp = prev_20.get(sku, 0)
        if qr < 2 and qp < 2:
            continue
        if rp > 0.01:
            pct = (rr - rp) / rp * 100
        elif rr > 0:
            pct = 150
        else:
            pct = 0
        trends[sku] = {'pct': pct, 'qty_r': qr, 'qty_p': qp}

    hot  = sorted([(k, v) for k, v in trends.items() if v['pct'] >= 50  and v['qty_r'] >= 2],
                  key=lambda x: -x[1]['pct'])[:6]
    cold = sorted([(k, v) for k, v in trends.items() if v['pct'] <= -50 and v['qty_p'] >= 3],
                  key=lambda x: x[1]['pct'])[:6]

    period_label = (
        f"{window_10_start.strftime('%-m/%-d')} – "
        f"{ref_date.strftime('%-m/%-d, %Y')}"
    )

    data = {
        "updated":      ref_date.strftime("%-B %-d, %Y"),
        "period_label": period_label,
        "total_units":  round(sum(v for _, v in top10)),
        "revenue": {
            "yesterday":       round(sum(rev_yesterday.values()),                  2),
            "yesterday_label": ref_date.strftime("%-m/%-d"),
            "weekly":          round(sum(rev_week.values())  + BASELINE_WEEKLY,    2),
            "monthly":         round(sum(rev_month.values()) + BASELINE_MONTHLY,   2),
            "ytd":             round(sum(rev_ytd.values())   + BASELINE_YTD,       2),
        },
        "top10": [
            {"name": display_name(sku), "sku": sku, "qty": round(qty)}
            for sku, qty in top10
        ],
        "hot": [
            {
                "name":       display_name(sku),
                "sku":        sku,
                "qty_recent": round(v['qty_r']),
                "qty_prev":   round(v['qty_p']),
                "pct":        round(v['pct']),
            }
            for sku, v in hot
        ],
        "cold": [
            {
                "name":       display_name(sku),
                "sku":        sku,
                "qty_recent": round(v['qty_r']),
                "qty_prev":   round(v['qty_p']),
                "pct":        round(v['pct']),
            }
            for sku, v in cold
        ],
        "category_trends": _build_category_trends(cat_recent, cat_prev),
    }

    with open("data.json", "w") as f:
        json.dump(data, f, indent=2)



# ── Main ──────────────────────────────────────────────────────────────────────

def reconcile_unresolved_rows(sheets, sku_lookup, lookback_rows: int = 200) -> None:
    """
    Safety net against rows that bypassed this script entirely -- e.g. a sales
    report pasted straight into the sheet by hand, per the manual fallback
    described in the Instructions tab ("When we receive sales reports, paste
    the data into the Sales sheet"). Those rows carry Ricochet's raw internal
    SKU/product code instead of one of our Inventory Summary SKUs, and have
    no Revenue value.

    On every run, scan the last `lookback_rows` rows of Fog City Sales and
    re-resolve the SKU for any row where:
      - the SKU cell doesn't match any known Inventory Summary SKU, and
      - the Revenue cell is blank (a strong signal the row never went
        through resolve_sku()/merge_rows() in this script).

    This runs unconditionally, even on days where get_window_start() finds
    nothing new to pull, so a manually-pasted block can't silently sit
    unresolved indefinitely. (This is what happened to rows 12277-12303 on
    8/10/2026 -- the script correctly had "nothing to do" both nights after,
    since the date label already looked current, so the bad rows were never
    revisited. Added 2026-08-11.)

    Note: this only re-runs the EXISTING find_sku() logic (unchanged) against
    rows that clearly never went through it -- it deliberately does not touch
    rows that already have a value in Revenue, since those may already have
    been hand-corrected. It also cannot backfill Revenue itself; this script
    has no access to real sale prices for rows it didn't scrape itself.
    """
    result = sheets.values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"'{FOG_CITY_TAB}'!A:G",
    ).execute()
    rows = result.get("values", [])
    if len(rows) <= 1:
        return

    known_skus = {sku.strip().lower() for sku in sku_lookup.get("all", {}).values() if sku}
    start_idx = max(1, len(rows) - lookback_rows)  # skip header row 0

    # Unit-price history (name -> $/unit) from rows that DO have revenue, so
    # manually-pasted rows (blank Revenue) can be back-filled. Later rows win.
    # Added 2026-11-10: a pasted 11/9 block had raw Ricochet codes AND no
    # prices; this script only repaired SKUs, never revenue.
    unit_price_by_name = {}
    for row in rows[1:]:
        try:
            nm  = row[2].strip().lower()
            qty = float(row[4])
            rev = float(str(row[6]).replace("$", "").replace(",", ""))
        except (IndexError, ValueError, AttributeError):
            continue
        if nm and qty > 0 and rev > 0:
            unit_price_by_name[nm] = round(rev / qty, 2)

    fixes = []              # (sheet_row_1indexed, new_sku)
    rev_fixes = []          # (sheet_row_1indexed, revenue)
    still_unresolved = []   # (sheet_row_1indexed, item_name, raw_sku)

    for i in range(start_idx, len(rows)):
        row = rows[i]
        sheet_row = i + 1  # 1-indexed row number in the sheet
        item_name = row[2].strip() if len(row) > 2 and row[2] else ""
        raw_sku   = row[3].strip() if len(row) > 3 and row[3] else ""
        revenue   = row[6].strip() if len(row) > 6 and row[6] else ""

        if not item_name or not raw_sku:
            continue
        if revenue:
            continue   # has revenue -- was likely already hand-reviewed/fixed

        # Back-fill revenue (qty x last known unit price for this item name).
        try:
            qty = float(row[4])
        except (IndexError, ValueError):
            qty = 0
        unit = unit_price_by_name.get(item_name.lower())
        if unit is None and qty:
            # Unsized-price fallback for map prints: $20=8x10, $32=9x12, $38=11x14
            m = _SIZE_TOKEN_RE.search(item_name.lower())
            if m and "map print" in item_name.lower():
                unit = {"8x10": 20, "9x12": 32, "11x14": 38}.get(m.group(1))
        if unit is not None and qty:
            rev_fixes.append((sheet_row, round(unit * qty, 2)))

        if raw_sku.lower() in known_skus:
            continue   # already a real Inventory Summary SKU -- SKU is fine

        resolved = find_sku(normalize(item_name), sku_lookup)
        if resolved:
            fixes.append((sheet_row, resolved))
        else:
            still_unresolved.append((sheet_row, item_name, raw_sku))

    data = [
        {"range": f"'{FOG_CITY_TAB}'!D{r}", "values": [[sku]]}
        for r, sku in fixes
    ] + [
        {"range": f"'{FOG_CITY_TAB}'!G{r}", "values": [[rev]]}
        for r, rev in rev_fixes
    ]
    if data:
        sheets.values().batchUpdate(
            spreadsheetId=SPREADSHEET_ID,
            body={"valueInputOption": "USER_ENTERED", "data": data},
        ).execute()
        log.warning(
            f"Reconciliation: auto-corrected {len(fixes)} SKU(s) and back-filled "
            f"{len(rev_fixes)} revenue value(s) on rows that bypassed the normal "
            f"pipeline (likely a manual paste): SKU rows {[r for r, _ in fixes]}, "
            f"revenue rows {[r for r, _ in rev_fixes]}."
        )

    if still_unresolved:
        log.warning(
            f"Reconciliation: {len(still_unresolved)} row(s) still unresolved after "
            f"re-check -- needs manual review: {still_unresolved}"
        )


def main():
    log.info("=== Ricochet daily sync starting ===")
    log.info(f"Today (PDT): {TODAY}  |  Yesterday: {YESTERDAY}")

    # Connect to Sheets first — needed to determine the date window
    sheets = get_sheets_service()

    # Load SKU lookup from Inventory Summary tab
    sku_lookup = build_sku_lookup(sheets)

    # Learn from the last ~10 days of Fog City Sales as an extra fallback for
    # find_sku() — see build_recent_sales_sku_lookup() for why this can't
    # reintroduce a stale SKU.
    sku_lookup["recent"] = build_recent_sales_sku_lookup(sheets, sku_lookup)

    # Safety net: catch/fix any rows that bypassed this script (e.g. a manual
    # paste of a Ricochet export straight into the sheet) BEFORE deciding
    # whether there's "nothing to do" for today -- see reconcile_unresolved_rows().
    reconcile_unresolved_rows(sheets, sku_lookup)

    # Determine window: day after last upload → yesterday
    window_start = get_window_start(sheets)
    window_end   = YESTERDAY

    if window_start > window_end:
        log.info(
            f"Sheet is already up to date through {window_end} "
            f"(last upload ended {window_end}). Nothing to do."
        )
        build_dashboard_json(sheets)
        return

    date_range_label = (
        f"{window_start.month}/{window_start.day} - "
        f"{window_end.month}/{window_end.day} {SOURCE_LABEL}"
    )
    log.info(f"Date range: {window_start} → {window_end}  |  Label: '{date_range_label}'")

    # Scrape Ricochet and filter to window
    raw_records = scrape_ricochet()
    filtered    = filter_by_date(raw_records, window_start, window_end)

    if not filtered:
        log.warning(
            f"No Ricochet sales found between {window_start} and {window_end}. "
            "Nothing to write."
        )
        return

    # Merge duplicates into one row per product
    merged = merge_rows(filtered)

    # Write to sheet (replace existing block or append)
    first_row, last_row = find_existing_block(sheets, date_range_label)
    write_to_sheet(sheets, merged, date_range_label, first_row, last_row, sku_lookup)

    # Always regenerate dashboard JSON after updating the sheet
    build_dashboard_json(sheets)

    log.info("=== Done ===")


if __name__ == "__main__":
    main()
