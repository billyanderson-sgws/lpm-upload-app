"""
generate_lpm_upload.py

Reads the "Tracking Table" sheet from a Goal Builder .xlsm file and generates
LPM-format CSV files ready for upload to LiquidPerform.

Usage:
    python generate_lpm_upload.py <goal_builder.xlsm> [output_csv] [collection_report.xlsx]

One CSV is generated per tracker group. Trackers are grouped by:
    Goal Group + SPP Tier + Objective Type + Program Period (Start/End) + Unsold Period

State abbreviation is derived from the Goal Builder filename (e.g. "SD SPP..." -> "SD").
Collection IDs are looked up from the Collection ID List sheet in the collection report.
"""

import csv
import os
import re
import sys
from collections import defaultdict
from datetime import date, datetime

try:
    import openpyxl
except ImportError:
    print("ERROR: openpyxl is required.  Install with: pip install openpyxl", file=sys.stderr)
    sys.exit(1)

# ---------------------------------------------------------------------------
# Site-wide defaults
# ---------------------------------------------------------------------------
CONFIG = {
    "basis_flag":                     "TRUE",
    "score_by_td_linx_customer_code": "",
    "attainment_org_level":           "Salesperson",
    "recalculate_until_date":         "365",
    "exclude_from_os_sales_reports":  "FALSE",
    "salesforce_collection_ids":      "",
    "send_to_proof":                  "SendStartingInActive",
    "send_to_proof_date":             "",
    "distribution_level_path":        "Salesperson",
}

# Per-state override of recalculate_until_date (days to track credits),
# falling back to CONFIG["recalculate_until_date"] when the state isn't listed.
RECALCULATE_UNTIL_DATE_BY_STATE = {
    "NV": "7",
}


def recalculate_until_date_for_state(state):
    return RECALCULATE_UNTIL_DATE_BY_STATE.get(state, CONFIG["recalculate_until_date"])

# Tracking Table "Objective Type" (col 4) -> LPM goal_type
OBJECTIVE_TYPE_MAP = {
    "Volume (Cases)":   "VolumeCases",
    "New POD":          "DistributionNewPODs",
    "POD":              "DistributionPODs",
    "New ACS":          "DistributionNewACS",
    "ACS":              "DistributionACS",
    "Revenue":          "VolumeRevenue",
    "EComm":            "VolumeRevenue",
    "DREV":             "VolumeRevenueDREV",
    "GP":               "VolumeGP",
    "Volume Combos":    "VolumeCombos",
    "Volume Points":    "VolumePoints",
    "Reorder":          "DistributionReorder",
}

# Objective types that score off a different data source than plain Revenue
# even though they share goal_type VolumeRevenue -- kept in separate Trackers.
ECOMM_OBJECTIVE_TYPES = {"EComm"}

# Tracker type short labels used in output filenames
TRACKER_TYPE_LABELS = {
    "VolumeCases":          "Vol",
    "DistributionNewPODs":  "NPOD",
    "DistributionPODs":     "POD",
    "DistributionNewACS":   "NACS",
    "DistributionACS":      "ACS",
    "VolumeCombos":         "Combo",
    "VolumePoints":         "Pts",
    "DistributionReorder":  "Reorder",
}

DISTRIBUTION_TYPES = {
    "DistributionNewPODs", "DistributionPODs",
    "DistributionACS", "DistributionNewACS",
    "DistributionReorder",
}

# Valid (Anchor, Flex) count combos for a Goal Group (tracker) -- all 2:1,
# but only at these specific totals, not any 2:1 split. "Quota" goals don't
# follow the Anchor/Flex rules at all, and "MySales" goals are an optional
# extra on top of the combo (not every market has one) -- both are excluded
# by construction below, since only rows tiered exactly "Anchor"/"Flex" count.
ANCHOR_FLEX_ALLOWED = {(6, 3), (10, 5), (20, 10), (40, 20)}

VOLUME_TYPES = {
    "VolumeCases", "VolumeRevenue", "VolumeRevenueDREV",
    "VolumeGP", "VolumeCombos", "VolumePoints",
}

# Only NPOD and NACS support unsold periods
UNSOLD_TYPES = {"DistributionNewPODs", "DistributionNewACS"}
# Only NPOD and POD support POD attributes
POD_ATTR_TYPES = {"DistributionNewPODs", "DistributionPODs"}

# Tracking Table "Goal Distribution" (col 20) value that marks a fixed-per-salesperson goal
FIXED_GOAL_DISTRIBUTION = "Fixed Goal per Salesperson"
# ...and the value that marks a goal split evenly among reps. Both of these leave
# min_objective_target blank — the goal itself is carried in distribution_target.
EVEN_GOAL_DISTRIBUTION = "Even Goal (Unit Goal split evenly among reps)"
NO_MIN_FALLBACK_DISTRIBUTIONS = {FIXED_GOAL_DISTRIBUTION, EVEN_GOAL_DISTRIBUTION}

# Tracking Table "Measure" (col 10) -> LPM goal_uom
UOM_MAP = {
    "9L":      "NineLiter",
    "Cases":   "Cases",
    "Dec":     "Cases",
    "dcml":    "Cases",
    "QTY_DEC": "Cases",
    "STD":          "STD",
    "Standard Cs":  "STD",
    "STD_CASE":     "STD",
    "BATF":    "BATF",
    "Bottles":        "Bottles",
    "SUPP_CASE":      "SupplierRatio",
    "Supplier Ratio": "SupplierRatio",
    "Supp":           "SupplierRatio",
}

# SPP Tier (col 2) -> program_class
PROGRAM_CLASS_MAP = {
    "Anchor": "ProgramClass.Site.Sppa",
    "Flex":   "ProgramClass.Site.Sppf",
}


def normalize_spp_tier(raw):
    """
    Fix case/whitespace variants of Anchor/Flex (e.g. a state tab that
    overwrote the SPP Tier column with "ANCHOR"/"FLEX" in all caps) back to
    the canonical casing PROGRAM_CLASS_MAP expects. Without this, the tier
    silently fails to map, program_class comes out blank, and LPM imports
    the goal as a local Program Class instead of Anchor/Flex -- with no
    error anywhere in the pipeline.

    Returns (normalized_value, was_fixed). "Quota"/"MySales"/blank are left
    alone since they're legitimately unmapped (see ANCHOR_FLEX_ALLOWED).
    """
    s = raw.strip()
    for canonical in PROGRAM_CLASS_MAP:
        if s and s.upper() == canonical.upper() and s != canonical:
            return canonical, True
    return raw, False

# Objective types and measures to skip entirely
SKIP_OBJECTIVE_TYPES = {
    "SPP My Sales",
    "Proof Comm Invoice Freq",
    "Proof Com Activation",
    "Proof Comm Proposals",
    "SET Backbar",
    "SET Menu",
    "SET - Use Expanded Columns",
}
SKIP_MEASURES        = {"DigComRev"}

# LPM CSV column order (must match upload spec)
CSV_COLUMNS = [
    "goal_category", "goal_name", "tpm_nav_ref", "goal_type", "goal_description",
    "goal_start_date", "goal_end_date", "basis_flag", "score_by_td_linx_customer_code",
    "attainment_org_level", "goal_uom", "recalculate_until_date",
    "exclude_from_os_sales_reports", "salesforce_collection_ids", "program_class",
    "send_to_proof", "send_to_proof_date", "unsold_start_date", "unsold_end_date",
    "product_collection_id", "customer_collection_id", "distribution_target",
    "min_objective_target", "distribution_level_path", "pod_attribute", "achievement_min",
]

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def to_yyyymm(value):
    """Convert a cell value (datetime, int YYYYMM, or string) to a YYYYMM string."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y%m")
    s = str(value).strip()
    if not s:
        return ""
    if len(s) == 6 and s.isdigit():
        return s
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y%m")
        except ValueError:
            pass
    return s


def to_yyyymmdd(value):
    """Convert a cell value (datetime, int/str YYYYMMDD, or date string) to a YYYYMMDD string."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%Y%m%d")
    s = str(value).strip()
    if not s:
        return ""
    if len(s) == 8 and s.isdigit():
        return s
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    return s


def _yyyymm_subtract_months(yyyymm, months):
    """Return YYYYMM shifted back by the given number of whole months."""
    year  = int(yyyymm[:4])
    month = int(yyyymm[4:6])
    month -= months
    while month <= 0:
        month += 12
        year  -= 1
    return f"{year}{month:02d}"


MONTH_NAME_TO_NUM = {
    "january": 1, "february": 2, "march": 3, "april": 4, "may": 5, "june": 6,
    "july": 7, "august": 8, "september": 9, "october": 10, "november": 11, "december": 12,
}


def resolve_fytd_lookup_name(rec):
    """
    Which name to use for the FYTD fiscal lookup: Supplier column first; if
    that's blank AND Level of Detail == "Supplier", use the Selection column
    instead. This same resolved name is used against both the internal (live)
    and external fiscal lookups below.
    """
    supplier_name = safe_str(rec.get("supplier"))
    if supplier_name:
        return supplier_name
    if safe_str(rec.get("level_detail")) == "Supplier":
        return safe_str(rec.get("selection"))
    return ""


def resolve_fytd_start_month(rec, goal_start_yyyymm):
    """
    Resolve the FYTD fiscal-year-start month for a record:
      1. Resolve the lookup name per resolve_fytd_lookup_name() (Supplier, or
         Selection if Supplier is blank and Level of Detail == "Supplier").
      2. Check the workbook's own internal FISCAL sheet first (INTERNAL_FISCAL_LOOKUP)
         — it's refreshed independently of this script, so it's the more current
         source. It only has a month name, no year.
      3. If not found there, check the external FISCAL_LOOKUP (Supplier Fiscal
         Start Month.xlsx) — this file stores a full YYYYMM, used as-is.
      4. Default to January of the goal's start year (i.e. plain CYTD).
    """
    year = goal_start_yyyymm[:4]
    lookup_name = resolve_fytd_lookup_name(rec)

    if lookup_name:
        month_name = INTERNAL_FISCAL_LOOKUP.get(lookup_name.lower())
        if month_name:
            month_num = MONTH_NAME_TO_NUM.get(str(month_name).strip().lower())
            if month_num:
                return f"{year}{month_num:02d}"

        hit = FISCAL_LOOKUP.get(lookup_name.lower())
        if hit:
            return hit

    return f"{year}01"


def compute_unsold_dates(unsold_prd, goal_start_yyyymm, rec=None, goal_end_yyyymm=""):
    """
    Compute (unsold_start_yyyymm, unsold_end_yyyymm) from the unsold period value
    and the tracker's incentive start/end months.

    Rules:
      - R12: unsold_end = one month prior to tracking end; unsold_start = 12 months prior to that.
             e.g. July-July tracker (end=202707) -> unsold_end=202706, unsold_start=202507.
      - CYTD: January of the incentive start year through one month prior to start.
              Exception: a January start rolls back to the full prior calendar
              year (start=202701 -> 202601 to 202612).
      - FYTD: resolved via resolve_fytd_start_month()'s fallback chain (division
              tab's live Supplier Fiscal Start column -> Supplier -> Selection ->
              January), through one month prior to incentive start. If the
              fiscal start would land after that end (goal starts on/before the
              fiscal-year start month), roll back one year.
      - Numeric day value (e.g. "30", "90", "30 days"): assume 30 days = 1 month.
        unsold_end   = one month prior to incentive start.
        unsold_start = N months prior to incentive start.
        e.g. 30 days -> start=202607 -> 202606 to 202606
             90 days -> start=202607 -> 202604 to 202606
      - Anything else: return ("", "").
    """
    if not unsold_prd or not goal_start_yyyymm or len(goal_start_yyyymm) < 6:
        return "", ""

    prd = unsold_prd.strip()

    if prd.upper() == "R12":
        unsold_end = _yyyymm_subtract_months(goal_start_yyyymm, 1)
        unsold_start = _yyyymm_subtract_months(unsold_end, 11)
        return unsold_start, unsold_end

    unsold_end = _yyyymm_subtract_months(goal_start_yyyymm, 1)

    if prd.upper() == "CYTD":
        year = goal_start_yyyymm[:4]
        if goal_start_yyyymm[4:6] == "01":
            # January start: CYTD has no months before the start, so roll back to
            # the full prior calendar year (Jan 2027 start -> 202601 to 202612).
            prior = int(year) - 1
            return f"{prior}01", f"{prior}12"
        return f"{year}01", unsold_end

    if prd.upper() == "FYTD":
        fiscal_start = resolve_fytd_start_month(rec or {}, goal_start_yyyymm)
        if fiscal_start > unsold_end:
            # Goal starts on (or before) the fiscal-year start month, so there are
            # no months of the current fiscal year to look back on -- roll back to
            # the prior fiscal year (e.g. Jan 2027 start, Jan fiscal -> 202601-202612).
            fiscal_start = _yyyymm_subtract_months(fiscal_start, 12)
        return fiscal_start, unsold_end

    # Extract leading number — handles "30", "90 days", "90 Days", "30 day", etc.
    import re as _re
    m = _re.match(r"(\d+)", prd)
    if m:
        days = int(m.group(1))
        months = max(1, round(days / 30))
        unsold_start = _yyyymm_subtract_months(goal_start_yyyymm, months)
        return unsold_start, unsold_end

    return "", ""


def safe_str(val):
    if val is None:
        return ""
    return str(val).strip()


def min_goal_or_one(val):
    """Basis-period PTGs (% Inc/Dec, Unit Goal) must always carry a minimum goal so
    every salesperson in the segment gets a goal even with 0 basis sales. Blank,
    non-numeric, or <=0 -> "1" (Sarah Craig, 12/8/26)."""
    v = _numeric_str(val)
    try:
        return v if v and float(v) > 0 else "1"
    except ValueError:
        return "1"


def _numeric_str(val):
    """Return the numeric portion of a value. Extracts leading number from strings like '5 per SC'."""
    if val is None:
        return ""
    s = str(val).strip()
    if not s:
        return ""
    try:
        float(s)
        return s
    except ValueError:
        import re
        m = re.match(r"(-?\d+\.?\d*)", s)
        return m.group(1) if m else ""


VALID_DIST_GOAL_FROM = {
    "Org", "Corporate", "Region", "State", "Site",
    "Market", "Section", "Territory", "Team", "Salesperson",
}

VALID_POD_ATTRIBUTES = {
    "PhSubGroup", "VarietalSize", "Flavor", "PhSuperGroup", "PhGroup",
    "PodId", "PodName", "ProductId", "ProductSize", "SubgroupSize",
    "FlavorSize", "ItemDescVintageRoll", "Varietal",
}

POD_ATTRIBUTE_MAP = {
    "sub group":                              "PhSubGroup",
    "varietal size":                          "VarietalSize",
    "flavor":                                 "Flavor",
    "super group":                            "PhSuperGroup",
    "group":                                  "PhGroup",
    "supplier pod id":                        "PodId",
    "item":                                   "ProductId",
    "size":                                   "ProductSize",
    "sub group size":                         "SubgroupSize",
    "flavor size":                            "FlavorSize",
    "item roll size (vintage trim)/pim item": "ItemDescVintageRoll",
    "varietal":                               "Varietal",
}

def normalize_pod_attribute(val):
    s = safe_str(val)
    if not s or s == "-":
        return ""
    # Apply known aliases first
    mapped = POD_ATTRIBUTE_MAP.get(s.lower())
    if mapped:
        return mapped
    return s


def ptg_name_from_row(goal_name_col, ptg_name_col, selection_col, supplier_col):
    """
    PTG name precedence: "PTG Name(Brand/Product Info ONLY):" wins when present.
    Newer templates made Goal Name a formula concat (so it is no longer the
    clean PTG name); it is only a fallback now when PTG Name is blank (or the
    template has no PTG Name column). Selection and Supplier are last-resort
    fallbacks. Truncate to 256 chars (LPM limit).
    """
    for v in (ptg_name_col, goal_name_col, selection_col, supplier_col):
        s = safe_str(v)
        if s:
            return s[:256]
    return ""


def safe_filename(s):
    for ch in r'\/:*?"<>| ':
        s = s.replace(ch, "_")
    return s


# ---------------------------------------------------------------------------
# Collection ID lookup
# ---------------------------------------------------------------------------

def derive_state_from_filename(filepath):
    """Extract state abbreviation from the Goal Builder filename e.g. 'SD SPP...' -> 'SD'."""
    name = os.path.splitext(os.path.basename(filepath))[0]
    # First token before a space is the state abbreviation
    return name.split()[0].upper()


def derive_state_from_goal_group(goal_group):
    """
    Extract state abbreviation from a Tracking Table Goal Group value, e.g.
    'CI - SPP - NV - COMBO (NNV +SEAN DRESCHER)' -> 'NV'. More reliable than
    the filename in cases like '10 OCT 2026 - NV SPP Goal Template.xlsm',
    where the state isn't the first filename token.
    """
    # Also handles overlay groups: 'CI - SPP - OVERLAY - SC - SMWE' -> 'SC'.
    m = re.match(r"CI\s*-\s*SPP\s*-\s*(?:OVERLAY\s*-\s*)?([A-Za-z]{2})\s*-", goal_group or "", re.IGNORECASE)
    return m.group(1).upper() if m else ""


def extract_alpha_category(value):
    """Strip digits from a Category value to get its family, e.g. 'Wine 2' -> 'Wine'."""
    return re.sub(r"\d+", "", safe_str(value)).strip()


def _parse_collection_sheet_raw(file_source, state):
    """
    Parse the 'Collection ID List' sheet by reading the raw XML inside the xlsx zip.
    This avoids openpyxl's float conversion entirely, preserving all 16 digits of
    collection IDs.

    Returns {lowercase_name: id_string}
    """
    import zipfile
    import xml.etree.ElementTree as ET
    import io as _io

    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    # Accept a file path or bytes
    if isinstance(file_source, (bytes, bytearray)):
        zf = zipfile.ZipFile(_io.BytesIO(file_source))
    else:
        zf = zipfile.ZipFile(file_source)

    # Map sheet name -> actual file path via workbook.xml + workbook.xml.rels
    with zf.open("xl/workbook.xml") as f:
        wb_tree = ET.parse(f)

    # rId -> sheet name
    rid_to_name = {}
    REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for sheet in wb_tree.findall(f".//{{{NS}}}sheet"):
        rid = sheet.get(f"{{{REL_NS}}}id")
        rid_to_name[rid] = sheet.get("name")

    # rId -> actual file path from relationships file
    rid_to_path = {}
    rels_path = "xl/_rels/workbook.xml.rels"
    if rels_path in zf.namelist():
        with zf.open(rels_path) as f:
            rels_tree = ET.parse(f)
        RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
        for rel in rels_tree.findall(f"{{{RELS_NS}}}Relationship"):
            target = rel.get("Target")
            path = target.lstrip("/") if target.startswith("/") else "xl/" + target
            rid_to_path[rel.get("Id")] = path

    target_name = "Collection ID List"
    candidate = None
    for rid, name in rid_to_name.items():
        if name == target_name:
            candidate = rid_to_path.get(rid)
            break

    if not candidate or candidate not in zf.namelist():
        zf.close()
        return {}

    # Read shared strings table
    shared_strings = []
    if "xl/sharedStrings.xml" in zf.namelist():
        with zf.open("xl/sharedStrings.xml") as f:
            ss_tree = ET.parse(f)
        for si in ss_tree.findall(f"{{{NS}}}si"):
            parts = si.findall(f".//{{{NS}}}t")
            shared_strings.append("".join(p.text or "" for p in parts))

    def cell_value(c_elem):
        t = c_elem.get("t", "n")
        if t == "inlineStr":
            is_elem = c_elem.find(f"{{{NS}}}is")
            if is_elem is None:
                return ""
            parts = is_elem.findall(f".//{{{NS}}}t")
            return "".join(p.text or "" for p in parts)
        v_elem = c_elem.find(f"{{{NS}}}v")
        if v_elem is None or v_elem.text is None:
            return ""
        if t == "s":
            idx = int(v_elem.text)
            return shared_strings[idx] if idx < len(shared_strings) else ""
        return v_elem.text.strip()

    lookup = {}

    with zf.open(candidate) as f:
        ws_tree = ET.parse(f)

    rows = ws_tree.findall(f".//{{{NS}}}row")
    for row_elem in rows:
        r_num = int(row_elem.get("r", 0))
        if r_num < 2:
            continue
        cells = row_elem.findall(f"{{{NS}}}c")
        # Map column letter -> value
        col_vals = {}
        for c in cells:
            ref = c.get("r", "")
            col_letter = "".join(ch for ch in ref if ch.isalpha()).upper()
            col_vals[col_letter] = cell_value(c)

        row_state = col_vals.get("A", "").strip().upper()
        name      = col_vals.get("B", "").strip()
        coll_id   = col_vals.get("C", "").strip()

        if row_state != state.upper():
            continue
        if not name or not coll_id:
            continue
        if "(do not use)" in name.lower():
            continue

        # Strip trailing .0 if the ID came through as "4844571982686355.0"
        if coll_id.endswith(".0"):
            coll_id = coll_id[:-2]

        lookup[name.lower()] = coll_id

        # Overlay alias: SPP files call these 'CI - SPP - OVERLAY - SC - X' while
        # LPM names them 'CI - SC - SPP - Overlay - X'. Register both spellings.
        om = re.match(rf"CI\s*-\s*{re.escape(state)}\s*-\s*SPP\s*-\s*OVERLAY\s*-\s*(.+)$",
                      name, re.IGNORECASE)
        if om:
            lookup.setdefault(f"ci - spp - overlay - {state.lower()} - {om.group(1).strip().lower()}", coll_id)

    zf.close()
    return lookup


def load_collection_lookup(collection_path, state):
    """
    Build a dict mapping lowercase collection name -> collection ID for the given state.
    Reads raw XML from the xlsx zip to avoid openpyxl float64 precision loss.
    """
    if not collection_path or not os.path.isfile(collection_path):
        return {}
    return _parse_collection_sheet_raw(collection_path, state)
    return lookup


def load_fiscal_lookup(fiscal_path):
    """
    Build a dict mapping lowercase supplier name -> fiscal start YYYYMM.
    Reads 'Supplier Fiscal Start Month.xlsx' — header on row 3,
    data from row 4: col B = supplier number, col C = supplier name, col D = fiscal start YYYYMM.
    """
    if not fiscal_path or not os.path.isfile(fiscal_path):
        return {}
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(fiscal_path, data_only=True)
    ws = wb.active
    lookup = {}
    for row in ws.iter_rows(min_row=4, values_only=True):
        name  = str(row[2]).strip() if row[2] else ""   # col C
        start = str(row[3]).strip() if row[3] else ""   # col D
        if not name or not start or name == "None":
            continue
        # Normalize YYYYMM — may come back as float e.g. 202601.0
        if start.endswith(".0"):
            start = start[:-2]
        if len(start) == 6 and start.isdigit():
            lookup[name.lower()] = start
    return lookup


# ---------------------------------------------------------------------------
# Load Tracking Table
# ---------------------------------------------------------------------------

def _normalize_header(value):
    """Collapse a header cell to a plain lowercase string for matching,
    regardless of embedded newlines, trailing colons, or parenthetical notes."""
    if value is None:
        return ""
    s = re.sub(r"\s+", " ", str(value)).strip()
    if s.endswith(":"):
        s = s[:-1].strip()
    return s.lower()


# (field key, match predicate on the normalized header text). Templates have
# been seen with the Tracking Table columns in different orders and with an
# extra "Goal Name" column inserted -- never assume a fixed column position,
# always resolve columns by header text.
_TRACKING_TABLE_FIELD_MATCHERS = [
    ("goal_group",         lambda h: h == "goal group"),
    ("spp_tier",           lambda h: h == "spp tier"),
    ("goal_bucket",        lambda h: h.startswith("goal bucket")),
    ("obj_type",           lambda h: h == "objective type"),
    ("start",              lambda h: h == "program posting start"),
    ("end",                lambda h: h == "program posting end"),
    ("basis_start",        lambda h: h == "basis period start"),
    ("basis_end",          lambda h: h == "basis period end"),
    ("unsold_prd",         lambda h: h == "unsold prd"),
    ("measure",            lambda h: h == "measure"),
    ("mkt_seg",            lambda h: h == "market segment goal"),
    ("ptg_name",           lambda h: h.startswith("ptg name")),
    ("goal_name",          lambda h: h == "goal name"),
    ("level_detail",       lambda h: h == "level of detail"),
    ("supplier",           lambda h: h == "supplier"),
    ("selection",          lambda h: h.startswith("selection")),
    ("applicable_premise", lambda h: h == "applicable premise"),
    ("goal_distribution",  lambda h: h == "goal distribution"),
    ("qualifier",          lambda h: h == "qualifier"),
    ("min_goal_per_rep",   lambda h: h == "min goal per rep"),
    ("pod_attr",           lambda h: h == "pod attribute"),
    ("category",           lambda h: h == "category"),
]

# Every field above is required except these -- a sheet may legitimately lack
# a "Category" column, and will have either "PTG Name" or "Goal Name" (not
# necessarily both; some state templates use Goal Name in PTG Name's place).
_TRACKING_TABLE_OPTIONAL_FIELDS = {"category", "ptg_name", "goal_name"}


def resolve_tracking_table_columns(ws):
    """Map each known Tracking Table field to its column number by matching
    header text in row 1, instead of assuming a fixed column position."""
    col = {}
    for c in range(1, ws.max_column + 1):
        h = _normalize_header(ws.cell(1, c).value)
        if not h:
            continue
        for key, matcher in _TRACKING_TABLE_FIELD_MATCHERS:
            if key not in col and matcher(h):
                col[key] = c
                break

    required = [k for k, _ in _TRACKING_TABLE_FIELD_MATCHERS if k not in _TRACKING_TABLE_OPTIONAL_FIELDS]
    missing = [k for k in required if k not in col]
    if missing or ("ptg_name" not in col and "goal_name" not in col):
        headers_found = [_normalize_header(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
        if "ptg_name" not in col and "goal_name" not in col:
            missing = missing + ["ptg_name or goal_name"]
        raise ValueError(
            f"Could not find required Tracking Table column(s): {missing}\n"
            f"Headers found: {headers_found}"
        )
    return col


def load_tracking_table(wb_path):
    """
    Read the Tracking Table sheet and return (records, skipped_rows).
    Each record is a dict of parsed/mapped fields ready for CSV output.
    """
    # Load twice: formula values for text/dropdown cells (avoids stale cached values),
    # data_only for date cells which need calculated results
    wb_formula = openpyxl.load_workbook(wb_path, keep_vba=True, data_only=False)
    wb = openpyxl.load_workbook(wb_path, keep_vba=True, data_only=True)
    ws_formula = wb_formula["Tracking Table"]

    if "Tracking Table" not in wb.sheetnames:
        raise ValueError(
            f"No 'Tracking Table' sheet found in {wb_path}.\n"
            f"Available sheets: {wb.sheetnames}"
        )

    ws = wb["Tracking Table"]
    # Capture header row for the skipped-rows export
    header_row = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col = resolve_tracking_table_columns(ws)

    records = []
    skipped = []  # each entry: {"row_num", "reason", "raw_row"}
    invalid_pod_attrs = []  # each entry: {"row_num", "goal_group", "value"}
    fixed_spp_tiers = []  # each entry: {"row_num", "goal_group", "original", "fixed"}

    def make_skip(row_num, reason, raw, goal_group=""):
        return {"row_num": row_num, "reason": reason, "raw_row": raw, "goal_group": goal_group}

    for r in range(2, ws.max_row + 1):
        def cv(c):
            # Use formula workbook for text/dropdown columns to avoid stale cached values
            # Use data_only workbook for date columns, which need calculated results
            if c in (col["start"], col["end"], col["basis_start"], col["basis_end"]):
                return ws.cell(r, c).value
            v = ws_formula.cell(r, c).value
            # If formula workbook returns a formula string, fall back to cached value
            if isinstance(v, str) and v.startswith("="):
                return ws.cell(r, c).value
            return v

        goal_group  = safe_str(cv(col["goal_group"]))
        spp_tier_raw = safe_str(cv(col["spp_tier"]))
        spp_tier, _tier_was_fixed = normalize_spp_tier(spp_tier_raw)
        if _tier_was_fixed:
            fixed_spp_tiers.append({
                "row_num": r, "goal_group": goal_group,
                "original": spp_tier_raw, "fixed": spp_tier,
            })
        goal_bucket = safe_str(cv(col["goal_bucket"]))
        obj_type    = safe_str(cv(col["obj_type"])).rstrip(" -")
        start_raw        = cv(col["start"])
        end_raw          = cv(col["end"])
        basis_start_raw  = cv(col["basis_start"])
        basis_end_raw    = cv(col["basis_end"])
        unsold_prd  = safe_str(cv(col["unsold_prd"]))
        measure     = safe_str(cv(col["measure"]))
        mkt_seg     = cv(col["mkt_seg"])
        # Excel stores percentage goals as decimals (7.44% -> 0.0744) but reports
        # the format as General when styles are applied via named styles — openpyxl
        # can't detect it. Heuristic: if value is a non-integer between -1 and 1
        # (exclusive), treat it as a percentage and multiply by 100.
        if isinstance(mkt_seg, str) and mkt_seg.strip().upper() == "FLAT":
            mkt_seg = 0
        elif isinstance(mkt_seg, float) and -1 <= mkt_seg <= 1 and mkt_seg != 0:
            mkt_seg = round(mkt_seg * 100, 1 if mkt_seg < 0 else 2)
        elif isinstance(mkt_seg, (int, float)):
            mkt_seg = round(mkt_seg, 1 if mkt_seg < 0 else 2)
        goal_name_v = cv(col["goal_name"]) if "goal_name" in col else None
        ptg_name_v  = cv(col["ptg_name"]) if "ptg_name" in col else None
        level_detail = safe_str(cv(col["level_detail"]))
        supplier    = cv(col["supplier"])
        selection       = cv(col["selection"])
        applicable_premise = safe_str(cv(col["applicable_premise"])).upper()
        goal_distribution = safe_str(cv(col["goal_distribution"]))
        qualifier       = cv(col["qualifier"])        # -> achievement_min (numeric only)
        min_goal_per_rep = cv(col["min_goal_per_rep"]) # -> min_objective_target
        pod_attr        = cv(col["pod_attr"])
        category        = safe_str(cv(col["category"])) if "category" in col else ""

        raw_row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]

        # Skip completely blank rows (no logging)
        if not goal_group and goal_name_v is None and ptg_name_v is None and selection is None:
            continue

        # Skip Digital goals (no logging)
        if measure in SKIP_MEASURES:
            continue

        # Skip "Select:" bucket rows with no objective type (no logging)
        if goal_bucket == "Select:" and not obj_type:
            continue

        # Skip known objective types — log for prompt callout
        if obj_type in SKIP_OBJECTIVE_TYPES:
            skipped.append(make_skip(r, f"skipped objective type: {obj_type!r}", raw_row, goal_group))
            continue

        # Map objective type
        goal_type = OBJECTIVE_TYPE_MAP.get(obj_type)
        if not goal_type:
            skipped.append(make_skip(r, f"unknown objective type: {obj_type!r}", raw_row, goal_group))
            continue

        # Coerce goal_type based on unsold period:
        #   POD/ACS + non-None unsold  -> NPOD/NACS
        #   NPOD/NACS + "None" unsold  -> POD/ACS
        _unsold_present = unsold_prd and unsold_prd.strip().upper() != "NONE"
        _unsold_none    = unsold_prd and unsold_prd.strip().upper() == "NONE"
        if goal_type == "DistributionPODs" and _unsold_present:
            goal_type = "DistributionNewPODs"
        elif goal_type == "DistributionACS" and _unsold_present:
            goal_type = "DistributionNewACS"
        elif goal_type == "DistributionNewPODs" and _unsold_none:
            goal_type = "DistributionPODs"
        elif goal_type == "DistributionNewACS" and _unsold_none:
            goal_type = "DistributionACS"

        # Resolve PTG name — PTG Name (brand/product-only) wins, then Goal Name
        # (formula concat in newer templates), Selection, Supplier; fall back to
        # "Total <type>" if blank
        name = ptg_name_from_row(goal_name_v, ptg_name_v, selection, supplier)
        if not name and level_detail == "Total":
            name = f"Total {obj_type}"
        if not name:
            skipped.append(make_skip(r, "no PTG name, selection, or supplier", raw_row, goal_group))
            continue

        # Map UOM; revenue/GP types always blank; distribution types default to Cases
        if goal_type in {"VolumeRevenue", "VolumeRevenueDREV", "VolumeGP", "VolumeCombos", "VolumePoints"}:
            goal_uom = ""
        else:
            goal_uom = UOM_MAP.get(measure, "")
            if not goal_uom and goal_type in DISTRIBUTION_TYPES:
                goal_uom = "Cases"

        # Dates
        start_yyyymm       = to_yyyymm(start_raw)
        end_yyyymm         = to_yyyymm(end_raw)
        basis_start_yyyymm = to_yyyymm(basis_start_raw)
        basis_end_yyyymm   = to_yyyymm(basis_end_raw)

        # Validate POD attribute -- an invalid value doesn't disqualify the row;
        # flag it for review and leave pod_attribute blank on output instead.
        pod_attr_clean = normalize_pod_attribute(pod_attr)
        pod_attr_invalid = bool(pod_attr_clean and pod_attr_clean not in VALID_POD_ATTRIBUTES)
        if pod_attr_invalid:
            invalid_pod_attrs.append({
                "row_num": r, "goal_group": goal_group, "value": pod_attr_clean,
            })
            pod_attr_clean = ""

        records.append({
            "row_num":       r,
            "goal_group":    goal_group,
            "spp_tier":      spp_tier,
            "goal_type":     goal_type,
            "is_ecomm":      obj_type in ECOMM_OBJECTIVE_TYPES,
            "goal_uom":      goal_uom,
            "program_class": PROGRAM_CLASS_MAP.get(spp_tier, ""),
            "start_yyyymm":        start_yyyymm,
            "end_yyyymm":          end_yyyymm,
            "basis_start_yyyymm":  basis_start_yyyymm,
            "basis_end_yyyymm":    basis_end_yyyymm,
            "unsold_prd":          unsold_prd,
            "supplier":      safe_str(supplier),
            "ptg_name":      name,
            "mkt_seg_goal":       _numeric_str(mkt_seg),
            "pod_attribute":      pod_attr_clean,
            "min_goal_per_rep":   _numeric_str(min_goal_per_rep),
            "qualifier":          _numeric_str(qualifier),
            "goal_distribution":  goal_distribution,
            "level_detail":       level_detail,
            "selection":          safe_str(selection),
            "category":           category,
            "premise":            applicable_premise,
            "pod_attribute_invalid": pod_attr_invalid,
        })

    return records, skipped, header_row, invalid_pod_attrs, fixed_spp_tiers


# ---------------------------------------------------------------------------
# Group records
# ---------------------------------------------------------------------------

def group_key(rec):
    # Unsold period only applies to NPOD/NACS — don't let it split other trackers
    unsold = rec["unsold_prd"] if rec["goal_type"] in UNSOLD_TYPES else ""
    key = (
        rec["goal_group"],
        rec["spp_tier"],
        rec["goal_type"],
        rec["goal_uom"],
        rec["start_yyyymm"],
        rec["end_yyyymm"],
        rec["basis_start_yyyymm"],
        rec["basis_end_yyyymm"],
        unsold,
    )
    # NV only: on top of the normal grouping above, also split/merge by the
    # Category column's alpha family (Wine/Beer/Spirits, digits stripped) so
    # e.g. "Wine 2" and "Wine 4" land in the same Tracker but "Wine 2" and
    # "Spirits 2" don't, even when everything else about the row matches.
    if CURRENT_STATE == "NV":
        key = key + (extract_alpha_category(rec.get("category", "")),)
    # EComm maps to the same LPM goal_type as Revenue (VolumeRevenue), but a
    # Tracker has a single scoring data source that every PTG under it must
    # share, so EComm and plain Revenue rows can never sit in the same Tracker.
    # Appended last so key[:9] unpacking in build_tracker_row is unaffected.
    return key + (rec.get("is_ecomm", False),)


def group_records(records):
    groups = defaultdict(list)
    order  = []
    for rec in records:
        key = group_key(rec)
        if key not in groups:
            order.append(key)
        groups[key].append(rec)
    return order, groups


# ---------------------------------------------------------------------------
# Build CSV rows
# ---------------------------------------------------------------------------

COLLECTION_LOOKUP        = {}  # populated in main() after loading the collection file
FISCAL_LOOKUP            = {}  # supplier name (lowercase) -> fiscal start YYYYMM (external file)
INTERNAL_FISCAL_LOOKUP   = {}  # supplier name (lowercase) -> fiscal month name (workbook's own FISCAL sheet)
CURRENT_STATE     = ""  # set alongside COLLECTION_LOOKUP; used to strip the CI prefix for display


def load_internal_fiscal_lookup(wb_data_only):
    """
    Read the workbook's own "FISCAL" sheet (col A = supplier name, col B =
    fiscal month name, e.g. "January") into {supplier name lowercase -> month
    name}. This is the "live" source the per-division tabs' (currently broken)
    Supplier Fiscal Start formula also draws from — refreshed independently of
    this script, so it's checked before the external Supplier Fiscal Start
    Month.xlsx file.
    """
    lookup = {}
    if "FISCAL" not in wb_data_only.sheetnames:
        return lookup
    ws = wb_data_only["FISCAL"]
    for row in ws.iter_rows(min_row=2, values_only=True):
        name = safe_str(row[0]) if len(row) > 0 else ""
        month = safe_str(row[1]) if len(row) > 1 else ""
        if name and month:
            lookup[name.lower()] = month
    return lookup

# Same three prefix conventions auto_match() in app_lpm_upload.py checks for.
_CI_PREFIX_TEMPLATES = [
    "CI - {state} SPP - ",
    "CI - {state} - SPP - ",
    "CI - SPP - {state} - ",
]


def strip_ci_prefix(goal_group, state):
    """
    Strip a 'CI - ... SPP - ...' prefix from a goal group name for display,
    e.g. 'CI - SPP - MN - ALD On Premise' -> 'ALD On Premise'. Goal Builders
    that already store just the short label (e.g. 'Combo') are returned
    unchanged, since no prefix matches. Only affects the output goal_name —
    the raw goal_group is still used for collection lookup and grouping.
    """
    if not goal_group or not state:
        return goal_group
    lower = goal_group.lower()
    for template in _CI_PREFIX_TEMPLATES:
        prefix = template.format(state=state.upper())
        if lower.startswith(prefix.lower()):
            return goal_group[len(prefix):]
    return goal_group


def build_tracker_row(key, recs):
    # key has an extra trailing element (category family) for NV — ignore it here.
    goal_group, spp_tier, goal_type, goal_uom_key, start, end, basis_start, basis_end, unsold_prd = key[:9]

    # UOM: use most common value across the group's records
    uom_counts = defaultdict(int)
    for r in recs:
        if r["goal_uom"]:
            uom_counts[r["goal_uom"]] += 1
    goal_uom = max(uom_counts, key=uom_counts.get) if uom_counts else ""

    program_class = recs[0]["program_class"]

    # Unsold dates — NPOD and NACS only
    unsold_start, unsold_end = "", ""
    if unsold_prd and goal_type in UNSOLD_TYPES:
        unsold_start, unsold_end = compute_unsold_dates(unsold_prd, start, recs[0], end)

    return {
        "goal_category":                  "Tracker",
        "goal_name":                      strip_ci_prefix(goal_group, CURRENT_STATE),
        "tpm_nav_ref":                    "",
        "goal_type":                      goal_type,
        "goal_description":               "",
        "goal_start_date":                start,
        "goal_end_date":                  end,
        "basis_flag":                     CONFIG["basis_flag"],
        "score_by_td_linx_customer_code": CONFIG["score_by_td_linx_customer_code"],
        "attainment_org_level":           CONFIG["attainment_org_level"],
        "goal_uom":                       goal_uom,
        "recalculate_until_date":         recalculate_until_date_for_state(CURRENT_STATE),
        "exclude_from_os_sales_reports":  CONFIG["exclude_from_os_sales_reports"],
        "salesforce_collection_ids":      COLLECTION_LOOKUP.get(goal_group.lower(), CONFIG["salesforce_collection_ids"]),
        "program_class":                  program_class,
        "send_to_proof":                  CONFIG["send_to_proof"],
        "send_to_proof_date":             to_yyyymmdd(CONFIG["send_to_proof_date"]),
        "unsold_start_date":              unsold_start,
        "unsold_end_date":                unsold_end,
        "product_collection_id":          "",
        "customer_collection_id":         "",
        "distribution_target":            "",
        "min_objective_target":           "",
        "distribution_level_path":        "",
        "pod_attribute":                  "",
        "achievement_min":                "",
    }


def build_ptg_row(rec):
    is_dist   = rec["goal_type"] in POD_ATTR_TYPES
    is_volume = rec["goal_type"] in VOLUME_TYPES
    is_fixed_or_even = rec["goal_distribution"] in NO_MIN_FALLBACK_DISTRIBUTIONS
    distribution_target = rec["mkt_seg_goal"]
    if rec["goal_distribution"] == FIXED_GOAL_DISTRIBUTION and not distribution_target:
        # A Fixed goal with no Market Segment Goal entered has no goal at all
        # otherwise -- Min Goal per Rep IS each rep's fixed target in that case.
        distribution_target = rec["min_goal_per_rep"]
    min_objective_target = "" if is_fixed_or_even else min_goal_or_one(rec["min_goal_per_rep"])
    return {
        "goal_category":                  "PTG",
        "goal_name":                      rec["ptg_name"],
        "tpm_nav_ref":                    "",
        "goal_type":                      "",
        "goal_description":               "",
        "goal_start_date":                "",
        "goal_end_date":                  "",
        "basis_flag":                     "",
        "score_by_td_linx_customer_code": "",
        "attainment_org_level":           "",
        "goal_uom":                       "",
        "recalculate_until_date":         "",
        "exclude_from_os_sales_reports":  "",
        "salesforce_collection_ids":      "",
        "program_class":                  "",
        "send_to_proof":                  "",
        "send_to_proof_date":             "",
        "unsold_start_date":              "",
        "unsold_end_date":                "",
        "product_collection_id":          "",
        "customer_collection_id":         "",
        "distribution_target":            distribution_target,
        "min_objective_target":           min_objective_target,
        "distribution_level_path":        CONFIG["distribution_level_path"],
        "pod_attribute":                  "" if rec["pod_attribute_invalid"] else ((rec["pod_attribute"] or "ProductId") if is_dist else ""),
        "achievement_min":                "" if is_volume else rec["qualifier"],
    }


# ---------------------------------------------------------------------------
# Write output
# ---------------------------------------------------------------------------

def find_duplicate_ptg_names(order, groups):
    """
    Every source row always becomes its own PTG row — rows are never merged
    here. But LPM itself keys a PTG by its goal_name within a Tracker, so two
    distinct rows sharing the exact same PTG name under the same Tracker can
    collide/overwrite each other on import even though this script emits them
    as separate lines. Flag those so they get caught before upload.

    Returns a list of {"tracker": goal_name, "ptg_name": ..., "row_nums": [...]}.
    """
    dupes = []
    for key in order:
        recs = groups[key]
        by_name = defaultdict(list)
        for r in recs:
            by_name[r["ptg_name"]].append(r["row_num"])
        tracker_name = key[0]
        for name, row_nums in by_name.items():
            if len(row_nums) > 1:
                dupes.append({"tracker": tracker_name, "ptg_name": name, "row_nums": row_nums})
    return dupes


def find_anchor_flex_issues(records):
    """
    Tally Anchor/Flex goals per Goal Group and flag any whose (Anchor, Flex)
    counts don't match one of ANCHOR_FLEX_ALLOWED. Quota goals don't follow
    the Anchor/Flex rules at all, and MySales goals are an optional extra on
    top of the combo -- both are excluded by only tallying rows whose
    spp_tier is exactly "Anchor" or "Flex".

    Returns a list of {"goal_group": ..., "anchor": n, "flex": n}.
    """
    tier_counts = {}
    for rec in records:
        if rec["spp_tier"] in ("Anchor", "Flex"):
            counts = tier_counts.setdefault(rec["goal_group"] or "(no Goal Group)", {"Anchor": 0, "Flex": 0})
            counts[rec["spp_tier"]] += 1

    issues = []
    for goal_group, counts in tier_counts.items():
        anchor_n, flex_n = counts["Anchor"], counts["Flex"]
        if anchor_n + flex_n == 0:
            continue
        if (anchor_n, flex_n) not in ANCHOR_FLEX_ALLOWED:
            issues.append({"goal_group": goal_group, "anchor": anchor_n, "flex": flex_n})
    return issues


def generate_output(order, groups, output_path):
    total_trackers = 0
    total_ptgs = 0

    with open(output_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS, quoting=csv.QUOTE_ALL)
        writer.writeheader()

        for key in order:
            recs = groups[key]
            tracker_row = build_tracker_row(key, recs)
            ptg_rows    = [build_ptg_row(r) for r in recs]
            writer.writerow(tracker_row)
            for ptg in ptg_rows:
                writer.writerow(ptg)
            total_trackers += 1
            total_ptgs += len(ptg_rows)

    return total_trackers, total_ptgs


# ---------------------------------------------------------------------------
# Summary
# ---------------------------------------------------------------------------

def write_skipped_csv(skipped_path, skipped, header_row):
    """Write skipped rows to a CSV with an extra 'skip_reason' column."""
    with open(skipped_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f, quoting=csv.QUOTE_ALL)
        writer.writerow(["skip_reason"] + header_row)
        for entry in skipped:
            writer.writerow([entry["reason"]] + entry["raw_row"])


def print_summary(output_path, skipped_path, total_trackers, total_ptgs, skipped,
                   duplicate_names=None, anchor_flex_issues=None, invalid_pod_attrs=None,
                   fixed_spp_tiers=None):
    print()
    print("=" * 65)
    print("LPM Upload Generation Summary")
    print("=" * 65)
    print(f"Output file : {output_path}")
    print(f"Trackers    : {total_trackers}")
    print(f"PTGs        : {total_ptgs}")
    if skipped:
        print(f"\n*** {len(skipped)} row(s) were skipped and need review ***")
        print(f"Skipped rows saved to: {skipped_path}")
        print()
        print(f"  {'Row':<5}  {'Goal Group':<20}  Reason")
        print(f"  {'-'*5}  {'-'*20}  {'-'*40}")
        for entry in skipped:
            print(f"  {entry['row_num']:<5}  {entry['goal_group'] or '':<20}  {entry['reason']}")
    else:
        print("\nAll rows processed successfully — no skipped rows.")
    if duplicate_names:
        print(f"\n*** {len(duplicate_names)} PTG name(s) repeat within the same Tracker — LPM may treat them as one on import ***")
        for d in duplicate_names:
            print(f"  Tracker '{d['tracker']}' | PTG '{d['ptg_name']}' | source rows: {d['row_nums']}")
    if anchor_flex_issues:
        allowed_str = " / ".join(f"{a} Anchor / {f} Flex" for a, f in sorted(ANCHOR_FLEX_ALLOWED))
        print(f"\n*** {len(anchor_flex_issues)} Goal Group(s) have an Anchor/Flex combo that doesn't match any allowed split ({allowed_str}) ***")
        for issue in anchor_flex_issues:
            print(f"  '{issue['goal_group']}': {issue['anchor']} Anchor / {issue['flex']} Flex")
    if invalid_pod_attrs:
        print(f"\n*** {len(invalid_pod_attrs)} row(s) have an invalid POD attribute — kept in the CSV but left blank, needs review ***")
        for entry in invalid_pod_attrs:
            print(f"  Row {entry['row_num']}  '{entry['goal_group']}'  POD attribute: {entry['value']!r}")
    if fixed_spp_tiers:
        print(f"\n*** {len(fixed_spp_tiers)} row(s) had a miscased SPP Tier — auto-corrected, but fix the source template ***")
        for entry in fixed_spp_tiers:
            print(f"  Row {entry['row_num']}  '{entry['goal_group']}'  {entry['original']!r} -> {entry['fixed']!r}")
    print("=" * 65)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    if len(sys.argv) < 2:
        print(
            "Usage: python generate_lpm_upload.py <goal_builder.xlsm> [output.csv] [collection_report.xlsx]",
            file=sys.stderr,
        )
        sys.exit(1)

    input_path = sys.argv[1]
    if not os.path.isfile(input_path):
        print(f"ERROR: File not found: {input_path}", file=sys.stderr)
        sys.exit(1)

    # Output path: explicit arg, or same folder as input with .csv extension
    if len(sys.argv) >= 3:
        output_path = sys.argv[2]
    else:
        base = os.path.splitext(os.path.abspath(input_path))[0]
        output_path = base + "_lpm_upload.csv"

    # Optional collection report
    collection_path = sys.argv[3] if len(sys.argv) >= 4 else None

    # Auto-detect collection report in same folder if not provided
    if not collection_path:
        folder = os.path.dirname(os.path.abspath(input_path))
        import glob as _glob
        candidates = _glob.glob(os.path.join(folder, "*Collection*Report*.xlsx"))
        if candidates:
            collection_path = candidates[0]

    base = os.path.splitext(output_path)[0]
    skipped_path = base + "_skipped.csv"

    # Load fiscal start month lookup
    global FISCAL_LOOKUP
    fiscal_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Supplier Fiscal Start Month.xlsx")
    if not os.path.isfile(fiscal_path):
        # Fall back to same folder as input file
        fiscal_path = os.path.join(os.path.dirname(os.path.abspath(input_path)), "Supplier Fiscal Start Month.xlsx")
    if os.path.isfile(fiscal_path):
        FISCAL_LOOKUP = load_fiscal_lookup(fiscal_path)
        print(f"Fiscal lookup loaded: {len(FISCAL_LOOKUP)} suppliers  ({os.path.basename(fiscal_path)})")
    else:
        print("Fiscal lookup not found — FYTD unsold periods will fall back to CYTD.")

    # Peek the workbook once for: (a) state (more reliable from the sheet's own
    # "CI - SPP - XX - ..." Goal Group text than from the filename, which isn't
    # always "XX ..." — e.g. "10 OCT 2026 - NV SPP Goal Template.xlsm" starts
    # with a number, not "NV"), and (b) the internal FISCAL sheet.
    global INTERNAL_FISCAL_LOOKUP
    wb_for_fiscal = openpyxl.load_workbook(input_path, keep_vba=True, data_only=True)
    INTERNAL_FISCAL_LOOKUP = load_internal_fiscal_lookup(wb_for_fiscal)

    state_from_sheet = ""
    if "Tracking Table" in wb_for_fiscal.sheetnames:
        tt = wb_for_fiscal["Tracking Table"]
        for r in range(2, tt.max_row + 1):
            gg = tt.cell(r, 1).value
            if gg:
                state_from_sheet = derive_state_from_goal_group(str(gg))
                if state_from_sheet:
                    break
    wb_for_fiscal.close()

    # Load collection ID lookup
    global COLLECTION_LOOKUP, CURRENT_STATE
    state = state_from_sheet or derive_state_from_filename(input_path)
    CURRENT_STATE = state
    if collection_path and os.path.isfile(collection_path):
        COLLECTION_LOOKUP = load_collection_lookup(collection_path, state)
        print(f"State: {state}  |  Collection IDs loaded: {len(COLLECTION_LOOKUP)}  ({os.path.basename(collection_path)})")
        for name, cid in sorted(COLLECTION_LOOKUP.items()):
            print(f"  {name} -> {cid}")
    else:
        print(f"State: {state}  |  No collection report found — salesforce_collection_ids will be blank.")

    print(f"Internal FISCAL sheet entries: {len(INTERNAL_FISCAL_LOOKUP)}")

    print(f"Reading: {input_path}")
    records, skipped, header_row, invalid_pod_attrs, fixed_spp_tiers = load_tracking_table(input_path)

    if not records:
        print("ERROR: No valid records found in Tracking Table after filtering.", file=sys.stderr)
        sys.exit(1)

    order, groups = group_records(records)
    total_trackers, total_ptgs = generate_output(order, groups, output_path)
    duplicate_names = find_duplicate_ptg_names(order, groups)
    anchor_flex_issues = find_anchor_flex_issues(records)

    if skipped:
        write_skipped_csv(skipped_path, skipped, header_row)

    print_summary(output_path, skipped_path, total_trackers, total_ptgs, skipped,
                  duplicate_names, anchor_flex_issues, invalid_pod_attrs, fixed_spp_tiers)


if __name__ == "__main__":
    main()
