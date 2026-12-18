#!/usr/bin/env python3
"""Convert a takeoff into the Four Corners commercial quote template.

Reads Heelcut exports, PlanSwift / On-Screen Takeoff style exports, door and window
schedules (one row per opening), and any Excel/CSV item list with Description / SKU /
Qty / UOM style headers. Writes three files:

  <Job> - Quote.xlsx          the commercial quote template with Line Detail and Job Info filled
  <Job> - lines.csv           the normalized lines; edit them and rebuild with --lines
  <Job> - import report.md    what was read, what was skipped, and what needs a human

Examples:
  python3 templates/takeoff_to_quote.py "TwinOaksTakeoff.xlsx" --gc "South East Walls"
  python3 templates/takeoff_to_quote.py takeoff.xlsx --sheets INTERIOR EXTERIOR --area "Building 1"
  python3 templates/takeoff_to_quote.py --lines "Twin Oaks - lines.csv" --set tax=0.06

Costs are left blank unless the takeoff has a cost column or you pass --price-book.
Nothing here is customer-ready until an estimator has priced and reviewed Line Detail.
"""
import argparse
import csv
import datetime as dt
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import build_quote_template as bqt  # noqa: E402

SECTIONS = bqt.SECTIONS
UOMS = bqt.UOMS


def sec(code):
    """Full section label from its 6-digit code, e.g. '08 71 00' -> '08 71 00 Door Hardware'."""
    for s in SECTIONS:
        if s.startswith(code):
            return s
    raise KeyError(code)


# ------------------------------------------------------------------ header roles
# Each header cell is normalized (lowercase, single spaces) and matched in this order.
ROLE_PATTERNS = [
    ("qty_waste", r"(qty|quantity) ?(w/|with|incl\.?|including|\+) ?waste|order qty|total (lf|qty|quantity)( ?/ ?pcs?)?|qty w/waste"),
    ("waste", r"waste( ?%| factor| pct)?"),
    ("labor_cost", r"labor( unit)?( cost)?( ?/ ?(unit|ea))?|install(ation)?( unit)?( cost)?"),
    ("mat_cost", r"(mat(erial)?\.? )?(unit )?cost( ?/ ?(unit|ea))?|our cost|net cost|dealer net|mat(erial)? unit cost"),
    ("uom", r"uom|u/?m|unit of measure|units?|(quantity ?1|qty ?1) ?uom|measurement unit"),
    ("qty", r"qty|quantity|count|qty ?/ ?(bldg|building|unit)|qty each|takeoff qty|net qty|quantity ?1|qty ?1|measurement"
            r"|(qty|quantity) ?\((no waste|net|pcs?|lf|ea|sf|each)\)"),
    ("mark", r"mark|tag|door( ?(#|no\.?|number|mark|tag))?|window( ?(#|no\.?|mark|tag))?|opening( ?(#|no\.?))?|co ?#|type mark"),
    ("size", r"size|call size|nominal size|unit size"),
    ("width", r"(leaf |door |opening |unit )?(w|width)( ?\((in|ft|inches)\))?"),
    ("height", r"(slab |door |opening |unit )?(h|height)( ?\((in|ft|inches)\))?"),
    ("hw", r"hw ?set|hardware( set| group)?|hdw( set)?"),
    ("sku", r"sku.*|item ?(code|#|no\.?|number)|part ?(#|no\.?|number)|product (code|#)|code|stock ?(#|code|no\.?)"),
    ("desc", r"(item |product |material )?description.*|desc|item|item name|name|material|condition( name)?|takeoff item|subject"),
    ("notes", r"notes?.*|remarks?|comments?"),
    ("verify", r"verify.*|open questions?.*|flags?"),
    ("sheets", r"sheets?|page( label)?|drawing|dwg|plan sheet|ref(erence)?"),
    ("area", r"area|bid area|building|bldg|location|phase|level|floor|zone|space"),
    ("csi", r"csi( section| code| division)?|spec section|division|section"),
    ("group", r"bid group|group|base ?/ ?alt|alt(ernate)?|option"),
]
ROLE_RX = [(r, re.compile(f"(?:{p})$")) for r, p in ROLE_PATTERNS]

# door/window schedule columns that describe the product (used to group openings)
SPEC_KINDS = [
    ("type", r"type( \(take-?off\))?|sched(\.|ule)? ?type|door type|window type"),
    ("config", r"config.*|configuration|operation|unit type"),
    ("product", r"door product|product|basis of design|door style|style|series|model|manufacturer|mfr|vendor|species|core"),
    ("thk", r"thk|thick(ness)?|door thickness"),
    ("jamb", r"jamb(?! ?lf)( width| size)?( \(if not std\))?"),
    ("rating", r"(fire )?rating|(fire )?label"),
    ("glass", r"(sched )?glass.*|glazing|grid.*|lites?|tempered"),
    ("prehung", r"prehung.*|slab.*"),
    ("hinge", r"hinge (color|finish)"),
    ("swing", r"swing.*"),
    ("finish", r"finish|color"),
    ("pricekey", r"price key|pricing key"),
]
SPEC_RX = [(k, re.compile(f"(?:{p})$")) for k, p in SPEC_KINDS]
SPEC_ORDER = [k for k, _ in SPEC_KINDS]

SKIP_SHEET_RX = re.compile(
    r"summary|^inputs?$|checklist|rfi|clarification|how ?to|instruction|job ?info|job ?specs?|review|"
    r"drawings?|^lists?$|quote|pricing|legend|^notes?$|cover|dashboard|settings|lookup|price ?list|catalog", re.I)

UOM_MAP = {
    "LF": ["LF", "L.F.", "LIN FT", "LIN. FT.", "LIN.FT.", "LINEAL FEET", "LINEAR FEET", "LINEAL FT", "FT", "FEET", "LFT", "LN FT"],
    "EA": ["EA", "EACH", "E.A.", "UNIT", "UNITS", "CT", "COUNT"],
    "PC": ["PC", "PCS", "PIECE", "PIECES", "PCE"],
    "SF": ["SF", "S.F.", "SQ FT", "SQ. FT.", "SQFT", "SQUARE FEET", "FT2"],
    "SHT": ["SHT", "SHEET", "SHEETS", "SH", "SHTS"],
    "SET": ["SET", "SETS"],
    "PR": ["PR", "PAIR", "PAIRS"],
    "LS": ["LS", "LUMP SUM", "LOT"],
    "BOX": ["BOX", "BX", "BOXES", "CTN", "CARTON"],
    "RL": ["RL", "ROLL", "ROLLS"],
    "BDL": ["BDL", "BUNDLE", "BUNDLES", "BND"],
    "HR": ["HR", "HRS", "HOUR", "HOURS"],
    "DAY": ["DAY", "DAYS"],
    "MO": ["MO", "MONTH", "MONTHS"],
}
UOM_LOOKUP = {alias: k for k, v in UOM_MAP.items() for alias in v}
WHOLE_UOMS = {"EA", "PC", "SHT", "SET", "PR", "BOX", "RL", "BDL"}

FLAG_RX = re.compile(r"CONFIRM|VERIFY|\bTBD\b|TBV|ALLOWANCE|ASSUM|PROVISIONAL|BUDGET|ESTIMATED|NO STRUCTURAL|BY GC|BY OWNER|"
                     r"BY OTHERS|OWNER[- ]PROVIDED|NOT SPECIFIED|UNRESOLVED|\?|⚑", re.I)

# ------------------------------------------------------------------ CSI classification
# Ordered rules: the first match wins. Section headers in the takeoff are checked before
# the line description, so "DOOR TRIM" under a DOORS sheet still lands in trim.
R = lambda p: re.compile(p)  # noqa: E731
RX_BLINDS = R(r"\bBLINDS?\b|WINDOW SHADE|ROLLER SHADE|WINDOW TREATMENT")
RX_MIRROR = R(r"MIRROR")
RX_PARTITION = R(r"TOILET PARTITION|TOILET COMPARTMENT|URINAL SCREEN|PHENOLIC PARTITION|HDPE PARTITION|TOILET STALL")
RX_BATH = R(r"GRAB BAR|TOILET (PAPER|TISSUE)|TISSUE HOLDER|PAPER HOLDER|TOWEL (BAR|RING|HOOK)|ROBE HOOK|BATH ACC|SOAP DISP|"
            r"SHOWER ROD|SHOWER CURTAIN|MEDICINE CAB|NAPKIN|HAND DRYER|SEAT COVER")
RX_FIREEXT = R(r"EXTINGUISHER|\bFEC\b|FIRE EXT")
RX_POSTAL = R(r"MAILBOX|MAIL BOX|POSTAL|MAIL KIOSK|\bCBU\b|PARCEL LOCKER")
RX_WIRE = R(r"WIRE SHEL|VENTILATED SHEL|CLOSET ?MAID|WIRE CLOSET")
RX_TEMP = R(r"STORAGE CONTAINER|CONEX|TEMP(ORARY)? STORAGE|STORAGE TRAILER")
RX_HOIST = R(r"HOIST|\bCRANE\b|FORKLIFT|TELEHANDLER|\bLULL\b|STOCKING")
RX_HM = R(r"HOLLOW METAL|\bHM\b|H\.M\.|KD FRAME|KNOCK[- ]?DOWN|WELDED FRAME|STEEL FRAME|METAL FRAME")
RX_EWP = R(r"LVL|\bPSL|\bLSL|GLULAM|GLU-?LAM|\bGL\d|I-?JOIST|\bTJI|\bBCI\b|OPEN[- ]?WEB|\b\d*OWT|TRUSS|RIM ?BOARD|\b\d*RIM\b|ENGINEERED")
RX_WINDOW = R(r"\bWINDOWS?\b(?!.*(TRIM|CASING|STOOL|SILL|APRON|JAMB|BLIND|SHADE|TREATMENT|HEAD|EXT))|\bDH\b|DOUBLE[- ]?HUNG|"
              r"SINGLE[- ]?HUNG|CASEMENT|\bAWNING\b|PICTURE WINDOW|TRANSOM|MULLED UNIT|\bGLIDER\b")
RX_DOOR = R(r"\bDOORS?\b(?!\s*(HARDWARE|HDW|HW|STOPS?|SWEEPS?|VIEWER|GUARD|CLOSERS?|PULLS?|KNOBS?|LEVERS?|BUMPERS?|HOLDERS?|"
            r"TRIM|CASINGS?|CSG|JAMBS?|HEADER|HEAD|SILL|SHOE|BOTTOM|SEAL|WEATHER))|PRE-?HUNG|\bSLABS?\b|BI-?FOLDS?|\bBYPASS\b|"
            r"BARN DOOR|SLIDER|SLIDING DOOR|FRENCH DOOR|PATIO DOOR|(?<![\d/.\-])[1-6][0-9](68|70|76|78|80|86|90|96)(?![\dA-Z/'\"])")
RX_DOOR_EXT = R(r"EXTERIOR|\bEXT\b|ENTRY DOOR|FIBERGLASS|IMPACT|SLIDER|SLIDING|PATIO|STORM DOOR")
RX_PREHUNG = R(r"PRE-?HUNG")
RX_HARDWARE = R(r"\bHW\b|HARDWARE|\bHDW\b|LEVER|KNOB|DEADBOLT|LOCKSET|ENTRY SET|PRIVACY|PASSAGE|DUMMY|CLOSERS?\b|EXIT DEVICE|"
                r"PANIC|DOOR ?STOPS?|WALL ?STOP|FLOOR ?STOP|HINGE ?STOP|FLUSH ?BOLT|KICK ?PLATE|PULL SET|POCKET (DOOR )?(PULL|LOCK|FRAME)|"
                r"FRAME KIT|CYLINDER|SILENCER|COORDINATOR|ASTRAGAL|BALL CATCH|ROLLER CATCH|ACCESS CONTROL|INTERCOM|\bHINGES?\b|"
                r"THRESHOLD|WEATHER ?STRIP|DOOR SWEEP|DOOR ?VIEWER|KEYPAD|SMART ?LOCK|PUSH ?PLATE|PULL ?PLATE|PROTECTION PLATE|"
                r"ARMOR PLATE|HOLD ?OPEN|OVERHEAD STOP|KEYING|\bCORES?\b")
RX_STAIR = R(r"STAIR|\bTREADS?\b|\bRISERS?\b|NEWEL|BALUSTER|SPINDLE|HANDRAIL|RAIL BOLT|\bLANDING\b|SKIRT|BALUSTRADE|VOLUTE|"
             r"GOOSENECK|FASTEN KIT")
RX_SIDING = R(r"SIDING|SHIPLAP|\bLAP\b|HARDIE ?PLANK|ARTISAN|BOARD ?(AND|&) ?BATTEN|\bB&B\b|SHAKE|HARDIE ?PANEL|SOFFIT|"
              r"STARTER|JOINT FLASH|HOUSE ?WRAP|\bWRB\b|CLADDING|Z[- ]?FLASH|SMARTSIDE")
RX_EXT_TRIM = R(r"FASCIA|FRIEZE|CORNER ?BOARD|\bCORNERS?\b|\bRAKE|WATER ?TABLE|HARDIE ?TRIM|\bHCT\b|\d+HCT|\bPVC\b|AZEK|BORAL|"
                r"VERSATEX|ROYAL ?TRIM|EXTERIOR TRIM|EXT TRIM|PORCH|(?<!BACK )(?<!BACK-)\bBAND\b|BEAM (WRAP|SIDE|SOFFIT)|POST WRAP|COLUMN WRAP|"
                r"SHUTTER|GABLE VENT|DENTIL|EXTERIOR")
RX_INT_TRIM = R(r"\bTRIM\b|CASING|\bCSG\b|\bBASE\b|BASEBOARD|BASE ?CAP|CROWN|\bSHOE\b|SHOE ?MO|QTR ROUND|QUARTER ROUND|\bQR\b|"
                r"STOOL|APRON|\bJAMBS?\b|CHAIR ?RAIL|WAINSCOT|PANEL MO|MOULD|MOLDING|\bCOVE\b|BULLNOSE|\bSILL\b|MULL|"
                r"\bCASED\b|\bCO\b|SHELF|SHELV|CLOSET|\bROD\b|MANTEL|BEAD ?BOARD|V-?GROOVE|(?<![/\d])1 ?X ?\d{1,2}\b|\b\d{1,2}P\b|"
                r"POPLAR|PRIMED|\bFJ\b|\bMDF\b|BACK[ -]?BAND|CORNICE|BRICK ?MOU?LD|\d{3,4} ?(BC|CM|QR|CA|BM|CRBM|WS|CR|BN|BB|SM|COVE)\b|(WINDOW|DOOR) HEAD\b|PICTURE RAIL|BATTEN|EXTENSION|COLUMN|PILASTER|LEDGER")
RX_MILLWORK = R(r"MILLWORK|CUSTOM|PANELING|PANELLING|BUILT-?IN|CABINET|COUNTER ?TOP|VANITY|BOOKCASE|WALL PANEL|RADIUS|"
                r"PROSCENIUM|STAGE")
RX_ROUGH = R(r"\bSTUDS?\b|\d+STUD|\bPLATES?\b|\bPT\b|TREATED|SYP|\bSPF\b|\bDF\b|(?<![/\d])[2-8] ?X ?\d{1,2}\b|SHEATHING|\bOSB\b|"
             r"CDX|PLYWOOD|\bZIP\b|SUBFLOOR|ADVANTECH|JOISTS?\b|RAFTERS?|SLEEPERS?|BLOCKING|SILL ?(SEAL|GASKET|PLATE)|SILLSEAL|"
             r"ANCHOR|SIMPSON|HANGER|STRAPS?\b|ADHESIVE|GLUE|VAPOR BARRIER|TYVEK|FRAMING|LUMBER|\bT&G\b|NAILS?\b|SCREWS?\b|FASTENER")

DOMAIN_DEFAULT = {"framing": "06 10 00", "ewp": "06 17 00", "exterior": "06 20 13", "interior": "06 20 00"}


def sheet_domain(sheet):
    s = (sheet or "").upper()
    if re.search(r"FRAM|ROUGH|LUMBER|STRUCTURAL", s):
        return "framing"
    if re.search(r"\bEWP\b|ENGINEERED|TRUSS|\bLVL\b", s):
        return "ewp"
    if re.search(r"EXT", s):
        return "exterior"
    if re.search(r"INT|TRIM|MILLWORK|FINISH", s):
        return "interior"
    return None


def _door_section(text, domain):
    if domain == "exterior" or RX_DOOR_EXT.search(text):
        return sec("08 17 13")
    if re.search(r"\bSLABS?\b", text) and not RX_PREHUNG.search(text):
        return sec("08 14 00")
    return sec("08 17 43")


def _match(text, domain):
    """First rule that matches `text` (uppercase) for a sheet domain, or None."""
    if not text:
        return None
    if domain == "ewp":
        return sec("06 17 00")
    if domain == "framing":
        if RX_EWP.search(text):
            return sec("06 17 00")
        return None  # everything else on a framing sheet is rough carpentry (domain default)
    rules = [
        (RX_BLINDS, "12 21 00"), (RX_MIRROR, "08 83 00"), (RX_PARTITION, "10 21 13"), (RX_BATH, "10 28 00"),
        (RX_FIREEXT, "10 44 00"), (RX_POSTAL, "10 55 00"), (RX_WIRE, "10 56 23"), (RX_TEMP, "01 52 00"),
        (RX_HOIST, "01 54 16"), (RX_HM, "08 11 00"), (RX_EWP, "06 17 00"), (RX_WINDOW, "08 50 00"),
        (RX_DOOR, "door"), (RX_HARDWARE, "08 71 00"),
    ]
    if domain != "exterior":
        rules.append((RX_STAIR, "06 43 00"))
    if domain != "interior":
        rules.append((RX_SIDING, "07 46 00"))
    rules += [(RX_EXT_TRIM, "06 20 13"), (RX_INT_TRIM, "06 20 13" if domain == "exterior" else "06 20 00"),
              (RX_MILLWORK, "06 40 00"), (RX_ROUGH, "06 10 00")]
    for rx, code in rules:
        if rx.search(text):
            return _door_section(text, domain) if code == "door" else sec(code)
    return None


UNIT_SECTIONS = ("08 11", "08 14", "08 17", "08 50")


def classify(desc="", sku="", header="", sheet=""):
    """Return (csi_section or '', basis) for a takeoff line.

    The section header wins, except when it names a door/window section and the line itself
    is trim, hardware or another material (casing listed under a DOORS header is trim)."""
    domain = sheet_domain(sheet)
    h_hit = _match((header or "").upper(), domain)
    d_hit = _match(f"{sku} {desc}".upper(), domain)
    if h_hit and d_hit and h_hit.startswith(UNIT_SECTIONS) and not d_hit.startswith(UNIT_SECTIONS):
        return d_hit, "description"
    if h_hit:
        return h_hit, "section header"
    if d_hit:
        return d_hit, "description"
    hit = _match((sheet or "").upper(), domain)
    if hit:
        return hit, "sheet name"
    if domain:
        return sec(DOMAIN_DEFAULT[domain]), f"{domain} sheet default"
    return "", "no match"


def csi_from_value(v):
    """Explicit CSI value from a takeoff column -> full section label (or the raw text if custom)."""
    s = str(v or "").strip()
    m = re.match(r"^(\d{2})\s*(\d{2})\s*(\d{2})\b", s)
    if not m:
        return ""
    code = f"{m.group(1)} {m.group(2)} {m.group(3)}"
    for full in SECTIONS:
        if full.startswith(code):
            return full
    return s if len(s) > 8 else f"{code} Custom Section"


# ------------------------------------------------------------------ small helpers
def norm_header(v):
    return re.sub(r"\s+", " ", str(v or "")).strip().lower().rstrip(":")


def header_role(h):
    for role, rx in ROLE_RX:
        if rx.match(h):
            return role
    return None


def spec_kind(h):
    for kind, rx in SPEC_RX:
        if rx.match(h):
            return kind
    return None


def is_num(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return not (isinstance(v, float) and math.isnan(v))
    if isinstance(v, str):
        return bool(re.fullmatch(r"\s*-?\$?[\d,]*\.?\d+\s*", v)) and any(ch.isdigit() for ch in v)
    return False


def to_num(v):
    if isinstance(v, (int, float)):
        return float(v)
    return float(str(v).replace(",", "").replace("$", "").strip())


def text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%m/%d/%Y")
    return re.sub(r"[ \t]+", " ", str(v)).strip()


def norm_uom(v):
    s = text(v).upper().strip(". ")
    if not s:
        return ""
    return UOM_LOOKUP.get(s, UOM_LOOKUP.get(s.replace(".", ""), s))


def uom_from_header(h):
    m = re.search(r"\((lf|ea|sf|pcs?|each|sht|set|pr)\)", h)
    return norm_uom(m.group(1)) if m else ""


def map_group(v):
    s = text(v).lower()
    if not s or s in ("base", "base bid", "b"):
        return "Base"
    m = re.match(r"alt(ernate)?\.?\s*#?\s*(\d)", s)
    if m and 1 <= int(m.group(2)) <= 5:
        return f"Alt {m.group(2)}"
    if s.startswith("opt"):
        return "Optional"
    if re.search(r"excl|by others|\bnic\b|n\.i\.c", s):
        return "Excluded"
    return "Base"


def fmt_ftin(v):
    """Inches -> 3'-0" style."""
    v = round(float(v) * 4) / 4
    ft = int(v // 12)
    inch = v - 12 * ft
    return f"{ft}'-{inch:g}\""


def fmt_dim(v, header=""):
    """A width/height from a schedule: inches if the header says so or the value is over 20, else decimal feet."""
    if not is_num(v):
        return text(v)
    n = to_num(v)
    h = header or ""
    if re.search(r"\(in|inch", h) or (n > 20 and not re.search(r"\(ft|feet", h)):
        return fmt_ftin(n)
    return fmt_ftin(n * 12)


def split_remark(v):
    """Heelcut puts internal remarks in parentheses after two spaces: 'BASE - 1F  (CONFIRM ...)'.

    Takes the raw cell value (spacing intact) and returns (main text, remark), both cleaned."""
    s = str(v or "").strip()
    m = re.match(r"^(.*?)\s{2,}\((.*)\)\s*$", s, re.S)
    if m:
        return text(m.group(1)), text(m.group(2))
    return text(s), ""


def is_total_row(cells):
    for v in cells[:3]:
        t = text(v).upper()
        if t:
            return bool(re.match(r"^(GRAND )?(SUB)?TOTALS?\b", t))
    return False


def clean_cells(row):
    return [None if (isinstance(c, str) and not c.strip()) else c for c in row]


# ------------------------------------------------------------------ reading files
def convert_with_soffice(path):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit(f"{path}: .xls files need converting to .xlsx first (open in Excel and Save As .xlsx).")
    out = tempfile.mkdtemp(prefix="takeoff_xls_")
    subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", out, path],
                   check=True, capture_output=True, timeout=120)
    conv = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    if not os.path.exists(conv):
        raise SystemExit(f"{path}: could not convert .xls to .xlsx")
    return conv


def read_tables(path):
    """Yield (sheet_name, rows, info) for each sheet/table in an xlsx/xlsm/csv file."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".csv", ".tsv", ".txt"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
            except csv.Error:
                dialect = csv.excel_tab if ext == ".tsv" else csv.excel
            rows = [clean_cells(r) for r in csv.reader(f, dialect)]
        yield os.path.splitext(os.path.basename(path))[0], rows, {"hidden": False, "uncached": 0}
        return
    if ext == ".xls":
        path = convert_with_soffice(path)
        ext = ".xlsx"
    if ext not in (".xlsx", ".xlsm"):
        raise SystemExit(f"{path}: unsupported file type {ext}. Use .xlsx, .xlsm, .xls or .csv. "
                         "For a PDF takeoff, build the lines CSV by hand (see README) and use --lines.")
    import warnings
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb_v = openpyxl.load_workbook(path, data_only=True, read_only=False)
        wb_f = openpyxl.load_workbook(path, data_only=False, read_only=False)
    for ws in wb_v.worksheets:
        wf = wb_f[ws.title]
        rows, uncached = [], 0
        for r_v, r_f in zip(ws.iter_rows(values_only=True), wf.iter_rows(values_only=True)):
            # formulas with no saved result only matter on rows that otherwise hold data
            if any(v is not None and v != "" for v in r_v):
                for a, b in zip(r_v, r_f):
                    if a is None and isinstance(b, str) and b.startswith("="):
                        uncached += 1
            rows.append(clean_cells(list(r_v)))
        yield ws.title, rows, {"hidden": ws.sheet_state != "visible", "uncached": uncached}


# ------------------------------------------------------------------ header detection
def detect_header(row):
    """Return (mode, colmap, specmap) if `row` is a usable header row, else None.

    mode is 'list' (item list) or 'opening' (door/window schedule, one row per opening)."""
    cells = [(i, norm_header(v)) for i, v in enumerate(row) if v is not None]
    if len(cells) < 2 or any(is_num(row[i]) for i, _ in cells):
        return None
    colmap, specmap = {}, {}
    for i, h in cells:
        role = header_role(h)
        if role == "qty" and "qty" in colmap and "qty2" not in colmap:
            colmap["qty2"] = i  # e.g. Quantity (EA) | Quantity (LF)
        elif role and role not in colmap:
            colmap[role] = i
        kind = spec_kind(h)
        if kind and (role is None or role in ("desc", "mark")) and i != colmap.get("mark"):
            if kind in ("product", "glass") or kind not in {k for k, _ in specmap.values()}:
                specmap[i] = (kind, h)
    has_qty = "qty" in colmap or "qty_waste" in colmap
    has_size = "size" in colmap or ("width" in colmap and "height" in colmap)
    if "mark" in colmap and has_size and "sku" not in colmap:
        return "opening", colmap, specmap
    if has_qty and ("desc" in colmap or "sku" in colmap or "notes" in colmap):
        return "list", colmap, specmap
    if has_qty:
        # 'DOOR HARDWARES | Quantity': the first column's title is a category, not a column name
        q_i = min(colmap[k] for k in ("qty", "qty_waste") if k in colmap)
        lead = [i for i, h in cells if i < q_i and header_role(h) is None]
        if lead and lead[0] == cells[0][0]:
            colmap["desc"] = lead[0]
            return "list", colmap, specmap
    return None


def header_like(row):
    """A row of 2+ text cells that look like column titles (used to end a table)."""
    cells = [v for v in row if v is not None]
    if len(cells) < 2 or any(is_num(v) for v in cells):
        return False
    return sum(1 for v in cells if header_role(norm_header(v)) or spec_kind(norm_header(v))) >= 2


# ------------------------------------------------------------------ sheet parsers
def new_line(**kw):
    base = dict(group="Base", csi="", area="", mark="", desc="", qty=None, uom="", mat_cost=None, labor_cost=None,
                mat_margin=None, labor_margin=None, cust_note="", int_note="", flags=[], source="", sku="", basis="")
    base.update(kw)
    return base


def cell(row, colmap, role):
    i = colmap.get(role)
    return row[i] if i is not None and i < len(row) else None


def parse_list_row(row, r_idx, colmap, hdr_uoms, ctx, sheet, stats):
    q_raw = cell(row, colmap, "qty_waste")
    q_note = ""
    hdr_uom = hdr_uoms.get("qty_waste") or hdr_uoms.get("qty", "")
    if not is_num(q_raw):
        q_raw = cell(row, colmap, "qty")
        hdr_uom = hdr_uoms.get("qty", "")
        if not is_num(q_raw) and is_num(cell(row, colmap, "qty2")):
            q_raw, hdr_uom = cell(row, colmap, "qty2"), hdr_uoms.get("qty2", "")
        w = cell(row, colmap, "waste")
        if is_num(q_raw) and is_num(w) and to_num(w) > 0:
            wv = to_num(w)
            wv = wv / 100 if wv > 1 else wv
            q_note = f"net {text(q_raw)} + {wv:.0%} waste"
            q_raw = math.ceil(to_num(q_raw) * (1 + wv) - 1e-9)
    elif is_num(cell(row, colmap, "qty")) and to_num(cell(row, colmap, "qty")) != to_num(q_raw):
        w = cell(row, colmap, "waste")
        wtxt = f" + {to_num(w) if to_num(w) > 1 else to_num(w) * 100:g}% waste" if is_num(w) else " + waste"
        q_note = f"net {text(cell(row, colmap, 'qty'))}{wtxt}"
    desc_raw = text(cell(row, colmap, "desc"))
    notes_raw = text(cell(row, colmap, "notes"))
    sku = text(cell(row, colmap, "sku"))
    if not is_num(q_raw):
        if desc_raw or sku or notes_raw:
            stats["no_qty"].append(f"{sheet} r{r_idx}: {(sku + ' ' + (desc_raw or notes_raw)).strip()[:70]}")
        return None
    qty = to_num(q_raw)
    if qty == 0:
        stats["zero_qty"].append(f"{sheet} r{r_idx}: {(sku + ' ' + (desc_raw or notes_raw)).strip()[:70]}")
        return None
    if not (desc_raw or sku or notes_raw):
        stats["no_desc"].append(f"{sheet} r{r_idx}: {qty:g}")
        return None
    int_bits, flags = [], []
    if desc_raw:
        desc_main, remark = split_remark(cell(row, colmap, "desc"))
        if notes_raw:
            int_bits.append(notes_raw)
    else:
        desc_main, remark = split_remark(cell(row, colmap, "notes"))
    if remark:
        int_bits.insert(0, remark)
    if sku and desc_main and sku.upper() not in desc_main.upper():
        desc = f"{sku} - {desc_main}"
    else:
        desc = desc_main or sku
    uom_raw = cell(row, colmap, "uom")
    uom = norm_uom(uom_raw) or hdr_uom
    if not uom:
        flags.append("no UOM")
    elif uom not in UOMS:
        flags.append(f"UOM '{uom}' is not on the template list")
    if q_note:
        int_bits.append(q_note)
    ver = text(cell(row, colmap, "verify"))
    if ver:
        int_bits.append(ver)
    for t in (remark, notes_raw if desc_raw else "", ver, desc_main):
        if t and FLAG_RX.search(t):
            flags.append("check note: " + FLAG_RX.search(t).group(0).strip())
            break
    ref = text(cell(row, colmap, "sheets"))
    csi_explicit = csi_from_value(cell(row, colmap, "csi"))
    if csi_explicit:
        csi, basis = csi_explicit, "CSI column"
    else:
        csi, basis = classify(desc_main, sku, ctx, sheet)
    if not csi:
        flags.append("no CSI match")
    mat = cell(row, colmap, "mat_cost")
    lab = cell(row, colmap, "labor_cost")
    return new_line(
        group=map_group(cell(row, colmap, "group")), csi=csi, area=text(cell(row, colmap, "area")),
        mark=text(cell(row, colmap, "mark")), desc=desc, qty=round(qty, 4), uom=uom,
        mat_cost=to_num(mat) if is_num(mat) else None, labor_cost=to_num(lab) if is_num(lab) else None,
        int_note="; ".join(b for b in int_bits if b) + (f" [Ref {ref}]" if ref else ""),
        flags=flags, source=f"{sheet} r{r_idx}", sku=sku, basis=basis, section=ctx)


def parse_opening_rows(rows, start, colmap, specmap, ctx, sheet, stats):
    """Door/window schedule: one row per opening -> one quote line per distinct product."""
    groups = OrderedDict()
    hw = OrderedDict()
    numeric_cols = Counter()
    used = set(colmap.values()) | set(specmap)
    r = start
    while r < len(rows):
        row = rows[r]
        if header_like(row) or not any(v is not None for v in row):
            if header_like(row):
                break
            r += 1
            continue
        if is_total_row(row):
            break  # schedule total row ends the table
        nonempty = [v for v in row if v is not None]
        if len(nonempty) == 1 and isinstance(nonempty[0], str):
            break  # a new section title ends this schedule
        mark = text(cell(row, colmap, "mark"))
        size = text(cell(row, colmap, "size"))
        if not size:
            w, h = cell(row, colmap, "width"), cell(row, colmap, "height")
            hdr = rows[stats["_hdr_row"]]
            ws_ = fmt_dim(w, norm_header(hdr[colmap["width"]])) if "width" in colmap else ""
            hs_ = fmt_dim(h, norm_header(hdr[colmap["height"]])) if "height" in colmap else ""
            size = f"{ws_} x {hs_}" if ws_ and hs_ else (ws_ or hs_)
        specs = []
        for i in sorted(specmap, key=lambda i: (SPEC_ORDER.index(specmap[i][0]), i)):
            kind, h = specmap[i]
            v = text(row[i]) if i < len(row) else ""
            specs.append((kind, h, v))
        if not size and not any(v for _, _, v in specs):
            r += 1
            continue
        q = cell(row, colmap, "qty")
        qty = to_num(q) if is_num(q) else 1.0
        if qty == 0:
            r += 1
            continue
        key = (size, tuple(v for _, _, v in specs))
        g = groups.setdefault(key, {"qty": 0.0, "marks": [], "specs": specs, "size": size, "notes": [], "rows": [], "cost": set()})
        g["qty"] += qty
        if mark:
            g["marks"].append(mark if qty == 1 else f"{mark} ({qty:g})")
        g["rows"].append(r + 1)
        for role in ("notes", "verify"):
            t = text(cell(row, colmap, role))
            if t and t not in g["notes"]:
                g["notes"].append(t)
        c = cell(row, colmap, "mat_cost")
        if is_num(c):
            g["cost"].add(to_num(c))
        hwv = text(cell(row, colmap, "hw"))
        if hwv:
            hg = hw.setdefault(hwv, {"qty": 0.0, "marks": []})
            hg["qty"] += qty
            if mark:
                hg["marks"].append(mark)
        for i, v in enumerate(row):
            if i not in used and is_num(v):
                numeric_cols[i] += to_num(v)
        r += 1

    lines = []
    hdr_row = rows[stats["_hdr_row"]]
    for (size, _), g in groups.items():
        mark_type, parts = "", []
        for kind, h, v in g["specs"]:
            if not v or v in ("—", "-", "–", "None", "N/A", "n/a"):
                continue
            if kind == "type":
                if re.search(r"\d", v) or len(v) <= 2:
                    mark_type = v if len(v) > 2 else f"Type {v}"
                    continue
                kind = "config"
            if kind == "pricekey":
                continue
            if kind == "thk":
                parts.append(v if re.search(r"thk|thick|mfr", v, re.I) else f"{v} thick")
            elif kind == "jamb":
                parts.append(v if "jamb" in v.lower() else f"{v} jamb")
            elif kind == "rating":
                parts.append(v if re.search(r"rat|min|hr", v, re.I) is None else f"{v} rated")
            elif kind == "glass":
                label = re.sub(r"^sched(ule)?\.? ", "", h.split("(")[0].strip()).title()
                if v.upper() in ("YES", "Y", "X"):
                    parts.append(label)
                elif v.upper() not in ("NO", "N"):
                    parts.append(f"{label}: {v}")
            elif kind == "hinge":
                parts.append(f"{v} hinges")
            elif kind == "swing":
                parts.append(f"swing {v}")
            else:
                parts.append(v)
        place = f"{ctx} {sheet}".upper()
        if not parts:
            noun = ("Cased Opening" if re.search(r"\bCASED\b", place) else
                    "Window" if "WINDOW" in place and "DOOR" not in place else "Door")
            desc = f"{noun} {size}"
        else:
            desc = " - ".join([size] + parts) if size else " - ".join(parts)
            if re.search(r"\bCASED\b", place) and not re.search(r"CASED|\bCO\b", desc.upper()):
                desc = f"Cased Opening {desc}"
        marks = g["marks"]
        cust = ("Openings: " + ", ".join(marks)) if marks else ""
        blob = f"{ctx} {sheet} {desc}".upper()
        if re.search(r"\bCASED\b|CASED OP", blob):
            csi = sec("06 20 00")
        elif re.search(r"WINDOW", f"{ctx} {sheet}".upper()) or RX_WINDOW.search(desc.upper()):
            csi = sec("08 50 00")
        elif RX_HM.search(blob):
            csi = sec("08 11 00")
        elif RX_DOOR_EXT.search(f"{ctx} {sheet}".upper()):
            csi = sec("08 17 13")
        else:
            csi = sec("08 17 43")
        flags = []
        note_txt = "; ".join(g["notes"])
        if any(FLAG_RX.search(t) for t in g["notes"]) or re.search(r"\bTBD\b", desc):
            flags.append("check note: open questions on schedule")
        cost = g["cost"].pop() if len(g["cost"]) == 1 else None
        lines.append(new_line(csi=csi, mark=mark_type, desc=desc, qty=g["qty"], uom="EA", cust_note=cust,
                              int_note=note_txt[:400], flags=flags, mat_cost=cost,
                              source=f"{sheet} rows {g['rows'][0]}-{g['rows'][-1]}" if len(g["rows"]) > 1 else f"{sheet} r{g['rows'][0]}",
                              basis="door/window schedule", section=ctx))
    for hwv, hg in hw.items():
        lines.append(new_line(group="", csi=sec("08 71 00"), mark=hwv, desc=f"Hardware Set {hwv}", qty=hg["qty"], uom="SET",
                              cust_note=("Openings: " + ", ".join(hg["marks"])) if hg["marks"] else "",
                              int_note="Count from door schedule. List the set components here and set Bid Group "
                                       "(Base if we supply it, Excluded if by others).",
                              flags=["hardware set: needs Bid Group + components"], source=f"{sheet} HW column",
                              basis="door/window schedule", section=ctx))
    for i, tot in numeric_cols.items():
        h_ = norm_header(hdr_row[i]) if i < len(hdr_row) else ""
        if tot and h_ and re.search(r"\blf\b|\bsf\b|total|qty|count|hinges|leaves|pcs|trim|casing|jamb|soffit", h_):
            stats["ignored_numeric"].append(f"{sheet}: '{h_}' total {tot:,.2f} (not imported)")
    return lines, r


def parse_headerless_row(row, r_idx, ctx, sheet):
    """Fallback for exports with no header row (PlanSwift folders, hand lists): text ... qty ... UOM."""
    vals = [(i, v) for i, v in enumerate(row) if v is not None]
    uom_i = next((i for i, v in vals if isinstance(v, str) and norm_uom(v) in UOMS and len(v.strip()) <= 6), None)
    nums = [(i, v) for i, v in vals if is_num(v) and (uom_i is None or i < uom_i)]
    texts = [(i, text(v)) for i, v in vals if not is_num(v) and i != uom_i]
    if not nums or not texts or texts[0][0] > nums[-1][0]:
        return None
    first_txt = texts[0][1]
    if uom_i is None and re.match(r"^\d+(\.\d+)*\s+-\s+", first_txt):
        return "section"  # PlanSwift folder subtotal like '3.1 - Double Windows | 17'
    q_i, q_v = nums[-1]
    desc_parts = [t for i, t in texts if i < q_i]
    trailing = [t for i, t in texts if i > q_i]
    desc = " - ".join(p.rstrip(" -") for p in desc_parts if p.rstrip(" -"))
    qty = to_num(q_v)
    if not desc or qty == 0:
        return None
    trailing = [t for t in trailing if not any(t != o and t in o for o in trailing)]
    flags = [] if uom_i is not None else ["no UOM"]
    csi, basis = classify(desc, "", ctx, sheet)
    if not csi:
        flags.append("no CSI match")
    return new_line(csi=csi, desc=desc, qty=round(qty, 4), uom=norm_uom(row[uom_i]) if uom_i is not None else "",
                    int_note="; ".join(trailing), flags=flags, source=f"{sheet} r{r_idx} (no header)",
                    basis=basis, section=ctx)


def parse_sheet(sheet, rows, stats):
    lines, info = [], {"mode": None, "header_rows": [], "lines": 0}
    ctx = ""
    mode, colmap, specmap, hdr_uom = None, None, None, {}
    last_list = None
    any_header = any(detect_header(r) for r in rows[:400])
    r = 0
    while r < len(rows):
        row = rows[r]
        if not any(v is not None for v in row):
            r += 1
            continue
        det = detect_header(row)
        if det:
            mode, colmap, specmap = det
            hdr_uom = {k: uom_from_header(norm_header(row[i])) for k, i in colmap.items() if k in ("qty", "qty2", "qty_waste")}
            if mode == "list":
                last_list = (mode, colmap, specmap, hdr_uom)
                if "desc" in colmap and header_role(norm_header(row[colmap["desc"]])) is None:
                    ctx = text(row[colmap["desc"]])  # category header like 'DOOR HARDWARES'

            info["header_rows"].append(r + 1)
            info["mode"] = info["mode"] or mode
            if mode == "opening":
                stats["_hdr_row"] = r
                got, r = parse_opening_rows(rows, r + 1, colmap, specmap, ctx, sheet, stats)
                lines += got
                mode, colmap, specmap, hdr_uom = last_list if last_list else (None, None, None, {})
                if r < len(rows) and is_total_row(rows[r]):
                    r += 1
                continue
            r += 1
            continue
        if header_like(row):
            mode = None  # column titles we can't use: stop reading the table above
            r += 1
            continue
        nonempty = [v for v in row if v is not None]
        if is_total_row(row):
            r += 1
            continue
        if mode == "list":
            if len(nonempty) == 1 and isinstance(nonempty[0], str):
                ctx = text(nonempty[0])  # section title inside the list
                r += 1
                continue
            ln = parse_list_row(row, r + 1, colmap, hdr_uom, ctx, sheet, stats)
            if ln:
                lines.append(ln)
            elif all(isinstance(v, str) for v in nonempty) and len(nonempty) <= 2:
                ctx = text(nonempty[0])
        elif not any_header:
            info["mode"] = "headerless"
            ln = parse_headerless_row(row, r + 1, ctx, sheet)
            if ln == "section":
                ctx = text(nonempty[0])
            elif ln:
                lines.append(ln)
            elif all(isinstance(v, str) for v in nonempty) and len(nonempty) <= 2:
                ctx = text(nonempty[0])
        else:
            if len(nonempty) == 1 and isinstance(nonempty[0], str):
                ctx = text(nonempty[0])  # a title row above the next table
        r += 1
    info["lines"] = len(lines)
    return lines, info


# ------------------------------------------------------------------ job info from info sheets
JOB_KEYS = [
    ("job", r"project|job|job name|project name"),
    ("gc", r"general contractor|gc|contractor|builder|customer"),
    ("job_addr", r"address|project address|job address|site address"),
    ("est", r"prepared by|estimator|takeoff by"),
    ("plans", r"plan basis|plans|plan set|plans dated|drawing set|plans / specs dated"),
]


def parse_date(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    s = text(v)
    m = re.search(r"\b(\d{4})[./-](\d{1,2})[./-](\d{1,2})\b", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})\b", s)
        if not m:
            return None
        mo, d, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        y += 2000 if y < 100 else 0
    try:
        return dt.datetime(y, mo, d)
    except ValueError:
        return None


def harvest_job_info(rows, found):
    for row in rows[:80]:
        vals = [v for v in row if v is not None]
        if len(vals) < 2 or not isinstance(vals[0], str):
            continue
        lab = norm_header(vals[0])
        for key, pat in JOB_KEYS:
            if key in found or not re.fullmatch(pat, lab):
                continue
            v = vals[1]
            if key == "plans":
                d = parse_date(v)
                if d:
                    found[key] = d
            else:
                s = re.sub(r"\s*\(.*?\)\s*$", "", text(v))
                s = re.sub(r"^(FCBS|Four Corners( Building Supply)?)\s*[-–|]\s*", "", s)
                if s and len(s) < 120:
                    found[key] = s
            break


# ------------------------------------------------------------------ price book
def load_price_book(path):
    rows = list(next(read_tables(path))[1])
    det, hdr_i = None, 0
    for i, row in enumerate(rows[:20]):
        cm = {}
        for j, v in enumerate(row):
            role = header_role(norm_header(v)) if v is not None else None
            if role and role not in cm:
                cm[role] = j
        if "mat_cost" in cm and ("sku" in cm or "desc" in cm):
            det, hdr_i = cm, i
            break
    if not det:
        raise SystemExit(f"{path}: price book needs headers like SKU / Description and Cost (and optional Labor Cost).")
    book = {}
    for row in rows[hdr_i + 1:]:
        mat, lab = cell(row, det, "mat_cost"), cell(row, det, "labor_cost")
        entry = (to_num(mat) if is_num(mat) else None, to_num(lab) if is_num(lab) else None, norm_uom(cell(row, det, "uom")))
        for role in ("sku", "desc"):
            k = text(cell(row, det, role)).upper()
            if k:
                book.setdefault((role, k), entry)
    return book


def apply_price_book(lines, book):
    hits = 0
    for ln in lines:
        e = None
        if ln.get("sku"):
            e = book.get(("sku", ln["sku"].upper()))
        if not e:
            e = book.get(("desc", ln["desc"].upper())) or book.get(("sku", ln["desc"].upper()))
        if not e:
            continue
        mat, lab, uom = e
        if ln["mat_cost"] is None and mat is not None:
            ln["mat_cost"] = mat
        if ln["labor_cost"] is None and lab is not None:
            ln["labor_cost"] = lab
        if uom and ln["uom"] and uom != ln["uom"]:
            ln["flags"].append(f"price book UOM is {uom}, takeoff is {ln['uom']}")
        hits += 1
    return hits


# ------------------------------------------------------------------ lines CSV
CSV_COLS = [("Bid Group", "group"), ("CSI Section", "csi"), ("Area", "area"), ("Mark", "mark"), ("Description", "desc"),
            ("Qty", "qty"), ("UOM", "uom"), ("Mat Unit Cost", "mat_cost"), ("Labor Unit Cost", "labor_cost"),
            ("Mat Margin", "mat_margin"), ("Labor Margin", "labor_margin"), ("Customer Note", "cust_note"),
            ("Internal Note", "int_note"), ("Flags", "flags"), ("Source", "source")]


def write_lines_csv(path, lines):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow([h for h, _ in CSV_COLS])
        for ln in lines:
            out = []
            for _, k in CSV_COLS:
                v = ln.get(k)
                if k == "flags":
                    v = "; ".join(v or [])
                out.append("" if v is None else (f"{v:g}" if isinstance(v, float) else v))
            w.writerow(out)


def read_lines_csv(path):
    lines = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for i, row in enumerate(csv.DictReader(f), start=2):
            ln = new_line()
            for h, k in CSV_COLS:
                v = (row.get(h) or "").strip()
                if k in ("qty", "mat_cost", "labor_cost", "mat_margin", "labor_margin"):
                    if v.endswith("%") and is_num(v[:-1]):
                        ln[k] = to_num(v[:-1]) / 100
                    else:
                        ln[k] = to_num(v) if is_num(v) else None
                elif k == "flags":
                    ln[k] = [x.strip() for x in v.split(";") if x.strip()]
                else:
                    ln[k] = v
            if not ln["desc"]:
                continue
            if ln["csi"]:
                ln["csi"] = csi_from_value(ln["csi"]) or ln["csi"]
            ln["source"] = ln["source"] or f"lines.csv r{i}"
            lines.append(ln)
    return lines


# ------------------------------------------------------------------ report
def write_report(path, job_name, inputs, lines, sheet_info, stats, job, priced_hits, dupes):
    n = len(lines)
    by_sec = Counter(ln["csi"] or "(no CSI section)" for ln in lines)
    out = [f"# Takeoff import report: {job_name}", "",
           f"Generated {dt.datetime.now():%m/%d/%Y %I:%M %p}. Inputs: " + ", ".join(os.path.basename(p) for p in inputs), "",
           "Nothing in the quote is priced or reviewed yet. Work the list below, enter costs on Line Detail, "
           "and check the JOB MARGIN CHECK on Job Info before anything goes to a customer.", "",
           "## Lines", "", f"{n} lines imported.", "", "| CSI section | Lines |", "|---|---:|"]
    order = {s: i for i, s in enumerate(SECTIONS)}
    for s_, c in sorted(by_sec.items(), key=lambda kv: order.get(kv[0], 999)):
        out.append(f"| {s_} | {c} |")
    out.append("")

    need = [("No CSI section (pick one on Line Detail)", [ln for ln in lines if not ln["csi"]]),
            ("Hardware sets: need Bid Group and components", [ln for ln in lines if not ln["group"]]),
            ("Missing or non-standard UOM", [ln for ln in lines if any("UOM" in f for f in ln["flags"])]),
            ("Notes that say confirm / TBD / allowance / by others", [ln for ln in lines if any(f.startswith("check note") for f in ln["flags"])])]
    out += ["## Needs attention", ""]
    no_cost = sum(1 for ln in lines if ln["mat_cost"] is None and ln["labor_cost"] is None)
    out.append(f"- **Cost:** {no_cost} of {n} lines have no material or labor cost."
               + (f" Price book matched {priced_hits} lines." if priced_hits is not None else " Use --price-book or enter costs on Line Detail."))
    for title, lst in need:
        if not lst:
            continue
        out.append(f"- **{title}:** {len(lst)}")
        for ln in lst[:40]:
            out.append(f"  - {ln['source']}: {ln['desc'][:90]} ({', '.join(ln['flags'])})" if ln["flags"] else f"  - {ln['source']}: {ln['desc'][:90]}")
        if len(lst) > 40:
            out.append(f"  - ...and {len(lst) - 40} more (see Flags column in the lines CSV)")
    for d in dupes:
        out.append(f"- **Possible double count:** {d}")
    if n and not any(ln["area"] for ln in lines):
        out.append("- **Areas:** none in the takeoff, so everything lands in 'Unassigned / Misc.' on the Area Breakout. "
                   "Re-run with --area or --area-from, fill Area on Line Detail, or leave the Area Breakout out of the PDF.")
    out.append("")
    out += ["## Sheets", ""]
    for s_ in sheet_info:
        out.append(f"- {s_}")
    out.append("")
    if any(stats[k] for k in ("no_qty", "zero_qty", "no_desc", "ignored_numeric", "uncached")):
        out += ["## Not imported", ""]
        if stats["uncached"]:
            for u in stats["uncached"]:
                out.append(f"- **{u}**")
        if stats["no_qty"]:
            out.append(f"- {len(stats['no_qty'])} rows had a description but no quantity:")
            out += [f"  - {x}" for x in stats["no_qty"][:25]]
            if len(stats["no_qty"]) > 25:
                out.append(f"  - ...and {len(stats['no_qty']) - 25} more")
        if stats["zero_qty"]:
            out.append(f"- {len(stats['zero_qty'])} rows had a quantity of 0:")
            out += [f"  - {x}" for x in stats["zero_qty"][:15]]
        if stats["no_desc"]:
            out.append(f"- {len(stats['no_desc'])} rows had a quantity but no description (subtotals, or items missing a name):")
            out += [f"  - {x}" for x in stats["no_desc"][:25]]
        if stats["ignored_numeric"]:
            out.append("- Door/window schedule columns that are trim or hardware quantities, not units. Add trim lines from these if they're in scope:")
            out += [f"  - {x}" for x in stats["ignored_numeric"]]
        out.append("")
    out += ["## Job info", ""]
    for k in ("job", "gc", "job_addr", "plans", "est", "tax", "a1", "a2", "a3", "a4", "a5", "a6", "a7", "a8"):
        if job.get(k) not in (None, ""):
            v = job[k]
            out.append(f"- {k}: {v:%m/%d/%Y}" if isinstance(v, dt.datetime) else f"- {k}: {v}")
    out += ["", "Fill the rest of Job Info (GC contact, proposal #, tax rate for the county, bond, dates) before sending.", ""]
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(out))


# ------------------------------------------------------------------ main pipeline
def name_from_file(path):
    s = re.sub(r"[_]+", " ", os.path.splitext(os.path.basename(path))[0]).strip()
    while True:
        s2 = re.sub(r"(?i)[\s-]*\b(take-?off|lines|excel|export|final|rev ?\d+|v\d+|copy|\(\d+\))$", "", s).strip(" -")
        if s2 == s or not s2:
            return s
        s = s2


def safe_name(s):
    s = re.sub(r"[\\/:*?\"<>|]+", "-", s).strip(" .-")
    return s[:80] or "Takeoff"


def import_files(paths, sheets=None, area=None, area_from=None, stats=None):
    stats = stats if stats is not None else {}
    for k in ("no_qty", "zero_qty", "no_desc", "ignored_numeric", "uncached"):
        stats.setdefault(k, [])
    lines, sheet_info, job_found = [], [], {}
    want = [s.lower() for s in sheets] if sheets else None
    for p in paths:
        stem = os.path.splitext(os.path.basename(p))[0]
        tables = list(read_tables(p))
        for name, rows, meta in tables:
            tag = f"{os.path.basename(p)} > {name}" if len(paths) > 1 else name
            if want is not None:
                if name.lower() not in want:
                    sheet_info.append(f"{tag}: skipped (not in --sheets)")
                    continue
            elif meta["hidden"]:
                sheet_info.append(f"{tag}: skipped (hidden sheet)")
                continue
            elif len(tables) > 1 and SKIP_SHEET_RX.search(name):
                harvest_job_info(rows, job_found)
                sheet_info.append(f"{tag}: skipped (looks like a summary/info sheet; force it with --sheets)")
                continue
            n_noqty = len(stats["no_qty"])
            got, info = parse_sheet(name, rows, stats)
            if not got and len(stats["no_qty"]) - n_noqty > 5:
                k = len(stats["no_qty"]) - n_noqty
                del stats["no_qty"][n_noqty:]
                stats["no_qty"].append(f"{name}: {k} item rows, none with a quantity (blank form?)")
            if meta["uncached"]:
                stats["uncached"].append(f"{tag}: {meta['uncached']} formula cells have no saved values. Open the file in "
                                         "Excel, save it, and re-run, or quantities from formulas will be missing.")
            for ln in got:
                if area_from == "sheet":
                    ln["area"] = name
                elif area_from == "file":
                    ln["area"] = stem
                if not ln["area"] and area:
                    ln["area"] = area
                if len(paths) > 1:
                    ln["source"] = f"{os.path.basename(p)} > {ln['source']}"
            lines += got
            if got:
                sheet_info.append(f"{tag}: {info['mode']} - {len(got)} lines (header row {', '.join(map(str, info['header_rows'])) or 'none'})")
            else:
                sheet_info.append(f"{tag}: read, no lines found")
    return lines, sheet_info, job_found


def find_duplicate_sheets(lines):
    by_sheet = OrderedDict()
    for ln in lines:
        s_ = ln["source"].rsplit(" r", 1)[0].replace(" (no header)", "")
        by_sheet.setdefault(s_, set()).add((re.sub(r"\W+", "", ln["desc"].upper())[:40], round(float(ln["qty"] or 0), 1)))
    names, out = list(by_sheet), []
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            a, b = by_sheet[names[i]], by_sheet[names[j]]
            if min(len(a), len(b)) >= 3 and len(a & b) / min(len(a), len(b)) >= 0.6:
                out.append(f"'{names[i]}' and '{names[j]}' share most of their lines. Keep one with --sheets.")
    return out


def sort_lines(lines):
    order = {s: i for i, s in enumerate(SECTIONS)}
    areas = list(OrderedDict.fromkeys(ln["area"] for ln in lines))
    return sorted(lines, key=lambda ln: (order.get(ln["csi"], 900 if ln["csi"] else 999), areas.index(ln["area"])))


def finalize_lines(lines):
    for ln in lines:
        tag = f"[{ln['source']}]"
        notes = [ln["int_note"]] if ln["int_note"] else []
        if ln["flags"]:
            notes.insert(0, "CHECK: " + "; ".join(ln["flags"]))
        if ln.get("basis") and ln["basis"] not in ("CSI column",):
            tag += f" CSI by {ln['basis']}"
        ln["int_note_full"] = " | ".join(notes + [tag])
    return lines


def to_builder_lines(lines):
    out = []
    for ln in lines:
        d = {k: ln.get(k) for k in ("group", "csi", "area", "mark", "desc", "qty", "uom", "mat_cost", "labor_cost",
                                    "mat_margin", "labor_margin", "cust_note")}
        d["int_note"] = ln.get("int_note_full") or ln.get("int_note")
        if d["uom"] and d["uom"] in WHOLE_UOMS and isinstance(d["qty"], float) and d["qty"].is_integer():
            d["qty"] = int(d["qty"])
        out.append(d)
    return out


def set_areas(job, lines):
    """Use the takeoff's area names for Job Info Areas 1-8 unless the caller set them."""
    if any(job.get(f"a{i}") for i in range(1, 9)):
        known = {str(job.get(f"a{i}") or "").lower(): job.get(f"a{i}") for i in range(1, 9) if job.get(f"a{i}")}
        for ln in lines:
            if ln["area"] and ln["area"].lower() in known:
                ln["area"] = known[ln["area"].lower()]
            elif ln["area"]:
                ln["flags"].append(f"area '{ln['area']}' is not one of Job Info Areas 1-8")
        return
    found = list(OrderedDict.fromkeys(ln["area"] for ln in lines if ln["area"]))
    for i in range(8):
        job[f"a{i + 1}"] = found[i] if i < len(found) else ""
    for a in found[8:]:
        for ln in lines:
            if ln["area"] == a:
                ln["flags"].append("more than 8 areas: this one won't show on the Area Breakout")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("takeoffs", nargs="*", help="takeoff files (.xlsx, .xlsm, .xls, .csv)")
    ap.add_argument("--lines", help="rebuild from an edited lines CSV instead of reading takeoffs")
    ap.add_argument("--sheets", nargs="+", help="only read these sheet names (also forces sheets that are normally skipped)")
    ap.add_argument("--area", help="area for lines that don't have one (e.g. 'Building 1')")
    ap.add_argument("--area-from", choices=["sheet", "file"], help="use each sheet or file name as the area")
    ap.add_argument("--price-book", help="CSV/XLSX with SKU and/or Description, Cost, optional Labor Cost and UOM")
    ap.add_argument("--job-name", help="job name (default: from the takeoff, else the file name)")
    ap.add_argument("--gc", help="general contractor / customer")
    ap.add_argument("--set", nargs="+", default=[], metavar="KEY=VALUE",
                    help="any Job Info field, e.g. tax=0.06 attn='Jane Doe' prop_no=FC-2612-004 plans=2026-11-25 a1='Building A'")
    ap.add_argument("--job-json", help="JSON file of Job Info fields")
    ap.add_argument("--alt", nargs="+", default=[], metavar="N=TEXT", help="alternate descriptions, e.g. 1='Keypad deadbolts'")
    ap.add_argument("--out-dir", help="where to write the outputs (default: folder of the first input)")
    a = ap.parse_args(argv)
    if not a.takeoffs and not a.lines:
        ap.error("give one or more takeoff files, or --lines")

    stats = {}
    if a.lines:
        lines = read_lines_csv(a.lines)
        sheet_info, job_found = [f"{os.path.basename(a.lines)}: {len(lines)} lines (edited lines CSV)"], {}
        for k in ("no_qty", "zero_qty", "no_desc", "ignored_numeric", "uncached"):
            stats[k] = []
        inputs = [a.lines]
        for ln in lines:
            if not ln["area"] and a.area:
                ln["area"] = a.area
    else:
        lines, sheet_info, job_found = import_files(a.takeoffs, a.sheets, a.area, a.area_from, stats)
        inputs = a.takeoffs

    job = dict(job_found)
    if a.job_json:
        with open(a.job_json) as f:
            job.update(json.load(f))
    for kv in a.set:
        k, _, v = kv.partition("=")
        k = k.strip()
        if k not in bqt_job_keys():
            raise SystemExit(f"--set {k}: not a Job Info field. Fields: {', '.join(sorted(bqt_job_keys()))}")
        job[k] = v
    if a.job_name:
        job["job"] = a.job_name
    if a.gc:
        job["gc"] = a.gc
    for k in list(job):
        v = job[k]
        if k in ("plans", "bid_date", "award", "compl") and isinstance(v, str):
            job[k] = parse_date(v) or v
        elif k in ("tax", "mmarg", "lmarg", "bond_rate", "esc", "ret") and isinstance(v, str) and is_num(v.rstrip("%")):
            n = to_num(v.rstrip("%"))
            job[k] = n / 100 if (v.endswith("%") or n > 1) else n
        elif k in ("valid", "mob", "mob_rate") and isinstance(v, str) and is_num(v):
            job[k] = to_num(v)
    job.setdefault("bid_date", dt.datetime.combine(dt.date.today(), dt.time()))

    priced = None
    if a.price_book:
        priced = apply_price_book(lines, load_price_book(a.price_book))
    set_areas(job, lines)
    lines = finalize_lines(sort_lines(lines))
    dupes = [] if a.lines else find_duplicate_sheets(lines)

    first = a.lines or a.takeoffs[0]
    job_name = job.get("job") or name_from_file(first)
    job.setdefault("job", job_name)
    out_dir = a.out_dir or os.path.dirname(os.path.abspath(first))
    os.makedirs(out_dir, exist_ok=True)
    base = safe_name(job_name)
    q_path = os.path.join(out_dir, f"{base} - Quote.xlsx")
    c_path = os.path.join(out_dir, f"{base} - lines.csv")
    r_path = os.path.join(out_dir, f"{base} - import report.md")
    alts = {}
    for kv in a.alt:
        k, _, v = kv.partition("=")
        alts[int(k)] = v

    bqt.build(q_path, lines=to_builder_lines(lines), job=job, alts=alts)
    if not a.lines:
        write_lines_csv(c_path, lines)
    write_report(r_path, job_name, inputs, lines, sheet_info, stats, job, priced, dupes)
    flagged = sum(1 for ln in lines if ln["flags"])
    print(f"{len(lines)} lines -> {q_path}")
    if not a.lines:
        print(f"lines CSV -> {c_path}")
    print(f"report -> {r_path}  ({flagged} lines flagged)")
    return q_path, c_path, r_path


def bqt_job_keys():
    return {k for k, label, _, _ in bqt.JOB_ROWS if k and label}


if __name__ == "__main__":
    main()
