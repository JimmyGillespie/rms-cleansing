"""
edw_exposure.py  -  exposure management engine for the full AmTrust EDW property extract
==========================================================================================
No Streamlit in here, so every number can be tested on its own:

    import edw_exposure as ex
    raw = ex.read_edw(open("Property_EDW.xlsx", "rb").read(), "Property_EDW.xlsx")
    d = ex.prepare(raw)                                   # one row per building, ~150 analysis columns
    m = ex.filter_mask(d, {"State": ["CA"], "Geocode": ["Point / parcel"]})
    ex.totals(d[m]); ex.summarize(d[m], "Construction"); ex.dq_summary(d[m])
    ex.accumulate(d[m], radius_km=0.25, top=20)           # largest non-overlapping circles

What the full extract is (worked out from the file, see DEFINITIONS for the list shown in the app):
  * one row per building: PolicyNumber + LocationNum + BuildingNum;
  * TIV = BuildingLimit + ContentsLimit + BusinessIncomeExposure (the EDW's own TIV column is exactly this);
  * premium = PropertyPremium (row level). PolicyPremium is the whole policy, all lines, repeated on every row - never summed;
  * LocationCount / BuildingCount are keys (PolicyKey.Location), not counts;
  * ISO360Valuation is the replacement-cost estimate (-1 and 0 = none), so insurance to value = BuildingLimit / ISO360Valuation;
  * the hazard scores are only populated where the vendor scores them, so a blank is "not scored", not "low".
"""
from __future__ import annotations

import io
import math
import re
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

VERSION = "1.3.0"
VERSION_DATE = "2026-12-18"
R_KM = 6371.0088
KM_PER_MILE = 1.609344
GEO_FILE = Path(__file__).with_name("edw_geo.npz")

# ----------------------------------------------------------------------------------------------------------------------
# schema
# ----------------------------------------------------------------------------------------------------------------------
REQUIRED = ["PolicyNumber", "LocationNum", "BuildingNum", "RiskState", "Latitude", "Longitude"]
# the value columns, with the names the condensed CPP rollup uses as fall-backs
VALUE_ALIASES = {"BuildingLimit": ["BuildingLimit", "BuildingAndIBLimit"], "ContentsLimit": ["ContentsLimit", "ContentsAndIBLimit"],
                 "BusinessIncomeExposure": ["BusinessIncomeExposure"]}
LAYOUTS = {"full": "Full EDW extract", "condensed": "Condensed CPP rollup"}
LAYOUT_PHRASE = {"full": "the full EDW extract", "condensed": "the condensed CPP rollup"}


# Every EDW column the dashboard reads. Reading only these (about 85 of 233) cuts the time and memory of an Excel load roughly in half;
# test_used_columns_cover_prepare checks that nothing outside this list is needed.
USED_COLUMNS = sorted(set("""
PolicyNumber LocationNum BuildingNum OtherCoverageLimit InsuredName RiskAddress RiskCity RiskCounty RiskState RiskZip Latitude Longitude GeoCode ReportDate PolicyEffDate PolicyExpDate
NewRenewFlag ProfitCenterName ProfitCenterGroup ProfitCenterDistribution SalesRegionName AgtMegaRegIonName AgtName UWName UWOfcName CompanyName ProgramName ProductType LOB
Segment PropertySegmentGroup IndustryGrouping SmallMiddle System PolicySource PropertyClassCodeDescription RiskType
BuildingLimit ContentsLimit BusinessIncomeExposure BuildingAndIBLimit ContentsAndIBLimit TIV PropertyPremium ISO360Valuation PriorTermBuildingLimit OrdinanceOrLawTotalLimit BI_Value
ConstructionDescription YearBuilt NumberOfStories BuildingArea Sprinklered ProtectionClass BCEG YearRoofingUpdated
EarthquakeCoverage FloodCoverage WindHailExcluded Terrorism EQTotalLimit FloodLimit Deductible WindHailDeductiblePercent WindHailDeductibleAmount WindHailDedGuidance
WindHailActionNeeded AOPActionNeeded WindHailDedProposed NewAOPD
DistanceToCoast WildFireRiskScore WildFireRiskLevel WildFireRiskDescription WildFireDistanceToHighRisk HailScore TornadoScore StraightLineScore FloodRiskScore FloodZone
ViolentCrimeScore MMI HabitationalRiskScore ClaimCount TotalIncurredAmount
NumberOfStoriesGrouping BuildingAreaGrouping YearBuiltGrouping TIVBand
""".split()))


class EdwSchemaError(ValueError):
    """The file cannot be used as it is (a required column is missing)."""


def check_schema(raw: pd.DataFrame) -> dict:
    """-> {'missing': [...], 'value_cols': {...}, 'notes': [...]}. Raises EdwSchemaError when the file cannot be read as an EDW extract."""
    cols = set(raw.columns)
    missing = [c for c in REQUIRED if c not in cols]
    vc, notes = {}, []
    for k, names in VALUE_ALIASES.items():
        hit = next((n for n in names if n in cols), None)
        if hit is None:
            missing.append(k)
        else:
            vc[k] = hit
            if hit != k:
                notes.append(f"{k} read from {hit} (rollup naming).")
    if missing:
        raise EdwSchemaError("The file is missing column(s): " + ", ".join(missing) +
                             ". Without them TIV or the map would be wrong, so nothing is shown. Load the full Property EDW extract or the CPP rollup.")
    layout = "full" if vc["BuildingLimit"] == "BuildingLimit" else "condensed"
    building = [vc["BuildingLimit"]]
    if layout == "condensed" and "OtherCoverageLimit" in cols:
        building.append("OtherCoverageLimit")                # the rollup's building = BuildingAndIBLimit + OtherCoverageLimit, as the RMS transformation uses
        notes.append("Building value = BuildingAndIBLimit + OtherCoverageLimit (the rollup's definition, as in the RMS files).")
    if layout == "full" and "TIV" in cols:
        t = sum(_num(raw, vc[k]).fillna(0) for k in vc)
        diff = (pd.to_numeric(raw["TIV"], errors="coerce").fillna(0) - t).abs() > 1
        if diff.any():
            notes.append(f"The EDW TIV column differs from Building + Contents + BI on {int(diff.sum()):,} row(s); the dashboard uses the sum of the parts.")
    return {"missing": [], "value_cols": vc, "notes": notes, "layout": layout, "building_cols": building}


# ----------------------------------------------------------------------------------------------------------------------
# reading
# ----------------------------------------------------------------------------------------------------------------------
def _keep(cols, only):
    return [c for c in cols if only is None or str(c).strip() in only]


def _read_excel_fast(data: bytes, sheet=0, only=None) -> pd.DataFrame:
    """Excel with calamine (Rust), streaming the rows and keeping only the columns asked for: about 2x faster than pandas.read_excel and a
    fraction of the memory, because the other ~150 columns never become Python objects."""
    from python_calamine import CalamineWorkbook
    wb = CalamineWorkbook.from_filelike(io.BytesIO(data))
    sh = wb.get_sheet_by_index(sheet) if isinstance(sheet, int) else wb.get_sheet_by_name(sheet)
    it = sh.iter_rows()
    try:
        header = [str(h).strip() for h in next(it)]
    except StopIteration:
        return pd.DataFrame()
    idx = [i for i, h in enumerate(header) if h and (only is None or h in only)]
    cols = [[] for _ in idx]
    for row in it:
        m = len(row)
        for j, i in enumerate(idx):
            v = row[i] if i < m else None
            cols[j].append(None if v == "" else v)
    df = pd.DataFrame({header[i]: pd.Series(c, dtype=object) for i, c in zip(idx, cols)})
    return df.infer_objects()


def excel_seconds(n_bytes: int) -> float:
    """Rough time to read an .xlsx of this size (measured: 116 MB, 130k rows x 233 columns -> ~19 s)."""
    return max(1.0, n_bytes / 6.5e6)


def read_edw(data: bytes, name: str, sheet=0, only=USED_COLUMNS) -> pd.DataFrame:
    """xlsx / xlsm / xlsb / csv / txt (tab) / parquet -> DataFrame with only the columns the dashboard uses (only=None keeps every column).
    Excel goes through calamine when it is installed, otherwise the slow, safe openpyxl reader."""
    n = name.lower()
    only = set(only) if only is not None else None
    bio = io.BytesIO(data)
    if n.endswith(".parquet"):
        import pyarrow.parquet as pq
        have = pq.ParquetFile(bio).schema_arrow.names
        bio.seek(0)
        df = pd.read_parquet(bio, columns=_keep(have, only))
    elif n.endswith((".csv", ".txt", ".tsv")):
        head = data[:4096].decode("utf-8-sig", errors="ignore")
        sep = "\t" if head.count("\t") > head.count(",") else ","
        df = pd.read_csv(bio, sep=sep, low_memory=False, encoding="utf-8-sig", usecols=(lambda c: str(c).strip() in only) if only else None)
    else:
        try:
            df = _read_excel_fast(data, sheet, only)
        except ImportError:
            df = pd.read_excel(bio, sheet_name=sheet, engine="openpyxl" if not n.endswith(".xlsb") else "pyxlsb")
            df = df[_keep(df.columns, only)]
    df.columns = [str(c).strip() for c in df.columns]
    return df


def to_parquet_bytes(df: pd.DataFrame) -> bytes:
    """Parquet of a prepared frame (object columns with mixed types become text, so the file always writes)."""
    out = df.copy()
    for c in out.columns:
        if out[c].dtype == object:
            out[c] = out[c].map(lambda v: None if v is None or (isinstance(v, float) and v != v) else str(v))
    b = io.BytesIO()
    out.to_parquet(b, index=True)
    return b.getvalue()


# ----------------------------------------------------------------------------------------------------------------------
# small helpers
# ----------------------------------------------------------------------------------------------------------------------
def _num(raw, c):
    if c not in raw.columns:
        return pd.Series(np.nan, index=raw.index, dtype="float64")
    return pd.to_numeric(raw[c], errors="coerce").astype("float64")


def _txt(raw, c, default="Unknown"):
    if c not in raw.columns:
        return pd.Series(default, index=raw.index, dtype="object")
    return raw[c]


def _on_uniques(s: pd.Series, fn, na=None) -> np.ndarray:
    """fn applied to each distinct value only, then spread back over the rows (a 130k-row column usually has a few hundred values).
    Missing values get na."""
    codes, uniq = pd.factorize(s.astype("object"), use_na_sentinel=True)
    out = np.asarray([fn(v) for v in uniq] + [na], dtype=object)
    return out[codes]


def _str(s: pd.Series, na: str = "") -> pd.Series:
    """Plain Python text, missing values -> na (works the same on pandas 2 and 3, whose str dtype keeps NaN)."""
    return pd.Series(_on_uniques(s, lambda v: na if v is None or v is pd.NA or v is pd.NaT or (isinstance(v, float) and v != v) else str(v), na),
                     index=s.index, dtype=object)


_BLANK = {"", "nan", "none", "null", "na", "n/a", "-n/a-", "<na>", "nat", "unknown"}


def _clean_label(v, title=False) -> str:
    if v is None or v is pd.NA or v is pd.NaT or (isinstance(v, float) and v != v):
        return "Unknown"
    t = str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()       # 4.0 from Excel reads as 4
    if title:
        t = t.title()
    return "Unknown" if t.lower() in _BLANK else t


def _cat(s: pd.Series, order=None, title=False) -> pd.Categorical:
    s = pd.Series(_on_uniques(s, lambda v: _clean_label(v, title), "Unknown"), index=s.index)
    if order is not None:
        return pd.Categorical(s, categories=order, ordered=True)
    cats = sorted(set(s) - {"Unknown"}) + (["Unknown"] if (s == "Unknown").any() else [])
    return pd.Categorical(s, categories=cats)


def _yn(s: pd.Series) -> pd.Series:
    """Y / N flags -> 'Y', 'N' or 'Unknown'."""
    def f(v):
        x = _clean_label(v).upper()
        return "Y" if x in ("Y", "YES", "TRUE", "1") else ("N" if x in ("N", "NO", "FALSE", "0") else "Unknown")
    return pd.Series(_on_uniques(s, f, "Unknown"), index=s.index)


def _band(values, edges, labels, unknown="Unknown") -> pd.Categorical:
    """Numbers into ordered bands (edges are exclusive upper bounds); NaN -> unknown (the last label)."""
    v = np.asarray(values, dtype="float64")
    idx = np.searchsorted(np.asarray(edges, dtype="float64"), v, side="right")
    idx = np.where(np.isnan(v), len(labels) - 1, idx)
    assert labels[-1] == unknown and len(labels) == len(edges) + 2, "bands need len(edges)+1 labels plus the unknown label"
    return pd.Categorical.from_codes(idx, categories=labels, ordered=True)


_DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%d-%b-%Y", "%Y%m%d")


def _dates(s: pd.Series) -> pd.Series:
    """Dates however the file holds them: Excel dates, ISO text, or dd/mm/yyyy (the rollup) or mm/dd/yyyy text. For text, the format that reads
    the most cells wins, so 05/12/2026 is read the way the file was written rather than guessed."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return pd.to_datetime(s)
    v = s.astype("object")
    is_text = v.map(lambda x: isinstance(x, str)).to_numpy()
    out = pd.to_datetime(v.where(~is_text), errors="coerce")
    if is_text.any():
        t = pd.Series(v[is_text].astype(str).str.strip(), index=v.index[is_text])
        best = None
        for fmt in _DATE_FORMATS:
            p_ = pd.to_datetime(t, format=fmt, errors="coerce")
            if best is None or p_.notna().sum() > best.notna().sum():
                best = p_
        out[is_text] = best
    return out


def report_date_from_name(name: str):
    """A date in a file name: 20261214, 2026-12-14, 2026_12, 202612, 'Dec 2026' ... -> Timestamp (month-only dates -> last day of the month), or None."""
    import re as _re
    n = str(name)
    m = _re.search(r"(20\d{2})[-_ ]?(0[1-9]|1[0-2])[-_ ]?(0[1-9]|[12]\d|3[01])(?!\d)", n)
    if m:
        return pd.Timestamp(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    m = _re.search(r"(20\d{2})[-_ ]?(0[1-9]|1[0-2])(?!\d)", n)
    if m:
        return pd.Timestamp(int(m.group(1)), int(m.group(2)), 1) + pd.offsets.MonthEnd(0)
    m = _re.search(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-_ ]?(20\d{2})", n, _re.I)
    if m:
        return pd.Timestamp(f"1 {m.group(1)} {m.group(2)}") + pd.offsets.MonthEnd(0)
    return None


def _parse_miles(s: pd.Series) -> pd.Series:
    """'39 miles', '0.4 mi', '12 km', 12 -> miles."""
    t = _str(s).str.lower().str.replace(",", "", regex=False)
    num = pd.to_numeric(t.str.extract(r"(-?\d+(?:\.\d+)?)")[0], errors="coerce")
    km = t.str.contains(r"\bkm|kilomet", regex=True)
    return num.where(~km, num / KM_PER_MILE)


def _excel_mangled(s: pd.Series) -> np.ndarray:
    """Cells Excel turned into dates (e.g. a '5-10' band read as 5 October)."""
    return _on_uniques(s, lambda v: isinstance(v, (pd.Timestamp, np.datetime64)) or type(v).__name__ in ("datetime", "date") or
                       (isinstance(v, str) and bool(re.fullmatch(r"\d{4}-\d{2}-\d{2}( 00:00:00)?", v.strip()))), False).astype(bool)


# ----------------------------------------------------------------------------------------------------------------------
# labels and bands
# ----------------------------------------------------------------------------------------------------------------------
TIV_LABELS = ["Under $250k", "$250k-500k", "$500k-1m", "$1m-2.5m", "$2.5m-5m", "$5m-10m", "$10m-25m", "$25m+", "No value"]
TIV_EDGES = [250e3, 500e3, 1e6, 2.5e6, 5e6, 10e6, 25e6]
YB_LABELS = ["Pre-1940", "1940-59", "1960-79", "1980-94", "1995-2004", "2005-14", "2015+", "Unknown"]
YB_EDGES = [1940, 1960, 1980, 1995, 2005, 2015]
STORY_LABELS = ["1", "2", "3", "4-6", "7-14", "15+", "Unknown"]
STORY_EDGES = [2, 3, 4, 7, 15]
AREA_LABELS = ["Under 2,500 sq ft", "2,500-10k", "10k-25k", "25k-50k", "50k-100k", "100k+", "Unknown"]
AREA_EDGES = [2500, 10000, 25000, 50000, 100000]
ITV_LABELS = ["Under 60%", "60-80%", "80-90%", "90-110%", "110-150%", "Over 150%", "No valuation"]
ITV_EDGES = [0.6, 0.8, 0.9, 1.1, 1.5]
COAST_LABELS = ["Under 1 mile", "1-5 miles", "5-10 miles", "10-25 miles", "25-50 miles", "Over 50 miles", "Unknown"]
COAST_EDGES = [1, 5, 10, 25, 50]
SCORE_LABELS = ["1-20", "21-40", "41-60", "61-80", "81-100", "Not scored"]
SCORE_EDGES = [20.5, 40.5, 60.5, 80.5]
WFD_LABELS = ["Under 0.5 mile", "0.5-1 mile", "1-3 miles", "3-5 miles", "5-10 miles", "Over 10 miles", "Not supplied"]
WFD_EDGES = [0.5, 1, 3, 5, 10]
ROOF_LABELS = ["0-10 years", "11-20 years", "Over 20 years", "Unknown"]
ROOF_EDGES = [11, 21]
DED_LABELS = ["None", "Up to $1k", "$1k-2.5k", "$2.5k-5k", "$5k-10k", "$10k-25k", "Over $25k", "Unknown"]
DED_EDGES = [0.5, 1000.5, 2500.5, 5000.5, 10000.5, 25000.5]

# Geocode match codes. The first character is the match level; this is how the EDW codes read (S8 / S5 / A0000) and it is an
# assumption the app shows - change GEOCODE_TIERS if your geocoder's documentation says otherwise.
GEOCODE_TIERS = [(r"^S8", "Point / parcel"), (r"^S[6-7]", "Street (exact)"), (r"^S[0-5]", "Street (interpolated)"), (r"^A", "Area (ZIP / city)"),
                 (r"^Z", "Area (ZIP / city)"), (r"^[GC]", "Area (ZIP / city)")]
GEO_ORDER = ["Point / parcel", "Street (exact)", "Street (interpolated)", "Area (ZIP / city)", "No match code", "No coordinates"]
COARSE_TIERS = ("Area (ZIP / city)", "No match code", "No coordinates")

REGION = {**{s: "Northeast" for s in "CT ME MA NH RI VT NJ NY PA".split()},
          **{s: "Midwest" for s in "IL IN MI OH WI IA KS MN MO NE ND SD".split()},
          **{s: "South" for s in "DE DC FL GA MD NC SC VA WV AL KY MS TN AR LA OK TX".split()},
          **{s: "West" for s in "AZ CO ID MT NV NM UT WY AK CA HI OR WA".split()},
          **{s: "Territories" for s in "PR VI GU AS MP".split()}}
GULF_ATLANTIC = set("TX LA MS AL FL GA SC NC VA MD DE NJ NY CT RI MA NH ME PR VI HI".split())

HAZARDS = {  # key -> (label, source column, kind)
    "wildfire": ("Wildfire score", "WildFireRiskScore", "score"),
    "hail": ("Hail score", "HailScore", "score"),
    "tornado": ("Tornado score", "TornadoScore", "score"),
    "slw": ("Straight-line wind score", "StraightLineScore", "score"),
    "flood": ("Flood risk score", "FloodRiskScore", "score"),
    "crime": ("Violent crime score", "ViolentCrimeScore", "score"),
    "mmi": ("Earthquake MMI", "MMI", "mmi"),
    "hab": ("Habitational risk score", "HabitationalRiskScore", "raw"),
}

HZ_STATUS = ["Scored", "Missing", "Not scored in this state", "Not supplied in this file"]

DEFINITIONS = [
    ("Layouts", "Two layouts load: the full EDW extract (all 233 columns) and the condensed CPP rollup (about 45 columns). In the rollup, building = BuildingAndIBLimit + OtherCoverageLimit and "
                "contents = ContentsAndIBLimit, as in the RMS files; new / renewal comes from the 2-digit term at the end of the policy number; dates are read as dd/mm/yyyy. "
                "Checks and hazards that need a column the rollup does not have are shown as 'not in this file', never as passed or failed."),
    ("Report date", "The ReportDate column; if the file has none, a date in its file name (20261214, 2026-12, Dec 2026)."),
    ("Grain", "One row per building: PolicyNumber + LocationNum + BuildingNum. 'Locations' on the dashboard counts these rows; 'Sites' counts distinct policy + location."),
    ("TIV", "BuildingLimit + ContentsLimit + BusinessIncomeExposure. The EDW TIV column equals this on every row of the sample; if it ever differs the Data page says so."),
    ("Premium", "PropertyPremium, summed over rows. PolicyPremium is the whole policy across all lines and repeats on every row, so it is never added up."),
    ("Rate", "Premium per $100 of TIV, the same basis as the EDW PropertyRate column."),
    ("Insurance to value", "BuildingLimit / ISO360Valuation. ISO360 of -1 or 0 means no valuation; contents-only rows (no building limit) are left out."),
    ("Geocode precision", "From the GeoCode match code: S8 = point / parcel, S5 and below = street interpolated, A / Z = area (ZIP or city centroid). Area-level points are shown on the map but flagged, and can be left out of accumulation."),
    ("Distance to coast", "Worked out from the coordinates against the Natural Earth 1:10m ocean coastline, so it is filled for every geocoded row. Bays and sounds count as coast (Galveston Bay, Puget Sound, Long Island Sound); the Great Lakes do not. Vendor figures measured to the open coast will be larger - the EDW DistanceToCoast text is kept for comparison where it is supplied."),
    ("Hazard scores", "As supplied in the EDW. A blank is 'Not scored', never low risk. Where a state has almost no scores for a hazard, its blanks are 'Not scored in this state'."),
    ("Wildfire distance", "WildFireDistanceToHighRisk is read as feet (change WILDFIRE_DISTANCE_UNIT if the vendor documents metres)."),
    ("New / renewal", "NewRenewFlag."),
    ("H6", "The Uber H3 hexagon at resolution 6 (about 36 sq km, ~3 km across) holding each building. It is the default map grid and the default area for comparing two files, and is in the downloads so areas can be joined to other data."),
    ("Accumulation", "Sum of TIV within the radius of each location (every location is tried as a centre); the table lists the largest circles that do not overlap, so no TIV is counted twice."),
]
WILDFIRE_DISTANCE_UNIT = "feet"          # feet | metres | miles


# ----------------------------------------------------------------------------------------------------------------------
# geo asset: coastline vertices and state bounding boxes
# ----------------------------------------------------------------------------------------------------------------------
_GEO = {}


def geo_asset():
    if "coast" not in _GEO:
        if not GEO_FILE.exists():
            _GEO.update(coast=None, bbox={})
        else:
            z = np.load(GEO_FILE)
            _GEO["coast"] = (z["coast_lon"].astype("float64"), z["coast_lat"].astype("float64"))
            _GEO["bbox"] = {str(k): tuple(float(x) for x in b) for k, b in zip(z["state_codes"], z["state_bbox"])}
    return _GEO


def _unit(lat, lon):
    la, lo = np.radians(lat), np.radians(lon)
    c = np.cos(la)
    return np.stack([c * np.cos(lo), c * np.sin(lo), np.sin(la)], axis=1)


def haversine_km(lat1, lon1, lat2, lon2):
    p1, p2 = np.radians(lat1), np.radians(lat2)
    a = np.sin((p2 - p1) / 2) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(np.radians(lon2 - lon1) / 2) ** 2
    return 2 * R_KM * np.arcsin(np.sqrt(np.clip(a, 0, 1)))


class _Grid:
    """Points on the unit sphere in cubic cells of side cell_km (as a chord). Every pair closer than cell_km is in neighbouring cells,
    with no projection distortion anywhere (Alaska and Hawaii included)."""
    OFFS = np.array([(i, j, k) for i in (-1, 0, 1) for j in (-1, 0, 1) for k in (-1, 0, 1)], dtype=np.int64)

    def __init__(self, xyz, cell_km):
        self.s = cell_km / R_KM
        c = np.floor(xyz / self.s).astype(np.int64)
        self.base = c.min(axis=0) - 2
        c = c - self.base
        self.dims = c.max(axis=0) + 3
        key = self._key(c)
        self.order = np.argsort(key, kind="stable")
        ks = key[self.order]
        self.ukeys, self.start, self.count = np.unique(ks, return_index=True, return_counts=True)

    def _key(self, c):
        return (c[:, 0] * self.dims[1] + c[:, 1]) * self.dims[2] + c[:, 2]

    def neighbours(self, xyz_q):
        """For each query point and each of the 27 cells around it: (query index, start, count) of grid points there."""
        c = np.floor(xyz_q / self.s).astype(np.int64) - self.base
        out_q, out_s, out_n = [], [], []
        for o in self.OFFS:
            cc = c + o
            ok = np.all((cc >= 0) & (cc < self.dims), axis=1)
            k = np.where(ok, self._key(np.where(ok[:, None], cc, 0)), -1)
            pos = np.searchsorted(self.ukeys, k)
            pos = np.clip(pos, 0, len(self.ukeys) - 1)
            hit = ok & (self.ukeys[pos] == k)
            q = np.flatnonzero(hit)
            out_q.append(q)
            out_s.append(self.start[pos[q]])
            out_n.append(self.count[pos[q]])
        return np.concatenate(out_q), np.concatenate(out_s), np.concatenate(out_n)

    def pairs(self, xyz_q, max_pairs=6_000_000):
        """Yield (query idx, grid point idx) arrays in chunks."""
        q, s, n = self.neighbours(xyz_q)
        if not len(q):
            return
        cum = np.cumsum(n)
        lo = 0
        while lo < len(q):
            hi = int(np.searchsorted(cum, (cum[lo - 1] if lo else 0) + max_pairs, side="right"))
            hi = max(hi, lo + 1)
            qq, ss, nn = q[lo:hi], s[lo:hi], n[lo:hi]
            tot = int(nn.sum())
            rep_q = np.repeat(qq, nn)
            first = np.repeat(np.cumsum(nn) - nn, nn)
            within = np.arange(tot) - first
            j = self.order[np.repeat(ss, nn) + within]
            yield rep_q, j
            lo = hi


def distance_to_coast_miles(lat, lon, cap_miles=60.0) -> np.ndarray:
    """Great-circle distance to the nearest ocean coastline vertex (vertices every ~0.75 km), in miles. Beyond cap_miles -> inf.
    NaN where the coordinates are missing or the coastline asset is not available."""
    lat, lon = np.asarray(lat, float), np.asarray(lon, float)
    out = np.full(len(lat), np.nan)
    G = geo_asset()
    ok = ~(np.isnan(lat) | np.isnan(lon))
    if G["coast"] is None or not ok.any():
        return out
    # unique sites: many buildings share a point
    pts = np.round(np.stack([lat[ok], lon[ok]], 1), 5)
    u, inv = np.unique(pts, axis=0, return_inverse=True)
    inv = inv.ravel()
    best = np.full(len(u), np.inf)
    cl_lon, cl_lat = G["coast"]
    cxyz = _unit(cl_lat, cl_lon)
    uxyz = _unit(u[:, 0], u[:, 1])
    # pass 1: fine vertices, 12 km cells -> exact within 12 km
    # pass 2: every 8th vertex (~6 km apart), cap-sized cells -> within ~3 km of the truth, enough for 5-10 / 10-25 / 25-50 bands
    for step, cell in ((1, 12.0), (8, cap_miles * KM_PER_MILE)):
        need = np.ones(len(u), bool) if step == 1 else best > 12.0
        if not need.any():
            break
        idx_need = np.flatnonzero(need)
        sub = cxyz[::step]
        g = _Grid(sub, cell)
        for qi, j in g.pairs(uxyz[idx_need]):
            dot = np.einsum("ij,ij->i", uxyz[idx_need[qi]], sub[j])
            dk = R_KM * np.arccos(np.clip(dot, -1, 1))
            np.minimum.at(best, idx_need[qi], dk)
    miles = best / KM_PER_MILE
    miles[miles > cap_miles] = np.inf
    out[np.flatnonzero(ok)] = miles[inv]
    return out


def outside_state_box(lat, lon, state, pad_deg=0.35) -> np.ndarray:
    """True where the point is outside its state's bounding box (padded). Catches flipped signs, swapped lat / lon and wrong-state geocodes."""
    G = geo_asset()
    bb = G.get("bbox") or {}
    lat, lon = np.asarray(lat, float), np.asarray(lon, float)
    st = np.asarray(state, dtype=object)
    out = np.zeros(len(lat), bool)
    for s in pd.unique(st):
        b = bb.get(str(s))
        if b is None:
            continue
        m = (st == s) & ~np.isnan(lat)
        x0, y0, x1, y1 = b
        out[m] = (lon[m] < x0 - pad_deg) | (lon[m] > x1 + pad_deg) | (lat[m] < y0 - pad_deg) | (lat[m] > y1 + pad_deg)
    return out


# ----------------------------------------------------------------------------------------------------------------------
# prepare
# ----------------------------------------------------------------------------------------------------------------------
def prepare(raw: pd.DataFrame, report_date=None, progress=None) -> pd.DataFrame:
    """The EDW extract with everything the dashboard needs, in its own column names. The index is the raw file's index; Row is the
    row number in the file (header = row 1). Raises EdwSchemaError if a required column is missing."""
    step = progress or (lambda msg, frac=None: None)
    sch = check_schema(raw)
    vc = sch["value_cols"]
    num = lambda c: _num(raw, c)  # noqa: E731
    txt = lambda c, default="Unknown": _txt(raw, c, default)  # noqa: E731
    d = pd.DataFrame(index=raw.index)
    step("Identifiers and portfolio", 0.05)
    d["Row"] = np.arange(len(raw)) + 2
    d["Policy"] = _str(txt("PolicyNumber", "")).str.strip()
    d["LocNum"] = num("LocationNum")
    d["BldgNum"] = num("BuildingNum")
    d["Site"] = d["Policy"] + "|" + d["LocNum"].fillna(-1).astype(int).astype(str)
    d["Insured"] = _str(txt("InsuredName", "")).str.strip()
    d["Address"] = _str(txt("RiskAddress", "")).str.strip()
    d["City"] = _cat(txt("RiskCity"), title=True)
    d["County"] = _cat(txt("RiskCounty"), title=True)
    d["State"] = _cat(_str(txt("RiskState")).str.strip().str.upper())
    d["ZIP"] = _cat(num("RiskZip").round().astype("Int64").astype("string").str.zfill(5).str[:5])
    d["Region"] = _cat(d["State"].astype(str).map(REGION).fillna("Unknown"))
    for lab, col in (("Profit centre", "ProfitCenterName"), ("Profit centre group", "ProfitCenterGroup"), ("Distribution", "ProfitCenterDistribution"),
                     ("Sales region", "SalesRegionName"), ("Agent region", "AgtMegaRegIonName"), ("Agent", "AgtName"), ("Underwriter", "UWName"),
                     ("UW office", "UWOfcName"), ("Company", "CompanyName"), ("Program", "ProgramName"), ("Product", "ProductType"), ("LOB", "LOB"),
                     ("Segment", "Segment"), ("Segment group", "PropertySegmentGroup"), ("Industry", "IndustryGrouping"), ("Size", "SmallMiddle"),
                     ("System", "System"), ("Source", "PolicySource"), ("Occupancy", "PropertyClassCodeDescription"), ("Risk type", "RiskType")):
        d[lab] = _cat(txt(col))
    if "NewRenewFlag" in raw.columns:
        nr = _str(txt("NewRenewFlag")).str.strip().str.title()
        nr = nr.where(nr.isin(["New", "Renewal"]), "Unknown")
    else:                                                    # the rollup has no flag: the 2-digit term at the end of the policy number (00 = new)
        term = pd.to_numeric(d["Policy"].str[-2:].where(d["Policy"].str[-2:].str.fullmatch(r"\d{2}")), errors="coerce")
        nr = pd.Series(np.where(term.isna(), "Unknown", np.where(term == 0, "New", "Renewal")), index=raw.index)
    d["Business"] = _cat(nr, ["New", "Renewal", "Unknown"])
    rd = pd.to_datetime(report_date) if report_date is not None else (_dates(raw["ReportDate"]).max() if "ReportDate" in raw.columns else pd.NaT)
    d.attrs["report_date"] = None if pd.isna(rd) else pd.Timestamp(rd)
    d.attrs["report_date_source"] = "given" if report_date is not None else ("ReportDate column" if not pd.isna(rd) else "")
    d.attrs["layout"] = sch["layout"]
    eff, exp = _dates(txt("PolicyEffDate", None)), _dates(txt("PolicyExpDate", None))
    d["Effective"], d["Expiry"] = eff, exp
    d["Expiry month"] = _cat(exp.dt.strftime("%Y-%m"))

    # ---- values ----------------------------------------------------------------------------------------------------------
    step("Values and valuation", 0.15)
    d["Building"] = sum(num(c).fillna(0) for c in sch["building_cols"])
    d["Contents"] = num(vc["ContentsLimit"]).fillna(0)
    d["BI"] = num(vc["BusinessIncomeExposure"]).fillna(0)
    d["TIV"] = d["Building"] + d["Contents"] + d["BI"]
    d["EDW TIV"] = num("TIV")
    d["Premium"] = num("PropertyPremium").fillna(0)
    d["TIV band"] = _band(d["TIV"].where(d["TIV"] > 0), TIV_EDGES, TIV_LABELS, "No value")
    iso = num("ISO360Valuation")
    iso = iso.where(iso > 0)
    d["ISO360"] = iso
    itv = d["Building"].where(d["Building"] > 0) / iso
    d["ITV"] = itv
    d["ITV band"] = _band(itv, ITV_EDGES, ITV_LABELS, "No valuation")
    prior = num("PriorTermBuildingLimit")
    d["Building change"] = np.where(prior > 0, d["Building"] / prior - 1, np.nan)
    d["OrdLaw"] = num("OrdinanceOrLawTotalLimit").fillna(0)
    d["BI value"] = num("BI_Value")

    # ---- COPE ------------------------------------------------------------------------------------------------------------
    step("Construction, occupancy, protection", 0.25)
    now_year = (d.attrs["report_date"] or pd.Timestamp.now()).year
    d["Construction"] = _cat(txt("ConstructionDescription"))
    yb_raw = num("YearBuilt")
    d["YearBuilt raw"] = yb_raw
    yb = yb_raw.where((yb_raw >= 1700) & (yb_raw <= now_year + 1))
    d["YearBuilt"] = yb
    d["Year built"] = _band(yb, YB_EDGES, YB_LABELS)
    sto_raw = num("NumberOfStories")
    sto = sto_raw.where((sto_raw > 0) & (sto_raw <= 120))
    d["Stories n"] = sto
    d["Stories"] = _band(sto, STORY_EDGES, STORY_LABELS)
    area_raw = num("BuildingArea")
    area = area_raw.where(area_raw > 0)
    d["Area"] = area
    d["Floor area"] = _band(area, AREA_EDGES, AREA_LABELS)
    d["Value per sq ft"] = d["Building"].where(d["Building"] > 0) / area
    d["Sprinklered"] = _cat(_yn(txt("Sprinklered", None)), ["Y", "N", "Unknown"])
    ppc = num("ProtectionClass")
    d["PPC"] = _cat(ppc.where(ppc.between(1, 10)).round().astype("Int64").astype("string"), [str(i) for i in range(1, 11)] + ["Unknown"])
    d["BCEG"] = _cat(txt("BCEG"))
    roof = num("YearRoofingUpdated")
    roof = roof.where(roof >= 1800)
    base_year = roof.fillna(yb)
    d["Roof age"] = _band(now_year - base_year, ROOF_EDGES, ROOF_LABELS)

    # ---- cover and terms ---------------------------------------------------------------------------------------------------
    step("Cover and deductibles", 0.35)
    d["EQ cover"] = _cat(_yn(txt("EarthquakeCoverage", None)).replace({"Y": "Covered", "N": "Not covered"}), ["Covered", "Not covered", "Unknown"])
    d["Flood cover"] = _cat(_yn(txt("FloodCoverage", None)).replace({"Y": "Covered", "N": "Not covered"}), ["Covered", "Not covered", "Unknown"])
    d["Wind cover"] = _cat(_yn(txt("WindHailExcluded", None)).replace({"Y": "Excluded", "N": "Covered"}), ["Covered", "Excluded", "Unknown"])
    d["Terror cover"] = _cat(_yn(txt("Terrorism", None)).replace({"Y": "Covered", "N": "Not covered"}), ["Covered", "Not covered", "Unknown"])
    d["EQ limit"], d["Flood limit"] = num("EQTotalLimit"), num("FloodLimit")
    ded = num("Deductible")
    d["Deductible"] = _band(ded, DED_EDGES, DED_LABELS)
    whp = num("WindHailDeductiblePercent")
    whp = whp.where(whp > 0)
    whp = whp.where(whp < 1, whp / 100)                  # 2 -> 2%
    d["Wind ded %"] = whp
    wha = num("WindHailDeductibleAmount")
    lab = np.where(d["Wind cover"].astype(str) == "Excluded", "Wind excluded",
                   np.where(whp.notna(), (whp * 100).round(1).map(lambda v: f"{v:g}%"), np.where(wha > 0, "Flat amount", "AOP deductible")))
    pcts = sorted({x for x in lab if x.endswith("%")}, key=lambda x: float(x[:-1]))
    d["Wind deductible"] = pd.Categorical(lab, categories=["Wind excluded", "AOP deductible", "Flat amount"] + pcts, ordered=True)
    g = _str(txt("WindHailDedGuidance", None)).str.strip()
    gnum = pd.to_numeric(g.str.extract(r"^(\d)")[0], errors="coerce")
    d["Wind tier n"] = gnum
    order = sorted({x for x in g if re.match(r"^\d", x)}, key=lambda x: int(x[0]))
    d["Wind tier"] = _cat(g.where(gnum.notna(), "Unknown"), order + ["Unknown"])
    d["Wind action"] = _yn(txt("WindHailActionNeeded", None)).to_numpy() == "Y"
    d["AOP action"] = _yn(txt("AOPActionNeeded", None)).to_numpy() == "Y"
    d["Wind ded proposed"] = _str(txt("WindHailDedProposed", None))
    d["AOP ded proposed"] = num("NewAOPD")
    d["AOP ded"] = ded

    # ---- coordinates and geocode -------------------------------------------------------------------------------------------
    step("Coordinates and geocode precision", 0.45)
    lat, lon = num("Latitude"), num("Longitude")
    zero = (lat.fillna(0) == 0) & (lon.fillna(0) == 0)
    valid = lat.between(-90, 90) & lon.between(-180, 180) & ~zero
    d["Lat"], d["Lon"] = lat.where(valid), lon.where(valid)
    d["Has coords"] = valid.to_numpy()
    code = _str(txt("GeoCode", None)).str.strip().str.upper()
    tier = pd.Series("No match code", index=raw.index, dtype=object)
    for pat, lab_ in reversed(GEOCODE_TIERS):
        tier = tier.mask(code.str.match(pat), lab_)
    tier = tier.mask(~valid, "No coordinates")
    d["Geocode"] = pd.Categorical(tier, categories=GEO_ORDER, ordered=True)
    d["GeoCode raw"] = code
    d["Coarse geocode"] = tier.isin(COARSE_TIERS).to_numpy()
    d["Outside state"] = outside_state_box(d["Lat"].to_numpy(), d["Lon"].to_numpy(), d["State"].astype(str).to_numpy()) & valid.to_numpy()
    rl = (d["Lat"].round(5).astype(str) + "," + d["Lon"].round(5).astype(str)).where(valid)
    sites_at_point = d.assign(_p=rl).dropna(subset=["_p"]).groupby("_p")["Site"].nunique()
    d["Sites at point"] = rl.map(sites_at_point).fillna(0).astype(int)
    d["H6"] = cell_ids(d["Lat"].to_numpy(), d["Lon"].to_numpy(), 6)

    # ---- hazards -------------------------------------------------------------------------------------------------------------
    step("Distance to coast", 0.55)
    dc = distance_to_coast_miles(d["Lat"].to_numpy(), d["Lon"].to_numpy())
    d["Coast miles"] = dc
    d["Coast band"] = _band(np.where(np.isinf(dc), 1e9, dc), COAST_EDGES, COAST_LABELS)
    d["EDW coast miles"] = _parse_miles(txt("DistanceToCoast", None))
    d["Gulf / Atlantic / HI"] = d["State"].astype(str).isin(GULF_ATLANTIC).to_numpy()

    step("Hazard scores", 0.75)
    st_ = d["State"].astype(str)
    for key, (label, col, kind) in HAZARDS.items():
        v = num(col)
        d[f"hz_{key}"] = v
        scored_share = v.notna().groupby(st_).mean()
        not_in_state = st_.map(scored_share).fillna(0).to_numpy() < 0.05
        status = np.where(v.notna(), "Scored", np.where(not_in_state, "Not scored in this state", "Missing"))
        if not v.notna().any():
            status = np.full(len(v), "Not supplied in this file")
        d[f"hz_{key}_status"] = pd.Categorical(status, categories=HZ_STATUS, ordered=True)
        if kind == "score":
            d[f"hz_{key}_band"] = _band(v, SCORE_EDGES, SCORE_LABELS, "Not scored")
    d["Wildfire level"] = _cat(num("WildFireRiskLevel").round().astype("Int64").astype("string"))
    d["Wildfire description"] = _cat(txt("WildFireRiskDescription"))
    wfd = num("WildFireDistanceToHighRisk")
    wfd_mi = wfd / {"feet": 5280.0, "metres": 1609.344, "miles": 1.0}[WILDFIRE_DISTANCE_UNIT]
    d["Wildfire distance miles"] = wfd_mi
    d["Wildfire distance"] = _band(wfd_mi, WFD_EDGES, WFD_LABELS, "Not supplied")
    d["Flood zone"] = _cat(txt("FloodZone"))
    d["Claims"] = num("ClaimCount").fillna(0)
    d["Incurred"] = num("TotalIncurredAmount").fillna(0)

    # ---- data quality -----------------------------------------------------------------------------------------------------
    step("Data quality checks", 0.88)
    raw_flags = {"stories_group_mangled": _excel_mangled(_txt(raw, "NumberOfStoriesGrouping", None)) | _excel_mangled(_txt(raw, "BuildingAreaGrouping", None)) |
                                          _excel_mangled(_txt(raw, "YearBuiltGrouping", None)) | _excel_mangled(_txt(raw, "TIVBand", None))}
    not_checked = []
    for r in DQ_RULES:
        if any(c not in raw.columns for c in r.needs):
            d[r.col] = np.zeros(len(d), dtype=bool)
            not_checked.append(r.id)
        else:
            d[r.col] = np.asarray(r.fn(d, raw, raw_flags), dtype=bool)
    d.attrs["dq_not_checked"] = not_checked
    w = np.zeros(len(d))
    for r in DQ_RULES:
        w += d[r.col].to_numpy() * SEV_WEIGHT[r.severity]
    d["DQ score"] = np.clip(100 - w, 0, 100)
    d["DQ issues"] = sum(d[r.col].to_numpy().astype(int) for r in DQ_RULES)
    d["DQ band"] = pd.Categorical(np.select([d["DQ score"] >= 90, d["DQ score"] >= 70, d["DQ score"] >= 50], ["Good (90+)", "Fair (70-89)", "Poor (50-69)"], "Very poor (<50)"),
                                  categories=["Good (90+)", "Fair (70-89)", "Poor (50-69)", "Very poor (<50)"], ordered=True)
    d.attrs["schema_notes"] = sch["notes"]
    step("Done", 1.0)
    return d


# ----------------------------------------------------------------------------------------------------------------------
# data quality rules
# ----------------------------------------------------------------------------------------------------------------------
SEV_WEIGHT = {"Critical": 40, "Major": 15, "Minor": 5}
SEV_ORDER = ["Critical", "Major", "Minor"]


@dataclass(frozen=True)
class Rule:
    id: str
    area: str
    severity: str
    title: str
    why: str
    fn: object
    needs: tuple = ()           # EDW columns the check reads: when the file does not have them the check is 'not in the file', not a failure

    @property
    def col(self):
        return "dq_" + self.id


def _dup_keys(d, raw, f):
    k = d["Policy"] + "|" + d["LocNum"].astype(str) + "|" + d["BldgNum"].astype(str)
    return k.duplicated(keep=False).to_numpy()


DQ_RULES = [
    # location - these move a location in the cat model
    Rule("G01", "Location", "Critical", "No usable coordinates", "Missing, 0,0 or out of range. The location cannot be mapped, accumulated or given a distance to coast.", lambda d, r, f: ~d["Has coords"].to_numpy()),
    Rule("G02", "Location", "Critical", "Coordinates outside the risk state", "Outside the state's bounding box - usually a flipped sign, swapped latitude / longitude or a wrong-state geocode.", lambda d, r, f: d["Outside state"].to_numpy()),
    Rule("G03", "Location", "Major", "Area-level geocode (ZIP / city centroid)", "Hazard and accumulation are worked out at a centroid, not at the building. Coastal and wildfire scores can be badly wrong.", lambda d, r, f: (d["Geocode"].astype(str) == "Area (ZIP / city)").to_numpy(), needs=('GeoCode',)),
    Rule("G04", "Location", "Minor", "No geocode match code", "Precision unknown.", lambda d, r, f: (d["Geocode"].astype(str) == "No match code").to_numpy(), needs=('GeoCode',)),
    Rule("G05", "Location", "Major", "Point shared by 5+ different sites", "Several separate sites at exactly the same point - typically a centroid pile-up that creates a false accumulation.", lambda d, r, f: (d["Sites at point"] >= 5).to_numpy()),
    # values
    Rule("V01", "Values", "Critical", "No TIV", "Building, contents and BI are all zero or blank.", lambda d, r, f: (d["TIV"] <= 0).to_numpy()),
    Rule("V02", "Values", "Major", "Insurance to value under 60%", "Building limit well below the ISO360 replacement cost - underinsurance that understates the modelled loss.", lambda d, r, f: (d["ITV"] < 0.6).to_numpy(), needs=('ISO360Valuation',)),
    Rule("V03", "Values", "Minor", "Insurance to value over 150%", "Building limit far above the ISO360 replacement cost - an over-stated value or a wrong valuation.", lambda d, r, f: (d["ITV"] > 1.5).to_numpy(), needs=('ISO360Valuation',)),
    Rule("V04", "Values", "Minor", "No ISO360 valuation", "ISO360Valuation is -1, 0 or blank on a row with a building limit, so insurance to value cannot be checked.", lambda d, r, f: (d["Building"] > 0).to_numpy() & d["ISO360"].isna().to_numpy(), needs=('ISO360Valuation',)),
    Rule("V05", "Values", "Major", "Building value per sq ft implausible", "Under $20 or over $2,000 per sq ft: the floor area or the building limit is wrong.", lambda d, r, f: ((d["Value per sq ft"] < 20) | (d["Value per sq ft"] > 2000)).to_numpy(), needs=('BuildingArea',)),
    Rule("V06", "Values", "Major", "Ordinance or law limit over 1.5x TIV", "Almost always a percentage written as an amount (e.g. 100x the TIV).", lambda d, r, f: ((d["OrdLaw"] > 1.5 * d["TIV"]) & (d["TIV"] > 0)).to_numpy(), needs=('OrdinanceOrLawTotalLimit',)),
    Rule("V07", "Values", "Minor", "Placeholder value", "BI value of exactly 1, or ISO360 of 1 - a placeholder, not a value.", lambda d, r, f: ((d["BI value"] == 1) | (_num(r, "ISO360Valuation") == 1)).to_numpy(), needs=('BI_Value',)),
    Rule("V08", "Values", "Minor", "Rate outside 0.01-5 per $100", "Premium per $100 TIV is implausible - premium or TIV is wrong (or the row is a minimum premium).", lambda d, r, f: ((d["TIV"] > 0) & ((d["Premium"] / d["TIV"] * 100 < 0.01) | (d["Premium"] / d["TIV"] * 100 > 5))).to_numpy(), needs=('PropertyPremium',)),
    # building characteristics
    Rule("C01", "Building", "Major", "Construction unknown", "No construction class - the cat model falls back to an unknown vulnerability curve.", lambda d, r, f: (d["Construction"].astype(str) == "Unknown").to_numpy(), needs=('ConstructionDescription',)),
    Rule("C02", "Building", "Major", "Year built unknown or impossible", "Blank, 0, before 1700 or in the future.", lambda d, r, f: d["YearBuilt"].isna().to_numpy(), needs=('YearBuilt',)),
    Rule("C03", "Building", "Minor", "Number of stories unknown", "Blank, 0 or over 120.", lambda d, r, f: d["Stories n"].isna().to_numpy(), needs=('NumberOfStories',)),
    Rule("C04", "Building", "Minor", "Floor area unknown", "Blank or 0.", lambda d, r, f: d["Area"].isna().to_numpy() & (d["Building"] > 0).to_numpy(), needs=('BuildingArea',)),
    Rule("C05", "Building", "Minor", "Sprinkler status unknown", "Sprinklered is blank.", lambda d, r, f: (d["Sprinklered"].astype(str) == "Unknown").to_numpy(), needs=('Sprinklered',)),
    Rule("C06", "Building", "Minor", "Occupancy unknown", "No class code description.", lambda d, r, f: (d["Occupancy"].astype(str) == "Unknown").to_numpy(), needs=('PropertyClassCodeDescription',)),
    Rule("C07", "Building", "Minor", "Floor area under 100 sq ft per storey", "Area / stories is implausibly small.", lambda d, r, f: ((d["Area"] / d["Stories n"]) < 100).to_numpy(), needs=('BuildingArea', 'NumberOfStories')),
    Rule("C08", "Building", "Minor", "Roof updated before the building was built", "YearRoofingUpdated is earlier than YearBuilt.", lambda d, r, f: (_num(r, "YearRoofingUpdated") < d["YearBuilt"]).to_numpy(), needs=('YearRoofingUpdated', 'YearBuilt')),
    # records
    Rule("R01", "Record", "Critical", "Policy + location + building repeated", "The same building appears twice: TIV is double counted.", _dup_keys),
    Rule("R02", "Record", "Major", "Expiry not after inception", "Policy dates are missing or the wrong way round.", lambda d, r, f: (d["Effective"].isna() | d["Expiry"].isna() | (d["Expiry"] <= d["Effective"])).to_numpy(), needs=('PolicyEffDate', 'PolicyExpDate')),
    Rule("R03", "Record", "Minor", "Band text turned into a date by Excel", "A grouping column (e.g. stories '5-10') holds a date - the file has been through Excel.", lambda d, r, f: f["stories_group_mangled"]),
    Rule("R04", "Record", "Minor", "Policy expired at the report date", "In the extract but expired before ReportDate.", lambda d, r, f: (d["Expiry"] < (d.attrs.get("report_date") or pd.Timestamp.max)).to_numpy(), needs=('PolicyExpDate',)),
]
RULE_BY_ID = {r.id: r for r in DQ_RULES}


def dq_summary(d: pd.DataFrame) -> pd.DataFrame:
    """One row per rule: rows, % of rows, TIV affected, % of TIV, policies."""
    tot, n = float(d["TIV"].sum()) or 1.0, max(len(d), 1)
    skip = set(d.attrs.get("dq_not_checked", []))
    rows = []
    for r in DQ_RULES:
        m = d[r.col].to_numpy()
        k = int(m.sum())
        tv = float(d.loc[m, "TIV"].sum())
        rows.append({"ID": r.id, "Area": r.area, "Severity": r.severity, "Check": r.title, "Rows": k, "% of rows": k / n * 100, "TIV affected": tv,
                     "% of TIV": tv / tot * 100, "Policies": int(d.loc[m, "Policy"].nunique()),
                     "Status": "Not in this file" if r.id in skip else ("Fails" if k else "Passes"), "Why it matters": r.why})
    out = pd.DataFrame(rows)
    out["_s"] = out["Severity"].map({s: i for i, s in enumerate(SEV_ORDER)})
    return out.sort_values(["_s", "TIV affected"], ascending=[True, False]).drop(columns="_s").reset_index(drop=True)


def dq_by(d: pd.DataFrame, by: str, rules=None) -> pd.DataFrame:
    """DQ by a dimension (agent, underwriter, system ...): rows, TIV, average score, % of TIV with a critical / any issue."""
    rules = rules or DQ_RULES
    crit = np.zeros(len(d), bool)
    anyi = np.zeros(len(d), bool)
    for r in rules:
        m = d[r.col].to_numpy()
        anyi |= m
        if r.severity == "Critical":
            crit |= m
    x = pd.DataFrame({by: d[by].astype(str), "TIV": d["TIV"], "score_tiv": d["DQ score"] * d["TIV"], "crit_tiv": d["TIV"] * crit, "any_tiv": d["TIV"] * anyi, "Rows": 1})
    g = x.groupby(by).sum(numeric_only=True)
    g["Avg DQ score (TIV-weighted)"] = g["score_tiv"] / g["TIV"].where(g["TIV"] > 0)
    g["% TIV with a critical issue"] = g["crit_tiv"] / g["TIV"].where(g["TIV"] > 0) * 100
    g["% TIV with any issue"] = g["any_tiv"] / g["TIV"].where(g["TIV"] > 0) * 100
    return g.drop(columns=["score_tiv", "crit_tiv", "any_tiv"]).sort_values("TIV", ascending=False).reset_index()


def fix_list(d: pd.DataFrame, rule_ids=None, n=None) -> pd.DataFrame:
    """Rows with issues, worst first (critical, then by TIV), with the failed checks spelled out - for the file to send back."""
    ids = rule_ids or [r.id for r in DQ_RULES]
    cols = [RULE_BY_ID[i].col for i in ids]
    m = d[cols].any(axis=1).to_numpy()
    x = d.loc[m]
    names = np.full(len(x), "", dtype=object)
    for i in ids:
        r = RULE_BY_ID[i]
        hit = x[r.col].to_numpy()
        names = np.where(hit, np.where(names == "", r.id + " " + r.title, names + "; " + r.id + " " + r.title), names)
    crit = x[[RULE_BY_ID[i].col for i in ids if RULE_BY_ID[i].severity == "Critical"]].any(axis=1).to_numpy() if any(RULE_BY_ID[i].severity == "Critical" for i in ids) else np.zeros(len(x), bool)
    out = pd.DataFrame({"EDW row": x["Row"], "Policy": x["Policy"], "Location": x["LocNum"], "Building": x["BldgNum"], "Insured": x["Insured"], "Address": x["Address"],
                        "City": x["City"].astype(str), "State": x["State"].astype(str), "H6": x["H6"], "Agent": x["Agent"].astype(str), "Underwriter": x["Underwriter"].astype(str),
                        "TIV": x["TIV"], "DQ score": x["DQ score"], "Critical": crit, "Issues": names})
    out = out.sort_values(["Critical", "TIV"], ascending=[False, False]).reset_index(drop=True)
    return out.head(n) if n else out


# ----------------------------------------------------------------------------------------------------------------------
# filters and summaries
# ----------------------------------------------------------------------------------------------------------------------
FILTER_DIMS = ["Profit centre", "Sales region", "Distribution", "State", "Product", "LOB", "Segment", "Company", "Business", "Construction", "TIV band",
               "Geocode", "Coast band", "Underwriter", "Agent"]
DIMENSIONS = ["Profit centre", "Profit centre group", "Distribution", "Sales region", "Agent region", "Region", "State", "County", "City", "ZIP",
              "Company", "Program", "Product", "LOB", "Segment", "Segment group", "Industry", "Size", "Business", "System", "Source", "Underwriter", "UW office",
              "Agent", "Occupancy", "Risk type", "Construction", "Year built", "Stories", "Floor area", "Sprinklered", "PPC", "BCEG", "Roof age", "TIV band",
              "ITV band", "Deductible", "Wind deductible", "Wind tier", "EQ cover", "Flood cover", "Wind cover", "Terror cover", "Geocode", "Coast band",
              "Wildfire distance", "Wildfire description", "hz_wildfire_band", "hz_hail_band", "hz_tornado_band", "hz_slw_band", "hz_crime_band", "DQ band", "Expiry month"]
DIM_LABEL = {"hz_wildfire_band": "Wildfire score", "hz_hail_band": "Hail score", "hz_tornado_band": "Tornado score", "hz_slw_band": "Straight-line wind score",
             "hz_crime_band": "Violent crime score", "Coast band": "Distance to coast", "Wind tier": "Wind deductible guidance tier"}
ORDERED_DIMS = {c for c in DIMENSIONS if c in ("Year built", "Stories", "Floor area", "Roof age", "TIV band", "ITV band", "Deductible", "Wind deductible", "Wind tier",
                                               "Geocode", "Coast band", "Wildfire distance", "DQ band", "Expiry month", "Business", "PPC", "Sprinklered") or c.startswith("hz_")}


def filter_mask(d: pd.DataFrame, f: dict) -> np.ndarray:
    """f: {dimension: [values], 'text': 'abc', 'tiv': (lo, hi), 'cover': [..], 'precise_only': bool, 'dq_issue': [rule ids]}. Empty means no filter."""
    m = np.ones(len(d), dtype=bool)
    for k, sel in f.items():
        if k in d.columns and sel and isinstance(sel, (list, tuple, set)) and k not in ("tiv",):
            col = d[k]
            m &= (col.isin([str(s) for s in sel]) if str(col.dtype) == "category" else col.astype(str).isin([str(s) for s in sel])).to_numpy()
    t = (f.get("text") or "").strip()
    if t:
        m &= (d["Policy"].str.contains(t, case=False, regex=False) | d["Insured"].str.contains(t, case=False, regex=False) |
              d["Address"].str.contains(t, case=False, regex=False)).to_numpy()
    if f.get("tiv"):
        lo, hi = f["tiv"]
        m &= ((d["TIV"] >= lo) & (d["TIV"] <= hi)).to_numpy()
    if f.get("precise_only"):
        m &= ~d["Coarse geocode"].to_numpy()
    for rid in f.get("dq_issue") or []:
        m &= d[RULE_BY_ID[rid].col].to_numpy()
    return m


def describe_filters(f: dict) -> str:
    bits = []
    for k, v in f.items():
        if not v:
            continue
        if isinstance(v, (list, tuple, set)) and k not in ("tiv",):
            v = list(v)
            bits.append(f"{DIM_LABEL.get(k, k)}: {', '.join(map(str, v[:3]))}{' +' + str(len(v) - 3) if len(v) > 3 else ''}")
        elif k == "tiv":
            bits.append(f"TIV {fmt_money(v[0])}-{fmt_money(v[1])}")
        elif k == "text":
            bits.append(f"search '{v}'")
        elif k == "precise_only":
            bits.append("street / point geocodes only")
    return "; ".join(bits) or "Whole file"


def totals(d: pd.DataFrame) -> dict:
    n = len(d)
    if not n:
        return dict(locations=0, sites=0, policies=0, tiv=0.0, premium=0.0, rate=0.0, avg=0.0, coords=0.0, precise=0.0, dq=0.0, largest=0.0)
    tiv, prem = float(d["TIV"].sum()), float(d["Premium"].sum())
    return dict(locations=n, sites=int(d["Site"].nunique()), policies=int(d["Policy"].nunique()), tiv=tiv, premium=prem,
                rate=prem / tiv * 100 if tiv else 0.0, avg=tiv / n, coords=float(d["Has coords"].mean() * 100),
                precise=float(d.loc[~d["Coarse geocode"], "TIV"].sum() / tiv * 100) if tiv else 0.0,
                dq=float((d["DQ score"] * d["TIV"]).sum() / tiv) if tiv else float(d["DQ score"].mean()), largest=float(d["TIV"].max()),
                building=float(d["Building"].sum()), contents=float(d["Contents"].sum()), bi=float(d["BI"].sum()))


def summarize(d: pd.DataFrame, by, total_tiv=None) -> pd.DataFrame:
    """Per group: Locations, Policies, TIV, % of TIV, Premium, Rate per $100, Avg TIV, Avg DQ score."""
    by = [by] if isinstance(by, str) else list(by)
    cols = by + ["Locations", "Policies", "TIV", "% of TIV", "Premium", "Rate per $100", "Avg TIV", "DQ score"]
    if not len(d):
        return pd.DataFrame(columns=cols)
    x = d[by + ["TIV", "Premium", "Policy"]].copy()
    x["_dq"] = d["DQ score"] * d["TIV"]
    g = x.groupby(by, observed=True, sort=True)
    out = g.agg(Locations=("TIV", "size"), TIV=("TIV", "sum"), Premium=("Premium", "sum"), _dq=("_dq", "sum"), Policies=("Policy", "nunique")).reset_index()
    tot = float(d["TIV"].sum() if total_tiv is None else total_tiv) or 1.0
    out["% of TIV"] = out["TIV"] / tot * 100
    out["Rate per $100"] = np.where(out["TIV"] > 0, out["Premium"] / out["TIV"].where(out["TIV"] > 0) * 100, np.nan)
    out["Avg TIV"] = out["TIV"] / out["Locations"]
    out["DQ score"] = out["_dq"] / out["TIV"].where(out["TIV"] > 0)
    for c in by:
        if str(out[c].dtype) == "category":
            out[c] = out[c].astype(str)
    return out[cols]


def top_n(summary: pd.DataFrame, by: str, measure="TIV", n=15, other="All others") -> pd.DataFrame:
    s = summary.sort_values(measure, ascending=False)
    if len(s) <= n:
        return s.reset_index(drop=True)
    head, tail = s.head(n), s.iloc[n:]
    row = {by: other, "Locations": tail["Locations"].sum(), "Policies": tail["Policies"].sum(), "TIV": tail["TIV"].sum(), "Premium": tail["Premium"].sum(),
           "% of TIV": tail["% of TIV"].sum()}
    row["Rate per $100"] = row["Premium"] / row["TIV"] * 100 if row["TIV"] else np.nan
    row["Avg TIV"] = row["TIV"] / row["Locations"] if row["Locations"] else np.nan
    row["DQ score"] = (tail["DQ score"] * tail["TIV"]).sum() / row["TIV"] if row["TIV"] else np.nan
    return pd.concat([head, pd.DataFrame([row])], ignore_index=True)


def pivot(d: pd.DataFrame, rows: str, cols: str, measure="TIV") -> pd.DataFrame:
    if measure == "Locations":
        g = d.groupby([rows, cols], observed=True).size()
    elif measure == "Policies":
        g = d.groupby([rows, cols], observed=True)["Policy"].nunique()
    else:
        g = d.groupby([rows, cols], observed=True)[measure].sum()
    m = g.unstack(cols, fill_value=0)
    if cols not in ORDERED_DIMS:
        m = m[m.sum().sort_values(ascending=False).index]
    if rows not in ORDERED_DIMS:
        m = m.loc[m.sum(axis=1).sort_values(ascending=False).index]
    m.columns = [str(c) for c in m.columns]
    m.index = m.index.astype(str)
    m["Total"] = m.sum(axis=1)
    m.loc["Total"] = m.sum(axis=0)
    return m.rename_axis(DIM_LABEL.get(rows, rows)).reset_index()


def location_table(d: pd.DataFrame, n=50, sort="TIV") -> pd.DataFrame:
    cols = ["Row", "Policy", "LocNum", "BldgNum", "Insured", "Address", "City", "State", "H6", "Construction", "Year built", "Occupancy", "Geocode", "Coast miles",
            "hz_wildfire", "hz_hail", "hz_tornado", "TIV", "Premium", "DQ score"]
    t = d.nlargest(n, sort)[cols].copy()
    for c in ("City", "State", "Construction", "Year built", "Occupancy", "Geocode"):
        t[c] = t[c].astype(str)
    t["Coast miles"] = t["Coast miles"].replace(np.inf, np.nan)
    return t.rename(columns={"Row": "EDW row", "LocNum": "Loc", "BldgNum": "Bldg", "hz_wildfire": "Wildfire", "hz_hail": "Hail", "hz_tornado": "Tornado",
                             "Coast miles": "Coast (mi)", "H6": "H3 cell (res 6)"}).reset_index(drop=True)


def policy_table(d: pd.DataFrame, n=50) -> pd.DataFrame:
    g = d.groupby("Policy").agg(Insured=("Insured", "first"), Locations=("TIV", "size"), Sites=("Site", "nunique"), States=("State", "nunique"), TIV=("TIV", "sum"),
                                Premium=("Premium", "sum"), Largest=("TIV", "max"))
    g = g.sort_values("TIV", ascending=False).head(n).reset_index()
    first = d.drop_duplicates("Policy").set_index("Policy")
    for c in ("Product", "Profit centre", "Business", "Underwriter"):
        g[c] = g["Policy"].map(first[c].astype(str))
    g["Rate per $100"] = g["Premium"] / g["TIV"].where(g["TIV"] > 0) * 100
    return g


def concentration(d: pd.DataFrame) -> dict:
    if not len(d) or d["TIV"].sum() <= 0:
        return {}
    tot = float(d["TIV"].sum())
    pol = d.groupby("Policy")["TIV"].sum().sort_values(ascending=False)
    st = d.groupby("State", observed=True)["TIV"].sum().sort_values(ascending=False)
    sh = st / tot
    co = d.groupby(["County", "State"], observed=True)["TIV"].sum().sort_values(ascending=False)
    return {"top10_policies_pct": float(pol.head(10).sum() / tot * 100), "top_state": str(st.index[0]), "top_state_pct": float(sh.iloc[0] * 100),
            "top5_states_pct": float(st.head(5).sum() / tot * 100), "hhi_states": float((sh ** 2).sum() * 1e4),
            "top_county": f"{co.index[0][0]}, {co.index[0][1]}", "top_county_tiv": float(co.iloc[0]), "states": int((st > 0).sum())}


def hazard_overview(d: pd.DataFrame) -> pd.DataFrame:
    """One row per hazard: % of TIV scored, missing, not scored in state; TIV-weighted average where scored; TIV in the top band."""
    tot = float(d["TIV"].sum()) or 1.0
    rows = []
    for key, (label, col, kind) in HAZARDS.items():
        v, s = d[f"hz_{key}"], d[f"hz_{key}_status"].astype(str)
        sc = s == "Scored"
        tv = d["TIV"]
        rows.append({"Hazard": label, "EDW column": col, "% TIV scored": tv[sc].sum() / tot * 100, "% TIV missing": tv[s == "Missing"].sum() / tot * 100,
                     "% TIV not scored in state": tv[s == "Not scored in this state"].sum() / tot * 100,
                     "Supplied in file": bool((s != "Not supplied in this file").any()),
                     "Avg score (TIV-weighted)": float((v[sc] * tv[sc]).sum() / tv[sc].sum()) if tv[sc].sum() > 0 else np.nan,
                     "TIV score 81+": float(tv[sc & (v > 80)].sum()) if kind == "score" else np.nan})
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------------------------------------------------
# accumulation
# ----------------------------------------------------------------------------------------------------------------------
def _sites(d: pd.DataFrame, exclude_coarse=False):
    """Unique points with summed TIV (stacked buildings collapse to one point)."""
    x = d[d["Has coords"]]
    if exclude_coarse:
        x = x[~x["Coarse geocode"]]
    if not len(x):
        return None, None
    key = np.round(x["Lat"].to_numpy(), 6) * 1e3 + np.round(x["Lon"].to_numpy(), 6)
    k = pd.DataFrame({"lat": x["Lat"].to_numpy(), "lon": x["Lon"].to_numpy(), "TIV": x["TIV"].to_numpy(), "k": key})
    g = k.groupby("k", sort=False).agg(lat=("lat", "first"), lon=("lon", "first"), TIV=("TIV", "sum"))
    inv = pd.Series(np.arange(len(g)), index=g.index).reindex(key).to_numpy()
    return g.reset_index(drop=True), (x.index, inv)


def accumulate(d: pd.DataFrame, radius_km: float = 0.25, top: int = 20, exclude_coarse=False) -> pd.DataFrame:
    """The largest circles of the radius, centred on a location, that do not overlap (centres at least 2 x radius apart, so no TIV is
    counted twice). Columns: rank, lat, lon, TIV, Locations, Policies, Sites, Top insured, Top policy, Coarse TIV %, State, City."""
    sites, back = _sites(d, exclude_coarse)
    cols = ["Rank", "lat", "lon", "TIV", "Locations", "Policies", "Top insured", "Top policy", "% coarse geocode", "City", "State"]
    if sites is None:
        return pd.DataFrame(columns=cols)
    xyz = _unit(sites["lat"].to_numpy(), sites["lon"].to_numpy())
    w = sites["TIV"].to_numpy()
    sums = np.zeros(len(sites))
    g = _Grid(xyz, radius_km)
    chord = 2 * np.sin(radius_km / R_KM / 2)
    for qi, j in g.pairs(xyz):
        dd = xyz[qi] - xyz[j]
        hit = np.einsum("ij,ij->i", dd, dd) <= chord * chord
        sums += np.bincount(qi[hit], weights=w[j[hit]], minlength=len(sites))
    order = np.argsort(-sums, kind="stable")
    chosen = []
    min_chord = 2 * np.sin(2 * radius_km / R_KM / 2)
    for i in order:
        if len(chosen) >= top or sums[i] <= 0:
            break
        if chosen:
            dd = xyz[chosen] - xyz[i]
            if (np.einsum("ij,ij->i", dd, dd) < min_chord * min_chord).any():
                continue
        chosen.append(i)
    rows = []
    for rank, i in enumerate(chosen, 1):
        m = within(d, sites.at[i, "lat"], sites.at[i, "lon"], radius_km, exclude_coarse=exclude_coarse)
        x = d[m]
        ins = x.groupby("Insured")["TIV"].sum().sort_values(ascending=False)
        pol = x.groupby("Policy")["TIV"].sum().sort_values(ascending=False)
        ct = x.groupby(["City", "State"], observed=True)["TIV"].sum().sort_values(ascending=False)
        rows.append({"Rank": rank, "lat": float(sites.at[i, "lat"]), "lon": float(sites.at[i, "lon"]), "TIV": float(x["TIV"].sum()), "Locations": len(x),
                     "Policies": int(x["Policy"].nunique()), "Top insured": ins.index[0] if len(ins) else "", "Top policy": pol.index[0] if len(pol) else "",
                     "% coarse geocode": float(x.loc[x["Coarse geocode"], "TIV"].sum() / x["TIV"].sum() * 100) if x["TIV"].sum() else 0.0,
                     "City": ct.index[0][0] if len(ct) else "", "State": ct.index[0][1] if len(ct) else ""})
    return pd.DataFrame(rows, columns=cols)


def within(d: pd.DataFrame, lat: float, lon: float, radius_km: float, exclude_coarse=False) -> np.ndarray:
    """Rows within radius_km of a point."""
    m = d["Has coords"].to_numpy().copy()
    if exclude_coarse:
        m &= ~d["Coarse geocode"].to_numpy()
    out = np.zeros(len(d), bool)
    idx = np.flatnonzero(m)
    la, lo = d["Lat"].to_numpy()[idx], d["Lon"].to_numpy()[idx]
    box = (np.abs(la - lat) <= radius_km / 111.0 + 1e-6) & (np.abs(lo - lon) <= radius_km / (111.0 * max(math.cos(math.radians(lat)), 0.05)) + 1e-6)
    idx = idx[box]
    out[idx[haversine_km(lat, lon, d["Lat"].to_numpy()[idx], d["Lon"].to_numpy()[idx]) <= radius_km]] = True
    return out


def circle_polygon(lat, lon, radius_km, n=64):
    """[[lon, lat], ...] ring for drawing a circle on the map."""
    b = np.linspace(0, 2 * np.pi, n, endpoint=False)
    la1, lo1, dr = math.radians(lat), math.radians(lon), radius_km / R_KM
    la2 = np.arcsin(np.sin(la1) * np.cos(dr) + np.cos(la1) * np.sin(dr) * np.cos(b))
    lo2 = lo1 + np.arctan2(np.sin(b) * np.sin(dr) * np.cos(la1), np.cos(dr) - np.sin(la1) * np.sin(la2))
    return np.stack([np.degrees(lo2), np.degrees(la2)], 1).round(6).tolist()


# ----------------------------------------------------------------------------------------------------------------------
# hexagons: Uber H3 when it is installed, otherwise equal-area hexagons on an Albers plane
# ----------------------------------------------------------------------------------------------------------------------
try:
    import h3 as _h3          # noqa: F401
    HAS_H3 = True
except Exception:              # pragma: no cover
    _h3, HAS_H3 = None, False

H3_RES = {3: "~60 km", 4: "~22 km", 5: "~8 km", 6: "~3 km", 7: "~1.2 km", 8: "~460 m", 9: "~175 m"}


_FALLBACK_KM = {3: 60, 4: 22, 5: 8.5, 6: 3.2, 7: 1.2, 8: 0.46, 9: 0.17}


def cell_ids(lat, lon, res: int = 6) -> np.ndarray:
    """Hexagon id per point: the Uber H3 cell (e.g. '862a1072fffffff' at res 6) when h3 is installed, otherwise an equal-area hexagon key
    ('A6:...'). Blank where there are no coordinates. Computed once per distinct point."""
    lat, lon = np.asarray(lat, float), np.asarray(lon, float)
    out = np.full(len(lat), "", dtype=object)
    ok = ~(np.isnan(lat) | np.isnan(lon))
    if not ok.any():
        return out
    pts = pd.DataFrame({"a": np.round(lat[ok], 5), "b": np.round(lon[ok], 5)})
    u = pts.drop_duplicates()
    if HAS_H3:
        ids = [_h3.latlng_to_cell(a, b, res) for a, b in zip(u["a"].to_numpy(), u["b"].to_numpy())]
    else:
        ids = [f"A{res}:{k}" for k in _albers_hex_key(u["b"].to_numpy(), u["a"].to_numpy(), _FALLBACK_KM.get(res, 3.2))]
    out[np.flatnonzero(ok)] = pts.merge(u.assign(h=ids), on=["a", "b"], how="left")["h"].to_numpy()
    return out


def cell_centre(ids) -> tuple:
    """(lat, lon) arrays for hexagon ids from cell_ids()."""
    ids = list(ids)
    lat, lon = np.full(len(ids), np.nan), np.full(len(ids), np.nan)
    for i, h in enumerate(ids):
        if not h:
            continue
        if h.startswith("A") and ":" in h:
            r, k = h[1:].split(":")
            x, y = _albers_hex_centre(np.array([int(k)]), _FALLBACK_KM.get(int(r), 3.2))
            lon[i], lat[i] = float(x[0]), float(y[0])
        elif HAS_H3:
            lat[i], lon[i] = _h3.cell_to_latlng(h)
    return lat, lon


def hex_cells(d: pd.DataFrame, res: int = 6) -> pd.DataFrame:
    """One row per hexagon: hex (H3 id, or None), lon / lat of the centre, TIV, Premium, Locations, Policies, avg DQ score, % coarse, avg wildfire,
    avg hail, nearest coast, top place. Uses H3 (Uber) when available."""
    x = d[d["Has coords"]]
    cols = ["hex", "key", "lon", "lat", "TIV", "Premium", "Locations", "Policies", "DQ score", "% coarse", "Wildfire", "Hail", "Coast (mi)", "Place"]
    if not len(x):
        return pd.DataFrame(columns=cols)
    lat, lon = x["Lat"].to_numpy(), x["Lon"].to_numpy()
    key = x["H6"].to_numpy() if (res == 6 and "H6" in x) else cell_ids(lat, lon, res)
    t = pd.DataFrame({"k": key, "TIV": x["TIV"].to_numpy(), "Premium": x["Premium"].to_numpy(), "Policy": x["Policy"].to_numpy(),
                      "dq": (x["DQ score"] * x["TIV"]).to_numpy(), "coarse": (x["TIV"] * x["Coarse geocode"]).to_numpy(),
                      "wf": x["hz_wildfire"].to_numpy(), "hail": x["hz_hail"].to_numpy(), "coast": x["Coast miles"].replace(np.inf, np.nan).to_numpy(),
                      "place": (x["City"].astype(str) + ", " + x["State"].astype(str)).to_numpy(), "lat": lat, "lon": lon})
    g = t.groupby("k", sort=False)
    c = g.agg(TIV=("TIV", "sum"), Premium=("Premium", "sum"), Locations=("TIV", "size"), Policies=("Policy", "nunique"), dq=("dq", "sum"), coarse=("coarse", "sum"),
              Wildfire=("wf", "mean"), Hail=("hail", "mean"), coast=("coast", "min"), lat=("lat", "mean"), lon=("lon", "mean"))
    place = t.groupby(["k", "place"], sort=False)["TIV"].sum().reset_index().sort_values("TIV", ascending=False).drop_duplicates("k").set_index("k")["place"]
    c["Place"] = place.reindex(c.index)
    c["DQ score"] = c["dq"] / c["TIV"].where(c["TIV"] > 0)
    c["% coarse"] = c["coarse"] / c["TIV"].where(c["TIV"] > 0) * 100
    c["Coast (mi)"] = c["coast"]
    c = c.reset_index().rename(columns={"k": "key"})
    c["hex"] = c["key"] if HAS_H3 else None
    c["lat"], c["lon"] = cell_centre(c["key"])
    return c[cols].sort_values("TIV", ascending=False).reset_index(drop=True)


_PHI1, _PHI2, _PHI0, _LAM0 = np.radians(29.5), np.radians(45.5), np.radians(37.5), np.radians(-96.0)
_N = (np.sin(_PHI1) + np.sin(_PHI2)) / 2
_C = np.cos(_PHI1) ** 2 + 2 * _N * np.sin(_PHI1)
_RHO0 = np.sqrt(_C - 2 * _N * np.sin(_PHI0)) / _N


def _albers(lon, lat):
    lam, phi = np.radians(lon), np.radians(lat)
    rho = np.sqrt(_C - 2 * _N * np.sin(phi)) / _N
    th = _N * (lam - _LAM0)
    return R_KM * rho * np.sin(th), R_KM * (_RHO0 - rho * np.cos(th))


def _albers_inv(x, y):
    x, y = np.asarray(x, float) / R_KM, np.asarray(y, float) / R_KM
    rho = np.sqrt(x ** 2 + (_RHO0 - y) ** 2)
    th = np.arctan2(x, _RHO0 - y)
    phi = np.arcsin(np.clip((_C - (rho * _N) ** 2) / (2 * _N), -1, 1))
    return np.degrees(_LAM0 + th / _N), np.degrees(phi)


def _albers_hex_key(lon, lat, s):
    px, py = _albers(lon, lat)
    q, r = (2 / 3 * px) / s, (-1 / 3 * px + np.sqrt(3) / 3 * py) / s
    cy = -q - r
    rx, ry, rz = np.round(q), np.round(cy), np.round(r)
    dx, dy, dz = np.abs(rx - q), np.abs(ry - cy), np.abs(rz - r)
    fx, fy = (dx > dy) & (dx > dz), (dy >= dx) & (dy > dz)
    rx = np.where(fx, -ry - rz, rx)
    rz = np.where(~fx & ~fy, -rx - ry, rz)
    return (rx.astype(np.int64) + 100000) * 1000000 + (rz.astype(np.int64) + 100000)


def _albers_hex_centre(key, s):
    q = key // 1000000 - 100000
    r = key % 1000000 - 100000
    return _albers_inv(s * 1.5 * q, s * np.sqrt(3) * (r + q / 2))


# ----------------------------------------------------------------------------------------------------------------------
# formatting
# ----------------------------------------------------------------------------------------------------------------------
def fmt_money(v) -> str:
    try:
        v = float(v)
    except (TypeError, ValueError):
        return ""
    if v != v:
        return ""
    s, a = ("-" if v < 0 else ""), abs(v)
    if a >= 1e9:
        return f"{s}${a / 1e9:,.2f}bn"
    if a >= 1e6:
        return f"{s}${a / 1e6:,.1f}m"
    if a >= 1e3:
        return f"{s}${a / 1e3:,.0f}k"
    return f"{s}${a:,.0f}"


def fmt_money_series(s: pd.Series) -> pd.Series:
    return s.map(fmt_money)


def summary_workbook(d: pd.DataFrame, filters_text="") -> bytes:
    """Every summary on the dashboard as one Excel workbook."""
    t = totals(d)
    sheets = {"Overview": pd.DataFrame([["Filters", filters_text or "Whole file"], ["Locations (buildings)", t["locations"]], ["Sites", t["sites"]], ["Policies", t["policies"]],
                                        ["TIV", t["tiv"]], ["Premium", t["premium"]], ["Rate per $100 TIV", t["rate"]], ["% TIV with street / point geocode", t["precise"]],
                                        ["TIV-weighted DQ score", t["dq"]]], columns=["Item", "Value"]),
              "Definitions": pd.DataFrame(DEFINITIONS, columns=["Item", "Definition"]),
              "Data quality": dq_summary(d), "Hazards": hazard_overview(d), "Top locations": location_table(d, 200), "Top policies": policy_table(d, 200)}
    for dim in ("Profit centre", "Sales region", "State", "Product", "Segment", "Construction", "Year built", "TIV band", "Geocode", "Coast band", "hz_wildfire_band", "ITV band"):
        sheets[DIM_LABEL.get(dim, dim)[:31]] = summarize(d, dim)
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name[:31], index=False)
    return b.getvalue()


def actions_table(d: pd.DataFrame) -> pd.DataFrame:
    """One row per policy with a wind-deductible action, an AOP-deductible action or insurance to value under 60%, largest TIV first."""
    act = d[d["Wind action"] | d["AOP action"] | (d["ITV"] < 0.6)]
    cols = ["Policy", "Insured", "Buildings", "TIV", "Expiry", "Wind action", "Wind tier", "Current wind", "Proposed wind", "AOP action", "AOP now", "AOP proposed",
            "Min ITV %", "Underwriter"]
    if not len(act):
        return pd.DataFrame(columns=cols)
    a = act.sort_values("TIV", ascending=False)
    g = a.groupby("Policy", sort=False)
    out = g.agg(Buildings=("TIV", "size"), TIV=("TIV", "sum"), Expiry=("Expiry", "min"), wind=("Wind action", "any"), tier=("Wind tier n", "max"),
                aop=("AOP action", "any"), aop_now=("AOP ded", "max"), aop_new=("AOP ded proposed", "max"), itv=("ITV", "min"))
    first = a.drop_duplicates("Policy").set_index("Policy")
    out["Insured"] = first["Insured"]
    out["Current wind"] = first["Wind deductible"].astype(str)
    out["Proposed wind"] = first["Wind ded proposed"].map(lambda v: (f"{float(v) * 100:g}%" if 0 < float(v) < 1 else v) if re.fullmatch(r"\d*\.?\d+", str(v).strip()) else v)
    out["Underwriter"] = first["Underwriter"].astype(str)
    tier_lab = {int(str(c)[0]): str(c) for c in d["Wind tier"].cat.categories if str(c)[:1].isdigit()}
    out["Wind tier"] = out["tier"].map(lambda v: tier_lab.get(int(v), str(int(v))) if v == v else "Unknown")
    out = out.rename(columns={"wind": "Wind action", "aop": "AOP action", "aop_now": "AOP now", "aop_new": "AOP proposed"})
    out["Min ITV %"] = (out["itv"] * 100).round(0)
    return out.sort_values("TIV", ascending=False).reset_index()[cols]


# ----------------------------------------------------------------------------------------------------------------------
# comparing two extracts (e.g. two month-ends)
# ----------------------------------------------------------------------------------------------------------------------
STATUS_ORDER = ["New", "Lapsed", "Continuing"]
COMPARE_DIMS = ["H6", "State", "County", "City", "ZIP", "Region", "Profit centre", "Sales region", "Distribution", "Product", "Segment", "Company", "Underwriter",
                "Agent", "Construction", "Occupancy", "TIV band", "Coast band", "hz_wildfire_band", "Geocode", "Business"]


def policy_root(policy: pd.Series) -> pd.Series:
    """The policy number without its 2-digit term (WPP2012138 04 -> WPP2012138), so a renewal matches the term before it."""
    p = policy.astype(str).str.strip()
    term = p.str[-2:].str.fullmatch(r"\d{2}") & (p.str.len() >= 8)
    return p.where(~term, p.str[:-2])


def building_key(d: pd.DataFrame) -> pd.Series:
    return policy_root(d["Policy"]) + "|" + d["LocNum"].fillna(-1).astype(int).astype(str) + "|" + d["BldgNum"].fillna(-1).astype(int).astype(str)


def match(base: pd.DataFrame, cur: pd.DataFrame) -> tuple[np.ndarray, np.ndarray]:
    """Status of every row of each file: New (only in the current file), Lapsed (only in the baseline), Continuing (in both).
    A building is the policy without its term + location number + building number, so renewals match."""
    kb, kc = building_key(base), building_key(cur)
    sb = np.where(kb.isin(set(kc)).to_numpy(), "Continuing", "Lapsed")
    sc = np.where(kc.isin(set(kb)).to_numpy(), "Continuing", "New")
    return sb, sc


def compare_totals(base: pd.DataFrame, cur: pd.DataFrame, sb=None, sc=None) -> dict:
    """Headline movement: baseline TIV -> + new business - lapsed + increases - decreases on continuing buildings -> current TIV."""
    if sb is None:
        sb, sc = match(base, cur)
    kb, kc = building_key(base), building_key(cur)
    cb = base.loc[sb == "Continuing"].groupby(kb[sb == "Continuing"])["TIV"].sum()
    cc = cur.loc[sc == "Continuing"].groupby(kc[sc == "Continuing"])["TIV"].sum()
    delta = cc.sub(cb, fill_value=0)
    t = {"base_tiv": float(base["TIV"].sum()), "cur_tiv": float(cur["TIV"].sum()), "new_tiv": float(cur.loc[sc == "New", "TIV"].sum()),
         "lapsed_tiv": -float(base.loc[sb == "Lapsed", "TIV"].sum()), "up_tiv": float(delta[delta > 0].sum()), "down_tiv": float(delta[delta < 0].sum()),
         "base_n": len(base), "cur_n": len(cur), "new_n": int((sc == "New").sum()), "lapsed_n": int((sb == "Lapsed").sum()), "cont_n": int((sc == "Continuing").sum()),
         "up_n": int((delta > 0.5).sum()), "down_n": int((delta < -0.5).sum()), "base_prem": float(base["Premium"].sum()), "cur_prem": float(cur["Premium"].sum()),
         "base_pol": int(base["Policy"].nunique()), "cur_pol": int(cur["Policy"].nunique())}
    t["change"] = t["cur_tiv"] - t["base_tiv"]
    t["change_pct"] = t["change"] / t["base_tiv"] * 100 if t["base_tiv"] else np.nan
    t["check"] = t["base_tiv"] + t["new_tiv"] + t["lapsed_tiv"] + t["up_tiv"] + t["down_tiv"] - t["cur_tiv"]       # ~0
    return t


def compare_by(base: pd.DataFrame, cur: pd.DataFrame, by: str, sb=None, sc=None) -> pd.DataFrame:
    """Per area / group: baseline and current TIV, change, % change, and where the change came from (new business, lapses, value changes on
    buildings in both files - which also picks up buildings whose coordinates moved them between areas). Each file is grouped by its own
    attributes, so the columns add up: Baseline + New + Lapsed + Value change = Current."""
    if sb is None:
        sb, sc = match(base, cur)
    def agg(d, status):
        k = d[by].astype(str)
        x = pd.DataFrame({by: k, "TIV": d["TIV"].to_numpy(), "s": status, "Premium": d["Premium"].to_numpy()})
        g = x.groupby(by).agg(TIV=("TIV", "sum"), Buildings=("TIV", "size"), Premium=("Premium", "sum"))
        piv = x.pivot_table(index=by, columns="s", values="TIV", aggfunc="sum", fill_value=0)
        return g, piv
    gb, pb = agg(base, sb)
    gc, pc = agg(cur, sc)
    out = pd.DataFrame(index=gb.index.union(gc.index))
    out["Baseline TIV"] = gb["TIV"].reindex(out.index).fillna(0)
    out["Current TIV"] = gc["TIV"].reindex(out.index).fillna(0)
    out["Change"] = out["Current TIV"] - out["Baseline TIV"]
    out["% change"] = np.where(out["Baseline TIV"] > 0, out["Change"] / out["Baseline TIV"].where(out["Baseline TIV"] > 0) * 100, np.nan)
    out["New business"] = pc.get("New", pd.Series(dtype=float)).reindex(out.index).fillna(0)
    out["Lapsed"] = -pb.get("Lapsed", pd.Series(dtype=float)).reindex(out.index).fillna(0)
    out["Value change"] = (pc.get("Continuing", pd.Series(dtype=float)).reindex(out.index).fillna(0) -
                           pb.get("Continuing", pd.Series(dtype=float)).reindex(out.index).fillna(0))
    out["Baseline buildings"] = gb["Buildings"].reindex(out.index).fillna(0).astype(int)
    out["Current buildings"] = gc["Buildings"].reindex(out.index).fillna(0).astype(int)
    out["Premium change"] = gc["Premium"].reindex(out.index).fillna(0) - gb["Premium"].reindex(out.index).fillna(0)
    tot = float(out["Change"].abs().sum()) or 1.0
    out["Share of movement %"] = out["Change"].abs() / tot * 100
    out = out.reset_index().rename(columns={"index": by})
    if re.fullmatch(r"H\d", by):                     # a hexagon column (H6 is built in; H3-H9 can be added with cell_ids)
        out = out[out[by] != ""]
        lat, lon = cell_centre(out[by])
        out["lat"], out["lon"] = lat, lon
        # name each hexagon after the place carrying most TIV in it (current file first, then baseline)
        both = pd.concat([cur[[by, "City", "State", "TIV"]], base[[by, "City", "State", "TIV"]]])
        pl = both.assign(p=both["City"].astype(str) + ", " + both["State"].astype(str)).groupby([by, "p"])["TIV"].sum().reset_index()
        pl = pl.sort_values("TIV", ascending=False).drop_duplicates(by).set_index(by)["p"]
        out.insert(1, "Place", out[by].map(pl).fillna(""))
    return out.sort_values("Change", ascending=False).reset_index(drop=True)


def movers(base: pd.DataFrame, cur: pd.DataFrame, sb=None, sc=None, n=200) -> pd.DataFrame:
    """Building-level changes, largest absolute change first: new, lapsed and continuing buildings whose TIV moved."""
    if sb is None:
        sb, sc = match(base, cur)
    kb, kc = building_key(base), building_key(cur)
    cols = ["Insured", "Address", "City", "State", "H6", "Policy"]
    b = base.assign(_k=kb.to_numpy(), _s=sb).groupby("_k").agg(**{"Baseline TIV": ("TIV", "sum"), "s": ("_s", "first")}, **{f"b_{c}": (c, "first") for c in cols})
    c = cur.assign(_k=kc.to_numpy(), _s=sc).groupby("_k").agg(**{"Current TIV": ("TIV", "sum"), "s": ("_s", "first")}, **{f"c_{c}": (c, "first") for c in cols})
    m = b.join(c, how="outer", lsuffix="_b")
    m["Status"] = np.where(m["Baseline TIV"].isna(), "New", np.where(m["Current TIV"].isna(), "Lapsed", "Continuing"))
    m["Baseline TIV"], m["Current TIV"] = m["Baseline TIV"].fillna(0), m["Current TIV"].fillna(0)
    m["Change"] = m["Current TIV"] - m["Baseline TIV"]
    for col in cols:
        m[col] = m[f"c_{col}"].where(m[f"c_{col}"].notna(), m[f"b_{col}"]).astype(str)
    m["Moved hexagon"] = (m["Status"] == "Continuing") & (m["b_H6"].astype(str) != m["c_H6"].astype(str))
    m["Policy then"] = m["b_Policy"].fillna("")
    out = m[m["Change"].abs() > 0.5].copy()
    out = out.reindex(out["Change"].abs().sort_values(ascending=False).index)
    return out[["Status", "Policy", "Policy then", "Insured", "Address", "City", "State", "H6", "Baseline TIV", "Current TIV", "Change", "Moved hexagon"]].head(n).reset_index(drop=True)


def dq_compare(base: pd.DataFrame, cur: pd.DataFrame) -> pd.DataFrame:
    """Each data-quality check in both files: rows and % of TIV, and the change."""
    a, b = dq_summary(base).set_index("ID"), dq_summary(cur).set_index("ID")
    out = pd.DataFrame({"Severity": b["Severity"], "Check": b["Check"], "Baseline rows": a["Rows"], "Current rows": b["Rows"],
                        "Baseline % TIV": a["% of TIV"], "Current % TIV": b["% of TIV"]})
    out["Change in rows"] = out["Current rows"] - out["Baseline rows"]
    out = out[(out["Baseline rows"] > 0) | (out["Current rows"] > 0)]
    return out.reset_index()


def auto_res(lat, lon) -> int:
    """An H3 resolution that suits the extent of the points: the whole US -> 4 (~22 km), a state -> 5-6, a city -> 7-8."""
    lat, lon = np.asarray(lat, float), np.asarray(lon, float)
    ok = ~(np.isnan(lat) | np.isnan(lon))
    if ok.sum() < 2:
        return 6
    lo0, lo1 = np.percentile(lon[ok], [3, 97])
    la0, la1 = np.percentile(lat[ok], [3, 97])
    span = max(lo1 - lo0, (la1 - la0) * 1.3)
    return 4 if span > 18 else 5 if span > 6 else 6 if span > 2 else 7 if span > 0.6 else 8


def with_hex(d: pd.DataFrame, res: int) -> pd.DataFrame:
    """A light frame for compare_by on another hexagon size: the columns it needs plus H<res>."""
    cols = ["TIV", "Premium", "City", "State"]
    x = d[cols].copy()
    x[f"H{res}"] = d["H6"].to_numpy() if res == 6 else cell_ids(d["Lat"].to_numpy(), d["Lon"].to_numpy(), res)
    return x
