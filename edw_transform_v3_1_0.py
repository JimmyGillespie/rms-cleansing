"""
edw_transform.py  -  AmTrust EDW rollup  ->  RMS LOC and ACC files
=================================================================
The EDW_Data_Cleansing.py script as a reusable engine for the RMS Cleansing Desk (app.py).  No Streamlit in here, so it can be run and tested on its own:

    import edw_transform as edw
    lookups = edw.load_lookups(open("loc_file_lookups.xlsx", "rb").read(), open("acc_file_lookups.xlsx", "rb").read())
    res = edw.transform_edw(pd.read_csv("rollup.csv"), lookups)
    loc_bytes, acc_bytes = edw.to_rms_bytes(res["loc"]), edw.to_rms_bytes(res["acc"])

What it keeps from the script (rule for rule): every column, every peril rule, the lookups, the _SS storm-surge and _FF fire-following copies, DESIGNCODE.
What it changes (each one listed in CHANGES below, and none alters the numbers on a clean file):
  * it reads the lookup tables from the workbooks you give it, not from a network drive, and stops on a lookup key that is repeated with different answers;
  * an unmapped occupancy is returned as a list to fix, not raised as an error half way through;
  * bad dates, blank names and the like are reported as checks instead of crashing the run;
  * the stories / floor area caps use a proper .loc (the chained form stops working in pandas 3);
  * the ACC grouping keeps rows whose name / line of business / company is blank (pandas drops them silently);
  * every output is reconciled back to the EDW (TIV by peril, policy lines, SS / FF copies, premium).
The frame you pass in may have had rows deleted (the app's Review & fix): keep its original index, and the checks quote the row numbers of the file you loaded.
YEARBUILT is a DATE (01/01/yyyy), as in the script - never a bare year. A year the script cannot make a date of (blank, 0, before 1753) is left blank by default, which is what the script writes today.
"""
from __future__ import annotations

import hashlib
import io
import re
import warnings

import numpy as np
import pandas as pd

EDW_VERSION = "1.2.0"
EDW_DATE = "2026-12-18"

CHANGES = [
    "Lookup tables are read from the workbooks you load (kept in the app's store), not from the network drive.",
    "A lookup key that appears twice with different answers stops the run (a duplicate would multiply exposure rows); an exact repeat is ignored.",
    "Unmapped occupancies are listed with their locations and TIV. Give each a code, skip it (the codes stay blank) or delete its locations - the script raised an error.",
    "Unmapped construction, product type, company and profit centre values are reported (the script left them blank without saying).",
    "Dates that cannot be read, a blank insured name, risk address or policy number are reported as checks (the script stopped, or dropped the row).",
    "Number of stories over 90 and floor area over 999,999 are set to 0 with a proper .loc (the chained form used before stops working in pandas 3).",
    "The ACC grouping keeps policies whose name, line of business or company is blank (pandas dropped them silently).",
    "Rows can be skipped or deleted before the run (Review & fix); the reconciliation says how many and how much TIV.",
    "Reconciliation to the EDW: TIV by peril, policy lines by peril, SS / FF copies, premium repeated on peril lines, duplicate account + location numbers.",
]

REQUIRED_EDW_COLUMNS = [
    "PolicyNumber", "ProductType", "PolicyEffDate", "PolicyExpDate", "InsuredName", "LocationNum", "BuildingNum", "RiskAddress", "RiskCity", "RiskCounty",
    "RiskState", "RiskZip", "BuildingAndIBLimit", "ContentsAndIBLimit", "OtherCoverageLimit", "BusinessIncomeExposure", "Deductible",
    "PropertyClassCodeDescription", "ConstructionCode", "ConstructionDescription", "YearBuilt", "YearRoofingUpdated", "NumberOfStories", "BuildingArea",
    "WindHailExcluded", "WindHailDeductibleAmount", "WindHailDeductiblePercent", "EarthquakeCoverage", "EQContents", "EQTotalLimit", "EQDeductibleAmount",
    "EQDeductiblePercent", "FloodCoverage", "FloodLimit", "FloodDeductible", "Terrorism", "UwOfc", "LOB", "ProgramName", "CompanyName",
    "ProfitCenterDistribution", "PropertyPremium", "CFStormDeductible", "Latitude", "Longitude",
]

LOC_COLUMNS = [
    "ACCNTNUM", "LOCNUM", "LOCNAME", "YEARBUILT", "INCEPTDATE", "EXPIREDATE", "STREETNAME", "STATECODE", "COUNTY",
    "CNTRYSCHEME", "CNTRYCODE", "NUMSTORIES", "FLOORAREA", "USERID1", "USERID2", "USERTXT1", "USERTXT2", "AIRConstructionCode",
    "BLDGSCHEME", "BLDGCLASS", "AIROccupancyCode", "OCCSCHEME", "OCCTYPE", "EQCV1VAL", "EQCV1LIMIT", "EQSITELIM", "EQCV9VAL",
    "EQCV9LIMIT", "EQCV2VAL", "EQCV2LIMIT", "EQCV3VAL", "EQCV3LIMIT", "EQCV3POI", "EQCV1DED", "EQCV2DED", "EQCV3DED",
    "EQCV9DED", "EQSITEDED", "EQCV1VCUR", "EQCV2VCUR", "EQCV3VCUR", "EQCV9VCUR", "EQCV1DCUR", "EQCV2DCUR", "EQCV3DCUR",
    "EQCV9DCUR", "EQSITEDCUR", "EQCV1LCUR", "EQCV2LCUR", "EQCV3LCUR", "EQCV9LCUR", "EQCOMBINEDDED", "EQCOMBINEDDCUR",
    "WSCV1VAL", "WSCV1LIMIT", "WSSITELIM", "WSCV9VAL", "WSCV9LIMIT", "WSCV2VAL", "WSCV2LIMIT", "WSCV3VAL", "WSCV3LIMIT",
    "WSCV3POI", "WSCV1DED", "WSCV2DED", "WSCV3DED", "WSCV9DED", "WSSITEDED", "WSCV1VCUR", "WSCV2VCUR", "WSCV3VCUR", "WSCV9VCUR",
    "WSCV1DCUR", "WSCV2DCUR", "WSCV3DCUR", "WSCV9DCUR", "WSSITEDCUR", "WSCV1LCUR", "WSCV2LCUR", "WSCV3LCUR", "WSCV9LCUR",
    "WSCOMBINEDDED", "WSCOMBINEDDCUR", "TOCV1VAL", "TOCV1LIMIT", "TOCV9VAL", "TOCV9LIMIT", "TOCV2VAL", "TOCV2LIMIT", "TOCV3VAL",
    "TOCV3LIMIT", "TOCV3POI", "TOCV1DED", "TOCV2DED", "TOCV3DED", "TOCV9DED", "TOSITEDED", "TOCV1VCUR", "TOCV2VCUR",
    "TOCV3VCUR", "TOCV9VCUR", "TOCV1DCUR", "TOCV2DCUR", "TOCV3DCUR", "TOCV9DCUR", "TOSITEDCUR", "TOCV1LCUR", "TOCV2LCUR",
    "TOCV3LCUR", "TOCV9LCUR", "TOCOMBINEDDED", "TOCOMBINEDDCUR", "FLCV1VAL", "FLCV1LIMIT", "FLSITELIM", "FLCV9VAL",
    "FLCV9LIMIT", "FLCV2VAL", "FLCV2LIMIT", "FLCV3VAL", "FLCV3LIMIT", "FLCV3POI", "FLSITEDED", "FLCV1VCUR", "FLCV2VCUR",
    "FLCV3VCUR", "FLCV9VCUR", "FLCV1DCUR", "FLCV2DCUR", "FLCV3DCUR", "FLCV9DCUR", "FLSITEDCUR", "FLCV1LCUR", "FLCV2LCUR",
    "FLCV3LCUR", "FLCV9LCUR", "FLCOMBINEDDED", "FLCOMBINEDDCUR", "FRCV1VAL", "FRCV1LIMIT", "FRCV9VAL", "FRCV9LIMIT", "FRCV2VAL",
    "FRCV2LIMIT", "FRCV3VAL", "FRCV3LIMIT", "FRCV3POI", "FRSITEDED", "FRCV1VCUR", "FRCV2VCUR", "FRCV3VCUR", "FRCV9VCUR",
    "FRCV1DCUR", "FRCV2DCUR", "FRCV3DCUR", "FRCV9DCUR", "FRSITEDCUR", "FRCV1LCUR", "FRCV2LCUR", "FRCV3LCUR", "FRCV9LCUR",
    "FRCOMBINEDDED", "FRCOMBINEDDCUR", "TRCV1VAL", "TRCV1LIMIT", "TRCV9VAL", "TRCV9LIMIT", "TRCV2VAL", "TRCV2LIMIT", "TRCV3VAL",
    "TRCV3LIMIT", "TRCV3POI", "TRSITEDED", "TRCV1VCUR", "TRCV2VCUR", "TRCV3VCUR", "TRCV9VCUR", "TRCV1DCUR", "TRCV2DCUR",
    "TRCV3DCUR", "TRCV9DCUR", "TRSITEDCUR", "TRCV1LCUR", "TRCV2LCUR", "TRCV3LCUR", "TRCV9LCUR", "TRCOMBINEDDED",
    "TRCOMBINEDDCUR", "POSTALCODE", "CITY", "EQSLINS", "LATITUDE", "LONGITUDE", "ROOFAGE", "DESIGNCODE",
]
ACC_COLUMNS = [
    "ACCNTNUM", "ACCNTNAME", "UWRITRNAME", "INCEPTDATE", "EXPIREDATE", "LOBNAME", "CEDANTID", "CEDANTNAME", "USERDEF1", "USERDEF2", "USERDEF3", "USERTXT1",
    "USERTXT2", "POLICYUSERTXT4", "POLICYNUM", "PARTOF", "UNDCOVAMT", "BLANLIMAMT", "BLANLIMCUR", "UNDCOVCUR", "PARTOFCUR", "POLICYTYPE", "BLANDEDAMT", "BLANPREAMT",
]
DATE_COLUMNS = ("YEARBUILT", "INCEPTDATE", "EXPIREDATE")
PERILS = ["EQ", "WS", "TO", "FL", "TR", "FR"]
PERIL_NAMES = {"EQ": "Earthquake", "WS": "Windstorm", "TO": "Tornado / convective storm", "FL": "Flood", "TR": "Terrorism", "FR": "Fire / wildfire"}
PERIL_SETTINGS = {
    "EQ": {"POLICYNUM": "_QUAKE", "POLICYTYPE": 1, "COVERAGE_FIELD": "EarthquakeCoverage", "COVERAGE": "Y"},
    "WS": {"POLICYNUM": "_WIND", "POLICYTYPE": 2, "COVERAGE_FIELD": "WindHailExcluded", "COVERAGE": "N"},
    "TO": {"POLICYNUM": "_TO", "POLICYTYPE": 3, "COVERAGE_FIELD": "WindHailExcluded", "COVERAGE": "N"},
    "FL": {"POLICYNUM": "_FLOOD", "POLICYTYPE": 4, "COVERAGE_FIELD": "FloodCoverage", "COVERAGE": "Y"},
    "FR": {"POLICYNUM": "_FIRE", "POLICYTYPE": 5, "COVERAGE_FIELD": "FireCoverage", "COVERAGE": "Y"},
    "TR": {"POLICYNUM": "_TERROR", "POLICYTYPE": 6, "COVERAGE_FIELD": "Terrorism", "COVERAGE": "Y"},
}
PERIL_FIELD_SUFFIXES = [
    "CV1VAL", "CV1LIMIT", "SITELIM", "CV9VAL", "CV9LIMIT", "CV2VAL", "CV2LIMIT", "CV3VAL", "CV3LIMIT", "CV3POI", "CV1DED", "CV2DED", "CV3DED", "CV9DED", "SITEDED",
    "CV1VCUR", "CV2VCUR", "CV3VCUR", "CV9VCUR", "CV1DCUR", "CV2DCUR", "CV3DCUR", "CV9DCUR", "SITEDCUR", "CV1LCUR", "CV2LCUR", "CV3LCUR", "CV9LCUR",
    "COMBINEDDED", "COMBINEDDCUR",
]
FLOOD_TO_WIND_MAP = {f"FL{s}": f"WS{s}" for s in (
    "CV1VAL", "CV1LIMIT", "SITELIM", "CV9VAL", "CV9LIMIT", "CV2VAL", "CV2LIMIT", "CV3VAL", "CV3LIMIT", "CV3POI", "SITEDED", "CV1VCUR", "CV2VCUR", "CV3VCUR", "CV9VCUR",
    "CV1DCUR", "CV2DCUR", "CV3DCUR", "CV9DCUR", "SITEDCUR", "CV1LCUR", "CV2LCUR", "CV3LCUR", "CV9LCUR", "COMBINEDDED", "COMBINEDDCUR")}
FIRE_TO_QUAKE_MAP = {f"FR{s}": f"EQ{s}" for s in (
    "CV1VAL", "CV1LIMIT", "SITEDED", "CV9VAL", "CV9LIMIT", "CV2VAL", "CV2LIMIT", "CV3VAL", "CV3LIMIT", "CV3POI", "CV1VCUR", "CV2VCUR", "CV3VCUR", "CV9VCUR",
    "CV1DCUR", "CV2DCUR", "CV3DCUR", "CV9DCUR", "SITEDCUR", "CV1LCUR", "CV2LCUR", "CV3LCUR", "CV9LCUR", "COMBINEDDED", "COMBINEDDCUR")}
DATE_FORMATS = {"%Y-%m-%d": "yyyy-mm-dd (as the script writes today)", "%d/%m/%Y": "dd/mm/yyyy (UK)", "%m/%d/%Y": "mm/dd/yyyy (US)"}
UNKNOWN_YEAR_CHOICES = {"blank": "Left blank (as the script writes today)", "9999": "31/12/9999 written as a date"}
FILE_FORMATS = {"txt": "Tab-delimited .txt (as the script writes today)", "csv": "Comma-separated .csv"}
DEFAULT_OPTIONS = {"quarter": "", "date_format": "%Y-%m-%d", "unknown_year": "blank", "file_format": "txt"}
OCC_SCHEMES = ["ATC"]
_PATTERN = r"[^\w\s]"
_EQSL_OFF = [1, 2, 40, 41, 42, 43]
_NOISE = (FutureWarning, UserWarning, pd.errors.PerformanceWarning)


class EdwError(ValueError):
    """A problem the user has to fix before anything can be made (missing columns, a repeated lookup key ...)."""


# ----------------------------------------------------------------------------------------------------------------------
# Lookups
# ----------------------------------------------------------------------------------------------------------------------
LOOKUP_SHEETS = {
    "loc": {"loc_userdef2": ["ProductType", "USERID2"],
            "loc_usertxt1": ["ConstructionDescription", "USERTXT1", "BLDGSCHEME", "BLDGCLASS", "AIRConstructionCode"],
            "loc_usertxt2": ["PropertyClassCodeDescription", "OCCSCHEME", "OCCTYPE", "AIROccupancyCode"]},
    "acc": {"acc_userdef1": ["ProfitCenterDistribution", "USERDEF1"], "acc_usertxt2": ["CompanyName", "USERTXT2"]},
}
_LOOKUP_KEY = {"loc_userdef2": "ProductType", "loc_usertxt1": "ConstructionDescription", "loc_usertxt2": "PropertyClassCodeDescription",
               "acc_userdef1": "ProfitCenterDistribution", "acc_usertxt2": "CompanyName"}


def _read_sheet(data, sheet):
    try:
        return pd.read_excel(io.BytesIO(data) if isinstance(data, (bytes, bytearray)) else data, sheet_name=sheet)
    except ValueError:
        raise EdwError(f"The lookup workbook has no sheet called '{sheet}'.")


def load_lookups(loc_xlsx, acc_xlsx, overlay=None) -> dict:
    """The five lookup tables the script uses, checked. overlay = occupancy codes given in the app: [{PropertyClassCodeDescription, OCCSCHEME, OCCTYPE, AIROccupancyCode}]."""
    out, notes = {}, []
    for kind, data in (("loc", loc_xlsx), ("acc", acc_xlsx)):
        for sheet, need in LOOKUP_SHEETS[kind].items():
            df = _read_sheet(data, sheet)
            miss = [c for c in need if c not in df.columns]
            if miss:
                raise EdwError(f"Sheet '{sheet}' is missing column(s): {', '.join(miss)}.")
            df = df[need].copy()
            key = _LOOKUP_KEY[sheet]
            df = df[df[key].notna()]
            exact = int(df.duplicated().sum())
            if exact:
                df = df.drop_duplicates()
                notes.append(f"{sheet}: {exact} repeated row(s) ignored.")
            clash = df[df[key].duplicated(keep=False)]
            if len(clash):
                ex = ", ".join(repr(str(k))[:50] for k in clash[key].unique()[:4])
                raise EdwError(f"Sheet '{sheet}' has {clash[key].nunique()} key(s) with different answers on different rows (for example {ex}). "
                               f"A repeated key would multiply exposure rows - keep one row per key.")
            out[sheet] = df.reset_index(drop=True)
    occ = out["loc_usertxt2"]
    if overlay:
        add = pd.DataFrame(overlay)
        add = add[add["PropertyClassCodeDescription"].astype(str).str.len() > 0]
        add = add[~add["PropertyClassCodeDescription"].isin(set(occ["PropertyClassCodeDescription"].astype(str)))]
        if len(add):
            add = add[["PropertyClassCodeDescription", "OCCSCHEME", "OCCTYPE", "AIROccupancyCode"]].drop_duplicates("PropertyClassCodeDescription")
            add["OCCTYPE"] = pd.to_numeric(add["OCCTYPE"], errors="coerce")
            add["AIROccupancyCode"] = pd.to_numeric(add["AIROccupancyCode"], errors="coerce")
            add = add[add["OCCTYPE"].notna()]
            occ = pd.concat([occ, add.astype({"OCCTYPE": occ["OCCTYPE"].dtype if occ["OCCTYPE"].notna().all() else "float64"})], ignore_index=True)
            out["loc_usertxt2"] = occ
            notes.append(f"{len(add)} occupancy code(s) added in the app.")
    out["_notes"] = notes
    out["_counts"] = {k: len(v) for k, v in out.items() if isinstance(v, pd.DataFrame)}
    return out


# ----------------------------------------------------------------------------------------------------------------------
# helpers
# ----------------------------------------------------------------------------------------------------------------------
def _clean_text(s: pd.Series, n: int) -> pd.Series:
    """Punctuation removed, cut to n characters (the script's regex clean-up followed by [:n])."""
    return s.fillna("").astype(str).str.replace(_PATTERN, "", regex=True).str[:n]


def _zero_to_nan(s: pd.Series) -> pd.Series:
    """0, '0' and 'NA' -> blank (the script's .replace([0, "0", "NA"], np.nan))."""
    return s.where(~s.isin([0, "0", "NA"]))


def _f(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").astype("float64")


def _file_rows(mask, src, k=10) -> str:
    """Row numbers as they appear in the EDW file you loaded (the header is row 1)."""
    return ", ".join(str(int(src[i]) + 2) for i in np.flatnonzero(mask)[:k])


def _int_or_na(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce").round().astype("Int64")


def _compact(df: pd.DataFrame, max_unique: int = 5000, skip=("ACCNTNUM", "LOCNUM", "POLICYNUM")) -> pd.DataFrame:
    """Text columns with few distinct values (USD, 0, 12, a state, a class code ...) as categories: the same file comes out, in a fraction of the memory."""
    for c in df.columns:
        if df[c].dtype != object or c in skip:                  # the identifiers get text operations (_SS, _FF): they stay plain text
            continue
        u = df[c].dropna().unique()
        if len(u) <= max_unique and all(isinstance(x, str) for x in u):        # text only: a column that mixes whole numbers and decimals would be rewritten
            df[c] = df[c].astype("category")
    return df


# ----------------------------------------------------------------------------------------------------------------------
# the transformation
# ----------------------------------------------------------------------------------------------------------------------
def transform_edw(raw: pd.DataFrame, lookups: dict, options: dict | None = None, progress=None) -> dict:
    """EDW rollup (as read by pd.read_csv, possibly with rows deleted) -> {'loc', 'acc', 'checks', 'recon', 'masks', 'unmapped_occ', 'unmapped_con', 'src_index', 'keys', ...}."""
    opt = {**DEFAULT_OPTIONS, **(options or {})}
    step = progress or (lambda msg, frac=None: None)
    miss = [c for c in REQUIRED_EDW_COLUMNS if c not in raw.columns]
    if miss:
        raise EdwError("The EDW file is missing column(s): " + ", ".join(miss) + ". Is it the CPP Rollup export?")
    if not len(raw):
        raise EdwError("There are no rows left to transform.")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", _NOISE)
        return _transform(raw, lookups, opt, step)


def _transform(raw, lookups, opt, step):
    src = raw.index.to_numpy()
    raw = raw.reset_index(drop=True)
    e = raw.copy()
    n = len(e)
    e["FireCoverage"] = "Y"
    L = pd.DataFrame(index=e.index, columns=LOC_COLUMNS, dtype=object)

    # ---- identifiers, names, dates ------------------------------------------------------------------------------------
    step("Identifiers, names and dates", 0.05)
    L["ACCNTNUM"] = e["PolicyNumber"]
    L["LOCNUM"] = e["PolicyNumber"].astype(str).str[:10] + "_" + e["LocationNum"].astype(str) + "_" + e["BuildingNum"].astype(str)
    e["InsuredName"] = _clean_text(e["InsuredName"], 40)
    L["LOCNAME"] = e["InsuredName"]

    yb = pd.to_numeric(e["YearBuilt"].replace(["NULL", 0, "0"], np.nan), errors="coerce")
    ok_year = yb.notna() & (yb >= 1753) & (yb <= 2262)                 # outside this the script's date conversion fails and the cell stays blank
    yb_date = pd.to_datetime(np.floor(yb.where(ok_year)).astype("Int64").astype("string") + "-01-01", errors="coerce")
    L["YEARBUILT"] = yb_date

    eff = pd.to_datetime(e["PolicyEffDate"], format="%d/%m/%Y", errors="coerce")
    exp = pd.to_datetime(e["PolicyExpDate"], format="%d/%m/%Y", errors="coerce")
    e["PolicyEffDate"], e["PolicyExpDate"] = eff, exp
    L["INCEPTDATE"], L["EXPIREDATE"] = eff, exp

    roof = pd.to_numeric(e["YearRoofingUpdated"].replace(["NULL", "null", "", 0, "0"], np.nan), errors="coerce")
    age = eff.dt.year - roof
    age = age.where(~((age < 0) | age.isna()))
    L["ROOFAGE"] = np.select([age.isna(), age <= 5, age <= 10], [0, 1, 2], default=3).astype("int64")

    # ---- address ------------------------------------------------------------------------------------------------------
    step("Address, stories and floor area", 0.10)
    L["STREETNAME"] = _clean_text(e["RiskAddress"], 40)
    L["STATECODE"], L["COUNTY"] = e["RiskState"], e["RiskCounty"]
    L["CNTRYSCHEME"], L["CNTRYCODE"] = "ISO2A", "US"
    L["POSTALCODE"] = e["RiskZip"].astype("string").str[:5].str.zfill(5)
    L["CITY"] = e["RiskCity"]
    L["LATITUDE"], L["LONGITUDE"] = e["Latitude"], e["Longitude"]

    stories = _int_or_na(e["NumberOfStories"]).fillna(0)
    stories = stories.mask(stories > 90, 0)
    e["NumberOfStories"] = stories
    L["NUMSTORIES"] = stories
    area = _int_or_na(e["BuildingArea"])
    area = area.mask((area > 999999).fillna(False), 0)
    e["BuildingArea"] = area
    L["FLOORAREA"] = area

    e["USERTXT2"] = _clean_text(e["PropertyClassCodeDescription"], 20)
    L["USERID1"] = e["UwOfc"].astype(str) + "_" + e["ProgramName"]

    # ---- lookups ------------------------------------------------------------------------------------------------------
    step("Lookups: construction and occupancy", 0.18)
    occ_lk = lookups["loc_usertxt2"]
    known = set(occ_lk["PropertyClassCodeDescription"].astype(str))
    src_occ = e["PropertyClassCodeDescription"].dropna().astype(str)
    unk_mask = ~src_occ.isin(known)
    unmapped_occ = _unmapped(e, "PropertyClassCodeDescription", src_occ[unk_mask].unique(), raw)
    unmapped_occ.insert(1, "OCCSCHEME", "ATC")
    unmapped_occ["OCCTYPE"], unmapped_occ["AIROccupancyCode"] = np.nan, np.nan

    def merge(df, lk, key, cols):
        out = df.merge(lk[[key] + cols], on=key, how="left")
        if len(out) != len(df) or not out.index.equals(df.index):
            raise EdwError(f"The {key} lookup changed the number of rows - a key is repeated in the lookup.")
        return out

    e = merge(e, lookups["loc_userdef2"], "ProductType", ["USERID2"])
    e = merge(e, lookups["loc_usertxt1"], "ConstructionDescription", ["USERTXT1", "BLDGSCHEME", "BLDGCLASS", "AIRConstructionCode"])
    e = merge(e, occ_lk, "PropertyClassCodeDescription", ["OCCSCHEME", "OCCTYPE", "AIROccupancyCode"])
    e["EQSLINS"] = "1"
    e.loc[e["OCCTYPE"].isin(_EQSL_OFF), "EQSLINS"] = "0"
    L["EQSLINS"], L["USERID2"], L["USERTXT1"], L["USERTXT2"] = e["EQSLINS"], e["USERID2"], e["USERTXT1"], e["USERTXT2"]
    L["AIRConstructionCode"], L["BLDGSCHEME"], L["BLDGCLASS"] = e["AIRConstructionCode"], e["BLDGSCHEME"], e["BLDGCLASS"]
    L["AIROccupancyCode"], L["OCCSCHEME"], L["OCCTYPE"] = e["AIROccupancyCode"], e["OCCSCHEME"], e["OCCTYPE"]
    unmapped_con = _unmapped(e, "ConstructionDescription", e.loc[e["BLDGCLASS"].isna(), "ConstructionDescription"].dropna().unique(), raw)

    for c in ("EQTotalLimit", "EQContents", "FloodLimit", "FloodDeductible"):
        e[c] = _f(e[c])
    bldg = _f(e["BuildingAndIBLimit"]) + _f(e["OtherCoverageLimit"])
    cont, bi = _f(e["ContentsAndIBLimit"]), _f(e["BusinessIncomeExposure"])
    e["Deductible"] = _zero_to_nan(e["Deductible"])

    # ---- earthquake ---------------------------------------------------------------------------------------------------
    step("Earthquake", 0.30)
    e["EQDeductibleAmount"] = _zero_to_nan(e["EQDeductibleAmount"])
    e["EQDeductiblePercent"] = _zero_to_nan(e["EQDeductiblePercent"])
    eq_sited = pd.Series(np.nan, index=e.index, dtype="float64")
    m = e["EQDeductibleAmount"].isna() & e["EQDeductiblePercent"].isna()
    eq_sited[m] = _f(e.loc[m, "Deductible"])
    m = e["EQDeductibleAmount"].notna()
    eq_sited[m] = _f(e.loc[m, "EQDeductibleAmount"])
    eq_off = e["EarthquakeCoverage"] == "N"
    eqv = {"1": bldg.copy(), "2": cont.copy(), "3": bi.copy()}
    eqd = {k: e["EQDeductiblePercent"].copy() for k in "123"}
    for k in "123":
        eqv[k][eq_off] = np.nan
        eqd[k][eq_off] = np.nan
    eq_sited[eq_off] = np.nan
    e.loc[eq_off, ["EQTotalLimit", "EQContents"]] = np.nan
    _put_peril(L, "EQ", eqv, eqd, eq_sited, sitelim=e["EQTotalLimit"])

    # ---- windstorm and tornado --------------------------------------------------------------------------------------
    step("Windstorm and tornado", 0.40)
    for c in ("CFStormDeductible", "WindHailDeductibleAmount", "WindHailDeductiblePercent"):
        e[c] = _zero_to_nan(e[c])
    ws_sited = pd.Series(np.nan, index=e.index, dtype="float64")
    m = e["CFStormDeductible"].isna() & e["WindHailDeductibleAmount"].isna() & e["WindHailDeductiblePercent"].isna()
    ws_sited[m] = _f(e.loc[m, "Deductible"])
    m = e["WindHailDeductibleAmount"].notna()
    ws_sited[m] = _f(e.loc[m, "WindHailDeductibleAmount"])
    wsd = {k: e["WindHailDeductiblePercent"].copy() for k in "123"}
    cf = e["CFStormDeductible"].notna()
    for k in "123":
        wsd[k][cf] = e.loc[cf, "CFStormDeductible"]
    ws_off = e["WindHailExcluded"] == "Y"
    wsv = {"1": bldg.copy(), "2": cont.copy(), "3": bi.copy()}
    for k in "123":
        wsv[k][ws_off] = np.nan
        wsd[k][ws_off] = np.nan
    ws_sited[ws_off] = np.nan
    _put_peril(L, "WS", wsv, wsd, ws_sited, sitelim="0")
    to_v = {k: v.copy() for k, v in wsv.items()}
    to_d = {k: v.copy() for k, v in wsd.items()}
    _put_peril(L, "TO", to_v, to_d, ws_sited.copy())            # TOSITEDED is a copy of WSSITEDED, exclusions already applied

    # ---- flood --------------------------------------------------------------------------------------------------------
    step("Flood, fire and terrorism", 0.50)
    e["FloodLimit"], e["FloodDeductible"] = _zero_to_nan(e["FloodLimit"]), _zero_to_nan(e["FloodDeductible"])
    fl_off = e["FloodCoverage"] == "N"
    flv = {"1": bldg.copy(), "2": cont.copy(), "3": bi.copy()}
    for k in "123":
        flv[k][fl_off] = np.nan
    e.loc[fl_off, ["FloodLimit", "FloodDeductible"]] = np.nan
    _put_peril(L, "FL", flv, None, e["FloodDeductible"], sitelim=e["FloodLimit"])

    # ---- fire ---------------------------------------------------------------------------------------------------------
    _put_peril(L, "FR", {"1": bldg.copy(), "2": cont.copy(), "3": bi.copy()}, None, e["Deductible"])   # as is: a whole number when no 0 was blanked, as in the script

    # ---- terrorism ----------------------------------------------------------------------------------------------------
    tr_v = {"1": bldg.copy(), "2": cont.copy(), "3": bi.copy()}
    tr_off = e["Terrorism"] == "N"
    for k in "123":
        tr_v[k][tr_off] = np.nan
    tr_sited = _f(e["Deductible"])                              # becomes a decimal when some rows are blanked, as in the script
    tr_sited[tr_off] = np.nan
    _put_peril(L, "TR", tr_v, None, tr_sited)
    loc_main = _compact(L)

    # ---- ACC ----------------------------------------------------------------------------------------------------------
    step("Account and policy lines", 0.60)
    acc = _build_acc(e, lookups)

    # ---- storm surge and fire following ---------------------------------------------------------------------------------
    step("Storm surge (SS) and fire following (FF) copies", 0.75)
    loc, acc = _add_ss_ff(loc_main, acc)

    step("Checks and reconciliation", 0.88)
    res = {"unmapped_occ": unmapped_occ, "unmapped_con": unmapped_con, "blocked": bool(len(unmapped_occ)), "options": opt, "rows": n,
           "policies": int(raw["PolicyNumber"].nunique()), "src_index": src, "lookup_counts": lookups.get("_counts", {}), "lookup_notes": lookups.get("_notes", []),
           "keys": (loc["ACCNTNUM"].iloc[:n].astype(str) + "|" + loc["LOCNUM"].iloc[:n].astype(str)).to_numpy()}
    res["checks"], res["recon"], res["masks"] = build_checks(raw, src, e, loc, acc, unmapped_occ, unmapped_con, ok_year, yb)
    del e, L, loc_main
    res["loc"], res["acc"] = _compact(loc), _compact(acc)           # the LOC is 288,000 rows x 195 columns: keep it small in memory
    step("Done", 1.0)
    return res




def _unmapped(e, col, values, raw):
    """Descriptions with no code: how many locations and how much TIV each carries."""
    if not len(values):
        return pd.DataFrame(columns=[col, "Locations", "TIV"])
    tiv = (_f(raw["BuildingAndIBLimit"]) + _f(raw["ContentsAndIBLimit"]) + _f(raw["OtherCoverageLimit"]) + _f(raw["BusinessIncomeExposure"]))
    d = pd.DataFrame({col: raw[col], "TIV": tiv})
    d = d[d[col].isin(set(values))]
    out = d.groupby(col, as_index=False).agg(Locations=("TIV", "size"), TIV=("TIV", "sum")).sort_values("TIV", ascending=False).reset_index(drop=True)
    return out


def _put_peril(L, p, vals, deds, sited, sitelim=None):
    """Fill one peril's block of LOC columns exactly as the script does."""
    L[p + "CV1VAL"], L[p + "CV2VAL"], L[p + "CV3VAL"] = vals["1"], vals["2"], vals["3"]
    if sitelim is not None:
        L[p + "SITELIM"] = sitelim
    L[p + "CV3POI"] = "12"
    if deds is not None:
        for k in "123":
            L[f"{p}CV{k}DED"] = deds[k]
    L[p + "SITEDED"] = sited
    for k in "123":
        L[f"{p}CV{k}VCUR"] = "USD"
    if p in ("EQ", "WS", "TO"):
        for k in "123":
            L[f"{p}CV{k}DCUR"] = "USD"
    L[p + "SITEDCUR"] = "USD"
    L[p + "COMBINEDDED"] = "0"
    L[p + "COMBINEDDCUR"] = "USD"
    for k in "123":                                             # coverage limits = the values
        L[f"{p}CV{k}LIMIT"] = L[f"{p}CV{k}VAL"]
    L[p + "CV9LIMIT"] = L[p + "CV9VAL"]


def _build_acc(e, lookups):
    keep = ["PolicyNumber", "InsuredName", "PolicyEffDate", "PolicyExpDate", "ProfitCenterDistribution", "UwOfc", "LOB", "CompanyName",
            "BuildingAndIBLimit", "OtherCoverageLimit", "ContentsAndIBLimit", "BusinessIncomeExposure"]
    parts = []
    for p in PERILS:
        s = PERIL_SETTINGS[p]
        t = e[e[s["COVERAGE_FIELD"]] == s["COVERAGE"]][keep].reset_index(drop=True)
        t["POLICYNUM"] = t["PolicyNumber"].astype(str) + s["POLICYNUM"]
        t["POLICYTYPE"] = s["POLICYTYPE"]
        t["UWRITRNAME"] = "NA"
        t["UNDCOVAMT"] = 0
        t["BLANLIMAMT"] = 1
        for c in ("BLANLIMCUR", "UNDCOVCUR", "PARTOFCUR"):
            t[c] = "USD"
        parts.append(t)
    acc = pd.concat(parts, ignore_index=True)
    acc["PARTOF"] = acc[["BuildingAndIBLimit", "OtherCoverageLimit", "ContentsAndIBLimit", "BusinessIncomeExposure"]].sum(axis=1)
    keys = ["PolicyNumber", "InsuredName", "PolicyEffDate", "PolicyExpDate", "ProfitCenterDistribution", "UwOfc", "LOB", "CompanyName", "POLICYNUM", "POLICYTYPE",
            "UWRITRNAME", "UNDCOVAMT", "BLANLIMAMT", "BLANLIMCUR", "UNDCOVCUR", "PARTOFCUR"]
    acc = acc.groupby(keys, as_index=False, dropna=False).sum()
    eq_limit = e.loc[e["EarthquakeCoverage"] == "Y"].groupby("PolicyNumber")["EQTotalLimit"].max().reset_index()
    fl_limit = e.loc[e["FloodCoverage"] == "Y"].groupby("PolicyNumber")["FloodLimit"].max().reset_index()
    fl_ded = e.loc[e["FloodCoverage"] == "Y"].groupby("PolicyNumber")["FloodDeductible"].max().reset_index()
    for t in (eq_limit, fl_limit, fl_ded):
        acc = acc.merge(t, on="PolicyNumber", how="left")
    acc.loc[acc["POLICYTYPE"] != 1, "EQTotalLimit"] = np.nan
    acc.loc[acc["POLICYTYPE"] != 4, ["FloodLimit", "FloodDeductible"]] = np.nan
    acc["PARTOF"] = acc["EQTotalLimit"].combine_first(acc["FloodLimit"]).combine_first(acc["PARTOF"])
    prem = e.groupby(["PolicyNumber"], as_index=False)["PropertyPremium"].sum()
    acc = acc.merge(prem, on="PolicyNumber", how="left")
    acc = acc.merge(lookups["acc_userdef1"][["ProfitCenterDistribution", "USERDEF1"]], on="ProfitCenterDistribution", how="left")
    acc = acc.merge(lookups["acc_usertxt2"][["CompanyName", "USERTXT2"]], on="CompanyName", how="left")
    acc["UwOfc"] = np.where(acc["UwOfc"].isin([10, 23, 35]), "AUI", "")
    acc.loc[acc["LOB"] == "CF", "LOB"] = "CPP_CPP"
    acc.loc[acc["LOB"] == "BOP", "LOB"] = "CPP_LOB"
    acc = acc.rename(columns={"UwOfc": "USERDEF2", "LOB": "USERTXT1", "PolicyNumber": "ACCNTNUM", "InsuredName": "ACCNTNAME", "PolicyEffDate": "INCEPTDATE",
                              "PolicyExpDate": "EXPIREDATE", "FloodDeductible": "BLANDEDAMT", "PropertyPremium": "BLANPREAMT"})
    acc["BLANPREAMT"] = acc["BLANPREAMT"].abs()
    acc["LOBNAME"], acc["CEDANTID"], acc["CEDANTNAME"] = acc["USERDEF1"], "1", "AMTRUST"
    acc["POLICYUSERTXT4"], acc["USERDEF3"] = "EDW", "main"
    return acc[ACC_COLUMNS].copy()


def _add_ss_ff(loc, acc):
    """Storm-surge (flood policies, flood terms carried as windstorm) and fire-following (all policies, fire terms carried as earthquake) copies, then DESIGNCODE."""
    flood_acc = acc[acc["POLICYTYPE"] == 4].copy()
    if not flood_acc.empty:
        flood_acc["ACCNTNUM"] = flood_acc["ACCNTNUM"] + "_SS"
        flood_acc["POLICYTYPE"] = 2
        flood_acc["POLICYNUM"] = flood_acc["POLICYNUM"].str.replace("_FLOOD$", "_WIND", regex=True)
        flood_acc["USERDEF3"] = "SS"
    flood_locs = loc[loc["ACCNTNUM"].isin(acc.loc[acc["POLICYTYPE"] == 4, "ACCNTNUM"].unique())].copy()
    flood_locs["ACCNTNUM"] = flood_locs["ACCNTNUM"] + "_SS"
    for fl, ws in FLOOD_TO_WIND_MAP.items():
        flood_locs[ws] = flood_locs[fl]
    _blank_other_perils(flood_locs, keep="WS")

    fire_acc = acc[acc["POLICYTYPE"] == 5].copy()
    if not fire_acc.empty:
        fire_acc["ACCNTNUM"] = fire_acc["ACCNTNUM"] + "_FF"
        fire_acc["POLICYTYPE"] = 1
        fire_acc["POLICYNUM"] = fire_acc["POLICYNUM"].str.replace("_FIRE$", "_QUAKE", regex=True)
        fire_acc["USERDEF3"] = "FF"
    fire_locs = loc[loc["ACCNTNUM"].isin(acc.loc[acc["POLICYTYPE"] == 5, "ACCNTNUM"].unique())].copy()
    fire_locs["ACCNTNUM"] = fire_locs["ACCNTNUM"] + "_FF"
    for fr, eq in FIRE_TO_QUAKE_MAP.items():
        fire_locs[eq] = fire_locs[fr]
    _blank_other_perils(fire_locs, keep="EQ")

    acc2 = pd.concat([acc, flood_acc, fire_acc], ignore_index=True)
    loc2 = pd.concat([loc, flood_locs, fire_locs], ignore_index=True)
    both = (acc2.loc[(acc2["USERDEF3"] == "main") & acc2["POLICYTYPE"].isin([2, 4])].groupby("ACCNTNUM")["POLICYTYPE"].nunique().loc[lambda x: x == 2].index)
    loc2["DESIGNCODE"] = np.where(loc2["ACCNTNUM"].isin(both), 1, 0)
    return loc2, acc2


def _blank_other_perils(df, keep):
    for p in PERILS:
        if p == keep:
            continue
        for s in PERIL_FIELD_SUFFIXES:
            c = f"{p}{s}"
            if c in df.columns:
                df[c] = ""


# ----------------------------------------------------------------------------------------------------------------------
# files
# ----------------------------------------------------------------------------------------------------------------------
def format_dates(df: pd.DataFrame, date_format="%Y-%m-%d", unknown_year="blank") -> pd.DataFrame:
    """The three date columns as text in the chosen format. YEARBUILT stays a date (01/01/yyyy); an unknown year is blank, or 31/12/9999 if chosen."""
    out = df.copy()
    for c in DATE_COLUMNS:
        if c in out.columns and str(out[c].dtype).startswith("datetime64"):
            s = out[c].dt.strftime(date_format).fillna("")
            if c == "YEARBUILT" and unknown_year == "9999":
                s = s.where(out[c].notna(), pd.Timestamp(9999, 12, 31).strftime(date_format))
            out[c] = s
    return out


def _sep(options) -> str:
    return "," if (options or {}).get("file_format", "txt") == "csv" else "\t"


def to_rms_bytes(df: pd.DataFrame, options: dict | None = None) -> bytes:
    """RMS file: tab-delimited .txt (what the script wrote with to_csv(sep='\\t', index=False)) or comma-separated .csv
    (fields holding a comma or a quote are quoted, as RMS expects)."""
    o = {**DEFAULT_OPTIONS, **(options or {})}
    return format_dates(df, o["date_format"], o["unknown_year"]).to_csv(index=False, sep=_sep(o)).encode("utf-8")


def file_names(quarter: str, file_format: str = "txt") -> dict:
    q = (quarter or "").strip() or "EDW"
    ext = "csv" if file_format == "csv" else "txt"
    return {"loc": f"LOC_EDW_{q}.{ext}", "acc": f"ACC_EDW_{q}.{ext}", "summary": f"SUMMARY_EDW_{q}.{ext}",
            "mime": "text/csv" if ext == "csv" else "text/plain"}


def export_summary(res: dict, raw_used: pd.DataFrame, loc_bytes: bytes, acc_bytes: bytes, quarter: str = "", options: dict | None = None,
                   source_name: str = "", deleted_rows: int = 0, deleted_tiv: float = 0.0, app_version: str = "") -> pd.DataFrame:
    """The one-page summary that travels with the LOC and ACC files: report date, row counts, TIV by peril, premium, date ranges,
    reconciliation status and checksums. One row per item (Section, Item, Value) so it reads in Excel and in a text editor."""
    o = {**DEFAULT_OPTIONS, **(options or {})}
    loc, acc, n = res["loc"], res["acc"], res["rows"]
    main = loc.iloc[:n]
    acc_tag = acc["USERDEF3"].astype(str)
    loc_id = loc["ACCNTNUM"].astype(str)
    rows = []

    def add(section, item, value):
        rows.append({"Section": section, "Item": item, "Value": value})

    rd = pd.to_datetime(raw_used["ReportDate"], errors="coerce").max() if "ReportDate" in raw_used.columns else pd.NaT
    names = file_names(quarter, o["file_format"])
    add("Extract", "Quarter", quarter or "")
    add("Extract", "Report date", "" if pd.isna(rd) else rd.strftime("%Y-%m-%d"))
    add("Extract", "EDW file", source_name)
    add("Extract", "Created", pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"))
    add("Extract", "Engine", f"edw_transform {EDW_VERSION} ({EDW_DATE})" + (f", app {app_version}" if app_version else ""))
    add("Files", "Format", FILE_FORMATS.get(o["file_format"], o["file_format"]))
    add("Files", "Dates written as", DATE_FORMATS.get(o["date_format"], o["date_format"]))
    for kind, b in (("loc", loc_bytes), ("acc", acc_bytes)):
        add("Files", f"{kind.upper()} file", names[kind])
        add("Files", f"{kind.upper()} size (bytes)", len(b))
        add("Files", f"{kind.upper()} MD5", hashlib.md5(b).hexdigest())

    add("Rows", "EDW rows used", n)
    add("Rows", "EDW rows deleted before the run", int(deleted_rows))
    add("Rows", "Policies", int(res["policies"]))
    add("Rows", "LOC rows (main)", n)
    add("Rows", "LOC rows (_SS storm surge)", int(loc_id.str.endswith("_SS").sum()))
    add("Rows", "LOC rows (_FF fire following)", int(loc_id.str.endswith("_FF").sum()))
    add("Rows", "LOC rows (total)", len(loc))
    add("Rows", "ACC rows (main)", int((acc_tag == "main").sum()))
    add("Rows", "ACC rows (SS)", int((acc_tag == "SS").sum()))
    add("Rows", "ACC rows (FF)", int((acc_tag == "FF").sum()))
    add("Rows", "ACC rows (total)", len(acc))
    for p in PERILS:
        add("Rows", f"ACC policy lines: {PERIL_NAMES[p]}", int(((acc_tag == "main") & (acc["POLICYTYPE"] == PERIL_SETTINGS[p]["POLICYTYPE"])).sum()))

    tiv = (_f(raw_used["BuildingAndIBLimit"]) + _f(raw_used["ContentsAndIBLimit"]) + _f(raw_used["OtherCoverageLimit"]) + _f(raw_used["BusinessIncomeExposure"])).sum()
    add("TIV", "EDW TIV (building + contents + other + BI)", round(float(tiv), 2))
    add("TIV", "TIV of rows deleted before the run", round(float(deleted_tiv), 2))
    for p in PERILS:
        v = sum(_f(main[f"{p}CV{k}VAL"]).fillna(0).sum() for k in "123")
        add("TIV", f"LOC {PERIL_NAMES[p]} ({p}) TIV, main rows", round(float(v), 2))
    ss_rows, ff_rows = loc[loc_id.str.endswith("_SS")], loc[loc_id.str.endswith("_FF")]
    add("TIV", "LOC _SS windstorm TIV", round(float(sum(_f(ss_rows[f"WSCV{k}VAL"]).fillna(0).sum() for k in "123")), 2))
    add("TIV", "LOC _FF earthquake TIV", round(float(sum(_f(ff_rows[f"EQCV{k}VAL"]).fillna(0).sum() for k in "123")), 2))

    prem = raw_used.groupby("PolicyNumber")["PropertyPremium"].sum()
    add("Premium", "EDW premium as received", round(float(prem.sum()), 2))
    add("Premium", "EDW premium, policy totals made positive (BLANPREAMT)", round(float(prem.abs().sum()), 2))

    inc, exp = pd.to_datetime(main["INCEPTDATE"], errors="coerce"), pd.to_datetime(main["EXPIREDATE"], errors="coerce")
    add("Dates", "Earliest inception", "" if inc.isna().all() else inc.min().strftime("%Y-%m-%d"))
    add("Dates", "Latest inception", "" if inc.isna().all() else inc.max().strftime("%Y-%m-%d"))
    add("Dates", "Earliest expiry", "" if exp.isna().all() else exp.min().strftime("%Y-%m-%d"))
    add("Dates", "Latest expiry", "" if exp.isna().all() else exp.max().strftime("%Y-%m-%d"))
    add("Dates", "Rows with no inception or expiry date", int((inc.isna() | exp.isna()).sum()))

    rec, chk = res["recon"], res["checks"]
    add("Checks", "Reconciliation measures OK", int((rec["Status"] == "OK").sum()))
    add("Checks", "Reconciliation measures to look at", int((rec["Status"] == "CHECK").sum()))
    add("Checks", "Critical checks failing", int((chk["Status"] == "FAIL").sum()))
    add("Checks", "Warnings", int((chk["Status"] == "WARN").sum()))
    add("Checks", "Unmapped occupancy descriptions", len(res["unmapped_occ"]))
    add("Checks", "Unmapped construction descriptions", len(res["unmapped_con"]))
    return pd.DataFrame(rows)


def summary_bytes(summary: pd.DataFrame, options: dict | None = None) -> bytes:
    """The summary in the same format as the RMS files (tab-delimited .txt or .csv)."""
    return summary.to_csv(index=False, sep=_sep(options)).encode("utf-8")


# ----------------------------------------------------------------------------------------------------------------------
# checks and reconciliation
# ----------------------------------------------------------------------------------------------------------------------
_SEV_STATUS = {"Critical": "FAIL", "Warning": "WARN", "Info": "INFO"}
_PCT = re.compile(r"^\d+(\.\d+)?%$")


def build_checks(raw, src, e, loc, acc, unmapped_occ, unmapped_con, ok_year, yb):
    """-> (checks DataFrame, reconciliation DataFrame, {check id: boolean mask over the rows passed in}). Worked out from the raw EDW, independently of the transformation."""
    n = len(raw)
    main = loc.iloc[:n]
    rows, masks = [], {}

    def add(cid, sev, name, mask=None, count=None, note=""):
        cnt = int(np.asarray(mask).sum()) if count is None else int(count)
        if mask is not None and cnt and len(np.asarray(mask)) == n:
            masks[cid] = np.asarray(mask, dtype=bool)
        ex = _file_rows(np.asarray(mask), src) if (mask is not None and cnt and len(np.asarray(mask)) == n) else ""
        rows.append({"ID": cid, "Severity": sev, "Check": name, "Status": "PASS" if cnt == 0 else _SEV_STATUS[sev], "Rows": cnt, "EDW file rows (first 10)": ex,
                     "Note": note if cnt else ""})

    tiv = _f(raw["BuildingAndIBLimit"]) + _f(raw["ContentsAndIBLimit"]) + _f(raw["OtherCoverageLimit"]) + _f(raw["BusinessIncomeExposure"])
    pol_blank = raw["PolicyNumber"].isna() | (raw["PolicyNumber"].astype(str).str.strip() == "")
    add("E01", "Critical", "Policy number on every row", pol_blank, note="A row with no policy number cannot be placed in the ACC file.")
    eff, exp = e["PolicyEffDate"], e["PolicyExpDate"]
    add("E02", "Critical", "Policy dates readable (dd/mm/yyyy)", eff.isna() | exp.isna(), note="The EDW dates must be dd/mm/yyyy. The row is written with a blank date.")
    add("E03", "Critical", "Expiry is after inception", eff.notna() & exp.notna() & (exp <= eff))
    dup = main.duplicated(["ACCNTNUM", "LOCNUM"], keep=False).to_numpy()
    add("E04", "Critical", "Account + location number unique", dup,
        note="LOCNUM is the first 10 characters of the policy + location + building number. RMS rejects the same account and location number twice - the rows are repeated in the EDW or share a location / building number.")
    occ_rows = raw["PropertyClassCodeDescription"].astype(str).isin(set(unmapped_occ.iloc[:, 0].astype(str))) if len(unmapped_occ) else pd.Series(False, index=raw.index)
    add("E05", "Critical", "Occupancy description has a code", occ_rows,
        note=f"{len(unmapped_occ)} description(s) are not in the occupancy lookup. Give each a code on the Review & fix tab, skip it, or delete its locations.")
    add("E06", "Warning", "Construction description has a code", e["BLDGCLASS"].isna().to_numpy(),
        note=f"{len(unmapped_con)} description(s) are not in the construction lookup (or the description is blank), so BLDGCLASS is blank.")
    add("E07", "Warning", "Product type has a USERID2", e["USERID2"].isna().to_numpy(), note="The product type is not in loc_userdef2, so USERID2 is blank.")
    add("E08", "Warning", "Profit centre and company have ACC codes", count=int(acc["USERDEF1"].isna().sum() + acc["USERTXT2"].isna().sum()),
        note="A profit centre is not in acc_userdef1 (USERDEF1 / LOBNAME blank) or a company is not in acc_usertxt2 (USERTXT2 blank).")
    flags = ["EarthquakeCoverage", "FloodCoverage", "WindHailExcluded", "Terrorism"]
    bad_flag = np.zeros(n, dtype=bool)
    for c in flags:
        bad_flag |= ~raw[c].isin(["Y", "N"]).to_numpy()
    add("E09", "Warning", "Coverage flags are Y or N", bad_flag,
        note="Anything but Y / N is treated as covered in the LOC file but not as a policy line in the ACC file.")
    badpct = np.zeros(n, dtype=bool)
    for c in ("WindHailDeductiblePercent", "EQDeductiblePercent"):
        s = raw[c]
        badpct |= (s.notna() & ~s.astype(str).str.strip().str.match(_PCT)).to_numpy()
    add("E10", "Warning", "Percentage deductibles read as n%", badpct, note="The percentage is written to the LOC file as it is in the EDW.")
    add("E11", "Warning", "Year built known", ~ok_year.to_numpy(),
        note="Blank, 0 or before 1753 - there is no date to write, so YEARBUILT is left blank (or 31/12/9999 if you choose that on Export).")
    add("E12", "Warning", "Year built not in the future", (yb > pd.Timestamp.now().year + 1).to_numpy())
    lat, lon = _f(raw["Latitude"]), _f(raw["Longitude"])
    add("E13", "Info", "Coordinates supplied", (lat.isna() | lon.isna() | ((lat == 0) & (lon == 0))).to_numpy(), note="RMS geocodes these from the address on import.")
    add("E14", "Warning", "Location has a value", (tiv <= 0).to_numpy())
    pol_prem = raw.groupby("PolicyNumber")["PropertyPremium"].sum()
    neg = pol_prem[pol_prem < 0]
    add("E15", "Warning", "Policy premium not negative", count=len(neg), note=f"{len(neg)} policy(ies) total {neg.sum():,.0f}; the script writes the absolute value to BLANPREAMT.")
    add("E16", "Info", "Stories and floor area within the caps", ((_f(raw["NumberOfStories"]) > 90) | (_f(raw["BuildingArea"]) > 999999)).to_numpy(),
        note="Stories over 90, or floor area over 999,999, are set to 0.")
    add("E17", "Warning", "State is 2 letters and ZIP is 5 digits", (raw["RiskState"].astype(str).str.len().ne(2) | (_f(raw["RiskZip"]) > 99999) | (_f(raw["RiskZip"]) < 0)).to_numpy())
    am = acc[acc["USERDEF3"] == "main"]
    split = am[am.duplicated(["ACCNTNUM", "POLICYTYPE"], keep=False)]
    split_pols = set(split["ACCNTNUM"].astype(str))
    add("E18", "Warning", "One ACC line per policy and peril", mask=raw["PolicyNumber"].astype(str).isin(split_pols).to_numpy(),
        note="These policies have more than one ACC line for the same peril because insured name, dates, office, line of business, company or profit centre differ between their locations "
             "(for example " + ", ".join(split["ACCNTNUM"].drop_duplicates().head(3).astype(str)) + "). Premium is repeated on each line. The rows shown are every location of those policies.")
    checks = pd.DataFrame(rows)
    # E18 counts policies, not rows
    checks.loc[checks["ID"] == "E18", "Rows"] = len(split_pols)

    # ---- reconciliation ------------------------------------------------------------------------------------------------
    rec = []

    def line(section, measure, edw, rms, tol=0.5, note="", fmt="int", status=None):
        d = float(rms) - float(edw)
        rec.append({"Section": section, "Measure": measure, "EDW": float(edw), "RMS files": float(rms), "Difference": d,
                    "Status": status or ("OK" if abs(d) <= tol else "CHECK"), "Note": note, "fmt": fmt})

    line("Records", "Locations: EDW rows = main LOC rows", n, len(main))
    line("Records", "Policies: EDW = main ACC accounts", raw["PolicyNumber"].nunique(), am["ACCNTNUM"].nunique())
    cover = {"EQ": raw["EarthquakeCoverage"] != "N", "WS": raw["WindHailExcluded"] != "Y", "TO": raw["WindHailExcluded"] != "Y", "FL": raw["FloodCoverage"] != "N",
             "TR": raw["Terrorism"] != "N", "FR": pd.Series(True, index=raw.index)}
    for p in PERILS:
        cols = [f"{p}CV{k}VAL" for k in "123"]
        got = sum(_f(main[c]).fillna(0).sum() for c in cols)
        line("TIV by peril (main LOC rows)", f"{PERIL_NAMES[p]} ({p})", tiv[cover[p]].sum(), got, tol=1.0, fmt="int")
    for p in PERILS:
        s = PERIL_SETTINGS[p]
        pol_exp = raw.loc[raw[s["COVERAGE_FIELD"]].fillna("") == s["COVERAGE"] if p != "FR" else slice(None), "PolicyNumber"].nunique()
        lines = (am["POLICYTYPE"] == s["POLICYTYPE"]).sum()
        line("Policy lines by peril (main ACC rows)", f"{PERIL_NAMES[p]} - policy type {s['POLICYTYPE']}", pol_exp, lines,
             note="More lines than policies: a policy is split by differing attributes (check E18)." if lines > pol_exp else "")
    ss, ff = loc[loc["ACCNTNUM"].astype(str).str.endswith("_SS")], loc[loc["ACCNTNUM"].astype(str).str.endswith("_FF")]
    flood_pols = set(am.loc[am["POLICYTYPE"] == 4, "ACCNTNUM"])
    in_flood = raw["PolicyNumber"].isin(flood_pols)
    line("Storm surge (_SS) copies", "SS locations = all locations of policies with flood cover", int(in_flood.sum()), len(ss))
    line("Storm surge (_SS) copies", "SS windstorm TIV = flood TIV of those locations", sum(_f(main[f"FLCV{k}VAL"]).fillna(0)[in_flood.to_numpy()].sum() for k in "123"),
         sum(_f(ss[f"WSCV{k}VAL"]).fillna(0).sum() for k in "123"), tol=1.0)
    line("Storm surge (_SS) copies", "SS ACC lines = policies with flood cover", len(flood_pols), int((acc["USERDEF3"] == "SS").sum()))
    line("Fire following (_FF) copies", "FF locations = EDW locations", n, len(ff))
    line("Fire following (_FF) copies", "FF earthquake TIV = fire TIV", sum(_f(main[f"FRCV{k}VAL"]).fillna(0).sum() for k in "123"),
         sum(_f(ff[f"EQCV{k}VAL"]).fillna(0).sum() for k in "123"), tol=1.0)
    line("Fire following (_FF) copies", "FF ACC lines = policies", raw["PolicyNumber"].nunique(), int((acc["USERDEF3"] == "FF").sum()), note="")
    prem_edw = float(raw["PropertyPremium"].sum())
    prem_edw_abs = float(pol_prem.abs().sum())
    prem_lines = float(_f(am["BLANPREAMT"]).sum())
    prem_first = float(_f(am.drop_duplicates("ACCNTNUM")["BLANPREAMT"]).sum())
    line("Premium", "EDW premium (sum of policy totals, as positive values) vs one line per policy", prem_edw_abs, prem_first, tol=1.0, fmt="num2",
         note=f"EDW premium as received: {prem_edw:,.0f}." + (" Difference is negative policy premium made positive." if abs(prem_edw - prem_edw_abs) > 1 else ""))
    line("Premium", "Premium written on every main ACC line (premium is repeated on each peril line)", prem_edw_abs, prem_lines, fmt="num2", status="INFO",
         note=f"{prem_lines / prem_edw_abs:,.2f}x the EDW premium if every line's premium were added up. Each peril line carries the whole policy premium - as the script does." if prem_edw_abs else "")
    line("Integrity", "Main LOC accounts with no ACC line", 0, len(set(main["ACCNTNUM"]) - set(am["ACCNTNUM"])))
    line("Integrity", "Main ACC accounts with no LOC rows", 0, len(set(am["ACCNTNUM"]) - set(main["ACCNTNUM"])))
    line("Integrity", "Duplicate account + location number in the final LOC", 0, int(loc.duplicated(["ACCNTNUM", "LOCNUM"]).sum()))
    return checks, pd.DataFrame(rec), masks


# ----------------------------------------------------------------------------------------------------------------------
# quarterly QA tables (the edw_quarterly_checks.py workbook), built from the exported files
# ----------------------------------------------------------------------------------------------------------------------
def _sniff_sep(data: bytes) -> str:
    head = data[:4096].decode("utf-8-sig", errors="ignore").split("\n", 1)[0]
    return "\t" if head.count("\t") >= head.count(",") else ","


def _read_tab(data: bytes, usecols=None):
    return pd.read_csv(io.BytesIO(data), sep=_sniff_sep(data), dtype=str, keep_default_na=False, usecols=usecols, encoding="utf-8-sig", low_memory=False)


def _numeric(s):
    return pd.to_numeric(s.replace("", pd.NA), errors="coerce")


def _dates_any(s: pd.Series) -> pd.Series:
    """Dates written in any of the export formats (yyyy-mm-dd, dd/mm/yyyy, mm/dd/yyyy): the format that reads the most cells wins,
    so 05/12/2026 is read the way the file was written rather than guessed."""
    best = None
    for fmt in DATE_FORMATS:
        d = pd.to_datetime(s.replace("", pd.NA), format=fmt, errors="coerce")
        if best is None or d.notna().sum() > best.notna().sum():
            best = d
    return best


def qa_tables(acc_bytes: bytes, loc_bytes: bytes, quarter: str = "") -> dict:
    """The sheets of edw_quarterly_checks.py as DataFrames, in order."""
    acc = _read_tab(acc_bytes, ["ACCNTNUM", "USERDEF1", "USERDEF3", "BLANPREAMT", "PARTOF", "POLICYTYPE"])
    head = pd.read_csv(io.BytesIO(loc_bytes), sep=_sniff_sep(loc_bytes), nrows=0, encoding="utf-8-sig").columns.tolist()
    peril_cols = [c for c in head if re.fullmatch(r"([A-Za-z]{2})CV(\d+)VAL", c)]
    base = ["ACCNTNUM", "STATECODE", "INCEPTDATE", "EXPIREDATE", "BLDGSCHEME", "BLDGCLASS", "OCCSCHEME", "OCCTYPE"]
    loc = _read_tab(loc_bytes, base + peril_cols)

    d = acc.copy()
    d["_P"], d["_O"] = _numeric(d.BLANPREAMT), _numeric(d.PARTOF)
    summary = (d.groupby(["USERDEF1", "USERDEF3"], dropna=False).agg(Unique_Accounts=("ACCNTNUM", "nunique"), Policy_Rows=("ACCNTNUM", "size"), BLANPREAMT_Sum=("_P", "sum"),
                                                                   PARTOF_Sum=("_O", "sum"), PARTOF_Min=("_O", "min"), PARTOF_Max=("_O", "max")).reset_index())
    a_main = summary[summary.USERDEF3.str.lower().eq("main")].sort_values("USERDEF1").reset_index(drop=True)
    ssff = summary[summary.USERDEF3.str.upper().isin(["SS", "FF"])].copy()
    ssff["_o"] = ssff.USERDEF3.str.upper().map({"SS": 0, "FF": 1})
    ssff = ssff.sort_values(["_o", "USERDEF1"]).drop(columns="_o").reset_index(drop=True)
    pt = d.groupby(["USERDEF1", "USERDEF3", "POLICYTYPE"], dropna=False).size().reset_index(name="PolicyType_Count")
    matrix = pt.pivot_table(index=["USERDEF1", "USERDEF3"], columns="POLICYTYPE", values="PolicyType_Count", fill_value=0, aggfunc="sum").reset_index()
    matrix.columns = [str(c) for c in matrix.columns]
    matrix["_o"] = matrix.USERDEF3.str.lower().map({"main": 0, "ss": 1, "ff": 2}).fillna(3)
    matrix = matrix.sort_values(["_o", "USERDEF1"]).drop(columns="_o").reset_index(drop=True)
    a_chk = pd.DataFrame([["ACC row count", len(d)], ["ACC unique accounts", d.ACCNTNUM.nunique()], ["Duplicate full ACC rows", int(d.drop(columns=["_P", "_O"]).duplicated().sum())],
                          ["Blank ACCNTNUM", int(d.ACCNTNUM.eq("").sum())], ["Blank USERDEF1", int(d.USERDEF1.eq("").sum())], ["Blank USERDEF3", int(d.USERDEF3.eq("").sum())],
                          ["Invalid BLANPREAMT", int((d.BLANPREAMT.ne("") & d._P.isna()).sum())], ["Negative BLANPREAMT", int((d._P < 0).sum())],
                          ["Invalid PARTOF", int((d.PARTOF.ne("") & d._O.isna()).sum())], ["Negative PARTOF", int((d._O < 0).sum())], ["Zero PARTOF", int((d._O == 0).sum())]],
                         columns=["Check", "Count"])

    dl = loc.copy()
    groups = {}
    for c in peril_cols:
        groups.setdefault(c[:2].upper(), []).append(c)
    invalid = 0
    for peril, cols in groups.items():
        conv = dl[cols].apply(lambda s: pd.to_numeric(s.replace("", pd.NA), errors="coerce"))
        invalid += int((dl[cols].ne("") & conv.isna()).sum().sum())
        dl[peril] = conv.fillna(0).sum(axis=1)
    perils = sorted(groups)
    state = dl.groupby("STATECODE", dropna=False)[perils].sum().reset_index().sort_values("STATECODE")
    dm = dl.loc[~dl.ACCNTNUM.str.upper().str.endswith(("_SS", "_FF"), na=False)].copy()
    account = dm.groupby("ACCNTNUM", dropna=False)[perils].sum().reset_index().sort_values("ACCNTNUM")
    inc, exp = _dates_any(dl.INCEPTDATE), _dates_any(dl.EXPIREDATE)
    dates = pd.DataFrame({"INCEPTDATE": pd.Series(sorted(inc.dropna().unique())), "EXPIREDATE": pd.Series(sorted(exp.dropna().unique()))})
    fr = "FR" if "FR" in dm else perils[0]
    bldg = dm.groupby(["BLDGSCHEME", "BLDGCLASS"], dropna=False).agg(Location_Count=("ACCNTNUM", "size"), FR_Sum=(fr, "sum")).reset_index().sort_values(["BLDGSCHEME", "BLDGCLASS"])
    occ = dm.groupby(["OCCSCHEME", "OCCTYPE"], dropna=False).agg(Location_Count=("ACCNTNUM", "size"), FR_Sum=(fr, "sum")).reset_index().sort_values(["OCCSCHEME", "OCCTYPE"])
    l_chk = pd.DataFrame([["LOC row count", len(dl)], ["LOC unique accounts", dl.ACCNTNUM.nunique()], ["Main LOC row count (excluding _SS/_FF)", len(dm)],
                          ["Main LOC unique accounts (excluding _SS/_FF)", dm.ACCNTNUM.nunique()], ["Duplicate full LOC rows", int(loc.duplicated().sum())],
                          ["Blank ACCNTNUM", int(dl.ACCNTNUM.eq("").sum())], ["Blank STATECODE", int(dl.STATECODE.eq("").sum())],
                          ["Blank BLDGSCHEME or BLDGCLASS", int((dl.BLDGSCHEME.eq("") | dl.BLDGCLASS.eq("")).sum())],
                          ["Blank OCCSCHEME or OCCTYPE", int((dl.OCCSCHEME.eq("") | dl.OCCTYPE.eq("")).sum())],
                          ["Unique main building scheme/class combinations", len(bldg)], ["Unique main occupancy scheme/type combinations", len(occ)],
                          ["Invalid peril numeric cells", invalid], ["Invalid INCEPTDATE", int((dl.INCEPTDATE.ne("") & inc.isna()).sum())],
                          ["Invalid EXPIREDATE", int((dl.EXPIREDATE.ne("") & exp.isna()).sum())], ["INCEPTDATE on/after EXPIREDATE", int((inc >= exp).fillna(False).sum())]],
                         columns=["Check", "Count"])
    mapping = pd.DataFrame([(p, ", ".join(sorted(c))) for p, c in sorted(groups.items())], columns=["Peril", "Included_LOC_Columns"])
    aa, la = set(acc.ACCNTNUM) - {""}, set(loc.ACCNTNUM) - {""}
    cross = pd.DataFrame([["LOC accounts absent from ACC", len(la - aa)], ["ACC accounts with no LOC rows", len(aa - la)]], columns=["Check", "Count"])
    exceptions = pd.concat([pd.DataFrame({"Exception_Type": "LOC account absent from ACC", "ACCNTNUM": sorted(la - aa)}),
                            pd.DataFrame({"Exception_Type": "ACC account has no LOC", "ACCNTNUM": sorted(aa - la)})], ignore_index=True)
    overview = pd.DataFrame([["Quarter", quarter], ["ACC rows", len(acc)], ["LOC rows", len(loc)], ["Main LOC rows", len(dm)], ["ACC unique accounts", len(aa)],
                             ["LOC unique accounts", len(la)], ["Detected perils", ", ".join(perils)]], columns=["Item", "Value"])
    return {"Overview": overview, "ACC Summary - main": a_main, "ACC Summary - SS and FF": ssff, "ACC PolicyType Matrix": matrix, "Peril by State": state,
            "Peril by Account": account, "Dates": dates, "Building Classes": bldg, "Occupancy Classes": occ, "ACC Checks": a_chk, "LOC Checks": l_chk,
            "Cross-file Checks": cross, "Cross-file Exceptions": exceptions, "Peril Mapping": mapping}
