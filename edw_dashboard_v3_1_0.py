"""
edw_dashboard.py  -  exposure dashboard maths for the AmTrust EDW rollup
=======================================================================
No Streamlit in here (the page is in app.py), so every number can be tested on its own:

    import edw_dashboard as dash
    d = dash.prepare(pd.read_csv("rollup.csv"))          # one row per EDW row, bands and flags added
    m = dash.filter_mask(d, {"Profit centre": ["REGIONAL"], "Business": ["New"]})
    t = dash.summarize(d[m], "Year built")                # Locations, Policies, TIV, Premium ... per band
    cells = dash.hex_cells(d[m], size_km=25)              # equal-area hexagons for the 3D map

Definitions (the same ones the RMS transformation uses):
  TIV      = BuildingAndIBLimit + OtherCoverageLimit (Building & other) + ContentsAndIBLimit (Contents) + BusinessIncomeExposure (Business income)
  Premium  = PropertyPremium summed over the rows
  New / Renewal = the 2-digit term at the end of the policy number: 00 is new business, 01 and above are renewals (read from the policy number - the rollup has no flag).
"""
from __future__ import annotations

import numpy as np
import pandas as pd

NAVY, BLUE, GOLD, TEAL, RED, GREY = "#12284C", "#1F5FA8", "#E0A100", "#2A9D8F", "#C0392B", "#8793A6"
PALETTE = ["#1F5FA8", "#E0A100", "#2A9D8F", "#C0392B", "#7B61C9", "#12284C", "#5DA9E9", "#E76F51", "#3FA34D", "#B5179E", "#8C6D31"]
OTHER_COLOUR = "#B8C0CC"
RAMPS = {"Heat": ["#FFF3C4", "#FFD166", "#F4A259", "#E4572E", "#9C1F3D", "#3B0F3F"], "Blues": ["#E3EEFA", "#9CC3EA", "#4F8FD0", "#1F5FA8", "#12284C"]}

MEASURES = {"TIV": "TIV", "Premium": "Premium", "Locations": "Locations", "Policies": "Policies", "Building & other": "Building", "Contents": "Contents", "Business income": "BI"}
SUMMED = ["TIV", "Building", "Contents", "BI", "Premium"]

REGION = {**{s: "Northeast" for s in "CT ME MA NH RI VT NJ NY PA".split()},
          **{s: "Midwest" for s in "IL IN MI OH WI IA KS MN MO NE ND SD".split()},
          **{s: "South" for s in "DE DC FL GA MD NC SC VA WV AL KY MS TN AR LA OK TX".split()},
          **{s: "West" for s in "AZ CO ID MT NV NM UT WY AK CA HI OR WA".split()}}

YB_LABELS = ["Pre-1940", "1940-49", "1950-59", "1960-69", "1970-79", "1980-89", "1990-99", "2000-09", "2010-19", "2020 or later", "Unknown"]
STORY_LABELS = ["1", "2", "3", "4-5", "6-10", "11-20", "21 or more", "Unknown"]
AREA_LABELS = ["Under 2,500 sq ft", "2,500-5,000", "5,000-10,000", "10,000-25,000", "25,000-50,000", "50,000-100,000", "100,000 or more", "Unknown"]
ROOF_LABELS = ["5 years or less", "6-10 years", "11-20 years", "Over 20 years", "Unknown"]
TIVBAND_LABELS = ["Under $250k", "$250k-500k", "$500k-1m", "$1m-2.5m", "$2.5m-5m", "$5m-10m", "$10m-25m", "$25m or more"]
DED_LABELS = ["None", "$1k or less", "$1k-2.5k", "$2.5k-5k", "$5k-10k", "$10k-25k", "Over $25k"]
LIMIT_LABELS = ["None", "Under $250k", "$250k-500k", "$500k-1m", "$1m-2.5m", "$2.5m-5m", "$5m or more"]

DIMENSIONS = {  # label -> column in the prepared frame
    "Profit centre": "Profit centre", "Product": "Product", "Business (new / renewal)": "Business", "Term": "Term", "Region": "Region", "State": "State",
    "Company": "Company", "Line (LOB)": "Line", "Program": "Program", "UW office": "UW office", "Construction": "Construction", "Occupancy": "Occupancy",
    "Year built": "Year built", "Stories": "Stories", "Floor area": "Floor area", "Roof age": "Roof age", "Location TIV band": "TIV band", "Deductible": "Deductible",
    "Wind deductible": "Wind deductible", "EQ deductible": "EQ deductible", "Policy start month": "Start month", "Policy expiry month": "Expiry month",
    "ZIP": "ZIP", "City": "City", "County": "County", "Earthquake cover": "EQ cover", "Flood cover": "Flood cover", "Wind / hail cover": "Wind cover", "Terrorism cover": "Terror cover",
}
BAND_COLUMNS = ["Year built", "Stories", "Floor area", "Roof age", "TIV band", "Deductible"]
CATEGORICAL_ORDER_NUMERIC = ("Year built", "Stories", "Floor area", "Roof age", "TIV band", "Deductible", "Start month", "Expiry month", "Term")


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
    a = abs(v)
    s = "-" if v < 0 else ""
    if a >= 1e9:
        return f"{s}${a / 1e9:,.2f}bn"
    if a >= 1e6:
        return f"{s}${a / 1e6:,.1f}m"
    if a >= 1e3:
        return f"{s}${a / 1e3:,.0f}k"
    return f"{s}${a:,.0f}"


def fmt_money_series(s: pd.Series) -> pd.Series:
    v = s.astype(float).to_numpy()
    a = np.abs(v)
    out = np.where(a >= 1e9, np.char.add(np.char.add("$", np.char.mod("%.2f", a / 1e9)), "bn"),
                   np.where(a >= 1e6, np.char.add(np.char.add("$", np.char.mod("%.1f", a / 1e6)), "m"),
                            np.where(a >= 1e3, np.char.add(np.char.add("$", np.char.mod("%.0f", a / 1e3)), "k"), np.char.add("$", np.char.mod("%.0f", a)))))
    return pd.Series(out, index=s.index)


def unit_for(max_value: float):
    """(divisor, suffix) so an axis reads in $bn / $m / $k."""
    m = abs(float(max_value or 0))
    if m >= 1e9:
        return 1e9, "bn"
    if m >= 1e6:
        return 1e6, "m"
    if m >= 1e4:
        return 1e3, "k"
    return 1.0, ""


# ----------------------------------------------------------------------------------------------------------------------
# prepare
# ----------------------------------------------------------------------------------------------------------------------
def _band(values: pd.Series, edges, labels, unknown_label="Unknown") -> pd.Categorical:
    """Numbers into ordered bands; edges are the upper bounds (exclusive); NaN goes to the unknown label (the last label) when there is one."""
    v = values.to_numpy(dtype="float64")
    idx = np.searchsorted(np.asarray(edges, dtype="float64"), v, side="right")
    idx = np.where(np.isnan(v), len(labels) - 1 if labels[-1] == unknown_label else -1, idx)
    return pd.Categorical.from_codes(np.where(idx < 0, -1, idx), categories=labels, ordered=True)


def _cat(s: pd.Series, order=None) -> pd.Categorical:
    s = s.astype("object").where(s.notna(), "Unknown")
    s = s.astype(str).str.strip().replace({"": "Unknown", "nan": "Unknown", "NA": "Unknown", "NULL": "Unknown"})
    return pd.Categorical(s, categories=order) if order is not None else pd.Categorical(s)


def _pct_label(pct: pd.Series, amount: pd.Series, off: pd.Series, off_label: str) -> pd.Categorical:
    p = pct.astype("object").where(pct.notna(), "NA").astype(str).str.strip()
    flat = pd.to_numeric(amount, errors="coerce").fillna(0) > 0
    lab = np.where(off, off_label, np.where(~p.isin(["NA", "", "nan", "NULL", "0%", "0"]), p, np.where(flat, "Flat amount", "No % deductible")))
    s = pd.Series(lab)
    pcts = sorted({x for x in s.unique() if x.endswith("%")}, key=lambda x: float(x[:-1]) if x[:-1].replace(".", "", 1).isdigit() else 1e9)
    base = [off_label, "No % deductible", "Flat amount"] + pcts
    return pd.Categorical(s.to_numpy(), categories=base + sorted(set(s.unique()) - set(base)), ordered=True)


def prepare(raw: pd.DataFrame, now_year: int | None = None) -> pd.DataFrame:
    """The EDW rollup with everything the dashboard needs. The index is the raw file's index, and Row is the row number in the file (header = 1)."""
    now_year = now_year or pd.Timestamp.now().year
    n = len(raw)
    num = lambda c: pd.to_numeric(raw[c], errors="coerce") if c in raw.columns else pd.Series(np.nan, index=raw.index)  # noqa: E731
    txt = lambda c: raw[c] if c in raw.columns else pd.Series("Unknown", index=raw.index)  # noqa: E731
    d = pd.DataFrame(index=raw.index)
    d["Row"] = raw.index.to_numpy() + 2
    d["Policy"] = raw["PolicyNumber"].astype(str)
    d["Insured"] = txt("InsuredName").fillna("").astype(str)
    d["Address"] = txt("RiskAddress").fillna("").astype(str).str.strip()
    d["City"] = _cat(txt("RiskCity").astype("object").str.strip().str.title())
    d["State"] = _cat(txt("RiskState").astype("object").str.strip().str.upper())
    d["County"] = _cat(txt("RiskCounty").astype("object").str.strip().str.title())
    d["ZIP"] = _cat(num("RiskZip").round().astype("Int64").astype("string").str.zfill(5).str[:5])
    d["Region"] = _cat(d["State"].astype(str).map(REGION).fillna("Other"))
    d["Profit centre"] = _cat(txt("ProfitCenterDistribution"))
    d["Product"] = _cat(txt("ProductType"))
    d["Company"] = _cat(txt("CompanyName"))
    d["Line"] = _cat(txt("LOB"))
    d["Program"] = _cat(txt("ProgramName"))
    d["UW office"] = _cat(num("UwOfc").round().astype("Int64").astype("string"))
    d["Construction"] = _cat(txt("ConstructionDescription"))
    d["Occupancy"] = _cat(txt("PropertyClassCodeDescription"))

    # new / renewal from the 2-digit term at the end of the policy number
    suf = d["Policy"].str[-2:]
    ok = suf.str.fullmatch(r"\d{2}")
    term = pd.to_numeric(suf.where(ok), errors="coerce")
    d["Business"] = _cat(pd.Series(np.where(term.isna(), "Unknown", np.where(term == 0, "New", "Renewal")), index=raw.index), ["New", "Renewal", "Unknown"])
    tl = np.where(term.isna(), "Unknown", np.where(term == 0, "New (00)", np.where(term >= 5, "Renewal 5+", "Renewal " + term.fillna(0).astype(int).astype(str))))
    d["Term"] = pd.Categorical(tl, categories=["New (00)", "Renewal 1", "Renewal 2", "Renewal 3", "Renewal 4", "Renewal 5+", "Unknown"], ordered=True)

    # values
    d["Building"] = num("BuildingAndIBLimit").fillna(0) + num("OtherCoverageLimit").fillna(0)
    d["Contents"] = num("ContentsAndIBLimit").fillna(0)
    d["BI"] = num("BusinessIncomeExposure").fillna(0)
    d["TIV"] = d["Building"] + d["Contents"] + d["BI"]
    d["Premium"] = num("PropertyPremium").fillna(0)
    d["TIV band"] = _band(d["TIV"].where(d["TIV"] > 0), [250e3, 500e3, 1e6, 2.5e6, 5e6, 10e6, 25e6], TIVBAND_LABELS + ["No value"], "No value")

    # characteristics
    yb = num("YearBuilt")
    yb = yb.where((yb >= 1700) & (yb <= now_year + 1))
    d["YearBuilt"] = yb
    d["Year built"] = _band(yb, [1940, 1950, 1960, 1970, 1980, 1990, 2000, 2010, 2020], YB_LABELS)
    st_ = num("NumberOfStories")
    st_ = st_.where((st_ > 0) & (st_ <= 90))
    d["Stories"] = _band(st_, [2, 3, 4, 6, 11, 21], STORY_LABELS)
    ar = num("BuildingArea")
    ar = ar.where((ar > 0) & (ar <= 999999))
    d["Area"] = ar
    d["Floor area"] = _band(ar, [2500, 5000, 10000, 25000, 50000, 100000], AREA_LABELS)
    eff = pd.to_datetime(txt("PolicyEffDate"), format="%d/%m/%Y", errors="coerce")
    exp = pd.to_datetime(txt("PolicyExpDate"), format="%d/%m/%Y", errors="coerce")
    d["Effective"], d["Expiry"] = eff, exp
    roof = num("YearRoofingUpdated")
    age = eff.dt.year - roof
    age = age.where(age >= 0)
    d["Roof age"] = _band(age, [6, 11, 21], ROOF_LABELS)
    d["Start month"] = _month_cat(eff)
    d["Expiry month"] = _month_cat(exp)

    # cover and terms
    d["EQ covered"] = txt("EarthquakeCoverage").astype(str).ne("N").to_numpy()
    d["Flood covered"] = txt("FloodCoverage").astype(str).ne("N").to_numpy()
    d["Wind covered"] = txt("WindHailExcluded").astype(str).ne("Y").to_numpy()
    d["Terror covered"] = txt("Terrorism").astype(str).ne("N").to_numpy()
    yn = lambda b: pd.Categorical(np.where(b, "Covered", "Not covered"), categories=["Covered", "Not covered"], ordered=True)  # noqa: E731
    d["EQ cover"], d["Flood cover"], d["Wind cover"], d["Terror cover"] = yn(d["EQ covered"]), yn(d["Flood covered"]), yn(d["Wind covered"]), yn(d["Terror covered"])
    d["EQ limit"], d["Flood limit"] = num("EQTotalLimit").where(d["EQ covered"]), num("FloodLimit").where(d["Flood covered"])
    ded = num("Deductible").fillna(0)
    d["Deductible"] = _band(ded.where(ded > 0), [1000.0001, 2500.0001, 5000.0001, 10000.0001, 25000.0001], DED_LABELS[1:] + ["None"], "None").reorder_categories(DED_LABELS, ordered=True)
    d["Wind deductible"] = _pct_label(txt("WindHailDeductiblePercent"), num("WindHailDeductibleAmount"), ~d["Wind covered"].to_numpy(), "Wind excluded")
    d["EQ deductible"] = _pct_label(txt("EQDeductiblePercent"), num("EQDeductibleAmount"), ~d["EQ covered"].to_numpy(), "EQ not covered")

    # coordinates
    lat, lon = num("Latitude"), num("Longitude")
    good = lat.notna() & lon.notna() & lat.between(17, 72) & lon.between(-180, -64) & ~((lat == 0) & (lon == 0))
    d["Lat"], d["Lon"] = lat.where(good), lon.where(good)
    d["Has coords"] = good.to_numpy()
    return d


def _month_cat(dates: pd.Series) -> pd.Categorical:
    lab = dates.dt.strftime("%Y-%m")
    cats = sorted(lab.dropna().unique())
    return pd.Categorical(lab.fillna("Unknown"), categories=cats + ["Unknown"], ordered=True)


# ----------------------------------------------------------------------------------------------------------------------
# filters
# ----------------------------------------------------------------------------------------------------------------------
FILTER_COLUMNS = {"Profit centre": "Profit centre", "Product": "Product", "Business": "Business", "Region": "Region", "State": "State", "Company": "Company",
                  "Line": "Line", "Construction": "Construction", "Year built": "Year built", "Stories": "Stories", "TIV band": "TIV band"}


def filter_mask(d: pd.DataFrame, f: dict) -> np.ndarray:
    """f: {"Profit centre": [..], "Product": [..], "Business": ["New"], ..., "text": "abc", "tiv": (min, max), "built": (y0, y1), "start": (date, date), "cover": ["EQ", "Flood", "Wind", "Terror"], "coords": True}.
    Empty or missing means no filter."""
    m = np.ones(len(d), dtype=bool)
    for k, col in FILTER_COLUMNS.items():
        sel = f.get(k)
        if sel:
            m &= d[col].isin(sel).to_numpy()
    t = (f.get("text") or "").strip()
    if t:
        m &= (d["Policy"].str.contains(t, case=False, regex=False) | d["Insured"].str.contains(t, case=False, regex=False)).to_numpy()
    occ = (f.get("occupancy") or "").strip()
    if occ:
        m &= d["Occupancy"].astype(str).str.contains(occ, case=False, regex=False).to_numpy()
    if f.get("tiv"):
        lo, hi = f["tiv"]
        m &= (d["TIV"] >= lo).to_numpy() & (d["TIV"] <= hi).to_numpy()
    if f.get("built"):
        lo, hi = f["built"]
        yb = d["YearBuilt"]
        m &= ((yb >= lo) & (yb <= hi)).to_numpy() if not f.get("built_unknown") else (((yb >= lo) & (yb <= hi)) | yb.isna()).to_numpy()
    if f.get("start"):
        lo, hi = f["start"]
        m &= ((d["Effective"] >= pd.Timestamp(lo)) & (d["Effective"] <= pd.Timestamp(hi))).to_numpy()
    for c in f.get("cover") or []:
        m &= d[{"EQ": "EQ covered", "Flood": "Flood covered", "Wind": "Wind covered", "Terror": "Terror covered"}[c]].to_numpy()
    if f.get("coords"):
        m &= d["Has coords"].to_numpy()
    return m


def describe_filters(f: dict) -> str:
    bits = []
    for k in list(FILTER_COLUMNS) + ["cover"]:
        v = f.get(k)
        if v:
            bits.append(f"{k} = {', '.join(map(str, v[:4]))}{' ...' if len(v) > 4 else ''}")
    if f.get("text"):
        bits.append(f"text '{f['text']}'")
    if f.get("occupancy"):
        bits.append(f"occupancy contains '{f['occupancy']}'")
    return " · ".join(bits)


# ----------------------------------------------------------------------------------------------------------------------
# summaries
# ----------------------------------------------------------------------------------------------------------------------
def summarize(d: pd.DataFrame, by, total_tiv: float | None = None) -> pd.DataFrame:
    """One row per group: Locations, Policies, TIV, Building, Contents, BI, Premium, % of TIV, Avg TIV, Premium per $1,000 of TIV."""
    by = [by] if isinstance(by, str) else list(by)
    if not len(d):
        return pd.DataFrame(columns=by + ["Locations", "Policies"] + SUMMED + ["% of TIV", "Avg TIV", "Rate per $1k TIV"])
    g = d.groupby(by, observed=True, sort=True)
    out = g.agg(Locations=("Row", "size"), TIV=("TIV", "sum"), Building=("Building", "sum"), Contents=("Contents", "sum"), BI=("BI", "sum"), Premium=("Premium", "sum"))
    pol = d[by + ["Policy"]].drop_duplicates().groupby(by, observed=True, sort=True).size().rename("Policies")
    out = out.join(pol).reset_index()
    tot = float(d["TIV"].sum() if total_tiv is None else total_tiv)
    out["% of TIV"] = out["TIV"] / tot * 100 if tot else 0.0
    out["Avg TIV"] = out["TIV"] / out["Locations"]
    out["Rate per $1k TIV"] = np.where(out["TIV"] > 0, out["Premium"] / out["TIV"].where(out["TIV"] > 0) * 1000, np.nan)
    cols = by + ["Locations", "Policies", "TIV", "% of TIV", "Building", "Contents", "BI", "Premium", "Avg TIV", "Rate per $1k TIV"]
    for c in by:                                        # plain text for the table, order kept
        if str(out[c].dtype) == "category":
            out[c] = out[c].astype(str)
    return out[cols]


def totals(d: pd.DataFrame) -> dict:
    if not len(d):
        return dict(locations=0, policies=0, tiv=0.0, premium=0.0, avg=0.0, rate=0.0, building=0.0, contents=0.0, bi=0.0, coords=0.0)
    tiv, prem = float(d["TIV"].sum()), float(d["Premium"].sum())
    return dict(locations=len(d), policies=int(d["Policy"].nunique()), tiv=tiv, premium=prem, avg=tiv / len(d), rate=(prem / tiv * 1000 if tiv else 0.0),
                building=float(d["Building"].sum()), contents=float(d["Contents"].sum()), bi=float(d["BI"].sum()), coords=float(d["Has coords"].mean() * 100))


def top_n(summary: pd.DataFrame, by: str, measure: str = "TIV", n: int = 15, other_label="All others") -> pd.DataFrame:
    """The n largest groups by the measure, the rest rolled into one row (sums only; ratios recomputed)."""
    s = summary.sort_values(measure, ascending=False)
    if len(s) <= n:
        return s.reset_index(drop=True)
    head, tail = s.head(n), s.iloc[n:]
    row = {c: tail[c].sum() for c in ["Locations", "Policies"] + SUMMED if c in tail}
    row[by] = other_label
    row["% of TIV"] = tail["% of TIV"].sum()
    row["Avg TIV"] = row["TIV"] / row["Locations"] if row["Locations"] else np.nan
    row["Rate per $1k TIV"] = row["Premium"] / row["TIV"] * 1000 if row["TIV"] else np.nan
    return pd.concat([head, pd.DataFrame([row])], ignore_index=True)


def pivot(d: pd.DataFrame, rows: str, cols: str | None, measure: str) -> pd.DataFrame:
    """rows x cols matrix of a measure, with totals. measure is a column name in MEASURES.values()."""
    if measure == "Locations":
        g = d.groupby([rows] + ([cols] if cols else []), observed=True).size().rename("v")
    elif measure == "Policies":
        g = d[[rows] + ([cols] if cols else []) + ["Policy"]].drop_duplicates().groupby([rows] + ([cols] if cols else []), observed=True).size().rename("v")
    else:
        g = d.groupby([rows] + ([cols] if cols else []), observed=True)[measure].sum().rename("v")
    if not cols:
        out = g.reset_index().rename(columns={"v": measure})
        out[rows] = out[rows].astype(str)
        return out
    m = g.unstack(cols, fill_value=0)
    if cols not in CATEGORICAL_ORDER_NUMERIC:                     # bands and months keep their natural order, everything else goes biggest first
        m = m[m.sum().sort_values(ascending=False).index]
    m.columns = [str(c) for c in m.columns]
    m.index = m.index.astype(str)
    m["Total"] = m.sum(axis=1)
    m = m.sort_values("Total", ascending=False) if rows not in CATEGORICAL_ORDER_NUMERIC else m
    tot = m.sum(axis=0).rename("Total")
    return pd.concat([m, tot.to_frame().T]).rename_axis(rows).reset_index()


def policy_table(d: pd.DataFrame, n: int = 25) -> pd.DataFrame:
    g = d.groupby("Policy", observed=True).agg(Insured=("Insured", "first"), Locations=("Row", "size"), TIV=("TIV", "sum"), Premium=("Premium", "sum"),
                                              State=("State", "first"), Product=("Product", "first"), Profit_centre=("Profit centre", "first"), Business=("Business", "first"))
    g = g.sort_values("TIV", ascending=False).head(n).reset_index().rename(columns={"Profit_centre": "Profit centre"})
    for c in ("Product", "Profit centre", "Business", "State"):
        g[c] = g[c].astype(str)
    g["Rate per $1k TIV"] = np.where(g["TIV"] > 0, g["Premium"] / g["TIV"].where(g["TIV"] > 0) * 1000, np.nan)
    return g


def location_table(d: pd.DataFrame, n: int = 25) -> pd.DataFrame:
    t = d.nlargest(n, "TIV")[["Row", "Policy", "Insured", "Address", "City", "State", "ZIP", "Profit centre", "Product", "Business", "Year built", "Stories", "Building", "Contents", "BI", "TIV", "Premium"]]
    t = t.copy()
    for c in ("City", "State", "ZIP", "Profit centre", "Product", "Business", "Year built", "Stories"):
        t[c] = t[c].astype(str)
    return t.rename(columns={"Row": "EDW file row"}).reset_index(drop=True)


def place_table(d: pd.DataFrame, level: str, n: int = 15) -> pd.DataFrame:
    """Largest ZIPs / cities / counties, labelled with the state."""
    keys = {"ZIP": ["ZIP"], "City": ["City", "State"], "County": ["County", "State"]}[level]
    g = d.groupby(keys, observed=True).agg(Locations=("Row", "size"), TIV=("TIV", "sum"), Premium=("Premium", "sum")).reset_index()
    g = g.sort_values("TIV", ascending=False).head(n).reset_index(drop=True)
    if level == "ZIP":
        sub = d[d["ZIP"].isin(g["ZIP"])][["ZIP", "City", "State", "TIV"]]
        sub = sub.assign(ZIP=sub["ZIP"].astype(str), City=sub["City"].astype(str), State=sub["State"].astype(str))
        top = sub.groupby(["ZIP", "City", "State"])["TIV"].sum().reset_index().sort_values(["ZIP", "TIV"], ascending=[True, False]).drop_duplicates("ZIP")
        g["ZIP"] = g["ZIP"].astype(str)
        g = g.merge(top.assign(Place=top["City"] + ", " + top["State"])[["ZIP", "Place"]], on="ZIP", how="left")
    tot = float(d["TIV"].sum()) or 1.0
    g["% of TIV"] = g["TIV"] / tot * 100
    for c in keys:
        g[c] = g[c].astype(str)
    return g


def concentration(d: pd.DataFrame) -> dict:
    """Headline concentration figures: how much of the TIV sits in the largest insureds, locations and states."""
    if not len(d):
        return {}
    tot = float(d["TIV"].sum()) or 1.0
    pol = d.groupby("Policy", observed=True)["TIV"].sum().sort_values(ascending=False)
    st = d.groupby("State", observed=True)["TIV"].sum().sort_values(ascending=False)
    zp = d.groupby("ZIP", observed=True)["TIV"].sum().sort_values(ascending=False)
    shares = st / tot
    return {"top10_policies": float(pol.head(10).sum() / tot * 100), "top_location": float(d["TIV"].max()), "top_state": str(st.index[0]), "top_state_share": float(shares.iloc[0] * 100),
            "top5_states": float(st.head(5).sum() / tot * 100), "top_zip": str(zp.index[0]), "top_zip_tiv": float(zp.iloc[0]), "states": int((st > 0).sum()),
            "hhi_states": float((shares ** 2).sum() * 10000)}


def policy_limits(d: pd.DataFrame, which: str) -> pd.DataFrame:
    """Policy-level limits (largest per policy) in bands: which = 'EQ' or 'Flood'. Counts policies, and the TIV of the locations that carry the cover."""
    col, flag = ("EQ limit", "EQ covered") if which == "EQ" else ("Flood limit", "Flood covered")
    x = d[d[flag]]
    if not len(x):
        return pd.DataFrame(columns=["Limit band", "Policies", "TIV"])
    pl = x.groupby("Policy", observed=True).agg(limit=(col, "max"), tiv=("TIV", "sum"))
    band = _band(pl["limit"].where(pl["limit"] > 0), [250e3, 500e3, 1e6, 2.5e6, 5e6], LIMIT_LABELS[1:] + ["None"], "None")
    pl["Limit band"] = pd.Series(band, index=pl.index).astype(str)
    out = pl.groupby("Limit band").agg(Policies=("tiv", "size"), TIV=("tiv", "sum")).reset_index()
    order = {k: i for i, k in enumerate(LIMIT_LABELS[1:] + ["None"])}
    return out.sort_values("Limit band", key=lambda s: s.map(order)).reset_index(drop=True)


def cover_table(d: pd.DataFrame) -> pd.DataFrame:
    tot = float(d["TIV"].sum()) or 1.0
    rows = []
    for lab, flag in (("Earthquake", "EQ covered"), ("Flood", "Flood covered"), ("Wind / hail", "Wind covered"), ("Terrorism", "Terror covered")):
        x = d[d[flag]]
        rows.append({"Cover": lab, "Locations covered": len(x), "% of locations": len(x) / max(len(d), 1) * 100, "TIV covered": float(x["TIV"].sum()), "% of TIV": float(x["TIV"].sum()) / tot * 100,
                     "Policies": int(x["Policy"].nunique()), "Locations not covered": len(d) - len(x)})
    return pd.DataFrame(rows)


def summary_tables(d: pd.DataFrame, filters_text: str = "") -> dict:
    """Every summary on the dashboard, for the Excel download."""
    tot = float(d["TIV"].sum())
    t = totals(d)
    ov = pd.DataFrame([["Filters", filters_text or "None (whole file)"], ["Locations", t["locations"]], ["Policies", t["policies"]], ["TIV", t["tiv"]], ["Building & other", t["building"]],
                       ["Contents", t["contents"]], ["Business income", t["bi"]], ["Premium", t["premium"]], ["Average TIV per location", t["avg"]],
                       ["Premium per $1,000 TIV", t["rate"]], ["Locations with coordinates %", t["coords"]]], columns=["Item", "Value"])
    out = {"Overview": ov}
    for label in ("Profit centre", "Product", "Business (new / renewal)", "Term", "Region", "State", "Company", "Line (LOB)", "Year built", "Stories", "Floor area", "Roof age",
                  "Location TIV band", "Construction", "Occupancy", "Deductible", "Wind deductible", "EQ deductible", "Policy start month", "Policy expiry month"):
        out[label[:31]] = summarize(d, DIMENSIONS[label], tot)
    out["Cover"] = cover_table(d)
    out["Profit centre x Product"] = pivot(d, "Profit centre", "Product", "TIV")
    out["Top locations"] = location_table(d, 50)
    out["Top policies"] = policy_table(d, 50)
    out["Top ZIPs"] = place_table(d, "ZIP", 50)
    return out


# ----------------------------------------------------------------------------------------------------------------------
# map
# ----------------------------------------------------------------------------------------------------------------------
_R = 6371.0088
_PHI1, _PHI2, _PHI0, _LAM0 = np.radians(29.5), np.radians(45.5), np.radians(37.5), np.radians(-96.0)
_N = (np.sin(_PHI1) + np.sin(_PHI2)) / 2
_C = np.cos(_PHI1) ** 2 + 2 * _N * np.sin(_PHI1)
_RHO0 = np.sqrt(_C - 2 * _N * np.sin(_PHI0)) / _N


def albers(lon, lat):
    """lon / lat degrees -> x / y km on an equal-area (Albers) plane, so hexagons are the same size everywhere."""
    lam, phi = np.radians(np.asarray(lon, dtype=float)), np.radians(np.asarray(lat, dtype=float))
    rho = np.sqrt(_C - 2 * _N * np.sin(phi)) / _N
    th = _N * (lam - _LAM0)
    return _R * rho * np.sin(th), _R * (_RHO0 - rho * np.cos(th))


def albers_inv(x, y):
    x, y = np.asarray(x, dtype=float) / _R, np.asarray(y, dtype=float) / _R
    rho = np.sqrt(x ** 2 + (_RHO0 - y) ** 2)
    th = np.arctan2(x, _RHO0 - y)
    phi = np.arcsin(np.clip((_C - (rho * _N) ** 2) / (2 * _N), -1, 1))
    return np.degrees(_LAM0 + th / _N), np.degrees(phi)


def hex_cells(d: pd.DataFrame, size_km: float = 25.0) -> pd.DataFrame:
    """Flat-top hexagons (size_km = centre to corner) over the locations that have coordinates. One row per hexagon with sums and the place that carries most TIV."""
    x = d[d["Has coords"]]
    if not len(x):
        return pd.DataFrame(columns=["lon", "lat", "TIV", "Premium", "Locations", "Policies", "Place"])
    px, py = albers(x["Lon"].to_numpy(), x["Lat"].to_numpy())
    s = float(size_km)
    q = (2.0 / 3.0 * px) / s
    r = (-1.0 / 3.0 * px + np.sqrt(3.0) / 3.0 * py) / s
    cx, cz = q, r
    cy = -cx - cz                                       # cube rounding
    rx, ry, rz = np.round(cx), np.round(cy), np.round(cz)
    dx, dy, dz = np.abs(rx - cx), np.abs(ry - cy), np.abs(rz - cz)
    fix_x, fix_y = (dx > dy) & (dx > dz), (dy >= dx) & (dy > dz)
    rx = np.where(fix_x, -ry - rz, rx)
    rz = np.where(~fix_x & ~fix_y, -rx - ry, rz)
    q_i, r_i = rx.astype(np.int64), rz.astype(np.int64)
    key = (q_i + 20000) * 100000 + (r_i + 20000)
    t = pd.DataFrame({"key": key, "TIV": x["TIV"].to_numpy(), "Premium": x["Premium"].to_numpy(), "Policy": x["Policy"].to_numpy(), "City": x["City"].astype(str).to_numpy(),
                      "State": x["State"].astype(str).to_numpy(), "q": q_i, "r": r_i})
    cells = t.groupby("key").agg(TIV=("TIV", "sum"), Premium=("Premium", "sum"), Locations=("TIV", "size"), q=("q", "first"), r=("r", "first"))
    cells["Policies"] = t[["key", "Policy"]].drop_duplicates().groupby("key").size()
    place = t.groupby(["key", "City", "State"], sort=False)["TIV"].sum().reset_index().sort_values(["key", "TIV"], ascending=[True, False]).drop_duplicates("key").set_index("key")
    cells["Place"] = (place["City"] + ", " + place["State"]).reindex(cells.index)
    hx = s * 1.5 * cells["q"].to_numpy()
    hy = s * np.sqrt(3.0) * (cells["r"].to_numpy() + cells["q"].to_numpy() / 2.0)
    lon, lat = albers_inv(hx, hy)
    cells["lon"], cells["lat"] = np.round(lon, 4), np.round(lat, 4)
    return cells.drop(columns=["q", "r"]).reset_index(drop=True)


def ramp_colours(t: np.ndarray, ramp: str = "Heat", alpha: int = 235) -> np.ndarray:
    """t in 0..1 -> N x 4 uint8 colours along a ramp."""
    stops = np.array([[int(h[i:i + 2], 16) for i in (1, 3, 5)] for h in RAMPS[ramp]], dtype=float)
    pos = np.linspace(0, 1, len(stops))
    t = np.clip(np.nan_to_num(t), 0, 1)
    rgb = np.stack([np.interp(t, pos, stops[:, k]) for k in range(3)], axis=1)
    return np.concatenate([rgb, np.full((len(t), 1), alpha)], axis=1).astype(np.uint8)


def style_cells(cells: pd.DataFrame, metric: str = "TIV", scale: str = "sqrt", ramp: str = "Heat") -> pd.DataFrame:
    """Adds value, norm (0..1 on the chosen scale), colour [r,g,b,a] and the tooltip text fields (place, tiv_s, prem_s, locs_s, pols_s)."""
    c = cells.copy()
    v = c[metric].astype(float).clip(lower=0)
    c["value"] = v
    vmax = float(v.max()) if len(v) else 0.0
    if vmax <= 0:
        c["norm"] = 0.0
    elif scale == "log":
        c["norm"] = np.log1p(v) / np.log1p(vmax)
    elif scale == "sqrt":
        c["norm"] = np.sqrt(v / vmax)
    else:
        c["norm"] = v / vmax
    c["colour"] = ramp_colours(c["norm"].to_numpy(), ramp).tolist()
    # plain text fields: the tooltip template supplies the markup (this pydeck escapes HTML that arrives in the data)
    c["place"] = c["Place"].fillna("").astype(str)
    c["tiv_s"], c["prem_s"] = fmt_money_series(c["TIV"]), fmt_money_series(c["Premium"])
    c["locs_s"], c["pols_s"] = c["Locations"].map("{:,}".format), c["Policies"].map("{:,}".format)
    return c


def category_colours(values: pd.Series, weights: pd.Series, max_colours: int = 10):
    """{category: hex} for the largest categories by weight, everything else grey. Returns (mapping, ordered list of the named categories)."""
    w = weights.groupby(values.astype(str)).sum().sort_values(ascending=False)
    names = list(w.index[:max_colours])
    mp = {k: PALETTE[i % len(PALETTE)] for i, k in enumerate(names)}
    return mp, names


def point_frame(d: pd.DataFrame, colour_by: str, size_by_tiv: bool, max_points: int | None):
    """Every located location as a point: lon, lat, colour (hex string), size (pixels), tooltip text (n = insured, c = city and state, v = TIV). Returns (frame, legend {label: hex}, shown, total).
    The biggest locations come last so they are drawn on top."""
    x = d[d["Has coords"]]
    total = len(x)
    if max_points and total > max_points:
        x = x.nlargest(max_points, "TIV")
    x = x.sort_values("TIV", kind="stable")
    cat = x[colour_by].astype(str) if colour_by else pd.Series("All locations", index=x.index)
    mp, names = category_colours(cat, x["TIV"] if len(x) else pd.Series(dtype=float))
    hexes = cat.map(mp).fillna(OTHER_COLOUR)
    if size_by_tiv:
        rad = np.clip(0.9 + 0.7 * (np.log10(x["TIV"].clip(lower=1).to_numpy()) - 4.0), 0.9, 5.5)
    else:
        rad = np.full(len(x), 1.4)
    out = pd.DataFrame({"lon": np.round(x["Lon"].to_numpy(), 3), "lat": np.round(x["Lat"].to_numpy(), 3), "hex": hexes.to_numpy(), "rad": np.round(rad, 1),
                        "n": x["Insured"].str.slice(0, 32).to_numpy(), "c": (x["City"].astype(str) + ", " + x["State"].astype(str)).to_numpy(), "v": fmt_money_series(x["TIV"]).to_numpy()})
    legend = dict(mp)
    if (~cat.isin(names)).any():
        legend["Other"] = OTHER_COLOUR
    return out, legend, len(x), total


def fit_view(lon, lat, width_px: float = 1100.0, height_px: float = 620.0) -> dict:
    """A centre and zoom that frames the points (the 1st-99th percentile, so one stray point does not zoom the map out)."""
    lon, lat = np.asarray(lon, dtype=float), np.asarray(lat, dtype=float)
    ok = ~(np.isnan(lon) | np.isnan(lat))
    lon, lat = lon[ok], lat[ok]
    if not len(lon):
        return {"longitude": -96.0, "latitude": 38.5, "zoom": 3.4}
    lo0, lo1 = np.percentile(lon, [1, 99]) if len(lon) > 50 else (lon.min(), lon.max())
    la0, la1 = np.percentile(lat, [1, 99]) if len(lat) > 50 else (lat.min(), lat.max())
    merc = lambda p: np.degrees(np.log(np.tan(np.pi / 4 + np.radians(np.clip(p, -80, 80)) / 2)))  # noqa: E731
    span_x = max(lo1 - lo0, 0.05)
    span_y = max(merc(la1) - merc(la0), 0.05)
    zoom = min(np.log2(width_px * 360 / (512 * span_x)), np.log2(height_px * 360 / (512 * span_y))) - 0.25
    return {"longitude": float((lo0 + lo1) / 2), "latitude": float((la0 + la1) / 2), "zoom": float(np.clip(zoom, 2.0, 12.5))}


# ----------------------------------------------------------------------------------------------------------------------
# charts (Altair - it ships with Streamlit)
# ----------------------------------------------------------------------------------------------------------------------
def _style(ch, height=None):
    import altair as alt
    if height:
        ch = ch.properties(height=height)
    return (ch.configure_axis(labelFontSize=11, titleFontSize=11, labelColor="#33415C", titleColor="#5A6B85", gridColor="#E9EDF3", domainColor="#C9D1DE", tickColor="#C9D1DE")
              .configure_view(stroke=None).configure_legend(labelFontSize=11, titleFontSize=11, orient="top", direction="horizontal", titleLimit=0, labelLimit=220, symbolType="square")
              .configure(font="Segoe UI"))


def _measure_axis(measure: str, vmax: float):
    div, suf = unit_for(vmax) if measure in ("TIV", "Premium", "Building", "Contents", "BI") else (1.0, "")
    title = {"TIV": "TIV", "Premium": "Premium", "Building": "Building & other", "Contents": "Contents", "BI": "Business income"}.get(measure, measure)
    return div, (f"{title} (${suf})" if suf else (f"{title} ($)" if measure in ("TIV", "Premium", "Building", "Contents", "BI") else title))


def bar_chart(summary: pd.DataFrame, cat: str, measure: str = "TIV", split: str | None = None, order=None, horizontal: bool = False, height: int = 270, colour: str = BLUE,
              labels: bool = True, split_colours: dict | None = None):
    """Bars of one measure per category (optionally stacked by a second column of the summary). summary comes from summarize(d, [cat] or [cat, split])."""
    import altair as alt
    s = summary.copy()
    if not len(s):
        return None
    vmax = s.groupby(cat)[measure].sum().max() if split else s[measure].max()
    div, axis_title = _measure_axis(measure, vmax)
    s["_v"] = s[measure] / div
    s["Share"] = s["% of TIV"] / 100.0
    s["TIV (text)"] = fmt_money_series(s["TIV"])
    s["Premium (text)"] = fmt_money_series(s["Premium"])
    if order is None:
        order = list(s.groupby(cat)[measure].sum().sort_values(ascending=False).index)
    tip = [alt.Tooltip(f"{cat}:N"), *([alt.Tooltip(f"{split}:N")] if split else []), alt.Tooltip("Locations:Q", format=",.0f"), alt.Tooltip("Policies:Q", format=",.0f"),
           alt.Tooltip("TIV (text):N", title="TIV"), alt.Tooltip("Premium (text):N", title="Premium"), alt.Tooltip("Share:Q", title="% of TIV", format=".1%")]
    cax = alt.Axis(title=None, labelLimit=260, labelOverlap=False, labelAngle=0 if (horizontal or len(order) <= 5) else -40)
    vax = alt.Axis(title=axis_title, format="~s" if div == 1 and measure in ("Locations", "Policies") else ",.1f")
    if horizontal:
        enc = dict(y=alt.Y(f"{cat}:N", sort=order, axis=cax), x=alt.X("_v:Q", axis=vax))
    else:
        enc = dict(x=alt.X(f"{cat}:N", sort=order, axis=cax), y=alt.Y("_v:Q", axis=vax))
    if split:
        order_s = list(s.groupby(split)[measure].sum().sort_values(ascending=False).index)
        rng = [(split_colours or {}).get(k, PALETTE[i % len(PALETTE)]) for i, k in enumerate(order_s)]
        enc["color"] = alt.Color(f"{split}:N", scale=alt.Scale(domain=order_s, range=rng), legend=alt.Legend(title=None))
        enc["order"] = alt.Order(f"{split}:N")
        base = alt.Chart(s).mark_bar(cornerRadiusEnd=2).encode(tooltip=tip, **enc)
        return _style(base, height)
    grey = alt.condition(f"datum['{cat}'] == 'Unknown' || datum['{cat}'] == 'No value' || datum['{cat}'] == 'All others'", alt.value(OTHER_COLOUR), alt.value(colour))
    base = alt.Chart(s).mark_bar(cornerRadiusEnd=2).encode(tooltip=tip, color=grey, **enc)
    if labels:
        if measure == "Rate per $1k TIV":
            s["_lab"] = [f"{v:,.2f}" for v in s["_v"]]
        else:
            s["_lab"] = [f"{v:,.0f}" if (measure in ("Locations", "Policies") or div == 1) else (f"{v:,.1f}" if v < 100 else f"{v:,.0f}") for v in s["_v"]]
        txt = alt.Chart(s).mark_text(align="left" if horizontal else "center", baseline="middle" if horizontal else "bottom", dx=4 if horizontal else 0, dy=0 if horizontal else -3,
                                     fontSize=10, color="#33415C").encode(text="_lab:N", **enc)
        return _style(base + txt, height)
    return _style(base, height)


def heat_chart(pv: pd.DataFrame, rows: str, measure: str = "TIV", height: int = 300):
    """A matrix (from pivot(); the Total row and column are dropped) as a heat map with the numbers on it."""
    import altair as alt
    m = pv[pv[rows].astype(str) != "Total"].drop(columns=["Total"], errors="ignore")
    long = m.melt(id_vars=rows, var_name="col", value_name="v")
    if not len(long):
        return None
    div, suf = unit_for(long["v"].max()) if measure in ("TIV", "Premium", "Building", "Contents", "BI") else (1.0, "")
    long["val"] = long["v"] / div
    long["lab"] = long["val"].map(lambda v: "" if v == 0 else (f"{v:,.1f}" if v < 100 else f"{v:,.0f}"))
    rows_order = list(dict.fromkeys(m[rows].astype(str)))          # the order the pivot gave: natural for bands, biggest first otherwise
    cols_order = [c for c in m.columns if c != rows]
    base = alt.Chart(long).encode(x=alt.X("col:N", sort=cols_order, axis=alt.Axis(title=None, labelAngle=0, orient="top")), y=alt.Y(f"{rows}:N", sort=rows_order, axis=alt.Axis(title=None, labelLimit=240)))
    rect = base.mark_rect(cornerRadius=2, stroke="#fff", strokeWidth=2).encode(color=alt.Color("val:Q", scale=alt.Scale(range=["#EEF3FA", "#9CC3EA", BLUE, NAVY]), legend=None),
                                                                              tooltip=[alt.Tooltip(f"{rows}:N"), alt.Tooltip("col:N", title="Column"), alt.Tooltip("val:Q", title=f"{measure} (${suf})" if suf else measure, format=",.2f")])
    txt = base.mark_text(fontSize=11).encode(text="lab:N", color=alt.condition(alt.datum.val > long["val"].max() * 0.45, alt.value("white"), alt.value("#12284C")))
    return _style(rect + txt, height)
