"""
Synthetic full-schema EDW extract for testing the exposure dashboard at production size.

    python make_synthetic_edw.py sample.xlsx ext_dir out_basename [rows]

Every one of the 233 columns of the sample is present. Columns the dashboard reads are generated with
realistic geography (US cities weighted by population), values and hazard patterns; all the others are
bootstrapped from the sample rows. Known data-quality problems are injected at small, recorded rates so
the checks can be tested against a known answer (written to <out>_injected.json).
"""
import json
import sys

import numpy as np
import pandas as pd

sample_path, ext, out = sys.argv[1], sys.argv[2], sys.argv[3]
N = int(sys.argv[4]) if len(sys.argv) > 4 else 130_000
rng = np.random.default_rng(20261218)
S = pd.read_excel(sample_path)

# ---- cities -> states ----------------------------------------------------------------------------------------------
adm = json.load(open(f"{ext}/ne_50m_admin_1_states_provinces.geojson"))
name2code = {f["properties"]["name"]: f["properties"]["postal"] for f in adm["features"] if f["properties"].get("iso_a2") == "US"}
pp = json.load(open(f"{ext}/ne_10m_populated_places_simple.geojson"))
cities = pd.DataFrame([f["properties"] for f in pp["features"] if f["properties"].get("adm0_a3") == "USA"])
cities["state"] = cities["adm1name"].map(name2code)
cities = cities.dropna(subset=["state"])
w = cities["pop_max"].clip(lower=20000) ** 0.85
w = w / w.sum()

# ---- policies, locations, buildings --------------------------------------------------------------------------------
n_pol = int(N / 2.1)
pol_city = rng.choice(len(cities), n_pol, p=w.to_numpy())
pol_locs = np.minimum(rng.geometric(0.62, n_pol), 30)
rows = []
for p in range(n_pol):
    for loc in range(1, pol_locs[p] + 1):
        nb = 1 if rng.random() < 0.85 else int(rng.integers(2, 12))
        for b in range(1, nb + 1):
            rows.append((p, loc, b))
        if len(rows) >= N:
            break
    if len(rows) >= N:
        break
R = pd.DataFrame(rows[:N], columns=["pol", "LocationNum", "BuildingNum"])
N = len(R)
df = S.sample(N, replace=True, random_state=7).reset_index(drop=True)          # bootstrap: every other column keeps sample-like values
df["LocationNum"], df["BuildingNum"] = R["LocationNum"].to_numpy(), R["BuildingNum"].to_numpy()
prefix = rng.choice(["WPP", "WBP", "SPP", "TPP", "KBP", "MBP", "AES"], n_pol, p=[.34, .3, .12, .08, .06, .06, .04])
term = rng.choice(range(0, 9), n_pol, p=[.28, .2, .15, .11, .08, .07, .05, .04, .02])
polnum = np.char.add(np.char.add(prefix, np.char.zfill(rng.integers(1_000_000, 2_200_000, n_pol).astype(str), 7)), np.char.zfill(term.astype(str), 2))
df["PolicyNumber"] = polnum[R["pol"]]
df["PolicyId"] = (2_000_000 + R["pol"]).to_numpy()
df["PolicyKey"] = (19_000_000 + R["pol"] * 17).to_numpy()
df["NewRenewFlag"] = np.where(term[R["pol"]] == 0, "New", "Renewal")
df["UniqueId"] = [f"U{i:08d}" for i in range(N)]

# geography: a site per location, buildings share it
city = cities.iloc[pol_city[R["pol"]]].reset_index(drop=True)
site_key = R["pol"].astype(str) + "_" + R["LocationNum"].astype(str)
site_codes, site_idx = np.unique(site_key, return_inverse=True)
ns = len(site_codes)
r_km = rng.exponential(7.0, ns) * np.where(rng.random(ns) < .15, 4, 1)
ang = rng.uniform(0, 2 * np.pi, ns)
dlat = (r_km * np.sin(ang) / 111.0)[site_idx]
dlon = (r_km * np.cos(ang))[site_idx] / (111.0 * np.cos(np.radians(city["latitude"].to_numpy())))
lat, lon = city["latitude"].to_numpy() + dlat, city["longitude"].to_numpy() + dlon
tier = rng.choice(["S8--------", "S5--------", "A0000", "A0002", "Z1"], ns, p=[.70, .08, .14, .05, .03])[site_idx]
coarse = np.isin(tier, ["A0000", "A0002", "Z1"])
lat = np.where(coarse, np.round(city["latitude"].to_numpy() + dlat * .15, 3), lat)      # coarse geocodes pile up near the centroid
lon = np.where(coarse, np.round(city["longitude"].to_numpy() + dlon * .15, 3), lon)
df["Latitude"], df["Longitude"], df["GeoCode"] = lat, lon, tier
df["RiskState"] = city["state"].to_numpy()
df["PolicyState"] = df["RiskState"]
df["RiskCity"] = city["name"].to_numpy()
df["RiskZip"] = rng.integers(10000, 99999, N)
df["RiskAddress"] = [f"{a} {s}" for a, s in zip(rng.integers(1, 9999, N), rng.choice(["Main St", "Oak Ave", "1st St", "Park Rd", "Elm St", "Market St", "Lake Dr"], N))]
df["RiskCounty"] = city["name"].to_numpy()

# values
tiv = np.exp(rng.normal(13.6, 1.25, N)).round()
bshare = np.where(rng.random(N) < .25, 0, rng.uniform(.55, .95, N))
bldg = (tiv * bshare).round()
bi = (tiv * np.where(rng.random(N) < .45, 0, rng.uniform(.03, .2, N))).round()
cont = tiv - bldg - bi
df["BuildingLimit"], df["ContentsLimit"], df["BusinessIncomeExposure"] = bldg.astype(np.int64), cont.astype(np.int64), bi.astype(np.int64)
df["TIV"] = (bldg + cont + bi).astype(np.int64)
df["BuildingValue"], df["ContentsValue"], df["BI_Value"] = df["BuildingLimit"], df["ContentsLimit"], df["BusinessIncomeExposure"].astype(float)
df["BuildingCoverageFlag"] = np.where(bldg > 0, "Y", "N")
rate = np.exp(rng.normal(np.log(0.22), .45, N))
df["PropertyPremium"] = (df["TIV"] * rate / 100).round().astype(np.int64)
df["PropertyRate"] = (df["PropertyPremium"] / df["TIV"] * 100).round(3)
df["ISO360Valuation"] = np.where(bldg > 0, (bldg * rng.lognormal(0.02, .18, N)).round(), 0).astype(np.int64)
df["PriorTermBuildingLimit"] = np.where(df["NewRenewFlag"] == "Renewal", (bldg / rng.uniform(1.0, 1.12, N)).round(), np.nan)
df["OrdinanceOrLawTotalLimit"] = np.where(rng.random(N) < .2, (bldg * .1).round(), 0).astype(np.int64)

# COPE
cons = rng.choice(["Frame", "Joisted Masonry", "Masonry Non-Combustible", "Non-Combustible", "Fire Resistive", "Modified Fire Resistive"], N, p=[.42, .3, .1, .1, .05, .03])
df["ConstructionDescription"], df["ConstructionGrouping"] = cons, cons
df["YearBuilt"] = np.clip(rng.normal(1975, 22, N).round(), 1850, 2025)
df["NumberOfStories"] = np.clip(rng.geometric(.5, N), 1, 40).astype(float)
df["BuildingArea"] = (df["TIV"] / rng.uniform(120, 320, N)).round()
df["Sprinklered"] = rng.choice(["Y", "N"], N, p=[.25, .75])
df["ProtectionClass"] = rng.choice([1, 2, 3, 4, 5, 6, 7, 8, 9, 10], N, p=[.2, .2, .22, .14, .09, .05, .04, .03, .02, .01])
df["PPC"] = df["ProtectionClass"]
df["YearRoofingUpdated"] = np.where(rng.random(N) < .3, np.clip(df["YearBuilt"] + rng.integers(5, 50, N), None, 2025), np.nan)

# hazards: wildfire scored in western states only; convective storm scores for ~40%, stronger in the central US
west = df["RiskState"].isin(["CA", "OR", "WA", "NV", "AZ", "UT", "CO", "ID", "MT", "NM", "WY"]).to_numpy() | (df["RiskState"].eq("TX").to_numpy() & (rng.random(N) < .3))
wf = np.where(west, np.clip(rng.gamma(1.4, 14, N), 1, 100).round(), np.nan)
df["WildFireRiskScore"] = wf
df["WildFireRiskLevel"] = np.where(west, np.digitize(wf, [20, 40, 60, 80]) + 1, np.nan)
df["WildFireRiskDescription"] = np.where(west, np.select([wf < 20, wf < 50], ["Urban", "Moderate"], "High"), None)
df["WildFireDistanceToHighRisk"] = np.where(west & (rng.random(N) < .55), rng.gamma(1.3, 15000, N).round(), np.nan)
central = np.isin(df["RiskState"], ["TX", "OK", "KS", "NE", "MO", "IA", "IL", "IN", "AR", "TN", "MS", "AL", "MN", "SD", "ND", "CO", "KY", "OH"])
scored = rng.random(N) < .4
base = np.where(central, 65, 30)
for c in ("HailScore", "TornadoScore", "StraightLineScore"):
    df[c] = np.where(scored, np.clip(rng.normal(base, 20), 1, 99).round(), np.nan)
df["DistanceToCoast"] = np.where(rng.random(N) < .1, [f"{x} miles" for x in rng.integers(0, 400, N)], None)
df["FloodRiskScore"] = df["FloodZone"] = df["FloodScoreRating"] = df["MMI"] = np.nan
df["ViolentCrimeScore"] = np.where(rng.random(N) < .92, rng.integers(1, 100, N), np.nan)

# terms
df["Deductible"] = rng.choice([0, 500, 1000, 2500, 5000, 10000, 25000], N, p=[.05, .15, .35, .2, .15, .07, .03])
coastal_state = np.isin(df["RiskState"], ["FL", "TX", "LA", "MS", "AL", "GA", "SC", "NC", "VA", "NY", "NJ", "MA", "CT", "RI"])
df["WindHailDeductiblePercent"] = np.where(coastal_state & (rng.random(N) < .6), rng.choice([.01, .02, .05], N), np.nan)
df["WindHailExcluded"] = np.where(rng.random(N) < .02, "Y", "N")
df["EarthquakeCoverage"] = np.where((df["RiskState"] == "CA") & (rng.random(N) < .12), "Y", "N")
df["EQTotalLimit"] = np.where(df["EarthquakeCoverage"] == "Y", (df["TIV"] * .5).round(), 0).astype(np.int64)
df["FloodCoverage"] = np.where(rng.random(N) < .03, "Y", "N")
df["FloodLimit"] = np.where(df["FloodCoverage"] == "Y", 1_000_000, 0)
df["Terrorism"] = rng.choice(["Y", "N"], N, p=[.35, .65])
df["InforceFlag"] = "Y"

# ---- injected data-quality problems (recorded) ---------------------------------------------------------------------
inj = {}
def pick(rate, name):
    m = rng.random(N) < rate
    inj[name] = int(m.sum())
    return m
m = pick(.002, "lon_sign_flipped"); df.loc[m, "Longitude"] = -df.loc[m, "Longitude"]
m = pick(.002, "latlon_zero"); df.loc[m, ["Latitude", "Longitude"]] = 0.0
m = pick(.003, "latlon_swapped"); df.loc[m, ["Latitude", "Longitude"]] = df.loc[m, ["Longitude", "Latitude"]].to_numpy()
m = pick(.001, "ordlaw_x100"); df.loc[m, "OrdinanceOrLawTotalLimit"] = df.loc[m, "TIV"] * 100
m = pick(.004, "bi_value_placeholder_1"); df.loc[m, "BI_Value"] = 1.0
m = pick(.03, "area_zero"); df.loc[m, "BuildingArea"] = 0.0
m = pick(.02, "year_missing"); df.loc[m, "YearBuilt"] = np.nan
m = pick(.002, "year_future"); df.loc[m, "YearBuilt"] = 2099.0
m = pick(.01, "stories_missing"); df.loc[m, "NumberOfStories"] = np.nan
m = pick(.04, "iso360_minus1"); df.loc[m, "ISO360Valuation"] = -1
m = pick(.01, "underinsured_40pct"); df.loc[m, "BuildingLimit"] = (df.loc[m, "ISO360Valuation"].clip(lower=0) * .4).round().astype(np.int64)
m = pick(.015, "sprinkler_missing"); df.loc[m, "Sprinklered"] = None
m = pick(.0005, "tiv_zero"); df.loc[m, ["TIV", "BuildingLimit", "ContentsLimit", "BusinessIncomeExposure"]] = 0
dup = rng.choice(N, 40, replace=False); df.loc[dup[:20], ["PolicyNumber", "LocationNum", "BuildingNum"]] = df.loc[dup[20:], ["PolicyNumber", "LocationNum", "BuildingNum"]].to_numpy(); inj["duplicate_keys"] = 20
df["TIV"] = df["BuildingLimit"] + df["ContentsLimit"] + df["BusinessIncomeExposure"]

df = df[S.columns]
pq = df.copy()
for c in pq.columns:
    if pq[c].dtype == object:
        pq[c] = pq[c].map(lambda v: v if v is None or (isinstance(v, float) and v != v) else str(v))
pq.to_parquet(out + ".parquet", index=False)
df.to_csv(out + ".csv", index=False)
json.dump(inj, open(out + "_injected.json", "w"), indent=1)
print(N, "rows", df["PolicyNumber"].nunique(), "policies", inj)
